"""月报只在独立工作副本上操作。Excel 保存后，重新只读打开并核验再替换。"""

import datetime as dt
import hashlib
import json
import os
import re
import subprocess
import tempfile
from io import BytesIO
from pathlib import Path

import openpyxl

from inbound import KEYS, NeedsReview, number, sheets
from pages import Source, export_page, links, q, read, tabname
from recalc import corrected, inspect_page
from restore import restore
from rollup import formulas, timing_values, verify_rollup

APP = Path(__file__).resolve().parent
BASE = APP.parent / "data"


def validate_month(month):
    if not re.fullmatch(r"20\d{2}-(?:0[1-9]|1[0-2])", str(month)):
        raise ValueError("请选择正确年月，例如 2030-01")
    return month


def filename(month):
    y, m = validate_month(month).split("-")
    return f"{y}年{int(m)}月盘点报告.xlsx"


def stamp():
    return dt.datetime.now().strftime("%Y%m%d-%H%M%S-%f")


def digest(data):
    return hashlib.sha256(data).hexdigest()


def dump(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + "." + stamp() + ".tmp")
    try:
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)


def load(path, default=None):
    return (
        json.loads(path.read_text(encoding="utf-8-sig")) if path.exists() else default
    )


def workdir(root):
    """工作数据与源码分开存放。"""
    return root


def inbox(root):
    return workdir(root) / "待汇总"


def reports(root):
    return workdir(root) / "月度报告"


def paths(root, month):
    return reports(root) / filename(month)


def snapshot(data):
    w = openpyxl.load_workbook(
        BytesIO(data), data_only=False, read_only=True, keep_links=False
    )
    try:
        sh = w["汇总"]
        a = list(sh.iter_rows(max_row=61, max_col=18, values_only=True))
        if a[5][1] != "仓库" or tuple(a[5][9:13]) != KEYS or a[5][17] != "差异分析":
            raise NeedsReview("当前月报的列名已变动，请恢复标准模板的五列")
        records = {}
        for i in range(7, 57):
            r = a[i - 1]
            name = r[1]
            if name is None:
                if any(v is not None for v in r[9:13]):
                    raise NeedsReview(f"汇总第{i}行数据没有仓库名")
                continue
            if not isinstance(name, str) or not name.strip() or name in records:
                raise NeedsReview(f"汇总第{i}行仓库名为空或重复")
            records[name] = dict(
                name=name,
                row=i,
                values=list(r[9:13]),
                note=r[17] or "",
                region=r[0] or "",
            )
        if not records:
            raise NeedsReview("至少需要一个仓库")
        return records, a, [(s.title, s.sheet_state) for s in w]
    finally:
        w.close()


def normalize_note(v):
    s = str(v or "").strip()
    return "" if s == "无" else s


def analysis_text(root, month, name, detail):
    """只对已经逐行核对过的同一批差异复用整理稿。新数据直接取本次三列。"""
    raw = normalize_note(detail.get("note"))
    key = detail.get("note_key")
    if not raw or not key or detail.get("issue"):
        return raw
    path = root / "记录" / "差异分析" / (validate_month(month) + ".json")
    entry = load(path, {}).get(name, {})
    if entry.get("note_key") == key and entry.get("values") == detail["values"]:
        return normalize_note(entry.get("note")) or raw
    return raw


def complete(item):
    return all(number(n) is not None for n in item["values"])


def busy(report):
    for prefix in ("~$", ".~"):
        if report.with_name(prefix + report.name).exists():
            return True
    return False


class Later(Exception):
    pass


def native(job, dirpath):
    rfile = dirpath / "request.json"
    dump(rfile, job)
    ps = (
        Path(os.environ["SystemRoot"])
        / "System32/WindowsPowerShell/v1.0/powershell.exe"
    )
    code = (APP / "excel.ps1").read_text(encoding="utf-8-sig")
    env = dict(os.environ, INVENTORY_REQUEST=str(rfile))
    try:
        proc = subprocess.run(
            [
                str(ps),
                "-NoLogo",
                "-NoProfile",
                "-NonInteractive",
                "-STA",
                "-Command",
                code,
            ],
            env=env,
            capture_output=True,
            creationflags=subprocess.CREATE_NO_WINDOW,
            encoding="utf-8",
            errors="replace",
            timeout=130 + 20 * len(job.get("edits", ())),
        )
    except subprocess.TimeoutExpired:
        raise Later("Excel 响应超时，原报告未被替换。请关闭未完成的 Excel 提示后重试")
    if proc.returncode and "INVENTORY_BAD_PAGE" in proc.stderr:
        raise NeedsReview("Excel 无法粘贴原分表，已保留原月报，请检查附件格式")
    if proc.returncode:
        raise Later(
            "Excel 保存失败，原报告保留。" + (proc.stderr or proc.stdout).strip()[:340]
        )


def verify(before, data, edits=None, month=None, *, period=None, extras=()):
    fields = {v["name"]: v for v in extras}
    old, oa, tabs = before
    after, ra, ntabs = snapshot(data)
    if list(old) != list(after):
        raise Later("仓库清单核验未通过")
    if month:
        if ntabs != [("汇总", "visible")]:
            raise Later("新月应只保留汇总页")
        if not all(str(ra[i - 1][5]).startswith("=") for i in (58, 59, 60)):
            raise Later("新月结果说明未刷新")
    else:
        expected = list(tabs)
        src = Source(data)
        for rec in (edits or {}).values():
            title = rec["title"]
            if (title, "visible") not in expected:
                idx = (
                    max(i for i, pair in enumerate(expected) if pair[1] == "visible")
                    + 1
                )
                expected.insert(idx, (title, "visible"))
            if title not in src.tabs or src.signature(title) != rec["sign"]:
                raise NeedsReview(title + " 分表与复算结果或原始明细不符，月报没有替换")
            check_cells = {
                c.get("r"): c
                for c in src.sheet(title).iter(q("c"))
                if c.get("r") in rec["cells"]
            }
            for j, cellref in enumerate(rec["cells"]):
                cell = check_cells.get(cellref)
                if (
                    cell is None
                    or cell.find(q("f")) is not None
                    or cell.get("t", "n") != "n"
                    or number(cell.findtext(q("v"))) != after[rec["name"]]["values"][j]
                ):
                    raise NeedsReview(f"{title} {cellref} 与汇总页的{KEYS[j]}不一致")
            if rec["keep"]:
                continue
            if sum(1 for _ in src.sheet(title).iter(q("f"))) != rec.get(
                "formula_count", 0
            ):
                raise NeedsReview(title + " 分表存在未预期的公式")
            if rec["images"]:
                rels = links(src.z, src.tabs[title])
                saved = sum(
                    len(list(read(src.z, p).iter("{*}pic")))
                    for p in rels.values()
                    if p.startswith("xl/drawings/drawing")
                )
                if saved < rec["images"]:
                    raise NeedsReview(title + " 分表图片不完整")
        if expected != ntabs:
            raise Later("工作表清单与本次导入计划不符")
    edits = edits or {}
    for name, rec in after.items():
        n = rec["row"] - 1
        if ra[n][:5] != oa[n][:5] or ra[n][13:17] != oa[n][13:17]:
            raise Later(name + " 的基础资料或公式发生变动")
        if month:
            if any(ra[n][x] is not None for x in (5, 6, 8, 9, 10, 11, 12, 17)):
                raise Later(name + " 的月度数据未清空")
        else:
            ref = edits.get(name, old[name])
            fields_for = fields.get(name, {})
            want_note = (
                fields_for.get("note")
                if fields_for.get("note") is not None
                else ref["note"]
            )
            if (
                (name in edits or fields_for.get("note") is not None)
                and not want_note
                and ra[n][17] is not None
            ):
                raise Later(name + " 的差异分析未留空")
            if rec["values"] != ref["values"] or rec["note"] != want_note:
                raise Later(name + " 的数据回读不符")
            for col, j in [("F", 5), ("G", 6), ("I", 8)]:
                v = ra[n][j]
                newfields = fields_for.get("fields", {})
                if col in newfields:
                    if isinstance(v, dt.time):
                        v = (v.hour * 3600 + v.minute * 60 + v.second) / 86400
                    if isinstance(v, dt.datetime):
                        v = (v.date() - dt.date(1899, 12, 30)).days
                    if v is None or abs(v - newfields[col]) > 1e-7:
                        raise Later(name + " 的时间回读不符")
                elif oa[n][j] != v:
                    raise Later(name + " 的原有盘点时间发生变动")
    if oa[4][13:17] != ra[4][13:17]:
        raise Later("准确率及达标公式与模板不一致")
    w = openpyxl.load_workbook(
        BytesIO(data), read_only=True, data_only=True, keep_links=False
    )
    try:
        rows = list(w["汇总"].iter_rows(max_row=60, max_col=18, values_only=True))
        if month and (rows[4][8] != int(month[5:]) or month[:4] not in str(rows[0][0])):
            raise Later("新月份标题不符")
        if any(
            isinstance(x, str)
            and x in ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#N/A")
            for r in rows[4:]
            for x in r[9:17]
        ):
            raise Later("汇总公式出现错误，已保留原件")
        try:
            verify_rollup(rows, ra, month or period)
        except ValueError as e:
            raise Later(str(e)) from e
    finally:
        w.close()


def start_month(root, month):
    """创建新月不碰旧月。已创建的月报只能切换，不能重置。"""
    report = paths(root, month)
    if not report.exists():
        if load(root / "记录" / "月份.json") == month:
            raise NeedsReview("当前工作副本不在原位置，请从备份恢复")
        data = (root / "模板" / "月报.xlsx").read_bytes()
        before = snapshot(data)
        with tempfile.TemporaryDirectory(prefix="new-", dir=root / "模板") as d:
            dr = Path(d)
            stage = dr / "base.xlsx"
            stage.write_bytes(data)
            new = dr / "next.xlsx"
            native(
                dict(
                    action="month",
                    stage=str(stage),
                    target=str(new),
                    summary=formulas(workdir(root), month),
                    extras=[],
                ),
                dr,
            )
            verify(before, new.read_bytes(), month=month)
            os.rename(new, report)  # Windows 下目标已存在时失败，不覆盖
    else:
        snapshot(report.read_bytes())
    dump(root / "记录" / "月份.json", month)
    return report


def change(
    root,
    month,
    original,
    edits,
    validate_source=lambda: None,
    *,
    pages,
    refresh=False,
    strict_notes=False,
    notes_only=False,
):
    if notes_only:
        if edits:
            raise ValueError("仅补分析时不能同时改写仓库分表")
        refresh = True
    if not edits and not refresh:
        return
    target = paths(root, month)
    before = snapshot(original)
    if busy(target):
        raise Later("月报正在打开，请保存并关闭工作副本，随后会自动重试")
    byname = {}
    for record in edits:
        name = record["name"]
        if name in byname or name not in before[0] or not complete(record):
            raise NeedsReview("仓库重复或四项不全")
        byname[name] = dict(
            name=name,
            row=before[0][name]["row"],
            values=[number(v) for v in record["values"]],
            note=normalize_note(record.get("note")),
        )
    extras = []

    def fill(name, meta, note=None):
        row = before[0][name]["row"]
        values = {} if notes_only else timing_values(meta, before[1][row - 1], month)
        if values or note is not None:
            extras.append(
                dict(
                    name=name,
                    row=row,
                    fields=values,
                    note=note,
                    strict=bool(
                        note is not None and before[0][name]["note"].strip() == "无"
                    ),
                )
            )

    for rec in edits:
        fill(rec["name"], rec.get("timing"))
    if refresh:
        with sheets(original) as source_pages:
            readers = dict(source_pages)
            for name, entry in before[0].items():
                ident = tabname(name)
                if name in byname or not complete(entry) or ident not in readers:
                    continue
                detail = inspect_page(original, ident, readers[ident], month)
                # 刷新仅补缺，不能把既有的手填分析清掉或套到另一组数字上。
                reason = None
                if (
                    not normalize_note(entry["note"])
                    and not detail["issue"]
                    and detail["values"] == entry["values"]
                ):
                    candidate = analysis_text(root, month, name, detail)
                    if candidate or entry["note"].strip() == "无":
                        reason = candidate
                fill(name, detail.get("timing"), reason)
    if not edits and not extras:
        return
    validate_source()
    with tempfile.TemporaryDirectory(prefix="save-", dir=root / "模板") as d:
        dr = Path(d)
        tmp = dr / "report.xlsx"
        tmp.write_bytes(original)
        names = {name.casefold(): state for name, state in before[2]}
        src = Source(original)
        for i, (name, rec) in enumerate(byname.items()):
            raw, sheet = pages[name]
            dest = tabname(name)
            replace = dest.casefold() in names
            if replace and (dest, "visible") not in before[2]:
                raise NeedsReview("分表名称冲突，已保留原表")
            if not sheet:
                raise NeedsReview("缺少原件的工作表名称")
            item = edits[i]
            if not item.get("cells") or (item.get("issue") and not item.get("manual")):
                raise NeedsReview("未能完成明细复算，请核实后再写入")
            updates = corrected(item)
            rec["cells"] = item["cells"]
            rec["updates"] = updates
            safe, signature, images = export_page(
                raw, sheet, dr / ("incoming" + str(i)), updates=updates
            )
            keep = (
                replace
                and src.signature(dest) == signature
                and not edits[i].get("forcepage")
            )
            if keep:
                rec["updates"] = {ref: updates[ref] for ref in rec["cells"]}
            rec.update(
                title=dest,
                page=str(safe),
                sign=signature,
                images=images,
                replace=replace,
                keep=keep,
            )
            names[dest.casefold()] = "visible"
        if notes_only:
            native(dict(action="notes", stage=str(tmp), extras=extras), dr)
        else:
            native(
                dict(
                    action="edit",
                    stage=str(tmp),
                    edits=list(byname.values()),
                    summary=formulas(workdir(root), month),
                    extras=extras,
                ),
                dr,
            )
            restore(tmp, byname, pages)
        result = tmp.read_bytes()
        verify(before, result, edits=byname, period=month, extras=extras)
        saved = Source(result)
        if notes_only:
            if any(
                src.signature(tab) != saved.signature(tab)
                for tab in src.tabs
                if tab != "汇总"
            ):
                raise Later("差异分析补填时分表内容发生了变化，未替换月报")
        old_links = sum(
            p.startswith("xl/externalLinks/externalLink") for p in src.z.namelist()
        )
        if (
            sum(
                p.startswith("xl/externalLinks/externalLink")
                for p in saved.z.namelist()
            )
            > old_links
        ):
            raise NeedsReview("检测到新增外部链接，本次未替换月报")
        if any(rec["replace"] for rec in byname.values()):
            touched = {rec["title"] for rec in byname.values()}
            for tab in src.tabs:
                if tab in touched:
                    continue

                def referrors(book, name=tab):
                    return sum(
                        "#REF!" in (x.text or "") for x in book.sheet(name).iter(q("f"))
                    )

                if referrors(saved) > referrors(src):
                    raise NeedsReview("替换将影响其他工作表引用，已保留原文件")
        validate_source()
        if busy(target) or target.read_bytes() != original:
            raise Later("月报已被打开或更新，等待关闭后重新读取")
        backup = root / "备份" / month / (stamp() + " " + target.name)
        backup.parent.mkdir(exist_ok=True, parents=True)
        with backup.open("xb") as f:
            f.write(original)
        try:
            if busy(target) or target.read_bytes() != original:
                raise Later("月报刚有修改，下次将按最新数据核对")
            os.replace(tmp, target)
        except PermissionError as e:
            raise Later("月报正在使用，请关闭工作副本后等待自动重试") from e
