"""只读仓库原件。逐行复算四项，保留原件及原填值用于对照。"""

import re
import unicodedata
from collections import defaultdict
from contextlib import contextmanager
from io import BytesIO

import openpyxl

from timing import CLOCK, DATE, norm

KEYS = ("系统总数", "实盘总数", "盘盈总数", "盘亏总数")
LABELS = (
    ("系统总数", "系统数量", "系统总量", "WMS数量", "账面总数", "系统库存总数"),
    ("实盘总数", "盘点总数", "实盘数量", "实际盘点总数", "盘点总量", "实际总数"),
    ("盘盈总数", "盘盈数量", "盘盈数", "盘盈合计", "盘盈"),
    ("盘亏总数", "盘亏数量", "盘亏数", "盘亏合计", "盘亏"),
)
SUFFIX = {".xlsx", ".xls", ".xlsm"}


class NeedsReview(ValueError):
    pass


class SplitRequired(NeedsReview):
    """不能用一次单仓确认将整份多仓附件归档。"""

    pass


def clean(x):
    x = unicodedata.normalize("NFKC", str(x if x is not None else "")).upper()
    return re.sub(r"[\s_.:、，,。/\\（）()\[\]【】\-—]+", "", x)


def header(x):
    return re.sub(r"(件|个|套|PCS)$", "", clean(x))


def firstindex(items, keys):
    return next((items.index(k) for k in keys if k in items), None)


def number(value):
    if isinstance(value, bool) or value is None:
        return None
    s = unicodedata.normalize("NFKC", str(value)).strip().replace("−", "-")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    if not re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?", s):
        return None
    x = int(s.replace(",", "").split(".")[0])
    return x if abs(x) < 10**15 else None


def matches(text, names):
    s = clean(text)
    stems = {clean(k): k for k in names}
    tokens = stems
    hits = set()
    for key in sorted(tokens, key=len, reverse=True):
        if key and key in s:
            hits.add(tokens[key])
            s = s.replace(key, " ")
    return hits


def warehouse(names, filename, title, top, cell):
    by_file = matches(filename, names)
    by_header = matches(cell, names)
    by_title = matches(top, names)
    by_tab = matches(title, names)
    # 双仓附件以每张工作表为单位。同名城市优先采用完整仓名。
    main = by_header | by_title | by_tab
    if len(by_file) == 1:
        main |= by_file
    if len(main) > 1:
        longest = max(main, key=len)
        # 只有页内标题或分表名也指向全名时，才用它区分同城仓。
        if (
            longest in (by_title | by_tab)
            and all(clean(s) in clean(longest) for s in main)
            and (not by_file or longest in by_file or len(by_file) > 1)
        ):
            main = {longest}
    if not main and len(by_file) == 1:
        main = by_file
    if len(main) != 1:
        raise NeedsReview(
            "无法唯一确定仓库" + ("（" + "、".join(sorted(main)) + "）" if main else "")
        )
    return next(iter(main))


@contextmanager
def sheets(data):
    if data.startswith(b"\xd0\xcf\x11\xe0"):
        import xlrd

        bk = xlrd.open_workbook(file_contents=data, on_demand=True)
        try:

            def rows(i, n):
                sh = bk.sheet_by_index(i)
                for r in range(min(n, sh.nrows)):
                    yield tuple(sh.row_values(r, 0, min(sh.ncols, 48))) + (None,) * max(
                        0, 48 - sh.ncols
                    )

            yield [
                (name, lambda n, i=i: rows(i, n))
                for i, name in enumerate(bk.sheet_names())
            ]
        finally:
            bk.release_resources()
    else:
        bk = openpyxl.load_workbook(
            BytesIO(data), read_only=True, data_only=True, keep_links=False
        )
        try:
            yield [
                (
                    sh.title,
                    lambda n, sh=sh: sh.iter_rows(
                        min_row=1,
                        max_row=min(n, sh.max_row or n),
                        max_col=48,
                        values_only=True,
                    ),
                )
                for sh in bk
                if sh.sheet_state == "visible"
            ]
        finally:
            bk.close()


def useful_note(value):
    if not isinstance(value, str):
        return ""
    s = re.sub(r"[\x00-\x09\x0b-\x1f]+", " ", value).strip()
    if clean(s) in {
        "",
        "无",
        "无差异",
        "无备注",
        "无异常",
        "正常",
        "无原因",
        "备注",
        "原因",
        "差异原因",
        "差异备注",
        "备注说明",
        "无差异原因",
        "无说明",
        "不适用",
        "NA",
        "同上",
    }:
        return ""
    if re.fullmatch(r"[\d\s:/：.年月日时点分秒至\-~—上午下盘期时间开始结束]+", s):
        return ""
    if not re.search(r"[a-zA-Z\u3400-\u9fff]", s):
        return ""
    t = norm(s).strip("。;,，；!！、-: ").upper()
    # 只有编号、日期、时间、姓名标签或单纯占位符的备注不说明差异。
    if re.fullmatch(
        r"(?:(?:出库|入库|调拨|配送|退库|订单|发货|系统|收货|送货|单据)?(?:单号|单据号|编号|号|单|NO\.?)?:?)?(?=[A-Z0-9/_#.,、;-]*\d)[A-Z0-9/_#.,、;-]+",
        t,
    ):
        return ""
    if re.fullmatch(r"[A-Z0-9._/,;、-]+", t) and not re.search("[a-zA-Z]{3,}", s):
        return ""
    trimmed = re.sub(r"[,;:、()。|]+", "", CLOCK.sub("", DATE.sub("", t)))
    if re.fullmatch(
        r"[0-9./:点分秒时年月日号盘起止数量日期上午下午开始结束时间共用至到半~—–-]*",
        trimmed,
    ):
        return ""
    if re.fullmatch(
        r"(未填[写报]?|未说明|暂?无[此具体现]*[原说差异因明备注]*|待定|待查|待核实|见附件|NONE|NULL|NIL|N/A|OK|TBD|NA)",
        t,
    ):
        return ""
    if re.fullmatch(
        r"(?:盘盈|盘亏|差异|实盘|多出|少了)?[+-]?\d+([.]\d+)?[只个套件条箱台片张块支]?",
        t,
    ):
        return ""
    return s


# 明细中可以同时有多列说明，按列顺序收取，避免把“对策”混入分析。
NOTE_HEADERS = {"原因", "差异原因", "备注", "备注栏", "差异备注", "备注说明"}


def note_columns(fields):
    return tuple(i for i, t in enumerate(fields) if header(t) in NOTE_HEADERS)


def note_lines(row, columns):
    for j in columns:
        value = row[j]
        if not isinstance(value, str):
            continue
        for raw in value.splitlines():
            line = re.sub(r"^\s*\d{1,2}[、.．]\s*(?=[\u4e00-\u9fffA-Za-z])", "", raw)
            line = re.sub(
                r"^(?:差异原因|差异备注|备注说明|备注|原因)\s*[：:]\s*",
                "",
                line.strip(),
            ).strip("。；; ")
            if useful_note(line):
                yield line


def concise(parts):
    unique = {}
    for s in parts:
        s = re.sub(r"^\s*\d{1,2}[、.．]\s*(?=[\u4e00-\u9fffA-Za-z])", "", s)
        s = re.sub(r"^(?:差异原因|差异备注|备注|原因)\s*[：:]\s*", "", s.strip()).strip(
            "。；; "
        )
        if useful_note(s):
            key = re.sub(r"[\s，,。；;、]+", "", norm(s).upper())
            unique.setdefault(key, s)
    vals = list(unique.values())
    if not vals:
        return ""
    if len(vals) == 1:
        return vals[0]
    return "\n".join(f"{i}.{s}" for i, s in enumerate(vals, 1))


def tab_period(title):
    m = re.search(r"(?<!\d)(20\d{2})[年./ -]+(\d{1,2})(?!\d)", title)
    if m:
        return f"{m[1]}-{int(m[2]):02d}"
    m = re.search(r"(?<!\d)(\d{1,2})月", title)
    if m:
        return f"-{int(m[1]):02d}"
    return ""


def parse(data, filename, names, month):
    grouped = defaultdict(list)
    suspects = []
    target = matches(filename, names)
    with sheets(data) as tabs:
        for title, reader in tabs:
            if "签字" in title or "差异分析表" in title or "照片" in title:
                continue
            rows = list(reader(24))
            probable = False
            found = False
            for i, row in enumerate(rows[:16]):
                labels = [header(x) for x in row]
                cols = [firstindex(labels, keys) for keys in LABELS]
                if None in cols or len(set(cols)) != 4 or i + 1 >= len(rows):
                    if sum(v is not None for v in cols) >= 2 and (
                        sum(v is not None for v in cols) >= 3
                        or set(labels) & {"仓库", "仓库名称", "盘点日期"}
                        or matches(title, names)
                    ):
                        probable = True
                    continue
                found = True
                if "差异分析" in labels and ("目标" in labels or "仓库等级" in labels):
                    raise NeedsReview("请放入仓库附件，不能导入整本汇总表")
                wh = firstindex(
                    labels, ("仓库", "仓库名称", "盘点仓库", "库名", "仓库名", "库区")
                )
                top = " ".join(
                    str(t) for r in rows[:i] for t in r[:6] if isinstance(t, str)
                )
                from recalc import read_meta

                _, k = read_meta(rows)
                block = [rows[k]]
                if wh is not None:
                    for extra in rows[k + 1 :]:
                        if not extra[wh] or not any(
                            number(extra[c]) is not None for c in cols
                        ):
                            break
                        if not matches(extra[wh], names):
                            break
                        block.append(extra)
                if len(block) > 1:
                    raise SplitRequired(
                        "同页有多仓汇总，请按仓拆分后投递，未写入任何仓库"
                    )
                else:
                    r = rows[k]
                    try:
                        who = warehouse(
                            names, filename, title, top, r[wh] if wh is not None else ""
                        )
                    except NeedsReview as e:
                        suspects.append(title + " " + str(e))
                        break
                    vals = [number(r[c]) for c in cols]
                    grouped[who].append((title, reader, rows, i, k, vals))
                for sub in rows[k + len(block) :]:
                    fields = [header(v) for v in sub]
                    if (
                        all(firstindex(fields, group) is not None for group in LABELS)
                        and "仓库" in fields
                    ):
                        raise SplitRequired(
                            "同一页有多组盘点汇总，请按工作表分开后投递"
                        )
                break
            if not found and (
                probable
                or (
                    matches(title, names)
                    and not any(
                        t in title
                        for t in (
                            "底表",
                            "说明",
                            "库存",
                            "查询",
                            "明细",
                            "准备",
                            "汇总分析",
                        )
                    )
                    and any(v is not None for row in rows for v in row)
                )
            ):
                suspects.append(title + " 指标表头不全")
        missed = target - set(grouped) if len(target) > 1 else set()
        if missed or (suspects and (grouped or len(suspects) > 1)):
            detail = "、".join(suspects + sorted(missed))
            raise SplitRequired(
                "多仓报告未完整识别（"
                + detail
                + "）。整份未写入，请补齐或按仓拆分后投递"
            )
        if suspects:
            raise NeedsReview("；".join(suspects))
        if not grouped:
            raise NeedsReview("没找到包含四项汇总指标的报告页")
        result = []
        for who, candidates in grouped.items():
            if len(candidates) > 1:
                chosen = [
                    v
                    for v in candidates
                    if tab_period(v[0]) and month.endswith(tab_period(v[0]))
                ]
                if len(chosen) != 1:
                    raise (SplitRequired if len(grouped) > 1 else NeedsReview)(
                        f"{who} 有多张报告页，无法唯一选择当月页。请按仓、按月份分开投递"
                    )
                candidates = chosen
            title, reader, rows, i, k, vals = candidates[0]
            from recalc import inspect_page

            info = inspect_page(data, title, reader, month, (i, k))
            result.append(dict(name=who, sheet=title, **info))
        return result
