"""专用收件夹的本地监听器。标题相同的旧数据和补交件不被自动覆盖。"""

import datetime as dt
import json
import msvcrt
import os
import sys
import time
import traceback
from contextlib import contextmanager
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from books import (
    BASE,
    Later,
    analysis_text,
    busy,
    change,
    digest,
    dump,
    inbox,
    load,
    normalize_note,
    paths,
    snapshot,
    stamp,
    start_month,
    validate_month,
)
from inbound import (
    KEYS,
    SUFFIX,
    NeedsReview,
    SplitRequired,
    concise,
    number,
    parse,
    sheets,
)
from pages import Source, export_page, format_key, source_titles, tabname
from recalc import corrected, describe, inspect_page


def now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def current(root):
    return validate_month(load(root / "记录" / "月份.json"))


def pending(root, m):
    return root / "记录" / "待确认" / validate_month(m)


def queue(root):
    return root / "记录" / "请求.json"


def paused(root):
    return root / "记录" / "暂停"


def heartbeat(root):
    return root / "记录" / "状态.json"


@contextmanager
def lock(root):
    with (root / "记录" / "监听.lock").open("a+b") as f:
        f.seek(0)
        try:
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            yield False
            return
        try:
            yield True
        finally:
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)


def running(root):
    with lock(root) as got:
        return not got


def event(root, month, kind, desc, file="", rows=None):
    entry = dict(
        time=now(), month=month, kind=kind, text=desc, file=file, rows=rows or []
    )
    with (root / "记录" / (month + ".jsonl")).open("a", encoding="utf-8") as f:
        f.write(json.dumps(entry, ensure_ascii=False) + "\n")


def incoming(root):
    return sorted(
        (
            p
            for p in inbox(root).iterdir()
            if p.is_file()
            and not p.is_symlink()
            and p.suffix.lower() in SUFFIX
            and not p.name.startswith(("~", "."))
        ),
        key=lambda p: p.name,
    )


def unique(folder, name):
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / name
    if path.exists():
        path = folder / (stamp() + " " + name)
    return path


def attachment_absent(path):
    # 只认明确的不存在。被 Excel 锁定或暂时无权访问时保留待确认项。
    try:
        path.stat()
    except FileNotFoundError:
        return True
    except OSError:
        pass
    return False


def review_records(root, month):
    """以原附件为准，记录文件只提供已核对的明细和原因。"""
    folder = root / "待确认" / month
    for meta in sorted(pending(root, month).glob("*.json")):
        try:
            row = load(meta)
        except (OSError, ValueError):
            continue
        if not isinstance(row, dict):
            continue
        name = row.get("file")
        if (
            not isinstance(name, str)
            or name in ("", ".", "..")
            or Path(name).name != name
        ):
            continue
        yield meta, row, attachment_absent(folder / name)


def retire_missing(root, month, seen):
    # 仅由持有监听锁的进程执行，在收件、确认操作之间检查。先写记录再移动
    # 附件的短暂间隔、保存时的临时改名，都不能触发清理。
    now_tick = time.monotonic()
    missing = {}
    for meta, row, absent in review_records(root, month):
        if not absent:
            continue
        name = row["file"]
        key = (meta, name, row.get("sha"))
        since = seen.get(key, now_tick)
        if now_tick - since < 3:
            missing[key] = since
            continue
        try:
            if load(meta) != row:
                continue
            dst = unique(root / "记录" / "失效待确认" / month, meta.name)
            if not attachment_absent(root / "待确认" / month / name):
                continue
            os.rename(meta, dst)
            event(
                root,
                month,
                "失效",
                "待确认附件已移走或删除，自动关闭记录，月报未改动",
                name,
            )
        except (OSError, ValueError):
            # 文件正被其他程序操作时下轮再检查，不阻塞正常收表。
            continue
    return missing


def archive(root, month, packet):
    path, content, items, issue = packet
    if not path.exists() or digest(path.read_bytes()) != content:
        raise Later("附件刚有变化，保留在待汇总，稍后重新读取")
    folder = "待确认" if issue else "已处理"
    name = path.name
    # 删除后马上重投同名文件时，尚未收起的旧记录不能指向新附件。
    if issue and any(
        row["file"].casefold() == name.casefold()
        for _, row, _ in review_records(root, month)
    ):
        name = stamp() + " " + name
    to = unique(root / folder / month, name)
    identifier = stamp()
    side = pending(root, month) / (identifier + ".json")
    if issue:
        dump(side, dict(when=now(), file=to.name, items=items, why=issue, sha=content))
    try:
        os.rename(path, to)
    except OSError:
        if issue:
            side.unlink(missing_ok=True)
        raise Later("请关闭正在使用的仓库附件，随后会自动重试")
    return to


def same(a, b):
    return a["values"] == b["values"] and a["note"].strip() == b["note"].strip()


def description(records):
    return "、".join(q["name"] for q in records)


def warnings(items):
    hints = [
        "%s %s" % (it["name"], it["timing"]["hint"])
        for it in items
        if it.get("timing", {}).get("hint")
    ]
    return ("。" + "；".join(hints)) if hints else ""


def last_formats(root, month):
    log = root / "记录" / (month + ".jsonl")
    seen = {}
    if log.is_file():
        with log.open("r", encoding="utf-8-sig") as f:
            for row in f:
                try:
                    v = json.loads(row)
                except ValueError:
                    continue
                if v.get("kind") not in ("已更新", "已确认"):
                    continue
                for item in v.get("rows", []):
                    if item.get("formatkey"):
                        seen[item["name"]] = item
    return seen


def process(root, month, files, notify=lambda msg: None):
    if not files:
        return
    path = paths(root, month)
    if busy(path):
        raise Later("请保存并关闭正在使用的月报，关闭后将自动续填")
    base = path.read_bytes()
    roster, _, layout = snapshot(base)
    monthly = Source(base)
    old_formats = last_formats(root, month)
    batch = []
    sources = {}
    for p in files:
        notify("读取 " + p.name)
        data = p.read_bytes()
        key = digest(data)
        items = []
        issue = ""
        try:
            items = parse(data, p.name, roster, month)
            problems = []
            for x in items:
                dest = tabname(x["name"])
                if dest in monthly.tabs and (dest, "visible") not in layout:
                    raise NeedsReview(dest + " 与隐藏工作表重名")
                missing = [k for k, v in zip(KEYS, x["values"]) if v is None]
                if missing or x.get("issue"):
                    problems.append(
                        x["name"]
                        + " "
                        + (x.get("issue") or "缺少" + "、".join(missing))
                    )
                    continue
                x["note"] = analysis_text(root, month, x["name"], x)
                x["pagekey"] = export_page(data, x["sheet"], updates=corrected(x))[1]
                x["formatkey"] = format_key(data, x["sheet"])
            sources[key] = data
            issue = "，".join(problems)
        except SplitRequired as e:
            issue = "【请分仓补交】" + str(e)
        except NeedsReview as e:
            issue = str(e)
        except (MemoryError, PermissionError):
            raise
        except Exception as e:
            issue = "附件无法读取，请确认已下载完整且未加密（" + type(e).__name__ + "）"
        batch.append([p, key, items, issue])
    groups = {}
    for p, key, items, why in batch:
        if not why:
            for item in items:
                groups.setdefault(item["name"], set()).add(
                    (*item["values"], item["note"], item["pagekey"], item["formatkey"])
                )
    writes = {}
    pages = {}
    old_keys = {}
    records = []
    for packet in batch:
        p, key, items, why = packet
        changes = []
        if not why:
            for item in items:
                name = item["name"]
                old = roster[name]
                title = tabname(name)
                existing = title in monthly.tabs
                if existing:
                    if title not in old_keys:
                        old_keys[title] = monthly.signature(title)
                    equal = old_keys[title] == item["pagekey"]
                    prior = old_formats.get(name, {})
                    if (
                        equal
                        and prior.get("pagekey") == item["pagekey"]
                        and prior.get("formatkey") != item["formatkey"]
                    ):
                        packet[3] = name + " 的公式或版式已变化，请核对后再替换"
                        break
                    if (
                        equal
                        and old["values"] == item["values"]
                        and (same(old, item) or normalize_note(old["note"]))
                    ):
                        # 同一附件重投，优先保留月报里已核对的人工用语。
                        continue
                    if not equal:
                        packet[3] = (
                            name + " 已有同名分表，确认采用本次提交后将更新原分表"
                        )
                        break
                if len(groups[name]) > 1:
                    packet[3] = name + " 同时收到不同版本，请选择要采用的一份"
                    break
                if not same(old, item) and (
                    (
                        any(n is not None for n in old["values"])
                        and old["values"] != item["values"]
                    )
                    or old["note"].strip() not in ("", "无")
                ):
                    packet[3] = name + " 已有数据，需确认后替换"
                    break
                if name not in writes:
                    changes.append(item)
        if not packet[3]:
            for q in changes:
                writes[q["name"]] = q
                pages[q["name"]] = (sources[key], q["sheet"])
        records.append(changes)

    def check_sources():
        for path_in, key, _, why in batch:
            if not why and (
                not path_in.exists()
                or digest(path_in.read_bytes()) != key
                or busy(path_in)
            ):
                raise Later("有附件在导入期间变化，等待保存完成后会自动重读")

    if writes:
        notify("正在更新汇总和 " + str(len(writes)) + " 个仓库分表，请稍候")
        try:
            change(root, month, base, list(writes.values()), check_sources, pages=pages)
        except NeedsReview as err:
            # 按附件对半隔离异常，不让一个异常分表阻塞整批。整本替换之前不会部分生效。
            if len(files) > 1:
                retry = []
                for packet in batch:
                    if packet[3]:
                        to = archive(root, month, packet)
                        event(root, month, "待确认", packet[3], to.name, packet[2])
                    else:
                        retry.append(packet[0])
                cut = len(retry) // 2
                for part in (retry[:cut], retry[cut:]):
                    process(root, month, part, notify)
                return
            batch[0][3] = str(err)
    for packet, changed in zip(batch, records):
        p, key, items, why = packet
        to = archive(root, month, packet)
        kind = "待确认" if why else ("已更新" if changed else "已跳过")
        msg = why or (
            description(changed) + " 已更新汇总及分表"
            if changed
            else description(items) + " 与月报相同，未重复写入"
        )
        detail = "；".join(
            describe(x) for x in items if x.get("cells") and not x.get("issue")
        )
        event(
            root,
            month,
            kind,
            msg + warnings(items) + ("。" + detail if detail else ""),
            to.name,
            items,
        )


def command(root, cmd):
    month = current(root)
    if cmd["month"] != month:
        raise NeedsReview("当前月份已更改，请重新选择")
    if cmd["action"] == "month":
        if incoming(root):
            raise NeedsReview("请先处理待汇总文件夹中的附件，再切换月份")
        other = validate_month(cmd["target"])
        if other == month:
            return "当前已经是 " + month
        was = paths(root, other).exists()
        start_month(root, other)
        msg = ("已切换到 " if was else "已新建 ") + other + " 月报"
        event(root, other, "月份", msg)
        return msg
    if cmd["action"] not in ("apply", "skip", "dismiss"):
        raise NeedsReview("未知操作")
    if not str(cmd["id"]).replace("-", "").isdigit():
        raise NeedsReview("记录编号有误")
    meta = pending(root, month) / (cmd["id"] + ".json")
    record = load(meta)
    if not record:
        raise NeedsReview("该条已处理")
    name = record["file"]
    if Path(name).name != name:
        raise NeedsReview("附件名有误")
    src = root / "待确认" / month / name
    missing = not src.is_file() or digest(src.read_bytes()) != record["sha"]
    if cmd["action"] == "dismiss":
        if not missing:
            raise NeedsReview("附件仍在，请用保留原值并归档")
        msg = "已关闭失效记录，未移动或修改任何附件"
        event(root, month, "失效", msg, name)
        meta.unlink(missing_ok=True)
        return msg
    if missing:
        raise NeedsReview("原附件已移动或修改，请将正确版本放回待汇总")
    if cmd["action"] == "apply" and record.get("why", "").startswith("【请分仓补交】"):
        raise NeedsReview(
            "整份多仓附件未导入，请按仓拆分或补齐后重新投递，不能单仓确认"
        )
    if busy(src):
        raise NeedsReview("请先关闭查看中的附件，再确认")
    applying = cmd["action"] == "apply"
    if applying:
        report = paths(root, month)
        base = report.read_bytes()
        items = cmd["items"]
        if not items or len(items) != max(len(record["items"]), 1):
            raise NeedsReview("请核对附件内的仓库数量")
        if digest(base) != cmd["sha"]:
            raise NeedsReview("月报已更新，请再核对一次")
        raw = src.read_bytes()
        titles = source_titles(raw)
        pages = {}
        for idx, item in enumerate(items):
            src_tab = (
                record["items"][idx].get("sheet")
                if record["items"]
                else item.get("sheet")
            )
            if not src_tab and len(titles) == 1:
                src_tab = titles[0]
            if src_tab not in titles:
                raise NeedsReview("请选对原附件中的盘点报告页")
            item["sheet"] = src_tab
            with sheets(raw) as tabs:
                reader = dict(tabs).get(src_tab)
                if reader is None:
                    raise NeedsReview("请选可见的仓库盘点报告页")
                details = inspect_page(raw, src_tab, reader, month)
            verified = details["values"]
            chosen = list(map(number, item["values"]))
            if len(chosen) != 4 or None in chosen:
                raise NeedsReview("请核对全部四项")
            if any(
                expected is not None and expected != n
                for n, expected in zip(chosen, verified)
            ):
                raise NeedsReview(
                    "所填数量与明细复算不符，复算结果为 "
                    + " / ".join(str(v) if v is not None else "待补" for v in verified)
                )
            if chosen[2] < 0 or chosen[3] > 0:
                raise NeedsReview("盘盈应为非负数，盘亏应为非正数")
            manual = bool(details["issue"])
            if (
                manual
                and details.get("rows_count")
                and any(v is not None for v in verified)
                and chosen[1] - chosen[0] - details["inbound"] + details["outbound"]
                != chosen[2] + chosen[3]
            ):
                raise NeedsReview(
                    "手工补齐后四项与明细挂单数量不平衡，请核对系统、实盘及盈亏数量"
                )
            note = (
                concise((item.get("note") or "").splitlines())
                if manual
                else analysis_text(root, month, item["name"], details)
            )
            item.update(details)
            item.update(values=chosen, note=note, manual=manual)
            item["pagekey"] = export_page(raw, src_tab, updates=corrected(item))[1]
            item["formatkey"] = format_key(raw, src_tab)
            prior = last_formats(root, month).get(item["name"], {})
            item["forcepage"] = bool(
                prior.get("formatkey") and prior["formatkey"] != item["formatkey"]
            )
            pages[item["name"]] = (raw, src_tab)

        def ensure_same():
            if digest(src.read_bytes()) != record["sha"]:
                raise NeedsReview("附件已更改，请重新投递")

        change(root, month, base, items, ensure_same, pages=pages)
        msg = (
            "已确认并更新汇总及分表 "
            + "；".join(describe(it) for it in items)
            + warnings(items)
        )
    else:
        msg = "已保留原值并归档附件"
    to = unique(root / "已处理" / month, name)
    os.rename(src, to)
    meta.unlink(missing_ok=True)
    event(
        root, month, "已确认" if applying else "已跳过", msg, to.name, cmd.get("items")
    )
    return msg


def run(root=BASE):
    with lock(root) as acquired:
        if not acquired:
            return
        statefile = heartbeat(root)
        refresh_at = 0
        message = ""

        def status(msg):
            nonlocal refresh_at, message
            message = msg
            # 状态仅供窗口显示。Windows 读句柄可能暂时阻止替换，
            # 保留最新消息，下一轮补写，不阻塞收件或重复执行业务操作。
            try:
                dump(statefile, dict(msg=msg, time=now(), pid=os.getpid()))
            except OSError:
                refresh_at = 0
            else:
                refresh_at = time.monotonic() + 60

        status("正在检查收件夹")
        seen = {}
        missing_reviews = {}
        problem = ""
        retry = 0
        while not (root / "记录" / "停止").exists():
            try:
                if queue(root).exists():
                    q = load(queue(root))
                    status("正在处理月份或待确认附件，请稍候")
                    try:
                        message = command(root, q)
                        res = dict(ok=True, msg=message)
                    except Exception as e:
                        res = dict(ok=False, msg=str(e))
                    dump(
                        root / "记录" / "回复.json", dict(id=q.get("ticket", ""), **res)
                    )
                    queue(root).unlink(missing_ok=True)
                    retry = 0
                    status(res["msg"])
                    seen = {}
                    continue
                month = current(root)
                missing_reviews = retire_missing(root, month, missing_reviews)
                if paused(root).exists():
                    if message != "自动汇总已暂停" or time.monotonic() >= refresh_at:
                        status("自动汇总已暂停")
                    time.sleep(1)
                    continue
                if time.monotonic() < retry:
                    if not refresh_at:
                        status(message)
                    time.sleep(1)
                    continue
                candidates = incoming(root)
                changed = {}
                stable = []
                for p in candidates:
                    stat = p.stat()
                    fingerprint = (stat.st_size, stat.st_mtime_ns)
                    changed[p] = fingerprint
                    if seen.get(p) == fingerprint and not busy(p):
                        stable.append(p)
                seen = changed
                if stable:
                    process(root, month, stable, status)
                    status("监听中，已处理 " + str(len(stable)) + " 份附件")
                    problem = ""
                else:
                    next_message = (
                        "等待附件完成保存或关闭"
                        if candidates
                        else "监听中，等待仓库附件"
                    )
                    if message != next_message or time.monotonic() >= refresh_at:
                        status(next_message)
                    problem = ""
            except Exception as e:
                msg = (
                    str(e)
                    if isinstance(e, (Later, NeedsReview))
                    else ("请关闭月报或检查文件是否可用。" + str(e)[:220])
                )
                status(msg)
                if problem != msg:
                    try:
                        with (root / "记录" / "运行问题.log").open(
                            "a", encoding="utf-8"
                        ) as f:
                            f.write(now() + " " + traceback.format_exc() + "\n")
                    except OSError:
                        pass  # 诊断日志被占用时，下次遇到问题再记录
                    else:
                        problem = msg
                retry = time.monotonic() + 12
            time.sleep(3)
        status("监听已停止")


if __name__ == "__main__":
    try:
        run()
    except Exception:
        (BASE / "记录" / "启动问题.log").write_text(
            traceback.format_exc(), encoding="utf-8"
        )
        raise
