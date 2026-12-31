"""以仓库报告页逐行核算。表头数只用于记录原值，不作为回退值。"""

import hashlib
import json
import re

from openpyxl.utils import get_column_letter as letter

from inbound import (
    KEYS,
    LABELS,
    NeedsReview,
    clean,
    concise,
    firstindex,
    header,
    note_columns,
    note_lines,
    number,
)
from pages import Source, q
from timing import time_info

SYS = (
    "WMS数量",
    "WMS库存数量",
    "WMS库存",
    "WMS系统数量",
    "系统数量",
    "系统库存数量",
    "系统数",
    "系统库存",
    "系统总数",
    "库存总数",
    "系统库存总数",
    "账面数量",
    "账面数",
    "账存数量",
    "账面库存",
)
REAL = (
    "盘点总数",
    "盘点汇总",
    "盘点数",
    "实盘数量",
    "实盘总数",
    "实盘数",
    "盘点数量",
    "实物数量",
    "实盘",
    "实际盘点数量",
    "实际库存数量",
    "实际数量",
    "实物数",
    "实盘合计",
)
HAND = (
    "手工盘点",
    "手工盘点数量",
    "手动盘点数量",
    "手动盘点",
    "手工盘点数",
    "人工盘点",
    "人工盘点数",
    "手盘数",
)
SCAN = ("扫码数量", "扫码盘点", "扫码数", "扫码盘点数量")
ID = {
    "料号",
    "物料",
    "物料编号",
    "物料编码",
    "物料名称",
    "物料号",
    "物料代码",
    "货品编码",
    "货品名称",
    "产品编码",
    "产品名称",
    "物品名称",
    "品名",
    "商品名称",
    "商品编码",
    "零件号",
    "零件名称",
    "箱型",
    "存货编码",
    "SKU",
    "SKU编码",
    "规格型号",
    "物料描述",
}


def addr(j, n):
    return letter(j + 1) + str(n)


def empty(v):
    return v is None or isinstance(v, str) and not v.strip()


def detail_head(rows, k):
    for i in range(k + 1, len(rows)):
        fields = [header(v) for v in rows[i]]
        sys = firstindex(fields, SYS)
        real = firstindex(fields, REAL)
        hand = firstindex(fields, HAND)
        scan = firstindex(fields, SCAN)
        ids = [j for j, v in enumerate(fields) if v in ID]
        if not ids:
            seq = firstindex(fields, ("序号", "行号", "编号"))
            if seq is not None:
                ids = [seq]
        if not ids or (sys is None and real is None and hand is None):
            continue
        if sum(bool(v) for v in fields) < 3:
            continue

        def pending(prefix):
            return next(
                (j for j, v in enumerate(fields) if "挂单" in v and prefix in v), None
            )

        return (
            i,
            sys,
            real,
            hand,
            scan,
            pending("入库"),
            pending("出库"),
            ids,
            note_columns(fields),
        )
    return None


def formulas_for(data, title):
    if data[:4] == b"\xd0\xcf\x11\xe0":
        from restore import legacy_formulas

        return {a: f.text or "" for a, f in legacy_formulas(data, title).items()}, 65536
    tree = Source(data).sheet(title)
    result = {}
    shared = {}
    end = 0
    for c in tree.iter(q("c")):
        f = c.find(q("f"))
        if f is not None or c.findtext(q("v")) or c.find(q("is")) is not None:
            end = max(end, int(re.search(r"\d+$", c.get("r")).group()))
        if f is None:
            continue
        if f.get("t") == "shared" and f.text:
            shared[f.get("si")] = f.text
        result[c.get("r")] = (
            (f.text or shared.get(f.get("si"), ""))
            .replace("$", "")
            .upper()
            .replace(" ", "")
        )
    return result, end


def coordinates(rows, i, k):
    fields = list(map(header, rows[i]))
    js = [firstindex(fields, keys) for keys in LABELS]
    if None in js or len(set(js)) != 4:
        raise NeedsReview("请补全仓库报告页四项指标表头")
    return [addr(j, k + 1) for j in js], [number(rows[k][j]) for j in js]


def read_meta(rows):
    for i, r in enumerate(rows[:16]):
        fields = list(map(header, r))
        if not all(firstindex(fields, keys) is not None for keys in LABELS):
            continue
        if "差异分析" in fields and "仓库等级" in fields:
            raise NeedsReview("不能选汇总页作为仓库分表")
        k = i + 1
        if k >= len(rows):
            break
        while k < len(rows) - 1 and k <= i + 2 and all(empty(x) for x in rows[k]):
            if set(map(header, rows[k + 1])) & (ID | set(SYS) | {"序号"}):
                break
            if all(empty(x) for x in rows[k + 1]):
                break
            k += 1
        return i, k
    raise NeedsReview("未定位到原分表的四项表头，请补齐后重新投递")


def inspect_page(data, title, reader, month, where=None):
    top = list(reader(48))
    i, k = where or read_meta(top)
    refs, submitted = coordinates(top, i, k)
    calc = dict(
        cells=refs,
        submitted=submitted,
        source_row=k + 1,
        timing=time_info(top, i, k, month),
        values=[None] * 4,
        note="",
        rows_count=0,
        issue="",
        rates={},
    )
    layout = detail_head(top, k)
    if not layout:
        calc["issue"] = "未找到可复算的库存、实盘明细"
        return calc
    h, sy, real, hand, scan, inc, out, ids, memos = layout
    fm, end = formulas_for(data, title)
    if end > 100000:
        calc["issue"] = "实际数据超过10万行，请分开核对"
        return calc
    calc["rates"] = {
        ref: s
        for ref, s in fm.items()
        if re.sub("[A-Z]+", "", ref) == str(k + 1)
        and ref not in refs
        and "ABS(" in s
        and len(s) < 130
    }
    # 识别实盘的求和列，只认列，不受原汇总公式的截断行数限制。
    master = fm.get(refs[1], "")
    by_hand = hand is not None and bool(
        re.fullmatch(
            r"SUM\(" + letter(hand + 1) + r"\d+:" + letter(hand + 1) + r"\d+\)", master
        )
    )
    if real is None and hand is not None:
        by_hand = True
    actual = hand if by_hand else real
    calc["columns"] = [
        letter(j + 1) if j is not None else "" for j in (sy, actual, inc, out)
    ]
    tally = [0, 0, 0, 0]
    known = [False, False]
    issues = []
    parts = []
    evidence = []
    blanks = [0, 0]
    first = last = pin = pout = 0

    def problem(s):
        if s not in issues and len(issues) < 3:
            issues.append(s)

    if sy is None:
        problem("未识别系统库存列")
    if actual is None:
        problem("未识别实盘列")

    def take(j):
        if j is None:
            return None
        value = row[j]
        v = number(value)
        if v is None and (not empty(value) or addr(j, n) in fm):
            problem(addr(j, n) + " 数量异常或公式没有保存结果")
        return v

    for n, row in enumerate(reader(end), 1):
        if n <= h + 1:
            continue
        if not any(not empty(row[j]) for j in ids):
            # 表尾合计无料号，不能算成一条明细。
            if any(
                j is not None and (number(row[j]) or 0) != 0
                for j in (sy, actual, inc, out)
            ):
                totals = any(
                    j is not None
                    and fm.get(addr(j, n), "").startswith(("SUM(", "SUBTOTAL("))
                    for j in (sy, actual)
                )
                labels = [clean(c) for c in row[: max(3, min(ids) + 1)]]
                if not totals and not any(
                    v.endswith(("合计", "小计", "总计", "总数", "汇总")) for v in labels
                ):
                    problem("第" + str(n) + "行有数量但缺少物料标识")
            continue
        labels = [clean(row[j]) for j in set([0, *ids])]
        if any(
            v.endswith(("合计", "小计", "总计", "合计数", "汇总", "小计金额"))
            or v.startswith(
                ("盘点签字", "盘点人签字", "合计数量", "初盘者签名", "盘点人签名")
            )
            for v in labels
        ):
            continue
        if any(header(row[j]) in ID for j in ids) and any(
            header(v) in SYS for v in row
        ):
            continue
        if all(
            empty(row[j]) for j in [sy, actual, hand, scan, inc, out] if j is not None
        ) and not any(j is not None and addr(j, n) in fm for j in [sy, actual]):
            continue
        if any(
            j is not None
            and re.match(
                r"^(?:SUBTOTAL|SUM)\([A-Z]+\d+:[A-Z]+\d+\)$", fm.get(addr(j, n), "")
            )
            for j in [sy, actual]
        ):
            if all(header(top[h][j]) in ("序号", "行号", "编号") for j in ids):
                continue
        s = take(sy)
        a = take(actual)
        received = take(inc) or 0
        sent = take(out) or 0
        if a is None and not by_hand and hand is not None:
            hv = take(hand)
            sv = take(scan)
            if hv is not None or sv is not None:
                a = (hv or 0) + (sv or 0)
        if s is None and a is None and not received and not sent:
            continue
        if not first:
            first = n
        last = n
        calc["rows_count"] += 1
        known[0] |= s is not None
        known[1] |= a is not None
        blanks[0] += s is None
        blanks[1] += a is None
        s = s or 0
        a = a or 0
        # 总数已经包含挂单的格式，不能二次扣加。仅对独立的挂单列调整差异。
        expression = fm.get(addr(actual, n), "") if actual is not None else ""
        used = set(re.findall(r"(?<![A-Z])([A-Z]{1,3})[0-9]+", expression))
        if inc is not None and letter(inc + 1) in used:
            received = 0
        if out is not None and letter(out + 1) in used:
            sent = 0
        pin += received
        pout += sent
        delta = a - s - received + sent
        tally[0] += s
        tally[1] += a
        tally[2 if delta > 0 else 3] += delta
        if delta and memos:
            lines = list(note_lines(row, memos))
            if lines:
                parts.extend(lines)
                evidence.append(
                    ([str(row[j] or "") for j in ids], s, a, received, sent, lines)
                )
    if not known[0]:
        problem("系统数量明细整列为空")
    if not known[1]:
        problem("实盘数量明细整列为空")
    if tally[1] - tally[0] - pin + pout != tally[2] + tally[3]:
        raise NeedsReview("明细盈亏平衡检查失败")
    calc.update(first=first, last=last, blanks=blanks, inbound=pin, outbound=pout)
    if not issues:
        calc["values"] = tally
        calc["note"] = concise(parts)
        if calc["note"]:
            # 只有同月、同仓、同一组差异明细才可复用已经整理的文字。
            raw = json.dumps(evidence, ensure_ascii=False, separators=(",", ":"))
            calc["note_key"] = hashlib.sha256(raw.encode("utf-8")).hexdigest()
            calc["note_rows"] = len(evidence)
    else:
        calc["issue"] = "，".join(issues)
        if all("整列为空" in s or "未识别" in s for s in issues):
            for j, ok in enumerate(known):
                if ok:
                    calc["values"][j] = tally[j]
    if len(calc["note"]) > 32000:
        raise NeedsReview("差异分析太长，请核对后分开投递")
    return calc


def corrected(item):
    """返回分表需要写入的四项及已知准确率公式的显示缓存。"""
    nums = item["values"]
    refs = item["cells"]
    if (
        len(refs) != 4
        or len(set(refs)) != 4
        or not all(re.fullmatch("[A-Z]{1,3}[1-9][0-9]*", s) for s in refs)
    ):
        raise NeedsReview("仓库分表四项坐标异常")
    if len(nums) != 4 or any(number(n) is None for n in nums):
        raise NeedsReview("四项复算不完整")
    amounts = dict(zip(refs, map(number, nums)))
    for ref, exp in item.get("rates", {}).items():
        if ref in amounts:
            continue
        # 仅计算模板中两种简单比率，不执行附件内的公式代码。
        for a, b in ((refs[2], refs[3]), (refs[3], refs[2])):
            for den in refs[:2]:
                if not amounts[den]:
                    continue
                if exp == f"1-ABS({a}+{b})/{den}":
                    amounts[ref] = 1 - abs(amounts[a] + amounts[b]) / amounts[den]
                if exp == f"1-({a}+ABS({b}))/{den}":
                    amounts[ref] = 1 - (amounts[a] + abs(amounts[b])) / amounts[den]
    return amounts


def describe(record):
    if not record.get("cells"):
        return ""
    if record.get("issue") and not record.get("manual"):
        return record["name"] + " " + record["issue"]
    diffs = []
    for label, a, b in zip(KEYS, record["submitted"], record["values"]):
        if a != b:
            diffs.append(label + " " + ("空" if a is None else str(a)) + "→" + str(b))
    mode = (
        "人工补齐"
        if record.get("manual")
        else "复算" + str(record["rows_count"]) + "行"
    )
    text = record["name"] + " " + mode
    if diffs:
        text += "，" + "，".join(diffs)
    if record.get("blanks", [0, 0])[1]:
        text += "，实盘空白按0计 " + str(record["blanks"][1]) + "行"
    return text
