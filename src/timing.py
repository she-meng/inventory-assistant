"""从盘点报告表头提取有依据的时间。仅写回当前报告月的日期。"""

import datetime as dt
import re
import unicodedata


def norm(v):
    return (
        unicodedata.normalize("NFKC", str(v or ""))
        .strip()
        .replace(" ", "")
        .replace("\u3000", "")
    )


DATE = re.compile(r"(?<!\d)(20\d\d)[年./-](\d{1,2})[月./-](\d{1,2})(?:日|号|(?!\d))")
CLOCK = re.compile(
    r"(?<![\d./])(?P<amp>上午|下午|晚上|中午)?(?P<h>\d{1,2})(?:(?:[:.](?P<m>\d{2})(?::(?P<s>\d{2}))?[点分]?)|(?:点|时)(?:(?P<z>\d{1,2})分?|(?P<half>半))?)(?![\d./:])"
)
BETWEEN = r"[-~至到—–－～]+"


def read_date(v, m):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 36000 < v < 80000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    z = DATE.search(
        re.sub(
            r"(?<=\d)\s+(?=\d{1,2}:)",
            "日",
            unicodedata.normalize("NFKC", str(v or "")).strip(),
        ).replace(" ", "")
    )
    try:
        if z:
            return dt.date(*map(int, z.groups()))
        z = re.fullmatch(r"(\d{1,2})[月./-](\d{1,2})日?", norm(v))
        if z and isinstance(v, str):
            return dt.date(int(m[:4]), *map(int, z.groups()))
    except ValueError:
        pass


def decode(t):
    h = int(t["h"])
    if t["amp"] in ("下午", "晚上", "中午") and h < 12:
        h += 12
    if t["amp"] == "上午" and h == 12:
        h = 0
    try:
        return dt.time(
            h, 30 if t["half"] else int(t["m"] or t["z"] or 0), int(t["s"] or 0)
        ).isoformat()
    except ValueError:
        return None


def clockval(v):
    if isinstance(v, dt.datetime):
        v = v.time()
    if isinstance(v, dt.time):
        return v.replace(microsecond=0).isoformat()
    if isinstance(v, (int, float)) and 0 <= v < 1:
        return (
            (dt.datetime.min + dt.timedelta(seconds=round(v * 86400)))
            .time()
            .isoformat()
        )
    t = CLOCK.fullmatch(norm(v))
    if t:
        return decode(t)


def time_info(rows, i, k, month):
    head = rows[i]
    val = rows[k]
    dates = []
    starts = []
    ends = []
    messages = []
    typed = set()

    def mark(v):
        d = read_date(v, month)
        if d and d not in dates:
            dates.append(d)

    for col, field in enumerate(head):
        label = re.sub(r"\s+", "", norm(field)).strip(":")
        v = val[col]
        if label in ("盘点日期", "盘点日", "日期", "实盘日期", "盘点年月日"):
            mark(v)
        if label in ("盘点开始时间", "开始时间", "开始盘点时间", "起始时间"):
            starts.append(clockval(v))
            typed.add(col)
        if label in ("盘点结束时间", "结束时间", "结束盘点时间", "截止时间"):
            ends.append(clockval(v))
            typed.add(col)
    for ri, row in enumerate(rows[: k + 1]):
        for j, v in enumerate(row):
            if not isinstance(v, str) or (ri == k and j in typed):
                continue
            s = norm(re.sub(r"(?<=\d)\s+(?=\d{1,2}[:：])", "日", v))
            if "盘点日期" in s:
                mark(s)
                if (
                    s.rstrip(":") == "盘点日期"
                    and j + 1 < len(row)
                    and norm(row[j + 1]) not in ("系统总数", "系统数量")
                    and j >= 5
                ):
                    if DATE.fullmatch(norm(row[j + 1])):
                        mark(row[j + 1])
            timed = bool(
                DATE.search(s) or re.search("时间|开始|结束|上午|下午|点|时", s)
            )
            txt = DATE.sub(" ", s).strip()
            times = list(CLOCK.finditer(txt))
            if not times:
                continue
            a = times[0]
            if len(times) >= 2 and re.fullmatch(
                BETWEEN, txt[a.end() : times[1].start()]
            ):
                b = times[1]
                if not timed and ":" not in txt:
                    continue
                endval = decode(b)
                if (
                    endval
                    and a["amp"] in ("下午", "中午", "晚上")
                    and not b["amp"]
                    and 1 <= int(b["h"]) < 12
                    and int(b["h"]) >= int(a["h"]) % 12
                ):
                    endval = str(12 + int(b["h"])) + endval[2:]
                starts.append(decode(a))
                ends.append(endval)
            elif len(times) == 1 and (timed or re.match(BETWEEN, txt[a.end() :])):
                if not (
                    DATE.search(s)
                    or re.search("时间|开始|结束|截止", txt)
                    or CLOCK.fullmatch(txt)
                    or re.match(BETWEEN, txt[a.end() :])
                ):
                    continue
                if "结束" in txt or "截止" in txt:
                    ends.append(decode(a))
                elif timed or ":" in a.group():
                    starts.append(decode(a))
                    if re.match(BETWEEN, txt[a.end() :]):
                        messages.append("结束时间格式不清")
    curr = [d.isoformat() for d in dates if d.isoformat()[:7] == month]
    if dates and not curr:
        messages.append("盘点日期与当前月份不符")
    if len(curr) > 1:
        messages.append("盘点日期有多种写法，采用汇总行日期")

    def one(seq, tag):
        seq = list(dict.fromkeys(v for v in seq if v is not None))
        if len(seq) > 1:
            messages.append(tag + "有冲突")
        if len(seq) == 1:
            return seq[0]

    out = dict(
        day=curr[0] if curr else None,
        start=one(starts, "开始时间"),
        end=one(ends, "结束时间"),
    )
    out["hint"] = "，".join(dict.fromkeys(messages))
    return out


def readable(t):
    if not t:
        return ""
    return "  ".join(
        x
        for x in [
            t.get("day"),
            (t.get("start") or "")[:5] and "起 " + t["start"][:5],
            (t.get("end") or "")[:5] and "止 " + t["end"][:5],
            t.get("hint"),
        ]
        if x
    )
