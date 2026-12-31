import datetime as dt
from io import BytesIO

import openpyxl

from inbound import number


def previous(root, month):
    y, m = map(int, month.split("-"))
    y, m = (y, m - 1) if m > 1 else (y - 1, 12)
    p = root / "月度报告" / f"{y}年{m}月盘点报告.xlsx"
    if not p.exists() or p.with_name("~$" + p.name).exists():
        return None
    try:
        w = openpyxl.load_workbook(
            BytesIO(p.read_bytes()), read_only=True, data_only=True, keep_links=False
        )
        try:
            sh = w["汇总"]
            val = sh["N5"].value
            if (
                sh["I5"].value == m
                and str(y) + "年" in str(sh["A1"].value)
                and isinstance(val, (float, int))
            ):
                return val
        finally:
            w.close()
    except Exception:
        pass


def formulas(root, month):
    y, m = map(int, month.split("-"))
    test = ",".join("--ISNUMBER($" + c + "$7:$" + c + "$56)" for c in "JKLM")
    count = "SUMPRODUCT(" + test + ")"
    nums = ["=SUMPRODUCT(" + test + "," + c + "7:" + c + "56)" for c in "JKLM"]
    prior = previous(root, month)
    change = ""
    if prior is not None:
        v = format(float(prior), ".14g")
        change = (
            "&IF(ISNUMBER(N5),IF(ROUND((N5-("
            + v
            + '))*100,2)=0,"，与上月持平","，较上月"&IF(N5>('
            + v
            + '),"上升","下降")&TEXT(ABS(N5-('
            + v
            + '))*100,"0.00")&"个百分点")&"（上月为"&TEXT('
            + v
            + ',"0.00%")&"）","")'
        )
    main = (
        '=I5&"月已收盘点报告"&'
        + count
        + '&"个仓库，共"&COUNTA(B7:B56)&"个仓库。"&CHAR(10)&IF(ISNUMBER(N5),"相对准确率"&TEXT(N5,"0.00%"),"相对准确率暂无数据")'
        + change
        + '&"，"&O5&"个仓库达到库存准确率目标。"&IF('
        + count
        + '>COUNT(P7:P56),"另有"&('
        + count
        + '-COUNT(P7:P56))&"个仓库未计入达标考核。","")'
    )

    def listing(title, n, cond):
        seq = "&".join(
            "IF(" + cond.format(i) + ',"、"&B' + str(i) + ',"")' for i in range(7, 57)
        )
        return (
            '="'
            + title
            + '："&('
            + n
            + ')&"个"&IF(('
            + n
            + ")>0,CHAR(10)&MID("
            + seq
            + ',2,32767),"")'
        )

    below = listing(
        "准确率未达标", "COUNT(P7:P56)-SUM(P7:P56)", "AND(ISNUMBER(P{0}),P{0}=0)"
    )
    openlist = listing(
        "待收或待补全", "COUNTA(B7:B56)-" + count, 'AND(B{0}<>"",COUNT(J{0}:M{0})<4)'
    )
    return dict(year=y, period=m, totals=nums, foot=[main, below, openlist])


def timing_values(meta, orig, month):
    data = {}
    for letter, col, key in [("F", 5, "start"), ("G", 6, "end"), ("I", 8, "day")]:
        v = (meta or {}).get(key)
        if not v or orig[col] is not None:
            continue
        if key == "day":
            if v[:7] != month:
                continue
            data[letter] = (dt.date.fromisoformat(v) - dt.date(1899, 12, 30)).days
        else:
            t = dt.time.fromisoformat(v)
            data[letter] = (t.hour * 3600 + t.minute * 60 + t.second) / 86400.0
    return data


def verify_rollup(rows, raw, month):
    block = [r for r in rows[6:56] if r[1]]
    full = [r for r in block if all(number(v) is not None for v in r[9:13])]

    def flag(r):
        return len([v for v in r[9:13] if number(v) is not None]) == 4

    missing = [r[1] for r in block if not flag(r)]
    fail = [r[1] for r in full if r[15] == 0]
    passed = sum(r[15] == 1 for r in full)
    f1, f2, f3 = [str(rows[j][5] or "") for j in (57, 58, 59)]

    def output(label, names):
        return (
            label
            + "："
            + str(len(names))
            + "个"
            + (("\n" + "、".join(names)) if names else "")
        )

    if (
        not f1.startswith(
            f"{int(month[-2:])}月已收盘点报告{len(full)}个仓库，共{len(block)}个仓库。"
        )
        or f"，{passed}个仓库达到库存准确率目标。" not in f1
    ):
        raise ValueError("盘点结果说明未通过核验：" + f1[:90])
    if f2 != output("准确率未达标", fail) or f3 != output("待收或待补全", missing):
        raise ValueError("未达标、待收名单与汇总行不一致")
    if rows[4][8] != int(month[-2:]) or month[:4] + "年" not in str(rows[0][0]):
        raise ValueError("月度标题错误")
    if not all(str(raw[i][7]).startswith("=IF(COUNT(") for i in range(6, 56)):
        raise ValueError("缺少用时公式")
    for j in range(9, 13):
        if rows[4][j] != sum(r[j] for r in full):
            raise ValueError("四项合计校验未通过")
