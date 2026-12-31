"""为新安装生成本地月报、仓库清单和独立的虚构附件。"""

import argparse
import datetime as dt
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from books import BASE, dump, load, paths, snapshot, validate_month
from inbound import KEYS, clean
from pages import tabname
from rollup import formulas


def warehouse_names(root):
    """只在第一次创建模板时读取本地名单。"""
    file = root / "warehouses.txt"
    if not file.is_file():
        return ["示例仓01", "示例仓02", "示例仓03"]
    names = [
        s.strip()
        for s in file.read_text(encoding="utf-8-sig").splitlines()
        if s.strip()
    ]
    if not 1 <= len(names) <= 50:
        raise ValueError("warehouses.txt 需要 1 至 50 个仓名，每行一个。")
    keys = set()
    for name in names:
        key = clean(name)
        if (
            not key
            or key in keys
            or name[0] in "=+-@"
            or len(tabname(name).encode("utf-16-le")) > 62
        ):
            raise ValueError("请检查仓名是否为空、重复、过长或包含非法字符。")
        keys.add(key)
    return names


def style(cell, background, color="FFFFFF", size=11, bold=True):
    cell.fill = PatternFill("solid", fgColor=background)
    cell.font = Font(name="Microsoft YaHei", color=color, size=size, bold=bold)
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def serialize(book):
    stream = BytesIO()
    book.properties.creator = "Inventory Assistant"
    book.save(stream)
    book.close()
    return stream.getvalue()


def template(root, month, names):
    """按源程序所需的列布局新建模板。汇总只统计四个数都齐全的仓库。"""
    book = Workbook()
    sheet = book.active
    sheet.title = "汇总"
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "C7"
    summary = formulas(root, month)
    sheet.merge_cells("A1:R1")
    sheet["A1"] = f"{summary['year']}年{summary['period']}月份盘点报告"
    sheet.row_dimensions[1].height = 38
    style(sheet["A1"], "163451", size=17)
    sheet.merge_cells("A3:R3")
    sheet["A3"] = "仅统计四项齐全的仓库。系统总数为零的仓库不参与达标计算。"
    style(sheet["A3"], "ECF4FA", "28455D", bold=False)
    sheet.row_dimensions[3].height = 24
    for i, width in enumerate(
        [12, 21, 12, 12, 12, 13, 13, 13, 15, 14, 14, 14, 14, 16, 14, 14, 16, 50], 1
    ):
        sheet.column_dimensions[get_column_letter(i)].width = width
    headers = [
        "区域",
        "仓库",
        "仓库等级",
        "类别",
        "备注",
        "开始时间",
        "结束时间",
        "用时",
        "盘点日期",
        *KEYS,
        "相对准确率",
        "目标",
        "达标标记",
        "达标情况",
        "差异分析",
    ]
    sheet["A5"] = "合计"
    sheet["I5"] = summary["period"]
    sheet["I5"].number_format = '0" 月"'
    for j, formula in enumerate(summary["totals"], 10):
        sheet.cell(5, j, formula)
    sheet["N5"] = '=IF(J5>0,1-(L5-M5)/J5,"")'
    sheet["N5"].number_format = "0.00%"
    sheet["O5"] = "=SUM(P7:P56)"
    sheet["O5"].number_format = '0" 仓达标"'
    for j, label in enumerate(headers, 1):
        style(sheet.cell(5, j), "D7EFEA", "0B5549")
        style(sheet.cell(6, j, label), "275578")
    sheet.row_dimensions[5].height = 26
    sheet.row_dimensions[6].height = 28
    for r in range(7, 57):
        sheet[f"H{r}"] = f'=IF(COUNT(F{r}:G{r})=2,MOD(G{r}-F{r},1),"")'
        if r - 7 >= len(names):
            sheet.row_dimensions[r].hidden = True
            continue
        sheet[f"B{r}"] = names[r - 7]
        sheet[f"N{r}"] = f'=IF(AND(COUNT(J{r}:M{r})=4,J{r}>0),1-(L{r}-M{r})/J{r},"")'
        sheet[f"O{r}"] = 0.99
        sheet[f"P{r}"] = f'=IF(ISNUMBER(N{r}),--(N{r}>=O{r}),"")'
        sheet[f"Q{r}"] = f'=IF(ISNUMBER(P{r}),IF(P{r}=1,"达标","未达标"),"")'
        for col in "NO":
            sheet[f"{col}{r}"].number_format = "0.00%"
        for col in "FGH":
            sheet[f"{col}{r}"].number_format = "hh:mm:ss"
        sheet[f"I{r}"].number_format = "yyyy-mm-dd"
        sheet.row_dimensions[r].height = 27
        for cell in sheet[r]:
            style(cell, "F0F6FA" if r % 2 else "FFFFFF", "1D3749", bold=False)
    for row, formula in enumerate(summary["foot"], 58):
        sheet.merge_cells(start_row=row, start_column=6, end_row=row, end_column=18)
        style(sheet.cell(row, 6, formula), "ECF4FA", "254461", bold=False)
        sheet.row_dimensions[row].height = 48
    return serialize(book)


def sample(month):
    """数据由常量构造，故意让盘盈与盘亏同时出现。"""
    book = Workbook()
    sheet = book.active
    sheet.title = "示例仓01"
    sheet.append(["仓库", *KEYS, "盘点日期", "开始时间", "结束时间"])
    sheet.append(
        [
            sheet.title,
            30,
            31,
            2,
            -1,
            dt.date.fromisoformat(month + "-01"),
            dt.time(9, 10),
            dt.time(9, 45),
        ]
    )
    sheet.append([])
    sheet.append(["物料编码", "系统数量", "实盘数量", "差异原因"])
    sheet.append(["SKU-A", 10, 12, "演示盘盈"])
    sheet.append(["SKU-B", 20, 19, "演示盘亏"])
    for col in "ABCDEFGH":
        sheet.column_dimensions[col].width = 18
    for i in (1, 4):
        for cell in sheet[i]:
            if cell.value:
                style(cell, "275578")
        sheet.row_dimensions[i].height = 24
    return serialize(book)


def initialize(root=BASE, month=None):
    root = Path(root)
    for folder in ("已处理", "备份", "待确认", "记录", "待汇总", "月度报告", "模板"):
        (root / folder).mkdir(exist_ok=True, parents=True)
    config = root / "记录" / "月份.json"
    seed = root / "模板" / "月报.xlsx"
    if config.exists():
        return paths(root, validate_month(load(config)))
    if any((root / "月度报告").glob("*.xlsx")):
        raise ValueError("发现已有月报但缺少月份配置，请先从备份恢复配置。")
    month = validate_month(month or dt.date.today().strftime("%Y-%m"))
    if not seed.exists():
        content = template(root, month, warehouse_names(root))
        snapshot(content)
        with seed.open("xb") as stream:
            stream.write(content)
    data = seed.read_bytes()
    snapshot(data)
    path = paths(root, month)
    with path.open("xb") as stream:
        stream.write(data)
    (root / "记录" / "暂停").touch()
    dump(config, month)
    return path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--demo", action="store_true", help="另外生成一份虚构的仓库附件"
    )
    options = parser.parse_args()
    path = initialize()
    print(path)
    if options.demo:
        example = BASE / "示例仓01.xlsx"
        if example.exists():
            print(f"示例已存在，原文件保持不变。{example}")
            return
        with example.open("xb") as stream:
            stream.write(sample(load(BASE / "记录" / "月份.json")))
        print(example)


if __name__ == "__main__":
    main()
