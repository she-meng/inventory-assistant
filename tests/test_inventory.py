"""与用户数据隔离。开启集成测试时仅处理临时目录中的合成工作簿。"""

import os
import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from books import paths, snapshot, start_month
from inbound import NeedsReview, number, parse
from pages import export_page
from recalc import corrected
from setup_data import initialize, sample

MONTH = "2030-05"


class TestInventory(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name)
        self.report = initialize(self.root, MONTH)
        self.initial = self.report.read_bytes()
        self.roster = snapshot(self.initial)[0]
        self.attachment = sample(MONTH)

    def test_fresh_install_and_reopen(self):
        self.assertEqual(len(self.roster), 3)
        self.assertTrue((self.root / "记录" / "暂停").is_file())
        self.assertEqual(initialize(self.root, "2031-01"), self.report)
        self.assertEqual(self.initial, self.report.read_bytes())

    def test_warehouse_config(self):
        base = self.root / "new"
        base.mkdir()
        config = base / "warehouses.txt"
        config.write_text("A-01\nA01\n", encoding="utf-8")
        with self.assertRaises(ValueError):
            initialize(base, MONTH)
        config.write_text("A-01\nB-02\n", encoding="utf-8")
        report = initialize(base, MONTH)
        self.assertEqual(list(snapshot(report.read_bytes())[0]), ["A-01", "B-02"])

    def test_detail_totals(self):
        (entry,) = parse(self.attachment, "示例仓01.xlsx", self.roster, MONTH)
        self.assertEqual(entry["values"], [30, 31, 2, -1])
        self.assertEqual(entry["rows_count"], 2)
        self.assertEqual(entry["issue"], "")
        self.assertEqual(entry["cells"], ["B2", "C2", "D2", "E2"])
        self.assertEqual(entry["timing"]["day"], "2030-05-01")
        _, signature, _ = export_page(
            self.attachment, entry["sheet"], updates=corrected(entry)
        )
        self.assertTrue(signature)

    def test_recount_instead_of_copied_totals(self):
        book = openpyxl.load_workbook(BytesIO(self.attachment))
        book.active["B2"] = 999
        book.active["E4"] = "入库挂单"
        book.active["E5"] = 1
        out = BytesIO()
        book.save(out)
        book.close()
        (record,) = parse(out.getvalue(), "示例仓01.xlsx", self.roster, MONTH)
        self.assertEqual(record["values"], [30, 31, 1, -1])

    def test_conflicting_warehouse(self):
        with self.assertRaises(NeedsReview):
            parse(self.attachment, "示例仓02.xlsx", self.roster, MONTH)

    def test_numeric_inputs(self):
        self.assertEqual(number("1,000.0"), 1000)
        self.assertEqual(number("(7)"), -7)
        self.assertIsNone(number(True))
        self.assertIsNone(number("2.5"))

    @unittest.skipUnless(
        os.name == "nt" and os.environ.get("RUN_EXCEL_TESTS") == "1",
        "需要 Windows 桌面 Excel 和 RUN_EXCEL_TESTS=1",
    )
    def test_excel_roundtrip(self):
        from worker import process

        incoming = self.root / "待汇总" / "示例仓01.xlsx"
        incoming.write_bytes(self.attachment)
        process(self.root, MONTH, [incoming])
        self.assertFalse(incoming.exists())
        self.assertTrue(list((self.root / "已处理").rglob("*.xlsx")))
        self.assertTrue(list((self.root / "备份").rglob("*.xlsx")))
        roster, _, tabs = snapshot(self.report.read_bytes())
        self.assertEqual(roster["示例仓01"]["values"], [30, 31, 2, -1])
        self.assertIn(("示例仓01", "visible"), tabs)
        saved = self.report.read_bytes()
        incoming.write_bytes(self.attachment)
        process(self.root, MONTH, [incoming])
        self.assertEqual(self.report.read_bytes(), saved)
        next_month = "2030-06"
        start_month(self.root, next_month)
        self.assertEqual(self.report.read_bytes(), saved)
        fresh, _, tabs = snapshot(paths(self.root, next_month).read_bytes())
        self.assertEqual(fresh["示例仓01"]["values"], [None] * 4)
        self.assertEqual(tabs, [("汇总", "visible")])


if __name__ == "__main__":
    unittest.main()
