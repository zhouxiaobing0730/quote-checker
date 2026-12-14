import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from quote_check import number, run


class QuoteChecks(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.addCleanup(self.tmp.cleanup)

    def test_examples(self):
        sample = Path(__file__).parent / "examples"
        out = self.root / "out.xlsx"
        self.assertEqual(run(sample / "旧版报价.csv", sample / "新版报价.csv", out), (4, 2))
        with out.open("rb") as fp:
            wb = load_workbook(fp)
            values = list(wb["版本对比"].values)
            self.assertEqual(values[1][8], -2)
            self.assertAlmostEqual(values[1][11], 11.3)
            self.assertEqual(values[3][0], "移除")
            self.assertEqual(values[4][0], "新增")
            self.assertIn("1140", wb["待复核"]["D2"].value)

    def make_xlsx(self, name, *rows):
        path = self.root / name
        wb = Workbook()
        wb.active.title = "报价"
        wb.active.append(["模拟报价"])
        wb.active.append(["零件号", "零件名称", "表面处理", "数量", "含税单价（元）", "含税总价（元）"])
        for row in rows:
            wb.active.append(row)
        wb.save(path)
        return path

    def test_xlsx_duplicates_missing_formula_and_literal_output(self):
        old = self.make_xlsx("a.xlsx", ["X", "样品", "喷粉", 2, 10, 20],
                             ["X", "样品", "喷粉", 3, 10, 30],
                             ["Y", "外壳", "喷粉", 2, 10, "=D5*E5"])
        newer = self.root / "b.csv"
        with newer.open("w", encoding="utf-8-sig", newline="") as fp:
            writer = csv.writer(fp)
            writer.writerow(["零件号", "名称", "表面处理", "数量", "含税单价", "含税总价"])
            writer.writerows([["X", "样品", "喷粉", 1, 10, 10],
                              ["Y", "外壳", "喷粉", 2, 10, 20],
                              ["Z", "=1+2", "喷粉", 1, 10, 10]])
        out = self.root / "out.xlsx"
        self.assertEqual(run(old, newer, out, "报价"), (2, 4))
        with out.open("rb") as fp:
            wb = load_workbook(fp)
            self.assertIn("部分缺数", wb["版本对比"]["A2"].value)
            self.assertEqual(wb["版本对比"]["C3"].data_type, "s")
            self.assertEqual(wb["版本对比"]["C3"].value, "=1+2")
            self.assertTrue(any("公式没有缓存" in row[3] for row in list(wb["待复核"].values)[1:]))

    def test_original_not_overwritten(self):
        path = self.make_xlsx("a.xlsx")
        before = path.read_bytes()
        with self.assertRaisesRegex(ValueError, "输出文件已存在"):
            run(path, path, path)
        self.assertEqual(path.read_bytes(), before)

    def test_invalid_rate_and_malformed_number(self):
        for value in ("13", "105%", "1,5", "NaN", "Inf"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                number(value, True)


if __name__ == "__main__":
    unittest.main()
