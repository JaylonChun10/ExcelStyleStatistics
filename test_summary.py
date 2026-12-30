import unittest
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

from main import FUNC_MAP, default_output_path


class SummaryTests(unittest.TestCase):
    def test_compact_style_in_all_tabs(self):
        with TemporaryDirectory() as folder:
            source = Path(folder) / "订单.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.append(["颜色规格", "数量", "状态", "退款状态", "实称重量"])
            for spec, qty in [("雪花奇遇180*130", 1), ("雪花奇遇180*130", 2),
                              ("雪花奇遇150×100", 4), ("其他款180*130", 8)]:
                sheet.append([spec, qty, "发货中", "未申请退款", 0])
            book.save(source)
            for index, (name, summarize) in FUNC_MAP.items():
                for keyword in (None, "雪花奇遇"):
                    with self.subTest(tab=name, keyword=keyword):
                        path = Path(folder) / "输出.xlsx"
                        with redirect_stdout(StringIO()):
                            summarize(source, path, keyword)
                        result = load_workbook(path)
                        try:
                            expected = ["雪花奇遇"] if keyword else ["雪花奇遇", "其他款"]
                            self.assertCountEqual(result.sheetnames, expected)
                            rows = dict(row[:2] for row in result["雪花奇遇"].values)
                            self.assertEqual(rows["雪花奇遇180*130"], 3)
                            self.assertEqual(rows["雪花奇遇150×100"], 4)
                            self.assertEqual(rows["总计"], 7)
                        finally:
                            result.close()

    def test_minimum_per_style(self):
        with TemporaryDirectory() as folder:
            source = Path(folder) / "订单.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.append(["颜色及规格", "数量", "状态", "退款状态", "实称重量"])
            for style, qty in [("零款", 0), ("甲款", 1), ("乙款", 2), ("丙款", 3),
                               ("丁款", 5), ("戊款", 6), ("抵消款", 1), ("抵消款", -1)]:
                sheet.append([style + "-红色80x90", qty, "发货中", "未申请退款", 0])
            book.save(source)
            for index, name in [(2, "未发货款式统计"), (3, "未申退款式统计")]:
                label, summarize = FUNC_MAP[index]
                self.assertEqual(label, name)
                path = Path(default_output_path(source, index))
                self.assertIn(name, path.name)
                for keyword in (None, "款", "抵消款"):
                    with self.subTest(name=name, keyword=keyword):
                        with redirect_stdout(StringIO()) as log:
                            summarize(source, path, keyword)
                        self.assertIn(name, log.getvalue())
                        result = load_workbook(path, read_only=True)
                        try:
                            if keyword == "抵消款":
                                self.assertEqual(result.sheetnames, ["无符合条件款式"])
                                self.assertIn("达到 1", result.active["A1"].value)
                            else:
                                self.assertCountEqual(result.sheetnames, ["甲款", "乙款", "丙款", "丁款", "戊款"])
                        finally:
                            result.close()
