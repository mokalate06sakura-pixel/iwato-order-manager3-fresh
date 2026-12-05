"""献ダテマンの右端の空き縦結合がある実帳票形状で見出し幅を検証する。"""
from datetime import date
from io import BytesIO
import unittest
from zipfile import ZipFile

import openpyxl
from openpyxl.styles import Alignment

from split_menu_daily import split_menu_daily, OUTPUT_TYPES
from test_menu_output_types import fixture


class HeadingFormatTests(unittest.TestCase):
    def test_right_edge_vertical_merge_does_not_block_heading_width(self):
        for stamps in (False, True):
            with self.subTest(stamps=stamps):
                book = openpyxl.load_workbook(BytesIO(fixture([date(2026, 12, 14)], stamp=stamps, select=True)))
                ws = book["献立"]
                ws.merge_cells("AJ1:AJ3")
                ws.row_dimensions[2].height = ws.row_dimensions[3].height = 95.16
                ws["A2"].alignment = Alignment(textRotation=255, horizontal="distributed", indent=2)
                data = BytesIO()
                book.save(data)
                book.close()
                for kind, config in OUTPUT_TYPES.items():
                    with self.subTest(kind=kind):
                        result, report = split_menu_daily(data.getvalue(), "献立", output_type=kind)
                        output = openpyxl.load_workbook(BytesIO(result))
                        for name in report["sheets"]:
                            target = output[name]
                            heading_rows = [r for r in range(1, target.max_row + 1)
                                            if str(target.cell(r, 1).value).startswith(("現場", "年月日"))]
                            self.assertEqual(len(heading_rows), 2)
                            for row in heading_rows:
                                span = next(m for m in target.merged_cells.ranges
                                            if m.min_col == 1 and m.min_row == m.max_row == row)
                                self.assertEqual(span.max_col, 26 if config["remove_iwato"] else 35)
                                self.assertLessEqual(target.row_dimensions[row].height, 24)
                                self.assertEqual(target.cell(row, 1).alignment.textRotation, 0)
                                self.assertEqual(target.cell(row, 1).alignment.horizontal, "left")
                                self.assertEqual(target.cell(row, 1).alignment.indent, 0)
                            merged = list(target.merged_cells.ranges)
                            for index, a in enumerate(merged):
                                for b in merged[index + 1:]:
                                    self.assertFalse(a.min_col <= b.max_col and b.min_col <= a.max_col
                                                     and a.min_row <= b.max_row and b.min_row <= a.max_row)
                        with ZipFile(BytesIO(data.getvalue())) as before, ZipFile(BytesIO(result)) as after:
                            for path in before.namelist():
                                if path.startswith(("xl/worksheets/", "xl/drawings/", "xl/media/")):
                                    self.assertEqual(before.read(path), after.read(path), path)
                        output.close()

    def test_other_header_values_and_formulas_are_not_overwritten(self):
        book = openpyxl.load_workbook(BytesIO(fixture([date(2026, 12, 14)])))
        ws = book["献立"]
        ws.merge_cells("AJ1:AJ3")
        ws["J2"] = "残す備考"
        ws["J3"] = "=1+2"
        data = BytesIO()
        book.save(data)
        book.close()
        result, report = split_menu_daily(data.getvalue(), "献立", output_type="normal")
        output = openpyxl.load_workbook(BytesIO(result))
        target = output[report["sheets"][0]]
        self.assertIn("A2:I2", str(target.merged_cells))
        self.assertIn("A3:I3", str(target.merged_cells))
        self.assertEqual(target["J2"].value, "残す備考")
        self.assertEqual(target["J3"].value, "=1+2")
        self.assertIn("AJ1:AJ3", str(target.merged_cells))
        output.close()


if __name__ == "__main__":
    unittest.main()
