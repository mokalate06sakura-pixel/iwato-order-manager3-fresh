"""用途別出力のデータ保護、期間、料理境界、印刷形状、元画像を検証する。"""
from datetime import date, timedelta
from collections import Counter
from io import BytesIO
from copy import copy
from pathlib import Path
import unittest
from zipfile import ZipFile

import openpyxl
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from split_menu_daily import inspect_menu, split_menu_daily, output_filename, OUTPUT_TYPES
from test_split_menu_daily import PNG, menu_fixture


def fixture(days, *, stamp=False, select=False, large=False, long=False, vertical=False):
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "献立"
    for col in range(1, 37):
        ws.column_dimensions[get_column_letter(col)].width = 5.75
    for index, day in enumerate(days):
        top = ws.max_row + 1 if index else 1
        ws.cell(top + 1, 1, "現場：いわと")
        ws.cell(top + 2, 1, f"年月日：{day.year}年{day.month}月{day.day}日")
        for col, label in zip((1, 10, 19, 28), ("いわと常食", "常食", "軟菜きざみ", "ブレンダー食")):
            ws.cell(top + 3, col, label)
            ws.merge_cells(start_row=top + 3, end_row=top + 3, start_column=col, end_column=col + 8)
        row = top + 4
        for meal in ("朝食", "昼食", "夕食"):
            ws.cell(row, 1, meal)
            row += 1
            for dish in range(4 if large else 2):
                for col in (1, 10, 19, 28):
                    ws.cell(row, col, f"■{meal}主菜{dish}")
                    ws.merge_cells(start_row=row, end_row=row, start_column=col, end_column=col + 8)
                row += 1
                for food in range((dish + 2) * (3 if large else 1)):
                    for col in (1, 10, 19, 28):
                        ws.cell(row, col, ("とても長い食品名（国産野菜・下処理済み）" * 2 if long and food == 0 else f"食材{food}"))
                        ws.merge_cells(start_row=row, end_row=row, start_column=col, end_column=col + 4)
                        ws.cell(row, col + 5, 123.5 + food)
                        ws.merge_cells(start_row=row, end_row=row, start_column=col + 5, end_column=col + 6)
                        ws.cell(row, col + 7, "12.345kg")
                        ws.merge_cells(start_row=row, end_row=row, start_column=col + 7, end_column=col + 8)
                    ws.row_dimensions[row].height = 16.5 + (20 if food == 1 and dish == 0 else 0)
                    row += 1
            if select and meal == "昼食":
                ws.cell(row, 10, "<B>")
                ws.cell(row + 1, 10, "■B主菜")
                ws.cell(row + 2, 10, "B専用食品")
                ws.cell(row + 2, 18, 777)
                row += 3
        ws.cell(row, 36, "末尾も保持")
        if vertical:
            ws.merge_cells(start_row=top + 6, end_row=top + 7, start_column=2, end_column=2)
        if stamp:
            image = Image(BytesIO(PNG))
            image.width, image.height = 420, 140
            ws.add_image(image, f"AH{top + 1}")
    for row in ws:
        for cell in row:
            cell.font = Font(name="ＭＳ Ｐゴシック", size=11, color="FFFF0000")
            cell.alignment = Alignment(vertical="center")
    ws["J7"].fill = PatternFill("solid", fgColor="FFFFFF00")
    buf = BytesIO()
    book.save(buf)
    return buf.getvalue()


class OutputTypeTests(unittest.TestCase):
    def generate(self, data, kind, **kwargs):
        result, report = split_menu_daily(data, "献立", output_type=kind, **kwargs)
        return openpyxl.load_workbook(BytesIO(result)), report, result

    def test_period_matrix_and_all_three_output_types(self):
        cases = [(date(2026, 12, 1), 1), (date(2026, 12, 1), 7), (date(2026, 12, 1), 31),
                 (date(2026, 12, 16), 10), (date(2026, 12, 28), 8), (date(2026, 12, 1), 14)]
        for start, count in cases:
            data = fixture([start + timedelta(days=i) for i in range(count)])
            self.assertEqual(len(inspect_menu(data, "献立")["dates"]), count)
            for kind, cfg in OUTPUT_TYPES.items():
                with self.subTest(start=start, count=count, kind=kind):
                    book, report, _ = self.generate(data, kind)
                    self.assertEqual(report["days"], count)
                    self.assertEqual(report["total_pages"], count * cfg["pages"])
                    for name, layout in zip(report["sheets"], report["layouts"]):
                        ws = book[name]
                        self.assertEqual(str(ws.page_setup.paperSize), "8")
                        self.assertEqual(ws.page_setup.orientation, cfg["orientation"])
                        self.assertEqual(ws.max_column, 27 if kind == "archive" else 36)
                        self.assertEqual(len(ws.col_breaks.brk), 0)
                        self.assertEqual(len(ws.row_breaks.brk), cfg["pages"] - 1)
                        self.assertLessEqual(max(layout["page_heights_points"]) * layout["scale_percent"] / 100,
                                             layout["printable_height_points"])
                        self.assertLessEqual(layout["width_points"] * layout["scale_percent"] / 100,
                                             layout["printable_width_points"])
                        if cfg["pages"] == 2:
                            self.assertFalse(ws.sheet_properties.pageSetUpPr.fitToPage)
                            self.assertEqual(ws.page_setup.scale, layout["scale_percent"])
                            self.assertFalse(ws.HeaderFooter.differentFirst)
                            self.assertFalse(ws.HeaderFooter.differentOddEven)
                            self.assertIn("上段 1/2", ws["A1"].value)
                            self.assertIn("下段 2/2", ws.cell(ws.row_breaks.brk[0].id + 1, 1).value)
                        else:
                            self.assertTrue(ws.sheet_properties.pageSetUpPr.fitToPage)
                            self.assertEqual((ws.page_setup.fitToWidth, ws.page_setup.fitToHeight), (1, 1))
                    book.close()

    def test_gaps_period_errors_rerun_and_year_names(self):
        days = [date(2026, 12, 30), date(2027, 1, 2), date(2027, 1, 4)]
        data = fixture(days, select=True)
        book, report, out = self.generate(data, "order", start_date="2026-12-31", end_date="2027-01-03")
        self.assertEqual(report["days"], 1)
        self.assertEqual(report["total_pages"], 3)
        self.assertEqual(report["sheets"], ["日別_2027年1月2日", "日別_2027年1月2日_B"])
        book.close()
        book, report, _ = self.generate(out, "normal", start_date=days[0], end_date=days[-1])
        self.assertEqual(report["old_sheets_removed"], 2)
        self.assertEqual(len([n for n in book.sheetnames if n.startswith("日別_")]), 6)
        self.assertEqual(len(set(book.sheetnames)), len(book.sheetnames))
        book.close()
        for start, end, message in [("2027-01-04", "2026-12-30", "開始日"),
                                    ("2027-02-01", "2027-02-03", "献立がありません")]:
            with self.assertRaisesRegex(ValueError, message):
                self.generate(data, "order", start_date=start, end_date=end)
        self.assertEqual(output_filename("archive", days[0], days[-1]), "保存用献立_A2縦_20261230-20270104.xlsx")

    def test_source_and_original_images_preserved_and_stamp_band(self):
        for kind in OUTPUT_TYPES:
            data = fixture([date(2026, 12, 1)], stamp=True, select=True)
            book, report, result = self.generate(data, kind)
            with ZipFile(BytesIO(data)) as before, ZipFile(BytesIO(result)) as after:
                for path in before.namelist():
                    if path.startswith(("xl/worksheets/", "xl/drawings/", "xl/media/")):
                        self.assertEqual(before.read(path), after.read(path), path)
            self.assertEqual(report["stamps_removed"], 0)
            self.assertEqual(report["additional_pages"], 1)
            original = openpyxl.load_workbook(BytesIO(data))
            def values(sheets, excluded=False):
                return Counter(c.value for sheet in sheets for row in sheet for c in row
                               if (not excluded or c.column > 9)
                               and (isinstance(c.value, (int, float)) or
                                    (isinstance(c.value, str) and c.value.startswith(("■", "食材", "B専用", "末尾")))))
            self.assertEqual(values([book[n] for n in report["sheets"]]),
                             values([original["献立"]], excluded=kind == "archive"))
            original.close()
            for name in report["sheets"]:
                ws = book[name]
                self.assertEqual(len(ws._images), int(kind == "archive"))
                if kind == "archive":
                    img = ws._images[0]
                    self.assertEqual(img.anchor._from.row, 0 if name.endswith("_B") else 1)
                    self.assertLessEqual(img.anchor.ext.cy / 12700, ws.row_dimensions[img.anchor._from.row + 1].height)
                original_row = 7 + int(kind == "archive") + int(kind != "normal" and not name.endswith("_B"))
                column = "A" if kind == "archive" else "J"
                self.assertEqual(ws[f"{column}{original_row}"].fill.fgColor.rgb,
                                 "FFFFFF00" if not name.endswith("_B") else "00000000")
            book.close()
        data = fixture([date(2026, 12, 1)])
        book, report, _ = self.generate(data, "archive")
        self.assertTrue(any("2026-12-01" in w and "承認スタンプ" in w for w in report["warnings"]))
        book.close()

    def test_multiple_original_stamps_have_separate_slots(self):
        data = fixture([date(2026, 12, 1)], stamp=True)
        original = openpyxl.load_workbook(BytesIO(data))
        image = Image(BytesIO(PNG))
        image.width, image.height = 400, 100
        original["献立"].add_image(image, "AI2")
        buf = BytesIO()
        original.save(buf)
        original.close()
        book, report, _ = self.generate(buf.getvalue(), "archive")
        self.assertEqual(report["stamp_copies"], 2)
        ws = book[report["sheets"][0]]
        self.assertEqual(len(ws._images), 2)
        self.assertNotEqual(ws._images[0].anchor._from.col, ws._images[1].anchor._from.col)
        self.assertTrue(all(i.anchor._from.row == 1 and i.anchor.ext.cy / 12700 <= 80 for i in ws._images))
        book.close()

    def test_long_names_many_rows_merges_and_dish_safety(self):
        data = fixture([date(2026, 12, 1)], large=True, long=True)
        for kind in OUTPUT_TYPES:
            book, report, _ = self.generate(data, kind)
            ws = book[report["sheets"][0]]
            self.assertIn("末尾も保持", [c.value for row in ws for c in row])
            self.assertTrue(any(d.height and d.height > 36 for d in ws.row_dimensions.values()))
            for brk in ws.row_breaks.brk:
                for area in ws.merged_cells.ranges:
                    self.assertFalse(area.min_row <= brk.id < area.max_row)
                for col in range(1, ws.max_column + 1, 9):
                    starts = [r for r in range(1, ws.max_row + 1) if str(ws.cell(r, col).value).startswith("■")]
                    meals = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value in ("朝食", "昼食", "夕食")]
                    for i, start in enumerate(starts):
                        end = min([r for r in starts[i+1:] + meals if r > start] or [ws.max_row + 1]) - 1
                        while end > start and "下段 2/2" in str(ws.cell(end, 1).value):
                            end -= 1
                        self.assertFalse(start <= brk.id < end)
            book.close()

    def test_formula_dependencies_and_colour_are_retained(self):
        data = fixture([date(2026, 12, 1)], stamp=True)
        wb = openpyxl.load_workbook(BytesIO(data))
        ws = wb["献立"]
        ws["O7"] = "=SUM($J$7,Q7,A7,'献立'!AJ7)"
        buf = BytesIO()
        wb.save(buf)
        book, report, _ = self.generate(buf.getvalue(), "archive")
        ws = book[report["sheets"][0]]
        self.assertEqual(ws["F9"].value, "=SUM($A$9,H9,'献立'!A7,'献立'!AJ7)")
        self.assertEqual(ws["A9"].font.color.rgb, "FFFF0000")
        self.assertTrue(ws["A9"].alignment.wrapText)
        book.close()

    def test_vertical_merge_is_never_split(self):
        # 異なる行高で単純な行数の半分を採らず、結合の中を避ける。
        data = menu_fixture()
        wb = openpyxl.load_workbook(BytesIO(data))
        ws = wb["月間献立"]
        ws.merge_cells("T6:T8")
        ws.row_dimensions[6].height = 130
        buf = BytesIO()
        wb.save(buf)
        result, report = split_menu_daily(buf.getvalue(), "月間献立", output_type="order")
        book = openpyxl.load_workbook(BytesIO(result))
        for name in report["sheets"]:
            ws = book[name]
            for brk in ws.row_breaks.brk:
                for area in ws.merged_cells.ranges:
                    self.assertFalse(area.min_row <= brk.id < area.max_row)
        book.close()


if __name__ == "__main__":
    unittest.main()
