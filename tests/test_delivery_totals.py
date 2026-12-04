import sys
import unittest
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Font

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server" / "engine"))
import build_ora_report as report


class DeliveryTotalsTest(unittest.TestCase):
    def test_weighted_total_and_delivery_formatting(self):
        current = Workbook()
        ws = current.active
        ws.title = "用户体验-配送"
        previous = Workbook()
        prev = previous.active
        prev.title = ws.title
        for sheet in (ws, prev):
            for row, name, mt_id, ele_id in ((3, "门店A", "m1", "e1"), (4, "门店B", "m2", "e2")):
                sheet.cell(row, 2, name)
                sheet.cell(row, 3, ele_id)
                sheet.cell(row, 4, mt_id)
        prev.cell(5, 2, "总计")
        prev.cell(5, 8, 30.0)
        prev.cell(5, 15, 25.0)
        ws.cell(4, 8).font = Font(size=11)
        ws.conditional_formatting.add("G3:G20", Rule(type="duplicateValues"))
        ws.conditional_formatting.add("C3:C4", Rule(type="duplicateValues"))

        report.ensure_delivery_total_row(ws)
        report.fill_delivery_values(
            current, previous,
            {"S1": 20.0, "S2": 40.0}, {"S1": 60.0, "S2": 20.0},
            {"S1": 100, "S2": 300}, {"S1": 10, "S2": 30},
            {"m1": "S1", "m2": "S2"}, {"e1": "S1", "e2": "S2"},
        )
        report.apply_total_row_bold(current)

        self.assertEqual(ws["B5"].value, "总计")
        self.assertAlmostEqual(ws["H5"].value, 35.0)
        self.assertAlmostEqual(ws["I5"].value, 30.0)
        self.assertAlmostEqual(ws["J5"].value, 5.0)
        self.assertAlmostEqual(ws["O5"].value, 30.0)
        self.assertAlmostEqual(ws["P5"].value, 25.0)
        self.assertAlmostEqual(ws["Q5"].value, 5.0)
        self.assertTrue(all(ws.cell(5, col).font.bold for col in (2, 8, 9, 10, 15, 16, 17)))
        self.assertEqual(ws["H4"].font.sz, ws["H3"].font.sz)
        self.assertEqual(ws["H5"].number_format, "0.00")
        self.assertFalse(any(
            rule.type == "duplicateValues"
            for area in ws.conditional_formatting
            if any(r.min_col <= 7 <= r.max_col for r in area.sqref.ranges)
            for rule in ws.conditional_formatting._cf_rules[area]
        ))
        self.assertTrue(any(
            rule.type == "duplicateValues"
            for area in ws.conditional_formatting
            if any(r.min_col <= 3 <= r.max_col for r in area.sqref.ranges)
            for rule in ws.conditional_formatting._cf_rules[area]
        ))


if __name__ == "__main__":
    unittest.main()
