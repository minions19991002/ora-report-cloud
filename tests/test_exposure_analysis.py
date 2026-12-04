import sys
import unittest
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server" / "engine"))
import build_ora_report as report


class ExposureAnalysisTest(unittest.TestCase):
    def test_promotion_exposure_supplies_both_periods(self):
        book = Workbook()
        sheet = book.create_sheet("双平台推广")
        for title_row, title, name, current, previous in (
            (1, "美团:", "测试店", (80, 20), (100, 30)),
            (7, "饿了么:", "测试店", (40, 10), (50, 15)),
        ):
            sheet.cell(title_row, 1, title)
            header = title_row + 2
            sheet.cell(header, 2, "推广消耗")
            for col, value in ((8, "总曝光次数"), (10, "推广曝光次数"),
                               (18, "总曝光次数"), (20, "推广曝光次数")):
                sheet.cell(header, col, value)
            data = header + 1
            sheet.cell(data, 1, name)
            for col, value in ((8, current[0]), (10, current[1]),
                               (18, previous[0]), (20, previous[1])):
                sheet.cell(data, col, value)
            sheet.cell(data + 1, 1, "总计")

        exposure = report.promotion_exposure_by_store(book)
        current = {scope: {"exp_people": 90, "exp_count": None, "paid_exp": None}
                   for scope in ("total", "mt", "ele")}
        previous = {scope: {"exp_people": 100, "exp_count": None, "paid_exp": None}
                    for scope in ("total", "mt", "ele")}
        report.apply_promotion_exposure(current, exposure["current"], "测试店")
        report.apply_promotion_exposure(previous, exposure["previous"], "测试店")
        self.assertEqual(current["total"]["exp_count"], 120)
        self.assertEqual(previous["total"]["paid_exp"], 45)
        self.assertIn("总曝光次数下滑", report.exposure_phrase(current["mt"], previous["mt"]))
        self.assertNotIn("持平", report.exposure_phrase(current["total"], previous["total"]))

    def test_missing_detail_does_not_claim_flat_exposure(self):
        phrase = report.exposure_phrase(
            {"exp_people": 90, "exp_count": None, "paid_exp": None},
            {"exp_people": 100, "exp_count": None, "paid_exp": None},
        )
        self.assertNotIn("持平", phrase)
        self.assertNotIn("总曝光次数", phrase)


if __name__ == "__main__":
    unittest.main()
