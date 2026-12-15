from io import BytesIO
import unittest

from openpyxl import load_workbook

from ekg_parser import build_excel_bytes, parse_filenames, parse_pdf_filename


class TestEkgParser(unittest.TestCase):
    def test_sample_filenames(self) -> None:
        samples = [
            "EK_00006679_[20261214163631]_____[]_.pdf",
            "EK_00123456_[20261214095928]_____[]_.pdf",
            "EK_00234567_[20261214144116]_____[]_.pdf",
        ]
        records, errors = parse_filenames(samples)
        self.assertEqual(errors, [])
        self.assertEqual(len(records), 3)

        first = records[0]
        self.assertEqual(first.roc_date, "1151214")
        self.assertEqual(first.patient_id, "00006679")
        self.assertEqual(first.doctor_id, "10204")
        self.assertEqual(first.weekday_label, "星期一")

    def test_all_weekdays_doctor_mapping(self) -> None:
        # 2026-12-14 (Mon) ~ 2026-12-20 (Sun)
        expected = [
            ("20261214", "1151214", "10204", "星期一"),
            ("20261215", "1151215", "12318", "星期二"),
            ("20261216", "1151216", "16187", "星期三"),
            ("20261217", "1151217", "17257", "星期四"),
            ("20261218", "1151218", "17546", "星期五"),
            ("20261219", "1151219", "17588", "星期六"),
            ("20261220", "1151220", "17546", "星期日"),
        ]
        for ymd, roc, doc_id, weekday in expected:
            rec = parse_pdf_filename(f"EK_00001234_[{ymd}080000]_____[]_.pdf")
            self.assertEqual(rec.roc_date, roc)
            self.assertEqual(rec.doctor_id, doc_id)
            self.assertEqual(rec.weekday_label, weekday)

    def test_invalid_filename_reported(self) -> None:
        records, errors = parse_filenames(["random_file.pdf", "EK_001_[20260230120000].pdf"])
        self.assertEqual(records, [])
        self.assertEqual(len(errors), 2)

    def test_excel_output_preserves_leading_zeros(self) -> None:
        records, _ = parse_filenames(["EK_00006679_[20261214163631]_____[]_.pdf"])
        xlsx_bytes = build_excel_bytes(records)
        wb = load_workbook(BytesIO(xlsx_bytes))
        ws = wb.active

        self.assertEqual([ws["A1"].value, ws["B1"].value, ws["C1"].value], ["執行日", "病歷號", "入賬醫師"])
        self.assertEqual(ws["A2"].value, "1151214")
        self.assertEqual(ws["B2"].value, "00006679")
        self.assertEqual(ws["C2"].value, "10204")
        self.assertEqual(ws["B2"].number_format, "@")


if __name__ == "__main__":
    unittest.main()
