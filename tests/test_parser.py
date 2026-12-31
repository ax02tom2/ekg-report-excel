from datetime import date
from io import BytesIO
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import MagicMock, patch
from urllib.error import HTTPError

from openpyxl import load_workbook

from ekg_parser import (
    EXCEL_COLUMNS,
    SubstituteDoctor,
    apply_order_date,
    build_excel_bytes,
    parse_filenames,
    parse_order_date,
    parse_pdf_filename,
)
from schedule_store import (
    ScheduleConflictError,
    authenticate_schedule_user,
    build_history_entry,
    expand_date_range,
    load_schedule,
    load_schedule_users,
    save_schedule,
)


class TestEkgParser(unittest.TestCase):
    def test_sample_filenames_default_blank_order_date(self) -> None:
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
        self.assertEqual(first.order_roc_date, "")
        self.assertEqual(first.doctor_id, "")
        self.assertEqual(first.exec_weekday_label, "星期一")

    def test_all_weekdays_doctor_mapping_by_order_date(self) -> None:
        # 2026-12-14 (Mon) ~ 2026-12-20 (Sun)
        expected = [
            ("2026-12-14", "1151214", "10204", "星期一"),
            ("2026-12-15", "1151215", "12318", "星期二"),
            ("2026-12-16", "1151216", "16187", "星期三"),
            ("2026-12-17", "1151217", "17257", "星期四"),
            ("2026-12-18", "1151218", "17546", "星期五"),
            ("2026-12-19", "1151219", "17588", "星期六"),
            ("2026-12-20", "1151220", "17546", "星期日"),
        ]
        # 執行日固定為週一 20261214，驗證入賬醫師完全依「開單日」決定
        base = parse_pdf_filename("EK_00001234_[20261214080000]_____[]_.pdf")
        for iso_order, roc_order, doc_id, weekday in expected:
            updated = apply_order_date(base, iso_order)
            self.assertEqual(updated.roc_date, "1151214")
            self.assertEqual(updated.order_roc_date, roc_order)
            self.assertEqual(updated.doctor_id, doc_id)
            self.assertEqual(updated.weekday_label, weekday)
            self.assertFalse(updated.is_substitute)
            self.assertEqual(updated.order_date_error, "")

    def test_parse_order_date_formats(self) -> None:
        self.assertEqual(parse_order_date(""), (None, ""))
        self.assertEqual(parse_order_date(None), (None, ""))
        self.assertEqual(parse_order_date("1151214"), (date(2026, 12, 14), "1151214"))
        self.assertEqual(parse_order_date("115/12/14"), (date(2026, 12, 14), "1151214"))
        self.assertEqual(parse_order_date("2026-12-14"), (date(2026, 12, 14), "1151214"))
        self.assertEqual(parse_order_date("20261214"), (date(2026, 12, 14), "1151214"))
        self.assertEqual(parse_order_date(date(2026, 12, 14)), (date(2026, 12, 14), "1151214"))

    def test_substitute_doctor_override(self) -> None:
        subs = {
            "2026-12-16": SubstituteDoctor(doctor_id="10204", doctor_name="宋立勤", note="原醫師請假")
        }
        base = parse_pdf_filename("EK_00006679_[20261214163631]_____[]_.pdf")

        # 開單日有設定代班 -> 改代班醫師
        sub_rec = apply_order_date(base, "1151216", substitutes=subs)
        self.assertEqual(sub_rec.order_roc_date, "1151216")
        self.assertEqual(sub_rec.doctor_id, "10204")
        self.assertEqual(sub_rec.doctor_name, "宋立勤")
        self.assertTrue(sub_rec.is_substitute)

        # 開單日沒設定代班 -> 原值班醫師（週四邱淳志 17257）
        normal_rec = apply_order_date(base, "1151217", substitutes=subs)
        self.assertEqual(normal_rec.doctor_id, "17257")
        self.assertEqual(normal_rec.doctor_name, "邱淳志")
        self.assertFalse(normal_rec.is_substitute)

    def test_invalid_filename_reported(self) -> None:
        records, errors = parse_filenames(["random_file.pdf", "EK_001_[20260230120000].pdf"])
        self.assertEqual(records, [])
        self.assertEqual(len(errors), 2)

    def test_invalid_order_date_marks_error_and_blanks_excel(self) -> None:
        base = parse_pdf_filename("EK_00006679_[20261214163631]_____[]_.pdf")
        bad = apply_order_date(base, "1150230")
        self.assertNotEqual(bad.order_date_error, "")
        self.assertEqual(bad.doctor_id, "")

        xlsx_bytes = build_excel_bytes([bad])
        wb = load_workbook(BytesIO(xlsx_bytes))
        ws = wb.active
        self.assertEqual(ws["C2"].value or "", "")
        self.assertEqual(ws["D2"].value or "", "")
        self.assertEqual(ws["E2"].value or "", "")

    def test_excel_output_five_columns_and_leading_zeros(self) -> None:
        base = parse_pdf_filename("EK_00006679_[20261214163631]_____[]_.pdf")
        rec = apply_order_date(base, "1151216")  # 週三 -> 16187
        xlsx_bytes = build_excel_bytes([rec])
        wb = load_workbook(BytesIO(xlsx_bytes))
        ws = wb.active

        self.assertEqual(
            [ws["A1"].value, ws["B1"].value, ws["C1"].value, ws["D1"].value, ws["E1"].value],
            EXCEL_COLUMNS,
        )
        self.assertEqual(ws["A2"].value, "1151214")
        self.assertEqual(ws["B2"].value, "00006679")
        self.assertEqual(ws["C2"].value, "1151216")
        self.assertEqual(ws["D2"].value, "16187")
        self.assertEqual(ws["E2"].value, "林中行")
        self.assertEqual(ws["B2"].number_format, "@")
        self.assertEqual(ws["C2"].number_format, "@")
        self.assertEqual(ws["D2"].number_format, "@")
        self.assertEqual(ws["E2"].number_format, "@")
        self.assertEqual(ws.auto_filter.ref, "A1:E2")

    def test_excel_output_uses_substitute_doctor_name(self) -> None:
        subs = {"2026-12-16": SubstituteDoctor(doctor_id="99999", doctor_name="測試代班")}
        base = parse_pdf_filename("EK_00006679_[20261214163631]_____[]_.pdf")
        rec = apply_order_date(base, "1151216", substitutes=subs)
        ws = load_workbook(BytesIO(build_excel_bytes([rec]))).active
        self.assertEqual(ws["D2"].value, "99999")
        self.assertEqual(ws["E2"].value, "測試代班")


class TestScheduleStore(unittest.TestCase):
    def test_local_save_and_load_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = Path(tmpdir)
            empty_res = load_schedule(secrets={}, local_base_dir=base)
            self.assertEqual(empty_res.backend, "local")
            self.assertEqual(empty_res.substitutes, {})

            subs = {
                "2026-12-18": SubstituteDoctor(
                    doctor_id="10204", doctor_name="宋立勤", note="原醫師休假"
                )
            }
            entry = build_history_entry(
                actor="A12345",
                action="設定代班",
                date_list=["2026-12-18"],
                detail="改為 宋立勤（10204）",
            )
            saved = save_schedule(subs, secrets={}, local_base_dir=base, new_history_entry=entry)
            self.assertEqual(saved.backend, "local")
            self.assertEqual(len(saved.history), 1)
            self.assertEqual(saved.history[0].actor, "A12345")

            reloaded = load_schedule(secrets={}, local_base_dir=base)
            self.assertEqual(reloaded.substitutes, subs)
            self.assertEqual(len(reloaded.history), 1)
            self.assertEqual(reloaded.history[0].action, "設定代班")

    def test_multi_user_auth_formats(self) -> None:
        secrets = {
            "schedule_users": {
                "A12345": "A12345",
                "B67890": {"name": "林護理師", "password": "secret_pw"},
            }
        }
        users = load_schedule_users(secrets)
        self.assertEqual(
            authenticate_schedule_user("A12345", "A12345", users),
            "A12345",
        )
        self.assertEqual(
            authenticate_schedule_user("B67890", "secret_pw", users),
            "林護理師（B67890）",
        )
        self.assertIsNone(authenticate_schedule_user("A12345", "wrong", users))
        self.assertIsNone(authenticate_schedule_user("UNKNOWN", "A12345", users))

    def test_expand_date_range(self) -> None:
        dates = expand_date_range(date(2026, 12, 18), date(2026, 12, 20))
        self.assertEqual(dates, ["2026-12-18", "2026-12-19", "2026-12-20"])

    def test_github_load_404_returns_empty(self) -> None:
        secrets = {
            "GITHUB_TOKEN": "ghp_dummy_token_for_test",
            "GITHUB_REPO": "ax02tom2/ekg-report-excel",
        }
        err_404 = HTTPError(
            url="https://api.github.com/repos/ax02tom2/ekg-report-excel/contents/data/substitute_schedule.json",
            code=404,
            msg="Not Found",
            hdrs=None,
            fp=None,
        )
        with patch("schedule_store.urlopen", side_effect=err_404):
            res = load_schedule(secrets=secrets)
            self.assertEqual(res.backend, "github")
            self.assertEqual(res.substitutes, {})
            self.assertIsNone(res.sha)

    def test_github_save_conflict_raises(self) -> None:
        secrets = {
            "GITHUB_TOKEN": "ghp_dummy_token_for_test",
            "GITHUB_REPO": "ax02tom2/ekg-report-excel",
        }
        err_409 = HTTPError(
            url="https://api.github.com/repos/ax02tom2/ekg-report-excel/contents/data/substitute_schedule.json",
            code=409,
            msg="Conflict",
            hdrs=None,
            fp=None,
        )
        with patch("schedule_store.urlopen", side_effect=err_409):
            with self.assertRaises(ScheduleConflictError):
                save_schedule({}, secrets=secrets, expected_sha="oldsha")

    def test_github_save_success(self) -> None:
        secrets = {
            "GITHUB_TOKEN": "ghp_dummy_token_for_test",
            "GITHUB_REPO": "ax02tom2/ekg-report-excel",
        }
        fake_resp = MagicMock()
        fake_resp.__enter__.return_value = fake_resp
        fake_resp.read.return_value = json.dumps({"content": {"sha": "newsha123"}}).encode("utf-8")

        subs = {"2026-12-21": SubstituteDoctor(doctor_id="12318", doctor_name="高白風")}
        with patch("schedule_store.urlopen", return_value=fake_resp):
            res = save_schedule(subs, secrets=secrets, expected_sha="oldsha")
            self.assertEqual(res.backend, "github")
            self.assertEqual(res.sha, "newsha123")
            self.assertEqual(res.substitutes, subs)


if __name__ == "__main__":
    unittest.main()
