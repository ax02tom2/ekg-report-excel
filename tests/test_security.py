from datetime import date
from io import BytesIO
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from urllib.error import HTTPError

from openpyxl import load_workbook

from ekg_parser import (
    ParsedRecord,
    build_excel_bytes,
    parse_pdf_filename,
    sanitize_download_filename,
    sanitize_excel_cell,
    validate_doctor_id,
    validate_doctor_name,
    validate_note,
)
from schedule_store import (
    MAX_BATCH_RANGE_DAYS,
    MAX_HISTORY_ENTRIES,
    MAX_SCHEDULE_ENTRIES,
    ScheduleStoreError,
    _build_github_contents_url,
    _resolve_local_file,
    authenticate_schedule_account,
    authenticate_schedule_user,
    build_history_entry,
    delete_history_entries,
    expand_date_range,
    load_github_config,
    load_schedule,
    load_schedule_users,
    parse_schedule_json,
    validate_github_branch,
    validate_github_repo,
    validate_history_list,
    validate_schedule_rel_path,
    validate_substitutes_map,
    verify_admin_password,
)


class TestSecurityControls(unittest.TestCase):
    def test_excel_formula_injection_neutralized(self) -> None:
        dangerous = [
            "=CMD|' /C calc'!A0",
            "+1+1",
            "-2+3",
            "@SUM(A1:A2)",
            "\t=1+1",
            "\r=HYPERLINK(\"http://evil.example\")",
        ]
        for payload in dangerous:
            sanitized = sanitize_excel_cell(payload)
            self.assertFalse(
                sanitized.startswith(("=", "+", "-", "@", "\t", "\r", "\n")),
                f"Failed to neutralize: {payload!r} -> {sanitized!r}",
            )

        # 確認寫入 Excel 的值已受保護
        rec = ParsedRecord(
            filename="EK_00001234_[20261214080000].pdf",
            roc_date="1151214",
            patient_id="00001234",
            order_roc_date="=1+1",
            doctor_id="+CMD",
            weekday_label="星期一",
            doctor_name="測試",
            gregorian_date="2026-12-14",
            timestamp="20261214080000",
        )
        wb = load_workbook(BytesIO(build_excel_bytes([rec])))
        ws = wb.active
        self.assertTrue(str(ws["C2"].value).startswith("'"))
        self.assertTrue(str(ws["D2"].value).startswith("'"))

    def test_doctor_input_validation_blocks_xss_and_injection(self) -> None:
        for bad_id in ["", "=10204", "-10204", "+10204", "@10204", "10204<script>", "10204;DROP", "a" * 21]:
            with self.assertRaises(ValueError):
                validate_doctor_id(bad_id)

        for bad_name in ["", "<script>alert(1)</script>", "=evil", "張三\" onclick", "名" * 31, "張\n三"]:
            with self.assertRaises(ValueError):
                validate_doctor_name(bad_name)

        for bad_note in ["<img src=x onerror=alert(1)>", "備註\x00注入", "字" * 61]:
            with self.assertRaises(ValueError):
                validate_note(bad_note)

    def test_filename_validation_blocks_traversal_and_non_pdf(self) -> None:
        with self.assertRaises(ValueError):
            parse_pdf_filename("../../etc/passwd")
        with self.assertRaises(ValueError):
            parse_pdf_filename("EK_00006679_[20261214163631].exe")
        with self.assertRaises(ValueError):
            parse_pdf_filename("EK_00006679_[20261214163631]\x00.pdf")
        with self.assertRaises(ValueError):
            parse_pdf_filename("EK_" + "0" * 260 + "_[20261214163631].pdf")

        # 含路徑前綴的合法 PDF 檔名僅取純檔名，不保留路徑
        rec = parse_pdf_filename(r"..\..\secret\EK_00006679_[20261214163631]_____[]_.pdf")
        self.assertEqual(rec.filename, "EK_00006679_[20261214163631]_____[]_.pdf")

    def test_download_filename_sanitized(self) -> None:
        self.assertEqual(
            sanitize_download_filename("../../evil\r\nname?.xlsx"),
            "evilname_.xlsx",
        )
        self.assertEqual(sanitize_download_filename(".."), "EKG門診報表.xlsx")

    def test_schedule_path_traversal_blocked(self) -> None:
        for bad_path in [
            "../secrets.json",
            "data/../../etc/passwd.json",
            "/etc/passwd.json",
            r"data\substitute_schedule.json",
            "data/schedule.py",
            "data//schedule.json",
        ]:
            with self.assertRaises(ValueError):
                validate_schedule_rel_path(bad_path)

        with tempfile.TemporaryDirectory() as tmpdir:
            base = Path(tmpdir)
            resolved = _resolve_local_file(base, "data/substitute_schedule.json")
            self.assertTrue(str(resolved).startswith(str(base.resolve())))

    def test_github_config_blocks_ssrf_and_path_injection(self) -> None:
        for bad_repo in [
            "https://evil.com/a/b",
            "owner/repo/../../evil",
            "owner/repo?foo=bar",
            "just_one_segment",
        ]:
            with self.assertRaises(ValueError):
                validate_github_repo(bad_repo)

        for bad_branch in ["main..evil", "/main", "main?ref=1", "main branch"]:
            with self.assertRaises(ValueError):
                validate_github_branch(bad_branch)

        cfg = load_github_config(
            {
                "GITHUB_TOKEN": "ghp_test_token",
                "GITHUB_REPO": "ax02tom2/ekg-report-excel",
                "GITHUB_BRANCH": "main",
                "GITHUB_SCHEDULE_PATH": "data/substitute_schedule.json",
            }
        )
        self.assertIsNotNone(cfg)
        url = _build_github_contents_url(cfg, include_ref=True)
        self.assertTrue(url.startswith("https://api.github.com/repos/ax02tom2/ekg-report-excel/contents/"))

    def test_github_error_does_not_leak_token(self) -> None:
        secret_token = "ghp_SUPER_SECRET_TOKEN_999999"
        secrets = {
            "GITHUB_TOKEN": secret_token,
            "GITHUB_REPO": "ax02tom2/ekg-report-excel",
        }
        err_401 = HTTPError(
            url="https://api.github.com/repos/ax02tom2/ekg-report-excel/contents/data/substitute_schedule.json",
            code=401,
            msg=f"Unauthorized token {secret_token}",
            hdrs=None,
            fp=None,
        )
        with patch("schedule_store.urlopen", side_effect=err_401):
            with self.assertRaises(ScheduleStoreError) as ctx:
                load_schedule(secrets=secrets)
            self.assertNotIn(secret_token, str(ctx.exception))

    def test_dos_limits_enforced(self) -> None:
        # 超過單次區間上限
        with self.assertRaises(ValueError):
            expand_date_range(date(2026, 1, 1), date(2026, 6, 1))
        # 剛好上限內可通過
        self.assertEqual(len(expand_date_range(date(2026, 1, 1), date(2026, 3, 31))), MAX_BATCH_RANGE_DAYS)

        # 超過總筆數上限
        too_many = {f"2026-01-01": {"doctor_id": "10204", "doctor_name": "宋立勤"}}
        # 建立超過上限的假 dict
        huge = {
            f"{2000 + (i // 360):04d}-{((i % 360) // 30) + 1:02d}-{(i % 28) + 1:02d}": {
                "doctor_id": "10204",
                "doctor_name": "宋立勤",
            }
            for i in range(MAX_SCHEDULE_ENTRIES + 50)
        }
        if len(huge) > MAX_SCHEDULE_ENTRIES:
            with self.assertRaises(ValueError):
                validate_substitutes_map(huge)

        # 超大 JSON 擋下
        with self.assertRaises(ValueError):
            parse_schedule_json("{" + " " * (2 * 1024 * 1024 + 10) + "}")

    def test_admin_password_verification(self) -> None:
        self.assertTrue(verify_admin_password("", None))
        self.assertTrue(verify_admin_password("anything", ""))
        self.assertFalse(verify_admin_password("", "secret123"))
        self.assertFalse(verify_admin_password("wrong", "secret123"))
        self.assertTrue(verify_admin_password("secret123", "secret123"))

    def test_history_sanitization_and_cap(self) -> None:
        entry = build_history_entry(
            actor="<script>alert(1)</script>A123",
            action="設定代班\x00",
            date_list=["2026-12-22", "2026-12-24"],
            detail="<b>測試</b>",
        )
        self.assertNotIn("<", entry.actor)
        self.assertNotIn(">", entry.actor)
        self.assertNotIn("\x00", entry.action)
        self.assertNotIn("<", entry.detail)

        oversized = [entry] * (MAX_HISTORY_ENTRIES + 50)
        trimmed = validate_history_list(oversized)
        self.assertEqual(len(trimmed), MAX_HISTORY_ENTRIES)

    def test_multi_user_auth_blocks_empty_and_wrong_credentials(self) -> None:
        users = load_schedule_users(
            {
                "schedule_users": {"A12345": "pw123"},
                "schedule_admins": {"boss": "super_strong_pw"},
            }
        )
        self.assertIsNone(authenticate_schedule_user("", "pw123", users))
        self.assertIsNone(authenticate_schedule_user("A12345", "", users))
        self.assertIsNone(authenticate_schedule_user("A12345", "pw124", users))

        editor = authenticate_schedule_account("A12345", "pw123", users)
        self.assertIsNotNone(editor)
        self.assertEqual(editor.actor, "A12345")
        self.assertFalse(editor.is_admin)

        admin = authenticate_schedule_account("boss", "super_strong_pw", users)
        self.assertIsNotNone(admin)
        self.assertEqual(admin.actor, "boss")
        self.assertTrue(admin.is_admin)

    def test_delete_history_entries_selective_and_bounds(self) -> None:
        h0 = build_history_entry(actor="A01", action="設定代班", date_list=["2026-12-20"], detail="d0")
        h1 = build_history_entry(actor="A02", action="設定代班", date_list=["2026-12-21"], detail="d1")
        h2 = build_history_entry(actor="A03", action="清除代班", date_list=["2026-12-22"], detail="d2")
        items = [h0, h1, h2]

        # 刪除指定第 0 與第 2 筆，並忽略越界／負數／重複／布林值
        remaining, removed = delete_history_entries(items, [0, 2, 2, -1, 99, True])
        self.assertEqual(removed, 2)
        self.assertEqual(len(remaining), 1)
        self.assertEqual(remaining[0].actor, "A02")

        # 傳入無效索引時不應刪除任何資料
        same, removed_none = delete_history_entries(items, [-5, 10])
        self.assertEqual(removed_none, 0)
        self.assertEqual(len(same), 3)


if __name__ == "__main__":
    unittest.main()
