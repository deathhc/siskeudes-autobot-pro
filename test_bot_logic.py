"""Unit tests for Excel template, Indonesian number/date parsing, name matching, resume logic, and auto-updater."""

import datetime as dt
import tempfile
import unittest
from pathlib import Path

from app_updater import (
    _parse_manifest_payload,
    is_newer_version,
    parse_semver,
)
from excel_template import (
    create_template,
    format_nilai_for_siskeudes_typing,
    load_input_rows,
    parse_date_to_ddmmyyyy,
    parse_indonesian_number,
    update_row_result,
)
from siskeudes_driver import _parse_id_currency, calendar_cell_for_date, names_match, normalize_digits


class TestBotLogic(unittest.TestCase):
    def test_parse_indonesian_number(self):
        self.assertEqual(parse_indonesian_number(200000), 200000.0)
        self.assertEqual(parse_indonesian_number(200000.5), 200000.5)
        self.assertEqual(parse_indonesian_number("200.000"), 200000.0)
        self.assertEqual(parse_indonesian_number("200.000,00"), 200000.0)
        self.assertEqual(parse_indonesian_number("Rp 1.250.000,50"), 1250000.5)
        self.assertEqual(parse_indonesian_number("Rp. 350.000"), 350000.0)
        self.assertEqual(parse_indonesian_number("1,500,000"), 1500000.0)
        self.assertIsNone(parse_indonesian_number(""))
        self.assertIsNone(parse_indonesian_number(None))

    def test_format_nilai_for_siskeudes_typing(self):
        self.assertEqual(format_nilai_for_siskeudes_typing(200000.0), "200000")
        self.assertEqual(format_nilai_for_siskeudes_typing(200000.5), "200000,50")
        self.assertEqual(format_nilai_for_siskeudes_typing(1500250.75), "1500250,75")

    def test_parse_id_currency(self):
        self.assertEqual(_parse_id_currency("200.000,00"), 200000.0)
        self.assertEqual(_parse_id_currency("1.500.250,75"), 1500250.75)
        self.assertEqual(_parse_id_currency("0,00"), 0.0)

    def test_parse_date(self):
        self.assertEqual(parse_date_to_ddmmyyyy(dt.date(2026, 12, 3)), "03/12/2026")
        self.assertEqual(parse_date_to_ddmmyyyy(dt.datetime(2026, 12, 3, 10, 0)), "03/12/2026")
        self.assertEqual(parse_date_to_ddmmyyyy("03/12/2026"), "03/12/2026")
        self.assertEqual(parse_date_to_ddmmyyyy("03-12-2026"), "03/12/2026")
        self.assertEqual(parse_date_to_ddmmyyyy("2026-12-03"), "03/12/2026")
        self.assertEqual(parse_date_to_ddmmyyyy(""), "")
        self.assertEqual(parse_date_to_ddmmyyyy(None), "")

    def test_names_match(self):
        self.assertTrue(names_match("Budi Santoso", "Budi Santoso", strict=True))
        self.assertTrue(names_match("  budi santoso  ", "BUDI SANTOSO", strict=True))
        self.assertTrue(names_match("Siti  Aminah", "Siti Aminah", strict=True))
        self.assertFalse(names_match("Dewi Lestari", "Siti Aminah", strict=True))
        self.assertFalse(names_match("Ahmad Fauzi", "Ahmad Fauzi Pratama", strict=True))
        self.assertTrue(names_match("Ahmad Fauzi", "Ahmad Fauzi Pratama", strict=False))
        self.assertFalse(names_match("Dewi Lestari", "Siti Aminah", strict=False))

    def test_normalize_digits(self):
        self.assertEqual(normalize_digits("0123-4567-89"), "0123456789")

    def test_calendar_cell_for_date(self):
        self.assertEqual(calendar_cell_for_date(2026, 12, 1), (1, 2))
        self.assertEqual(calendar_cell_for_date(2026, 12, 3), (1, 4))
        self.assertEqual(calendar_cell_for_date(2026, 12, 6), (2, 0))
        self.assertEqual(calendar_cell_for_date(2026, 12, 31), (5, 4))

    def test_template_roundtrip_and_resume(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "test.xlsx"
            create_template(xlsx, default_date="03/12/2026")
            rows, warnings = load_input_rows(xlsx)
            self.assertEqual(len(rows), 2)
            self.assertEqual(warnings, [])
            self.assertEqual(rows[0].nama_penerima, "Budi Santoso")
            self.assertEqual(rows[0].nilai, 200000.0)
            self.assertEqual(rows[0].tanggal, "")
            self.assertFalse(rows[0].is_done)
            self.assertEqual(rows[1].tanggal, "03/12/2026")

            update_row_result(
                xlsx,
                rows[0].excel_row,
                status="SUKSES",
                no_bukti="00101/KWT/01.2001/2026",
                nama_terpilih="Budi Santoso",
                rek_terpilih="0123456789",
                catatan="OK",
            )
            rows_after, _ = load_input_rows(xlsx)
            self.assertTrue(rows_after[0].is_done)
            self.assertEqual(rows_after[0].no_bukti_siskeudes, "00101/KWT/01.2001/2026")
            self.assertFalse(rows_after[1].is_done)

    def test_updater_semver_and_manifest_parsing(self):
        self.assertEqual(parse_semver("v2.1.0"), (2, 1, 0))
        self.assertEqual(parse_semver("2.0"), (2, 0, 0))
        self.assertTrue(is_newer_version("2.2.0", "2.1.0"))
        self.assertTrue(is_newer_version("v2.1.1", "v2.1.0"))
        self.assertFalse(is_newer_version("2.1.0", "2.1.0"))
        self.assertFalse(is_newer_version("2.0.9", "2.1.0"))

        # Test GitHub Releases API JSON format
        gh_payload = {
            "tag_name": "v2.2.0",
            "html_url": "https://github.com/deathhc/siskeudes-autobot-pro/releases/tag/v2.2.0",
            "body": "Perbaikan stabilitas Auto-Cetak.",
            "assets": [
                {"name": "Siskeudes_AutoBot_Pro_v2.2.0_SiapUpload.zip", "browser_download_url": "https://example.com/app.zip", "size": 25000000},
                {"name": "Siskeudes_AutoBot_Pro.exe", "browser_download_url": "https://example.com/Siskeudes_AutoBot_Pro.exe", "size": 22000000},
            ],
        }
        res_gh = _parse_manifest_payload(gh_payload, "2.1.0", "github")
        self.assertTrue(res_gh.ok)
        self.assertTrue(res_gh.has_update)
        self.assertEqual(res_gh.remote_version, "2.2.0")
        self.assertEqual(res_gh.asset_name, "Siskeudes_AutoBot_Pro.exe")
        self.assertTrue(res_gh.download_url.endswith(".exe"))

        # Test custom update.json format
        u_payload = {
            "version": "2.1.0",
            "downloadUrl": "https://github.com/deathhc/siskeudes-autobot-pro/releases/latest/download/Siskeudes_AutoBot_Pro.exe",
            "changelog": "Rilis perdana auto-update.",
        }
        res_u = _parse_manifest_payload(u_payload, "2.1.0", "update.json")
        self.assertTrue(res_u.ok)
        self.assertFalse(res_u.has_update)
        self.assertEqual(res_u.remote_version, "2.1.0")


if __name__ == "__main__":
    unittest.main(verbosity=2)
