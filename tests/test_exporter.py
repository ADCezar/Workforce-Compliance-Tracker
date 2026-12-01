"""Unit tests for styled Excel exports, multi-sheet / ZIP service splitters, and Outlook .eml drafts."""

import io
import unittest
import zipfile
from email import policy
from email.parser import BytesParser

import openpyxl

from engine.exporter import (
    clean_file_name,
    clean_sheet_name,
    export_campaign_tracker_xlsx,
    export_master_xlsx,
    export_service_eml_zip,
    export_signoff_multisheet_xlsx,
    export_split_by_service_zip,
)


class TestExporter(unittest.TestCase):
    def setUp(self) -> None:
        self.track = {"slug": "occupational_health", "label_en": "Occupational Health", "label_ro": "Medicina Muncii"}
        self.campaign = {"id": 1, "name": "Dec-Jan Cycle", "date_from": "2026-12-01", "date_to": "2027-01-31"}
        self.items = [
            {
                "full_name": "Andrei Popescu",
                "service_unit": "Electrical / HV",
                "snapshot_exam_date": "2025-12-05",
                "snapshot_duration": 12,
                "snapshot_valid_until": "2026-12-05",
                "scheduled_date": "2026-12-02",
                "fa_status": "fa_ok",
                "fa_note": "Clinic 1",
            },
            {
                "full_name": "=CMD('test')",  # Formula injection test
                "service_unit": "Electrical / HV",
                "snapshot_exam_date": "2025-11-01",
                "snapshot_duration": 12,
                "snapshot_valid_until": "2026-11-01",
                "scheduled_date": "",
                "fa_status": "to_notify",
                "fa_note": "",
            },
            {
                "full_name": "Elena Marinescu",
                "service_unit": "Fleet Dispatch",
                "snapshot_exam_date": "2026-06-15",
                "snapshot_duration": 6,
                "snapshot_valid_until": "2026-12-15",
                "scheduled_date": "2026-12-10",
                "fa_status": "email_sent",
                "fa_note": "",
            },
        ]

    def test_vba_sheet_and_filename_sanitizers(self) -> None:
        used = set()
        s1 = clean_sheet_name("Directia Tehnica / Mentenanta Lunga 2026", used)
        s2 = clean_sheet_name("Directia Tehnica / Mentenanta Lunga 2026", used)
        self.assertLessEqual(len(s1), 31)
        self.assertNotIn("/", s1)
        self.assertNotEqual(s1, s2)
        self.assertEqual(clean_file_name('Unit: A/B*C?'), "Unit_ABC")

    def test_tracker_xlsx_green_fa_and_formula_neutralization(self) -> None:
        raw = export_campaign_tracker_xlsx(self.campaign, self.items, self.track, lang="ro")
        wb = openpyxl.load_workbook(io.BytesIO(raw))
        ws = wb.active
        headers = [c.value for c in ws[1]]
        self.assertEqual(headers, ["Nr crt", "Nume", "Compartiment", "Aptitudine", "Durata", "Valid", "Programare", "FA"])
        self.assertEqual(ws.cell(row=2, column=8).fill.start_color.rgb, "00DCFCE7")
        self.assertTrue(str(ws.cell(row=3, column=2).value).startswith("'="))
        wb.close()

    def test_multisheet_and_split_zip_renumbering_matches_vba(self) -> None:
        multi_raw = export_signoff_multisheet_xlsx(self.items, self.track, lang="ro")
        wb = openpyxl.load_workbook(io.BytesIO(multi_raw))
        self.assertEqual(wb.sheetnames[0], "Centralizator")
        self.assertEqual(len(wb.sheetnames), 3)  # Centralizator + 2 service units
        ws_fleet = wb["Fleet_Dispatch"]
        self.assertEqual([c.value for c in ws_fleet[1]][-2:], ["Semnătură salariat", "Semnătură șef serviciu"])
        # Fleet Dispatch has 1 item -> renumbered cleanly to Nr crt = 1!
        self.assertEqual(ws_fleet.cell(row=2, column=1).value, 1)
        wb.close()

        zip_raw = export_split_by_service_zip(self.items, self.track, lang="ro")
        with zipfile.ZipFile(io.BytesIO(zip_raw), "r") as zf:
            names = zf.namelist()
            self.assertEqual(sorted(names), ["Electrical_HV.xlsx", "Fleet_Dispatch.xlsx"])
            sub_wb = openpyxl.load_workbook(io.BytesIO(zf.read("Electrical_HV.xlsx")))
            sub_ws = sub_wb.active
            self.assertEqual([sub_ws.cell(row=2, column=1).value, sub_ws.cell(row=3, column=1).value], [1, 2])
            sub_wb.close()

    def test_eml_zip_contains_valid_rfc_draft_with_xlsx_attachment(self) -> None:
        contacts = {"Fleet Dispatch": {"manager_name": "Fleet Lead", "manager_email": "fleet.lead@example.com"}}
        zbytes = export_service_eml_zip(self.campaign, self.items, self.track, contacts, lang="ro")
        with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zf:
            eml_raw = zf.read("Fleet_Dispatch.eml")
        msg = BytesParser(policy=policy.default).parsebytes(eml_raw)
        self.assertEqual(msg["To"], "fleet.lead@example.com")
        attachments = list(msg.iter_attachments())
        self.assertEqual(len(attachments), 1)
        self.assertEqual(attachments[0].get_filename(), "Fleet_Dispatch.xlsx")
        wb = openpyxl.load_workbook(io.BytesIO(attachments[0].get_content()))
        self.assertEqual(wb.active.max_row, 2)
        wb.close()

    def test_master_xlsx_ro_17_col_header(self) -> None:
        tracks = [
            self.track,
            {"slug": "traffic_safety", "label_en": "Traffic Safety", "label_ro": "Siguranța Circulației"},
        ]
        raw = export_master_xlsx(tracks, [], lang="ro")
        wb = openpyxl.load_workbook(io.BytesIO(raw))
        self.assertEqual(len(wb.active[1]), 17)
        self.assertEqual(wb.active.cell(row=1, column=4).value, "Aptitudine")
        self.assertEqual(wb.active.cell(row=1, column=10).value, "Siguranta")
        wb.close()

    def test_long_text_wraps_with_compact_widths_and_dynamic_row_height(self) -> None:
        long_unit = "SERVICIUL MENTENANTA ECHIPAMENTE SPECIALE AEROPORTUARE"
        items = [
            {
                "full_name": "BOTEZ BOGDAN - COSTIN",
                "service_unit": long_unit,
                "snapshot_exam_date": "2026-01-20",
                "snapshot_duration": 12,
                "snapshot_valid_until": "2027-01-20",
                "scheduled_date": "",
                "fa_status": "pending",
                "fa_note": "",
            }
        ]
        signoff_raw = export_signoff_multisheet_xlsx(items, self.track, lang="ro")
        wb_sign = openpyxl.load_workbook(io.BytesIO(signoff_raw))
        ws_sign = wb_sign.active
        self.assertTrue(ws_sign.cell(row=2, column=3).alignment.wrap_text)
        self.assertLessEqual(ws_sign.column_dimensions["C"].width, 28)
        self.assertGreaterEqual(ws_sign.row_dimensions[2].height, 36)
        wb_sign.close()

        tracks = [
            self.track,
            {"slug": "traffic_safety", "label_en": "Traffic Safety", "label_ro": "Siguranța Circulației"},
        ]
        emps = [
            {
                "full_name": "BOTEZ BOGDAN - COSTIN",
                "service_unit": long_unit,
                "department": "DIRECTIA TEHNICA OPERATIONALA AEROPORT",
                "job_title": "TEHNICIAN MENTENANTA",
                "national_id": "1900101123456",
                "email": "test@example.com",
                "phone": "0700000000",
                "notes": "Observatie lunga care trebuie sa treaca automat pe mai multe randuri",
                "records": {
                    "occupational_health": {"exam_date": "2026-01-20", "duration_months": 12, "valid_until": "2027-01-20", "conditional": False, "scheduled_date": ""},
                    "traffic_safety": {"exam_date": "2026-01-20", "duration_months": 12, "valid_until": "2027-01-20", "conditional": False, "scheduled_date": ""},
                },
            }
        ]
        master_raw = export_master_xlsx(tracks, emps, lang="ro")
        wb_m = openpyxl.load_workbook(io.BytesIO(master_raw))
        ws_m = wb_m.active
        self.assertTrue(ws_m.cell(row=2, column=3).alignment.wrap_text)
        self.assertLessEqual(ws_m.column_dimensions["C"].width, 24)
        self.assertGreaterEqual(ws_m.row_dimensions[2].height, 52)
        wb_m.close()


if __name__ == "__main__":
    unittest.main()
