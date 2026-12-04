"""Unit tests for styled Excel exports, multi-sheet / ZIP service splitters, and Outlook .eml drafts."""

import datetime
import io
import unittest
import zipfile
from email import policy
from email.parser import BytesParser

import openpyxl

from engine.exporter import (
    build_service_email_content,
    clean_file_name,
    clean_sheet_name,
    export_campaign_tracker_xlsx,
    export_employees_csv,
    export_master_xlsx,
    export_service_eml_zip,
    export_signoff_multisheet_xlsx,
    export_split_by_service_zip,
)
from engine.schema_detector import detect_schema, load_tabular_file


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

    def test_exported_dates_are_native_excel_dates_with_autofilter_and_roundtrip(self) -> None:
        raw_tr_ro = export_campaign_tracker_xlsx(self.campaign, self.items, self.track, lang="ro")
        wb_tr_ro = openpyxl.load_workbook(io.BytesIO(raw_tr_ro))
        ws_tr_ro = wb_tr_ro.active
        self.assertIsInstance(ws_tr_ro.cell(row=2, column=4).value, (datetime.datetime, datetime.date))
        self.assertIsInstance(ws_tr_ro.cell(row=2, column=6).value, (datetime.datetime, datetime.date))
        self.assertIsInstance(ws_tr_ro.cell(row=2, column=7).value, (datetime.datetime, datetime.date))
        self.assertEqual(ws_tr_ro.cell(row=2, column=4).number_format, "dd.mm.yyyy")
        self.assertTrue(ws_tr_ro.auto_filter.ref and ws_tr_ro.auto_filter.ref.startswith("A1:"))
        wb_tr_ro.close()

        raw_tr_en = export_campaign_tracker_xlsx(self.campaign, self.items, self.track, lang="en")
        wb_tr_en = openpyxl.load_workbook(io.BytesIO(raw_tr_en))
        ws_tr_en = wb_tr_en.active
        self.assertIsInstance(ws_tr_en.cell(row=2, column=6).value, (datetime.datetime, datetime.date))
        self.assertEqual(ws_tr_en.cell(row=2, column=6).number_format, "yyyy-mm-dd")
        self.assertTrue(ws_tr_en.auto_filter.ref and ws_tr_en.auto_filter.ref.startswith("A1:"))
        wb_tr_en.close()

        raw_sign = export_signoff_multisheet_xlsx(self.items, self.track, lang="ro")
        wb_sign = openpyxl.load_workbook(io.BytesIO(raw_sign))
        for sheet_name in wb_sign.sheetnames:
            ws_s = wb_sign[sheet_name]
            self.assertTrue(ws_s.auto_filter.ref and ws_s.auto_filter.ref.startswith("A1:"))
            self.assertIsInstance(ws_s.cell(row=2, column=4).value, (datetime.datetime, datetime.date))
            self.assertEqual(ws_s.cell(row=2, column=4).number_format, "dd.mm.yyyy")
        wb_sign.close()

        tracks = [
            self.track,
            {"slug": "traffic_safety", "label_en": "Traffic Safety", "label_ro": "Siguranța Circulației"},
        ]
        emps = [
            {
                "full_name": "BOTEZ BOGDAN - COSTIN",
                "service_unit": "Mentenanta",
                "department": "Tehnic",
                "job_title": "Tehnician",
                "national_id": "1900101123456",
                "email": "test@example.com",
                "phone": "0700000000",
                "notes": "",
                "records": {
                    "occupational_health": {"exam_date": "2026-01-20", "duration_months": 12, "valid_until": "2027-01-20", "conditional": False, "scheduled_date": "2027-01-10"},
                    "traffic_safety": {"exam_date": "2026-02-15", "duration_months": 12, "valid_until": "2027-02-15", "conditional": False, "scheduled_date": ""},
                },
            }
        ]
        master_raw = export_master_xlsx(tracks, emps, lang="ro")
        wb_m = openpyxl.load_workbook(io.BytesIO(master_raw))
        ws_m = wb_m.active
        self.assertTrue(ws_m.auto_filter.ref and ws_m.auto_filter.ref.startswith("A1:"))
        for col_idx in (4, 6, 8, 10, 12):
            self.assertIsInstance(ws_m.cell(row=2, column=col_idx).value, (datetime.datetime, datetime.date))
            self.assertEqual(ws_m.cell(row=2, column=col_idx).number_format, "dd.mm.yyyy")
        wb_m.close()

        loaded = load_tabular_file("master.xlsx", master_raw)
        schema = detect_schema(loaded["headers"], loaded["rows"])
        mapped = {c["index"]: c["target_field"] for c in schema["columns"]}
        self.assertEqual(mapped[3], "track.occupational_health.exam_date")
        self.assertEqual(mapped[5], "track.occupational_health.valid_until")
        self.assertEqual(mapped[11], "track.traffic_safety.valid_until")
        self.assertEqual(loaded["rows"][0][3], "2026-01-20")
        self.assertEqual(loaded["rows"][0][5], "2027-01-20")

    def test_email_templates_dynamic_variables_and_overrides(self) -> None:
        contacts = {
            "Fleet Dispatch": {"manager_name": "Elena Ionescu", "manager_email": "fleet.lead@example.com"},
            "Electrical / HV": {"manager_name": "", "manager_email": "elec@example.com"},
        }
        subj_def, body_def = build_service_email_content(
            "Electrical / HV",
            self.campaign,
            self.items[:2],
            self.track,
            lang="ro",
            contact=contacts["Electrical / HV"],
        )
        self.assertIn("Electrical / HV", subj_def)
        self.assertIn("echipa Electrical / HV", body_def)

        global_tpl = {
            "subject": "GLOBAL {{compartiment}} ({{numar_salariati}})",
            "body": "Salut {{sef_serviciu}},\nUnitate: {{compartiment}} | Perioada: {{perioada}}\n{{lista_salariati}}",
        }
        overrides = {
            "Fleet Dispatch": {
                "subject": "CUSTOM {{compartiment}} — {{sef_serviciu}}",
                "body": "Mesaj dedicat pentru {{sef_serviciu}} ({{compartiment}}, {{numar_salariati}} salariat).",
            }
        }
        zbytes = export_service_eml_zip(
            self.campaign,
            self.items,
            self.track,
            contacts,
            lang="ro",
            global_template=global_tpl,
            overrides_map=overrides,
        )
        with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zf:
            elec_msg = BytesParser(policy=policy.default).parsebytes(zf.read("Electrical_HV.eml"))
            fleet_msg = BytesParser(policy=policy.default).parsebytes(zf.read("Fleet_Dispatch.eml"))
        self.assertEqual(elec_msg["Subject"], "GLOBAL Electrical / HV (2)")
        elec_body = elec_msg.get_body(preferencelist=("plain",)).get_content()
        self.assertIn("echipa Electrical / HV", elec_body)
        self.assertIn("Andrei Popescu", elec_body)
        self.assertEqual(fleet_msg["Subject"], "CUSTOM Fleet Dispatch — Elena Ionescu")
        fleet_body = fleet_msg.get_body(preferencelist=("plain",)).get_content()
        self.assertIn("Mesaj dedicat pentru Elena Ionescu (Fleet Dispatch, 1 salariat).", fleet_body)

    def test_custom_track_export_master_xlsx_and_csv(self) -> None:
        tracks = [
            self.track,
            {"slug": "traffic_safety", "label_en": "Traffic Safety", "label_ro": "Siguranța Circulației", "has_conditional": False},
            {"slug": "fire_safety", "label_en": "Fire Safety", "label_ro": "Instructaj PSI", "has_conditional": True},
        ]
        past_due = (datetime.date.today() - datetime.timedelta(days=20)).isoformat()
        emps = [
            {
                "id": 1,
                "full_name": "Elena Stan",
                "service_unit": "Mentenanta",
                "department": "Tehnic",
                "job_title": "Inginer",
                "national_id": "2900101123456",
                "email": "elena@example.com",
                "phone": "0700000001",
                "contract_status": "active",
                "notes": "",
                "records": {
                    "occupational_health": {"exam_date": "2026-01-20", "duration_months": 12, "valid_until": "2027-01-20", "conditional": False, "scheduled_date": ""},
                    "traffic_safety": {"exam_date": "2026-01-20", "duration_months": 12, "valid_until": "2027-01-20", "conditional": False, "scheduled_date": ""},
                    "fire_safety": {"exam_date": "2025-11-10", "duration_months": 6, "valid_until": past_due, "conditional": True, "scheduled_date": ""},
                },
            }
        ]
        xlsx_bytes = export_master_xlsx(tracks, emps, lang="ro")
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        ws = wb.active
        headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        self.assertEqual(headers[17:], ["Instructaj PSI", "Instructaj PSI Durata", "Instructaj PSI Valid", "Instructaj PSI Cond."])
        self.assertIsInstance(ws.cell(row=2, column=20).value, (datetime.datetime, datetime.date))
        self.assertEqual(ws.cell(row=2, column=20).number_format, "dd.mm.yyyy")
        self.assertEqual(ws.cell(row=2, column=20).fill.start_color.rgb, "00FEE2E2")
        self.assertEqual(ws.cell(row=2, column=21).value, "Da")
        wb.close()

        csv_txt = export_employees_csv(tracks, emps)
        self.assertIn("fire_safety_exam_date", csv_txt)
        self.assertIn("fire_safety_valid_until", csv_txt)
        self.assertIn("fire_safety_conditional", csv_txt)
        self.assertIn(past_due, csv_txt)

    def test_multi_recipient_eml_zip_and_deduplication(self) -> None:
        contacts = {
            "Fleet Dispatch": {
                "manager_name": "Elena Ionescu",
                "manager_email": "fleet.lead@example.com",
                "extra_recipients": [
                    {"name": "Ion Popescu", "email": "ion.popescu@example.com"},
                    {"name": "Duplicate Lead", "email": "FLEET.LEAD@example.com"},
                    {"name": "Maria Stan", "email": "maria.stan@example.com"},
                ],
            }
        }
        zbytes = export_service_eml_zip(self.campaign, self.items, self.track, contacts, lang="ro")
        with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zf:
            fleet_msg = BytesParser(policy=policy.default).parsebytes(zf.read("Fleet_Dispatch.eml"))
        to_hdr = fleet_msg["To"]
        self.assertEqual(
            to_hdr,
            "fleet.lead@example.com, ion.popescu@example.com, maria.stan@example.com",
        )

    def test_eml_zip_sanitizes_header_newlines_and_deduplicates_filenames(self) -> None:
        camp = {"name": "Safety\r\nCycle", "date_from": "2026-04-01", "date_to": "2026-05-31"}
        track = {"slug": "occupational_health", "label_en": "Occupational Health", "label_ro": "Medicina Muncii"}
        items = [
            {
                "full_name": "Ana Pop",
                "service_unit": "Unit/A",
                "snapshot_exam_date": "2025-04-10",
                "snapshot_duration": 12,
                "snapshot_valid_until": "2026-04-10",
                "scheduled_date": "2026-04-05",
            },
            {
                "full_name": "Dan Rusu",
                "service_unit": "Unit:A",
                "snapshot_exam_date": "2025-04-11",
                "snapshot_duration": 12,
                "snapshot_valid_until": "2026-04-11",
                "scheduled_date": "2026-04-06",
            },
        ]
        contacts = {
            "Unit/A": {"manager_name": "Lead 1", "manager_email": "lead1@example.com\r\nBcc: evil@example.com"},
            "Unit:A": {"manager_name": "Lead 2", "manager_email": "lead2@example.com"},
        }
        zbytes = export_service_eml_zip(
            camp,
            items,
            track,
            contacts,
            lang="en",
            global_template={"subject": "Alert\r\nX-Injected: bad {{service_unit}}", "body": "Body {{count}}"},
        )
        with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zf:
            names = sorted(zf.namelist())
            self.assertEqual(names, ["UnitA.eml", "UnitA_1.eml"])
            msg = BytesParser(policy=policy.default).parsebytes(zf.read("UnitA.eml"))
            self.assertNotIn("\n", msg["Subject"])
            self.assertNotIn("\r", msg["To"])


if __name__ == "__main__":
    unittest.main()
