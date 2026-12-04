"""HTTP REST integration tests against live ThreadingHTTPServer on ephemeral port."""

import base64
import datetime
import io
import json
import os
import tempfile
import threading
import unittest
import zipfile
from email import policy
from email.parser import BytesParser
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.request import Request, urlopen

import openpyxl

from app import resolve_default_db_path
from engine.dates_and_cnp import generate_valid_cnp
from server.http_app import create_http_server
from storage.db import ComplianceDatabase


class TestComplianceHttpApi(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.db_path = os.path.join(self.tmpdir.name, "test_workforce.db")
        self.httpd, self.ctx = create_http_server(
            host="127.0.0.1",
            port=0,
            db_path=self.db_path,
            seed_demo=True,
        )
        self.port = self.httpd.server_address[1]
        self.base = f"http://127.0.0.1:{self.port}"
        self.thread = threading.Thread(target=self.httpd.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.httpd.shutdown()
        self.httpd.server_close()
        self.ctx.db.close()
        self.tmpdir.cleanup()

    def _req(self, path: str, method: str = "GET", body: dict = None):
        data = json.dumps(body).encode("utf-8") if body is not None else None
        headers = {"Content-Type": "application/json"} if data is not None else {}
        req = Request(f"{self.base}{path}", data=data, headers=headers, method=method)
        with urlopen(req, timeout=8) as resp:
            return resp.status, resp.headers, resp.read()

    def test_health_dashboard_and_path_traversal(self) -> None:
        st, _, raw = self._req("/api/health")
        self.assertEqual(st, 200)
        self.assertEqual(json.loads(raw)["status"], "ok")

        st, _, raw = self._req("/api/dashboard")
        dash = json.loads(raw)
        self.assertEqual(dash["summary"]["total_employees"], 64)
        self.assertGreaterEqual(len(dash["tracks"]), 2)
        self.assertGreater(dash["summary"]["overdue_checks"], 0)

        with self.assertRaises(HTTPError) as err:
            urlopen(f"{self.base}/../../app.py", timeout=3)
        self.assertIn(err.exception.code, (403, 404))
        err.exception.close()

    def test_employee_crud_and_master_xlsx_download(self) -> None:
        cnp = generate_valid_cnp("F", 1993, 8, 21, 41, 404)
        st, _, raw = self._req(
            "/api/employees",
            method="POST",
            body={
                "full_name": "Ioana Test",
                "national_id": cnp,
                "service_unit": "QA Lab",
                "department": "Safety & Quality",
                "job_title": "Engineer",
                "records": {"occupational_health": {"exam_date": "2026-01-15", "duration_months": 6}},
            },
        )
        self.assertEqual(st, 201)
        emp = json.loads(raw)["employee"]
        self.assertTrue(emp["cnp_info"]["valid_checksum"])
        self.assertEqual(emp["records"]["occupational_health"]["valid_until"], "2026-07-15")

        st, hdrs, xlsx_bytes = self._req("/api/employees/export?format=xlsx&lang=ro")
        self.assertEqual(st, 200)
        self.assertTrue(xlsx_bytes.startswith(b"PK"))

        st, _, _ = self._req(f"/api/employees/{emp['id']}", method="DELETE")
        self.assertEqual(st, 200)

    def test_import_workflow_and_campaign_apply_fa_cycle(self) -> None:
        # Smart preview + commit with generic English IT CSV
        st, _, raw = self._req(
            "/api/import/preview",
            method="POST",
            body={"sample_kind": "generic_certs_csv"},
        )
        self.assertEqual(st, 200)
        prev = json.loads(raw)
        self.assertEqual(prev["row_count"], 6)

        st, _, raw = self._req(
            "/api/import/commit",
            method="POST",
            body={
                "sample_kind": "generic_certs_csv",
                "mapping": {"columns": prev["columns"], "tracks": prev["detected_tracks"]},
                "mode": "replace",
                "save_preset_name": "IT Security Certs",
            },
        )
        self.assertEqual(st, 200)
        self.assertEqual(json.loads(raw)["hygiene"]["imported_rows"], 6)

        # Create campaign matching upcoming expirations on security_cert
        st, _, raw = self._req(
            "/api/campaigns",
            method="POST",
            body={
                "name": "Q4 Security Renewal",
                "track_slug": "security_cert",
                "date_from": "2020-01-01",
                "date_to": "2029-12-31",
                "include_overdue": True,
                "exclude_inactive": True,
            },
        )
        self.assertEqual(st, 201)
        camp = json.loads(raw)["campaign"]
        self.assertGreater(len(camp["items"]), 0)
        first_item = camp["items"][0]
        old_valid = first_item["snapshot_valid_until"]

        # Mark first item FA completed with specific scheduled exam date & apply to Master
        st, _, _ = self._req(
            f"/api/campaigns/{camp['id']}/items/{first_item['id']}",
            method="PUT",
            body={"scheduled_date": "2026-11-20", "fa_status": "fa_ok", "fa_note": "Verified"},
        )
        self.assertEqual(st, 200)

        st, _, raw = self._req(f"/api/campaigns/{camp['id']}/apply-fa", method="POST", body={})
        self.assertEqual(st, 200)
        self.assertEqual(json.loads(raw)["applied_count"], 1)

        _, _, emp_raw = self._req("/api/employees")
        updated_emp = [e for e in json.loads(emp_raw)["employees"] if e["id"] == first_item["employee_id"]][0]
        self.assertNotEqual(updated_emp["records"]["security_cert"]["valid_until"], old_valid)

        # Verify split ZIP and EML ZIP exports + preview endpoint return PK archives
        for kind in ("tracker_xlsx", "signoff_multisheet", "split_zip", "eml_zip"):
            st, _, blob = self._req(f"/api/campaigns/{camp['id']}/export?kind={kind}&lang=ro")
            self.assertEqual(st, 200)
            self.assertTrue(blob.startswith(b"PK"))

        st, _, prev_raw = self._req(f"/api/campaigns/{camp['id']}/dispatch-preview?lang=ro")
        self.assertGreater(len(json.loads(prev_raw)["previews"]), 0)

    def test_upload_xlsx_with_native_datetime_cells(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Foaie1"
        ws.append([
            "Nr crt", "Nume", "Compartiment", "Aptitudine", "Durata", "Valid",
            "Cond.", "Programare", "Cnp", "Siguranta", "Durata", "Valid",
            "Observatii", "Functie", "Departament", "Mail", "Tel.",
        ])
        cnp = generate_valid_cnp("M", 1989, 3, 14, 41, 303)
        ws.append([
            1, "Dan Toma", "Mentenanta", datetime.datetime(2026, 4, 15, 0, 0), 12, datetime.date(2027, 4, 15),
            "Nu", datetime.datetime(2026, 4, 10, 0, 0), cnp, datetime.datetime(2026, 5, 1, 0, 0), 12, datetime.date(2027, 5, 1),
            "", "Inginer", "Tehnic", "dan.toma@example.com", "+40700111222",
        ])
        buf = io.BytesIO()
        wb.save(buf)
        wb.close()
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")

        st, _, raw = self._req(
            "/api/import/preview",
            method="POST",
            body={"filename": "native_dates.xlsx", "content_b64": b64},
        )
        self.assertEqual(st, 200)
        prev = json.loads(raw)
        self.assertEqual(prev["row_count"], 1)
        self.assertEqual(prev["columns"][5]["samples"], ["2027-04-15"])
        self.assertEqual(prev["columns"][11]["target_field"], "track.traffic_safety.valid_until")

        st, _, commit_raw = self._req(
            "/api/import/commit",
            method="POST",
            body={
                "filename": "native_dates.xlsx",
                "content_b64": b64,
                "mapping": {"columns": prev["columns"], "tracks": prev["detected_tracks"]},
                "mode": "replace",
            },
        )
        self.assertEqual(st, 200)
        self.assertEqual(json.loads(commit_raw)["hygiene"]["imported_rows"], 1)

        # Replace import must clear old demo contacts and keep only uploaded units
        _, _, ct_raw = self._req("/api/contacts")
        units = [c["service_unit"] for c in json.loads(ct_raw)["contacts"]]
        self.assertEqual(units, ["Mentenanta"])

    def test_contact_delete_prune_and_workspace_undo(self) -> None:
        # Initial demo has 64 employees and 7 contacts
        _, _, d0 = self._req("/api/dashboard")
        self.assertEqual(json.loads(d0)["summary"]["total_employees"], 64)

        # Add an orphan service contact -> prune removes only unused ones
        self._req(
            "/api/contacts",
            method="PUT",
            body={"contacts": [{"service_unit": "Stale Unit / Temp", "manager_name": "X", "manager_email": "x@example.com"}]},
        )
        st, _, prune_raw = self._req("/api/contacts/prune-unused", method="POST", body={})
        self.assertEqual(st, 200)
        self.assertEqual(json.loads(prune_raw)["removed_count"], 1)

        # Delete a real contact then restore via undo
        st, _, del_raw = self._req("/api/contacts/Fleet%20Dispatch", method="DELETE")
        self.assertEqual(st, 200)
        self.assertTrue(json.loads(del_raw)["deleted"])

        _, _, ct1 = self._req("/api/contacts")
        self.assertNotIn("Fleet Dispatch", [c["service_unit"] for c in json.loads(ct1)["contacts"]])

        st, _, undo1 = self._req("/api/audit/undo", method="POST", body={})
        self.assertEqual(st, 200)
        self.assertIn("Fleet Dispatch", json.loads(undo1)["undone"]["undone_summary"])

        _, _, ct2 = self._req("/api/contacts")
        self.assertIn("Fleet Dispatch", [c["service_unit"] for c in json.loads(ct2)["contacts"]])

        # Replace with 6 CSV employees, then revert back to 64 via /api/audit/<id>/undo
        st, _, prev_raw = self._req("/api/import/preview", method="POST", body={"sample_kind": "generic_certs_csv"})
        prev = json.loads(prev_raw)
        self._req(
            "/api/import/commit",
            method="POST",
            body={"sample_kind": "generic_certs_csv", "mapping": {"columns": prev["columns"], "tracks": prev["detected_tracks"]}, "mode": "replace"},
        )
        _, _, d_after = self._req("/api/dashboard")
        self.assertEqual(json.loads(d_after)["summary"]["total_employees"], 6)

        _, _, aud_raw = self._req("/api/audit")
        imp_entry = next(e for e in json.loads(aud_raw)["entries"] if e["action"] == "IMPORT_COMMIT" and e["can_undo"])
        st, _, undo2 = self._req(f"/api/audit/{imp_entry['id']}/undo", method="POST", body={})
        self.assertEqual(st, 200)
        self.assertEqual(json.loads(undo2)["undone"]["employees_count"], 64)

    def test_filtered_employee_export_and_email_template_endpoints(self) -> None:
        # Verify strict filtered export returns only matching employees
        _, _, emp_res = self._req("/api/employees?service_unit=Fleet%20Dispatch")
        filtered_emps = json.loads(emp_res)["employees"]
        self.assertGreater(len(filtered_emps), 0)
        self.assertLess(len(filtered_emps), 64)

        st, hdrs, xlsx_bytes = self._req("/api/employees/export?format=xlsx&lang=ro&filtered=1&service_unit=Fleet%20Dispatch")
        self.assertEqual(st, 200)
        self.assertIn("workforce_filtered.xlsx", hdrs.get("Content-Disposition", ""))
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertEqual(wb.active.max_row, len(filtered_emps) + 1)
        wb.close()

        # Verify default include_overdue on campaign creation is False when omitted
        st, _, c_res = self._req(
            "/api/campaigns",
            method="POST",
            body={
                "name": "No Overdue Default",
                "track_slug": "occupational_health",
                "date_from": "2026-12-01",
                "date_to": "2027-01-31",
            },
        )
        self.assertEqual(st, 201)
        camp = json.loads(c_res)["campaign"]
        self.assertFalse(bool(camp["include_overdue"]))

        # Verify GET/PUT global template + per-service override + EML ZIP output
        st, _, tpl_raw = self._req(f"/api/email-templates?lang=ro&campaign_id={camp['id']}")
        self.assertEqual(st, 200)
        self.assertFalse(json.loads(tpl_raw)["global"]["is_custom"])

        st, _, _ = self._req(
            "/api/email-templates/global",
            method="PUT",
            body={
                "lang": "ro",
                "subject": "SUB_GLOBAL {{compartiment}}",
                "body": "Salut {{sef_serviciu}}, aveti {{numar_salariati}} pers.",
                "reset": False,
            },
        )
        self.assertEqual(st, 200)

        _, _, prev1 = self._req(f"/api/campaigns/{camp['id']}/dispatch-preview?lang=ro")
        previews1 = json.loads(prev1)["previews"]
        self.assertGreater(len(previews1), 0)
        target_unit = previews1[0]["service_unit"]
        self.assertEqual(previews1[0]["subject"], f"SUB_GLOBAL {target_unit}")
        self.assertFalse(previews1[0]["is_custom"])

        st, _, _ = self._req(
            f"/api/campaigns/{camp['id']}/email-draft",
            method="PUT",
            body={
                "lang": "ro",
                "service_unit": target_unit,
                "subject": "CUSTOM {{compartiment}}",
                "body": "Text custom pentru {{sef_serviciu}} ({{fisier_atasat}})",
                "reset": False,
            },
        )
        self.assertEqual(st, 200)

        _, _, prev2 = self._req(f"/api/campaigns/{camp['id']}/dispatch-preview?lang=ro")
        p_target = next(p for p in json.loads(prev2)["previews"] if p["service_unit"] == target_unit)
        self.assertTrue(p_target["is_custom"])
        self.assertEqual(p_target["subject"], f"CUSTOM {target_unit}")

        st, _, eml_zip = self._req(f"/api/campaigns/{camp['id']}/export?kind=eml_zip&lang=ro")
        self.assertEqual(st, 200)
        with zipfile.ZipFile(io.BytesIO(eml_zip), "r") as zf:
            first_eml = next(n for n in zf.namelist() if n.endswith(".eml") and target_unit.split()[0].lower() in n.lower())
            msg = BytesParser(policy=policy.default).parsebytes(zf.read(first_eml))
        self.assertEqual(msg["Subject"], f"CUSTOM {target_unit}")

        # Reset override & global template back cleanly
        st, _, _ = self._req(
            f"/api/campaigns/{camp['id']}/email-draft",
            method="PUT",
            body={"lang": "ro", "service_unit": target_unit, "subject": "", "body": "", "reset": True},
        )
        self.assertEqual(st, 200)
        st, _, _ = self._req(
            "/api/email-templates/global",
            method="PUT",
            body={"lang": "ro", "subject": "", "body": "", "reset": True},
        )
        self.assertEqual(st, 200)

    def test_employee_auto_suspend_and_manual_suspension_persists_across_restart(self) -> None:
        # Dashboard filters include job_titles for autocomplete
        _, _, dash_raw = self._req("/api/dashboard")
        self.assertGreater(len(json.loads(dash_raw)["filters"].get("job_titles", [])), 0)

        # Auto-detect suspension from notes even when UI default contract_status is "active" (manual=False)
        st, _, raw = self._req(
            "/api/employees",
            method="POST",
            body={
                "full_name": "Radu Suspendat",
                "service_unit": "Mentenanta",
                "department": "Tehnic",
                "job_title": "Tehnician",
                "contract_status": "active",
                "contract_status_manual": False,
                "notes": "CCC 01.03.2026 - 01.03.2028",
                "records": {"occupational_health": {"exam_date": "2025-10-01", "duration_months": 12}},
            },
        )
        self.assertEqual(st, 201)
        emp = json.loads(raw)["employee"]
        self.assertEqual(emp["contract_status"], "suspended")
        self.assertIn("CCC", emp["suspension_info"])

        # Manual suspension with structured suspension_info and neutral notes persists across DB restart
        st, _, upd_raw = self._req(
            f"/api/employees/{emp['id']}",
            method="PUT",
            body={
                "full_name": "Radu Suspendat",
                "service_unit": "Mentenanta",
                "department": "Tehnic",
                "job_title": "Tehnician",
                "contract_status": "suspended",
                "contract_status_manual": True,
                "suspension_info": "CM: până la 20.06.2026",
                "notes": "Tură noapte",
            },
        )
        self.assertEqual(st, 200)
        upd = json.loads(upd_raw)["employee"]
        self.assertEqual(upd["contract_status"], "suspended")
        self.assertEqual(upd["suspension_info"], "CM: până la 20.06.2026")

        db_reopened = ComplianceDatabase(self.db_path, seed_demo=False)
        try:
            persisted = db_reopened.get_employee(emp["id"])
            self.assertIsNotNone(persisted)
            self.assertEqual(persisted["contract_status"], "suspended")
            self.assertEqual(persisted["suspension_info"], "CM: până la 20.06.2026")
        finally:
            db_reopened.close()

    def test_partial_cnp_merge_adds_custom_track_without_overwriting_profile(self) -> None:
        # Add custom track
        st, _, tr_raw = self._req(
            "/api/tracks",
            method="POST",
            body={"slug": "fire_safety", "label_en": "Fire Safety", "label_ro": "Instructaj PSI", "color": "#076847", "has_conditional": True},
        )
        self.assertEqual(st, 201)
        fire_track = json.loads(tr_raw)["track"]

        # Pick one active and one suspended employee from seeded 64-staff dataset
        _, _, all_raw = self._req("/api/employees")
        emps = json.loads(all_raw)["employees"]
        active_emp = next(e for e in emps if e["contract_status"] == "active" and e["national_id"])
        susp_emp = next(e for e in emps if e["contract_status"] == "suspended" and e["national_id"])

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["CNP", "Instructaj PSI", "Durata", "Valid"])
        ws.append([active_emp["national_id"], "2026-05-10", 6, "2026-11-10"])
        ws.append([susp_emp["national_id"], "2026-06-01", 12, "2027-06-01"])
        ws.append(["1990101123457", "2026-06-01", 12, "2027-06-01"])  # Unknown CNP without name -> skipped
        buf = io.BytesIO()
        wb.save(buf)
        wb.close()
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")

        st, _, prev_raw = self._req("/api/import/preview", method="POST", body={"filename": "psi_partial.xlsx", "content_b64": b64})
        self.assertEqual(st, 200)
        prev = json.loads(prev_raw)
        cols = prev["columns"]
        cols[0]["target_field"] = "national_id"
        cols[1]["target_field"] = "track.fire_safety.exam_date"
        cols[2]["target_field"] = "track.fire_safety.duration_months"
        cols[3]["target_field"] = "track.fire_safety.valid_until"

        st, _, comm_raw = self._req(
            "/api/import/commit",
            method="POST",
            body={
                "filename": "psi_partial.xlsx",
                "content_b64": b64,
                "mapping": {"columns": cols, "tracks": [fire_track]},
                "mode": "merge",
            },
        )
        self.assertEqual(st, 200)
        result = json.loads(comm_raw)["result"]
        self.assertEqual(result["updated"], 2)
        self.assertEqual(result["inserted"], 0)
        self.assertEqual(result["skipped"], 1)

        _, _, after_raw = self._req("/api/employees")
        after_emps = json.loads(after_raw)["employees"]
        self.assertEqual(len(after_emps), 64)
        after_by_id = {e["id"]: e for e in after_emps}

        act_after = after_by_id[active_emp["id"]]
        self.assertEqual(act_after["full_name"], active_emp["full_name"])
        self.assertEqual(act_after["service_unit"], active_emp["service_unit"])
        self.assertEqual(act_after["department"], active_emp["department"])
        self.assertEqual(act_after["email"], active_emp["email"])
        self.assertEqual(act_after["records"]["occupational_health"]["valid_until"], active_emp["records"]["occupational_health"]["valid_until"])
        self.assertEqual(act_after["records"]["fire_safety"]["valid_until"], "2026-11-10")

        susp_after = after_by_id[susp_emp["id"]]
        self.assertEqual(susp_after["contract_status"], "suspended")
        self.assertEqual(susp_after["suspension_info"], susp_emp["suspension_info"])
        self.assertEqual(susp_after["notes"], susp_emp["notes"])
        self.assertEqual(susp_after["records"]["fire_safety"]["valid_until"], "2027-06-01")

    def test_contacts_extra_recipients_persist_preview_eml_and_undo(self) -> None:
        _, _, dash0_raw = self._req("/api/dashboard")
        dash0 = json.loads(dash0_raw)
        self.assertIn("unit_employees", dash0)
        self.assertGreater(len(dash0["unit_employees"].get("Fleet Dispatch", [])), 0)
        camp_id = dash0["campaigns"][0]["id"]

        st, _, put_raw = self._req(
            "/api/contacts",
            method="PUT",
            body={
                "contacts": [
                    {
                        "service_unit": "Fleet Dispatch",
                        "manager_name": "Elena Lead",
                        "manager_email": "lead@example.com",
                        "extra_recipients": [
                            {"name": "Colleague A", "email": "col.a@example.com"},
                            {"name": "Colleague B", "email": "col.b@example.com"},
                        ],
                    }
                ]
            },
        )
        self.assertEqual(st, 200)
        fleet_ct = next(c for c in json.loads(put_raw)["contacts"] if c["service_unit"] == "Fleet Dispatch")
        self.assertEqual([r["email"] for r in fleet_ct["extra_recipients"]], ["col.a@example.com", "col.b@example.com"])

        # Preview shows all recipients combined
        _, _, prev_raw = self._req(f"/api/campaigns/{camp_id}/dispatch-preview?lang=ro")
        fleet_prev = next(p for p in json.loads(prev_raw)["previews"] if p["service_unit"] == "Fleet Dispatch")
        self.assertEqual(fleet_prev["recipient_count"], 3)
        self.assertEqual(fleet_prev["to_emails"], "lead@example.com, col.a@example.com, col.b@example.com")

        # Exported .eml has all 3 recipients in To header
        st, _, zip_bytes = self._req(f"/api/campaigns/{camp_id}/export?kind=eml_zip&lang=ro")
        self.assertEqual(st, 200)
        with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
            eml_bytes = zf.read("Fleet_Dispatch.eml")
        msg = BytesParser(policy=policy.default).parsebytes(eml_bytes)
        self.assertEqual(msg["To"], "lead@example.com, col.a@example.com, col.b@example.com")

        # Legacy PUT without extra_recipients preserves existing extra recipients
        st, _, put2_raw = self._req(
            "/api/contacts",
            method="PUT",
            body={"contacts": [{"service_unit": "Fleet Dispatch", "manager_name": "Elena Updated", "manager_email": "lead@example.com"}]},
        )
        self.assertEqual(st, 200)
        fleet_ct2 = next(c for c in json.loads(put2_raw)["contacts"] if c["service_unit"] == "Fleet Dispatch")
        self.assertEqual([r["email"] for r in fleet_ct2["extra_recipients"]], ["col.a@example.com", "col.b@example.com"])

        # Undo restores previous contact state cleanly
        st, _, _ = self._req("/api/audit/undo", method="POST", body={})
        self.assertEqual(st, 200)
        _, _, ct_after_undo = self._req("/api/contacts")
        fleet_undo = next(c for c in json.loads(ct_after_undo)["contacts"] if c["service_unit"] == "Fleet Dispatch")
        self.assertEqual(fleet_undo["manager_name"], "Elena Lead")
        self.assertEqual([r["email"] for r in fleet_undo["extra_recipients"]], ["col.a@example.com", "col.b@example.com"])

    def test_security_headers_color_sanitization_and_clean_400_errors(self) -> None:
        # Security headers on static HTML and JSON API
        st_html, hdrs_html, _ = self._req("/")
        self.assertEqual(st_html, 200)
        self.assertEqual(hdrs_html.get("X-Content-Type-Options"), "nosniff")
        self.assertEqual(hdrs_html.get("X-Frame-Options"), "DENY")
        self.assertIn("frame-ancestors 'none'", hdrs_html.get("Content-Security-Policy", ""))

        st_api, hdrs_api, _ = self._req("/api/health")
        self.assertEqual(st_api, 200)
        self.assertEqual(hdrs_api.get("X-Content-Type-Options"), "nosniff")

        # Unsafe CSS color value falls back to default hex
        st_trk, _, trk_raw = self._req(
            "/api/tracks",
            method="POST",
            body={"slug": "css_test", "label_en": "CSS Test", "color": "red; background:url(x)"},
        )
        self.assertEqual(st_trk, 201)
        self.assertEqual(json.loads(trk_raw)["track"]["color"], "#2563eb")

        # Unconfigured SMTP returns HTTP 400 instead of 500
        _, _, camps_raw = self._req("/api/campaigns")
        camp_id = json.loads(camps_raw)["campaigns"][0]["id"]
        with self.assertRaises(HTTPError) as err_smtp:
            self._req(f"/api/campaigns/{camp_id}/send-smtp", method="POST", body={"lang": "en"})
        try:
            self.assertEqual(err_smtp.exception.code, 400)
            self.assertIn("SMTP", json.loads(err_smtp.exception.read().decode("utf-8"))["error"])
        finally:
            err_smtp.exception.close()

        # Corrupted xlsx and invalid base64 return HTTP 400
        with self.assertRaises(HTTPError) as err_b64:
            self._req(
                "/api/import/preview",
                method="POST",
                body={"filename": "bad.xlsx", "content_b64": "!!!not-base64!!!"},
            )
        try:
            self.assertEqual(err_b64.exception.code, 400)
        finally:
            err_b64.exception.close()

        with self.assertRaises(HTTPError) as err_xlsx:
            self._req(
                "/api/import/preview",
                method="POST",
                body={"filename": "bad.xlsx", "content_b64": base64.b64encode(b"not-a-zip").decode("ascii")},
            )
        try:
            self.assertEqual(err_xlsx.exception.code, 400)
            self.assertIn("Invalid", json.loads(err_xlsx.exception.read().decode("utf-8"))["error"])
        finally:
            err_xlsx.exception.close()


class TestStorageIsolationAndGitignore(unittest.TestCase):
    def test_default_db_path_is_outside_repository(self) -> None:
        repo_root = os.path.abspath(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        env_copy = {k: v for k, v in os.environ.items() if k != "WCT_DB_PATH"}
        with patch.dict(os.environ, env_copy, clear=True):
            resolved = os.path.abspath(resolve_default_db_path())
        self.assertTrue(resolved.endswith("workforce.db"))
        try:
            in_repo = os.path.commonpath([repo_root, resolved]) == repo_root
        except ValueError:
            in_repo = False
        self.assertFalse(in_repo, f"Default DB path {resolved} should stay outside repo {repo_root}")

    def test_wct_db_path_env_override(self) -> None:
        custom = os.path.join("~", "custom_wct", "workforce.db")
        with patch.dict(os.environ, {"WCT_DB_PATH": custom}, clear=False):
            resolved = resolve_default_db_path()
        self.assertEqual(resolved, os.path.expanduser(custom))

    def test_gitignore_blocks_user_data_artifacts(self) -> None:
        repo_root = os.path.abspath(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        with open(os.path.join(repo_root, ".gitignore"), encoding="utf-8") as fh:
            lines = {line.strip() for line in fh if line.strip() and not line.strip().startswith("#")}
        required = {
            "data/",
            ".env",
            ".env.*",
            "!.env.example",
            "*.db",
            "*.db-wal",
            "*.db-shm",
            "*.db-journal",
            "*.sqlite",
            "*.sqlite3",
            "*.xlsx",
            "*.xlsm",
            "*.xls",
            "*.csv",
            "*.tsv",
            "*.json",
            "*.eml",
            "*.zip",
        }
        self.assertTrue(required.issubset(lines), f"Missing .gitignore rules: {sorted(required - lines)}")


if __name__ == "__main__":
    unittest.main()
