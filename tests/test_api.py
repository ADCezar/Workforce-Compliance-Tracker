"""HTTP REST integration tests against live ThreadingHTTPServer on ephemeral port."""

import base64
import datetime
import io
import json
import os
import tempfile
import threading
import unittest
from urllib.error import HTTPError
from urllib.request import Request, urlopen

import openpyxl

from engine.dates_and_cnp import generate_valid_cnp
from server.http_app import create_http_server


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


if __name__ == "__main__":
    unittest.main()
