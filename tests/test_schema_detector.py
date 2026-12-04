"""Unit tests for multi-format file loading, duplicate-header disambiguation, and data hygiene."""

import io
import json
import os
import sqlite3
import tempfile
import unittest

from engine.dates_and_cnp import generate_valid_cnp
from engine.sample_data import build_sample_generic_csv_text, build_sample_master_xlsx_bytes
from engine.schema_detector import apply_mapping_and_clean, detect_schema, load_tabular_file


class TestSchemaDetector(unittest.TestCase):
    def test_exact_17_col_master_xlsx_disambiguates_duplicate_durata_valid(self) -> None:
        raw_xlsx = build_sample_master_xlsx_bytes()
        loaded = load_tabular_file("sample_master_workforce_17col.xlsx", raw_xlsx)
        self.assertEqual(loaded["format"], "xlsx")
        self.assertEqual(len(loaded["headers"]), 17)
        self.assertEqual(len(loaded["rows"]), 30)

        schema = detect_schema(loaded["headers"], loaded["rows"])
        cols = schema["columns"]
        targets = [c["target_field"] for c in cols]

        self.assertEqual(targets[0], "ignore")  # Nr crt
        self.assertEqual(targets[1], "full_name")  # Nume
        self.assertEqual(targets[2], "service_unit")  # Compartiment
        self.assertEqual(targets[3], "track.occupational_health.exam_date")  # Aptitudine
        self.assertEqual(targets[4], "track.occupational_health.duration_months")  # First Durata
        self.assertEqual(targets[5], "track.occupational_health.valid_until")  # First Valid
        self.assertEqual(targets[6], "track.occupational_health.conditional")  # Cond.
        self.assertEqual(targets[7], "track.occupational_health.scheduled_date")  # Programare
        self.assertEqual(targets[8], "national_id")  # Cnp
        self.assertEqual(targets[9], "track.traffic_safety.exam_date")  # Siguranta
        self.assertEqual(targets[10], "track.traffic_safety.duration_months")  # Second Durata
        self.assertEqual(targets[11], "track.traffic_safety.valid_until")  # Second Valid
        self.assertEqual(targets[12], "notes")  # Observatii
        self.assertEqual(targets[13], "job_title")  # Functie
        self.assertEqual(targets[14], "department")  # Departament
        self.assertEqual(targets[15], "email")  # Mail
        self.assertEqual(targets[16], "phone")  # Tel.

        hygiene = schema["hygiene"]
        self.assertEqual(hygiene["imported_rows"], 30)
        self.assertGreaterEqual(hygiene["whitespace_fixes"], 4)
        self.assertGreaterEqual(hygiene["duplicate_units_merged"], 2)
        self.assertEqual(hygiene["valid_cnps"], 30)
        self.assertEqual(hygiene["invalid_cnps"], 0)

    def test_generic_english_csv_and_semicolon_diacritics(self) -> None:
        csv_text = build_sample_generic_csv_text()
        loaded = load_tabular_file("certs.csv", csv_text.encode("utf-8"))
        schema = detect_schema(loaded["headers"], loaded["rows"])
        slugs = [t["slug"] for t in schema["detected_tracks"]]
        self.assertIn("security_cert", slugs)
        targets = [c["target_field"] for c in schema["columns"]]
        self.assertIn("full_name", targets)
        self.assertIn("track.security_cert.exam_date", targets)
        self.assertIn("track.security_cert.duration_months", targets)
        self.assertIn("track.security_cert.valid_until", targets)

        # Semicolon-separated Windows-1250 Romanian export (legacy Ş/Ţ) + UTF-8 Ş/Ș variants
        semi = "Nume;Compartiment;Medic;Durata;Valid\nŞerban Ţăranu;Mentenanţă;10.01.2026;6;\n"
        loaded_ro = load_tabular_file("export.csv", semi.encode("cp1250"))
        self.assertEqual(loaded_ro["delimiter"], ";")
        self.assertEqual(loaded_ro["rows"][0][0], "Şerban Ţăranu")

        semi_utf8 = "Nume;Compartiment;Medic;Durata;Valid\nȘerban Țăranu;Mentenanță;10.01.2026;6;\n"
        loaded_utf8 = load_tabular_file("export_utf8.csv", semi_utf8.encode("utf-8"))
        self.assertEqual(loaded_utf8["rows"][0][0], "Șerban Țăranu")

    def test_json_sqlite_and_content_sniffing_fallback(self) -> None:
        # JSON ingestion
        cnp = generate_valid_cnp("M", 1988, 7, 14, 41, 200)
        payload = json.dumps({"employees": [{"ColA": "Ana Ionescu", "ColB": cnp, "ColC": "ana@example.com", "ColD": "2027-03-01"}]}).encode("utf-8")
        loaded_json = load_tabular_file("staff.json", payload)
        schema_json = detect_schema(loaded_json["headers"], loaded_json["rows"])
        tmap = {c["header"]: c["target_field"] for c in schema_json["columns"]}
        self.assertEqual(tmap["ColA"], "full_name")
        self.assertEqual(tmap["ColB"], "national_id")
        self.assertEqual(tmap["ColC"], "email")
        self.assertEqual(tmap["ColD"], "track.compliance.valid_until")

        # Arbitrary SQLite .db ingestion
        fd, tmp = tempfile.mkstemp(suffix=".db")
        os.close(fd)
        try:
            conn = sqlite3.connect(tmp)
            conn.execute("CREATE TABLE staff (name TEXT, unit TEXT, cnp TEXT, ssm_valid TEXT)")
            conn.execute("INSERT INTO staff VALUES (?, ?, ?, ?)", ("Radu Dinu", "Ops", cnp, "2027-02-01"))
            conn.commit()
            conn.close()
            with open(tmp, "rb") as f:
                raw_db = f.read()
        finally:
            os.remove(tmp)

        loaded_db = load_tabular_file("legacy.sqlite", raw_db)
        self.assertEqual(loaded_db["format"], "sqlite")
        self.assertEqual(loaded_db["selected_source"], "staff")
        schema_db = detect_schema(loaded_db["headers"], loaded_db["rows"])
        cleaned = apply_mapping_and_clean(
            loaded_db["headers"],
            loaded_db["rows"],
            {"columns": schema_db["columns"], "tracks": schema_db["detected_tracks"]},
        )
        self.assertEqual(len(cleaned["employees"]), 1)
        self.assertEqual(cleaned["employees"][0]["full_name"], "Radu Dinu")

    def test_sqlite_escaped_table_name_and_corrupted_files_raise_value_error(self) -> None:
        fd, tmp = tempfile.mkstemp(suffix=".sqlite")
        os.close(fd)
        try:
            conn = sqlite3.connect(tmp)
            conn.execute('CREATE TABLE "staff""2026" (name TEXT, email TEXT)')
            conn.execute('INSERT INTO "staff""2026" VALUES (?, ?)', ("Ion Pop", "ion@example.com"))
            conn.commit()
            conn.close()
            with open(tmp, "rb") as f:
                raw_db = f.read()
        finally:
            os.remove(tmp)

        loaded = load_tabular_file("quoted.sqlite", raw_db)
        self.assertEqual(loaded["selected_source"], 'staff"2026')
        self.assertEqual(loaded["rows"], [["Ion Pop", "ion@example.com"]])

        with self.assertRaises(ValueError):
            load_tabular_file("corrupt.sqlite", b"not a sqlite file")
        with self.assertRaises(ValueError):
            load_tabular_file("corrupt.xlsx", b"not an xlsx file")
        with self.assertRaises(ValueError):
            load_tabular_file("corrupt.json", b"{bad json")


if __name__ == "__main__":
    unittest.main()
