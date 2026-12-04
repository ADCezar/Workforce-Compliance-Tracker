"""SQLite WAL persistence layer for employees, dynamic compliance tracks, campaigns, and audit trails."""

from __future__ import annotations

import json
import os
import re
import sqlite3
import threading
import time
from datetime import date
from typing import Any, Dict, List, Optional, Tuple

from engine.dates_and_cnp import (
    add_months,
    clean_whitespace,
    compliance_state,
    days_until,
    parse_cnp,
    parse_contract_from_notes,
    parse_date,
    strip_diacritics,
)
from engine.sample_data import DEFAULT_TRACKS, generate_synthetic_workspace

_HEX_COLOR_RE = re.compile(r"^#[0-9a-fA-F]{6}$")


def _sanitize_hex_color(raw: Any, default: str = "#2563eb") -> str:
    """Validate CSS hex color as #RRGGBB to prevent style attribute injection."""
    val = clean_whitespace(raw)
    return val if _HEX_COLOR_RE.fullmatch(val) else default


class ComplianceDatabase:
    """Thread-safe SQLite WAL store for multi-track workforce compliance."""

    def __init__(self, db_path: str, seed_demo: bool = True) -> None:
        self.db_path = db_path
        parent = os.path.dirname(os.path.abspath(db_path))
        if parent:
            os.makedirs(parent, exist_ok=True)
        self._lock = threading.RLock()
        self._conn = sqlite3.connect(db_path, check_same_thread=False)
        self._conn.row_factory = sqlite3.Row
        with self._lock:
            self._conn.execute("PRAGMA journal_mode=WAL")
            self._conn.execute("PRAGMA foreign_keys=ON")
            self._init_schema()
            self._refresh_legacy_contract_notes()
            if seed_demo:
                emp_cnt = self._conn.execute("SELECT COUNT(*) FROM employees").fetchone()[0]
                trk_cnt = self._conn.execute("SELECT COUNT(*) FROM compliance_tracks").fetchone()[0]
                if emp_cnt == 0 and trk_cnt == 0:
                    self.reset_to_synthetic_demo(preserve_history=False)

    def close(self) -> None:
        with self._lock:
            self._conn.close()

    def _init_schema(self) -> None:
        self._conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS compliance_tracks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                slug TEXT UNIQUE NOT NULL,
                label_en TEXT NOT NULL,
                label_ro TEXT NOT NULL,
                color TEXT NOT NULL DEFAULT '#2563eb',
                has_conditional INTEGER NOT NULL DEFAULT 0,
                sort_order INTEGER NOT NULL DEFAULT 10
            );

            CREATE TABLE IF NOT EXISTS employees (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL,
                national_id TEXT NOT NULL DEFAULT '',
                service_unit TEXT NOT NULL DEFAULT '',
                department TEXT NOT NULL DEFAULT '',
                job_title TEXT NOT NULL DEFAULT '',
                email TEXT NOT NULL DEFAULT '',
                phone TEXT NOT NULL DEFAULT '',
                contract_status TEXT NOT NULL DEFAULT 'active',
                suspension_info TEXT NOT NULL DEFAULT '',
                notes TEXT NOT NULL DEFAULT '',
                created_at REAL NOT NULL,
                updated_at REAL NOT NULL
            );

            CREATE TABLE IF NOT EXISTS compliance_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                employee_id INTEGER NOT NULL REFERENCES employees(id) ON DELETE CASCADE,
                track_slug TEXT NOT NULL,
                exam_date TEXT,
                duration_months INTEGER,
                valid_until TEXT,
                conditional INTEGER NOT NULL DEFAULT 0,
                scheduled_date TEXT,
                UNIQUE(employee_id, track_slug)
            );

            CREATE TABLE IF NOT EXISTS campaigns (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                track_slug TEXT NOT NULL,
                date_from TEXT NOT NULL,
                date_to TEXT NOT NULL,
                include_overdue INTEGER NOT NULL DEFAULT 1,
                exclude_inactive INTEGER NOT NULL DEFAULT 1,
                status TEXT NOT NULL DEFAULT 'active',
                created_at REAL NOT NULL
            );

            CREATE TABLE IF NOT EXISTS campaign_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                campaign_id INTEGER NOT NULL REFERENCES campaigns(id) ON DELETE CASCADE,
                employee_id INTEGER NOT NULL REFERENCES employees(id) ON DELETE CASCADE,
                track_slug TEXT NOT NULL,
                snapshot_exam_date TEXT,
                snapshot_duration INTEGER,
                snapshot_valid_until TEXT,
                scheduled_date TEXT,
                fa_status TEXT NOT NULL DEFAULT 'pending',
                fa_note TEXT NOT NULL DEFAULT '',
                applied_to_master INTEGER NOT NULL DEFAULT 0,
                updated_at REAL NOT NULL
            );

            CREATE TABLE IF NOT EXISTS mapping_presets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL,
                config_json TEXT NOT NULL,
                created_at REAL NOT NULL
            );

            CREATE TABLE IF NOT EXISTS service_contacts (
                service_unit TEXT PRIMARY KEY,
                manager_name TEXT NOT NULL DEFAULT '',
                manager_email TEXT NOT NULL DEFAULT '',
                extra_recipients_json TEXT NOT NULL DEFAULT '[]',
                updated_at REAL NOT NULL
            );

            CREATE TABLE IF NOT EXISTS email_templates (
                scope TEXT PRIMARY KEY,
                subject TEXT NOT NULL DEFAULT '',
                body TEXT NOT NULL DEFAULT '',
                updated_at REAL NOT NULL
            );

            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ts REAL NOT NULL,
                action TEXT NOT NULL,
                summary TEXT NOT NULL,
                details_json TEXT NOT NULL DEFAULT '{}'
            );

            CREATE TABLE IF NOT EXISTS undo_snapshots (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                audit_id INTEGER NOT NULL,
                summary TEXT NOT NULL,
                snapshot_json TEXT NOT NULL,
                created_at REAL NOT NULL
            );
            """
        )
        cols = {r["name"] for r in self._conn.execute("PRAGMA table_info(service_contacts)").fetchall()}
        if "extra_recipients_json" not in cols:
            self._conn.execute("ALTER TABLE service_contacts ADD COLUMN extra_recipients_json TEXT NOT NULL DEFAULT '[]'")
        self._conn.commit()

    def _log(self, action: str, summary: str, details: Optional[Dict[str, Any]] = None) -> int:
        cur = self._conn.execute(
            "INSERT INTO audit_log (ts, action, summary, details_json) VALUES (?, ?, ?, ?)",
            (time.time(), action, summary, json.dumps(details or {}, ensure_ascii=False)),
        )
        return int(cur.lastrowid)

    def _capture_snapshot(self) -> str:
        snap = {
            "compliance_tracks": [dict(r) for r in self._conn.execute("SELECT * FROM compliance_tracks").fetchall()],
            "employees": [dict(r) for r in self._conn.execute("SELECT * FROM employees").fetchall()],
            "compliance_records": [dict(r) for r in self._conn.execute("SELECT * FROM compliance_records").fetchall()],
            "campaigns": [dict(r) for r in self._conn.execute("SELECT * FROM campaigns").fetchall()],
            "campaign_items": [dict(r) for r in self._conn.execute("SELECT * FROM campaign_items").fetchall()],
            "service_contacts": [dict(r) for r in self._conn.execute("SELECT * FROM service_contacts").fetchall()],
        }
        return json.dumps(snap, ensure_ascii=False)

    def _save_undo_snapshot(self, audit_id: int, summary: str, snapshot_json: str) -> None:
        self._conn.execute(
            "INSERT INTO undo_snapshots (audit_id, summary, snapshot_json, created_at) VALUES (?, ?, ?, ?)",
            (audit_id, summary, snapshot_json, time.time()),
        )
        self._conn.execute(
            "DELETE FROM undo_snapshots WHERE id NOT IN (SELECT id FROM undo_snapshots ORDER BY id DESC LIMIT 15)"
        )

    def _log_with_undo(
        self, action: str, summary: str, snapshot_json: str, details: Optional[Dict[str, Any]] = None
    ) -> int:
        audit_id = self._log(action, summary, details)
        self._save_undo_snapshot(audit_id, summary, snapshot_json)
        return audit_id

    def _refresh_legacy_contract_notes(self) -> None:
        """Re-evaluate existing employee notes cleanly when parser rules improve across restarts."""
        rows = self._conn.execute(
            "SELECT id, contract_status, suspension_info, notes FROM employees WHERE TRIM(notes) != ''"
        ).fetchall()
        changed = 0
        for r in rows:
            new_st, new_info = parse_contract_from_notes(r["notes"])
            if not new_info:
                continue
            if new_st != r["contract_status"] or new_info != r["suspension_info"]:
                self._conn.execute(
                    "UPDATE employees SET contract_status = ?, suspension_info = ? WHERE id = ?",
                    (new_st, new_info, r["id"]),
                )
                changed += 1
        if changed:
            self._conn.commit()

    def reset_to_synthetic_demo(self, preserve_history: bool = True) -> Dict[str, Any]:
        """Replace current tables with a clean 64-employee GDPR-safe synthetic dataset."""
        data = generate_synthetic_workspace()
        now = time.time()
        with self._lock:
            has_existing = self._conn.execute("SELECT COUNT(*) FROM employees").fetchone()[0] > 0
            snap = self._capture_snapshot() if (preserve_history and has_existing) else None
            self._conn.execute("DELETE FROM campaign_items")
            self._conn.execute("DELETE FROM campaigns")
            self._conn.execute("DELETE FROM compliance_records")
            self._conn.execute("DELETE FROM employees")
            self._conn.execute("DELETE FROM compliance_tracks")
            self._conn.execute("DELETE FROM service_contacts")
            if not preserve_history:
                self._conn.execute("DELETE FROM undo_snapshots")
                self._conn.execute("DELETE FROM audit_log")

            for tr in data["tracks"]:
                self._conn.execute(
                    "INSERT INTO compliance_tracks (slug, label_en, label_ro, color, has_conditional, sort_order) VALUES (?, ?, ?, ?, ?, ?)",
                    (tr["slug"], tr["label_en"], tr["label_ro"], tr["color"], int(tr["has_conditional"]), tr.get("sort_order", 10)),
                )

            id_map: Dict[int, int] = {}
            for emp in data["employees"]:
                cur = self._conn.execute(
                    """
                    INSERT INTO employees
                    (full_name, national_id, service_unit, department, job_title, email, phone, contract_status, suspension_info, notes, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        emp["full_name"], emp["national_id"], emp["service_unit"], emp["department"],
                        emp["job_title"], emp["email"], emp["phone"], emp["contract_status"],
                        emp["suspension_info"], emp["notes"], now, now,
                    ),
                )
                new_id = cur.lastrowid
                id_map[emp["id"]] = new_id
                for slug, rec in emp["records"].items():
                    self._conn.execute(
                        """
                        INSERT INTO compliance_records
                        (employee_id, track_slug, exam_date, duration_months, valid_until, conditional, scheduled_date)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            new_id, slug, rec["exam_date"], rec["duration_months"],
                            rec["valid_until"], int(bool(rec["conditional"])), rec["scheduled_date"],
                        ),
                    )

            for camp in data["campaigns"]:
                c_cur = self._conn.execute(
                    """
                    INSERT INTO campaigns (name, track_slug, date_from, date_to, include_overdue, exclude_inactive, status, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        camp["name"], camp["track_slug"], camp["date_from"], camp["date_to"],
                        int(camp["include_overdue"]), int(camp["exclude_inactive"]), camp["status"], now,
                    ),
                )
                cid = c_cur.lastrowid
                for it in camp["items"]:
                    mapped_eid = id_map.get(it["employee_id"])
                    if not mapped_eid:
                        continue
                    self._conn.execute(
                        """
                        INSERT INTO campaign_items
                        (campaign_id, employee_id, track_slug, snapshot_exam_date, snapshot_duration, snapshot_valid_until, scheduled_date, fa_status, fa_note, applied_to_master, updated_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            cid, mapped_eid, it["track_slug"], it["snapshot_exam_date"],
                            it["snapshot_duration"], it["snapshot_valid_until"], it["scheduled_date"],
                            it["fa_status"], it["fa_note"], it["applied_to_master"], now,
                        ),
                    )

            for ct in data["contacts"]:
                self._conn.execute(
                    "INSERT INTO service_contacts (service_unit, manager_name, manager_email, updated_at) VALUES (?, ?, ?, ?)",
                    (ct["service_unit"], ct["manager_name"], ct["manager_email"], now),
                )

            summary = f"Initialized synthetic workspace ({len(data['employees'])} employees, {len(data['tracks'])} tracks)."
            if snap is not None:
                self._log_with_undo("SEED_DEMO", summary, snap)
            else:
                self._log("SEED_DEMO", summary)
            self._conn.commit()
        return {"employees": len(data["employees"]), "tracks": len(data["tracks"])}

    # --- Tracks ---

    def list_tracks(self) -> List[Dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute(
                "SELECT slug, label_en, label_ro, color, has_conditional, sort_order FROM compliance_tracks ORDER BY sort_order ASC, id ASC"
            ).fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["has_conditional"] = bool(d["has_conditional"])
                out.append(d)
            return out

    def upsert_track(self, track: Dict[str, Any]) -> Dict[str, Any]:
        slug = clean_whitespace(track.get("slug")).lower().replace(" ", "_")
        if not slug:
            raise ValueError("Track slug is required.")
        label_en = clean_whitespace(track.get("label_en")) or slug.title()
        label_ro = clean_whitespace(track.get("label_ro")) or label_en
        color = _sanitize_hex_color(track.get("color"))
        has_cond = int(bool(track.get("has_conditional", False)))
        sort_order = int(track.get("sort_order", 20))
        with self._lock:
            snap = self._capture_snapshot()
            self._conn.execute(
                """
                INSERT INTO compliance_tracks (slug, label_en, label_ro, color, has_conditional, sort_order)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(slug) DO UPDATE SET
                    label_en = excluded.label_en,
                    label_ro = excluded.label_ro,
                    color = excluded.color,
                    has_conditional = excluded.has_conditional
                """,
                (slug, label_en, label_ro, color, has_cond, sort_order),
            )
            self._log_with_undo("TRACK_UPSERT", f"Saved compliance track '{label_en}' ({slug}).", snap)
            self._conn.commit()
        return {"slug": slug, "label_en": label_en, "label_ro": label_ro, "color": color, "has_conditional": bool(has_cond)}

    def delete_track(self, slug: str) -> bool:
        with self._lock:
            snap = self._capture_snapshot()
            cur = self._conn.execute("DELETE FROM compliance_tracks WHERE slug = ?", (slug,))
            self._conn.execute("DELETE FROM compliance_records WHERE track_slug = ?", (slug,))
            if cur.rowcount > 0:
                self._log_with_undo("TRACK_DELETE", f"Deleted compliance track '{slug}'.", snap)
            self._conn.commit()
            return cur.rowcount > 0

    # --- Employees ---

    def _enrich_employee(self, row: sqlite3.Row, rec_rows: List[sqlite3.Row]) -> Dict[str, Any]:
        d = dict(row)
        cnp_info = parse_cnp(d.get("national_id", ""))
        records: Dict[str, Dict[str, Any]] = {}
        for r in rec_rows:
            rd = dict(r)
            rd["conditional"] = bool(rd["conditional"])
            rd["state"] = compliance_state(rd.get("valid_until"))
            rd["days_left"] = days_until(rd.get("valid_until"))
            records[rd["track_slug"]] = rd
        d["cnp_info"] = {
            "masked": cnp_info["masked"],
            "valid_checksum": cnp_info["valid_checksum"],
            "sex": cnp_info["sex"],
            "birth_date": cnp_info["birth_date"],
            "age": cnp_info["age"],
        }
        d["records"] = records
        return d

    def list_employees(
        self,
        search: str = "",
        department: str = "",
        service_unit: str = "",
        track_slug: str = "",
        state_filter: str = "",
        duration_filter: str = "",
        contract_status: str = "",
    ) -> List[Dict[str, Any]]:
        with self._lock:
            emp_rows = self._conn.execute("SELECT * FROM employees ORDER BY service_unit ASC, full_name ASC").fetchall()
            rec_all = self._conn.execute("SELECT * FROM compliance_records").fetchall()

        by_emp: Dict[int, List[sqlite3.Row]] = {}
        for rr in rec_all:
            by_emp.setdefault(rr["employee_id"], []).append(rr)

        q = search.strip().lower()
        dur_num = int(duration_filter) if duration_filter.isdigit() else None
        results: List[Dict[str, Any]] = []
        for er in emp_rows:
            emp = self._enrich_employee(er, by_emp.get(er["id"], []))
            if department and emp["department"] != department:
                continue
            if service_unit and emp["service_unit"] != service_unit:
                continue
            if contract_status and emp["contract_status"] != contract_status:
                continue
            if q:
                hay = " ".join([
                    emp["full_name"], emp["service_unit"], emp["department"],
                    emp["job_title"], emp["email"], emp["national_id"], emp["notes"],
                ]).lower()
                if q not in hay:
                    continue
            if track_slug:
                rec = emp["records"].get(track_slug)
                if state_filter or dur_num is not None:
                    if not rec:
                        if state_filter == "missing":
                            results.append(emp)
                        continue
                    if state_filter and rec["state"] != state_filter:
                        continue
                    if dur_num is not None and rec.get("duration_months") != dur_num:
                        continue
                elif not rec:
                    continue
            elif state_filter or dur_num is not None:
                recs = list(emp["records"].values())
                if state_filter and not any(r["state"] == state_filter for r in recs):
                    continue
                if dur_num is not None and not any(r.get("duration_months") == dur_num for r in recs):
                    continue

            results.append(emp)
        return results

    def get_employee(self, emp_id: int) -> Optional[Dict[str, Any]]:
        with self._lock:
            er = self._conn.execute("SELECT * FROM employees WHERE id = ?", (emp_id,)).fetchone()
            if not er:
                return None
            recs = self._conn.execute("SELECT * FROM compliance_records WHERE employee_id = ?", (emp_id,)).fetchall()
            return self._enrich_employee(er, recs)

    def _upsert_employee_records(self, emp_id: int, records: Dict[str, Any]) -> None:
        existing_slugs = {t["slug"] for t in self.list_tracks()}
        for slug, rec in (records or {}).items():
            if not isinstance(rec, dict):
                continue
            if slug not in existing_slugs:
                self._conn.execute(
                    "INSERT OR IGNORE INTO compliance_tracks (slug, label_en, label_ro, color) VALUES (?, ?, ?, ?)",
                    (slug, slug.replace("_", " ").title(), slug.replace("_", " ").title(), "#059669"),
                )
            exam_date = parse_date(rec.get("exam_date"))
            dur_raw = rec.get("duration_months")
            dur = int(dur_raw) if str(dur_raw or "").isdigit() else None
            valid_until = parse_date(rec.get("valid_until"))
            if not valid_until and exam_date and dur:
                valid_until = add_months(exam_date, dur)
            cond = int(bool(rec.get("conditional", False)))
            sched = parse_date(rec.get("scheduled_date"))
            if not any([exam_date, dur, valid_until, sched, cond]):
                self._conn.execute(
                    "DELETE FROM compliance_records WHERE employee_id = ? AND track_slug = ?",
                    (emp_id, slug),
                )
                continue
            self._conn.execute(
                """
                INSERT INTO compliance_records (employee_id, track_slug, exam_date, duration_months, valid_until, conditional, scheduled_date)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(employee_id, track_slug) DO UPDATE SET
                    exam_date = excluded.exam_date,
                    duration_months = excluded.duration_months,
                    valid_until = excluded.valid_until,
                    conditional = excluded.conditional,
                    scheduled_date = excluded.scheduled_date
                """,
                (emp_id, slug, exam_date, dur, valid_until, cond, sched),
            )

    def create_employee(self, payload: Dict[str, Any]) -> Dict[str, Any]:
        full_name = clean_whitespace(payload.get("full_name"))
        if not full_name:
            raise ValueError("Employee full_name is required.")
        notes = clean_whitespace(payload.get("notes"))
        inferred_status, inferred_susp = parse_contract_from_notes(notes)
        raw_status = clean_whitespace(payload.get("contract_status"))
        manual_status = bool(payload.get("contract_status_manual"))
        if not raw_status or (raw_status == "active" and not manual_status and inferred_status != "active"):
            contract_status = inferred_status
        else:
            contract_status = raw_status
        raw_susp = clean_whitespace(payload.get("suspension_info"))
        if raw_susp:
            suspension_info = raw_susp
        elif contract_status == "active" and inferred_status != "active":
            suspension_info = ""
        else:
            suspension_info = inferred_susp
        service_unit = clean_whitespace(payload.get("service_unit"))
        now = time.time()

        with self._lock:
            snap = self._capture_snapshot()
            cur = self._conn.execute(
                """
                INSERT INTO employees
                (full_name, national_id, service_unit, department, job_title, email, phone, contract_status, suspension_info, notes, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    full_name,
                    clean_whitespace(payload.get("national_id")),
                    service_unit,
                    clean_whitespace(payload.get("department")),
                    clean_whitespace(payload.get("job_title")),
                    clean_whitespace(payload.get("email")),
                    clean_whitespace(payload.get("phone")),
                    contract_status,
                    suspension_info,
                    notes,
                    now,
                    now,
                ),
            )
            emp_id = cur.lastrowid
            self._upsert_employee_records(emp_id, payload.get("records") or {})
            if service_unit:
                self._conn.execute(
                    "INSERT OR IGNORE INTO service_contacts (service_unit, manager_name, manager_email, updated_at) VALUES (?, '', '', ?)",
                    (service_unit, now),
                )
            self._log_with_undo("EMP_CREATE", f"Added employee {full_name} ({service_unit or 'Unassigned'}).", snap)
            self._conn.commit()
        return self.get_employee(emp_id)  # type: ignore[return-value]

    def update_employee(self, emp_id: int, payload: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        existing = self.get_employee(emp_id)
        if not existing:
            return None
        full_name = clean_whitespace(payload.get("full_name")) or existing["full_name"]
        notes = clean_whitespace(payload.get("notes")) if "notes" in payload else existing["notes"]
        inferred_status, inferred_susp = parse_contract_from_notes(notes)
        manual_status = bool(payload.get("contract_status_manual"))
        if "contract_status" in payload:
            raw_status = clean_whitespace(payload.get("contract_status"))
            if raw_status == "active" and not manual_status and "notes" in payload and inferred_status != "active":
                contract_status = inferred_status
            else:
                contract_status = raw_status or existing["contract_status"]
        elif "notes" in payload and (inferred_status != "active" or inferred_susp):
            contract_status = inferred_status
        else:
            contract_status = existing["contract_status"]

        if "suspension_info" in payload:
            raw_susp = clean_whitespace(payload.get("suspension_info"))
            suspension_info = raw_susp if raw_susp else (inferred_susp if contract_status != "active" else "")
        elif contract_status == "active" and inferred_status != "active":
            suspension_info = ""
        else:
            suspension_info = inferred_susp or existing["suspension_info"]
        service_unit = clean_whitespace(payload.get("service_unit")) if "service_unit" in payload else existing["service_unit"]
        now = time.time()

        with self._lock:
            snap = self._capture_snapshot()
            self._conn.execute(
                """
                UPDATE employees SET
                    full_name = ?, national_id = ?, service_unit = ?, department = ?,
                    job_title = ?, email = ?, phone = ?, contract_status = ?,
                    suspension_info = ?, notes = ?, updated_at = ?
                WHERE id = ?
                """,
                (
                    full_name,
                    clean_whitespace(payload.get("national_id")) if "national_id" in payload else existing["national_id"],
                    service_unit,
                    clean_whitespace(payload.get("department")) if "department" in payload else existing["department"],
                    clean_whitespace(payload.get("job_title")) if "job_title" in payload else existing["job_title"],
                    clean_whitespace(payload.get("email")) if "email" in payload else existing["email"],
                    clean_whitespace(payload.get("phone")) if "phone" in payload else existing["phone"],
                    contract_status,
                    suspension_info,
                    notes,
                    now,
                    emp_id,
                ),
            )
            if "records" in payload:
                self._upsert_employee_records(emp_id, payload["records"] or {})
            if service_unit:
                self._conn.execute(
                    "INSERT OR IGNORE INTO service_contacts (service_unit, manager_name, manager_email, updated_at) VALUES (?, '', '', ?)",
                    (service_unit, now),
                )
            self._log_with_undo("EMP_UPDATE", f"Updated record for {full_name}.", snap)
            self._conn.commit()
        return self.get_employee(emp_id)

    def delete_employee(self, emp_id: int) -> bool:
        with self._lock:
            existing = self.get_employee(emp_id)
            if not existing:
                return False
            snap = self._capture_snapshot()
            self._conn.execute("DELETE FROM employees WHERE id = ?", (emp_id,))
            self._log_with_undo("EMP_DELETE", f"Removed employee {existing['full_name']}.", snap)
            self._conn.commit()
            return True

    # --- Batch Smart Import & Presets ---

    def commit_import(
        self,
        tracks: List[Dict[str, Any]],
        employees: List[Dict[str, Any]],
        mode: str = "replace",
        hygiene: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        now = time.time()
        inserted = 0
        updated = 0
        skipped = 0
        with self._lock:
            snap = self._capture_snapshot()
            if mode == "replace":
                self._conn.execute("DELETE FROM campaign_items")
                self._conn.execute("DELETE FROM campaigns")
                self._conn.execute("DELETE FROM compliance_records")
                self._conn.execute("DELETE FROM employees")
                self._conn.execute("DELETE FROM compliance_tracks")
                self._conn.execute("DELETE FROM service_contacts")

            for idx, tr in enumerate(tracks):
                slug = tr["slug"]
                tr_color = _sanitize_hex_color(tr.get("color"))
                if mode == "merge":
                    self._conn.execute(
                        """
                        INSERT INTO compliance_tracks (slug, label_en, label_ro, color, has_conditional, sort_order)
                        VALUES (?, ?, ?, ?, ?, ?)
                        ON CONFLICT(slug) DO UPDATE SET
                            has_conditional = MAX(compliance_tracks.has_conditional, excluded.has_conditional)
                        """,
                        (slug, tr["label_en"], tr["label_ro"], tr_color, int(bool(tr.get("has_conditional", False))), 20 + idx),
                    )
                else:
                    self._conn.execute(
                        """
                        INSERT INTO compliance_tracks (slug, label_en, label_ro, color, has_conditional, sort_order)
                        VALUES (?, ?, ?, ?, ?, ?)
                        ON CONFLICT(slug) DO UPDATE SET
                            label_en = excluded.label_en,
                            label_ro = excluded.label_ro,
                            has_conditional = MAX(compliance_tracks.has_conditional, excluded.has_conditional)
                        """,
                        (slug, tr["label_en"], tr["label_ro"], tr_color, int(bool(tr.get("has_conditional", False))), idx + 1),
                    )

            existing_by_id: Dict[int, Dict[str, Any]] = {}
            existing_by_cnp: Dict[str, int] = {}
            existing_by_name_unit: Dict[Tuple[str, str], int] = {}
            name_hits: Dict[str, List[int]] = {}
            if mode == "merge":
                for row in self._conn.execute(
                    """
                    SELECT id, full_name, national_id, service_unit, department,
                           job_title, email, phone, contract_status, suspension_info, notes
                    FROM employees
                    """
                ).fetchall():
                    rd = dict(row)
                    existing_by_id[rd["id"]] = rd
                    cnp_key = parse_cnp(rd.get("national_id"))["digits"] or clean_whitespace(rd.get("national_id"))
                    if cnp_key:
                        existing_by_cnp[cnp_key] = rd["id"]
                    nm = strip_diacritics(rd.get("full_name") or "").lower()
                    un = strip_diacritics(rd.get("service_unit") or "").lower()
                    if nm and un:
                        existing_by_name_unit[(nm, un)] = rd["id"]
                    if nm:
                        name_hits.setdefault(nm, []).append(rd["id"])
            existing_by_unique_name: Dict[str, int] = {nm: ids[0] for nm, ids in name_hits.items() if len(ids) == 1}

            seen_units = set()
            for emp in employees:
                unit = clean_whitespace(emp.get("service_unit"))
                raw_name = clean_whitespace(emp.get("full_name"))
                raw_cnp = parse_cnp(emp.get("national_id"))["digits"] or clean_whitespace(emp.get("national_id"))
                if unit:
                    seen_units.add(unit)
                match_id = None
                if mode == "merge":
                    norm_name = strip_diacritics(raw_name).lower()
                    norm_unit = strip_diacritics(unit).lower()
                    if raw_cnp and raw_cnp in existing_by_cnp:
                        match_id = existing_by_cnp[raw_cnp]
                    elif norm_name and norm_unit and (norm_name, norm_unit) in existing_by_name_unit:
                        match_id = existing_by_name_unit[(norm_name, norm_unit)]
                    elif norm_name and not norm_unit and norm_name in existing_by_unique_name:
                        match_id = existing_by_unique_name[norm_name]

                if match_id:
                    ex = existing_by_id[match_id]
                    merged_name = raw_name or ex["full_name"]
                    merged_cnp = raw_cnp or ex["national_id"]
                    merged_unit = unit or ex["service_unit"]
                    merged_dept = clean_whitespace(emp.get("department")) or ex["department"]
                    merged_job = clean_whitespace(emp.get("job_title")) or ex["job_title"]
                    merged_email = clean_whitespace(emp.get("email")) or ex["email"]
                    merged_phone = clean_whitespace(emp.get("phone")) or ex["phone"]
                    incoming_notes = clean_whitespace(emp.get("notes"))
                    if incoming_notes:
                        merged_notes = incoming_notes
                        merged_status = emp.get("contract_status", ex["contract_status"] or "active")
                        merged_susp = emp.get("suspension_info", "")
                    else:
                        merged_notes = ex["notes"]
                        merged_status = ex["contract_status"] or "active"
                        merged_susp = ex["suspension_info"]

                    self._conn.execute(
                        """
                        UPDATE employees SET
                            full_name = ?, national_id = ?, service_unit = ?, department = ?,
                            job_title = ?, email = ?, phone = ?, contract_status = ?,
                            suspension_info = ?, notes = ?, updated_at = ?
                        WHERE id = ?
                        """,
                        (
                            merged_name, merged_cnp, merged_unit, merged_dept,
                            merged_job, merged_email, merged_phone, merged_status,
                            merged_susp, merged_notes, now, match_id,
                        ),
                    )
                    self._upsert_employee_records(match_id, emp.get("records") or {})
                    updated += 1
                else:
                    if mode == "merge" and not raw_name:
                        skipped += 1
                        continue
                    cur = self._conn.execute(
                        """
                        INSERT INTO employees
                        (full_name, national_id, service_unit, department, job_title, email, phone, contract_status, suspension_info, notes, created_at, updated_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            raw_name, raw_cnp, unit, clean_whitespace(emp.get("department")),
                            clean_whitespace(emp.get("job_title")), clean_whitespace(emp.get("email")),
                            clean_whitespace(emp.get("phone")), emp.get("contract_status", "active"),
                            clean_whitespace(emp.get("suspension_info")), clean_whitespace(emp.get("notes")), now, now,
                        ),
                    )
                    new_id = cur.lastrowid
                    self._upsert_employee_records(new_id, emp.get("records") or {})
                    inserted += 1

            for unit in seen_units:
                self._conn.execute(
                    "INSERT OR IGNORE INTO service_contacts (service_unit, manager_name, manager_email, updated_at) VALUES (?, '', '', ?)",
                    (unit, now),
                )

            self._log_with_undo(
                "IMPORT_COMMIT",
                f"Imported {inserted + updated} employee(s) ({mode} mode: {updated} updated, {inserted} inserted, {skipped} skipped; {len(tracks)} track(s)).",
                snap,
                hygiene or {},
            )
            self._conn.commit()
        return {"inserted": inserted, "updated": updated, "skipped": skipped, "tracks": len(tracks)}

    def list_presets(self) -> List[Dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute("SELECT id, name, config_json, created_at FROM mapping_presets ORDER BY id DESC").fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["config"] = json.loads(d.pop("config_json"))
                out.append(d)
            return out

    def save_preset(self, name: str, config: Dict[str, Any]) -> Dict[str, Any]:
        clean_name = clean_whitespace(name)
        if not clean_name:
            raise ValueError("Preset name is required.")
        now = time.time()
        with self._lock:
            self._conn.execute(
                """
                INSERT INTO mapping_presets (name, config_json, created_at)
                VALUES (?, ?, ?)
                ON CONFLICT(name) DO UPDATE SET config_json = excluded.config_json
                """,
                (clean_name, json.dumps(config, ensure_ascii=False), now),
            )
            row = self._conn.execute("SELECT id, name, config_json, created_at FROM mapping_presets WHERE name = ?", (clean_name,)).fetchone()
            self._conn.commit()
            d = dict(row)
            d["config"] = json.loads(d.pop("config_json"))
            return d

    def delete_preset(self, preset_id: int) -> bool:
        with self._lock:
            cur = self._conn.execute("DELETE FROM mapping_presets WHERE id = ?", (preset_id,))
            self._conn.commit()
            return cur.rowcount > 0

    # --- Scheduling Campaigns ---

    def preview_campaign_matches(
        self,
        track_slug: str,
        date_from: str,
        date_to: str,
        include_overdue: bool = True,
        exclude_inactive: bool = True,
        department: str = "",
        service_unit: str = "",
    ) -> List[Dict[str, Any]]:
        employees = self.list_employees(department=department, service_unit=service_unit)
        matched = []
        for emp in employees:
            if exclude_inactive and emp["contract_status"] != "active":
                continue
            rec = emp["records"].get(track_slug)
            if not rec or not rec.get("valid_until"):
                continue
            v_date = rec["valid_until"]
            if v_date > date_to:
                continue
            if not include_overdue and v_date < date_from:
                continue
            matched.append({"employee": emp, "record": rec})
        matched.sort(key=lambda pair: (pair["record"].get("valid_until") or "9999-12-31", pair["employee"]["service_unit"].lower(), pair["employee"]["full_name"].lower()))
        return matched

    def list_campaigns(self) -> List[Dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute("SELECT * FROM campaigns ORDER BY id DESC").fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["include_overdue"] = bool(d["include_overdue"])
                d["exclude_inactive"] = bool(d["exclude_inactive"])
                counts = self._conn.execute(
                    """
                    SELECT
                        COUNT(*) AS total,
                        SUM(CASE WHEN fa_status = 'fa_ok' THEN 1 ELSE 0 END) AS fa_ok_count,
                        SUM(CASE WHEN applied_to_master = 1 THEN 1 ELSE 0 END) AS applied_count,
                        SUM(CASE WHEN fa_status = 'fa_ok' AND applied_to_master = 0 THEN 1 ELSE 0 END) AS unapplied_fa_count
                    FROM campaign_items WHERE campaign_id = ?
                    """,
                    (d["id"],),
                ).fetchone()
                d["counts"] = {k: int(counts[k] or 0) for k in counts.keys()}
                out.append(d)
            return out

    def get_campaign(self, campaign_id: int) -> Optional[Dict[str, Any]]:
        with self._lock:
            row = self._conn.execute("SELECT * FROM campaigns WHERE id = ?", (campaign_id,)).fetchone()
            if not row:
                return None
            d = dict(row)
            d["include_overdue"] = bool(d["include_overdue"])
            d["exclude_inactive"] = bool(d["exclude_inactive"])
            items_rows = self._conn.execute(
                """
                SELECT ci.*, e.full_name, e.service_unit, e.department, e.job_title, e.email, e.phone, e.contract_status
                FROM campaign_items ci
                JOIN employees e ON e.id = ci.employee_id
                WHERE ci.campaign_id = ?
                ORDER BY COALESCE(ci.snapshot_valid_until, '9999-12-31') ASC, e.service_unit ASC, e.full_name ASC
                """,
                (campaign_id,),
            ).fetchall()
            items = []
            for ir in items_rows:
                it = dict(ir)
                it["applied_to_master"] = bool(it["applied_to_master"])
                it["state"] = compliance_state(it.get("snapshot_valid_until"))
                items.append(it)
            d["items"] = items
            return d

    def create_campaign(self, payload: Dict[str, Any]) -> Dict[str, Any]:
        name = clean_whitespace(payload.get("name"))
        track_slug = clean_whitespace(payload.get("track_slug")) or "occupational_health"
        date_from = parse_date(payload.get("date_from")) or date.today().replace(day=1).isoformat()
        date_to = parse_date(payload.get("date_to"))
        if not name or not date_to:
            raise ValueError("Campaign name and end date are required.")
        include_overdue = bool(payload.get("include_overdue", False))
        exclude_inactive = bool(payload.get("exclude_inactive", True))
        department = clean_whitespace(payload.get("department"))
        service_unit = clean_whitespace(payload.get("service_unit"))

        matches = self.preview_campaign_matches(
            track_slug,
            date_from,
            date_to,
            include_overdue=include_overdue,
            exclude_inactive=exclude_inactive,
            department=department,
            service_unit=service_unit,
        )
        now = time.time()
        with self._lock:
            snap = self._capture_snapshot()
            cur = self._conn.execute(
                """
                INSERT INTO campaigns (name, track_slug, date_from, date_to, include_overdue, exclude_inactive, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, 'active', ?)
                """,
                (name, track_slug, date_from, date_to, int(include_overdue), int(exclude_inactive), now),
            )
            cid = cur.lastrowid
            for m in matches:
                emp = m["employee"]
                rec = m["record"]
                self._conn.execute(
                    """
                    INSERT INTO campaign_items
                    (campaign_id, employee_id, track_slug, snapshot_exam_date, snapshot_duration, snapshot_valid_until, scheduled_date, fa_status, fa_note, applied_to_master, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, '', 0, ?)
                    """,
                    (
                        cid, emp["id"], track_slug, rec.get("exam_date"),
                        rec.get("duration_months"), rec.get("valid_until"), rec.get("scheduled_date"),
                        "to_notify" if rec.get("scheduled_date") else "pending", now,
                    ),
                )
            self._log_with_undo("CAMPAIGN_CREATE", f"Created campaign '{name}' with {len(matches)} employee(s).", snap)
            self._conn.commit()
        return self.get_campaign(cid)  # type: ignore[return-value]

    def delete_campaign(self, campaign_id: int) -> bool:
        with self._lock:
            row = self._conn.execute("SELECT name FROM campaigns WHERE id = ?", (campaign_id,)).fetchone()
            if not row:
                return False
            snap = self._capture_snapshot()
            self._conn.execute("DELETE FROM campaigns WHERE id = ?", (campaign_id,))
            self._conn.execute("DELETE FROM email_templates WHERE scope LIKE ?", (f"campaign:{campaign_id}:%",))
            self._log_with_undo("CAMPAIGN_DELETE", f"Deleted campaign '{row['name']}'.", snap)
            self._conn.commit()
            return True

    def update_campaign_item(self, campaign_id: int, item_id: int, payload: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        now = time.time()
        with self._lock:
            row = self._conn.execute(
                "SELECT * FROM campaign_items WHERE id = ? AND campaign_id = ?",
                (item_id, campaign_id),
            ).fetchone()
            if not row:
                return None
            sched = parse_date(payload.get("scheduled_date")) if "scheduled_date" in payload else row["scheduled_date"]
            fa_status = clean_whitespace(payload.get("fa_status")) if "fa_status" in payload else row["fa_status"]
            fa_note = clean_whitespace(payload.get("fa_note")) if "fa_note" in payload else row["fa_note"]
            self._conn.execute(
                "UPDATE campaign_items SET scheduled_date = ?, fa_status = ?, fa_note = ?, updated_at = ? WHERE id = ?",
                (sched, fa_status or "pending", fa_note, now, item_id),
            )
            # Also reflect scheduled date back into employee record while in-flight
            if "scheduled_date" in payload and not row["applied_to_master"]:
                self._conn.execute(
                    "UPDATE compliance_records SET scheduled_date = ? WHERE employee_id = ? AND track_slug = ?",
                    (sched, row["employee_id"], row["track_slug"]),
                )
            self._conn.commit()
        return self.get_campaign(campaign_id)

    def bulk_update_campaign_items(self, campaign_id: int, payload: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        now = time.time()
        service_filter = clean_whitespace(payload.get("service_unit"))
        has_sched = "scheduled_date" in payload and bool(clean_whitespace(payload.get("scheduled_date")))
        has_fa = "fa_status" in payload and bool(clean_whitespace(payload.get("fa_status")))
        sched_val = parse_date(payload.get("scheduled_date")) if has_sched else None
        fa_val = clean_whitespace(payload.get("fa_status")) if has_fa else None

        with self._lock:
            camp = self._conn.execute("SELECT id FROM campaigns WHERE id = ?", (campaign_id,)).fetchone()
            if not camp:
                return None
            snap = self._capture_snapshot()
            rows = self._conn.execute(
                """
                SELECT ci.id, ci.employee_id, ci.track_slug, ci.applied_to_master, e.service_unit
                FROM campaign_items ci JOIN employees e ON e.id = ci.employee_id
                WHERE ci.campaign_id = ?
                """,
                (campaign_id,),
            ).fetchall()
            updated_cnt = 0
            for r in rows:
                if service_filter and r["service_unit"] != service_filter:
                    continue
                if has_sched:
                    self._conn.execute("UPDATE campaign_items SET scheduled_date = ?, updated_at = ? WHERE id = ?", (sched_val, now, r["id"]))
                    if not r["applied_to_master"]:
                        self._conn.execute(
                            "UPDATE compliance_records SET scheduled_date = ? WHERE employee_id = ? AND track_slug = ?",
                            (sched_val, r["employee_id"], r["track_slug"]),
                        )
                if has_fa:
                    self._conn.execute("UPDATE campaign_items SET fa_status = ?, updated_at = ? WHERE id = ?", (fa_val, now, r["id"]))
                updated_cnt += 1
            self._log_with_undo("CAMPAIGN_BULK", f"Bulk updated {updated_cnt} item(s) in campaign #{campaign_id}.", snap)
            self._conn.commit()
        return self.get_campaign(campaign_id)

    def apply_campaign_fa(self, campaign_id: int) -> Dict[str, Any]:
        """Promote completed FA rows back into Master DB and recalculate Valid Until dates."""
        now = time.time()
        today_iso = date.today().isoformat()
        with self._lock:
            camp = self._conn.execute("SELECT * FROM campaigns WHERE id = ?", (campaign_id,)).fetchone()
            if not camp:
                raise ValueError("Campaign not found.")
            snap = self._capture_snapshot()
            ready = self._conn.execute(
                "SELECT * FROM campaign_items WHERE campaign_id = ? AND fa_status = 'fa_ok' AND applied_to_master = 0",
                (campaign_id,),
            ).fetchall()
            applied_count = 0
            for item in ready:
                rec = self._conn.execute(
                    "SELECT * FROM compliance_records WHERE employee_id = ? AND track_slug = ?",
                    (item["employee_id"], item["track_slug"]),
                ).fetchone()
                dur = (rec["duration_months"] if rec else None) or item["snapshot_duration"] or 12
                new_exam = parse_date(item["scheduled_date"]) or today_iso
                new_valid = add_months(new_exam, dur)
                self._conn.execute(
                    """
                    INSERT INTO compliance_records (employee_id, track_slug, exam_date, duration_months, valid_until, conditional, scheduled_date)
                    VALUES (?, ?, ?, ?, ?, ?, NULL)
                    ON CONFLICT(employee_id, track_slug) DO UPDATE SET
                        exam_date = excluded.exam_date,
                        duration_months = excluded.duration_months,
                        valid_until = excluded.valid_until,
                        scheduled_date = NULL
                    """,
                    (item["employee_id"], item["track_slug"], new_exam, dur, new_valid, int(rec["conditional"]) if rec else 0),
                )
                self._conn.execute(
                    "UPDATE campaign_items SET applied_to_master = 1, updated_at = ? WHERE id = ?",
                    (now, item["id"]),
                )
                applied_count += 1

            remaining = self._conn.execute(
                "SELECT COUNT(*) FROM campaign_items WHERE campaign_id = ? AND applied_to_master = 0",
                (campaign_id,),
            ).fetchone()[0]
            if applied_count > 0 and remaining == 0:
                self._conn.execute("UPDATE campaigns SET status = 'completed' WHERE id = ?", (campaign_id,))
            self._log_with_undo(
                "APPLY_FA_MASTER",
                f"Applied {applied_count} completed FA checkup(s) from '{camp['name']}' to Master DB.",
                snap,
            )
            self._conn.commit()
        return {"applied_count": applied_count, "campaign": self.get_campaign(campaign_id)}

    # --- Contacts, Audit & Dashboard ---

    @staticmethod
    def _normalize_extra_recipients(raw: Any) -> List[Dict[str, str]]:
        if raw is None:
            return []
        items = raw
        if isinstance(raw, str):
            raw_s = raw.strip()
            if not raw_s:
                return []
            try:
                parsed = json.loads(raw_s)
                items = parsed if isinstance(parsed, list) else [raw_s]
            except ValueError:
                items = re.split(r"[,;\n]+", raw_s)
        if not isinstance(items, list):
            return []
        out: List[Dict[str, str]] = []
        seen_emails: set[str] = set()
        for entry in items:
            if isinstance(entry, dict):
                name = clean_whitespace(entry.get("name"))
                raw_emails = clean_whitespace(entry.get("email"))
            else:
                name = ""
                raw_emails = clean_whitespace(entry)
            if not raw_emails:
                continue
            for part in re.split(r"[,;\n]+", raw_emails):
                email_val = clean_whitespace(part)
                if not email_val:
                    continue
                low = email_val.lower()
                if low in seen_emails:
                    continue
                seen_emails.add(low)
                out.append({"name": name, "email": email_val})
        return out

    def list_contacts(self) -> List[Dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute("SELECT * FROM service_contacts ORDER BY service_unit ASC").fetchall()
            out: List[Dict[str, Any]] = []
            for r in rows:
                d = dict(r)
                d["extra_recipients"] = self._normalize_extra_recipients(d.get("extra_recipients_json"))
                out.append(d)
            return out

    def get_contacts_map(self) -> Dict[str, Dict[str, Any]]:
        return {c["service_unit"]: c for c in self.list_contacts()}

    def get_email_templates(self, lang: str = "en", campaign_id: Optional[int] = None) -> Dict[str, Any]:
        l = "ro" if lang == "ro" else "en"
        with self._lock:
            row = self._conn.execute(
                "SELECT subject, body FROM email_templates WHERE scope = ?",
                (f"global:{l}",),
            ).fetchone()
            global_obj = (
                {"subject": row["subject"], "body": row["body"], "is_custom": True}
                if row
                else {"subject": "", "body": "", "is_custom": False}
            )
            overrides: Dict[str, Dict[str, str]] = {}
            if campaign_id is not None:
                prefix = f"campaign:{int(campaign_id)}:{l}:"
                ov_rows = self._conn.execute(
                    "SELECT scope, subject, body FROM email_templates WHERE scope LIKE ?",
                    (f"{prefix}%",),
                ).fetchall()
                for ov in ov_rows:
                    unit = ov["scope"][len(prefix):]
                    if unit:
                        overrides[unit] = {"subject": ov["subject"], "body": ov["body"]}
            return {"global": global_obj, "overrides": overrides}

    def save_global_email_template(
        self, lang: str, subject: str, body: str, reset: bool = False
    ) -> Dict[str, Any]:
        l = "ro" if lang == "ro" else "en"
        scope = f"global:{l}"
        now = time.time()
        with self._lock:
            if reset or (not subject.strip() and not body.strip()):
                self._conn.execute("DELETE FROM email_templates WHERE scope = ?", (scope,))
                self._log("EMAIL_TEMPLATE_UPDATE", f"Reset global {l.upper()} email template to default.")
            else:
                self._conn.execute(
                    """
                    INSERT INTO email_templates (scope, subject, body, updated_at)
                    VALUES (?, ?, ?, ?)
                    ON CONFLICT(scope) DO UPDATE SET
                        subject = excluded.subject,
                        body = excluded.body,
                        updated_at = excluded.updated_at
                    """,
                    (scope, subject, body, now),
                )
                self._log("EMAIL_TEMPLATE_UPDATE", f"Updated global {l.upper()} email template.")
            self._conn.commit()
        return self.get_email_templates(l)

    def save_service_email_override(
        self,
        campaign_id: int,
        lang: str,
        service_unit: str,
        subject: str,
        body: str,
        reset: bool = False,
    ) -> Dict[str, Any]:
        l = "ro" if lang == "ro" else "en"
        unit = clean_whitespace(service_unit)
        if not unit:
            raise ValueError("Service unit is required.")
        scope = f"campaign:{int(campaign_id)}:{l}:{unit}"
        now = time.time()
        with self._lock:
            if reset or (not subject.strip() and not body.strip()):
                self._conn.execute("DELETE FROM email_templates WHERE scope = ?", (scope,))
                self._log("EMAIL_DRAFT_UPDATE", f"Reverted draft for '{unit}' to global template.")
            else:
                self._conn.execute(
                    """
                    INSERT INTO email_templates (scope, subject, body, updated_at)
                    VALUES (?, ?, ?, ?)
                    ON CONFLICT(scope) DO UPDATE SET
                        subject = excluded.subject,
                        body = excluded.body,
                        updated_at = excluded.updated_at
                    """,
                    (scope, subject, body, now),
                )
                self._log("EMAIL_DRAFT_UPDATE", f"Customized email draft for '{unit}'.")
            self._conn.commit()
        return self.get_email_templates(l, campaign_id=campaign_id)

    def upsert_contacts(self, items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        now = time.time()
        with self._lock:
            snap = self._capture_snapshot()
            for item in items:
                unit = clean_whitespace(item.get("service_unit"))
                if not unit:
                    continue
                has_extra = "extra_recipients" in item
                extra_json = json.dumps(self._normalize_extra_recipients(item.get("extra_recipients")), ensure_ascii=False) if has_extra else None
                if has_extra:
                    self._conn.execute(
                        """
                        INSERT INTO service_contacts (service_unit, manager_name, manager_email, extra_recipients_json, updated_at)
                        VALUES (?, ?, ?, ?, ?)
                        ON CONFLICT(service_unit) DO UPDATE SET
                            manager_name = excluded.manager_name,
                            manager_email = excluded.manager_email,
                            extra_recipients_json = excluded.extra_recipients_json,
                            updated_at = excluded.updated_at
                        """,
                        (unit, clean_whitespace(item.get("manager_name")), clean_whitespace(item.get("manager_email")), extra_json, now),
                    )
                else:
                    self._conn.execute(
                        """
                        INSERT INTO service_contacts (service_unit, manager_name, manager_email, extra_recipients_json, updated_at)
                        VALUES (?, ?, ?, '[]', ?)
                        ON CONFLICT(service_unit) DO UPDATE SET
                            manager_name = excluded.manager_name,
                            manager_email = excluded.manager_email,
                            updated_at = excluded.updated_at
                        """,
                        (unit, clean_whitespace(item.get("manager_name")), clean_whitespace(item.get("manager_email")), now),
                    )
            self._log_with_undo("CONTACTS_UPDATE", f"Updated directory contacts for {len(items)} service unit(s).", snap)
            self._conn.commit()
        return self.list_contacts()

    def delete_contact(self, service_unit: str) -> bool:
        unit = clean_whitespace(service_unit)
        with self._lock:
            snap = self._capture_snapshot()
            cur = self._conn.execute("DELETE FROM service_contacts WHERE service_unit = ?", (unit,))
            if cur.rowcount > 0:
                self._log_with_undo("CONTACT_DELETE", f"Removed directory contact '{unit}'.", snap)
            self._conn.commit()
            return cur.rowcount > 0

    def prune_unused_contacts(self) -> int:
        with self._lock:
            snap = self._capture_snapshot()
            cur = self._conn.execute(
                """
                DELETE FROM service_contacts
                WHERE service_unit NOT IN (
                    SELECT DISTINCT service_unit FROM employees WHERE TRIM(service_unit) != ''
                )
                """
            )
            removed = int(cur.rowcount or 0)
            if removed > 0:
                self._log_with_undo("CONTACTS_PRUNE", f"Removed {removed} unused service unit contact(s).", snap)
            self._conn.commit()
            return removed

    def list_audit_log(self, limit: int = 50) -> List[Dict[str, Any]]:
        with self._lock:
            snap_ids = {r[0] for r in self._conn.execute("SELECT audit_id FROM undo_snapshots").fetchall()}
            rows = self._conn.execute("SELECT * FROM audit_log ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["details"] = json.loads(d.pop("details_json") or "{}")
                d["can_undo"] = d["id"] in snap_ids
                out.append(d)
            return out

    def undo_audit_action(self, audit_id: Optional[int] = None) -> Dict[str, Any]:
        """Restore workspace tables from pre-action snapshot (parent-first FK-safe order)."""
        with self._lock:
            if audit_id is not None:
                row = self._conn.execute("SELECT * FROM undo_snapshots WHERE audit_id = ? ORDER BY id DESC LIMIT 1", (audit_id,)).fetchone()
            else:
                row = self._conn.execute("SELECT * FROM undo_snapshots ORDER BY id DESC LIMIT 1").fetchone()
            if not row:
                raise ValueError("No undo snapshot available for this action.")
            snap = json.loads(row["snapshot_json"])

            self._conn.execute("DELETE FROM campaign_items")
            self._conn.execute("DELETE FROM campaigns")
            self._conn.execute("DELETE FROM compliance_records")
            self._conn.execute("DELETE FROM employees")
            self._conn.execute("DELETE FROM compliance_tracks")
            self._conn.execute("DELETE FROM service_contacts")

            for tr in snap.get("compliance_tracks", []):
                self._conn.execute(
                    "INSERT INTO compliance_tracks (id, slug, label_en, label_ro, color, has_conditional, sort_order) VALUES (?, ?, ?, ?, ?, ?, ?)",
                    (tr["id"], tr["slug"], tr["label_en"], tr["label_ro"], tr["color"], tr["has_conditional"], tr["sort_order"]),
                )
            for e in snap.get("employees", []):
                self._conn.execute(
                    """
                    INSERT INTO employees
                    (id, full_name, national_id, service_unit, department, job_title, email, phone, contract_status, suspension_info, notes, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        e["id"], e["full_name"], e["national_id"], e["service_unit"], e["department"],
                        e["job_title"], e["email"], e["phone"], e["contract_status"],
                        e["suspension_info"], e["notes"], e["created_at"], e["updated_at"],
                    ),
                )
            for rec in snap.get("compliance_records", []):
                self._conn.execute(
                    """
                    INSERT INTO compliance_records
                    (id, employee_id, track_slug, exam_date, duration_months, valid_until, conditional, scheduled_date)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (rec["id"], rec["employee_id"], rec["track_slug"], rec["exam_date"], rec["duration_months"], rec["valid_until"], rec["conditional"], rec["scheduled_date"]),
                )
            for c in snap.get("campaigns", []):
                self._conn.execute(
                    """
                    INSERT INTO campaigns
                    (id, name, track_slug, date_from, date_to, include_overdue, exclude_inactive, status, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (c["id"], c["name"], c["track_slug"], c["date_from"], c["date_to"], c["include_overdue"], c["exclude_inactive"], c["status"], c["created_at"]),
                )
            for ci in snap.get("campaign_items", []):
                self._conn.execute(
                    """
                    INSERT INTO campaign_items
                    (id, campaign_id, employee_id, track_slug, snapshot_exam_date, snapshot_duration, snapshot_valid_until, scheduled_date, fa_status, fa_note, applied_to_master, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (ci["id"], ci["campaign_id"], ci["employee_id"], ci["track_slug"], ci["snapshot_exam_date"], ci["snapshot_duration"], ci["snapshot_valid_until"], ci["scheduled_date"], ci["fa_status"], ci["fa_note"], ci["applied_to_master"], ci["updated_at"]),
                )
            for ct in snap.get("service_contacts", []):
                self._conn.execute(
                    "INSERT INTO service_contacts (service_unit, manager_name, manager_email, extra_recipients_json, updated_at) VALUES (?, ?, ?, ?, ?)",
                    (ct["service_unit"], ct["manager_name"], ct["manager_email"], ct.get("extra_recipients_json", "[]"), ct["updated_at"]),
                )

            self._conn.execute("DELETE FROM undo_snapshots WHERE id >= ?", (row["id"],))
            self._log("UNDO_RESTORE", f"Reverted: {row['summary']}")
            self._conn.commit()
            return {"undone_summary": row["summary"], "employees_count": len(snap.get("employees", []))}

    def get_dashboard(self) -> Dict[str, Any]:
        tracks = self.list_tracks()
        employees = self.list_employees()
        campaigns = self.list_campaigns()
        contacts = self.list_contacts()

        active_emps = [e for e in employees if e["contract_status"] == "active"]
        suspended_cnt = sum(1 for e in employees if e["contract_status"] == "suspended")
        ended_cnt = sum(1 for e in employees if e["contract_status"] == "ended")

        track_stats: List[Dict[str, Any]] = []
        total_overdue = 0
        total_due_30 = 0
        total_due_60 = 0
        total_valid = 0
        urgent_items: List[Dict[str, Any]] = []

        for tr in tracks:
            slug = tr["slug"]
            counts = {"overdue": 0, "due_30": 0, "due_60": 0, "valid": 0, "missing": 0, "conditional": 0, "enrolled": 0}
            for emp in active_emps:
                rec = emp["records"].get(slug)
                if not rec:
                    continue
                counts["enrolled"] += 1
                if rec.get("conditional"):
                    counts["conditional"] += 1
                st = rec.get("state", "missing")
                counts[st] = counts.get(st, 0) + 1
                if st in ("overdue", "due_30", "due_60"):
                    urgent_items.append({
                        "employee_id": emp["id"],
                        "full_name": emp["full_name"],
                        "service_unit": emp["service_unit"],
                        "track_slug": slug,
                        "track_label_en": tr["label_en"],
                        "track_label_ro": tr["label_ro"],
                        "duration_months": rec.get("duration_months"),
                        "valid_until": rec.get("valid_until"),
                        "scheduled_date": rec.get("scheduled_date"),
                        "conditional": bool(rec.get("conditional")),
                        "days_left": rec.get("days_left"),
                        "state": st,
                    })
            total_overdue += counts["overdue"]
            total_due_30 += counts["due_30"]
            total_due_60 += counts["due_60"]
            total_valid += counts["valid"]
            track_stats.append({**tr, "counts": counts})

        urgent_items.sort(key=lambda x: (x["days_left"] if x["days_left"] is not None else 9999))

        # Per-service-unit heatmap across all active records
        unit_buckets: Dict[str, Dict[str, Any]] = {}
        for emp in employees:
            u = emp["service_unit"] or "Unassigned"
            b = unit_buckets.setdefault(
                u,
                {
                    "service_unit": u,
                    "department": emp["department"],
                    "headcount": 0,
                    "active": 0,
                    "overdue": 0,
                    "due_30": 0,
                    "due_60": 0,
                    "valid": 0,
                    "short_cycle": 0,
                },
            )
            b["headcount"] += 1
            if emp["contract_status"] == "active":
                b["active"] += 1
                for rec in emp["records"].values():
                    st = rec.get("state", "missing")
                    if st in b:
                        b[st] += 1
                    if rec.get("duration_months") and rec["duration_months"] <= 6:
                        b["short_cycle"] += 1

        service_heatmap = sorted(
            unit_buckets.values(),
            key=lambda x: (-x["overdue"], -x["due_30"], x["service_unit"].lower()),
        )

        departments = sorted({e["department"] for e in employees if e["department"]})
        service_units = sorted({e["service_unit"] for e in employees if e["service_unit"]})
        job_titles = sorted({e["job_title"] for e in employees if e["job_title"]})
        unit_employees: Dict[str, List[Dict[str, Any]]] = {}
        for emp in employees:
            if emp["contract_status"] == "ended":
                continue
            unit_key = emp["service_unit"] or "Unassigned"
            unit_employees.setdefault(unit_key, []).append({
                "id": emp["id"],
                "full_name": emp["full_name"],
                "email": emp.get("email") or "",
            })
        for unit_key in unit_employees:
            unit_employees[unit_key].sort(key=lambda x: x["full_name"].lower())

        return {
            "summary": {
                "total_employees": len(employees),
                "active_employees": len(active_emps),
                "suspended_employees": suspended_cnt,
                "ended_employees": ended_cnt,
                "overdue_checks": total_overdue,
                "due_30_checks": total_due_30,
                "due_60_checks": total_due_60,
                "valid_checks": total_valid,
                "active_campaigns": sum(1 for c in campaigns if c["status"] == "active"),
            },
            "tracks": track_stats,
            "service_heatmap": service_heatmap,
            "urgent_items": urgent_items[:15],
            "campaigns": campaigns,
            "contacts": contacts,
            "unit_employees": unit_employees,
            "filters": {"departments": departments, "service_units": service_units, "job_titles": job_titles},
            "audit_recent": self.list_audit_log(limit=10),
        }
