"""Multi-format file ingestion, positional duplicate-header disambiguation, and schema cleanup."""

from __future__ import annotations

import csv
import io
import json
import os
import re
import sqlite3
import tempfile
import zipfile
from datetime import date, datetime, time as dt_time
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException

from engine.dates_and_cnp import (
    add_months,
    clean_whitespace,
    parse_boolean_cond,
    parse_cnp,
    parse_contract_from_notes,
    parse_date,
    parse_duration_months,
    strip_diacritics,
)

_TRACK_BLUEPRINTS: Dict[str, Dict[str, Any]] = {
    "occupational_health": {
        "slug": "occupational_health",
        "label_en": "Occupational Health",
        "label_ro": "Medicina Muncii",
        "color": "#2563eb",
        "has_conditional": True,
    },
    "traffic_safety": {
        "slug": "traffic_safety",
        "label_en": "Traffic Safety",
        "label_ro": "Siguranța Circulației",
        "color": "#7c3aed",
        "has_conditional": False,
    },
    "compliance": {
        "slug": "compliance",
        "label_en": "Compliance Check",
        "label_ro": "Verificare Conformitate",
        "color": "#059669",
        "has_conditional": False,
    },
}

_IDENTITY_KEYWORDS: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    ("ignore", ("nr crt", "nr.", "nrcrt", "no.", "row #", "row no")),
    ("full_name", ("nume si prenume", "nume prenume", "full name", "employee name", "nume", "salariat", "angajat", "employee", "person")),
    ("service_unit", ("compartiment", "serviciu", "service unit", "service", "unitate", "sectie", "birou", "team", "unit")),
    ("department", ("departament", "department", "directie", "division", "directorate", "branch", "divizie")),
    ("job_title", ("functie", "job title", "role", "position", "post", "titlu", "job", "ocupatie")),
    ("national_id", ("cnp", "national id", "ssn", "personal id", "cod numeric")),
    ("email", ("e-mail", "email", "mail")),
    ("phone", ("telefon", "tel.", "tel", "phone", "mobile", "mobil")),
    ("notes", ("observatii", "observatie", "remarks", "notes", "note", "comentarii", "comments", "mentiuni")),
)

_TRACK_MODIFIER_KEYWORDS: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    ("duration_months", ("durata", "duration", "luni", "months", "period", "perioada", "interval", "recert")),
    ("valid_until", ("valid until", "validitate", "valid", "expira", "expiry", "expires", "due date", "scadent", "valabil")),
    ("conditional", ("cond.", "cond", "conditionat", "conditional", "restriction", "restrictii")),
    ("scheduled_date", ("programare", "scheduled", "appointment", "booking", "planned")),
    ("exam_date", ("exam date", "last checkup", "completed", "issued", "data control", "data fisa", "data ultimei")),
)

_KNOWN_TRACK_ANCHORS: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    ("occupational_health", ("aptitudine", "medicina muncii", "fisa aptitudine", "occupational", "medical", "vizita medicala", "health check")),
    ("traffic_safety", ("siguranta circulatiei", "siguranta", "traffic safety", "transport safety", "fleet safety", "driving", "transport")),
)

_GENERIC_TRACK_WORDS = (
    "ssm", "psi", "iscir", "cert", "certificate", "certification",
    "license", "training", "safety", "audit", "compliance",
    "inspection", "permis", "autorizatie", "atestat",
)

_TRACK_PALETTE = ("#2563eb", "#7c3aed", "#059669", "#d97706", "#0891b2", "#dc2626")


def _slugify(text: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", strip_diacritics(text).lower()).strip("_")
    return s or "compliance"


def _decode_text_bytes(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1250", "latin-1"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def _score_header_candidate(row: List[Any]) -> float:
    non_empty = [clean_whitespace(c) for c in row if clean_whitespace(c)]
    if len(non_empty) < 2:
        return -1.0
    known_tokens = {
        "nr", "crt", "nume", "name", "cnp", "compartiment", "departament",
        "department", "service", "aptitudine", "siguranta", "durata", "valid",
        "functie", "role", "mail", "email", "tel", "phone", "observatii", "notes",
        "programare", "cond", "expiry", "cert", "ssm", "psi",
    }
    hits = 0
    for cell in non_empty:
        norm = strip_diacritics(cell).lower()
        if any(tok in norm for tok in known_tokens):
            hits += 1
    str_ratio = sum(1 for c in non_empty if not re.fullmatch(r"[\d.,-]+", c)) / len(non_empty)
    return hits * 3.0 + str_ratio * 2.0 + min(len(non_empty), 20) * 0.2


def _extract_headers_and_rows(matrix: List[List[Any]]) -> Tuple[List[str], List[List[Any]]]:
    cleaned_rows = []
    for r in matrix:
        row_list = [None if c is None else c for c in r]
        if any(clean_whitespace(c) for c in row_list):
            cleaned_rows.append(row_list)
    if not cleaned_rows:
        return [], []

    best_idx = 0
    best_score = -1.0
    for idx in range(min(10, len(cleaned_rows))):
        sc = _score_header_candidate(cleaned_rows[idx])
        if sc > best_score:
            best_score = sc
            best_idx = idx

    raw_hdrs = cleaned_rows[best_idx]
    max_len = max(len(r) for r in cleaned_rows[best_idx:])
    headers: List[str] = []
    for i in range(max_len):
        val = clean_whitespace(raw_hdrs[i]) if i < len(raw_hdrs) else ""
        headers.append(val or f"Column {i + 1}")

    data_rows: List[List[Any]] = []
    for r in cleaned_rows[best_idx + 1 :]:
        padded = list(r) + [None] * (max_len - len(r))
        # Skip repeated header rows inside Excel print exports
        row_heads = [clean_whitespace(padded[i]) for i in range(min(len(headers), 4))]
        if row_heads == headers[: len(row_heads)]:
            continue
        if any(clean_whitespace(c) for c in padded):
            data_rows.append(padded[:max_len])
    return headers, data_rows


def _normalize_excel_cell(val: Any) -> Any:
    """Convert native Excel date/datetime/time cells to clean JSON-safe strings."""
    if isinstance(val, datetime):
        return val.date().isoformat() if val.hour == 0 and val.minute == 0 and val.second == 0 else val.isoformat()
    if isinstance(val, (date, dt_time)):
        return val.isoformat()
    return val


def load_tabular_file(
    filename: str,
    raw_bytes: bytes,
    sheet_name: Optional[str] = None,
    table_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Load Excel (.xlsx/.xlsm), CSV/TSV, JSON, or SQLite (.db/.sqlite) into headers + rows."""
    ext = os.path.splitext(filename.lower())[1]

    if ext in {".xlsx", ".xlsm"}:
        try:
            wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
            try:
                sheets = list(wb.sheetnames)
                chosen = sheet_name if sheet_name in sheets else None
                if not chosen:
                    for s in sheets:
                        ws = wb[s]
                        if any(any(v is not None for v in row) for row in ws.iter_rows(max_row=5, values_only=True)):
                            chosen = s
                            break
                    chosen = chosen or (sheets[0] if sheets else None)
                if not chosen:
                    return {"format": "xlsx", "sheets": [], "tables": [], "selected_source": "", "headers": [], "rows": []}
                ws = wb[chosen]
                matrix = [[_normalize_excel_cell(c) for c in row] for row in ws.iter_rows(values_only=True)]
            finally:
                wb.close()
        except (zipfile.BadZipFile, InvalidFileException, OSError, KeyError, ValueError) as exc:
            raise ValueError("Invalid or corrupted Excel workbook.") from exc
        headers, rows = _extract_headers_and_rows(matrix)
        return {
            "format": "xlsx",
            "sheets": sheets,
            "tables": [],
            "selected_source": chosen,
            "headers": headers,
            "rows": rows,
        }

    if ext in {".csv", ".tsv", ".txt"}:
        text = _decode_text_bytes(raw_bytes)
        sample = text[:4096]
        delim = "\t" if ext == ".tsv" else ","
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            delim = dialect.delimiter
        except csv.Error:
            if sample.count(";") > sample.count(",") and sample.count(";") >= sample.count("\t"):
                delim = ";"
            elif sample.count("\t") > sample.count(","):
                delim = "\t"
        reader = csv.reader(io.StringIO(text), delimiter=delim)
        matrix = [row for row in reader]
        headers, rows = _extract_headers_and_rows(matrix)
        return {
            "format": "csv",
            "delimiter": delim,
            "sheets": [],
            "tables": [],
            "selected_source": os.path.basename(filename),
            "headers": headers,
            "rows": rows,
        }

    if ext == ".json":
        text = _decode_text_bytes(raw_bytes)
        try:
            payload = json.loads(text)
        except json.JSONDecodeError as exc:
            raise ValueError("Invalid JSON file.") from exc
        if isinstance(payload, dict):
            for key in ("employees", "rows", "records", "data", "items"):
                if isinstance(payload.get(key), list):
                    payload = payload[key]
                    break
        if not isinstance(payload, list):
            raise ValueError("JSON file must contain an array of records or an {employees: [...]} object.")
        headers_set: List[str] = []
        for obj in payload:
            if isinstance(obj, dict):
                for k in obj.keys():
                    ks = clean_whitespace(k)
                    if ks and ks not in headers_set:
                        headers_set.append(ks)
        rows = [[obj.get(h) if isinstance(obj, dict) else None for h in headers_set] for obj in payload]
        return {
            "format": "json",
            "sheets": [],
            "tables": [],
            "selected_source": os.path.basename(filename),
            "headers": headers_set,
            "rows": rows,
        }

    if ext in {".db", ".sqlite", ".sqlite3"}:
        fd, tmp_path = tempfile.mkstemp(suffix=".sqlite")
        os.close(fd)
        try:
            with open(tmp_path, "wb") as f:
                f.write(raw_bytes)
            ro_uri = f"{Path(tmp_path).resolve().as_uri()}?mode=ro"
            conn = sqlite3.connect(ro_uri, uri=True)
            try:
                tables = [
                    r[0]
                    for r in conn.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
                    ).fetchall()
                ]
                chosen = table_name if table_name in tables else None
                if not chosen and tables:
                    # Prefer largest employee-like table
                    best_tbl = tables[0]
                    best_cnt = -1
                    for tbl in tables:
                        safe_tbl = tbl.replace('"', '""')
                        cnt = conn.execute(f'SELECT COUNT(*) FROM "{safe_tbl}"').fetchone()[0]
                        bonus = 1000 if any(k in tbl.lower() for k in ("emp", "angaj", "staff", "worker")) else 0
                        if cnt + bonus > best_cnt:
                            best_cnt = cnt + bonus
                            best_tbl = tbl
                    chosen = best_tbl
                if not chosen:
                    return {"format": "sqlite", "sheets": [], "tables": [], "selected_source": "", "headers": [], "rows": []}
                safe_chosen = chosen.replace('"', '""')
                cur = conn.execute(f'SELECT * FROM "{safe_chosen}"')
                headers = [d[0] for d in (cur.description or [])]
                rows = [list(r) for r in cur.fetchall()]
                return {
                    "format": "sqlite",
                    "sheets": [],
                    "tables": tables,
                    "selected_source": chosen,
                    "headers": headers,
                    "rows": rows,
                }
            except sqlite3.DatabaseError as exc:
                raise ValueError("Invalid or corrupted SQLite database file.") from exc
            finally:
                conn.close()
        finally:
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    raise ValueError(f"Unsupported file format '{ext or 'unknown'}'. Use .xlsx, .csv, .tsv, .json, or .sqlite/.db.")


def _track_meta(slug: str, raw_header: str = "") -> Dict[str, Any]:
    if slug in _TRACK_BLUEPRINTS:
        return dict(_TRACK_BLUEPRINTS[slug])
    title = clean_whitespace(raw_header) or slug.replace("_", " ").title()
    return {
        "slug": slug,
        "label_en": title,
        "label_ro": title,
        "color": _TRACK_PALETTE[len(slug) % len(_TRACK_PALETTE)],
        "has_conditional": False,
    }


def _match_header_role(
    header: str,
    current_track: Optional[str],
    used_identity: Set[str],
    sample_vals: List[Any],
) -> Tuple[str, Optional[str], Optional[Dict[str, Any]], str]:
    """Return (target_field, track_slug, new_track_meta, confidence)."""
    norm = strip_diacritics(header).lower()
    raw_clean = clean_whitespace(header)

    # 1. Exact/strong track anchors (must precede generic modifiers so "Siguranta" binds track!)
    for slug, terms in _KNOWN_TRACK_ANCHORS:
        if any(norm == t or norm.startswith(t + " ") or t in norm for t in terms):
            # Disambiguate if header ALSO includes a modifier like "Programare Siguranta"
            if any(m in norm for m in ("programare", "scheduled", "appointment")):
                return f"track.{slug}.scheduled_date", slug, _track_meta(slug), "high"
            if any(m in norm for m in ("valid", "expir", "due")):
                return f"track.{slug}.valid_until", slug, _track_meta(slug), "high"
            if any(m in norm for m in ("durata", "months", "luni", "period")):
                return f"track.{slug}.duration_months", slug, _track_meta(slug), "high"
            return f"track.{slug}.exam_date", slug, _track_meta(slug), "high"

    # 2. Identity fields (skip duplicates if primary identity already claimed cleanly)
    for field, terms in _IDENTITY_KEYWORDS:
        if any(norm == t or (len(t) >= 3 and re.search(rf"(?<![a-z0-9]){re.escape(t)}(?![a-z0-9])", norm)) for t in terms):
            if field == "ignore":
                return "ignore", None, None, "high"
            if field not in used_identity:
                return field, None, None, "high"

    # 3. Positional track modifier keywords (Durata, Valid, Cond., Programare, Exam Date)
    active_slug = current_track or "compliance"
    for attr, terms in _TRACK_MODIFIER_KEYWORDS:
        if any(norm == t or re.search(rf"(?<![a-z0-9]){re.escape(t)}(?![a-z0-9])", norm) for t in terms):
            # Handle compound prefixed headers like "cert_expiry" or "ssm_valid"
            for word in _GENERIC_TRACK_WORDS:
                if word in norm:
                    active_slug = _slugify(word)
                    break
            return f"track.{active_slug}.{attr}", active_slug, _track_meta(active_slug, active_slug.title()), "high"

    # 4. Generic compliance/cert/SSM track anchor header (e.g. "SSM", "Cert Type", "ISCIR Exam")
    for word in _GENERIC_TRACK_WORDS:
        if re.search(rf"(?<![a-z0-9]){re.escape(word)}(?![a-z0-9])", norm):
            # Clean title up to any qualifier
            base = re.sub(r"\b(date|exam|status|valid)\b", "", norm).strip() or word
            slug = _slugify(base)
            return f"track.{slug}.exam_date", slug, _track_meta(slug, raw_clean), "high"

    # 5. Content-sniffing fallback on first 20 sample values
    non_empty = [v for v in sample_vals if clean_whitespace(v)]
    if non_empty:
        # 13-digit Romanian CNP check
        if "national_id" not in used_identity:
            cnp_hits = sum(1 for v in non_empty if len(re.sub(r"\D", "", str(v).split(".")[0])) == 13)
            if cnp_hits >= max(1, len(non_empty) // 2):
                return "national_id", None, None, "sniffed"
        # Email check
        if "email" not in used_identity:
            mail_hits = sum(1 for v in non_empty if "@" in str(v) and "." in str(v))
            if mail_hits >= max(1, len(non_empty) // 2):
                return "email", None, None, "sniffed"
        # Date check (must precede phone so ISO 2026-11-27 doesn't match digit-dash phone regex!)
        date_hits = sum(1 for v in non_empty if parse_date(v) is not None)
        if date_hits >= max(1, len(non_empty) // 2):
            return f"track.{active_slug}.valid_until", active_slug, _track_meta(active_slug), "sniffed"
        # Phone check (exclude values that already look like calendar dates)
        if "phone" not in used_identity:
            tel_hits = sum(
                1
                for v in non_empty
                if parse_date(v) is None
                and re.fullmatch(r"[\d\s()+.-]{7,18}", clean_whitespace(v))
                and sum(ch.isdigit() for ch in str(v)) >= 7
            )
            if tel_hits >= max(1, len(non_empty) // 2):
                return "phone", None, None, "sniffed"
        # Sequential integer row index check
        if all(re.fullmatch(r"\d+", clean_whitespace(v)) for v in non_empty):
            nums = [int(clean_whitespace(v)) for v in non_empty]
            if nums == list(range(1, len(nums) + 1)):
                return "ignore", None, None, "sniffed"
        # First multi-word capitalized text column -> full_name fallback
        if "full_name" not in used_identity:
            name_hits = sum(1 for v in non_empty if re.fullmatch(r"[A-Za-zÀ-ž .'-]{4,}", clean_whitespace(v)) and " " in clean_whitespace(v))
            if name_hits >= max(1, len(non_empty) // 2):
                return "full_name", None, None, "sniffed"

    return "ignore", None, None, "unmapped"


def detect_schema(headers: List[str], rows: List[List[Any]]) -> Dict[str, Any]:
    """Inspect headers + rows left-to-right, disambiguate duplicate pairs, and estimate hygiene fixes."""
    columns: List[Dict[str, Any]] = []
    tracks_map: Dict[str, Dict[str, Any]] = {}
    used_identity: Set[str] = set()
    current_track: Optional[str] = None

    sample_slice = rows[:20]
    for idx, hdr in enumerate(headers):
        col_samples = [r[idx] if idx < len(r) else None for r in sample_slice]
        target, t_slug, t_meta, conf = _match_header_role(hdr, current_track, used_identity, col_samples)

        if t_slug:
            current_track = t_slug
            if t_slug not in tracks_map and t_meta:
                tracks_map[t_slug] = t_meta
            if target.endswith(".conditional") and t_slug in tracks_map:
                tracks_map[t_slug]["has_conditional"] = True
        elif not target.startswith("track.") and target != "ignore":
            used_identity.add(target)

        clean_samples = []
        for s in col_samples:
            val_txt = clean_whitespace(s)
            if val_txt and val_txt not in clean_samples:
                clean_samples.append(val_txt)
            if len(clean_samples) >= 3:
                break

        columns.append({
            "index": idx,
            "header": hdr,
            "samples": clean_samples,
            "target_field": target,
            "track_slug": t_slug or "",
            "confidence": conf,
        })

    if not tracks_map:
        tracks_map["compliance"] = _track_meta("compliance")

    # Quick hygiene preview using detected mapping
    cleaned = apply_mapping_and_clean(
        headers,
        rows,
        {
            "columns": columns,
            "tracks": list(tracks_map.values()),
        },
    )
    return {
        "columns": columns,
        "detected_tracks": list(tracks_map.values()),
        "hygiene": cleaned["hygiene"],
    }


def apply_mapping_and_clean(
    headers: List[str],
    rows: List[List[Any]],
    mapping_spec: Dict[str, Any],
) -> Dict[str, Any]:
    """Normalize rows into canonical employee + multi-track compliance dicts with hygiene stats."""
    col_specs = mapping_spec.get("columns") or []
    tracks_in = mapping_spec.get("tracks") or []
    tracks_map: Dict[str, Dict[str, Any]] = {}
    for t in tracks_in:
        slug = t.get("slug") or _slugify(t.get("label_en") or "compliance")
        tracks_map[slug] = {
            "slug": slug,
            "label_en": clean_whitespace(t.get("label_en")) or _track_meta(slug)["label_en"],
            "label_ro": clean_whitespace(t.get("label_ro")) or clean_whitespace(t.get("label_en")) or _track_meta(slug)["label_ro"],
            "color": t.get("color") or _track_meta(slug)["color"],
            "has_conditional": bool(t.get("has_conditional", False)),
        }

    whitespace_fixes = 0
    raw_units: Set[str] = set()
    clean_units: Set[str] = set()
    raw_depts: Set[str] = set()
    clean_depts: Set[str] = set()
    dates_parsed = 0
    valid_cnps = 0
    invalid_cnps = 0
    inferred_suspended = 0
    inferred_ended = 0

    employees: List[Dict[str, Any]] = []
    for row in rows:
        emp: Dict[str, Any] = {
            "full_name": "",
            "national_id": "",
            "service_unit": "",
            "department": "",
            "job_title": "",
            "email": "",
            "phone": "",
            "notes": "",
            "contract_status": "active",
            "suspension_info": "",
            "records": {},
        }
        track_buckets: Dict[str, Dict[str, Any]] = {}

        for spec in col_specs:
            idx = int(spec["index"])
            target = str(spec.get("target_field") or "ignore").strip()
            if target == "ignore" or idx < 0 or idx >= len(row):
                continue
            raw_val = row[idx]

            if not target.startswith("track."):
                raw_str = "" if raw_val is None else str(raw_val)
                cleaned = clean_whitespace(raw_val)
                if raw_str and raw_str != cleaned:
                    whitespace_fixes += 1
                if target == "national_id":
                    parsed_cnp = parse_cnp(raw_val)
                    emp["national_id"] = parsed_cnp["digits"] or cleaned
                    if parsed_cnp["digits"]:
                        if parsed_cnp["valid_checksum"]:
                            valid_cnps += 1
                        else:
                            invalid_cnps += 1
                elif target == "service_unit":
                    if raw_str.strip():
                        raw_units.add(raw_str)
                    if cleaned:
                        clean_units.add(cleaned.lower())
                    emp["service_unit"] = cleaned
                elif target == "department":
                    if raw_str.strip():
                        raw_depts.add(raw_str)
                    if cleaned:
                        clean_depts.add(cleaned.lower())
                    emp["department"] = cleaned
                elif target in emp:
                    emp[target] = cleaned
                continue

            parts = target.split(".", 2)
            if len(parts) != 3:
                continue
            _, slug, attr = parts
            if slug not in tracks_map:
                tracks_map[slug] = _track_meta(slug)
            rec = track_buckets.setdefault(
                slug,
                {
                    "track_slug": slug,
                    "exam_date": None,
                    "duration_months": None,
                    "valid_until": None,
                    "conditional": False,
                    "scheduled_date": None,
                },
            )
            if attr in {"exam_date", "valid_until", "scheduled_date"}:
                pdate = parse_date(raw_val)
                if pdate:
                    dates_parsed += 1
                    rec[attr] = pdate
                elif attr == "exam_date":
                    norm_txt = strip_diacritics(raw_val).lower()
                    if "conditionat" in norm_txt:
                        rec["conditional"] = True
                        tracks_map[slug]["has_conditional"] = True
            elif attr == "duration_months":
                dur = parse_duration_months(raw_val)
                if dur is not None:
                    rec["duration_months"] = dur
            elif attr == "conditional":
                cond = parse_boolean_cond(raw_val)
                rec["conditional"] = cond
                if cond:
                    tracks_map[slug]["has_conditional"] = True

        if not emp["full_name"] and not emp["national_id"]:
            continue

        emp["contract_status"], emp["suspension_info"] = parse_contract_from_notes(emp["notes"])
        if emp["contract_status"] == "suspended":
            inferred_suspended += 1
        elif emp["contract_status"] == "ended":
            inferred_ended += 1

        # Compute missing valid_until when exam_date + duration_months exist; drop completely empty tracks
        cleaned_records: Dict[str, Dict[str, Any]] = {}
        for slug, rec in track_buckets.items():
            if not rec["valid_until"] and rec["exam_date"] and rec["duration_months"]:
                rec["valid_until"] = add_months(rec["exam_date"], rec["duration_months"])
            if any([rec["exam_date"], rec["duration_months"], rec["valid_until"], rec["scheduled_date"], rec["conditional"]]):
                if not rec["duration_months"] and slug == "occupational_health":
                    rec["duration_months"] = 12
                cleaned_records[slug] = rec
        emp["records"] = cleaned_records
        employees.append(emp)

    dup_units_merged = max(0, len(raw_units) - len(clean_units)) + max(0, len(raw_depts) - len(clean_depts))
    return {
        "tracks": list(tracks_map.values()),
        "employees": employees,
        "hygiene": {
            "total_rows": len(rows),
            "imported_rows": len(employees),
            "whitespace_fixes": whitespace_fixes,
            "duplicate_units_merged": dup_units_merged,
            "dates_parsed": dates_parsed,
            "valid_cnps": valid_cnps,
            "invalid_cnps": invalid_cnps,
            "inferred_suspended": inferred_suspended,
            "inferred_ended": inferred_ended,
        },
    }
