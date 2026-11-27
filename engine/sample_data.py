"""Deterministic GDPR-safe synthetic workforce dataset and sample import file builders."""

from __future__ import annotations

import io
import random
from datetime import date, timedelta
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from engine.dates_and_cnp import add_months, generate_valid_cnp, parse_contract_from_notes

DEFAULT_TRACKS: List[Dict[str, Any]] = [
    {
        "slug": "occupational_health",
        "label_en": "Occupational Health",
        "label_ro": "Medicina Muncii",
        "color": "#2563eb",
        "has_conditional": True,
        "sort_order": 1,
    },
    {
        "slug": "traffic_safety",
        "label_en": "Traffic Safety",
        "label_ro": "Siguranța Circulației",
        "color": "#7c3aed",
        "has_conditional": False,
        "sort_order": 2,
    },
]

_UNIT_CATALOG: List[Tuple[str, str, List[str], bool]] = [
    # (service_unit, department, job_titles, traffic_safety_applicable)
    ("Electrical Maintenance", "Technical Directorate", ["Electrical Technician", "High-Voltage Specialist", "Automation Engineer"], True),
    ("Mechanical Systems", "Technical Directorate", ["Mechanical Fitter", "HVAC Technician", "Diagnostics Engineer"], False),
    ("Field Operations", "Operations Directorate", ["Field Coordinator", "Ground Equipment Operator", "Operations Technician"], True),
    ("Fleet Dispatch", "Logistics & Fleet", ["Fleet Driver", "Logistics Coordinator", "Heavy Vehicle Operator"], True),
    ("Quality Assurance", "Safety & Quality", ["HSE Inspector", "Quality Auditor", "Compliance Specialist"], False),
    ("IT Infrastructure", "Corporate Services", ["Systems Administrator", "Network Engineer", "Helpdesk Analyst"], False),
    ("HR & Legal", "Corporate Services", ["HR Specialist", "Payroll Coordinator", "Legal Advisor"], False),
]

_FIRST_NAMES_M = [
    "Andrei", "Vlad", "Mihai", "Alexandru", "Radu", "Stefan", "Cristian", "Bogdan",
    "Daniel", "Matei", "Tudor", "Gabriel", "Sorin", "Florin", "Robert", "Darius",
]
_FIRST_NAMES_F = [
    "Elena", "Ioana", "Maria", "Ana", "Alexandra", "Cristina", "Andreea", "Diana",
    "Raluca", "Bianca", "Laura", "Simona", "Monica", "Teodora", "Irina", "Carmen",
]
_LAST_NAMES = [
    "Popescu", "Ionescu", "Marinescu", "Dumitrescu", "Stoica", "Stan", "Gheorghe", "Rusu",
    "Matei", "Dinu", "Munteanu", "Barbu", "Tudor", "Neagu", "Preda", "Voicu",
    "Dragomir", "Nistor", "Sandu", "Enache", "Lupu", "Comsa", "Badea", "Iliescu",
]


def _iso_shift(ref: date, days_delta: int) -> str:
    return (ref + timedelta(days=days_delta)).isoformat()


def _make_exam_and_valid(valid_target: date, months: int) -> Tuple[str, str]:
    # Approximate exam date months back, then recompute exact valid_until using add_months
    approx_exam = valid_target - timedelta(days=int(round(months * 30.4)))
    valid_str = add_months(approx_exam.isoformat(), months) or valid_target.isoformat()
    return approx_exam.isoformat(), valid_str


def generate_synthetic_workspace(today: Optional[date] = None) -> Dict[str, Any]:
    """Build 64 GDPR-safe synthetic employees, 2 compliance tracks, 1 campaign, and 7 contacts."""
    ref = today or date.today()
    rng = random.Random(42)

    # Spread occupational_health valid_until dates cleanly across urgency bands
    target_deltas = (
        [-42, -28, -19, -12, -7, -3]                          # 6 overdue
        + [2, 5, 8, 11, 14, 17, 20, 22, 25, 27, 29]           # 11 due <= 30d
        + [33, 36, 40, 43, 47, 50, 53, 56, 58, 59, 44, 52]    # 12 due 31..60d
        + [72 + (i * 8) % 240 for i in range(35)]             # 35 healthy > 60d
    )

    employees: List[Dict[str, Any]] = []
    used_names = set()

    for idx in range(64):
        unit_name, dept_name, roles, has_traffic = _UNIT_CATALOG[idx % len(_UNIT_CATALOG)]
        is_male = (idx % 2 == 0)
        first = _FIRST_NAMES_M[(idx // 2) % len(_FIRST_NAMES_M)] if is_male else _FIRST_NAMES_F[(idx // 2) % len(_FIRST_NAMES_F)]
        last = _LAST_NAMES[(idx * 5 + (idx // 7)) % len(_LAST_NAMES)]
        full_name = f"{first} {last}"
        if full_name in used_names:
            full_name = f"{first} {last}-{idx + 1}"
        used_names.add(full_name)

        birth_year = 1968 + (idx * 3) % 34
        birth_month = (idx % 12) + 1
        birth_day = (idx % 27) + 1
        cnp = generate_valid_cnp("M" if is_male else "F", birth_year, birth_month, birth_day, county=41, seq=100 + idx)

        slug_name = f"{first.lower()}.{last.lower().replace(' ', '')}"
        email = f"{slug_name}.{idx + 1}@example.com"
        phone = f"+40 700 {100 + idx:03d} {(idx * 17) % 900 + 100:03d}"
        job_title = roles[(idx // len(_UNIT_CATALOG)) % len(roles)]

        # Realistic contract annotations for 4 records
        notes = ""
        if idx == 18:
            notes = "CM: 05.11.2026 - 12.12.2026 (concediu medical)"
        elif idx == 33:
            notes = "CCC: 01.09.2026 - 01.09.2027 (ingrijire copil)"
        elif idx == 49:
            notes = "Suspendare CIM: 10.10.2026 - 10.01.2027"
        elif idx == 61:
            notes = "Contract incheiat la 15.10.2026"

        contract_status, susp_info = parse_contract_from_notes(notes)

        # Track 1: Occupational Health
        delta = target_deltas[idx]
        if idx % 9 == 0:
            mm_dur = 3
        elif idx % 4 == 0:
            mm_dur = 6
        else:
            mm_dur = 12
        mm_cond = (idx % 8 == 1)
        mm_exam, mm_valid = _make_exam_and_valid(ref + timedelta(days=delta), mm_dur)
        mm_sched = _iso_shift(ref, 4 + (idx % 9)) if (-15 <= delta <= 25) else None

        records: Dict[str, Dict[str, Any]] = {
            "occupational_health": {
                "track_slug": "occupational_health",
                "exam_date": mm_exam,
                "duration_months": mm_dur,
                "valid_until": mm_valid,
                "conditional": mm_cond,
                "scheduled_date": mm_sched,
            }
        }

        # Track 2: Traffic Safety (~38% of staff)
        if has_traffic or idx % 5 == 0:
            ts_delta = (delta + 22) if idx % 3 != 0 else (delta - 9)
            ts_dur = 6 if idx % 6 == 0 else 12
            ts_exam, ts_valid = _make_exam_and_valid(ref + timedelta(days=ts_delta), ts_dur)
            records["traffic_safety"] = {
                "track_slug": "traffic_safety",
                "exam_date": ts_exam,
                "duration_months": ts_dur,
                "valid_until": ts_valid,
                "conditional": False,
                "scheduled_date": _iso_shift(ref, 7) if ts_delta <= 14 else None,
            }

        employees.append({
            "id": idx + 1,
            "full_name": full_name,
            "national_id": cnp,
            "service_unit": unit_name,
            "department": dept_name,
            "job_title": job_title,
            "email": email,
            "phone": phone,
            "notes": notes,
            "contract_status": contract_status,
            "suspension_info": susp_info,
            "records": records,
        })

    # Pre-seed current 60-day bi-monthly campaign for Occupational Health
    win_start = ref.replace(day=1).isoformat()
    win_end = (ref + timedelta(days=62)).isoformat()
    campaign_items = []
    fa_cycle = ["fa_ok", "email_sent", "in_progress", "to_notify", "pending", "reschedule"]
    item_idx = 0
    for emp in employees:
        if emp["contract_status"] != "active":
            continue
        rec = emp["records"]["occupational_health"]
        if rec["valid_until"] <= win_end:
            st = fa_cycle[item_idx % len(fa_cycle)]
            note = "Checked ok" if st == "fa_ok" else ("Slot confirmed with clinic" if st == "in_progress" else "")
            campaign_items.append({
                "employee_id": emp["id"],
                "track_slug": "occupational_health",
                "snapshot_exam_date": rec["exam_date"],
                "snapshot_duration": rec["duration_months"],
                "snapshot_valid_until": rec["valid_until"],
                "scheduled_date": rec["scheduled_date"] or _iso_shift(ref, 5 + (item_idx % 10)),
                "fa_status": st,
                "fa_note": note,
                "applied_to_master": 0,
            })
            item_idx += 1

    campaign = {
        "id": 1,
        "name": f"Bi-Monthly Medical Cycle ({win_start[:7]} -> {win_end[:7]})",
        "track_slug": "occupational_health",
        "date_from": win_start,
        "date_to": win_end,
        "include_overdue": True,
        "exclude_inactive": True,
        "status": "active",
        "items": campaign_items,
    }

    contacts = [
        {
            "service_unit": unit,
            "manager_name": f"{unit.split()[0]} Unit Lead",
            "manager_email": f"{unit.lower().replace(' ', '.').replace('&', 'and')}.lead@example.com",
        }
        for unit, _, _, _ in _UNIT_CATALOG
    ]

    return {
        "tracks": [dict(t) for t in DEFAULT_TRACKS],
        "employees": employees,
        "campaigns": [campaign],
        "contacts": contacts,
    }


def build_sample_master_xlsx_bytes() -> bytes:
    """Create a synthetic 17-column Master Excel workbook (with deliberate spacing quirks for hygiene demo)."""
    ws_data = generate_synthetic_workspace()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master_Workforce"

    headers = [
        "Nr crt", "Nume", "Compartiment", "Aptitudine", "Durata", "Valid",
        "Cond.", "Programare", "Cnp", "Siguranta", "Durata", "Valid",
        "Observatii", "Functie", "Departament", "Mail", "Tel.",
    ]
    ws.append(headers)
    hdr_fill = PatternFill("solid", fgColor="E2E8F0")
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.font = Font(bold=True, color="0F172A")
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center")

    for i, emp in enumerate(ws_data["employees"][:30], start=1):
        mm = emp["records"].get("occupational_health", {})
        ts = emp["records"].get("traffic_safety", {})
        # Inject harmless whitespace inconsistencies on 4 rows so Smart Hygiene demonstrates real cleanup
        unit_val = f"  {emp['service_unit']} " if i in (2, 7) else emp["service_unit"]
        dept_val = f"{emp['department']}  " if i in (4, 11) else emp["department"]
        ws.append([
            i,
            emp["full_name"],
            unit_val,
            mm.get("exam_date") or "",
            mm.get("duration_months") or "",
            mm.get("valid_until") or "",
            "Da" if mm.get("conditional") else "Nu",
            mm.get("scheduled_date") or "",
            emp["national_id"],
            ts.get("exam_date") or "",
            ts.get("duration_months") or "",
            ts.get("valid_until") or "",
            emp["notes"],
            emp["job_title"],
            dept_val,
            emp["email"],
            emp["phone"],
        ])

    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def build_sample_generic_csv_text() -> str:
    """Create a generic English IT/Cloud Certification CSV demonstrating schema-agnostic auto-mapping."""
    ref = date.today()
    rows = [
        "employee_name,service_unit,department,job_title,email,phone,security_cert,months,valid_until,notes",
        f"Clara Bennett,Cloud Platform,Engineering,SRE Lead,clara.bennett@example.com,+40 700 201 101,{(ref - timedelta(days=390)).isoformat()},12,{(ref - timedelta(days=25)).isoformat()},Renewal overdue",
        f"Liam Carter,Cloud Platform,Engineering,DevOps Engineer,liam.carter@example.com,+40 700 201 102,{(ref - timedelta(days=350)).isoformat()},12,{(ref + timedelta(days=15)).isoformat()},Scheduled next Tuesday",
        f"Nadia Okafor,Data Engineering,Data & AI,ML Engineer,nadia.okafor@example.com,+40 700 201 103,{(ref - timedelta(days=320)).isoformat()},12,{(ref + timedelta(days=45)).isoformat()},",
        f"Hugo Silva,Security Operations,InfoSec,SOC Analyst,hugo.silva@example.com,+40 700 201 104,{(ref - timedelta(days=175)).isoformat()},6,{(ref + timedelta(days=5)).isoformat()},Exam booked",
        f"Sofia Lindqvist,Security Operations,InfoSec,AppSec Engineer,sofia.lindqvist@example.com,+40 700 201 105,{(ref - timedelta(days=60)).isoformat()},12,{(ref + timedelta(days=305)).isoformat()},",
        f"Mateo Alvarez,Customer Support,Operations,Team Lead,mateo.alvarez@example.com,+40 700 201 106,{(ref - timedelta(days=200)).isoformat()},12,{(ref + timedelta(days=165)).isoformat()},Parental leave - returning Q2",
    ]
    return "\n".join(rows) + "\n"
