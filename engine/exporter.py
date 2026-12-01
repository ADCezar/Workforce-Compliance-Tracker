"""Styled Excel workbooks, per-service ZIP splitter, Outlook .eml drafts, and CSV exporters."""

from __future__ import annotations

import csv
import io
import math
import re
import zipfile
from email.message import EmailMessage
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from engine.dates_and_cnp import clean_whitespace, compliance_state

_HEADER_FILL = PatternFill("solid", fgColor="1E293B")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_BODY_FONT = Font(name="Calibri", size=10, color="0F172A")
_BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
_THIN_SIDE = Side(border_style="thin", color="CBD5E1")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)

_FA_LABELS = {
    "pending": ("Pending", "De programat"),
    "to_notify": ("To Notify", "De anunțat"),
    "to_send": ("To Send", "De trimis"),
    "email_sent": ("Email Sent", "Trimis email"),
    "in_progress": ("In Progress", "Fișă în derulare"),
    "role_change": ("Role Change", "Schimbare funcție"),
    "reschedule": ("Reschedule", "De reprogramat"),
    "fa_ok": ("Completed (FA)", "FA"),
}

_FA_STYLES = {
    "fa_ok": (PatternFill("solid", fgColor="DCFCE7"), Font(name="Calibri", size=10, bold=True, color="166534")),
    "email_sent": (PatternFill("solid", fgColor="E0F2FE"), Font(name="Calibri", size=10, bold=True, color="075985")),
    "in_progress": (PatternFill("solid", fgColor="EDE9FE"), Font(name="Calibri", size=10, bold=True, color="5B21B6")),
    "to_notify": (PatternFill("solid", fgColor="FEF3C7"), Font(name="Calibri", size=10, bold=True, color="92400E")),
    "to_send": (PatternFill("solid", fgColor="DBEAFE"), Font(name="Calibri", size=10, bold=True, color="1E40AF")),
    "role_change": (PatternFill("solid", fgColor="FFEDD5"), Font(name="Calibri", size=10, bold=True, color="9A3412")),
    "reschedule": (PatternFill("solid", fgColor="FEE2E2"), Font(name="Calibri", size=10, bold=True, color="991B1B")),
    "pending": (PatternFill("solid", fgColor="F1F5F9"), Font(name="Calibri", size=10, color="475569")),
}

_OVERDUE_FILL = PatternFill("solid", fgColor="FEE2E2")
_OVERDUE_FONT = Font(name="Calibri", size=10, bold=True, color="991B1B")
_DUE30_FILL = PatternFill("solid", fgColor="FEF3C7")
_DUE30_FONT = Font(name="Calibri", size=10, bold=True, color="92400E")


def safe_excel_text(val: Any) -> Any:
    """Neutralize spreadsheet formula-injection prefixes on untrusted string values."""
    if val is None or isinstance(val, (int, float, bool)):
        return val
    s = str(val)
    if s and s[0] in ("=", "+", "-", "@"):
        return f"'{s}"
    return s


def clean_sheet_name(raw_name: str, used_names: Optional[Set[str]] = None) -> str:
    """Sanitize Excel sheet tab name (matching VBA SplitByServiceSheetsAndFiles rules)."""
    name = re.sub(r"[\\/?*\[\]:]", "", clean_whitespace(raw_name))
    name = re.sub(r"\s+", "_", name).strip("_")
    name = (name[:31] if len(name) > 31 else name) or "Sheet"
    if used_names is None:
        return name
    candidate = name
    counter = 1
    while candidate.lower() in {u.lower() for u in used_names}:
        suffix = f"_{counter}"
        candidate = f"{name[: 31 - len(suffix)]}{suffix}"
        counter += 1
    used_names.add(candidate)
    return candidate


def clean_file_name(raw_name: str) -> str:
    """Sanitize filename for standalone per-service Excel exports."""
    cleaned = re.sub(r'[\\/?*\[\]:"<>|]', "", clean_whitespace(raw_name))
    cleaned = re.sub(r"\s+", "_", cleaned).strip("_")
    return cleaned or "Service_Unit"


def format_fa_label(status: str, note: str = "", lang: str = "en") -> str:
    en_lbl, ro_lbl = _FA_LABELS.get(status, ("Pending", "De programat"))
    base = ro_lbl if lang == "ro" else en_lbl
    extra = clean_whitespace(note)
    return f"{base} — {extra}" if extra else base


def _estimate_wrapped_lines(text: str, col_width: float) -> int:
    usable = max(6, int(col_width) - 2)
    s = str(text or "")
    if not s:
        return 1
    total = 0
    for para in s.splitlines() or [""]:
        words = para.split()
        if not words:
            total += 1
            continue
        lines = 1
        line_len = 0
        for word in words:
            w_len = len(word)
            if w_len > usable:
                if line_len > 0:
                    lines += 1
                    line_len = 0
                chunks = math.ceil(w_len / usable)
                lines += max(0, chunks - 1)
                line_len = (w_len % usable) or usable
            elif line_len == 0:
                line_len = w_len
            elif line_len + 1 + w_len <= usable:
                line_len += 1 + w_len
            else:
                lines += 1
                line_len = w_len
        total += lines
    return max(1, total)


def _style_worksheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers: List[str],
    min_widths: Optional[Dict[int, int]] = None,
    max_widths: Optional[Dict[int, int]] = None,
    default_max_width: int = 28,
    center_cols: Optional[Set[int]] = None,
    landscape: bool = False,
) -> None:
    ws.freeze_panes = "A2"
    centered = center_cols if center_cols is not None else {1, 4, 5, 6, 7}
    col_widths: Dict[int, int] = {}

    for col_idx, _hdr in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _CELL_BORDER

    for col_idx in range(1, len(headers) + 1):
        max_len = len(str(headers[col_idx - 1]))
        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = _CELL_BORDER
            if cell.fill.fill_type is None:
                cell.font = _BODY_FONT
            cell.alignment = Alignment(
                horizontal="center" if col_idx in centered else "left",
                vertical="center",
                wrap_text=True,
            )
            txt = str(cell.value or "")
            if len(txt) > max_len:
                max_len = len(txt)
        floor = (min_widths or {}).get(col_idx, 10)
        cap = (max_widths or {}).get(col_idx, default_max_width)
        width = max(floor, min(cap, max_len + 3))
        col_widths[col_idx] = width
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    max_hdr_lines = max(
        (_estimate_wrapped_lines(str(h), col_widths[idx]) for idx, h in enumerate(headers, start=1)),
        default=1,
    )
    ws.row_dimensions[1].height = max(28, max_hdr_lines * 15 + 8)

    for row_idx in range(2, ws.max_row + 1):
        max_lines = max(
            (_estimate_wrapped_lines(str(ws.cell(row=row_idx, column=c).value or ""), col_widths[c]) for c in range(1, len(headers) + 1)),
            default=1,
        )
        ws.row_dimensions[row_idx].height = max(22, max_lines * 15 + 6)

    if landscape:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True


def _apply_validity_highlight(cell: openpyxl.cell.cell.Cell, iso_date: Optional[str]) -> None:
    st = compliance_state(iso_date)
    if st == "overdue":
        cell.fill = _OVERDUE_FILL
        cell.font = _OVERDUE_FONT
    elif st == "due_30":
        cell.fill = _DUE30_FILL
        cell.font = _DUE30_FONT


def _track_col_label(track: Dict[str, Any], lang: str) -> str:
    slug = track.get("slug", "")
    if slug == "occupational_health" and lang == "ro":
        return "Aptitudine"
    if slug == "traffic_safety" and lang == "ro":
        return "Siguranta"
    return track.get("label_ro") if lang == "ro" else track.get("label_en") or slug


def export_campaign_tracker_xlsx(
    campaign: Dict[str, Any],
    items: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    lang: str = "en",
) -> bytes:
    """Export Excel #1 (Working Schedule Tracker: ... | Programare | FA with green FA highlight)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = clean_sheet_name(campaign.get("name") or "Tracker")

    if lang == "ro":
        check_hdr = _track_col_label(track_meta, "ro")
        headers = ["Nr crt", "Nume", "Compartiment", check_hdr, "Durata", "Valid", "Programare", "FA"]
    else:
        check_hdr = _track_col_label(track_meta, "en")
        headers = ["No.", "Employee Name", "Service / Unit", check_hdr, "Duration (mo)", "Valid Until", "Scheduled Date", "FA / Status"]

    ws.append(headers)
    for idx, it in enumerate(items, start=1):
        fa_text = format_fa_label(it.get("fa_status", "pending"), it.get("fa_note", ""), lang=lang)
        valid_val = it.get("snapshot_valid_until") or ""
        ws.append([
            idx,
            safe_excel_text(it.get("full_name", "")),
            safe_excel_text(it.get("service_unit", "")),
            it.get("snapshot_exam_date") or "",
            it.get("snapshot_duration") or "",
            valid_val,
            it.get("scheduled_date") or "",
            safe_excel_text(fa_text),
        ])
        row_num = idx + 1
        _apply_validity_highlight(ws.cell(row=row_num, column=6), valid_val)
        fa_cell = ws.cell(row=row_num, column=8)
        fill, font = _FA_STYLES.get(it.get("fa_status", "pending"), _FA_STYLES["pending"])
        fa_cell.fill = fill
        fa_cell.font = font

    _style_worksheet(
        ws,
        headers,
        min_widths={1: 7, 2: 20, 3: 22, 4: 12, 5: 8, 6: 12, 7: 12, 8: 20},
        max_widths={1: 8, 2: 26, 3: 28, 4: 13, 5: 10, 6: 13, 7: 13, 8: 24},
        center_cols={1, 4, 5, 6, 7},
        landscape=True,
    )
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _signoff_headers(track_meta: Dict[str, Any], lang: str) -> List[str]:
    if lang == "ro":
        return [
            "Nr crt",
            "Nume",
            "Compartiment",
            _track_col_label(track_meta, "ro"),
            "Durata",
            "Valid",
            "Programare",
            "Semnătură salariat",
            "Semnătură șef serviciu",
        ]
    return [
        "No.",
        "Employee Name",
        "Service / Unit",
        _track_col_label(track_meta, "en"),
        "Duration (mo)",
        "Valid Until",
        "Scheduled Date",
        "Employee Signature",
        "Unit Manager Signature",
    ]


def _populate_signoff_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers: List[str],
    rows_items: List[Dict[str, Any]],
) -> None:
    ws.append(headers)
    for idx, it in enumerate(rows_items, start=1):
        valid_val = it.get("snapshot_valid_until") or ""
        ws.append([
            idx,
            safe_excel_text(it.get("full_name", "")),
            safe_excel_text(it.get("service_unit", "")),
            it.get("snapshot_exam_date") or "",
            it.get("snapshot_duration") or "",
            valid_val,
            it.get("scheduled_date") or "",
            "",
            "",
        ])
        _apply_validity_highlight(ws.cell(row=idx + 1, column=6), valid_val)
    _style_worksheet(
        ws,
        headers,
        min_widths={1: 7, 2: 20, 3: 22, 4: 12, 5: 8, 6: 12, 7: 12, 8: 20, 9: 20},
        max_widths={1: 8, 2: 26, 3: 28, 4: 13, 5: 10, 6: 13, 7: 13, 8: 22, 9: 22},
        center_cols={1, 4, 5, 6, 7},
        landscape=True,
    )


def _group_items_by_service(items: List[Dict[str, Any]], lang: str = "en") -> Dict[str, List[Dict[str, Any]]]:
    groups: Dict[str, List[Dict[str, Any]]] = {}
    fallback = "Nealocat" if lang == "ro" else "Unassigned"
    for it in items:
        key = clean_whitespace(it.get("service_unit")) or fallback
        groups.setdefault(key, []).append(it)
    return dict(sorted(groups.items(), key=lambda kv: kv[0].lower()))


def export_signoff_multisheet_xlsx(
    items: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    lang: str = "en",
) -> bytes:
    """Export Excel #2 (Sign-off table + split sheet per service, renumbered 1..N)."""
    wb = openpyxl.Workbook()
    ws_master = wb.active
    used: Set[str] = set()
    master_name = "Centralizator" if lang == "ro" else "Master_List"
    ws_master.title = clean_sheet_name(master_name, used)
    headers = _signoff_headers(track_meta, lang)
    _populate_signoff_sheet(ws_master, headers, items)

    for service_name, grp in _group_items_by_service(items, lang=lang).items():
        ws_sub = wb.create_sheet(title=clean_sheet_name(service_name, used))
        _populate_signoff_sheet(ws_sub, headers, grp)

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _single_service_xlsx_bytes(
    service_name: str,
    grp: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    lang: str = "en",
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = clean_sheet_name(service_name)
    _populate_signoff_sheet(ws, _signoff_headers(track_meta, lang), grp)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def export_split_by_service_zip(
    items: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    lang: str = "en",
) -> bytes:
    """Replicate VBA SplitByServiceSheetsAndFiles Step 3: ZIP of separate per-service .xlsx files."""
    zbuf = io.BytesIO()
    seen_files: Set[str] = set()
    with zipfile.ZipFile(zbuf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for service_name, grp in _group_items_by_service(items, lang=lang).items():
            base = clean_file_name(service_name)
            fname = f"{base}.xlsx"
            c = 1
            while fname.lower() in seen_files:
                fname = f"{base}_{c}.xlsx"
                c += 1
            seen_files.add(fname.lower())
            zf.writestr(fname, _single_service_xlsx_bytes(service_name, grp, track_meta, lang=lang))
    return zbuf.getvalue()


def build_service_email_content(
    service_name: str,
    campaign: Dict[str, Any],
    grp: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    lang: str = "en",
) -> Tuple[str, str]:
    track_lbl = _track_col_label(track_meta, lang)
    period = f"{campaign.get('date_from', '')} -> {campaign.get('date_to', '')}".strip(" ->")
    if lang == "ro":
        subject = f"[Conformitate] Programare {track_lbl} — {service_name} ({period})"
        lines = [
            f"Bună ziua ({service_name}),",
            "",
            f"Atașat regăsiți tabelul nominal cu {len(grp)} salariat(i) din compartimentul {service_name} programați pentru {track_lbl} (perioada {period}).",
            "Vă rugăm să confirmați programările cu salariații și să returnați fișa semnată de salariat și șef serviciu.",
            "",
            "Lista sumar:",
        ]
        for idx, it in enumerate(grp, start=1):
            lines.append(
                f"  {idx}. {it.get('full_name', '')} | Valid: {it.get('snapshot_valid_until') or '-'} | Programare: {it.get('scheduled_date') or 'de stabilit'}"
            )
        lines.extend(["", "Mulțumim,", "Echipa Conformitate HR"])
        return subject, "\n".join(lines)

    subject = f"[Compliance] {track_lbl} Schedule — {service_name} ({period})"
    lines = [
        f"Hello ({service_name}),",
        "",
        f"Please find attached the nominal roster of {len(grp)} employee(s) in {service_name} due for {track_lbl} ({period}).",
        "Kindly notify team members of their scheduled slots and return signed forms upon completion.",
        "",
        "Roster summary:",
    ]
    for idx, it in enumerate(grp, start=1):
        lines.append(
            f"  {idx}. {it.get('full_name', '')} | Valid Until: {it.get('snapshot_valid_until') or '-'} | Scheduled: {it.get('scheduled_date') or 'TBD'}"
        )
    lines.extend(["", "Best regards,", "HR Compliance Desk"])
    return subject, "\n".join(lines)


def export_service_eml_zip(
    campaign: Dict[str, Any],
    items: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    contacts_map: Dict[str, Dict[str, str]],
    lang: str = "en",
    sender_email: str = "compliance@example.com",
) -> bytes:
    """Export one Outlook-ready .eml draft (with per-service .xlsx attached) per service unit."""
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for service_name, grp in _group_items_by_service(items, lang=lang).items():
            base = clean_file_name(service_name)
            contact = contacts_map.get(service_name, {})
            recipient = clean_whitespace(contact.get("manager_email")) or f"{base.lower()}.lead@example.com"
            subject, body = build_service_email_content(service_name, campaign, grp, track_meta, lang=lang)
            xlsx_bytes = _single_service_xlsx_bytes(service_name, grp, track_meta, lang=lang)

            msg = EmailMessage()
            msg["Subject"] = subject
            msg["From"] = sender_email
            msg["To"] = recipient
            msg["X-Unsent"] = "1"
            msg.set_content(body)
            msg.add_attachment(
                xlsx_bytes,
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=f"{base}.xlsx",
            )
            zf.writestr(f"{base}.eml", msg.as_bytes())
    return zbuf.getvalue()


def export_master_xlsx(
    tracks: List[Dict[str, Any]],
    employees: List[Dict[str, Any]],
    lang: str = "en",
) -> bytes:
    """Export the full Master DB back to styled .xlsx (exact 17-col format when default tracks active)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master_Workforce"

    slugs = [t["slug"] for t in tracks]
    has_default_pair = "occupational_health" in slugs and "traffic_safety" in slugs

    if has_default_pair:
        extra_tracks = [t for t in tracks if t["slug"] not in ("occupational_health", "traffic_safety")]
        if lang == "ro":
            headers = [
                "Nr crt", "Nume", "Compartiment", "Aptitudine", "Durata", "Valid",
                "Cond.", "Programare", "Cnp", "Siguranta", "Durata", "Valid",
                "Observatii", "Functie", "Departament", "Mail", "Tel.",
            ]
        else:
            headers = [
                "No.", "Employee Name", "Service Unit", "Occupational Health", "Duration (mo)", "Valid Until",
                "Conditional", "Scheduled Date", "National ID", "Traffic Safety", "Duration (mo)", "Valid Until",
                "Notes", "Job Title", "Division", "Email", "Phone",
            ]
        for et in extra_tracks:
            lbl = et["label_ro"] if lang == "ro" else et["label_en"]
            headers.extend([lbl, f"{lbl} Durata" if lang == "ro" else f"{lbl} Duration", f"{lbl} Valid"])

        ws.append(headers)
        for idx, emp in enumerate(employees, start=1):
            recs = emp.get("records") or {}
            mm = recs.get("occupational_health") or {}
            ts = recs.get("traffic_safety") or {}
            cond_txt = ("Da" if lang == "ro" else "Yes") if mm.get("conditional") else ("Nu" if lang == "ro" else "No")
            row = [
                idx,
                safe_excel_text(emp.get("full_name", "")),
                safe_excel_text(emp.get("service_unit", "")),
                mm.get("exam_date") or "",
                mm.get("duration_months") or "",
                mm.get("valid_until") or "",
                cond_txt if mm else "",
                mm.get("scheduled_date") or "",
                safe_excel_text(emp.get("national_id", "")),
                ts.get("exam_date") or "",
                ts.get("duration_months") or "",
                ts.get("valid_until") or "",
                safe_excel_text(emp.get("notes", "")),
                safe_excel_text(emp.get("job_title", "")),
                safe_excel_text(emp.get("department", "")),
                safe_excel_text(emp.get("email", "")),
                safe_excel_text(emp.get("phone", "")),
            ]
            for et in extra_tracks:
                er = recs.get(et["slug"]) or {}
                row.extend([er.get("exam_date") or "", er.get("duration_months") or "", er.get("valid_until") or ""])
            ws.append(row)
            if mm.get("valid_until"):
                _apply_validity_highlight(ws.cell(row=idx + 1, column=6), mm.get("valid_until"))
            if ts.get("valid_until"):
                _apply_validity_highlight(ws.cell(row=idx + 1, column=12), ts.get("valid_until"))
        _style_worksheet(
            ws,
            headers,
            min_widths={
                1: 6, 2: 18, 3: 20, 4: 11, 5: 7, 6: 11, 7: 7, 8: 11,
                9: 15, 10: 11, 11: 7, 12: 11, 13: 18, 14: 16, 15: 18, 16: 20, 17: 12,
            },
            max_widths={
                1: 7, 2: 22, 3: 24, 4: 12, 5: 8, 6: 12, 7: 8, 8: 12,
                9: 16, 10: 12, 11: 8, 12: 12, 13: 24, 14: 20, 15: 22, 16: 24, 17: 14,
            },
            default_max_width=22,
            center_cols={1, 4, 5, 6, 7, 8, 9, 10, 11, 12, 17},
            landscape=True,
        )
    else:
        headers = (
            ["Nr crt", "Nume", "Compartiment", "Departament", "Functie", "Cnp", "Mail", "Tel.", "Observatii"]
            if lang == "ro"
            else ["No.", "Employee Name", "Service Unit", "Division", "Job Title", "National ID", "Email", "Phone", "Notes"]
        )
        for tr in tracks:
            lbl = tr["label_ro"] if lang == "ro" else tr["label_en"]
            headers.extend([lbl, "Durata" if lang == "ro" else "Duration (mo)", "Valid" if lang == "ro" else "Valid Until"])
        ws.append(headers)
        for idx, emp in enumerate(employees, start=1):
            recs = emp.get("records") or {}
            row = [
                idx,
                safe_excel_text(emp.get("full_name", "")),
                safe_excel_text(emp.get("service_unit", "")),
                safe_excel_text(emp.get("department", "")),
                safe_excel_text(emp.get("job_title", "")),
                safe_excel_text(emp.get("national_id", "")),
                safe_excel_text(emp.get("email", "")),
                safe_excel_text(emp.get("phone", "")),
                safe_excel_text(emp.get("notes", "")),
            ]
            for tr in tracks:
                rec = recs.get(tr["slug"]) or {}
                row.extend([rec.get("exam_date") or "", rec.get("duration_months") or "", rec.get("valid_until") or ""])
            ws.append(row)
        _style_worksheet(
            ws,
            headers,
            min_widths={1: 6, 2: 18, 3: 20},
            default_max_width=24,
            center_cols={1, 6, 8},
            landscape=True,
        )

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def export_employees_csv(tracks: List[Dict[str, Any]], employees: List[Dict[str, Any]]) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf)
    header = ["id", "full_name", "service_unit", "department", "job_title", "national_id", "email", "phone", "contract_status", "notes"]
    for tr in tracks:
        slug = tr["slug"]
        header.extend([f"{slug}_exam_date", f"{slug}_duration_months", f"{slug}_valid_until", f"{slug}_conditional"])
    writer.writerow(header)
    for emp in employees:
        recs = emp.get("records") or {}
        row = [
            emp.get("id", ""),
            safe_excel_text(emp.get("full_name", "")),
            safe_excel_text(emp.get("service_unit", "")),
            safe_excel_text(emp.get("department", "")),
            safe_excel_text(emp.get("job_title", "")),
            safe_excel_text(emp.get("national_id", "")),
            safe_excel_text(emp.get("email", "")),
            safe_excel_text(emp.get("phone", "")),
            safe_excel_text(emp.get("contract_status", "active")),
            safe_excel_text(emp.get("notes", "")),
        ]
        for tr in tracks:
            r = recs.get(tr["slug"]) or {}
            row.extend([r.get("exam_date") or "", r.get("duration_months") or "", r.get("valid_until") or "", "1" if r.get("conditional") else "0"])
        writer.writerow(row)
    return buf.getvalue()
