"""Styled Excel workbooks, per-service ZIP splitter, Outlook .eml drafts, and CSV exporters."""

from __future__ import annotations

import csv
import io
import math
import re
import zipfile
from datetime import date, datetime
from email.message import EmailMessage
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from engine.dates_and_cnp import clean_whitespace, compliance_state, parse_date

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


def _excel_date(val: Any) -> Any:
    """Convert date/ISO string values into native datetime.date objects for Excel filtering."""
    if val is None or val == "":
        return ""
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    iso = parse_date(val)
    if iso:
        return date.fromisoformat(iso)
    return safe_excel_text(val)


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


def sanitize_email_header(val: Any) -> str:
    """Strip CR/LF characters so user-edited strings cannot trigger email header injection."""
    return re.sub(r"[\r\n]+", " ", str(val or "")).strip()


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
    date_format: str = "yyyy-mm-dd",
    enable_autofilter: bool = True,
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
            if isinstance(cell.value, date):
                cell.number_format = date_format
                val_len = 10
            else:
                val_len = len(str(cell.value or ""))
            if val_len > max_len:
                max_len = val_len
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
            (
                1
                if isinstance(ws.cell(row=row_idx, column=c).value, date)
                else _estimate_wrapped_lines(str(ws.cell(row=row_idx, column=c).value or ""), col_widths[c])
                for c in range(1, len(headers) + 1)
            ),
            default=1,
        )
        ws.row_dimensions[row_idx].height = max(22, max_lines * 15 + 6)

    if enable_autofilter and headers:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"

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
            _excel_date(it.get("snapshot_exam_date")),
            it.get("snapshot_duration") or "",
            _excel_date(valid_val),
            _excel_date(it.get("scheduled_date")),
            safe_excel_text(fa_text),
        ])
        row_num = idx + 1
        _apply_validity_highlight(ws.cell(row=row_num, column=6), valid_val)
        fa_cell = ws.cell(row=row_num, column=8)
        fill, font = _FA_STYLES.get(it.get("fa_status", "pending"), _FA_STYLES["pending"])
        fa_cell.fill = fill
        fa_cell.font = font

    date_fmt = "dd.mm.yyyy" if lang == "ro" else "yyyy-mm-dd"
    _style_worksheet(
        ws,
        headers,
        min_widths={1: 7, 2: 20, 3: 22, 4: 14, 5: 8, 6: 14, 7: 14, 8: 20},
        max_widths={1: 8, 2: 26, 3: 28, 4: 15, 5: 10, 6: 15, 7: 15, 8: 24},
        center_cols={1, 4, 5, 6, 7},
        landscape=True,
        date_format=date_fmt,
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
    lang: str = "en",
) -> None:
    ws.append(headers)
    for idx, it in enumerate(rows_items, start=1):
        valid_val = it.get("snapshot_valid_until") or ""
        ws.append([
            idx,
            safe_excel_text(it.get("full_name", "")),
            safe_excel_text(it.get("service_unit", "")),
            _excel_date(it.get("snapshot_exam_date")),
            it.get("snapshot_duration") or "",
            _excel_date(valid_val),
            _excel_date(it.get("scheduled_date")),
            "",
            "",
        ])
        _apply_validity_highlight(ws.cell(row=idx + 1, column=6), valid_val)
    date_fmt = "dd.mm.yyyy" if lang == "ro" else "yyyy-mm-dd"
    _style_worksheet(
        ws,
        headers,
        min_widths={1: 7, 2: 20, 3: 22, 4: 14, 5: 8, 6: 14, 7: 14, 8: 20, 9: 20},
        max_widths={1: 8, 2: 26, 3: 28, 4: 15, 5: 10, 6: 15, 7: 15, 8: 22, 9: 22},
        center_cols={1, 4, 5, 6, 7},
        landscape=True,
        date_format=date_fmt,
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
    _populate_signoff_sheet(ws_master, headers, items, lang=lang)

    for service_name, grp in _group_items_by_service(items, lang=lang).items():
        ws_sub = wb.create_sheet(title=clean_sheet_name(service_name, used))
        _populate_signoff_sheet(ws_sub, headers, grp, lang=lang)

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
    _populate_signoff_sheet(ws, _signoff_headers(track_meta, lang), grp, lang=lang)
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


EMAIL_TEMPLATE_VARIABLES: List[Dict[str, str]] = [
    {"token": "{{compartiment}}", "alias": "{{service_unit}}", "label_ro": "Nume compartiment / serviciu", "label_en": "Service unit name"},
    {"token": "{{sef_serviciu}}", "alias": "{{manager_name}}", "label_ro": "Nume șef serviciu", "label_en": "Unit manager name"},
    {"token": "{{email_serviciu}}", "alias": "{{manager_email}}", "label_ro": "Email șef serviciu", "label_en": "Manager email"},
    {"token": "{{tip_verificare}}", "alias": "{{track}}", "label_ro": "Categorie verificare (ex. Medicina Muncii)", "label_en": "Compliance track"},
    {"token": "{{perioada}}", "alias": "{{period}}", "label_ro": "Perioada ciclului", "label_en": "Cycle window"},
    {"token": "{{ciclu}}", "alias": "{{cycle_name}}", "label_ro": "Denumire ciclu", "label_en": "Cycle name"},
    {"token": "{{numar_salariati}}", "alias": "{{count}}", "label_ro": "Număr salariați", "label_en": "Employee count"},
    {"token": "{{lista_salariati}}", "alias": "{{roster_summary}}", "label_ro": "Lista sumar salariați", "label_en": "Employee roster summary"},
    {"token": "{{fisier_atasat}}", "alias": "{{attachment}}", "label_ro": "Nume fișier Excel atașat", "label_en": "Attached Excel filename"},
]


def default_email_template(lang: str = "en") -> Tuple[str, str]:
    """Return polished default (subject, body) templates with dynamic variable placeholders."""
    if lang == "ro":
        return (
            "Programare {{tip_verificare}} — {{compartiment}} ({{perioada}})",
            "\n".join([
                "Bună ziua, {{sef_serviciu}},",
                "",
                "Vă transmitem atașat tabelul nominal ({{fisier_atasat}}) cu cei {{numar_salariati}} salariați din cadrul {{compartiment}} incluși în ciclul de programare pentru {{tip_verificare}} (perioada {{perioada}}).",
                "",
                "Vă rugăm să informați salariații din listă cu privire la programare și să ne returnați tabelul semnat de salariați și de șeful de compartiment după confirmare.",
                "",
                "Rezumat salariați ({{numar_salariati}}):",
                "{{lista_salariati}}",
                "",
                "Pentru orice modificări sau reprogramări (concedii, ture, indisponibilități), vă rugăm să ne răspundeți la acest email.",
                "",
                "Vă mulțumim pentru colaborare!",
                "Cu stimă,",
                "Departamentul Resurse Umane / Conformitate",
            ]),
        )
    return (
        "{{track}} Scheduling — {{service_unit}} ({{period}})",
        "\n".join([
            "Hello {{manager_name}},",
            "",
            "Please find attached the nominal roster ({{attachment}}) listing {{count}} employee(s) from {{service_unit}} scheduled for {{track}} during {{period}}.",
            "",
            "Kindly notify the team members below and return the signed attendance sheet (employee and unit manager signatures) once confirmed.",
            "",
            "Employee summary ({{count}}):",
            "{{roster_summary}}",
            "",
            "If any rescheduling is needed due to leave or shift constraints, please reply directly to this email.",
            "",
            "Best regards,",
            "HR Compliance Desk",
        ]),
    )


def _format_display_date(iso_str: Optional[str], lang: str = "en") -> str:
    iso = parse_date(iso_str)
    if not iso:
        return "-"
    if lang == "ro":
        y, m, d = iso.split("-")
        return f"{d}.{m}.{y}"
    return iso


def render_email_template(subject_tpl: str, body_tpl: str, context: Dict[str, str]) -> Tuple[str, str]:
    """Substitute {{variable}} placeholders (case-insensitive) across subject and body."""
    lowered = {k.lower(): v for k, v in context.items()}

    def _sub(match: re.Match[str]) -> str:
        key = match.group(1).strip().lower()
        return lowered[key] if key in lowered else match.group(0)

    pattern = re.compile(r"\{\{\s*([a-zA-Z0-9_]+)\s*\}\}")
    return pattern.sub(_sub, subject_tpl), pattern.sub(_sub, body_tpl)


def collect_contact_emails(
    contact: Optional[Dict[str, Any]],
    fallback_service_name: str = "",
) -> List[str]:
    """Collect deduplicated manager + extra recipient emails preserving order."""
    out: List[str] = []
    seen: Set[str] = set()
    ct = contact or {}

    def _add(raw_val: Any) -> None:
        s = clean_whitespace(raw_val)
        if not s:
            return
        for part in re.split(r"[,;\n]+", s):
            addr = clean_whitespace(part)
            if not addr:
                continue
            low = addr.lower()
            if low in seen:
                continue
            seen.add(low)
            out.append(addr)

    _add(ct.get("manager_email"))
    for extra in ct.get("extra_recipients") or []:
        if isinstance(extra, dict):
            _add(extra.get("email"))
        else:
            _add(extra)

    if not out and fallback_service_name:
        out.append(f"{clean_file_name(fallback_service_name).lower()}.lead@example.com")
    return out


def build_service_email_content(
    service_name: str,
    campaign: Dict[str, Any],
    grp: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    lang: str = "en",
    contact: Optional[Dict[str, Any]] = None,
    global_template: Optional[Dict[str, str]] = None,
    override_template: Optional[Dict[str, str]] = None,
) -> Tuple[str, str]:
    track_lbl = clean_whitespace(
        (track_meta.get("label_ro") if lang == "ro" else track_meta.get("label_en"))
        or _track_col_label(track_meta, lang)
    )
    d_from = _format_display_date(campaign.get("date_from"), lang=lang)
    d_to = _format_display_date(campaign.get("date_to"), lang=lang)
    if d_from != "-" and d_to != "-":
        period = f"{d_from} – {d_to}" if lang == "ro" else f"{d_from} to {d_to}"
    else:
        period = d_from if d_from != "-" else (d_to if d_to != "-" else "-")

    base_file = f"{clean_file_name(service_name)}.xlsx"
    mgr_name = clean_whitespace((contact or {}).get("manager_name")) or (
        f"echipa {service_name}" if lang == "ro" else f"{service_name} team"
    )
    all_emails = collect_contact_emails(contact, fallback_service_name=service_name)
    mgr_email = ", ".join(all_emails)

    roster_lines = []
    for idx, it in enumerate(grp, start=1):
        valid_disp = _format_display_date(it.get("snapshot_valid_until"), lang=lang)
        sched_iso = parse_date(it.get("scheduled_date"))
        sched_disp = _format_display_date(sched_iso, lang=lang) if sched_iso else ("de stabilit" if lang == "ro" else "TBD")
        if lang == "ro":
            roster_lines.append(f"  {idx}. {it.get('full_name', '')} | Valid: {valid_disp} | Programare: {sched_disp}")
        else:
            roster_lines.append(f"  {idx}. {it.get('full_name', '')} | Valid Until: {valid_disp} | Scheduled: {sched_disp}")
    roster_txt = "\n".join(roster_lines)

    context = {
        "compartiment": service_name,
        "service_unit": service_name,
        "sef_serviciu": mgr_name,
        "manager_name": mgr_name,
        "email_serviciu": mgr_email,
        "manager_email": mgr_email,
        "tip_verificare": track_lbl,
        "track": track_lbl,
        "perioada": period,
        "period": period,
        "ciclu": clean_whitespace(campaign.get("name")) or period,
        "cycle_name": clean_whitespace(campaign.get("name")) or period,
        "numar_salariati": str(len(grp)),
        "count": str(len(grp)),
        "lista_salariati": roster_txt,
        "roster_summary": roster_txt,
        "fisier_atasat": base_file,
        "attachment": base_file,
    }

    def_subj, def_body = default_email_template(lang)
    g_subj = (global_template or {}).get("subject", "")
    g_body = (global_template or {}).get("body", "")
    o_subj = (override_template or {}).get("subject", "")
    o_body = (override_template or {}).get("body", "")

    subj_tpl = o_subj if o_subj.strip() else (g_subj if g_subj.strip() else def_subj)
    body_tpl = o_body if o_body.strip() else (g_body if g_body.strip() else def_body)
    return render_email_template(subj_tpl, body_tpl, context)


def export_service_eml_zip(
    campaign: Dict[str, Any],
    items: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    contacts_map: Dict[str, Dict[str, Any]],
    lang: str = "en",
    sender_email: str = "compliance@example.com",
    global_template: Optional[Dict[str, str]] = None,
    overrides_map: Optional[Dict[str, Dict[str, str]]] = None,
) -> bytes:
    """Export one Outlook-ready .eml draft (with per-service .xlsx attached) per service unit."""
    zbuf = io.BytesIO()
    seen_files: Set[str] = set()
    with zipfile.ZipFile(zbuf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for service_name, grp in _group_items_by_service(items, lang=lang).items():
            base = clean_file_name(service_name)
            eml_name = f"{base}.eml"
            attach_base = base
            counter = 1
            while eml_name.lower() in seen_files:
                attach_base = f"{base}_{counter}"
                eml_name = f"{attach_base}.eml"
                counter += 1
            seen_files.add(eml_name.lower())

            contact = contacts_map.get(service_name, {})
            recipients = collect_contact_emails(contact, fallback_service_name=service_name)
            recipient_header = ", ".join(recipients)
            override_tpl = (overrides_map or {}).get(service_name)
            subject, body = build_service_email_content(
                service_name,
                campaign,
                grp,
                track_meta,
                lang=lang,
                contact=contact,
                global_template=global_template,
                override_template=override_tpl,
            )
            xlsx_bytes = _single_service_xlsx_bytes(service_name, grp, track_meta, lang=lang)

            msg = EmailMessage()
            msg["Subject"] = sanitize_email_header(subject)
            msg["From"] = sanitize_email_header(sender_email)
            msg["To"] = sanitize_email_header(recipient_header)
            msg["X-Unsent"] = "1"
            msg.set_content(body)
            msg.add_attachment(
                xlsx_bytes,
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=f"{attach_base}.xlsx",
            )
            zf.writestr(eml_name, msg.as_bytes())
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

    date_fmt = "dd.mm.yyyy" if lang == "ro" else "yyyy-mm-dd"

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
        extra_meta_cols: List[Tuple[Dict[str, Any], int, bool]] = []
        extra_center_cols: Set[int] = set()
        for et in extra_tracks:
            lbl = et["label_ro"] if lang == "ro" else et["label_en"]
            base_idx = len(headers) + 1
            headers.extend([lbl, f"{lbl} Durata" if lang == "ro" else f"{lbl} Duration", f"{lbl} Valid"])
            valid_col_idx = base_idx + 2
            has_cond = bool(et.get("has_conditional"))
            extra_center_cols.update({base_idx, base_idx + 1, valid_col_idx})
            if has_cond:
                headers.append(f"{lbl} Cond.")
                extra_center_cols.add(base_idx + 3)
            extra_meta_cols.append((et, valid_col_idx, has_cond))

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
                _excel_date(mm.get("exam_date")),
                mm.get("duration_months") or "",
                _excel_date(mm.get("valid_until")),
                cond_txt if mm else "",
                _excel_date(mm.get("scheduled_date")),
                safe_excel_text(emp.get("national_id", "")),
                _excel_date(ts.get("exam_date")),
                ts.get("duration_months") or "",
                _excel_date(ts.get("valid_until")),
                safe_excel_text(emp.get("notes", "")),
                safe_excel_text(emp.get("job_title", "")),
                safe_excel_text(emp.get("department", "")),
                safe_excel_text(emp.get("email", "")),
                safe_excel_text(emp.get("phone", "")),
            ]
            for et, _vcol, has_cond in extra_meta_cols:
                er = recs.get(et["slug"]) or {}
                row.extend([_excel_date(er.get("exam_date")), er.get("duration_months") or "", _excel_date(er.get("valid_until"))])
                if has_cond:
                    er_cond = ("Da" if lang == "ro" else "Yes") if er.get("conditional") else ("Nu" if lang == "ro" else "No")
                    row.append(er_cond if er else "")
            ws.append(row)
            if mm.get("valid_until"):
                _apply_validity_highlight(ws.cell(row=idx + 1, column=6), mm.get("valid_until"))
            if ts.get("valid_until"):
                _apply_validity_highlight(ws.cell(row=idx + 1, column=12), ts.get("valid_until"))
            for et, valid_col_idx, _has_cond in extra_meta_cols:
                er = recs.get(et["slug"]) or {}
                if er.get("valid_until"):
                    _apply_validity_highlight(ws.cell(row=idx + 1, column=valid_col_idx), er.get("valid_until"))
        _style_worksheet(
            ws,
            headers,
            min_widths={
                1: 7, 2: 18, 3: 20, 4: 14, 5: 8, 6: 14, 7: 8, 8: 14,
                9: 15, 10: 14, 11: 8, 12: 14, 13: 18, 14: 16, 15: 18, 16: 20, 17: 12,
            },
            max_widths={
                1: 8, 2: 22, 3: 24, 4: 15, 5: 9, 6: 15, 7: 9, 8: 15,
                9: 16, 10: 15, 11: 9, 12: 15, 13: 24, 14: 20, 15: 22, 16: 24, 17: 14,
            },
            default_max_width=22,
            center_cols={1, 4, 5, 6, 7, 8, 9, 10, 11, 12, 17} | extra_center_cols,
            landscape=True,
            date_format=date_fmt,
        )
    else:
        headers = (
            ["Nr crt", "Nume", "Compartiment", "Departament", "Functie", "Cnp", "Mail", "Tel.", "Observatii"]
            if lang == "ro"
            else ["No.", "Employee Name", "Service Unit", "Division", "Job Title", "National ID", "Email", "Phone", "Notes"]
        )
        custom_meta_cols: List[Tuple[Dict[str, Any], int, bool]] = []
        custom_center_cols: Set[int] = {1, 6, 8}
        for tr in tracks:
            lbl = tr["label_ro"] if lang == "ro" else tr["label_en"]
            base_idx = len(headers) + 1
            headers.extend([lbl, "Durata" if lang == "ro" else "Duration (mo)", "Valid" if lang == "ro" else "Valid Until"])
            valid_col_idx = base_idx + 2
            has_cond = bool(tr.get("has_conditional"))
            custom_center_cols.update({base_idx, base_idx + 1, valid_col_idx})
            if has_cond:
                headers.append(f"{lbl} Cond.")
                custom_center_cols.add(base_idx + 3)
            custom_meta_cols.append((tr, valid_col_idx, has_cond))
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
            for tr, _vcol, has_cond in custom_meta_cols:
                rec = recs.get(tr["slug"]) or {}
                row.extend([_excel_date(rec.get("exam_date")), rec.get("duration_months") or "", _excel_date(rec.get("valid_until"))])
                if has_cond:
                    r_cond = ("Da" if lang == "ro" else "Yes") if rec.get("conditional") else ("Nu" if lang == "ro" else "No")
                    row.append(r_cond if rec else "")
            ws.append(row)
            for tr, valid_col_idx, _has_cond in custom_meta_cols:
                rec = recs.get(tr["slug"]) or {}
                if rec.get("valid_until"):
                    _apply_validity_highlight(ws.cell(row=idx + 1, column=valid_col_idx), rec.get("valid_until"))
        _style_worksheet(
            ws,
            headers,
            min_widths={1: 6, 2: 18, 3: 20},
            default_max_width=24,
            center_cols=custom_center_cols,
            landscape=True,
            date_format=date_fmt,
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
