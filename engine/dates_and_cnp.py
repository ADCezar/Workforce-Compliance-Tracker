"""Date normalization, calendar arithmetic, compliance status checks, and Romanian CNP parsing."""

from __future__ import annotations

import calendar
import re
import unicodedata
from datetime import date, datetime, timedelta
from typing import Any, Dict, Optional, Tuple

_EXCEL_EPOCH = datetime(1899, 12, 30)
_CNP_WEIGHTS = (2, 7, 9, 1, 4, 6, 3, 5, 8, 2, 7, 9)

_RO_CHAR_MAP = str.maketrans({
    "ș": "s", "ş": "s", "Ș": "S", "Ş": "S",
    "ț": "t", "ţ": "t", "Ț": "T", "Ţ": "T",
    "ă": "a", "Ă": "A",
    "â": "a", "Â": "A",
    "î": "i", "Î": "I",
})


def clean_whitespace(val: Any) -> str:
    """Trim leading/trailing whitespace and collapse internal spacing runs."""
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def strip_diacritics(text: Any) -> str:
    """Normalize Romanian diacritics and Unicode combining marks to ASCII equivalents."""
    s = clean_whitespace(text).translate(_RO_CHAR_MAP)
    nfd = unicodedata.normalize("NFD", s)
    return "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")


def parse_date(val: Any) -> Optional[str]:
    """Parse common spreadsheet, serial, ISO, and European dates into ISO YYYY-MM-DD."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, datetime):
        return val.date().isoformat()
    if isinstance(val, date):
        return val.isoformat()
    if isinstance(val, (int, float)):
        if 20000 <= val <= 80000:
            return (_EXCEL_EPOCH + timedelta(days=int(round(val)))).date().isoformat()
        return None

    s = clean_whitespace(val)
    if not s or s.lower() in {"none", "nan", "nat", "null", "n/a", "-"}:
        return None

    # Numeric Excel serial encoded as string
    if re.fullmatch(r"\d{5}(?:\.0+)?", s):
        serial = int(float(s))
        if 20000 <= serial <= 80000:
            return (_EXCEL_EPOCH + timedelta(days=serial)).date().isoformat()

    # Trim ISO timestamp suffix if present (e.g. 2026-04-12T00:00:00)
    date_part = s.split("T")[0].split(" ")[0]

    # ISO YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD
    m_iso = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", date_part)
    if m_iso:
        y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        try:
            return date(y, mo, d).isoformat()
        except ValueError:
            return None

    # European DD.MM.YYYY / DD/MM/YYYY / DD-MM-YYYY
    m_eu = re.fullmatch(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})", date_part)
    if m_eu:
        d, mo, y = int(m_eu.group(1)), int(m_eu.group(2)), int(m_eu.group(3))
        try:
            return date(y, mo, d).isoformat()
        except ValueError:
            return None

    return None


def add_months(iso_date: Optional[str], months: Optional[int]) -> Optional[str]:
    """Add calendar months cleanly, clamping day to target month's last day."""
    parsed = parse_date(iso_date)
    if not parsed or months is None or months <= 0:
        return None
    d = date.fromisoformat(parsed)
    zero_month = (d.month - 1) + int(months)
    year = d.year + (zero_month // 12)
    month = (zero_month % 12) + 1
    last_day = calendar.monthrange(year, month)[1]
    return date(year, month, min(d.day, last_day)).isoformat()


def days_until(iso_date: Optional[str], today: Optional[date] = None) -> Optional[int]:
    """Compute signed calendar days remaining until valid_until date."""
    parsed = parse_date(iso_date)
    if not parsed:
        return None
    ref = today or date.today()
    return (date.fromisoformat(parsed) - ref).days


def compliance_state(
    valid_until: Optional[str],
    today: Optional[date] = None,
    warn_days: int = 30,
    soon_days: int = 60,
) -> str:
    """Classify checkup expiry into missing | overdue | due_30 | due_60 | valid."""
    delta = days_until(valid_until, today=today)
    if delta is None:
        return "missing"
    if delta < 0:
        return "overdue"
    if delta <= warn_days:
        return "due_30"
    if delta <= soon_days:
        return "due_60"
    return "valid"


def parse_cnp(raw: Any, today: Optional[date] = None) -> Dict[str, Any]:
    """Validate a 13-digit Romanian CNP checksum and extract sex, birth_date, age, and mask."""
    empty = {
        "digits": "",
        "masked": "",
        "valid_checksum": False,
        "sex": None,
        "birth_date": None,
        "age": None,
    }
    if raw is None or isinstance(raw, bool):
        return empty
    txt = str(raw).strip()
    if re.fullmatch(r"\d+\.0+", txt):
        txt = txt.split(".", 1)[0]
    digits = re.sub(r"\D", "", txt)
    if not digits:
        return empty

    if len(digits) != 13:
        return {
            **empty,
            "digits": digits,
            "masked": (digits[:4] + "•••••") if len(digits) > 4 else digits,
        }

    total = sum(int(digits[i]) * _CNP_WEIGHTS[i] for i in range(12))
    rem = total % 11
    ctrl = 1 if rem == 10 else rem
    valid_checksum = ctrl == int(digits[12])

    s_digit = digits[0]
    century_map = {
        "1": 1900, "2": 1900,
        "3": 1800, "4": 1800,
        "5": 2000, "6": 2000,
        "7": 1900, "8": 1900,
    }
    sex: Optional[str] = None
    if s_digit in {"1", "3", "5", "7"}:
        sex = "M"
    elif s_digit in {"2", "4", "6", "8"}:
        sex = "F"

    birth_date_iso: Optional[str] = None
    age: Optional[int] = None
    century = century_map.get(s_digit)
    if century is not None:
        yy = int(digits[1:3])
        mm = int(digits[3:5])
        dd = int(digits[5:7])
        try:
            bd = date(century + yy, mm, dd)
            birth_date_iso = bd.isoformat()
            ref = today or date.today()
            age = ref.year - bd.year - ((ref.month, ref.day) < (bd.month, bd.day))
        except ValueError:
            birth_date_iso = None
            age = None

    return {
        "digits": digits,
        "masked": f"{digits[:7]}••••••",
        "valid_checksum": valid_checksum,
        "sex": sex,
        "birth_date": birth_date_iso,
        "age": age,
    }


def generate_valid_cnp(
    sex: str, year: int, month: int, day: int, county: int = 41, seq: int = 123
) -> str:
    """Generate a structurally valid synthetic Romanian CNP for demos and automated tests."""
    is_male = str(sex).upper().startswith("M")
    if 1800 <= year < 1900:
        s_digit = "3" if is_male else "4"
    elif 2000 <= year < 2100:
        s_digit = "5" if is_male else "6"
    else:
        s_digit = "1" if is_male else "2"
    base12 = (
        f"{s_digit}{year % 100:02d}{month:02d}{day:02d}"
        f"{max(1, min(52, county)):02d}{max(1, min(999, seq)):03d}"
    )
    total = sum(int(base12[i]) * _CNP_WEIGHTS[i] for i in range(12))
    rem = total % 11
    ctrl = 1 if rem == 10 else rem
    return f"{base12}{ctrl}"


def parse_boolean_cond(val: Any) -> bool:
    """Parse boolean/conditional checkup flags in Romanian and English."""
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return int(val) == 1
    norm = strip_diacritics(val).lower()
    return norm in {"da", "yes", "true", "1", "y", "conditionat", "apt conditionat", "conditional"}


def parse_duration_months(val: Any) -> Optional[int]:
    """Extract numeric duration in months from numbers or short text ('6 luni', '12')."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        num = int(round(val))
        return num if 1 <= num <= 120 else None
    norm = strip_diacritics(val).lower()
    if not norm:
        return None
    m_yr = re.search(r"(\d+)\s*(an|ani|year|years|yr|yrs)\b", norm)
    if m_yr:
        return min(120, max(1, int(m_yr.group(1)) * 12))
    m_num = re.search(r"(\d+)", norm)
    if m_num:
        num = int(m_num.group(1))
        return num if 1 <= num <= 120 else None
    return None


def parse_contract_from_notes(notes: Any) -> Tuple[str, str]:
    """Infer generic contract status (active/suspended/ended) and priority-matched detail from notes."""
    raw = clean_whitespace(notes)
    if not raw:
        return "active", ""
    norm = strip_diacritics(raw).lower()

    range_m = (
        re.search(r"(\d{1,2}[./-]\d{1,2}[./-]\d{4}\s*[-–]\s*\d{1,2}[./-]\d{1,2}[./-]\d{4})", norm)
        or re.search(r"(\d{1,2}[./]\d{1,2}\s*[-–]\s*\d{1,2}[./]\d{1,2}[./]\d{4})", norm)
        or re.search(r"(\d{1,2}[./-]\d{1,2}[./-]\d{4}\s+\d{1,2}[./-]\d{1,2}[./-]\d{4})", norm)
        or re.search(r"(\d{1,2}[./-]\d{1,2}[./-]\d{4})", norm)
    )
    span = ""
    if range_m:
        span = re.sub(r"\s*[-–]\s*", " - ", range_m.group(1).strip())
        if re.fullmatch(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}\s+\d{1,2}[./-]\d{1,2}[./-]\d{4}", span):
            span = re.sub(r"\s+", " - ", span)
    all_dates = re.findall(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}", norm)
    end_dt = all_dates[-1] if all_dates else ""

    if any(tok in norm for tok in ("decedat", "deceased")):
        return "ended", (f"Decedat: {end_dt}" if end_dt else "Decedat")
    if any(tok in norm for tok in ("demisie", "resigned")):
        return "ended", (f"Demisie: {end_dt}" if end_dt else "Demisie")
    if any(tok in norm for tok in ("pensionare", "pensionat", "retired")):
        return "ended", (f"Pensionare: {end_dt}" if end_dt else "Pensionare")
    if any(tok in norm for tok in ("acordul partilor", "acord partilor")):
        return "ended", (f"Acordul părților: {end_dt}" if end_dt else "Acordul părților")
    if any(tok in norm for tok in ("concediere", "concediat", "dismissed")):
        return "ended", (f"Concediere: {end_dt}" if end_dt else "Concediere")
    if any(tok in norm for tok in ("expirare cim", "expirare contract")):
        return "ended", (f"Expirare CIM: {end_dt}" if end_dt else "Expirare CIM")

    resume_re = r"(?:incet(?:are|eaza)\s+(?:suspendare(?:\s+cim)?|ccc|cfp|cm|detasare)|revine in activitate)"
    norm_no_resume = re.sub(resume_re, " ", norm)

    ended_terms = (
        "contract incheiat",
        "cim incheiat",
        "contract incetat",
        "incetare cim",
        "incetare contract",
        "desfacere cim",
        "incetare",
        "incetat",
        "lichidare",
        "terminated",
        "offboarded",
        "plecat",
    )
    if any(term in norm_no_resume for term in ended_terms):
        return "ended", (f"Încetare CIM: {end_dt}" if end_dt else "Încetare CIM")

    res_m = re.search(resume_re + r"(?:\D{0,24}(\d{1,2}[./-]\d{1,2}[./-]\d{4}))?", norm)
    if res_m:
        res_dt = res_m.group(1) or end_dt
        return "active", (f"Revenit: {res_dt}" if res_dt else "Revenit")

    if any(tok in norm for tok in ("crestere copil", "ingrijire copil", "parental", "maternity")) or re.search(r"\bccc\b", norm):
        return "suspended", (f"CCC: {span}" if span else "CCC")

    if any(tok in norm for tok in ("fara plata", "unpaid leave")) or re.search(r"\bcfp\b", norm):
        return "suspended", (f"CFP: {span}" if span else "CFP")

    if any(tok in norm for tok in ("concediu medical", "medical leave")) or re.search(r"\bcm\b", norm):
        return "suspended", (f"CM: {span}" if span else "CM")

    if any(tok in norm for tok in ("inapt temporar", "incapacitate temporara", "temporarily unfit")):
        return "suspended", (f"Inapt temporar: {span}" if span else "Inapt temporar")

    if any(tok in norm for tok in ("suspendat", "suspendare", "suspended", "concediu")):
        return "suspended", (f"Suspendat: {span}" if span else "Suspendat")

    if any(tok in norm for tok in ("detasare", "detasat", "secondment")):
        return "active", (f"Detașat: {span}" if span else "Detașat")

    return "active", ""
