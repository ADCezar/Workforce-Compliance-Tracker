"""Optional .env-driven SMTP dispatcher (with graceful fallback to offline .eml drafts)."""

from __future__ import annotations

import os
import smtplib
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Dict, List, Optional

from engine.dates_and_cnp import clean_whitespace
from engine.exporter import (
    _group_items_by_service,
    _single_service_xlsx_bytes,
    build_service_email_content,
    clean_file_name,
    collect_contact_emails,
    sanitize_email_header,
)


def load_dotenv_if_present(env_path: str = ".env") -> None:
    """Populate os.environ from .env without overriding already-set system environment variables."""
    p = Path(env_path)
    if not p.is_file():
        return
    for raw_line in p.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        key = k.strip()
        val = v.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = val


def smtp_status() -> Dict[str, Any]:
    """Return non-sensitive SMTP readiness metadata (never returns passwords)."""
    load_dotenv_if_present()
    host = clean_whitespace(os.environ.get("SMTP_HOST"))
    user = clean_whitespace(os.environ.get("SMTP_USER"))
    passwd = os.environ.get("SMTP_PASS", "")
    from_email = clean_whitespace(os.environ.get("SMTP_FROM")) or user or "compliance@example.com"
    port_raw = os.environ.get("SMTP_PORT", "587").strip()
    port = int(port_raw) if port_raw.isdigit() else 587
    configured = bool(host and user and passwd and host != "smtp.example.com" and passwd != "your-app-password-here")
    return {
        "configured": configured,
        "host": host if configured else "",
        "port": port,
        "from_email": from_email,
    }


def send_service_emails(
    campaign: Dict[str, Any],
    items: List[Dict[str, Any]],
    track_meta: Dict[str, Any],
    contacts_map: Dict[str, Dict[str, Any]],
    lang: str = "en",
    global_template: Optional[Dict[str, str]] = None,
    overrides_map: Optional[Dict[str, Dict[str, str]]] = None,
) -> Dict[str, Any]:
    """Dispatch one email + .xlsx attachment per service unit using configured .env SMTP."""
    cfg = smtp_status()
    if not cfg["configured"]:
        raise ValueError(
            "SMTP credentials are not configured in environment/.env. Use Download Outlook Drafts (.eml .zip) instead."
        )

    host = os.environ["SMTP_HOST"].strip()
    user = os.environ["SMTP_USER"].strip()
    passwd = os.environ["SMTP_PASS"]
    port = cfg["port"]
    use_tls = os.environ.get("SMTP_USE_TLS", "true").strip().lower() not in {"0", "false", "no"}

    groups = _group_items_by_service(items, lang=lang)
    sent: List[Dict[str, Any]] = []
    skipped: List[Dict[str, Any]] = []

    with smtplib.SMTP(host, port, timeout=15) as server:
        if use_tls:
            server.starttls()
        server.login(user, passwd)

        for service_name, grp in groups.items():
            contact = contacts_map.get(service_name, {})
            valid_recipients = [e for e in collect_contact_emails(contact) if "@" in e]
            if not valid_recipients:
                skipped.append({"service_unit": service_name, "reason": "Missing manager or recipient email"})
                continue
            recipient_header = ", ".join(valid_recipients)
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
            msg["From"] = sanitize_email_header(cfg["from_email"])
            msg["To"] = sanitize_email_header(recipient_header)
            msg.set_content(body)
            msg.add_attachment(
                xlsx_bytes,
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=f"{clean_file_name(service_name)}.xlsx",
            )
            server.send_message(msg)
            sent.append({"service_unit": service_name, "to": recipient_header, "count": len(grp)})

    return {"sent": sent, "skipped": skipped}
