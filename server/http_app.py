"""Zero-framework ThreadingHTTPServer exposing static UI and REST compliance endpoints."""

from __future__ import annotations

import base64
import binascii
import json
import mimetypes
import os
import traceback
from datetime import date, datetime, time as dt_time
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Dict, Optional, Tuple
from urllib.parse import parse_qs, unquote, urlparse

from engine.exporter import (
    EMAIL_TEMPLATE_VARIABLES,
    _group_items_by_service,
    build_service_email_content,
    clean_file_name,
    collect_contact_emails,
    default_email_template,
    export_campaign_tracker_xlsx,
    export_employees_csv,
    export_master_xlsx,
    export_service_eml_zip,
    export_signoff_multisheet_xlsx,
    export_split_by_service_zip,
)
from engine.notifications import send_service_emails, smtp_status
from engine.sample_data import build_sample_generic_csv_text, build_sample_master_xlsx_bytes
from engine.schema_detector import apply_mapping_and_clean, detect_schema, load_tabular_file
from storage.db import ComplianceDatabase


class AppContext:
    """Shared thread-safe server context."""

    def __init__(self, db: ComplianceDatabase, web_dir: str) -> None:
        self.db = db
        self.web_dir = os.path.abspath(web_dir)


def _track_lookup(db: ComplianceDatabase, slug: str) -> Dict[str, Any]:
    for t in db.list_tracks():
        if t["slug"] == slug:
            return t
    return {"slug": slug, "label_en": slug.replace("_", " ").title(), "label_ro": slug.replace("_", " ").title()}


def _json_default(obj: Any) -> str:
    """Serialize native Python date/datetime/time or non-JSON values safely."""
    if isinstance(obj, datetime):
        return obj.date().isoformat() if obj.hour == 0 and obj.minute == 0 and obj.second == 0 else obj.isoformat()
    if isinstance(obj, (date, dt_time)):
        return obj.isoformat()
    return str(obj)


class ComplianceRequestHandler(BaseHTTPRequestHandler):
    """Handles REST JSON/binary API endpoints and serves static frontend files."""

    server_version = "WorkforceCompliance/1.0"

    def log_message(self, fmt: str, *args: Any) -> None:  # pragma: no cover
        return

    @property
    def ctx(self) -> AppContext:
        return self.server.app_context  # type: ignore[attr-defined]

    def _send_security_headers(self) -> None:
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "strict-origin-when-cross-origin")
        self.send_header("Permissions-Policy", "camera=(), geolocation=(), microphone=()")
        self.send_header(
            "Content-Security-Policy",
            "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; "
            "font-src 'self' https://fonts.gstatic.com data:; img-src 'self' data:; connect-src 'self'; "
            "object-src 'none'; base-uri 'none'; frame-ancestors 'none'; form-action 'self'",
        )

    def _send_json(self, status: int, payload: Any) -> None:
        raw = json.dumps(payload, ensure_ascii=False, default=_json_default).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self._send_security_headers()
        self.end_headers()
        self.wfile.write(raw)

    def _send_bytes(self, status: int, data: bytes, ctype: str, filename: Optional[str] = None) -> None:
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self._send_security_headers()
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(data)

    def _read_json_body(self) -> Dict[str, Any]:
        raw_len = self.headers.get("Content-Length", "0") or "0"
        try:
            length = int(raw_len)
        except ValueError as exc:
            raise ValueError("Invalid Content-Length header.") from exc
        if length <= 0:
            return {}
        if length > 25 * 1024 * 1024:
            raise ValueError("Payload exceeds 25 MB limit.")
        raw = self.rfile.read(length)
        try:
            data = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise ValueError("Invalid JSON request body.") from exc
        return data if isinstance(data, dict) else {}

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        qs = parse_qs(parsed.query)
        try:
            if path.startswith("/api/"):
                self._route_get(path, qs)
                return
            self._serve_static(path)
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
        except Exception:
            traceback.print_exc()
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": "Internal server error."})

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        try:
            body = self._read_json_body()
            self._route_post(path, body)
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
        except Exception:
            traceback.print_exc()
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": "Internal server error."})

    def do_PUT(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        try:
            body = self._read_json_body()
            self._route_put(path, body)
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
        except Exception:
            traceback.print_exc()
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": "Internal server error."})

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        try:
            self._route_delete(path)
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
        except Exception:
            traceback.print_exc()
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": "Internal server error."})

    def _serve_static(self, req_path: str) -> None:
        rel = "index.html" if req_path in ("/", "") else req_path.lstrip("/")
        target = os.path.abspath(os.path.join(self.ctx.web_dir, rel))
        if not target.startswith(self.ctx.web_dir + os.sep) and target != self.ctx.web_dir:
            self._send_json(HTTPStatus.FORBIDDEN, {"error": "Forbidden path"})
            return
        if not os.path.isfile(target):
            self._send_json(HTTPStatus.NOT_FOUND, {"error": "Not found"})
            return
        ctype, _ = mimetypes.guess_type(target)
        if target.endswith(".js"):
            ctype = "application/javascript; charset=utf-8"
        elif target.endswith(".css"):
            ctype = "text/css; charset=utf-8"
        elif target.endswith(".html"):
            ctype = "text/html; charset=utf-8"
        with open(target, "rb") as f:
            self._send_bytes(HTTPStatus.OK, f.read(), ctype or "application/octet-stream")

    def _route_get(self, path: str, qs: Dict[str, list]) -> None:
        db = self.ctx.db
        qget = lambda k, default="": (qs.get(k) or [default])[0]

        if path == "/api/health":
            self._send_json(HTTPStatus.OK, {"status": "ok", "mode": "backend", "smtp": smtp_status()})
            return

        if path == "/api/dashboard":
            self._send_json(HTTPStatus.OK, db.get_dashboard())
            return

        if path == "/api/tracks":
            self._send_json(HTTPStatus.OK, {"tracks": db.list_tracks()})
            return

        if path == "/api/presets":
            self._send_json(HTTPStatus.OK, {"presets": db.list_presets()})
            return

        if path == "/api/contacts":
            self._send_json(HTTPStatus.OK, {"contacts": db.list_contacts(), "smtp": smtp_status()})
            return

        if path == "/api/email-templates":
            lang = "ro" if qget("lang", "en").lower() == "ro" else "en"
            cid_raw = qget("campaign_id")
            cid = int(cid_raw) if cid_raw.isdigit() else None
            def_s, def_b = default_email_template(lang)
            tpl = db.get_email_templates(lang, campaign_id=cid)
            self._send_json(
                HTTPStatus.OK,
                {
                    "default": {"subject": def_s, "body": def_b},
                    **tpl,
                    "variables": EMAIL_TEMPLATE_VARIABLES,
                },
            )
            return

        if path == "/api/audit":
            self._send_json(HTTPStatus.OK, {"entries": db.list_audit_log(limit=80)})
            return

        if path == "/api/import/sample":
            kind = qget("kind", "ro_master_xlsx")
            if kind == "generic_certs_csv":
                csv_bytes = build_sample_generic_csv_text().encode("utf-8")
                self._send_bytes(HTTPStatus.OK, csv_bytes, "text/csv; charset=utf-8", "sample_certifications.csv")
            else:
                xlsx_bytes = build_sample_master_xlsx_bytes()
                self._send_bytes(
                    HTTPStatus.OK,
                    xlsx_bytes,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "sample_master_workforce_17col.xlsx",
                )
            return

        if path == "/api/employees":
            emps = db.list_employees(
                search=qget("search"),
                department=qget("department"),
                service_unit=qget("service_unit"),
                track_slug=qget("track"),
                state_filter=qget("state"),
                duration_filter=qget("duration"),
                contract_status=qget("contract_status"),
            )
            self._send_json(HTTPStatus.OK, {"employees": emps, "total": len(emps)})
            return

        if path == "/api/employees/export":
            fmt = qget("format", "xlsx").lower()
            lang = "ro" if qget("lang", "en").lower() == "ro" else "en"
            search_q = qget("search")
            dept_q = qget("department")
            unit_q = qget("service_unit")
            track_q = qget("track")
            state_q = qget("state")
            dur_q = qget("duration")
            contract_q = qget("contract_status")
            is_filtered = qget("filtered") == "1" or any(
                (search_q, dept_q, unit_q, track_q, state_q, dur_q, contract_q)
            )
            tracks = db.list_tracks()
            emps = (
                db.list_employees(
                    search=search_q,
                    department=dept_q,
                    service_unit=unit_q,
                    track_slug=track_q,
                    state_filter=state_q,
                    duration_filter=dur_q,
                    contract_status=contract_q,
                )
                if is_filtered
                else db.list_employees()
            )
            stem = "workforce_filtered" if is_filtered else "workforce_master"
            if fmt == "json":
                self._send_bytes(
                    HTTPStatus.OK,
                    json.dumps({"tracks": tracks, "employees": emps}, ensure_ascii=False, indent=2).encode("utf-8"),
                    "application/json; charset=utf-8",
                    f"{stem}.json",
                )
            elif fmt == "csv":
                self._send_bytes(
                    HTTPStatus.OK,
                    export_employees_csv(tracks, emps).encode("utf-8-sig"),
                    "text/csv; charset=utf-8",
                    f"{stem}.csv",
                )
            else:
                self._send_bytes(
                    HTTPStatus.OK,
                    export_master_xlsx(tracks, emps, lang=lang),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    f"{stem}.xlsx",
                )
            return

        if path == "/api/campaigns":
            self._send_json(HTTPStatus.OK, {"campaigns": db.list_campaigns()})
            return

        parts = [p for p in path.split("/") if p]
        # /api/campaigns/<id> or /api/campaigns/<id>/export
        if len(parts) >= 3 and parts[1] == "campaigns" and parts[2].isdigit():
            cid = int(parts[2])
            camp = db.get_campaign(cid)
            if not camp:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "Campaign not found"})
                return
            if len(parts) == 3:
                self._send_json(HTTPStatus.OK, {"campaign": camp})
                return
            if len(parts) == 4 and parts[3] == "dispatch-preview":
                lang = "ro" if qget("lang", "en").lower() == "ro" else "en"
                track_meta = _track_lookup(db, camp["track_slug"])
                contacts_map = db.get_contacts_map()
                tpl = db.get_email_templates(lang, campaign_id=cid)
                global_tpl = tpl["global"] if tpl["global"]["is_custom"] else None
                def_s, def_b = default_email_template(lang)
                previews = []
                for svc, grp in _group_items_by_service(camp["items"], lang=lang).items():
                    ct = contacts_map.get(svc, {})
                    ov = tpl["overrides"].get(svc)
                    subj, body = build_service_email_content(
                        svc,
                        camp,
                        grp,
                        track_meta,
                        lang=lang,
                        contact=ct,
                        global_template=global_tpl,
                        override_template=ov,
                    )
                    raw_subj = (ov or {}).get("subject") or (global_tpl or {}).get("subject") or def_s
                    raw_body = (ov or {}).get("body") or (global_tpl or {}).get("body") or def_b
                    to_list = collect_contact_emails(ct, fallback_service_name=svc)
                    previews.append({
                        "service_unit": svc,
                        "manager_name": ct.get("manager_name", ""),
                        "manager_email": ct.get("manager_email", ""),
                        "extra_recipients": ct.get("extra_recipients") or [],
                        "to_emails": ", ".join(to_list),
                        "recipient_count": len(to_list),
                        "count": len(grp),
                        "attachment": f"{clean_file_name(svc)}.xlsx",
                        "subject": subj,
                        "body": body,
                        "is_custom": svc in tpl["overrides"],
                        "raw_subject": raw_subj,
                        "raw_body": raw_body,
                    })
                self._send_json(HTTPStatus.OK, {"previews": previews})
                return
            if len(parts) == 4 and parts[3] == "export":
                kind = qget("kind", "tracker_xlsx")
                lang = "ro" if qget("lang", "en").lower() == "ro" else "en"
                track_meta = _track_lookup(db, camp["track_slug"])
                if kind == "signoff_multisheet":
                    data = export_signoff_multisheet_xlsx(camp["items"], track_meta, lang=lang)
                    self._send_bytes(
                        HTTPStatus.OK,
                        data,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        f"signoff_multisheet_{cid}.xlsx",
                    )
                elif kind == "split_zip":
                    data = export_split_by_service_zip(camp["items"], track_meta, lang=lang)
                    self._send_bytes(HTTPStatus.OK, data, "application/zip", f"split_by_service_{cid}.zip")
                elif kind == "eml_zip":
                    contacts_map = db.get_contacts_map()
                    tpl = db.get_email_templates(lang, campaign_id=cid)
                    global_tpl = tpl["global"] if tpl["global"]["is_custom"] else None
                    data = export_service_eml_zip(
                        camp,
                        camp["items"],
                        track_meta,
                        contacts_map,
                        lang=lang,
                        sender_email=smtp_status()["from_email"],
                        global_template=global_tpl,
                        overrides_map=tpl["overrides"],
                    )
                    self._send_bytes(HTTPStatus.OK, data, "application/zip", f"service_email_drafts_{cid}.zip")
                else:
                    data = export_campaign_tracker_xlsx(camp, camp["items"], track_meta, lang=lang)
                    self._send_bytes(
                        HTTPStatus.OK,
                        data,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        f"scheduling_tracker_{cid}.xlsx",
                    )
                return

        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Endpoint not found"})

    def _route_post(self, path: str, body: Dict[str, Any]) -> None:
        db = self.ctx.db
        if path == "/api/tracks":
            self._send_json(HTTPStatus.CREATED, {"track": db.upsert_track(body)})
            return

        if path == "/api/employees":
            self._send_json(HTTPStatus.CREATED, {"employee": db.create_employee(body)})
            return

        if path == "/api/presets":
            self._send_json(HTTPStatus.CREATED, {"preset": db.save_preset(body.get("name", ""), body.get("config") or {})})
            return

        if path == "/api/workspace/reset-demo":
            res = db.reset_to_synthetic_demo()
            self._send_json(HTTPStatus.OK, {"reset": res})
            return

        if path == "/api/contacts/prune-unused":
            removed = db.prune_unused_contacts()
            self._send_json(HTTPStatus.OK, {"removed_count": removed, "contacts": db.list_contacts()})
            return

        if path == "/api/audit/undo":
            res = db.undo_audit_action(None)
            self._send_json(HTTPStatus.OK, {"undone": res})
            return

        if path == "/api/import/preview":
            sample_kind = body.get("sample_kind")
            if sample_kind == "ro_master_xlsx":
                filename = "sample_master_workforce_17col.xlsx"
                raw = build_sample_master_xlsx_bytes()
            elif sample_kind == "generic_certs_csv":
                filename = "sample_certifications.csv"
                raw = build_sample_generic_csv_text().encode("utf-8")
            else:
                filename = str(body.get("filename") or "upload.csv")
                b64 = str(body.get("content_b64") or "")
                if not b64:
                    raise ValueError("Missing file content.")
                if "," in b64 and b64.startswith("data:"):
                    b64 = b64.split(",", 1)[1]
                try:
                    raw = base64.b64decode(b64, validate=True)
                except (binascii.Error, ValueError) as exc:
                    raise ValueError("Invalid base64 file content.") from exc

            loaded = load_tabular_file(
                filename,
                raw,
                sheet_name=body.get("sheet_name"),
                table_name=body.get("table_name"),
            )
            detected = detect_schema(loaded["headers"], loaded["rows"])
            self._send_json(
                HTTPStatus.OK,
                {
                    "filename": filename,
                    "format": loaded["format"],
                    "sheets": loaded.get("sheets", []),
                    "tables": loaded.get("tables", []),
                    "selected_source": loaded.get("selected_source", ""),
                    "headers": loaded["headers"],
                    "row_count": len(loaded["rows"]),
                    "preview_rows": loaded["rows"][:8],
                    **detected,
                },
            )
            return

        if path == "/api/import/commit":
            sample_kind = body.get("sample_kind")
            if sample_kind == "ro_master_xlsx":
                filename = "sample_master_workforce_17col.xlsx"
                raw = build_sample_master_xlsx_bytes()
            elif sample_kind == "generic_certs_csv":
                filename = "sample_certifications.csv"
                raw = build_sample_generic_csv_text().encode("utf-8")
            else:
                filename = str(body.get("filename") or "upload.csv")
                b64 = str(body.get("content_b64") or "")
                if not b64:
                    raise ValueError("Missing file content for commit.")
                if "," in b64 and b64.startswith("data:"):
                    b64 = b64.split(",", 1)[1]
                try:
                    raw = base64.b64decode(b64, validate=True)
                except (binascii.Error, ValueError) as exc:
                    raise ValueError("Invalid base64 file content.") from exc

            loaded = load_tabular_file(
                filename,
                raw,
                sheet_name=body.get("sheet_name"),
                table_name=body.get("table_name"),
            )
            mapping_spec = body.get("mapping") or {}
            cleaned = apply_mapping_and_clean(loaded["headers"], loaded["rows"], mapping_spec)
            mode = "merge" if body.get("mode") == "merge" else "replace"
            result = db.commit_import(cleaned["tracks"], cleaned["employees"], mode=mode, hygiene=cleaned["hygiene"])
            preset_name = str(body.get("save_preset_name") or "").strip()
            if preset_name:
                db.save_preset(preset_name, mapping_spec)
            self._send_json(HTTPStatus.OK, {"result": result, "hygiene": cleaned["hygiene"]})
            return

        if path == "/api/campaigns/preview":
            matches = db.preview_campaign_matches(
                track_slug=str(body.get("track_slug") or "occupational_health"),
                date_from=str(body.get("date_from") or ""),
                date_to=str(body.get("date_to") or "2099-12-31"),
                include_overdue=bool(body.get("include_overdue", False)),
                exclude_inactive=bool(body.get("exclude_inactive", True)),
                department=str(body.get("department") or ""),
                service_unit=str(body.get("service_unit") or ""),
            )
            self._send_json(
                HTTPStatus.OK,
                {
                    "count": len(matches),
                    "sample": [
                        {
                            "full_name": m["employee"]["full_name"],
                            "service_unit": m["employee"]["service_unit"],
                            "valid_until": m["record"]["valid_until"],
                            "state": m["record"]["state"],
                        }
                        for m in matches[:10]
                    ],
                },
            )
            return

        if path == "/api/campaigns":
            self._send_json(HTTPStatus.CREATED, {"campaign": db.create_campaign(body)})
            return

        parts = [p for p in path.split("/") if p]
        if len(parts) == 4 and parts[1] == "audit" and parts[2].isdigit() and parts[3] == "undo":
            res = db.undo_audit_action(int(parts[2]))
            self._send_json(HTTPStatus.OK, {"undone": res})
            return
        if len(parts) == 4 and parts[1] == "campaigns" and parts[2].isdigit():
            cid = int(parts[2])
            action = parts[3]
            if action == "apply-fa":
                res = db.apply_campaign_fa(cid)
                self._send_json(HTTPStatus.OK, res)
                return
            if action == "bulk-update":
                camp = db.bulk_update_campaign_items(cid, body)
                if not camp:
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "Campaign not found"})
                    return
                self._send_json(HTTPStatus.OK, {"campaign": camp})
                return
            if action == "send-smtp":
                camp = db.get_campaign(cid)
                if not camp:
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "Campaign not found"})
                    return
                lang = "ro" if body.get("lang") == "ro" else "en"
                track_meta = _track_lookup(db, camp["track_slug"])
                tpl = db.get_email_templates(lang, campaign_id=cid)
                global_tpl = tpl["global"] if tpl["global"]["is_custom"] else None
                res = send_service_emails(
                    camp,
                    camp["items"],
                    track_meta,
                    db.get_contacts_map(),
                    lang=lang,
                    global_template=global_tpl,
                    overrides_map=tpl["overrides"],
                )
                self._send_json(HTTPStatus.OK, res)
                return

        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Endpoint not found"})

    def _route_put(self, path: str, body: Dict[str, Any]) -> None:
        db = self.ctx.db
        if path == "/api/contacts":
            self._send_json(HTTPStatus.OK, {"contacts": db.upsert_contacts(body.get("contacts") or [])})
            return
        if path == "/api/email-templates/global":
            lang = "ro" if body.get("lang") == "ro" else "en"
            tpl = db.save_global_email_template(
                lang=lang,
                subject=str(body.get("subject") or ""),
                body=str(body.get("body") or ""),
                reset=bool(body.get("reset", False)),
            )
            def_s, def_b = default_email_template(lang)
            self._send_json(HTTPStatus.OK, {"default": {"subject": def_s, "body": def_b}, **tpl})
            return
        parts = [p for p in path.split("/") if p]
        if len(parts) == 4 and parts[1] == "campaigns" and parts[2].isdigit() and parts[3] == "email-draft":
            cid = int(parts[2])
            if not db.get_campaign(cid):
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "Campaign not found"})
                return
            lang = "ro" if body.get("lang") == "ro" else "en"
            tpl = db.save_service_email_override(
                campaign_id=cid,
                lang=lang,
                service_unit=str(body.get("service_unit") or ""),
                subject=str(body.get("subject") or ""),
                body=str(body.get("body") or ""),
                reset=bool(body.get("reset", False)),
            )
            self._send_json(HTTPStatus.OK, tpl)
            return
        if len(parts) == 3 and parts[1] == "employees" and parts[2].isdigit():
            emp = db.update_employee(int(parts[2]), body)
            if not emp:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "Employee not found"})
                return
            self._send_json(HTTPStatus.OK, {"employee": emp})
            return
        if len(parts) == 5 and parts[1] == "campaigns" and parts[2].isdigit() and parts[3] == "items" and parts[4].isdigit():
            camp = db.update_campaign_item(int(parts[2]), int(parts[4]), body)
            if not camp:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "Campaign item not found"})
                return
            self._send_json(HTTPStatus.OK, {"campaign": camp})
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Endpoint not found"})

    def _route_delete(self, path: str) -> None:
        db = self.ctx.db
        parts = [p for p in path.split("/") if p]
        if len(parts) == 3 and parts[1] == "employees" and parts[2].isdigit():
            if db.delete_employee(int(parts[2])):
                self._send_json(HTTPStatus.OK, {"deleted": True})
                return
        elif len(parts) == 3 and parts[1] == "campaigns" and parts[2].isdigit():
            if db.delete_campaign(int(parts[2])):
                self._send_json(HTTPStatus.OK, {"deleted": True})
                return
        elif len(parts) == 3 and parts[1] == "presets" and parts[2].isdigit():
            if db.delete_preset(int(parts[2])):
                self._send_json(HTTPStatus.OK, {"deleted": True})
                return
        elif len(parts) == 3 and parts[1] == "tracks":
            if db.delete_track(parts[2]):
                self._send_json(HTTPStatus.OK, {"deleted": True})
                return
        elif len(parts) >= 3 and parts[1] == "contacts":
            unit = "/".join(parts[2:])
            if db.delete_contact(unit):
                self._send_json(HTTPStatus.OK, {"deleted": True})
                return
        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Resource not found"})


class _SingleBindThreadingHTTPServer(ThreadingHTTPServer):
    """Disable SO_REUSEADDR on Windows so two Python processes cannot silently share one port."""

    allow_reuse_address = os.name != "nt"


def create_http_server(
    host: str = "127.0.0.1",
    port: int = 8080,
    db_path: Optional[str] = None,
    seed_demo: bool = True,
    web_dir: Optional[str] = None,
) -> Tuple[ThreadingHTTPServer, AppContext]:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    resolved_db = db_path or os.path.join(root, "data", "workforce.db")
    resolved_web = web_dir or os.path.join(root, "web")
    db = ComplianceDatabase(resolved_db, seed_demo=seed_demo)
    ctx = AppContext(db=db, web_dir=resolved_web)
    httpd = _SingleBindThreadingHTTPServer((host, port), ComplianceRequestHandler)
    httpd.app_context = ctx  # type: ignore[attr-defined]
    return httpd, ctx
