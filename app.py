"""CLI entrypoint for Workforce Compliance & Occupational Scheduling Workbench."""

from __future__ import annotations

import argparse
import os
import sys

from engine.notifications import load_dotenv_if_present
from server.http_app import create_http_server


def resolve_default_db_path() -> str:
    """Resolve the default SQLite path outside the Git repository unless overridden."""
    env_path = os.environ.get("WCT_DB_PATH", "").strip()
    if env_path:
        return os.path.expanduser(env_path)
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        return os.path.join(base, "WorkforceComplianceTracker", "workforce.db")
    if sys.platform == "darwin":
        return os.path.join(
            os.path.expanduser("~"),
            "Library",
            "Application Support",
            "WorkforceComplianceTracker",
            "workforce.db",
        )
    base = os.environ.get("XDG_DATA_HOME") or os.path.join(os.path.expanduser("~"), ".local", "share")
    return os.path.join(base, "workforce-compliance-tracker", "workforce.db")


def main() -> int:
    parser = argparse.ArgumentParser(description="Workforce Compliance Tracker HTTP Server")
    parser.add_argument("--host", default="127.0.0.1", help="Bind address (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8080, help="HTTP port (default: 8080)")
    parser.add_argument(
        "--db-path",
        default="",
        help="Custom SQLite database file path (overrides WCT_DB_PATH; default: OS local app-data folder outside this repo)",
    )
    parser.add_argument("--no-seed", action="store_true", help="Start with an empty database instead of synthetic demo data")
    args = parser.parse_args()

    load_dotenv_if_present()
    db_path = args.db_path or resolve_default_db_path()
    httpd, ctx = create_http_server(
        host=args.host,
        port=args.port,
        db_path=db_path,
        seed_demo=not args.no_seed,
    )
    print(f"Workforce Compliance Tracker listening on http://{args.host}:{args.port}/ (DB: {db_path})", flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down server...", flush=True)
    finally:
        httpd.shutdown()
        httpd.server_close()
        ctx.db.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
