"""CLI entrypoint for Workforce Compliance & Occupational Scheduling Workbench."""

from __future__ import annotations

import argparse
import os
import sys

from engine.notifications import load_dotenv_if_present
from server.http_app import create_http_server


def main() -> int:
    parser = argparse.ArgumentParser(description="Workforce Compliance Tracker HTTP Server")
    parser.add_argument("--host", default="127.0.0.1", help="Bind address (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8080, help="HTTP port (default: 8080)")
    parser.add_argument("--db-path", default="", help="Custom SQLite database file path")
    parser.add_argument("--no-seed", action="store_true", help="Start with an empty database instead of synthetic demo data")
    args = parser.parse_args()

    load_dotenv_if_present()
    db_path = args.db_path or os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "workforce.db")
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
