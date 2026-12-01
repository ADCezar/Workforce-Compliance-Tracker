# Workforce Compliance & Occupational Scheduling Workbench

A universal, multi-format **HR & Occupational Compliance Management System** built with **Python 3, SQLite (WAL), OpenPyXL, vanilla HTML5/CSS3/JS, and Docker** — engineered to eliminate manual bi-monthly scheduling spreadsheets, repetitive Excel VBA split macros, and fragmented USB-stick tracking folders.

🌐 **Live Demo (Static Browser Preview):** [https://adcezar.github.io/Workforce-Compliance-Tracker/](https://adcezar.github.io/Workforce-Compliance-Tracker/)

> [!IMPORTANT]
> **Hosted Demo vs. Full Local App:** The GitHub Pages link above is a **client-side browser demo** with zero backend server:
> - **Included in the Hosted Demo:** Pre-seeded 64-employee GDPR-safe synthetic workspace, bilingual **EN / RO** interface + **Light / Dark** themes, client-side **`.xlsx` / `.csv` / `.tsv` / `.json`** upload with **Smart Schema Auto-Mapper**, Scheduling Cycle tracking, and pure-browser generation of styled **`.xlsx`**, **per-service `.zip`**, and **Outlook `.eml` drafts** *(all uploaded files remain strictly inside your browser's RAM — zero network upload)*.
> - **Requires Local Setup:** Persistent **SQLite WAL** database, **`.sqlite` / `.db` binary database import**, Mapping Preset storage across sessions, and live **`.env` SMTP email dispatch**.
> - **For the full application**, pull/clone this repository and run `python app.py` or `docker compose up` locally — see [Quick Start](#quick-start).

---

## Interface Showcase

| Overview Dashboard (`Light` · `EN`) | Bi-Monthly Scheduling Cycles & `FA` Tracking |
| :---: | :---: |
| ![Overview Dashboard](assets/screenshots/01-dashboard-overview.png) | ![Scheduling Cycles](assets/screenshots/02-scheduling-campaigns.png) |
| **Smart Import — 17-Col Schema Auto-Mapper** | **Master Directory (`Dark` · `RO` · CNP Reveal)** |
| ![Smart Schema Importer](assets/screenshots/03-smart-schema-importer.png) | ![Master Directory Dark RO](assets/screenshots/04-master-directory-ro-dark.png) |

---

## How It Works (Under the Hood)

Instead of hardcoding a single spreadsheet template or relying on fragile manual Excel filters, the system separates **Schema Discovery**, **Dynamic Multi-Track Storage**, **Scheduling Campaigns**, and **Automated Service Dispatch**:

```mermaid
flowchart LR
    A["Upload .xlsx / .csv / .json / .sqlite"] --> B["Smart Header & Content Sniffer"]
    B --> C["Positional Duplicate-Header Resolver"]
    C --> D["Data Hygiene & CNP Validation"]
    D --> E[("SQLite WAL: Multi-Track DB")]
    E --> F["Bi-Monthly Scheduling Cycles"]
    F --> G["Working Tracker (.xlsx) & FA Lifecycle"]
    F --> H["Per-Service Split (.xlsx / .zip / .eml)"]
    G -- "Apply Completed FA" --> E
```

### 1. Multi-Format Ingestion & Positional Duplicate-Header Resolution (`engine/schema_detector.py`)
Real HR master workbooks often place two different compliance categories side-by-side with **identical column names** — for example, a 17-column workbook with **`Nr crt | Nume | Compartiment | Aptitudine | Durata | Valid | Cond. | Programare | Cnp | Siguranta | Durata | Valid | Observatii | Functie | Departament | Mail | Tel.`** where `Durata` and `Valid` appear **twice**.
- **Multi-Format Loader (`load_tabular_file`):** Natively reads **`.xlsx` / `.xlsm`** (`openpyxl` with multi-sheet selector), **`.csv` / `.tsv`** (auto-detecting `;`, `,`, `\t` delimiters and `UTF-8-BOM` / `Windows-1250` / `Latin-1` encodings for Romanian diacritics), **`.json`**, and arbitrary **`.sqlite` / `.db`** tables. Scores the first 10 rows to skip banner titles and locate the true table header automatically.
- **Left-to-Right Contextual State Machine (`detect_schema`):** Scans headers left-to-right while maintaining an active `current_track` anchor. The first `Durata` / `Valid` pair automatically binds to `occupational_health` (**Medicina Muncii**), whereas after encountering `Siguranta` (`traffic_safety`), the second `Durata` / `Valid` pair automatically binds to `traffic_safety` (`DUP PAIR RESOLVED`) rather than colliding.
- **Universal Adaptability + Content Sniffing:** For arbitrary open-source CSVs (IT security certifications, SSM/PSI training, fleet licenses), unmapped columns are inspected across sample rows to sniff **13-digit Romanian CNPs**, emails, calendar dates (checking date formats *before* phone regexes so ISO dates never misclassify), and sequential row indices.
- **Automated Data Hygiene:** Strips leading/trailing and duplicate internal whitespace across text fields (automatically merging trailing-space service/division duplicates), parses Excel date serials (`1899-12-30` epoch) + `DD.MM.YYYY` dates, computes missing `valid_until` values from `exam_date + duration_months`, and infers granular HR contract states from free-text observations (`Încetare CIM`, `Pensionare`, `Demisie`, `Decedat` vs. `CCC` / `CFP` / `CM` / `Inapt temporar` suspensions, while recognizing `Încetare suspendare` / `Încetare CCC` / `Revine în activitate` as active return-to-work and tagging `Detașare` separately).

### 2. Dynamic Compliance Tracks, Date Arithmetic & CNP Validation (`engine/dates_and_cnp.py`)
- **Custom Track Model:** Compliance categories are stored dynamically (`compliance_tracks` + `compliance_records`) rather than fixed columns — pre-configured for **Occupational Health** (with `Cond.` conditional support and `3 / 6 / 12`-month re-evaluation intervals) and **Traffic Safety**, while letting users add unlimited custom tracks (`SSM`, `PSI`, `ISCIR`, cloud certs).
- **Romanian CNP Checksum & Privacy Masking:** `parse_cnp()` validates all 13 digits against the official control key (`279146358279`), extracts biological sex, birth date, and exact age, guards against Excel float coercion (`...0`), and masks identifiers in the UI (`1880512••••••`) unless explicitly toggled open.
- **Calendar-Accurate Month Clamping:** `add_months()` handles short months and leap years safely (e.g., `2025-01-31 + 1 mo → 2025-02-28`, `2024-01-31 + 1 mo → 2024-02-29`).

### 3. Bi-Monthly Scheduling Cycles, `FA` Loopback & 15-Step Workspace Undo (`storage/db.py`)
Replaces ad-hoc monthly folders and temporary filtering sheets:
- **Live Preview & Campaign Snapshots:** Filter employees whose checkups are overdue or expire within any window (e.g., 30-day, **Bi-Monthly 60-day**, or 90-day cycle) while automatically excluding suspended (`CM` / `CCC` / `CFP` / `Inapt temporar`) or ended (`Încetare CIM` / `Demisie` / `Pensionare` / `Decedat`) contracts.
- **`Programare` & `FA` Status Workflow:** Track every employee inline across real operational states: **`Pending`** (`De programat`), **`To Notify`** (`De anunțat`), **`To Send`** (`De trimis`), **`Email Sent`** (`Trimis email`), **`In Progress`** (`Fișă în derulare`), **`Role Change`** (`Schimbare funcție`), **`Reschedule`** (`De reprogramat`), and green **`Completed (FA)`** (`FA`).
- **One-Click `Apply Completed FA to Master`:** Promotes every completed `fa_ok` row back into `compliance_records`, setting `exam_date`, automatically recalculating the next `valid_until` (`+3 / +6 / +12` months), clearing in-flight `scheduled_date`, and logging an audit entry.
- **Reversible 15-Step Workspace Undo (`undo_snapshots`):** Every bulk import, employee mutation, campaign creation/deletion, `Apply FA`, service-directory edit/prune, track update, or demo reset captures a pre-mutation snapshot in SQLite (`can_undo`), enabling instant 1-click rollback directly from the Audit Trail UI or `POST /api/audit/undo`.
- **Service Directory Maintenance:** Replacing a database automatically wipes stale demo contacts, and **Prune Unused Units** / per-row deletion keeps `Service Dispatch` synced solely to active departments.

### 4. Automated Excel Splitters & Outlook `.eml` Dispatch (`engine/exporter.py`)
Eliminates manual formatting and the legacy `SplitByServiceSheetsAndFiles` VBA macro with 4 structured, formula-injection-safe (`=`, `+`, `-`, `@` neutralized) exports in either **English** or **Romanian** — written with **native Excel dates** (`dd.mm.yyyy` / `yyyy-mm-dd` enabling Excel's Year → Month → Day Date Filters), automatic header **AutoFilter**, **Export Filtered (.xlsx)** subsets from the Employees directory, editable **Global + per-service Email Draft templates** (`{{compartiment}}`, `{{sef_serviciu}}`, `{{numar_salariati}}`, `{{perioada}}`, `{{lista_salariati}}`, etc.), wrapped text cells (`wrap_text` / `wrapText="1"`), compact screen/print column widths, and dynamic row heights across both server-side OpenPyXL and browser-side `xlsx-lite.js`:

| Export Button | Generated Artifact | Replaces Manual Step |
| :--- | :--- | :--- |
| **1. Working Tracker (`.xlsx`)** | `Nr crt \| Nume \| Compartiment \| Aptitudine \| Durata \| Valid \| Programare \| FA` | Master scheduling worksheet with green `#DCFCE7` cells on completed `FA` rows and overdue red highlights |
| **2. Sign-Off Multi-Sheet (`.xlsx`)** | `Centralizator` sheet + **one sheet per `Compartiment`**, adding `Semnătură salariat` & `Semnătură șef serviciu`, renumbered `1..N`, auto-fitted, landscape print-ready | VBA Steps 1 & 2 (`CleanSheetName` 31-char + unique suffix rules & per-sheet renumbering) |
| **3. Split by Service (`.zip`)** | Archive containing **one standalone styled `.xlsx` workbook per service unit**, ready to distribute | VBA Step 3 (saving individual `.xlsx` workbooks per service unit) |
| **4. Outlook Drafts (`.eml .zip`)** | RFC-2822 `.eml` (`X-Unsent: 1`) email drafts addressed to each Service Unit manager with localized body + that unit's `.xlsx` file **pre-attached** | Manual Outlook composing & attaching individual files (plus optional live SMTP dispatch via `.env`) |

---

## Project Architecture

```text
Workforce-Compliance-Tracker/
├── app.py                        # CLI & HTTP server entrypoint (--host, --port, --db-path, --no-seed)
├── Dockerfile & docker-compose.yml
├── .env.example                  # Optional SMTP settings (never commit .env or data/)
├── requirements.txt              # openpyxl>=3.1.2 (zero web-framework dependencies)
├── assets/screenshots/           # UI showcase screenshots embedded in README
├── engine/
│   ├── dates_and_cnp.py          # Date parsing, month-clamped arithmetic, CNP checksum/age/sex, contract notes
│   ├── schema_detector.py        # .xlsx/.csv/.tsv/.json/.sqlite loader, duplicate-header resolver & hygiene
│   ├── sample_data.py            # Deterministic 64-employee synthetic demo + sample 17-col .xlsx & CSV generators
│   ├── exporter.py               # Styled openpyxl workbooks, VBA-parity ZIP splitter, .eml drafts & CSV
│   └── notifications.py          # Optional .env-driven TLS SMTP mailer
├── storage/
│   └── db.py                     # Thread-safe SQLite WAL persistence, campaigns, FA loopback & audit log
├── server/
│   └── http_app.py               # ThreadingHTTPServer REST API + path-traversal-safe static file host
├── web/                          # Bilingual EN/RO Light/Dark dashboard + pure-JS XlsxLite & Demo fallback
│   ├── index.html & styles.css
│   ├── i18n.js                   # EN / RO dictionary & DOM translator
│   ├── xlsx-lite.js              # Pure-JS ZIP / OOXML .xlsx reader (DecompressionStream) & styled writer
│   ├── demo-engine.js            # Complete browser-side engine mirror for GitHub Pages static demo
│   └── app.js                    # Interactive controller
├── docs/                         # Byte-for-byte static mirror of web/ served via GitHub Pages
└── tests/                        # Unit & HTTP integration tests
    ├── test_dates_and_cnp.py
    ├── test_schema_detector.py
    ├── test_exporter.py
    └── test_api.py
```

---

## Quick Start

### Option A — Local Python

```bash
git clone https://github.com/ADCezar/Workforce-Compliance-Tracker.git
cd Workforce-Compliance-Tracker
pip install -r requirements.txt
python app.py --host 127.0.0.1 --port 8080
```

Open **`http://127.0.0.1:8080/`** in your browser. On first boot, the app initializes a clean **64-employee GDPR-safe synthetic dataset** in an OS-standard user-data folder **outside this Git repository** (`%LOCALAPPDATA%\WorkforceComplianceTracker\workforce.db` on Windows, `~/.local/share/workforce-compliance-tracker/workforce.db` on Linux, `~/Library/Application Support/WorkforceComplianceTracker/workforce.db` on macOS — overridable via `--db-path` or `WCT_DB_PATH`). Combined with `.gitignore` blocking all local DB/Excel/CSV/JSON/EML/ZIP/`.env` files as a second layer of protection, uploaded HR files and databases cannot be accidentally pushed to GitHub. Pass `--no-seed` if you want to start with an empty database and import your own files immediately.

### Option B — Docker Compose

```bash
docker compose up --build
```

Runs as non-root `appuser` on port `8080` and persists `workforce.db` locally under `./data`.

### Optional SMTP Email Configuration (`.env`)

Copy `.env.example` to `.env` if you want one-click direct sending from **Service Dispatch** (otherwise use **Download Outlook Drafts `.eml .zip`**, which works offline with zero credentials):

```env
SMTP_HOST=smtp.example.com
SMTP_PORT=587
SMTP_USER=compliance@example.com
SMTP_PASS=your-app-password-here
SMTP_FROM=Workforce Compliance <compliance@example.com>
SMTP_USE_TLS=true
```

---

## REST API Reference

| Method & Path | Purpose |
| :--- | :--- |
| `GET /api/health` | Backend health check & sanitized `.env` SMTP readiness |
| `GET /api/dashboard` | Summary KPIs, per-track health bars, service unit heatmap, urgent renewals & audit trail |
| `GET/POST /api/tracks` · `DELETE /api/tracks/<slug>` | Manage dynamic compliance tracks |
| `GET/POST /api/employees` · `PUT/DELETE /api/employees/<id>` | Filterable Master Directory CRUD with CNP parsing & auto validity calculation |
| `GET /api/employees/export?format=xlsx\|csv\|json&lang=en\|ro` | Formula-safe Master Roster download (exact 17-col layout when default tracks active) |
| `POST /api/import/preview` · `POST /api/import/commit` | Parse `.xlsx`/`.csv`/`.tsv`/`.json`/`.sqlite`, auto-map duplicate columns & commit cleaned records |
| `GET /api/import/sample?kind=ro_master_xlsx\|generic_certs_csv` | Download synthetic 17-column Excel or English IT certifications CSV sample |
| `GET/POST /api/presets` · `DELETE /api/presets/<id>` | Persist reusable column-mapping presets in SQLite |
| `GET/POST /api/campaigns` · `GET/DELETE /api/campaigns/<id>` | Create & manage bi-monthly scheduling cycles |
| `POST /api/campaigns/preview` | Live eligibility count preview before creating a cycle |
| `PUT /api/campaigns/<id>/items/<item_id>` · `POST /api/campaigns/<id>/bulk-update` | Update `Programare` dates, `FA` statuses & notes inline or in bulk |
| `POST /api/campaigns/<id>/apply-fa` | Promote completed `FA` rows back into Master DB and recalculate next expiry dates |
| `GET /api/campaigns/<id>/export?kind=tracker_xlsx\|signoff_multisheet\|split_zip\|eml_zip&lang=en\|ro` | Download styled `.xlsx`, split `.zip` per service, or `.eml` Outlook drafts bundle |
| `GET/PUT /api/contacts` · `DELETE /api/contacts/<unit>` · `POST /api/contacts/prune-unused` | Manage unit lead contacts, remove rows, or prune unreferenced units |
| `POST /api/campaigns/<id>/send-smtp` · `GET /api/campaigns/<id>/dispatch-preview` | Preview localized emails or dispatch via `.env` SMTP |
| `GET /api/audit` · `POST /api/audit/undo` · `POST /api/audit/<id>/undo` | Inspect audit log or restore workspace state from 15-step undo snapshots |
| `POST /api/workspace/reset-demo` | Reset workspace back to the 64-employee synthetic demo dataset |

---

## Running Tests

```bash
python -m unittest discover -s tests -v
```

Covers **26 unit & HTTP integration tests**: date/month-end/leap-year math, Romanian CNP checksum validation, contract status & termination auto-detection (`Acordul părților`, `Concediere`, `Expirare CIM`, `CCC`/`CM`/`CFP`), multi-format `.xlsx`/`.csv`/`.json`/`.sqlite` loading, positional duplicate-header resolution, VBA-parity `.xlsx`/`.zip`/`.eml` generation (native Excel dates & AutoFilter, wrapped cells, dynamic row heights, dynamic email variable substitution, formula-injection protection), filtered employee export, out-of-repo default SQLite storage isolation + `.gitignore` rules, and live HTTP REST API workflows.

---

## License

Released under the [MIT License](LICENSE).
