# BlazeMeter Report Generator API

A FastAPI service that turns performance-test results into a formatted, multi-sheet
Excel report. It can pull results **directly from the BlazeMeter API** or from an
**uploaded aggregate CSV** (JMeter / BlazeMeter export), then render a styled
`.xlsx` with load configuration, observations, and a detailed response-time
breakdown (including automatic highlighting of transactions slower than 5 seconds).

A lightweight HTML frontend is bundled for local use and static hosting.

---

## Features

- **Pull from BlazeMeter** — fetch summary + transaction data for a master/session ID.
- **Parse CSV exports** — upload a JMeter/BlazeMeter aggregate CSV and normalize it.
- **Generate Excel** — produce a 3-sheet, fully styled `.xlsx` report.
- **Full pipeline** — fetch from BlazeMeter and download the report in one call.
- **Bundled frontend** — `frontend/index.html` served at `/`.

---

## Project structure

```
files/
├── api/
│   └── index.py              # Vercel serverless entrypoint (imports app.main:app)
├── app/
│   ├── main.py               # FastAPI app factory, CORS, router wiring
│   ├── config.py             # Env-driven settings
│   ├── schemas.py            # Pydantic request/response models
│   ├── routers/
│   │   ├── health.py         # /health, /api
│   │   ├── blazemeter.py     # /api/fetch-blazemeter, /api/full-pipeline
│   │   ├── csv_routes.py     # /api/parse-csv
│   │   └── report.py         # /api/generate-report
│   └── services/
│       ├── blazemeter.py     # BlazeMeter API client + normalization
│       ├── csv_parser.py     # Aggregate-CSV parser
│       └── excel.py          # XLSX report builder (openpyxl)
├── data/
│   ├── sample_aggregate.csv  # Sample upload for /api/parse-csv
│   └── sample_report.csv     # Reference of the rendered-report layout
├── frontend/
│   └── index.html            # Bundled UI
├── requirements.txt          # Python dependencies
├── vercel.json               # Vercel build/routing config
└── main.py                   # Legacy single-file version (not used by the app)
```

> **Note:** the deployed app is the `app/` package. The top-level `main.py` is an
> older single-file version kept for reference only — it is not imported by
> `api/index.py` or `app/main.py`.

---

## Prerequisites

- **Python 3.11+** (developed and tested on 3.13)
- `pip` for installing dependencies

---

## Local setup

From the project root (`files/`):

### 1. Create and activate a virtual environment

**Windows (PowerShell):**
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

**macOS / Linux:**
```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

`requirements.txt` includes `uvicorn` for local development. (On Vercel, the
platform provides its own ASGI server, so uvicorn is only needed locally.)

---

## Running locally

Start the dev server with auto-reload:

```bash
uvicorn app.main:app --reload --port 8000
```

Then open:

- **App / frontend:** http://localhost:8000/
- **Interactive API docs (Swagger):** http://localhost:8000/docs
- **Alternative docs (ReDoc):** http://localhost:8000/redoc
- **Health check:** http://localhost:8000/health

---

## Configuration

Settings are read from environment variables (see `app/config.py`). All have
sensible defaults, so none are required to run locally.

| Variable             | Default                              | Description                                  |
| -------------------- | ------------------------------------ | -------------------------------------------- |
| `APP_NAME`           | `BlazeMeter Report Generator API`    | Application title.                           |
| `APP_VERSION`        | `1.0.0`                              | Version string.                              |
| `BLAZEMETER_BASE_URL`| `https://a.blazemeter.com/api/v4`    | BlazeMeter API base URL.                     |
| `HTTP_TIMEOUT`       | `30`                                 | Outbound HTTP timeout (seconds).             |
| `CORS_ORIGINS`       | `*`                                  | Comma-separated allowed origins.             |

Set them inline (PowerShell example):

```powershell
$env:HTTP_TIMEOUT = "60"; uvicorn app.main:app --reload --port 8000
```

---

## API endpoints

| Method | Path                     | Description                                                        |
| ------ | ------------------------ | ------------------------------------------------------------------ |
| `GET`  | `/`                      | Serve the bundled frontend (or JSON metadata if missing).          |
| `GET`  | `/health`                | Liveness check with UTC timestamp.                                 |
| `GET`  | `/api`                   | API name, version, docs link.                                      |
| `POST` | `/api/fetch-blazemeter`  | Fetch and normalize report data from BlazeMeter.                   |
| `POST` | `/api/parse-csv`         | Parse an uploaded aggregate CSV into report data.                  |
| `POST` | `/api/generate-report`   | Render report data into a downloadable `.xlsx`.                    |
| `POST` | `/api/full-pipeline`     | Fetch from BlazeMeter and return the `.xlsx` in one call.          |

### Examples

**Health check**
```bash
curl http://localhost:8000/health
```

**Parse a CSV export** (uses the bundled sample)
```bash
curl -X POST http://localhost:8000/api/parse-csv \
  -F "file=@data/sample_aggregate.csv"
```

**Generate a report** from parsed/normalized data
```bash
curl -X POST http://localhost:8000/api/generate-report \
  -H "Content-Type: application/json" \
  -d @report_data.json \
  --output performance_test_report.xlsx
```

**Fetch from BlazeMeter**
```bash
curl -X POST http://localhost:8000/api/fetch-blazemeter \
  -H "Content-Type: application/json" \
  -d '{"api_key_id":"YOUR_KEY_ID","api_secret":"YOUR_SECRET","master_id":"YOUR_MASTER_ID"}'
```

**Full pipeline** (fetch + download report)
```bash
curl -X POST http://localhost:8000/api/full-pipeline \
  -H "Content-Type: application/json" \
  -d '{"api_key_id":"YOUR_KEY_ID","api_secret":"YOUR_SECRET","master_id":"YOUR_MASTER_ID"}' \
  --output performance_test_report.xlsx
```

---

## CSV input format

`/api/parse-csv` expects an **aggregate** export (one row per transaction). Column
headers are matched case-insensitively:

- **Label** — `label`, `transaction`, or `sampler label`
- **Average** — `average`, `avg`, `elapsed`, or `average response time`
- **Samples** — `samples`, `count`, `n`, or `# samples`
- **Error %** — any header containing `error`

```csv
Label,Average,Samples,Error %
ASM_S1_02_Login,2150,50,0
ASM_S1_05_Edit Agent,6300,50,2
...
```

Notes:
- **Average units:** values **> 100 are treated as milliseconds** (divided by 1000);
  values ≤ 100 are treated as already being in seconds. Normal web-transaction
  averages (hundreds–thousands of ms) convert correctly.
- Transaction **labels** are grouped into scenarios by their first two
  underscore-separated parts (e.g. `ASM_S1_02_Login` → scenario `ASM_S1`).
- Rows labeled `overall` / `total` are ignored.

See `data/sample_aggregate.csv` for a working example.

---

## Generated report

`build_excel` produces a workbook with three sheets:

1. **Load Test Configuration** — tool, environment, version, load level, total VUs,
   scenario list, and a per-scenario config table (VUs, iterations, think time, ramp-up).
2. **Observations** — average response time, test duration, samples per scenario,
   error percentage, error codes, and a Mendix peak-metrics row.
3. **Detailed Response Time** — every transaction's average; rows over 5 seconds are
   highlighted in red and repeated in a "Transactions above 5 sec." section.

The file is returned as a download named `performance_test_report.xlsx`.

---

## Deployment (Vercel)

The project is configured for Vercel via `vercel.json`:

- `api/index.py` is built with `@vercel/python` and exposes the ASGI `app`.
- `frontend/index.html` is served statically at `/`.
- API routes are forwarded to the Python function.

Deploy with the Vercel CLI:

```bash
npm i -g vercel
vercel          # preview deployment
vercel --prod   # production deployment
```

Set any non-default environment variables (see [Configuration](#configuration)) in
the Vercel project settings.

---

## Troubleshooting

- **`ModuleNotFoundError: app`** — run uvicorn from the project root (`files/`) so the
  `app` package is importable, e.g. `uvicorn app.main:app`.
- **`CSV parse error` (HTTP 400)** — the uploaded file isn't in the aggregate format.
  Use the columns shown in [CSV input format](#csv-input-format); `data/sample_report.csv`
  is a rendered-report layout and is **not** valid upload input.
- **`401 Invalid API credentials` / `404 Master ID not found`** — check your
  BlazeMeter API key, secret, and master ID.
- **`504 BlazeMeter API timed out`** — increase `HTTP_TIMEOUT`.
- **`error: linker 'link.exe' not found` / "Failed building wheel for pydantic-core"** —
  pip is trying to compile `pydantic-core` from Rust source because the pinned version
  has no wheel for your Python. Don't install Visual Studio Build Tools; instead use the
  current `requirements.txt` (pydantic `>=2.9.0`, which ships prebuilt 3.11–3.13 wheels)
  and reinstall: `pip install -r requirements.txt`. To be explicit, you can force
  wheels-only with `pip install --only-binary=:all: -r requirements.txt`.
