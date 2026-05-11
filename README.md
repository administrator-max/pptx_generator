# pptx_converter

Entity-aware Capital Call PPTX generator. Receives JSON payloads from the
Apps Script pipeline and returns approval decks with **paginated portfolio
matrices** (5 rows per page, auto-generate new pages on overflow).

| Entity | Layout | Body rows | Matrix pages | Total slides |
|---|---|---:|---:|---:|
| **5E** | calls_as_rows | 15 | 3 | 7 |
| **ATH** | funds_as_rows | 7 | 2 | 6 |
| **LPE** | calls_as_rows_with_total | 4 | 1 | 5 |

---

## Project layout

```
pptx_converter/
├── app.py                    # Flask routes + error handling
├── entity_profiles.py        # LP entity registry + reconciliation
├── slide3_builders.py        # paginated matrix renderers (5E/ATH/LPE)
├── generate_pptx.py          # 5-base-slide deck assembly
├── requirements.txt          # Flask 3 + python-pptx + gunicorn
├── runtime.txt               # Python 3.11.7
├── render.yaml               # Render IaC spec (primary)
├── Procfile                  # fallback start command
├── .gitignore
├── samples/                  # test payloads, one per entity
│   ├── payload_5E.json
│   ├── payload_ATH.json
│   └── payload_LPE.json
└── scripts/                  # post-deploy smoke tests
    ├── smoke_test.ps1        # Windows / PowerShell
    └── smoke_test.sh         # Linux / macOS / CI
```

---

## Deploy to Render

### Option A — one-click (render.yaml auto-detected)

```powershell
# from the project root
git init
git add -A
git commit -m "Initial pptx_converter deploy (stage2 paginated)"
git remote add origin <your_repo_url>
git push -u origin main
```

Then in the Render dashboard:
1. **New** → **Blueprint** → pick the repo
2. Render reads `render.yaml`, provisions one Web Service named `pptx-generator`
3. Build runs automatically; service ready when `/health` returns 200

### Option B — manual web service

1. **New** → **Web Service** → connect repo
2. Environment: **Python 3**
3. Build command: `pip install -r requirements.txt`
4. Start command: `gunicorn app:app --bind 0.0.0.0:$PORT --workers 2 --timeout 60`
5. Health check path: `/health`
6. Region: **Singapore** (or whichever matches your Apps Script + Drive locality)

---

## Smoke test after deploy

```powershell
# Windows
.\scripts\smoke_test.ps1                                    # tests prod URL
.\scripts\smoke_test.ps1 -BaseUrl http://localhost:8000     # local

# Linux / macOS
./scripts/smoke_test.sh
./scripts/smoke_test.sh http://localhost:8000
```

Each script hits `/health`, `/entities`, and `POST /generate` once per entity,
downloading the resulting `.pptx` into `$TEMP` / `$TMPDIR` for visual inspection.

---

## API reference

### `GET /health`
Liveness check. Used by Render and Apps Script.
```json
{"status": "ok", "service": "pptx_converter", "entities_registered": 3}
```

### `GET /entities`
Introspection — returns the full registered entity profile, including fund
list and accounting rules. Useful for the Apps Script side to verify that its
`ENTITY_PROFILES` mirror is in sync with the Python source of truth.

### `POST /generate`
Request body: JSON payload (see `samples/payload_*.json` for the contract).
Response: binary `.pptx` (Content-Type
`application/vnd.openxmlformats-officedocument.presentationml.presentation`),
`Content-Disposition: attachment; filename=CapitalCall_<entity>_<date>.pptx`.

Status codes:
- `200` — success
- `400` — empty / malformed JSON
- `413` — payload over 5 MB
- `422` — entity unresolvable or reconciliation drift
- `500` — generation failure (with traceback when `FLASK_DEBUG=1`)

### `POST /generate-base64`
Same input. Returns JSON:
```json
{
  "entity": "LPE",
  "filename": "CapitalCall_LPE_April_03_2026.pptx",
  "size_bytes": 38110,
  "matrix_pages": 1,
  "total_slides": 5,
  "pptx_base64": "UEsDBBQABgAI..."
}
```

Use when the calling agent prefers base64 inline (e.g. Apps Script
`UrlFetchApp` chunked transfer concerns).

---

## Payload contract

Minimal fields:
```json
{
  "lp_entity": "5E | ATH | LPE",
  "lp_name": "Five Elements Capital Pte. Ltd.",
  "fund_name": "Colbeck Strategic Lending III FNT Feeder, LP",
  "notice_date": "April 15, 2026",
  "due_date": "April 28, 2026",
  "amount_due": "584,497.00",
  "call_breakdown": {
    "investments": "584497.00",
    "management_fee": "",
    "equalization_interest": ""
  },
  "portfolio_matrix": {
    "month_year": "April 2026",
    "due_date_label": "April 28, 2026",
    "current_fund": "Colbeck",
    "funds": [
      {"name": "MSA", "committed": 1000000, "total_invested": 904715, "remaining": 95285},
      ...
    ],
    "calls_by_fund": {
      "MSA": [{"amount": 538282, "date": "Sep '22"}, ...],
      ...
    }
  }
}
```

`portfolio_matrix` is built by Apps Script from the per-entity Google Sheet —
see the Apps Script side (`subagent_c_v5.gs`) for the accumulation logic.

Reconciliation rule (enforced server-side, returns 422 on drift):
```
investments + management_fee + equalization_interest ≈ amount_due  (tolerance $0.01)
```
`equalization_interest` is rejected for entities where
`accounting.equalization_supported = False`.

---

## Local development

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# Run dev server
$env:FLASK_DEBUG = "1"
python app.py                       # listens on :8000

# In another terminal — render a deck against local server
.\scripts\smoke_test.ps1 -BaseUrl http://localhost:8000
```

```bash
# Linux / macOS
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
FLASK_DEBUG=1 python app.py

./scripts/smoke_test.sh http://localhost:8000
```

You can also exercise the generator directly (skipping the Flask layer):
```bash
python3 generate_pptx.py samples/payload_LPE.json
# → writes test_LPE.pptx to the current dir
```

---

## Tuning

Pagination threshold lives at the top of `slide3_builders.py`:

```python
MAX_MATRIX_ROWS_PER_PAGE = 5      # change here, redeploy
```

All three layouts respect this constant uniformly. No other knobs needed.

---

## Versioning

| Version | Marker | What's in it |
|---|---|---|
| Stage 1 | branch / tag `stage1` | Entity-aware dispatch, simple slide 3 |
| Stage 2 (current) | branch / tag `stage2-paginated` | Paginated matrix, redesigned wire slide |

Bump the `service-version` string in `app.py` `/` route when shipping.

---

## Related components (not in this repo)

- **Apps Script** (`subagent_c_v5.gs`) — receives the PDF, extracts data via
  Claude, accumulates calls in a per-entity Google Sheet, builds the
  `portfolio_matrix` payload, POSTs to this service, then emails the resulting
  deck to the reviewer.
- **Per-entity Google Sheets** — one ledger per entity with two tabs (`calls`,
  `funds`). Source of truth for the cumulative state. Bootstrap helper
  `bootstrapEntitySheet_(code)` lives in the Apps Script.
