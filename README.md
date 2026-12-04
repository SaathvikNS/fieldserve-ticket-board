# FieldServe Ticket Board

A Python application that uses an Excel workbook as a ticket-management workspace and synchronizes edits with a FieldServe REST API.

It focuses on the difficult parts of spreadsheet-backed integrations: field-level change detection, validation, concurrent edits, safe partial updates, recovery after uncertain writes, and transparent diagnostics.

## Highlights

- Two-way synchronization between an Excel workbook and a REST API.
- Field-level three-way reconciliation using a stored baseline.
- Conflict detection without discarding unrelated edits.
- Pre-write checks, partial updates, and post-write verification.
- Recovery checks when a write may have succeeded despite a network error.
- Validation for statuses, assigned personnel, and document references.
- Workflow stages, action owners, and integrity diagnostics.
- CSV export and validated CSV-based workbook edits.
- Bounded retries, rate-limit handling, and atomic local file replacement.

## Requirements

- Python 3.10+
- Access to a compatible FieldServe API environment
- API base URL and API key
- Dependencies from `requirements.txt`

## Setup

```bash
git clone https://github.com/SaathvikNS/fieldserve-ticket-board.git
cd fieldserve-ticket-board
python -m venv .venv
```

Activate the environment:

**Windows PowerShell**
```powershell
.venv\Scripts\Activate.ps1
```

**macOS / Linux**
```bash
source .venv/bin/activate
```

Install dependencies:

```bash
pip install -r requirements.txt
```

Create a local `.env` file in the project root:

```env
FIELDOPS_BASE_URL=https://your-api-host
FIELDOPS_API_KEY=your_api_key
```

The client also accepts `BASE_URL` and `API_KEY` as fallback names. The `FIELDOPS_` variables take precedence. Never commit API credentials or operational workbooks.

## Usage

### Generate the workbook

```bash
python sheet.py
```

Fetches the agent roster and ticket records and creates `fieldserve.xlsx`.

**Warning:** This creates a fresh workbook and can overwrite local edits that have not been synchronized. Back up the workbook before regenerating it.

### Synchronize

```bash
python sync.py
```

Runs one synchronization cycle. It retrieves current server data, compares local, baseline, and server values, validates changes, pushes safe local edits, reconciles results, and writes `sync_report.json`.

Synchronization can update records on the configured server. Only use credentials for an environment you are authorized to modify.

### Export tickets to CSV

```bash
python sheet.py export tickets.csv
```

Exports the ticket worksheet, including workflow and integrity columns.

### Apply CSV edits

```bash
python sheet.py apply edits.csv
```

The CSV must contain `Ticket ID`, `Column`, and `Value`:

| Ticket ID | Column | Value |
|---|---|---|
| 10001 | Status | Pending |
| 10001 | Purchase Order | https://example.com/purchase-order |

Editable columns are Status, Engineer, Manager, Purchase Order, Delivery Note, Work Report, and Invoice. The utility validates the entire input before saving, rejects duplicate or unknown ticket IDs, validates document URLs, and refreshes the derived workflow columns and Summary sheet. It does not call the API; run synchronization separately to submit edits.

Use `NA` only for Delivery Note and Invoice. Leave Value empty to clear an editable field.

## Workbook design

| Worksheet | Purpose |
|---|---|
| **Tickets** | Editable ticket fields, computed stage, action owner, and integrity flags |
| **Summary** | Pending ticket counts grouped by action owner |
| **Reference** | Agent and manager reference data used for validation |
| **_Baseline** | Hidden snapshot of the last synchronized values |

The baseline is maintained by the application. Do not edit it manually.

## Workflow evaluation

The first incomplete requirement determines the stage and action owner:

| Order | Requirement | Action owner |
|---|---|---|
| 1 | Assign manager | Coordinator |
| 2 | Assign engineer | Manager |
| 3 | Purchase order | Manager |
| 4 | Delivery note | Finance |
| 5 | Work report | Engineer |
| 6 | Invoice | Finance |

A document reference is complete when it is a valid HTTP or HTTPS URL. `NA` is accepted only for Delivery Note and Invoice. A ticket is marked Done when all six workflow requirements are satisfied.

## Synchronization model

For each editable field, the application compares:

- **Baseline (B):** the value from the last synchronized state.
- **Local (L):** the current workbook value.
- **Server (S):** the latest value from the API.

| Condition | Resolution |
|---|---|
| L = B | Accept a valid server change |
| S = B | Validate and push the local change |
| L = S | Treat both sides as agreeing |
| Both changed differently | Record a conflict; the valid server value wins |

Fields are reconciled independently. Before a write, the client fetches the latest ticket and checks whether the target fields changed. It sends only safe fields and verifies the result with another read. If the write outcome is uncertain, recovery logic inspects the server before advancing the baseline.

The API integration does not provide an atomic conditional-write mechanism. A concurrent change can still occur between the final pre-write check and the update request; the checks reduce this race but cannot eliminate it.

## Reliability and diagnostics

- Transient request failures and rate limits use bounded retries.
- Invalid local edits are rejected and reported.
- Invalid server values do not silently replace valid local corrections.
- Unverified edits remain pending for a later synchronization attempt.
- Workbook and report files are written through temporary files and atomic replacement.
- `sync_report.json` records conflicts, invalid values, update outcomes, and reconciliation details.

The repository does not include a hosted demo, API endpoint, credentials, or an operational workbook. A compatible API environment is required to generate populated data and run synchronization.

## Tests

The test suite uses synthetic fixtures and does not require API credentials or access to live ticket data.

Run it with:

```bash
python -m unittest discover -s tests -v
```

## Project structure

```text
.
├── api.py
├── merge.py
├── processor.py
├── sheet.py
├── sync.py
├── workflow.py
├── tests/
├── requirements.txt
├── submission.json
└── README.md
```
