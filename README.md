# Desktop Data Entry & Daily Report Automator

An automated Python workflow for ingesting branch-wise Excel sales workbooks, validating and cleaning records, generating a formatted consolidated Excel report, entering daily summary figures into a Tkinter desktop ERP application via PyAutoGUI, maintaining structured audit logs, and sending optional SMTP email notifications.

---

## Key Features

- **Dynamic Excel Ingestion**: Automatically discovers all `.xlsx` files in `branch_sheets/` (ignoring temporary `~$` lock files and macOS `._` AppleDouble files) and reads every worksheet.
- **Data Validation & Error Logging**: Validates product codes, names, quantities, and unit prices, logging all invalid rows and multi-error reasons to `reports/error_log.csv`.
- **Master Excel Report**: Generates `reports/Daily_Consolidated_Report.xlsx` with enterprise slate formatting, number formats, frozen headers, auto-filters, line-item formulas, and a grand total row.
- **Desktop ERP Application**: Minimal enterprise-style Tkinter application (`Daily Sales Entry System`) with keyboard navigation, input validation, and CSV persistence (`reports/erp_entries.csv`).
- **Automated Desktop Entry**: Launches `erp_app.py` via `subprocess.Popen`, enters consolidated summary figures using PyAutoGUI with `FAILSAFE = True`, verifies CSV persistence, and prevents duplicate entries.
- **Structured Error Handling & One-Time Retry**: Distinguishes non-recoverable errors (validation, configuration, `FailSafeException`, missing macOS Accessibility permission) from recoverable failures, captures `reports/error_screen.png` (when permitted) before retrying once, and always cleans up child processes.
- **Audit Logging & Optional Email**: Records every run to `reports/run_summary.log` and optionally emails the consolidated report via SMTP using environment-variable credentials.

---

## Technology Stack

- **Language**: Python 3.13 (3.10+ compatible)
- **Excel Processing**: `openpyxl`
- **Desktop GUI**: `tkinter` / `ttk` (Python standard library)
- **Desktop Automation**: `PyAutoGUI`, `Pillow`
- **Process, Logging, Storage & Email**: `subprocess`, `logging`, `csv`, `smtplib`, `email.message` (Python standard library)
- **Testing**: `unittest` (Python standard library)

---

## Architecture & Workflow

```text
branch_sheets/*.xlsx
        │
        ▼
[modules/excel_reader.py]      Discover & read all worksheets
        │
        ▼
[modules/data_cleaner.py]      Validate rows ──► reports/error_log.csv
        │
        ▼
[modules/report_generator.py]  Build workbook ─► reports/Daily_Consolidated_Report.xlsx
        │
        ▼  (optional: --automate-erp)
[modules/desktop_automation.py] Launch erp_app.py, enter summary via PyAutoGUI
        │                         ├─► On recoverable error: reports/error_screen.png + 1 retry
        │                         └─► Verified persistence ──► reports/erp_entries.csv
        ▼
[modules/audit_logger.py]      Append run summary ─► reports/run_summary.log
        │
        ▼  (optional: --send-email)
[modules/email_sender.py]      Send report & attachment via SMTP
```

---

## Project Folder Structure

```text
Desktop-Report-Automator/
├── branch_sheets/                  # Branch .xlsx sales files
│   ├── bangalore_sales.xlsx
│   ├── delhi_sales.xlsx
│   ├── mumbai_sales.xlsx
│   └── pune_sales.xlsx
├── modules/
│   ├── __init__.py
│   ├── audit_logger.py             # Structured run_summary.log writer
│   ├── data_cleaner.py             # Row validation & error_log.csv writer
│   ├── desktop_automation.py       # Subprocess launcher, PyAutoGUI, retry & screenshot
│   ├── email_sender.py             # Optional SMTP email with Excel attachment
│   ├── excel_reader.py             # Dynamic .xlsx discovery & worksheet reader
│   ├── report_generator.py         # Consolidated Excel formatter & summary reader
│   └── sample_data.py              # Sample branch sales Excel generator
├── reports/                        # Generated reports, logs, and CSV outputs
│   └── .gitkeep
├── tests/
│   ├── __init__.py
│   ├── test_audit_logger.py
│   ├── test_data_cleaner.py
│   ├── test_desktop_automation.py
│   ├── test_email_sender.py
│   ├── test_erp_app.py
│   ├── test_excel_reader.py
│   └── test_report_generator.py
├── .gitignore
├── config.py                       # Cross-platform Path configuration & constants
├── erp_app.py                      # Daily Sales Entry System (Tkinter GUI)
├── main.py                         # CLI pipeline orchestrator
├── README.md
└── requirements.txt
```

---

## Installation & Setup (macOS)

1. Navigate to the project directory:
   ```bash
   cd Desktop-Report-Automator
   ```
2. Create and activate a Python virtual environment:
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```
3. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

### Dependencies (`requirements.txt`)
- `openpyxl>=3.1.0`
- `PyAutoGUI>=0.9.54`
- `Pillow>=10.0.0`

---

## Input Excel Schema

Place one or more `.xlsx` workbooks in `branch_sheets/`. The branch name is derived dynamically from the filename (e.g., `pune_sales.xlsx` → `Pune`). Every worksheet must contain these columns (matching is **case-insensitive and whitespace-tolerant**, and columns may appear in any order):

| Column | Type | Validation Rule |
|---|---|---|
| `Product_Code` | String | Non-blank |
| `Product_Name` | String | Non-blank |
| `Quantity` | Numeric (`Decimal`) | Finite number `>= 0` (supports whole and fractional quantities, e.g. `12`, `2.5`; rejects `NaN`, `Infinity`, negatives, booleans) |
| `Unit_Price` | Numeric (`Decimal`) | Finite number `>= 0` (rounded to 2 decimal places; rejects `NaN`, `Infinity`, negatives, booleans) |

- **Extra Columns**: Safely ignored without affecting ingestion.
- **Missing Required Columns**: Worksheet is skipped and recorded in `reports/error_log.csv` (`Error_Category: Missing_Columns`), marking the run `PARTIAL_SUCCESS` instead of `SUCCESS`.
- **Corrupt / Empty Workbooks**: Recorded in `reports/error_log.csv` (`Workbook_Error`, `Empty_Workbook`, `Empty_Worksheet`) without halting valid workbooks.

**Example:**

| Product_Code | Product_Name | Quantity | Unit_Price |
|---|---|---|---|
| PRD-1001 | Enterprise Router X200 | 12 | 14500.00 |
| PRD-1002 | Cat6A Bulk Cable (m) | 2.5 | 350.00 |

---

## Data Validation & Error Logging

- Invalid records are excluded from the master report without crashing the pipeline.
- Duplicate `Product_Code` entries are preserved as separate sales line items.
- Multiple validation errors on the same row are combined into `Error_Reason`.
- Rejected rows and file/worksheet errors are written to `reports/error_log.csv` with columns:
  `Source_Branch`, `Source_File`, `Worksheet`, `Row_Number`, `Product_Code`, `Product_Name`, `Quantity`, `Unit_Price`, `Error_Category`, `Error_Reason`.

---

## Consolidated Report Output

Generated at `reports/Daily_Consolidated_Report.xlsx` (worksheet `Consolidated_Sales`):
- Columns: `Branch`, `Product_Code`, `Product_Name`, `Quantity`, `Unit_Price`, `Total_Revenue`.
- Uses live Excel formulas (`=D{row}*E{row}` for line-item revenue, `=SUM(...)` for grand totals).
- Formatted with a restrained slate header, number formatting (`#,##0` and `#,##0.00`), auto-fitted column widths, frozen header row (`A2`), auto-filter, and a highlighted `Grand Total` row.

---

## Desktop ERP Application (`erp_app.py`)

The **Daily Sales Entry System** is a standalone Tkinter window (`560x460`) with:
- Fields: `Report Date (YYYY-MM-DD)`, `Branch Name`, `Total Products Sold`, `Total Quantity`, `Total Revenue`.
- Controls: `Submit` (also bound to `<Return>`), `Clear`, and an inline status bar.
- Explicit `<Command-a>` and `<Control-a>` select-all bindings on every entry widget.
- Validated submissions append to `reports/erp_entries.csv`.

Launch standalone:
```bash
python erp_app.py
```

---

## PyAutoGUI Automation & macOS Permissions

When running `--automate-erp` on macOS:
1. **Accessibility Permission (Required for live PyAutoGUI input)**:
   - Open **System Settings → Privacy & Security → Accessibility**.
   - Grant access to the host application running Python (e.g., **Terminal**, **iTerm2**, or your IDE).
   - Without Accessibility permission, `AXIsProcessTrusted()` and `CGPreflightPostEventAccess()` return `False` and synthetic keystrokes will not reach the Tkinter window.
2. **Screen Recording Permission (Optional)**:
   - Required only if you want `reports/error_screen.png` captured on recoverable failures.
   - If not granted, `capture_error_screenshot()` logs a warning and continues cleanly without crashing.
3. **Fail-Safe**:
   - `pyautogui.FAILSAFE` remains enabled (`True`). Moving the mouse cursor to a screen corner aborts automation immediately.

---

## Error Handling, Screenshots & Retry Behavior

- **Non-Recoverable Errors** (fail immediately without retry): invalid summary payload, missing `erp_app.py`, ERP form validation failure, `FailSafeException`, or missing macOS Accessibility permission.
- **Recoverable Errors** (retried **once**): transient child startup exit or submission verification timeout.
- Before retrying:
  1. Captures `reports/error_screen.png` (best-effort).
  2. Checks `reports/erp_entries.csv` to confirm the record was not already persisted.
  3. Retries once; if the retry also fails, both the initial and retry errors are logged and raised.
- Before starting attempt 1, `automate_erp_entry_with_retry()` also checks `reports/erp_entries.csv` and skips submission (`skipped_duplicate`) if an identical record already exists.

---

## Audit Logging

Every execution of `main.py` appends a structured entry to `reports/run_summary.log` using Python's `logging` module (`INFO` on `SUCCESS`, `WARNING` on `PARTIAL_SUCCESS`, `ERROR` on `FAILED`), recording:
- Execution timestamp
- Total files discovered, processed, and failed/skipped
- Total input rows, valid rows, and invalid/error rows
- Generated report path and report status
- Total quantity and total revenue (`Decimal`-computed)
- ERP launch status, submission status, and retry attempts
- Screenshot status and path (if captured)
- Email status
- Final execution status (`SUCCESS`, `PARTIAL_SUCCESS`, or `FAILED`)

A run with skipped/corrupt workbooks, missing-column worksheets, invalid rows, or failed optional email delivery is recorded as `PARTIAL_SUCCESS` (never `SUCCESS`).

---

## Performance & Tested Scale

Benchmarked on macOS (Python 3.13, `tracemalloc` active) across 500, 10,000, and 50,000 rows:

| Rows | Read | Clean | Report Gen | Summary Read | Total | Peak Memory |
|---|---|---|---|---|---|---|
| 500 | 0.051s | 0.008s | 0.274s | 0.060s | 0.392s | 2.5 MB |
| 10,000 | 0.864s | 0.162s | 5.494s | 1.105s | 7.625s | 39.2 MB |
| 50,000 | 4.695s | 0.911s | 29.385s | 5.894s | 40.885s | 183.9 MB |

- Excel `.xlsx` worksheets have a hard limit of `1,048,576` rows (`1,048,574` data rows plus header and grand total); `generate_master_report` raises `ValueError` if exceeded rather than silently dropping data.

---

## SMTP Email Configuration

Email delivery is **optional** (`--send-email`). Credentials are read strictly from environment variables and are never hardcoded or logged:

| Variable | Required | Default | Description |
|---|---|---|---|
| `SMTP_HOST` | Yes | — | SMTP server hostname |
| `SMTP_PORT` | No | `587` | SMTP port (`587` uses STARTTLS; `465` uses SSL) |
| `SMTP_USER` | Yes | — | SMTP login username |
| `SMTP_PASSWORD` | Yes | — | SMTP password or app password |
| `EMAIL_TO` | Yes | — | Comma-separated recipient email address(es) |
| `EMAIL_FROM` | No | `SMTP_USER` | Sender email address |
| `SMTP_USE_SSL` | No | `false` | Set `true` or `1` to force `SMTP_SSL` |

**Example:**
```bash
export SMTP_HOST="smtp.example.com"
export SMTP_PORT="587"
export SMTP_USER="automation@example.com"
export SMTP_PASSWORD="your-app-password"
export EMAIL_TO="ops@example.com,manager@example.com"

python main.py --send-email
```

---

## CLI Commands

| Command | Description |
|---|---|
| `python main.py` | Ingest `branch_sheets/*.xlsx`, validate rows, generate `Daily_Consolidated_Report.xlsx` & `error_log.csv`, and write `run_summary.log`. |
| `python main.py --generate-sample` | Generate the 4 sample branch Excel files in `branch_sheets/` before running the pipeline. |
| `python main.py --launch-erp` | Run the pipeline and open the ERP desktop window for manual entry. |
| `python main.py --automate-erp` | Run the pipeline and automatically enter the consolidated summary into the ERP app via PyAutoGUI (with duplicate prevention and 1-time retry). |
| `python main.py --send-email` | Run the pipeline and email `Daily_Consolidated_Report.xlsx` using configured SMTP environment variables. |
| `python main.py --automate-erp --send-email` | Full end-to-end automated pipeline with audit logging and email notification. |

---

## Testing

Run the complete unit test suite:

```bash
python -m unittest discover -s tests -v
```

- All unit tests for PyAutoGUI desktop automation (`TestMockedERPAutomation`, `TestRetryAndScreenshotHandling`) and SMTP email delivery (`TestEmailSender`) use **mocks** and do not require a live display or send real emails.

---

## Known Limitations

- **macOS Permissions**: Live `--automate-erp` requires macOS Accessibility permission on the host terminal/IDE, and `error_screen.png` capture requires Screen Recording permission (gracefully skipped if unavailable).
- **Live SMTP Delivery**: Email construction, attachment handling, STARTTLS/login calls, and error handling have been verified with mocked SMTP tests; live delivery against an external SMTP server has not been executed in this environment.
- **Duplicate Guard Scope**: Duplicate prevention checks `reports/erp_entries.csv` for an exact match on `Report_Date`, `Branch_Name`, `Total_Products_Sold`, `Total_Quantity`, and `Total_Revenue`.
