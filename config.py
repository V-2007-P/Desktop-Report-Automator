"""Central configuration for Desktop Data Entry & Daily Report Automator."""

from pathlib import Path

BASE_DIR: Path = Path(__file__).resolve().parent
BRANCH_SHEETS_DIR: Path = BASE_DIR / "branch_sheets"
REPORTS_DIR: Path = BASE_DIR / "reports"
ERROR_LOG_FILE: Path = REPORTS_DIR / "error_log.csv"
MASTER_REPORT_FILE: Path = REPORTS_DIR / "Daily_Consolidated_Report.xlsx"
ERP_APP_SCRIPT: Path = BASE_DIR / "erp_app.py"
ERP_ENTRIES_FILE: Path = REPORTS_DIR / "erp_entries.csv"
ERROR_SCREENSHOT_FILE: Path = REPORTS_DIR / "error_screen.png"
RUN_SUMMARY_LOG_FILE: Path = REPORTS_DIR / "run_summary.log"
ERP_LAUNCH_TIMEOUT_SECONDS: float = 2.0
EXCEL_MAX_ROWS: int = 1_048_576

REQUIRED_COLUMNS: tuple[str, ...] = (
    "Product_Code",
    "Product_Name",
    "Quantity",
    "Unit_Price",
)

SAMPLE_BRANCH_FILES: tuple[str, ...] = (
    "pune_sales.xlsx",
    "mumbai_sales.xlsx",
    "delhi_sales.xlsx",
    "bangalore_sales.xlsx",
)
