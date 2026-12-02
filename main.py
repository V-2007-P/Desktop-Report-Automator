"""Entry point for Desktop Data Entry & Daily Report Automator."""

from __future__ import annotations

import argparse
import logging
from collections import Counter
from datetime import datetime
from typing import Any

from config import (
    BRANCH_SHEETS_DIR,
    ERROR_LOG_FILE,
    ERROR_SCREENSHOT_FILE,
    MASTER_REPORT_FILE,
    RUN_SUMMARY_LOG_FILE,
)
from modules.audit_logger import write_audit_log
from modules.data_cleaner import clean_and_log_errors
from modules.desktop_automation import (
    ApplicationLaunchError,
    ERPAutomationError,
    ERPSubmissionError,
    automate_erp_entry_with_retry,
    launch_erp_app,
)
from modules.email_sender import send_report_email
from modules.excel_reader import ingest_branch_sheets_detailed
from modules.report_generator import (
    calculate_report_totals,
    generate_master_report,
    read_consolidated_report_summary,
)
from modules.sample_data import generate_sample_branch_files

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger(__name__)


def parse_args() -> argparse.Namespace:
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description="Desktop Data Entry & Daily Report Automator"
    )
    parser.add_argument(
        "--generate-sample",
        action="store_true",
        help="Generate sample branch Excel files in branch_sheets/ before ingestion.",
    )
    parser.add_argument(
        "--launch-erp",
        action="store_true",
        help="Launch the Daily Sales Entry System desktop ERP window after reporting.",
    )
    parser.add_argument(
        "--automate-erp",
        action="store_true",
        help="Automatically enter consolidated report summary into the ERP app via PyAutoGUI.",
    )
    parser.add_argument(
        "--send-email",
        action="store_true",
        help="Send the Daily Consolidated Sales Report via SMTP using env credentials.",
    )
    return parser.parse_args()


def main() -> None:
    """Run ingestion, validation, reporting, optional ERP entry, email, and audit log."""
    args = parse_args()
    execution_ts = datetime.now().isoformat(timespec="seconds")

    if args.generate_sample:
        created = generate_sample_branch_files(BRANCH_SHEETS_DIR)
        logger.info("Generated %d sample branch files.", len(created))

    ingestion = ingest_branch_sheets_detailed(BRANCH_SHEETS_DIR)
    valid_records, all_errors = clean_and_log_errors(
        ingestion.raw_records,
        error_log_path=ERROR_LOG_FILE,
        ingestion_errors=ingestion.ingestion_errors,
    )

    report_path = generate_master_report(
        valid_records, output_path=MASTER_REPORT_FILE
    )
    report_status = "Generated"
    totals = calculate_report_totals(valid_records)

    branch_counts = Counter(record["Branch"] for record in valid_records)
    logger.info(
        "Excel files      : discovered=%d, processed=%d, failed/skipped=%d",
        ingestion.files_discovered,
        ingestion.files_processed,
        ingestion.files_failed,
    )
    logger.info("Ingested raw rows: %d", len(ingestion.raw_records))
    logger.info("Valid records    : %d", len(valid_records))
    logger.info("Logged errors    : %d (error log: %s)", len(all_errors), ERROR_LOG_FILE)
    for branch, count in sorted(branch_counts.items()):
        logger.info("  Branch %-12s: %d records", branch, count)
    logger.info(
        "Grand totals     : Quantity=%s, Revenue=%.2f",
        totals["total_quantity"],
        totals["total_revenue"],
    )
    logger.info("Master report    : %s", report_path)

    erp_launch_status = "Not Requested"
    erp_submission_status = "Not Requested"
    retry_attempts = 0
    screenshot_path: str | None = None
    screenshot_status = "Not Needed"
    error_detail: str | None = None
    erp_failed = False

    if args.automate_erp:
        summary = read_consolidated_report_summary(report_path)
        logger.info("Extracted summary: %s", summary)
        try:
            result = automate_erp_entry_with_retry(summary)
            screenshot_path = result.get("screenshot_path")
            retry_attempts = 1 if result.get("retried") else 0
            if screenshot_path:
                screenshot_status = "Captured"
            elif result.get("initial_error"):
                screenshot_status = "Unavailable (Permission/Capture Error)"

            if result["status"] == "skipped_duplicate":
                erp_launch_status = "Skipped (Duplicate)"
                erp_submission_status = "Skipped (Duplicate)"
                logger.info(
                    "ERP automation skipped (record already persisted in %s): %s",
                    result["csv_path"],
                    result["record"],
                )
            else:
                erp_launch_status = "Launched"
                erp_submission_status = "Submitted"
                logger.info(
                    "ERP automation succeeded (attempts=%d, retried=%s): %s (CSV: %s)",
                    result["attempts"],
                    result["retried"],
                    result["record"],
                    result["csv_path"],
                )
            if screenshot_path:
                logger.info("Failure screenshot captured at: %s", screenshot_path)
        except (ERPAutomationError, ApplicationLaunchError, ERPSubmissionError, ValueError) as exc:
            erp_failed = True
            error_detail = str(exc)
            erp_launch_status = (
                "Launch Failed" if isinstance(exc, ApplicationLaunchError) else "Launched"
            )
            erp_submission_status = "Failed"
            if "after 1 retry" in error_detail:
                retry_attempts = 1
            if ERROR_SCREENSHOT_FILE.exists():
                screenshot_path = str(ERROR_SCREENSHOT_FILE)
                screenshot_status = "Captured"
            else:
                screenshot_status = "Unavailable"
            logger.error("ERP automation failed: %s", exc)
    elif args.launch_erp:
        try:
            process = launch_erp_app()
            erp_launch_status = "Launched"
            erp_submission_status = "Manual Window Open"
            logger.info("ERP desktop application running (PID %d).", process.pid)
        except ApplicationLaunchError as exc:
            erp_failed = True
            error_detail = str(exc)
            erp_launch_status = "Launch Failed"
            erp_submission_status = "Failed"
            logger.error("Could not launch ERP application: %s", exc)

    has_data_or_file_issues = (
        ingestion.files_failed > 0 or len(all_errors) > 0
    )
    if erp_failed:
        final_status = "FAILED"
    elif has_data_or_file_issues:
        final_status = "PARTIAL_SUCCESS"
    else:
        final_status = "SUCCESS"

    email_status = "Not Requested"
    audit_summary: dict[str, Any] = {
        "timestamp": execution_ts,
        "files_discovered": ingestion.files_discovered,
        "files_processed": ingestion.files_processed,
        "files_failed": ingestion.files_failed,
        "total_input_rows": len(ingestion.raw_records),
        "valid_rows": len(valid_records),
        "invalid_rows": len(all_errors),
        "report_path": str(report_path),
        "report_status": report_status,
        "total_quantity": totals["total_quantity"],
        "total_revenue": totals["total_revenue"],
        "erp_launch_status": erp_launch_status,
        "erp_submission_status": erp_submission_status,
        "retry_attempts": retry_attempts,
        "screenshot_status": screenshot_status,
        "screenshot_path": screenshot_path,
        "email_status": email_status,
        "final_status": final_status,
        "error_detail": error_detail,
    }

    if args.send_email:
        email_result = send_report_email(audit_summary, attachment_path=report_path)
        if email_result["sent"]:
            email_status = f"Sent ({len(email_result['recipients'])} recipient(s))"
            logger.info("Email notification sent to: %s", ", ".join(email_result["recipients"]))
        else:
            email_status = f"Failed ({email_result['status']})"
            if final_status == "SUCCESS":
                final_status = "PARTIAL_SUCCESS"
            logger.warning("Email notification not sent (%s): %s", email_result["status"], email_result["error"])
        audit_summary["email_status"] = email_status
        audit_summary["final_status"] = final_status

    log_path = write_audit_log(audit_summary, log_path=RUN_SUMMARY_LOG_FILE)
    logger.info("Audit log written: %s", log_path)

    if erp_failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
