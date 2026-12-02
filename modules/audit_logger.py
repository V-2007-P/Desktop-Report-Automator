"""Audit logging module for recording pipeline execution summaries."""

from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from typing import Any, Mapping

from config import RUN_SUMMARY_LOG_FILE


def _resolve_log_level(final_status: str) -> int:
    """Map final execution status string to an appropriate Python log level."""
    normalized = final_status.strip().upper()
    if "FAIL" in normalized or "ERROR" in normalized:
        return logging.ERROR
    if "PARTIAL" in normalized or "WARN" in normalized:
        return logging.WARNING
    return logging.INFO


def write_audit_log(
    summary_data: Mapping[str, Any],
    log_path: Path = RUN_SUMMARY_LOG_FILE,
) -> Path:
    """Append a structured execution audit entry to reports/run_summary.log."""
    log_path.parent.mkdir(parents=True, exist_ok=True)

    timestamp = str(
        summary_data.get("timestamp") or datetime.now().isoformat(timespec="seconds")
    )
    final_status = str(summary_data.get("final_status", "UNKNOWN"))
    level = _resolve_log_level(final_status)

    screenshot_path = summary_data.get("screenshot_path") or "None"
    screenshot_status = summary_data.get("screenshot_status") or (
        "Captured" if summary_data.get("screenshot_path") else "Not Captured"
    )
    total_revenue = float(summary_data.get("total_revenue", 0.0))

    files_discovered = summary_data.get(
        "files_discovered", summary_data.get("files_processed", 0)
    )
    files_processed = summary_data.get("files_processed", 0)
    files_failed = summary_data.get("files_failed", 0)

    audit_lines = [
        f"Execution Timestamp  : {timestamp}",
        f"Total Files Discovered: {files_discovered}",
        f"Excel Files Processed: {files_processed}",
        f"Failed/Skipped Files : {files_failed}",
        f"Total Input Rows     : {summary_data.get('total_input_rows', 0)}",
        f"Valid Rows           : {summary_data.get('valid_rows', 0)}",
        f"Invalid Rows         : {summary_data.get('invalid_rows', 0)}",
        f"Generated Report     : {summary_data.get('report_path', '')}",
        f"Report Status        : {summary_data.get('report_status', 'Generated')}",
        f"Total Quantity       : {summary_data.get('total_quantity', 0)}",
        f"Total Revenue        : {total_revenue:.2f}",
        f"ERP Launch Status    : {summary_data.get('erp_launch_status', 'Not Requested')}",
        f"ERP Submission Status: {summary_data.get('erp_submission_status', 'Not Requested')}",
        f"Retry Attempts       : {summary_data.get('retry_attempts', 0)}",
        f"Screenshot Status    : {screenshot_status}",
        f"Screenshot Path      : {screenshot_path}",
        f"Email Status         : {summary_data.get('email_status', 'Not Requested')}",
        f"Final Status         : {final_status}",
    ]
    error_detail = summary_data.get("error_detail")
    if error_detail:
        audit_lines.append(f"Error Detail         : {error_detail}")

    message = "Run Summary\n  " + "\n  ".join(audit_lines) + "\n" + ("-" * 60)

    audit_logger = logging.getLogger(f"audit.{id(log_path)}")
    audit_logger.setLevel(logging.INFO)
    audit_logger.propagate = False

    handler = logging.FileHandler(log_path, mode="a", encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    audit_logger.addHandler(handler)
    try:
        audit_logger.log(level, message)
    finally:
        audit_logger.removeHandler(handler)
        handler.close()

    return log_path
