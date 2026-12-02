"""Unit tests for audit logging to run_summary.log."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from modules.audit_logger import write_audit_log


class TestAuditLogger(unittest.TestCase):
    """Tests for structured audit log generation and failure recording."""

    def test_write_audit_log_success_contains_all_required_fields(self) -> None:
        """Successful execution writes an INFO audit entry with all summary fields."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            log_path = Path(tmp_dir) / "run_summary.log"
            summary = {
                "timestamp": "2026-12-02T21:25:00",
                "files_processed": 4,
                "total_input_rows": 20,
                "valid_rows": 20,
                "invalid_rows": 0,
                "report_path": "/tmp/Daily_Consolidated_Report.xlsx",
                "total_quantity": 704,
                "total_revenue": 4141900.00,
                "erp_launch_status": "Launched",
                "erp_submission_status": "Submitted",
                "retry_attempts": 0,
                "screenshot_path": None,
                "final_status": "SUCCESS",
            }
            result_path = write_audit_log(summary, log_path=log_path)
            self.assertEqual(result_path, log_path)
            content = log_path.read_text(encoding="utf-8")

            self.assertIn("[INFO]", content)
            self.assertIn("2026-12-02T21:25:00", content)
            self.assertIn("Total Files Discovered: 4", content)
            self.assertIn("Excel Files Processed: 4", content)
            self.assertIn("Failed/Skipped Files : 0", content)
            self.assertIn("Total Input Rows     : 20", content)
            self.assertIn("Valid Rows           : 20", content)
            self.assertIn("Invalid Rows         : 0", content)
            self.assertIn("Total Quantity       : 704", content)
            self.assertIn("Total Revenue        : 4141900.00", content)
            self.assertIn("ERP Launch Status    : Launched", content)
            self.assertIn("ERP Submission Status: Submitted", content)
            self.assertIn("Retry Attempts       : 0", content)
            self.assertIn("Screenshot Status    : Not Captured", content)
            self.assertIn("Screenshot Path      : None", content)
            self.assertIn("Email Status         : Not Requested", content)
            self.assertIn("Final Status         : SUCCESS", content)

    def test_write_audit_log_reflects_failed_erp_automation_at_error_level(self) -> None:
        """Failed ERP automation logs at ERROR level with retry and screenshot info."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            log_path = Path(tmp_dir) / "run_summary.log"
            summary = {
                "timestamp": "2026-12-02T21:26:00",
                "files_processed": 4,
                "total_input_rows": 20,
                "valid_rows": 18,
                "invalid_rows": 2,
                "report_path": "/tmp/Daily_Consolidated_Report.xlsx",
                "total_quantity": 650,
                "total_revenue": 3900000.00,
                "erp_launch_status": "Launched",
                "erp_submission_status": "Failed",
                "retry_attempts": 1,
                "screenshot_path": "/tmp/error_screen.png",
                "final_status": "FAILED",
                "error_detail": "ERP submission timed out after 1 retry.",
            }
            write_audit_log(summary, log_path=log_path)
            content = log_path.read_text(encoding="utf-8")

            self.assertIn("[ERROR]", content)
            self.assertIn("ERP Submission Status: Failed", content)
            self.assertIn("Retry Attempts       : 1", content)
            self.assertIn("Screenshot Path      : /tmp/error_screen.png", content)
            self.assertIn("Final Status         : FAILED", content)
            self.assertIn("ERP submission timed out after 1 retry.", content)


if __name__ == "__main__":
    unittest.main()
