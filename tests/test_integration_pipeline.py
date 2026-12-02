"""End-to-end integration tests for the full automation pipeline."""

from __future__ import annotations

import csv
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from openpyxl import Workbook

from config import REQUIRED_COLUMNS
from modules.audit_logger import write_audit_log
from modules.data_cleaner import clean_and_log_errors
from modules.desktop_automation import automate_erp_entry_with_retry
from modules.email_sender import send_report_email
from modules.excel_reader import ingest_branch_sheets_detailed
from modules.report_generator import (
    calculate_report_totals,
    generate_master_report,
    read_consolidated_report_summary,
)


class TestIntegrationPipeline(unittest.TestCase):
    """Integration tests spanning ingestion, cleaning, reporting, ERP, audit, and email."""

    def test_end_to_end_partial_success_with_decimal_quantities_and_errors(self) -> None:
        """Pipeline handles mixed valid/invalid/corrupt files and logs PARTIAL_SUCCESS."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            sheets_dir = base / "branch_sheets"
            reports_dir = base / "reports"
            sheets_dir.mkdir()
            reports_dir.mkdir()

            # Branch 1: valid + fractional quantity + duplicate code + partial invalid row
            wb1 = Workbook()
            ws1 = wb1.active
            ws1.title = "Sales"
            ws1.append(list(REQUIRED_COLUMNS))
            ws1.append(["PRD-1", "Cable", 2.5, 10.0])
            ws1.append(["PRD-1", "Cable", 1.5, 10.0])  # Duplicate code kept as line item
            ws1.append(["PRD-2", "", 5, 20.0])  # Invalid partial row
            wb1.save(sheets_dir / "pune_sales.xlsx")
            wb1.close()

            # Branch 2: corrupt workbook
            (sheets_dir / "corrupt_sales.xlsx").write_text("corrupt", encoding="utf-8")

            ingestion = ingest_branch_sheets_detailed(sheets_dir)
            self.assertEqual(ingestion.files_discovered, 2)
            self.assertEqual(ingestion.files_processed, 1)
            self.assertEqual(ingestion.files_failed, 1)

            error_log_path = reports_dir / "error_log.csv"
            valid_records, all_errors = clean_and_log_errors(
                ingestion.raw_records,
                error_log_path=error_log_path,
                ingestion_errors=ingestion.ingestion_errors,
            )
            self.assertEqual(len(valid_records), 2)
            self.assertEqual(len(all_errors), 2)

            report_path = reports_dir / "Daily_Consolidated_Report.xlsx"
            generate_master_report(valid_records, output_path=report_path)
            totals = calculate_report_totals(valid_records)
            summary = read_consolidated_report_summary(
                report_path=report_path, report_date="2026-12-02"
            )
            self.assertEqual(totals["total_quantity"], 4)
            self.assertEqual(totals["total_revenue"], 40.0)
            self.assertEqual(summary["total_quantity"], 4)
            self.assertEqual(summary["total_revenue"], 40.0)

            erp_csv = reports_dir / "erp_entries.csv"
            fake_proc = MagicMock()
            fake_proc.poll.return_value = None

            def fake_submit(key: str) -> None:
                if key == "return":
                    from erp_app import save_erp_entry, validate_erp_entry

                    cleaned, errs = validate_erp_entry(
                        "2026-12-02", "Consolidated", 2, 4, 40.0
                    )
                    assert not errs and cleaned is not None
                    save_erp_entry(cleaned, output_path=erp_csv)

            with (
                patch("modules.desktop_automation.launch_erp_app", return_value=fake_proc),
                patch("modules.desktop_automation.terminate_process"),
                patch("modules.desktop_automation.time.sleep"),
                patch("modules.desktop_automation.pyautogui") as mock_gui,
            ):
                mock_gui.press.side_effect = fake_submit
                erp_result = automate_erp_entry_with_retry(
                    summary=summary,
                    entries_path=erp_csv,
                    screenshot_path=reports_dir / "error_screen.png",
                    retry_delay=0.0,
                )

            self.assertEqual(erp_result["status"], "submitted")

            # Verify audit log captures PARTIAL_SUCCESS and all counts
            audit_path = reports_dir / "run_summary.log"
            audit_summary = {
                "files_discovered": ingestion.files_discovered,
                "files_processed": ingestion.files_processed,
                "files_failed": ingestion.files_failed,
                "total_input_rows": len(ingestion.raw_records),
                "valid_rows": len(valid_records),
                "invalid_rows": len(all_errors),
                "report_path": str(report_path),
                "report_status": "Generated",
                "total_quantity": totals["total_quantity"],
                "total_revenue": totals["total_revenue"],
                "erp_launch_status": "Launched",
                "erp_submission_status": "Submitted",
                "retry_attempts": 0,
                "screenshot_status": "Not Needed",
                "screenshot_path": None,
                "email_status": "Sent (1 recipient(s))",
                "final_status": "PARTIAL_SUCCESS",
            }
            write_audit_log(audit_summary, log_path=audit_path)
            log_text = audit_path.read_text(encoding="utf-8")
            self.assertIn("[WARNING]", log_text)
            self.assertIn("Final Status         : PARTIAL_SUCCESS", log_text)
            self.assertIn("Failed/Skipped Files : 1", log_text)

            # Verify error_log.csv contains both Workbook_Error and Row_Validation
            with error_log_path.open("r", encoding="utf-8", newline="") as handle:
                error_rows = list(csv.DictReader(handle))
            categories = {row["Error_Category"] for row in error_rows}
            self.assertEqual(categories, {"Workbook_Error", "Row_Validation"})

            # Verify mocked email delivery
            mock_server = MagicMock()
            mock_smtp = MagicMock()
            mock_smtp.return_value.__enter__.return_value = mock_server
            with patch("modules.email_sender.smtplib.SMTP", mock_smtp):
                email_res = send_report_email(
                    audit_summary,
                    attachment_path=report_path,
                    env={
                        "SMTP_HOST": "smtp.example.com",
                        "SMTP_PORT": "587",
                        "SMTP_USER": "bot@example.com",
                        "SMTP_PASSWORD": "secret",
                        "EMAIL_TO": "ops@example.com",
                    },
                )
            self.assertTrue(email_res["sent"])


if __name__ == "__main__":
    unittest.main()
