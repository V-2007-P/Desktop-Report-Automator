"""Unit tests for the desktop ERP launcher and mocked PyAutoGUI automation."""

from __future__ import annotations

import csv
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from erp_app import ERP_CSV_COLUMNS, save_erp_entry, validate_erp_entry
from modules.desktop_automation import (
    ApplicationLaunchError,
    ERPSubmissionError,
    _normalize_summary,
    automate_erp_entry,
    automate_erp_entry_with_retry,
    capture_error_screenshot,
    launch_erp_app,
    terminate_process,
)


class TestDesktopAutomationLauncher(unittest.TestCase):
    """Tests for safe subprocess launching and early-exit detection."""

    def test_missing_script_raises_launch_error(self) -> None:
        """Launching a nonexistent script raises ApplicationLaunchError."""
        missing = Path("/nonexistent/path/erp_app.py")
        with self.assertRaises(ApplicationLaunchError):
            launch_erp_app(app_path=missing, startup_timeout=0.1)

    def test_negative_timeout_raises_value_error(self) -> None:
        """Negative startup_timeout is rejected."""
        with self.assertRaises(ValueError):
            launch_erp_app(startup_timeout=-1.0)

    def test_early_exit_script_raises_launch_error_with_details(self) -> None:
        """A child process that exits during startup raises ApplicationLaunchError."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            failing_script = Path(tmp_dir) / "fail_app.py"
            failing_script.write_text(
                "import sys; sys.stderr.write('boom'); sys.exit(2)\n",
                encoding="utf-8",
            )
            with self.assertRaises(ApplicationLaunchError) as ctx:
                launch_erp_app(
                    app_path=failing_script,
                    python_executable=sys.executable,
                    startup_timeout=1.0,
                    poll_interval=0.05,
                )
            self.assertIn("exit code 2", str(ctx.exception))
            self.assertIn("boom", str(ctx.exception))

    def test_healthy_process_launches_and_terminates_cleanly(self) -> None:
        """A long-running child process stays alive past startup_timeout."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            sleep_script = Path(tmp_dir) / "healthy_app.py"
            sleep_script.write_text(
                "import time; time.sleep(10)\n",
                encoding="utf-8",
            )
            proc = launch_erp_app(
                app_path=sleep_script,
                python_executable=sys.executable,
                startup_timeout=0.3,
                poll_interval=0.05,
            )
            try:
                self.assertIsNone(proc.poll())
            finally:
                terminate_process(proc)
            self.assertIsNotNone(proc.poll())


class TestMockedERPAutomation(unittest.TestCase):
    """Mocked PyAutoGUI automation tests (isolated from live display)."""

    def test_normalize_summary_field_mapping(self) -> None:
        """Summary dictionary maps cleanly to ERP string field payloads."""
        payload = _normalize_summary(
            {
                "report_date": "2026-12-02",
                "total_products_sold": 20,
                "total_quantity": 704,
                "total_revenue": 4141900,
            }
        )
        self.assertEqual(
            payload,
            {
                "Report_Date": "2026-12-02",
                "Branch_Name": "Consolidated",
                "Total_Products_Sold": "20",
                "Total_Quantity": "704",
                "Total_Revenue": "4141900.00",
            },
        )

    def test_normalize_summary_preserves_fractional_quantity(self) -> None:
        """Fractional consolidated quantity is preserved without integer truncation."""
        payload = _normalize_summary(
            {
                "report_date": "2026-12-02",
                "total_products_sold": 3,
                "total_quantity": 12.75,
                "total_revenue": 1500.5,
            }
        )
        self.assertEqual(payload["Total_Quantity"], "12.75")
        self.assertEqual(payload["Total_Revenue"], "1500.50")

    def test_automate_erp_entry_success_with_mocks(self) -> None:
        """Mocked PyAutoGUI enters fields in order and verifies CSV persistence."""
        summary = {
            "report_date": "2026-12-02",
            "branch_name": "Consolidated",
            "total_products_sold": 20,
            "total_quantity": 704,
            "total_revenue": 4141900.00,
        }

        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "erp_entries.csv"
            fake_proc = MagicMock()
            fake_proc.poll.return_value = None

            def simulate_return_submit(key: str) -> None:
                if key == "return":
                    cleaned, errors = validate_erp_entry(
                        "2026-12-02", "Consolidated", 20, 704, 4141900.00
                    )
                    assert not errors and cleaned is not None
                    save_erp_entry(cleaned, output_path=csv_path)

            with (
                patch("modules.desktop_automation.launch_erp_app", return_value=fake_proc),
                patch("modules.desktop_automation.terminate_process") as mock_terminate,
                patch("modules.desktop_automation.time.sleep"),
                patch("modules.desktop_automation.pyautogui") as mock_gui,
            ):
                mock_gui.press.side_effect = simulate_return_submit
                result = automate_erp_entry(
                    summary=summary,
                    entries_path=csv_path,
                    startup_timeout=0.1,
                    verify_timeout=1.0,
                )

            self.assertEqual(mock_gui.PAUSE, 0.5)
            self.assertTrue(mock_gui.FAILSAFE)
            written_values = [call.args[0] for call in mock_gui.write.call_args_list]
            self.assertEqual(
                written_values,
                ["2026-12-02", "Consolidated", "20", "704", "4141900.00"],
            )
            self.assertEqual(mock_gui.hotkey.call_count, 5)
            for hk_call in mock_gui.hotkey.call_args_list:
                self.assertEqual(hk_call.args, ("ctrl", "a"))
            backspace_calls = [c for c in mock_gui.press.call_args_list if c.args == ("backspace",)]
            self.assertEqual(len(backspace_calls), 5)
            self.assertEqual(result["status"], "submitted")
            self.assertEqual(result["record"]["Branch_Name"], "Consolidated")
            self.assertEqual(result["record"]["Total_Quantity"], "704")
            self.assertEqual(result["record"]["Total_Revenue"], "4141900.00")
            mock_terminate.assert_called_once_with(fake_proc)

            with csv_path.open("r", encoding="utf-8", newline="") as handle:
                rows = list(csv.DictReader(handle))
            self.assertEqual(len(rows), 1)
            self.assertEqual(tuple(rows[0].keys()), ERP_CSV_COLUMNS)

    def test_automate_erp_entry_propagates_launch_failure(self) -> None:
        """Failed application launch raises ApplicationLaunchError."""
        with patch(
            "modules.desktop_automation.launch_erp_app",
            side_effect=ApplicationLaunchError("startup failed"),
        ):
            with self.assertRaises(ApplicationLaunchError):
                automate_erp_entry(
                    {
                        "report_date": "2026-12-02",
                        "total_products_sold": 20,
                        "total_quantity": 704,
                        "total_revenue": 4141900.0,
                    }
                )

    def test_automate_erp_entry_raises_on_verification_timeout(self) -> None:
        """Missing CSV persistence within verify_timeout raises ERPSubmissionError."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "erp_entries.csv"
            fake_proc = MagicMock()
            fake_proc.poll.return_value = None
            fake_proc.communicate.return_value = ("", "")

            with (
                patch("modules.desktop_automation.launch_erp_app", return_value=fake_proc),
                patch("modules.desktop_automation.time.sleep"),
                patch("modules.desktop_automation.pyautogui"),
            ):
                with self.assertRaises(ERPSubmissionError):
                    automate_erp_entry(
                        summary={
                            "report_date": "2026-12-02",
                            "total_products_sold": 20,
                            "total_quantity": 704,
                            "total_revenue": 4141900.0,
                        },
                        entries_path=csv_path,
                        verify_timeout=0.05,
                    )
            fake_proc.terminate.assert_called_once()

    def test_automate_erp_entry_reports_validation_error_distinctly(self) -> None:
        """Validation error from ERP stderr is reported without blaming permissions."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "erp_entries.csv"
            fake_proc = MagicMock()
            fake_proc.poll.return_value = None
            fake_proc.communicate.return_value = (
                "",
                "[ERP_VALIDATION_ERROR] Report Date must be in YYYY-MM-DD format.\n",
            )

            with (
                patch("modules.desktop_automation.launch_erp_app", return_value=fake_proc),
                patch("modules.desktop_automation.time.sleep"),
                patch("modules.desktop_automation.pyautogui"),
            ):
                with self.assertRaises(ERPSubmissionError) as ctx:
                    automate_erp_entry(
                        summary={
                            "report_date": "2026-12-02",
                            "total_products_sold": 20,
                            "total_quantity": 704,
                            "total_revenue": 4141900.0,
                        },
                        entries_path=csv_path,
                        verify_timeout=0.05,
                    )
            self.assertIn("ERP form validation failed", str(ctx.exception))
            self.assertIn("YYYY-MM-DD", str(ctx.exception))
            self.assertNotIn("Accessibility", str(ctx.exception))


class TestRetryAndScreenshotHandling(unittest.TestCase):
    """Mocked tests for screenshot capture, 1-time retry, cleanup, and duplicates."""

    _SAMPLE_SUMMARY = {
        "report_date": "2026-12-02",
        "branch_name": "Consolidated",
        "total_products_sold": 20,
        "total_quantity": 704,
        "total_revenue": 4141900.0,
    }

    def test_capture_error_screenshot_handles_permission_error_gracefully(self) -> None:
        """Screenshot failure (e.g. Screen Recording denied) returns None without raising."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            shot_path = Path(tmp_dir) / "error_screen.png"
            with patch(
                "modules.desktop_automation.pyautogui.screenshot",
                side_effect=PermissionError("Screen Recording denied"),
            ):
                result = capture_error_screenshot(shot_path)
            self.assertIsNone(result)

    def test_retry_succeeds_after_recoverable_failure_and_captures_screenshot(self) -> None:
        """Recoverable failure captures screenshot before retrying once and succeeding."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            csv_path = base / "erp_entries.csv"
            shot_path = base / "error_screen.png"
            call_order: list[str] = []

            def fake_screenshot(path_str: str) -> None:
                call_order.append("screenshot")
                Path(path_str).write_bytes(b"PNG")

            success_result = {
                "status": "submitted",
                "record": {"Report_Date": "2026-12-02", "Branch_Name": "Consolidated"},
                "csv_path": str(csv_path),
            }

            def fake_automate(**_kwargs: object) -> dict[str, object]:
                if call_order.count("attempt") == 0:
                    call_order.append("attempt")
                    raise ERPSubmissionError("transient timeout", recoverable=True)
                call_order.append("attempt")
                return success_result

            with (
                patch("modules.desktop_automation.automate_erp_entry", side_effect=fake_automate),
                patch("modules.desktop_automation.pyautogui.screenshot", side_effect=fake_screenshot),
                patch("modules.desktop_automation.time.sleep"),
            ):
                result = automate_erp_entry_with_retry(
                    summary=self._SAMPLE_SUMMARY,
                    entries_path=csv_path,
                    screenshot_path=shot_path,
                    retry_delay=0.0,
                )

            self.assertEqual(call_order, ["attempt", "screenshot", "attempt"])
            self.assertEqual(result["status"], "submitted")
            self.assertEqual(result["attempts"], 2)
            self.assertTrue(result["retried"])
            self.assertEqual(result["initial_error"], "transient timeout")
            self.assertEqual(result["screenshot_path"], str(shot_path))
            self.assertTrue(shot_path.exists())

    def test_retry_exhaustion_raises_with_both_errors(self) -> None:
        """After 1 failed retry, raises ERPSubmissionError with initial and retry details."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            csv_path = base / "erp_entries.csv"
            shot_path = base / "error_screen.png"

            with (
                patch(
                    "modules.desktop_automation.automate_erp_entry",
                    side_effect=[
                        ERPSubmissionError("first failure", recoverable=True),
                        ERPSubmissionError("second failure", recoverable=True),
                    ],
                ) as mock_run,
                patch("modules.desktop_automation.pyautogui.screenshot"),
                patch("modules.desktop_automation.time.sleep"),
            ):
                with self.assertRaises(ERPSubmissionError) as ctx:
                    automate_erp_entry_with_retry(
                        summary=self._SAMPLE_SUMMARY,
                        entries_path=csv_path,
                        screenshot_path=shot_path,
                        retry_delay=0.0,
                    )

            self.assertEqual(mock_run.call_count, 2)
            msg = str(ctx.exception)
            self.assertIn("first failure", msg)
            self.assertIn("second failure", msg)
            self.assertIn(str(shot_path), msg)

    def test_non_recoverable_error_does_not_retry_or_screenshot(self) -> None:
        """Validation or permission errors fail immediately without retry."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            csv_path = base / "erp_entries.csv"
            shot_path = base / "error_screen.png"

            with (
                patch(
                    "modules.desktop_automation.automate_erp_entry",
                    side_effect=ERPSubmissionError("validation error", recoverable=False),
                ) as mock_run,
                patch("modules.desktop_automation.pyautogui.screenshot") as mock_shot,
            ):
                with self.assertRaises(ERPSubmissionError):
                    automate_erp_entry_with_retry(
                        summary=self._SAMPLE_SUMMARY,
                        entries_path=csv_path,
                        screenshot_path=shot_path,
                        retry_delay=0.0,
                    )

            self.assertEqual(mock_run.call_count, 1)
            mock_shot.assert_not_called()

    def test_duplicate_prevention_before_initial_attempt_and_before_retry(self) -> None:
        """Already-persisted records are never submitted twice."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            csv_path = base / "erp_entries.csv"
            shot_path = base / "error_screen.png"

            cleaned, errors = validate_erp_entry(
                "2026-12-02", "Consolidated", 20, 704, 4141900.0
            )
            assert not errors and cleaned is not None
            save_erp_entry(cleaned, output_path=csv_path)

            with patch("modules.desktop_automation.automate_erp_entry") as mock_run:
                result = automate_erp_entry_with_retry(
                    summary=self._SAMPLE_SUMMARY,
                    entries_path=csv_path,
                    screenshot_path=shot_path,
                )

            mock_run.assert_not_called()
            self.assertEqual(result["status"], "skipped_duplicate")
            self.assertEqual(result["attempts"], 0)
            self.assertFalse(result["retried"])

            # Also verify duplicate check before attempt 2 when attempt 1 persisted the row
            csv_path_2 = base / "erp_entries_2.csv"

            def persist_then_timeout(**_kwargs: object) -> dict[str, object]:
                save_erp_entry(cleaned, output_path=csv_path_2)
                raise ERPSubmissionError("late write timeout", recoverable=True)

            with (
                patch(
                    "modules.desktop_automation.automate_erp_entry",
                    side_effect=persist_then_timeout,
                ) as mock_run_2,
                patch("modules.desktop_automation.pyautogui.screenshot"),
            ):
                result_2 = automate_erp_entry_with_retry(
                    summary=self._SAMPLE_SUMMARY,
                    entries_path=csv_path_2,
                    screenshot_path=shot_path,
                    retry_delay=0.0,
                )

            self.assertEqual(mock_run_2.call_count, 1)
            self.assertEqual(result_2["status"], "submitted")
            self.assertEqual(result_2["attempts"], 1)
            self.assertFalse(result_2["retried"])

    def test_process_cleanup_on_failsafe_exception(self) -> None:
        """ERP child process is terminated even when PyAutoGUI FailSafe triggers."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "erp_entries.csv"
            fake_proc = MagicMock()
            fake_proc.poll.return_value = None

            from pyautogui import FailSafeException

            with (
                patch("modules.desktop_automation.launch_erp_app", return_value=fake_proc),
                patch("modules.desktop_automation.terminate_process") as mock_terminate,
                patch("modules.desktop_automation.time.sleep"),
                patch("modules.desktop_automation.pyautogui.hotkey", side_effect=FailSafeException()),
            ):
                with self.assertRaises(ERPSubmissionError) as ctx:
                    automate_erp_entry(
                        summary=self._SAMPLE_SUMMARY,
                        entries_path=csv_path,
                    )

            self.assertFalse(ctx.exception.recoverable)
            mock_terminate.assert_called_once_with(fake_proc)


if __name__ == "__main__":
    unittest.main()
