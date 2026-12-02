"""Desktop application launching and PyAutoGUI automation for the ERP GUI."""

from __future__ import annotations

import csv
import ctypes
import logging
import subprocess
import sys
import time
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Mapping

import pyautogui
from pyautogui import FailSafeException

from config import (
    ERP_APP_SCRIPT,
    ERP_ENTRIES_FILE,
    ERP_LAUNCH_TIMEOUT_SECONDS,
    ERROR_SCREENSHOT_FILE,
)

logger = logging.getLogger(__name__)


class ERPAutomationError(RuntimeError):
    """Base error for desktop ERP automation with recoverability metadata."""

    def __init__(self, message: str, *, recoverable: bool = False) -> None:
        super().__init__(message)
        self.recoverable = recoverable


class ApplicationLaunchError(ERPAutomationError):
    """Raised when the desktop ERP application fails to launch or exits early."""


class ERPSubmissionError(ERPAutomationError):
    """Raised when automated ERP entry or submission verification fails."""


def launch_erp_app(
    app_path: Path = ERP_APP_SCRIPT,
    python_executable: str | Path = sys.executable,
    startup_timeout: float = ERP_LAUNCH_TIMEOUT_SECONDS,
    poll_interval: float = 0.1,
) -> subprocess.Popen[str]:
    """Launch the Tkinter ERP application via subprocess.Popen.

    Monitors the child process for `startup_timeout` seconds to detect
    unexpected early exits and surfaces clear diagnostic errors.
    """
    if startup_timeout < 0:
        raise ValueError("startup_timeout must be non-negative.")

    if not app_path.exists() or not app_path.is_file():
        raise ApplicationLaunchError(
            f"ERP application script not found: {app_path}",
            recoverable=False,
        )

    command = [str(python_executable), str(app_path)]
    logger.info("Launching ERP application: %s", " ".join(command))

    try:
        process: subprocess.Popen[str] = subprocess.Popen(
            command,
            cwd=str(app_path.parent),
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
    except OSError as exc:
        raise ApplicationLaunchError(
            f"Failed to start ERP process '{app_path}': {exc}"
        ) from exc

    deadline = time.monotonic() + startup_timeout
    while True:
        return_code = process.poll()
        if return_code is not None:
            stdout_text, stderr_text = process.communicate(timeout=1)
            details = (stderr_text or stdout_text or "").strip()
            message = (
                f"ERP application exited unexpectedly during startup "
                f"(exit code {return_code})."
            )
            if details:
                message = f"{message} Details: {details}"
            raise ApplicationLaunchError(message, recoverable=True)

        remaining = deadline - time.monotonic()
        if remaining <= 0:
            break
        time.sleep(min(poll_interval, remaining))

    logger.info("ERP application started successfully (PID %d).", process.pid)
    return process


def terminate_process(process: subprocess.Popen[Any], timeout: float = 3.0) -> None:
    """Gracefully terminate a running child process, forcing kill on timeout."""
    try:
        if process.poll() is None:
            process.terminate()
            try:
                process.wait(timeout=timeout)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait(timeout=timeout)
    finally:
        for stream in (process.stdout, process.stderr, process.stdin):
            if stream is not None:
                stream.close()


def _read_csv_rows(csv_path: Path) -> list[dict[str, str]]:
    """Read all rows from an ERP CSV file, returning an empty list if absent."""
    if not csv_path.exists() or not csv_path.is_file():
        return []
    with csv_path.open("r", encoding="utf-8", newline="") as handle:
        return list(csv.DictReader(handle))


def _format_quantity(value: Any) -> str:
    """Format whole or fractional quantity cleanly without truncation."""
    try:
        dec = Decimal(str(value))
    except InvalidOperation as exc:
        raise ValueError(f"Invalid total_quantity value: {value!r}") from exc
    if not dec.is_finite() or dec < 0:
        raise ValueError(f"total_quantity must be finite and non-negative: {value!r}")
    if dec == dec.to_integral_value():
        return str(int(dec))
    return format(dec, "f").rstrip("0").rstrip(".")


def _normalize_summary(summary: Mapping[str, Any]) -> dict[str, str]:
    """Normalize summary keys into exact string payloads for ERP form entry."""
    required_keys = (
        "report_date",
        "total_products_sold",
        "total_quantity",
        "total_revenue",
    )
    missing = [key for key in required_keys if key not in summary]
    if missing:
        raise ValueError(f"Summary missing required keys: {', '.join(missing)}")

    try:
        rev_dec = Decimal(str(summary["total_revenue"])).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )
    except InvalidOperation as exc:
        raise ValueError(f"Invalid total_revenue value: {summary['total_revenue']!r}") from exc

    return {
        "Report_Date": str(summary["report_date"]).strip(),
        "Branch_Name": str(summary.get("branch_name", "Consolidated")).strip() or "Consolidated",
        "Total_Products_Sold": str(int(summary["total_products_sold"])),
        "Total_Quantity": _format_quantity(summary["total_quantity"]),
        "Total_Revenue": f"{rev_dec:.2f}",
    }


def _row_matches_payload(row: Mapping[str, str], payload: Mapping[str, str]) -> bool:
    """Return True if a persisted CSV row matches the submitted ERP payload."""
    return all(row.get(key) == value for key, value in payload.items())


def _find_matching_entry(
    csv_path: Path, payload: Mapping[str, str]
) -> dict[str, str] | None:
    """Return the matching persisted CSV row if already present, else None."""
    for row in reversed(_read_csv_rows(csv_path)):
        if _row_matches_payload(row, payload):
            return row
    return None


def capture_error_screenshot(
    output_path: Path = ERROR_SCREENSHOT_FILE,
) -> Path | None:
    """Capture a desktop screenshot on failure, handling macOS permission limits."""
    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        pyautogui.screenshot(str(output_path))
        logger.info("Captured failure screenshot at %s", output_path)
        return output_path
    except Exception as exc:
        hint = ""
        if sys.platform == "darwin":
            hint = " (Ensure macOS Screen Recording permission is granted if needed.)"
        logger.warning(
            "Could not capture failure screenshot at '%s': %s%s",
            output_path,
            exc,
            hint,
        )
        return None


def _clear_focused_field() -> None:
    """Select all text in the focused field and clear it cross-platform."""
    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("backspace")


def _is_macos_accessibility_trusted() -> bool | None:
    """Return AXIsProcessTrusted() on macOS, or None on other platforms."""
    if sys.platform != "darwin":
        return None
    try:
        app_services = ctypes.cdll.LoadLibrary(
            "/System/Library/Frameworks/ApplicationServices.framework/ApplicationServices"
        )
        app_services.AXIsProcessTrusted.restype = ctypes.c_bool
        return bool(app_services.AXIsProcessTrusted())
    except OSError:
        return None


def _extract_validation_error(stderr_text: str) -> str | None:
    """Extract ERP form validation error message from child stderr if present."""
    marker = "[ERP_VALIDATION_ERROR]"
    for line in stderr_text.splitlines():
        if marker in line:
            return line.split(marker, 1)[1].strip()
    return None


def _stop_and_read_stderr(process: subprocess.Popen[Any], timeout: float = 3.0) -> str:
    """Terminate a child process and return any captured stderr text."""
    stderr_text = ""
    try:
        if process.poll() is None:
            process.terminate()
        try:
            _, stderr_out = process.communicate(timeout=timeout)
            if isinstance(stderr_out, str):
                stderr_text = stderr_out
        except subprocess.TimeoutExpired:
            process.kill()
            _, stderr_out = process.communicate(timeout=timeout)
            if isinstance(stderr_out, str):
                stderr_text = stderr_out
        except (OSError, ValueError):
            pass
    finally:
        for stream in (process.stdout, process.stderr, process.stdin):
            if stream is not None and not getattr(stream, "closed", True):
                stream.close()
    return stderr_text


def automate_erp_entry(
    summary: Mapping[str, Any],
    app_path: Path = ERP_APP_SCRIPT,
    entries_path: Path = ERP_ENTRIES_FILE,
    startup_timeout: float = ERP_LAUNCH_TIMEOUT_SECONDS,
    verify_timeout: float = 3.0,
) -> dict[str, Any]:
    """Launch the ERP app and enter the consolidated summary via PyAutoGUI.

    Preserves PyAutoGUI's fail-safe and verifies persistence in `entries_path`.
    """
    payload = _normalize_summary(summary)
    existing_count = len(_read_csv_rows(entries_path))

    # Preserve fail-safe and configure predictable pacing
    pyautogui.FAILSAFE = True
    pyautogui.PAUSE = 0.5

    process = launch_erp_app(
        app_path=app_path,
        startup_timeout=startup_timeout,
    )
    terminated = False
    try:
        # Allow Tkinter window focus to settle before typing
        time.sleep(0.5)

        if process.poll() is not None:
            raise ERPSubmissionError(
                f"ERP application closed before data entry (exit code {process.returncode})."
            )

        field_sequence = (
            payload["Report_Date"],
            payload["Branch_Name"],
            payload["Total_Products_Sold"],
            payload["Total_Quantity"],
            payload["Total_Revenue"],
        )
        for index, value in enumerate(field_sequence):
            _clear_focused_field()
            pyautogui.write(value, interval=0.02)
            if index < len(field_sequence) - 1:
                pyautogui.press("tab")

        pyautogui.press("return")

        deadline = time.monotonic() + verify_timeout
        while time.monotonic() <= deadline:
            rows = _read_csv_rows(entries_path)
            if len(rows) > existing_count:
                new_rows = rows[existing_count:]
                for row in reversed(new_rows):
                    if _row_matches_payload(row, payload):
                        logger.info(
                            "Verified ERP submission in %s for %s (%s).",
                            entries_path,
                            payload["Branch_Name"],
                            payload["Report_Date"],
                        )
                        return {
                            "status": "submitted",
                            "record": row,
                            "csv_path": str(entries_path),
                        }
            time.sleep(0.2)

        stderr_text = _stop_and_read_stderr(process)
        terminated = True
        validation_error = _extract_validation_error(stderr_text)
        if validation_error:
            raise ERPSubmissionError(
                f"ERP form validation failed: {validation_error}",
                recoverable=False,
            )

        if _is_macos_accessibility_trusted() is False:
            raise ERPSubmissionError(
                "ERP submission failed: macOS Accessibility permission is not granted "
                "(AXIsProcessTrusted() is False).",
                recoverable=False,
            )

        raise ERPSubmissionError(
            f"ERP submission could not be verified in '{entries_path}' "
            f"within {verify_timeout:.1f}s.",
            recoverable=True,
        )
    except FailSafeException as exc:
        raise ERPSubmissionError(
            "PyAutoGUI fail-safe triggered (mouse moved to screen corner).",
            recoverable=False,
        ) from exc
    finally:
        if not terminated:
            terminate_process(process)


def automate_erp_entry_with_retry(
    summary: Mapping[str, Any],
    app_path: Path = ERP_APP_SCRIPT,
    entries_path: Path = ERP_ENTRIES_FILE,
    screenshot_path: Path = ERROR_SCREENSHOT_FILE,
    startup_timeout: float = ERP_LAUNCH_TIMEOUT_SECONDS,
    verify_timeout: float = 3.0,
    retry_delay: float = 1.0,
) -> dict[str, Any]:
    """Run ERP desktop automation with duplicate prevention, screenshot, and 1 retry."""
    payload = _normalize_summary(summary)

    existing = _find_matching_entry(entries_path, payload)
    if existing is not None:
        logger.info(
            "Skipping ERP submission: matching entry already exists in %s for %s (%s).",
            entries_path,
            payload["Branch_Name"],
            payload["Report_Date"],
        )
        return {
            "status": "skipped_duplicate",
            "record": existing,
            "csv_path": str(entries_path),
            "attempts": 0,
            "retried": False,
            "initial_error": None,
            "screenshot_path": None,
        }

    try:
        result = automate_erp_entry(
            summary=summary,
            app_path=app_path,
            entries_path=entries_path,
            startup_timeout=startup_timeout,
            verify_timeout=verify_timeout,
        )
        return {
            **result,
            "attempts": 1,
            "retried": False,
            "initial_error": None,
            "screenshot_path": None,
        }
    except ERPAutomationError as exc:
        if not exc.recoverable:
            logger.error("Non-recoverable ERP automation error: %s", exc)
            raise
        initial_error = str(exc)
        logger.warning("Recoverable ERP automation failure on attempt 1: %s", initial_error)
    except OSError as exc:
        initial_error = str(exc)
        logger.warning("Recoverable OS error on attempt 1: %s", initial_error)

    captured_path = capture_error_screenshot(screenshot_path)

    existing_after_failure = _find_matching_entry(entries_path, payload)
    if existing_after_failure is not None:
        logger.info(
            "Record was persisted despite attempt 1 error; skipping retry to avoid duplicate."
        )
        return {
            "status": "submitted",
            "record": existing_after_failure,
            "csv_path": str(entries_path),
            "attempts": 1,
            "retried": False,
            "initial_error": initial_error,
            "screenshot_path": str(captured_path) if captured_path else None,
        }

    if retry_delay > 0:
        time.sleep(retry_delay)

    logger.info("Retrying ERP automation (attempt 2 of 2)...")
    try:
        retry_result = automate_erp_entry(
            summary=summary,
            app_path=app_path,
            entries_path=entries_path,
            startup_timeout=startup_timeout,
            verify_timeout=verify_timeout,
        )
        logger.info("ERP automation succeeded on retry.")
        return {
            **retry_result,
            "attempts": 2,
            "retried": True,
            "initial_error": initial_error,
            "screenshot_path": str(captured_path) if captured_path else None,
        }
    except Exception as retry_exc:
        logger.error(
            "ERP automation retry failed. Initial error: %s | Retry error: %s | Screenshot: %s",
            initial_error,
            retry_exc,
            captured_path,
        )
        raise ERPSubmissionError(
            f"ERP automation failed after 1 retry. "
            f"Initial error: {initial_error} | Retry error: {retry_exc} | "
            f"Screenshot: {captured_path or 'unavailable'}",
            recoverable=False,
        ) from retry_exc
