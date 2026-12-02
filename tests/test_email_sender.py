"""Mocked unit tests for SMTP email construction, attachment, and error handling."""

from __future__ import annotations

import smtplib
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from modules.email_sender import (
    EMAIL_SUBJECT,
    build_report_email,
    send_report_email,
)


class TestEmailSender(unittest.TestCase):
    """Tests for Daily Consolidated Sales Report email notifications (all mocked)."""

    _SUMMARY = {
        "final_status": "SUCCESS",
        "files_processed": 4,
        "valid_rows": 20,
        "invalid_rows": 0,
        "total_quantity": 704,
        "total_revenue": 4141900.00,
        "erp_submission_status": "Submitted",
    }

    _ENV = {
        "SMTP_HOST": "smtp.example.com",
        "SMTP_PORT": "587",
        "SMTP_USER": "automation@example.com",
        "SMTP_PASSWORD": "super-secret-app-password",
        "EMAIL_FROM": "reports@example.com",
        "EMAIL_TO": "ops@example.com, manager@example.com",
    }

    def test_build_report_email_includes_required_fields_and_attachment(self) -> None:
        """Email contains subject, summary metrics, and attached Excel workbook."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            xlsx_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            xlsx_path.write_bytes(b"PK\x03\x04mock-xlsx-bytes")

            msg = build_report_email(
                summary_data=self._SUMMARY,
                sender="reports@example.com",
                recipients=("ops@example.com",),
                attachment_path=xlsx_path,
            )

            self.assertEqual(msg["Subject"], EMAIL_SUBJECT)
            self.assertEqual(msg["From"], "reports@example.com")
            self.assertEqual(msg["To"], "ops@example.com")

            body = msg.get_body(preferencelist=("plain",)).get_content()
            self.assertIn("SUCCESS", body)
            self.assertIn("704", body)
            self.assertIn("4,141,900.00", body)
            self.assertIn("4", body)
            self.assertIn("20", body)
            self.assertIn("Submitted", body)

            attachments = list(msg.iter_attachments())
            self.assertEqual(len(attachments), 1)
            self.assertEqual(attachments[0].get_filename(), "Daily_Consolidated_Report.xlsx")
            self.assertEqual(attachments[0].get_payload(decode=True), b"PK\x03\x04mock-xlsx-bytes")

    def test_send_report_email_smtp_starttls_and_auth_mocked(self) -> None:
        """Mocked SMTP STARTTLS connects, logs in, and sends the message."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            xlsx_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            xlsx_path.write_bytes(b"PK\x03\x04mock-xlsx")

            mock_server = MagicMock()
            mock_smtp_cls = MagicMock()
            mock_smtp_cls.return_value.__enter__.return_value = mock_server

            with patch("modules.email_sender.smtplib.SMTP", mock_smtp_cls):
                result = send_report_email(
                    summary_data=self._SUMMARY,
                    attachment_path=xlsx_path,
                    env=self._ENV,
                )

            self.assertTrue(result["sent"])
            self.assertEqual(result["status"], "sent")
            self.assertEqual(
                result["recipients"], ["ops@example.com", "manager@example.com"]
            )
            mock_smtp_cls.assert_called_once_with("smtp.example.com", 587, timeout=15)
            mock_server.starttls.assert_called_once()
            mock_server.login.assert_called_once_with(
                "automation@example.com", "super-secret-app-password"
            )
            mock_server.send_message.assert_called_once()

    def test_send_report_email_missing_env_credentials_handled_gracefully(self) -> None:
        """Missing SMTP env variables return configuration_error without raising."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            xlsx_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            xlsx_path.write_bytes(b"PK\x03\x04")

            result = send_report_email(
                summary_data=self._SUMMARY,
                attachment_path=xlsx_path,
                env={},
            )

            self.assertFalse(result["sent"])
            self.assertEqual(result["status"], "configuration_error")
            self.assertIn("SMTP_HOST", result["error"])

    def test_send_report_email_missing_attachment_handled_gracefully(self) -> None:
        """Missing Excel attachment returns configuration_error without connecting."""
        missing_path = Path("/nonexistent/Daily_Consolidated_Report.xlsx")
        with patch("modules.email_sender.smtplib.SMTP") as mock_smtp:
            result = send_report_email(
                summary_data=self._SUMMARY,
                attachment_path=missing_path,
                env=self._ENV,
            )

        self.assertFalse(result["sent"])
        self.assertEqual(result["status"], "configuration_error")
        mock_smtp.assert_not_called()

    def test_send_report_email_auth_failure_does_not_leak_password(self) -> None:
        """SMTPAuthenticationError returns auth_failed and never exposes password."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            xlsx_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            xlsx_path.write_bytes(b"PK\x03\x04")

            mock_server = MagicMock()
            mock_server.login.side_effect = smtplib.SMTPAuthenticationError(535, b"Bad auth")
            mock_smtp_cls = MagicMock()
            mock_smtp_cls.return_value.__enter__.return_value = mock_server

            with (
                patch("modules.email_sender.smtplib.SMTP", mock_smtp_cls),
                self.assertLogs("modules.email_sender", level="ERROR") as log_ctx,
            ):
                result = send_report_email(
                    summary_data=self._SUMMARY,
                    attachment_path=xlsx_path,
                    env=self._ENV,
                )

            self.assertFalse(result["sent"])
            self.assertEqual(result["status"], "auth_failed")
            self.assertNotIn("super-secret-app-password", str(result))
            self.assertNotIn("super-secret-app-password", "\n".join(log_ctx.output))

    def test_send_report_email_connection_failure_handled_gracefully(self) -> None:
        """Network/connection errors return connection_failed without crashing."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            xlsx_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            xlsx_path.write_bytes(b"PK\x03\x04")

            with patch(
                "modules.email_sender.smtplib.SMTP",
                side_effect=OSError("Connection refused"),
            ):
                result = send_report_email(
                    summary_data=self._SUMMARY,
                    attachment_path=xlsx_path,
                    env=self._ENV,
                )

            self.assertFalse(result["sent"])
            self.assertEqual(result["status"], "connection_failed")
            self.assertIn("Connection refused", result["error"])


if __name__ == "__main__":
    unittest.main()
