"""Email notification module for sending the Daily Consolidated Sales Report."""

from __future__ import annotations

import logging
import os
import smtplib
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Mapping

from config import MASTER_REPORT_FILE

logger = logging.getLogger(__name__)

EMAIL_SUBJECT = "Daily Consolidated Sales Report"
_XLSX_MIME_SUBTYPE = "vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@dataclass(frozen=True)
class SMTPConfig:
    """Runtime SMTP configuration loaded strictly from environment variables."""

    host: str
    port: int
    username: str
    password: str
    sender: str
    recipients: tuple[str, ...]
    use_ssl: bool = False


def load_smtp_config(env: Mapping[str, str] | None = None) -> SMTPConfig:
    """Load SMTP settings from environment variables without hardcoded secrets."""
    source = os.environ if env is None else env

    host = source.get("SMTP_HOST", "").strip()
    port_raw = source.get("SMTP_PORT", "587").strip()
    username = source.get("SMTP_USER", "").strip()
    password = source.get("SMTP_PASSWORD", "")
    sender = source.get("EMAIL_FROM", "").strip() or username
    recipients_raw = source.get("EMAIL_TO", "").strip()
    use_ssl = source.get("SMTP_USE_SSL", "").strip().lower() in {"1", "true", "yes"}

    missing: list[str] = []
    if not host:
        missing.append("SMTP_HOST")
    if not username:
        missing.append("SMTP_USER")
    if not password:
        missing.append("SMTP_PASSWORD")
    if not recipients_raw:
        missing.append("EMAIL_TO")

    if missing:
        raise ValueError(
            f"Missing required SMTP environment variables: {', '.join(missing)}"
        )

    try:
        port = int(port_raw)
    except ValueError as exc:
        raise ValueError(f"Invalid SMTP_PORT value: '{port_raw}'") from exc

    recipients = tuple(
        addr.strip() for addr in recipients_raw.split(",") if addr.strip()
    )
    if not recipients:
        raise ValueError("EMAIL_TO must contain at least one recipient address.")

    if port == 465:
        use_ssl = True

    return SMTPConfig(
        host=host,
        port=port,
        username=username,
        password=password,
        sender=sender,
        recipients=recipients,
        use_ssl=use_ssl,
    )


def build_report_email(
    summary_data: Mapping[str, Any],
    sender: str,
    recipients: tuple[str, ...],
    attachment_path: Path = MASTER_REPORT_FILE,
) -> EmailMessage:
    """Construct the Daily Consolidated Sales Report email with Excel attachment."""
    if not attachment_path.exists() or not attachment_path.is_file():
        raise FileNotFoundError(
            f"Report attachment not found: {attachment_path}"
        )

    total_revenue = float(summary_data.get("total_revenue", 0.0))
    body_lines = [
        "Daily Consolidated Sales Report Summary",
        "-" * 42,
        f"Execution Status     : {summary_data.get('final_status', 'UNKNOWN')}",
        f"Processed Files      : {summary_data.get('files_processed', 0)}",
        f"Valid Rows           : {summary_data.get('valid_rows', 0)}",
        f"Invalid Rows         : {summary_data.get('invalid_rows', 0)}",
        f"Total Quantity       : {summary_data.get('total_quantity', 0)}",
        f"Total Revenue        : {total_revenue:,.2f}",
        f"ERP Automation Status: {summary_data.get('erp_submission_status', 'Not Requested')}",
        "",
        "The consolidated Excel report is attached.",
    ]

    message = EmailMessage()
    message["Subject"] = EMAIL_SUBJECT
    message["From"] = sender
    message["To"] = ", ".join(recipients)
    message.set_content("\n".join(body_lines))

    attachment_bytes = attachment_path.read_bytes()
    message.add_attachment(
        attachment_bytes,
        maintype="application",
        subtype=_XLSX_MIME_SUBTYPE,
        filename=attachment_path.name,
    )
    return message


def send_report_email(
    summary_data: Mapping[str, Any],
    attachment_path: Path = MASTER_REPORT_FILE,
    env: Mapping[str, str] | None = None,
) -> dict[str, Any]:
    """Send the consolidated report email via SMTP, handling errors gracefully."""
    try:
        smtp_cfg = load_smtp_config(env=env)
        message = build_report_email(
            summary_data=summary_data,
            sender=smtp_cfg.sender,
            recipients=smtp_cfg.recipients,
            attachment_path=attachment_path,
        )
    except (ValueError, FileNotFoundError, OSError) as exc:
        logger.error("Email preparation failed: %s", exc)
        return {
            "sent": False,
            "status": "configuration_error",
            "recipients": [],
            "error": str(exc),
        }

    try:
        if smtp_cfg.use_ssl:
            with smtplib.SMTP_SSL(smtp_cfg.host, smtp_cfg.port, timeout=15) as server:
                server.login(smtp_cfg.username, smtp_cfg.password)
                server.send_message(message)
        else:
            with smtplib.SMTP(smtp_cfg.host, smtp_cfg.port, timeout=15) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(smtp_cfg.username, smtp_cfg.password)
                server.send_message(message)

        logger.info(
            "Report email sent to %d recipient(s) via %s:%d.",
            len(smtp_cfg.recipients),
            smtp_cfg.host,
            smtp_cfg.port,
        )
        return {
            "sent": True,
            "status": "sent",
            "recipients": list(smtp_cfg.recipients),
            "error": None,
        }
    except smtplib.SMTPAuthenticationError:
        logger.error(
            "SMTP authentication failed for host %s:%d.",
            smtp_cfg.host,
            smtp_cfg.port,
        )
        return {
            "sent": False,
            "status": "auth_failed",
            "recipients": list(smtp_cfg.recipients),
            "error": "SMTP authentication failed.",
        }
    except (smtplib.SMTPException, OSError) as exc:
        logger.error(
            "SMTP delivery failed via %s:%d: %s",
            smtp_cfg.host,
            smtp_cfg.port,
            exc,
        )
        return {
            "sent": False,
            "status": "connection_failed",
            "recipients": list(smtp_cfg.recipients),
            "error": str(exc),
        }
