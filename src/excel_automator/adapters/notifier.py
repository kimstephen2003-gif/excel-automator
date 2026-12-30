"""Opt-in local SMTP notification sender for excel-automator (Phase 6).

Credentials are read strictly from ``.env`` (see ``.env.example``) and are
never logged or echoed. SMTP is disabled by default via config.
"""

from __future__ import annotations

import os
import smtplib
import ssl
from dataclasses import dataclass
from email.message import EmailMessage
from mimetypes import guess_type
from pathlib import Path

from ..config_models import NotifyConfig

_PROJECT_ROOT = Path(__file__).resolve().parents[3]
_REQUIRED_ENV = ("SMTP_HOST", "SMTP_USERNAME", "SMTP_PASSWORD", "SMTP_FROM")
_TIMEOUT = 15


@dataclass
class NotifyResult:
    sent: bool
    message: str


def _load_dotenv() -> None:
    try:
        from dotenv import load_dotenv
    except ImportError:
        return
    load_dotenv(_PROJECT_ROOT / ".env")


def _safe_error(exc: Exception, password: str) -> str:
    text = str(exc) or type(exc).__name__
    if password:
        text = text.replace(password, "***")
    return text


def send_run_notification(
    notify_config: NotifyConfig,
    *,
    subject: str,
    body: str,
    attachments: list[Path] | None = None,
) -> NotifyResult:
    """Send a best-effort email notification; never raise into the data pipeline."""
    if not notify_config.email_enabled:
        return NotifyResult(False, "Email skipped (email_enabled is False in config).")
    recipients = [str(addr).strip() for addr in notify_config.recipients if str(addr).strip()]
    if not recipients:
        return NotifyResult(False, "Email skipped (no recipients configured).")

    _load_dotenv()
    missing = [name for name in _REQUIRED_ENV if not os.environ.get(name, "").strip()]
    if missing:
        return NotifyResult(
            False, f"Email skipped (missing SMTP env vars: {', '.join(missing)})."
        )

    host = os.environ["SMTP_HOST"].strip()
    username = os.environ["SMTP_USERNAME"].strip()
    password = os.environ["SMTP_PASSWORD"].strip()
    sender = os.environ["SMTP_FROM"].strip()
    try:
        port = int(os.environ.get("SMTP_PORT", "587").strip() or "587")
    except ValueError:
        port = 587
    use_tls = os.environ.get("SMTP_USE_TLS", "true").strip().lower() not in {
        "false",
        "0",
        "no",
        "off",
    }

    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = sender
    message["To"] = ", ".join(recipients)
    message.set_content(body)

    for path in attachments or []:
        attachment = Path(path)
        if not attachment.is_file():
            continue
        content_type, _encoding = guess_type(attachment.name)
        maintype, subtype = (content_type or "application/octet-stream").split("/", 1)
        message.add_attachment(
            attachment.read_bytes(),
            maintype=maintype,
            subtype=subtype,
            filename=attachment.name,
        )

    try:
        if port == 465:
            with smtplib.SMTP_SSL(host, port, timeout=_TIMEOUT) as smtp:
                smtp.login(username, password)
                smtp.send_message(message)
        else:
            with smtplib.SMTP(host, port, timeout=_TIMEOUT) as smtp:
                if use_tls:
                    smtp.starttls(context=ssl.create_default_context())
                smtp.login(username, password)
                smtp.send_message(message)
    except (smtplib.SMTPException, OSError) as exc:
        return NotifyResult(False, f"Email failed: {_safe_error(exc, password)}")
    return NotifyResult(True, f"Email sent to {len(recipients)} recipient(s).")
