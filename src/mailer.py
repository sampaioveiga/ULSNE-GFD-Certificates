"""Envia e-mails com PDF anexo via SMTP; reutiliza uma ligação para o batch."""
from __future__ import annotations

import smtplib
import ssl
import time
from email.message import EmailMessage
from pathlib import Path

from .config import AppConfig
from .logger import get_logger


class Mailer:
    """Wraps an SMTP session reused across the full batch.

    Call preflight_login() once before generating any PDFs to detect bad credentials early.
    """

    def __init__(self, cfg: AppConfig, password: str) -> None:
        self._cfg = cfg
        self._password = password
        self._smtp: smtplib.SMTP | smtplib.SMTP_SSL | None = None
        self._log = get_logger()

    def _connect(self) -> None:
        """Open SMTP connection and authenticate."""
        smtp_cfg = self._cfg.smtp
        security = smtp_cfg.security

        if security == "ssl":
            ctx = ssl.create_default_context()
            self._smtp = smtplib.SMTP_SSL(
                smtp_cfg.host, smtp_cfg.port, timeout=smtp_cfg.timeout_seconds, context=ctx
            )
        else:
            self._smtp = smtplib.SMTP(
                smtp_cfg.host, smtp_cfg.port, timeout=smtp_cfg.timeout_seconds
            )
            if security == "starttls":
                ctx = ssl.create_default_context()
                self._smtp.starttls(context=ctx)

        if smtp_cfg.username:
            self._smtp.login(smtp_cfg.username, self._password)
        self._log.debug("SMTP login OK (%s:%d, %s)", smtp_cfg.host, smtp_cfg.port, security)

    def preflight_login(self) -> None:
        """Connect and login; raises on failure so the batch never starts with bad creds."""
        self._connect()

    def send(
        self,
        to_addr: str,
        participant_name: str,
        pdf_path: Path,
        email_body: str,
    ) -> None:
        """Send one email with the PDF attached; reconnects if the session dropped."""
        cfg = self._cfg

        body = email_body.replace("{nome}", participant_name)

        msg = EmailMessage()
        msg["From"] = cfg.email.from_addr
        msg["To"] = to_addr
        msg["Subject"] = cfg.email.subject
        if cfg.email.reply_to:
            msg["Reply-To"] = cfg.email.reply_to
        msg.set_content(body)

        pdf_bytes = pdf_path.read_bytes()
        msg.add_attachment(
            pdf_bytes,
            maintype="application",
            subtype="pdf",
            filename=pdf_path.name,
        )

        try:
            self._smtp.send_message(msg)
        except smtplib.SMTPServerDisconnected:
            self._log.warning("SMTP connection lost; reconnecting...")
            self._connect()
            self._smtp.send_message(msg)

    def close(self) -> None:
        """Quit SMTP session gracefully."""
        if self._smtp is not None:
            try:
                self._smtp.quit()
            except Exception:
                pass
            self._smtp = None

    def __enter__(self) -> "Mailer":
        return self

    def __exit__(self, *_) -> None:
        self.close()
