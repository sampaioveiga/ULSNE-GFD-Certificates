"""Carrega e valida config.ini; expõe um único objeto de configuração."""
from __future__ import annotations

import configparser
from pathlib import Path
from dataclasses import dataclass, field


@dataclass
class SmtpConfig:
    host: str
    port: int
    security: str  # none | starttls | ssl
    username: str
    timeout_seconds: int


@dataclass
class EmailConfig:
    from_addr: str
    reply_to: str
    subject: str
    body_file: str


@dataclass
class RunConfig:
    send_delay_ms: int
    continue_on_error: bool


@dataclass
class AppConfig:
    smtp: SmtpConfig
    email: EmailConfig
    run: RunConfig
    config_dir: Path  # directory containing config.ini, for resolving relative paths


_DEFAULTS: dict[str, dict[str, str]] = {
    "smtp": {
        "host": "smtp.office365.com",
        "port": "587",
        "security": "starttls",
        "username": "",
        "timeout_seconds": "30",
    },
    "email": {
        "from": "",
        "reply_to": "",
        "subject": "Certificado de Participação",
        "body_file": "email_body.txt",
    },
    "run": {
        "send_delay_ms": "500",
        "continue_on_error": "true",
    },
}


def load_config(config_path: Path) -> AppConfig:
    """Load config.ini from *config_path*; missing keys fall back to defaults."""
    parser = configparser.ConfigParser()
    # inject defaults so missing sections/keys don't raise
    for section, values in _DEFAULTS.items():
        parser[section] = values

    if config_path.exists():
        parser.read(config_path, encoding="utf-8")

    security = parser.get("smtp", "security", fallback="starttls").strip().lower()
    if security not in ("none", "starttls", "ssl"):
        security = "starttls"

    smtp = SmtpConfig(
        host=parser.get("smtp", "host").strip(),
        port=parser.getint("smtp", "port"),
        security=security,
        username=parser.get("smtp", "username").strip(),
        timeout_seconds=parser.getint("smtp", "timeout_seconds"),
    )

    from_addr = parser.get("email", "from", fallback="").strip()
    if not from_addr:
        from_addr = smtp.username

    email_cfg = EmailConfig(
        from_addr=from_addr,
        reply_to=parser.get("email", "reply_to", fallback="").strip(),
        subject=parser.get("email", "subject").strip(),
        body_file=parser.get("email", "body_file").strip(),
    )

    run = RunConfig(
        send_delay_ms=max(0, min(10000, parser.getint("run", "send_delay_ms"))),
        continue_on_error=parser.getboolean("run", "continue_on_error"),
    )

    return AppConfig(smtp=smtp, email=email_cfg, run=run, config_dir=config_path.parent)


def resolve_body_file(cfg: AppConfig) -> Path:
    """Return absolute Path to email_body.txt, resolved relative to config_dir."""
    p = Path(cfg.email.body_file)
    if not p.is_absolute():
        p = cfg.config_dir / p
    return p
