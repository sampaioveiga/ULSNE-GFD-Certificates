"""Configura logging para ficheiro rotativo por execução e para a consola."""
from __future__ import annotations

import logging
import sys
from datetime import datetime
from pathlib import Path


def setup_logger(output_dir: Path, prefix: str = "run") -> logging.Logger:
    """Create a logger that writes to Output/_log/{prefix}-YYYYMMDD-HHMMSS.log and stderr."""
    log_dir = output_dir / "_log"
    log_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    log_file = log_dir / f"{prefix}-{timestamp}.log"

    logger = logging.getLogger("gfd_certificados")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()

    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(
        logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    )

    console_handler = logging.StreamHandler(sys.stderr)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(logging.Formatter("[%(levelname)s] %(message)s"))

    logger.addHandler(file_handler)
    logger.addHandler(console_handler)

    logger.info("Log iniciado: %s", log_file)
    return logger


def get_logger() -> logging.Logger:
    """Return the already-configured application logger."""
    return logging.getLogger("gfd_certificados")
