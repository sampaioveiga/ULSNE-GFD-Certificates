"""Lê pares (nome, e-mail) de um ficheiro .xlsx; ignora linhas incompletas."""
from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterator

import openpyxl

from .logger import get_logger


_EMAIL_RE = re.compile(r".+@.+\..+")


@dataclass
class Participant:
    name: str
    email: str


def read_participants(xlsx_path: Path) -> list[Participant]:
    """Return all valid participants from *xlsx_path* sheet 'Sheet1'.

    Rows where name or email is blank, or email fails basic shape check, are
    skipped and logged.
    """
    log = get_logger()
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)

    sheet_name = "Sheet1"
    if sheet_name not in wb.sheetnames:
        sheet_name = wb.sheetnames[0]
        log.warning("Sheet 'Sheet1' not found; using '%s'", sheet_name)

    ws = wb[sheet_name]
    participants: list[Participant] = []

    rows = iter(ws.iter_rows(values_only=True))
    # skip header row
    next(rows, None)

    for row_idx, row in enumerate(rows, start=2):
        name = str(row[0]).strip() if row[0] is not None else ""
        email = str(row[1]).strip() if row[1] is not None else ""

        if not name or not email:
            log.warning("Linha %d ignorada (nome ou e-mail em branco): %r", row_idx, row)
            continue

        if not _EMAIL_RE.match(email):
            log.warning(
                "Linha %d ignorada (e-mail com formato inválido): nome=%r email=%r",
                row_idx,
                name,
                email,
            )
            continue

        participants.append(Participant(name=name, email=email))

    wb.close()
    log.info("%d participante(s) carregado(s) de '%s'", len(participants), xlsx_path.name)
    return participants
