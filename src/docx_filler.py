"""Substitui [Nome do Participante] no template .docx preservando a formatação dos runs."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path

import docx
from docx import Document
from docx.oxml.ns import qn


PLACEHOLDER = "[Nome do Participante]"


def _replace_in_paragraphs(paragraphs, name: str) -> None:
    """Replace PLACEHOLDER inside a paragraph collection without splitting runs."""
    for para in paragraphs:
        if PLACEHOLDER in para.text:
            for run in para.runs:
                if PLACEHOLDER in run.text:
                    run.text = run.text.replace(PLACEHOLDER, name)


def fill_template(template_bytes: bytes, participant_name: str) -> bytes:
    """Return a new DOCX (as bytes) with PLACEHOLDER replaced by *participant_name*.

    We re-open from bytes each call so the in-memory template is never mutated.
    """
    doc = Document(BytesIO(template_bytes))

    # Main body paragraphs
    _replace_in_paragraphs(doc.paragraphs, participant_name)

    # Tables (all cells in all tables)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                _replace_in_paragraphs(cell.paragraphs, participant_name)

    # Headers and footers in every section
    for section in doc.sections:
        for hf in (
            section.header,
            section.footer,
            section.even_page_header,
            section.even_page_footer,
            section.first_page_header,
            section.first_page_footer,
        ):
            if hf is not None:
                _replace_in_paragraphs(hf.paragraphs, participant_name)

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


def load_template_bytes(template_path: Path) -> bytes:
    """Read the template file once and return its raw bytes."""
    return template_path.read_bytes()
