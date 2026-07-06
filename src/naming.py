"""Sanitiza nomes de ficheiro, preservando acentuação portuguesa."""
from __future__ import annotations

import re
import unicodedata


_INVALID_CHARS = re.compile(r'[/\\:*?"<>|]')
_MULTI_SPACE = re.compile(r" {2,}")


def sanitize_filename(name: str) -> str:
    """Return a filesystem-safe version of *name* (NFC, no invalid chars, collapsed spaces)."""
    name = unicodedata.normalize("NFC", name)
    name = _INVALID_CHARS.sub("", name)
    name = _MULTI_SPACE.sub(" ", name)
    return name.strip()


def make_pdf_filename(template_path_stem: str, participant_name: str) -> str:
    """Build the output PDF filename per the project convention.

    Format: ``{template_stem} - {participant_name}.pdf``
    """
    safe_name = sanitize_filename(participant_name)
    safe_stem = sanitize_filename(template_path_stem)
    return f"{safe_stem} - {safe_name}.pdf"
