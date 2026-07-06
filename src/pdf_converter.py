"""Converte DOCX para PDF via Word COM (uma instância partilhada para o batch)."""
from __future__ import annotations

import os
from pathlib import Path

import pythoncom
import win32com.client


# ExportFormat=17 = wdExportFormatPDF
_WD_EXPORT_PDF = 17
# msoAutomationSecurityForceDisable = 3
_MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


class WordConverter:
    """Manages a single Word.Application COM instance for batch PDF conversion.

    Must be used from the same thread that called pythoncom.CoInitialize().
    Use as a context manager or call open()/close() explicitly.
    """

    def __init__(self) -> None:
        self._word = None

    def open(self) -> None:
        """Launch a hidden Word instance."""
        # DispatchEx creates an isolated instance, not reusing an existing one,
        # so we don't interfere with any Word window already open by the user.
        self._word = win32com.client.DispatchEx("Word.Application")
        self._word.Visible = False
        self._word.DisplayAlerts = False
        self._word.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE

    def close(self) -> None:
        """Quit Word; safe to call even if open() was never called."""
        if self._word is not None:
            try:
                self._word.Quit()
            except Exception:
                pass
            self._word = None

    def __enter__(self) -> "WordConverter":
        self.open()
        return self

    def __exit__(self, *_) -> None:
        self.close()

    def convert(self, docx_path: Path, pdf_path: Path) -> None:
        """Export *docx_path* to *pdf_path* using Word's ExportAsFixedFormat.

        Both paths must be absolute. COM requires backslash paths on Windows.
        """
        if self._word is None:
            raise RuntimeError("WordConverter.open() was not called")

        # COM requires absolute Windows paths with backslashes.
        docx_abs = str(docx_path.resolve()).replace("/", "\\")
        pdf_abs = str(pdf_path.resolve()).replace("/", "\\")

        doc = self._word.Documents.Open(docx_abs, ReadOnly=True)
        try:
            doc.ExportAsFixedFormat(
                OutputFileName=pdf_abs,
                ExportFormat=_WD_EXPORT_PDF,
            )
        finally:
            # SaveChanges=0 = wdDoNotSaveChanges
            doc.Close(SaveChanges=0)


def run_batch_conversion(
    tasks: list[tuple[Path, Path]],
    progress_callback=None,
) -> None:
    """Convert a list of (docx_path, pdf_path) pairs using one Word instance.

    *progress_callback*, if given, is called with (index, total) after each file.
    Must be called from a thread that has called pythoncom.CoInitialize().
    """
    total = len(tasks)
    with WordConverter() as word:
        for idx, (docx_path, pdf_path) in enumerate(tasks, start=1):
            word.convert(docx_path, pdf_path)
            if progress_callback:
                progress_callback(idx, total)
