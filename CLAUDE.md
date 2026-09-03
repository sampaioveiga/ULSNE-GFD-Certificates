# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project overview

GFD-Certificados is a Windows desktop app (Tkinter GUI) that generates PDF participation certificates from a Word template and emails them to a list of participants read from an Excel file. It's distributed as a single `.exe` (PyInstaller) to non-technical end users at ULS Nordeste — end users need no Python installation, only Windows + Microsoft Word.

## Commands

There is no test suite, linter, or task runner configured in this repo (no pytest/tox/pyproject.toml). Development workflow is manual run + build.

**Run from source (Windows, requires Word installed):**
```
py -3 -m venv build_venv
build_venv\Scripts\activate.bat
pip install -r requirements.txt
python run.py
```

**Build the distributable `.exe`:**
```
build.bat
```
This creates/activates `build_venv`, installs `requirements.txt`, and runs PyInstaller (`--onefile --windowed`) per `GFD-Certificados.spec` / the inline PyInstaller args in `build.bat`. Output goes to `dist/GFD-Certificados.exe`. When editing PyInstaller hidden-imports or bundled data, keep `build.bat` and `GFD-Certificados.spec` in sync (`build.bat` currently just re-runs pyinstaller directly rather than via the spec file).

## Architecture

Entry point is `run.py` → `src/__main__.py:main()`, which sets DPI awareness, loads `config.ini` (next to the `.exe` when frozen, next to `src/` in dev — see `_find_config()`), and starts the Tkinter `App` from `src/gui.py`.

All business logic lives in `src/`, each module with a single responsibility:

- **`config.py`** — parses `config.ini` into typed dataclasses (`SmtpConfig`, `EmailConfig`, `RunConfig`, `AppConfig`). Defaults are injected before parsing so missing keys never raise. SMTP password is deliberately never stored in config — it's collected in the GUI at runtime.
- **`excel_reader.py`** — reads `(name, email)` pairs from an `.xlsx` (sheet `Sheet1`, header row skipped). Rows with blank fields or malformed email are skipped and logged, not fatal.
- **`docx_filler.py`** — replaces the literal placeholder `[Nome do Participante]` inside a `.docx` template (body, tables, headers/footers, all section variants) run-by-run to preserve formatting. Operates on in-memory bytes so the loaded template is never mutated; called once per participant.
- **`pdf_converter.py`** — `WordConverter` drives a single hidden Word COM instance (`win32com.client.DispatchEx`) for the whole batch, converting each filled `.docx` to PDF via `ExportAsFixedFormat`. Must run on the thread that called `pythoncom.CoInitialize()`; used as a context manager (`open`/`close` or `with`).
- **`mailer.py`** — `Mailer` holds one SMTP session (SSL/STARTTLS/none per config) reused across the batch, with `preflight_login()` used to validate credentials *before* any PDF work starts, and automatic reconnect-and-retry on `SMTPServerDisconnected`.
- **`naming.py`** — builds the output filename `{template_stem} - {participant_name}.pdf` and sanitizes participant names for the filesystem (NFC normalization, strips `/\:*?"<>|`, collapses spaces) while preserving Portuguese accents.
- **`logger.py`** — one process-wide logger (`gfd_certificados`) writing to both stderr and a per-run file `Output/_log/run-YYYYMMDD-HHMMSS.log`, created via `setup_logger(output_dir)` at the start of each batch.
- **`gui.py`** — the Tkinter `App`. Owns all UI state and orchestrates a batch run in `_run_batch`, invoked on a background worker thread (`_worker_thread`, which does its own `pythoncom.CoInitialize/CoUninitialize`) so the UI stays responsive. Cross-thread communication back to the Tk main loop goes through a `queue.Queue` polled every 100ms (`_poll_queue`) with message types `log`/`progress`/`done`/`error` — **never touch Tk widgets directly from the worker thread; always go through `self._q.put(...)`**.

**Per-batch flow** (`App._run_batch`): resolve output dir (`Output/` normally, `PDF/` in dry-run) relative to the exe/script location → validate template/contacts files exist → read participants → load email body (`email_body.txt`, supports `{nome}` placeholder) → if not dry-run, `Mailer.preflight_login()` fails fast on bad SMTP creds *before* generating any PDFs → open one `WordConverter` for the whole batch → per participant: fill template in memory → write to a temp `.docx` in the output dir → convert to PDF via Word COM → delete the temp `.docx` → email the PDF if not dry-run (with configurable delay between sends) → log OK/failure. On failure, behavior is controlled by `config.ini`'s `run.continue_on_error` (log and continue, or abort the batch).

## Configuration

`config.ini` (git-ignored... actually tracked — see below) is the runtime config; `config.ini.example` documents every key. Sections: `[smtp]` (host/port/security/username/timeout — password is never stored here), `[email]` (from/reply_to/subject/body_file), `[run]` (send_delay_ms 0–10000, continue_on_error). Note `config.ini` currently *is* committed to this repo with a real-looking SMTP username — check before assuming it's safe to commit further edits to it, and never add real credentials/passwords to it.

## Constraints to keep in mind

- Windows-only: relies on `pywin32`/COM automation and requires Microsoft Word to be installed on the machine running it (used purely as a DOCX→PDF converter, no other Office features).
- The `[Nome do Participante]` placeholder must remain a single unsplit run in template `.docx` files for the replacement in `docx_filler.py` to match — if a template is edited in Word and autocorrect/spellcheck splits the placeholder across runs, replacement silently fails for that occurrence.
- The template is loaded once and filled per-participant purely in memory; `pdf_converter.py` still needs a real temp `.docx` on disk per participant because Word COM only opens files, not byte buffers.
