# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project overview

Two Windows desktop apps (Tkinter GUI), sharing the same `src/` package, each distributed as its own standalone `.exe` (PyInstaller) to non-technical end users at ULS Nordeste — no Python installation needed, only Windows (+ Microsoft Word for the first app):

- **GFD-Certificados** (`run.py` → `dist/GFD-Certificados.exe`) — generates PDF participation certificates from a Word template (one per participant, via Word COM automation) and emails them.
- **GFD-Envio-Certificados** (`run_envio.py` → `dist/GFD-Envio-Certificados.exe`) — for when the certificate PDFs already exist (generated elsewhere): bulk-selects PDF files, pairs them **positionally** with rows of an Excel contact list (PDFs sorted alphabetically by filename ↔ rows in sheet order), and emails them. No Word/COM dependency at all.

The two apps are independent entry points that share `config.py`, `excel_reader.py`, `mailer.py`, and `logger.py`, and both read the same `config.ini`/`email_body.txt` from whatever folder the `.exe` is run from. Building or changing one must not alter the other's behavior or its already-built `.exe`.

## Commands

There is no test suite, linter, or task runner configured in this repo (no pytest/tox/pyproject.toml). Development workflow is manual run + build.

**Run from source (Windows):**
```
py -3 -m venv build_venv
build_venv\Scripts\activate.bat
pip install -r requirements.txt
python run.py          # GFD-Certificados (needs Word installed)
python run_envio.py    # GFD-Envio-Certificados (no Word needed)
```

**Build the distributable `.exe`s:**
```
build.bat         # -> dist/GFD-Certificados.exe
build_envio.bat   # -> dist/GFD-Envio-Certificados.exe
```
Both scripts create/activate the same shared `build_venv`, install `requirements.txt`, then run PyInstaller — `build.bat` with inline `--onefile --windowed` args against `run.py` (hidden-imports for `win32com`/`pythoncom`/`pywintypes` + `docx` data files), `build_envio.bat` against `GFD-Envio-Certificados.spec` (no Word/docx hidden-imports needed). When editing PyInstaller hidden-imports or bundled data, keep the `.bat`/`.spec` pair for each app in sync (`build.bat` currently just re-runs pyinstaller directly rather than via `GFD-Certificados.spec`, unlike `build_envio.bat`).

**Known build gotcha (Python 3.14 + Tcl/Tk 9):** if `build_venv`'s Python is 3.14 (bundles Tcl/Tk 9.0 as a `.zip` on Windows) and PyInstaller is `6.21.0` or older, the built `.exe` crashes instantly on launch with `FileNotFoundError: Tcl data directory "...\_MEI.../_tcl_data" not found` — PyInstaller's Tcl/Tk hook can't collect data out of the zipped Tcl 9 layout. Fix: `pip install --upgrade pyinstaller` inside `build_venv` (`>=6.22.2` confirmed working) and rebuild with `--clean`. This affects **both** exes since they share `build_venv`, so if this ever resurfaces, re-check the PyInstaller version before assuming the code broke.

## Architecture

Both apps follow the same shape: a thin root-level `run*.py` inserts `src/` onto `sys.path` and calls into `src/main*.py:main()`, which sets DPI awareness, loads `config.ini` (next to the `.exe` when frozen, next to `src/` in dev — see `_find_config()`), and starts a Tkinter `App`/`EnvioApp`.

- `run.py` → `src/__main__.py` → `src/gui.py` (`App`) — GFD-Certificados.
- `run_envio.py` → `src/main_envio.py` → `src/gui_envio.py` (`EnvioApp`) — GFD-Envio-Certificados.

Shared modules in `src/`, each with a single responsibility:

- **`config.py`** — parses `config.ini` into typed dataclasses (`SmtpConfig`, `EmailConfig`, `RunConfig`, `AppConfig`). Defaults are injected before parsing so missing keys never raise. SMTP password is deliberately never stored in config — it's collected in the GUI at runtime.
- **`excel_reader.py`** — reads `(name, email)` pairs from an `.xlsx` (sheet `Sheet1`, header row skipped). Rows with blank fields or malformed email are skipped and logged, not fatal.
- **`mailer.py`** — `Mailer` holds one SMTP session (SSL/STARTTLS/none per config) reused across the batch, with `preflight_login()` used to validate credentials *before* any work starts, and automatic reconnect-and-retry on `SMTPServerDisconnected`. `send(to_addr, participant_name, pdf_path, body)` attaches whatever `pdf_path` points to under its own filename — used as-is by both apps (generated PDF in `gui.py`, pre-existing PDF in `gui_envio.py`).
- **`logger.py`** — one process-wide logger (`gfd_certificados`) writing to both stderr and a per-run file `Output/_log/{prefix}-YYYYMMDD-HHMMSS.log`, created via `setup_logger(output_dir, prefix="run")`. `gui.py` uses the default `"run"` prefix; `gui_envio.py` passes `prefix="envio"` so both apps' logs coexist in the same `Output/_log` without clobbering each other.

Modules used only by GFD-Certificados (Word/DOCX generation path):

- **`docx_filler.py`** — replaces the literal placeholder `[Nome do Participante]` inside a `.docx` template (body, tables, headers/footers, all section variants) run-by-run to preserve formatting. Operates on in-memory bytes so the loaded template is never mutated; called once per participant.
- **`pdf_converter.py`** — `WordConverter` drives a single hidden Word COM instance (`win32com.client.DispatchEx`) for the whole batch, converting each filled `.docx` to PDF via `ExportAsFixedFormat`. Must run on the thread that called `pythoncom.CoInitialize()`; used as a context manager (`open`/`close` or `with`).
- **`naming.py`** — builds the output filename `{template_stem} - {participant_name}.pdf` and sanitizes participant names for the filesystem (NFC normalization, strips `/\:*?"<>|`, collapses spaces) while preserving Portuguese accents.
- **`gui.py`** — the Tkinter `App`. Owns all UI state and orchestrates a batch run in `_run_batch`, invoked on a background worker thread (`_worker_thread`, which does its own `pythoncom.CoInitialize/CoUninitialize`) so the UI stays responsive. Cross-thread communication back to the Tk main loop goes through a `queue.Queue` polled every 100ms (`_poll_queue`) with message types `log`/`progress`/`done`/`error` — **never touch Tk widgets directly from the worker thread; always go through `self._q.put(...)`**.

**Per-batch flow** (`App._run_batch`): resolve output dir (`Output/` normally, `PDF/` in dry-run) relative to the exe/script location → validate template/contacts files exist → read participants → load email body (`email_body.txt`, supports `{nome}` placeholder) → if not dry-run, `Mailer.preflight_login()` fails fast on bad SMTP creds *before* generating any PDFs → open one `WordConverter` for the whole batch → per participant: fill template in memory → write to a temp `.docx` in the output dir → convert to PDF via Word COM → delete the temp `.docx` → email the PDF if not dry-run (with configurable delay between sends) → log OK/failure. On failure, behavior is controlled by `config.ini`'s `run.continue_on_error` (log and continue, or abort the batch).

**`gui_envio.py`** (`EnvioApp`) — GFD-Envio-Certificados, for PDFs generated outside the app. No Word/COM involved, so pairing/validation happens synchronously on the main thread (cheap I/O) and only the actual send loop runs on a background worker thread with the same queue/message pattern as `gui.py`. Flow in `_on_send`: validate inputs → `read_participants()` → sort the user-selected PDF paths by `Path.name.casefold()` → **hard-block** (no partial/best-effort matching) if `len(pdfs) != len(participants)` → build positional `(pdf_path, participant)` pairs → show a modal `Toplevel` confirmation table (`_confirm_pairs`, `ttk.Treeview`) the user must explicitly accept, since the pairing is purely positional and has no name-matching safety net → only then spawn the worker thread to `preflight_login()` (unless dry-run) and send each PDF under its original filename.

## Configuration

`config.ini` (git-ignored... actually tracked — see below) is the runtime config, **shared by both apps**; `config.ini.example` documents every key. Sections: `[smtp]` (host/port/security/username/timeout — password is never stored here), `[email]` (from/reply_to/subject/body_file), `[run]` (send_delay_ms 0–10000, continue_on_error). Note `config.ini` currently *is* committed to this repo and gets edited locally with real internal SMTP relay details (e.g. `security = none` against an internal IP with no auth) — check `git diff config.ini` before assuming the tracked version reflects what's actually deployed, and never commit real credentials/passwords into it (the password field doesn't exist in the file for exactly this reason).

## Constraints to keep in mind

- Windows-only. GFD-Certificados additionally relies on `pywin32`/COM automation and requires Microsoft Word to be installed (used purely as a DOCX→PDF converter, no other Office features); GFD-Envio-Certificados has no such requirement.
- The `[Nome do Participante]` placeholder must remain a single unsplit run in template `.docx` files for the replacement in `docx_filler.py` to match — if a template is edited in Word and autocorrect/spellcheck splits the placeholder across runs, replacement silently fails for that occurrence.
- The template is loaded once and filled per-participant purely in memory; `pdf_converter.py` still needs a real temp `.docx` on disk per participant because Word COM only opens files, not byte buffers.
- GFD-Envio-Certificados' PDF↔contact pairing is **positional only** (alphabetical filename order vs. Excel row order) — there is no name-matching cross-check. The confirmation table in `_confirm_pairs` is the only safety net; don't remove or auto-skip it.
- `build_venv` is shared by both build scripts — see the Python 3.14/Tcl9/PyInstaller version gotcha under Commands before assuming a build failure is a code regression.
