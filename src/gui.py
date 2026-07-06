"""Janela principal Tkinter: campos, progresso, log e callbacks de execução."""
from __future__ import annotations

import queue
import tempfile
import threading
import time
import traceback
from pathlib import Path
from tkinter import (
    BooleanVar,
    IntVar,
    StringVar,
    filedialog,
    messagebox,
    scrolledtext,
)
import tkinter as tk
import tkinter.ttk as ttk

from .config import AppConfig, resolve_body_file
from .docx_filler import fill_template, load_template_bytes
from .excel_reader import read_participants
from .logger import get_logger, setup_logger
from .mailer import Mailer
from .naming import make_pdf_filename
from .pdf_converter import WordConverter


# Queue message types
_MSG_LOG = "log"
_MSG_PROGRESS = "progress"
_MSG_DONE = "done"
_MSG_ERROR = "error"


class App(tk.Tk):
    def __init__(self, cfg: AppConfig) -> None:
        super().__init__()
        self._cfg = cfg
        self._q: queue.Queue = queue.Queue()
        self._worker: threading.Thread | None = None

        self.title("GFD — Certificados de Participação")
        self.resizable(True, True)
        self.minsize(640, 480)

        self._build_ui()
        self._poll_queue()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        pad = {"padx": 8, "pady": 4}

        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, padx=12, pady=12)

        # Template row
        ttk.Label(frame, text="Template (.docx):").grid(row=0, column=0, sticky="e", **pad)
        self._template_var = StringVar()
        ttk.Entry(frame, textvariable=self._template_var, width=48).grid(
            row=0, column=1, sticky="ew", **pad
        )
        ttk.Button(frame, text="Procurar...", command=self._browse_template).grid(
            row=0, column=2, **pad
        )

        # Contacts row
        ttk.Label(frame, text="Contactos (.xlsx):").grid(row=1, column=0, sticky="e", **pad)
        self._contacts_var = StringVar()
        ttk.Entry(frame, textvariable=self._contacts_var, width=48).grid(
            row=1, column=1, sticky="ew", **pad
        )
        ttk.Button(frame, text="Procurar...", command=self._browse_contacts).grid(
            row=1, column=2, **pad
        )

        # Password
        ttk.Label(frame, text="Palavra-passe SMTP:").grid(row=2, column=0, sticky="e", **pad)
        self._password_var = StringVar()
        ttk.Entry(frame, textvariable=self._password_var, show="*", width=28).grid(
            row=2, column=1, sticky="w", **pad
        )

        # Send delay
        ttk.Label(frame, text="Pausa entre envios (ms):").grid(
            row=3, column=0, sticky="e", **pad
        )
        self._delay_var = IntVar(value=self._cfg.run.send_delay_ms)
        ttk.Spinbox(
            frame,
            textvariable=self._delay_var,
            from_=0,
            to=10000,
            width=8,
        ).grid(row=3, column=1, sticky="w", **pad)

        # Dry-run
        self._dryrun_var = BooleanVar(value=False)
        ttk.Checkbutton(
            frame,
            text="Modo dry-run (gerar PDFs sem enviar e-mails)",
            variable=self._dryrun_var,
        ).grid(row=4, column=0, columnspan=3, sticky="w", **pad)

        ttk.Separator(frame, orient="horizontal").grid(
            row=5, column=0, columnspan=3, sticky="ew", pady=8
        )

        # Progress bar + label
        self._progress_label = ttk.Label(frame, text="")
        self._progress_label.grid(row=6, column=0, columnspan=3, sticky="w", **pad)
        self._progress = ttk.Progressbar(frame, orient="horizontal", mode="determinate")
        self._progress.grid(row=7, column=0, columnspan=3, sticky="ew", **pad)

        # Log widget
        ttk.Label(frame, text="Log:").grid(row=8, column=0, sticky="nw", **pad)
        self._log_text = scrolledtext.ScrolledText(
            frame, height=14, state="disabled", wrap="word"
        )
        self._log_text.grid(row=9, column=0, columnspan=3, sticky="nsew", **pad)

        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=10, column=0, columnspan=3, sticky="e", pady=8)
        self._send_btn = ttk.Button(btn_frame, text="Enviar", command=self._on_send)
        self._send_btn.pack(side="left", padx=4)
        ttk.Button(btn_frame, text="Fechar", command=self.destroy).pack(side="left", padx=4)

        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(9, weight=1)

    # ------------------------------------------------------------------
    # File dialogs
    # ------------------------------------------------------------------

    def _browse_template(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecionar template Word",
            filetypes=[("Documentos Word", "*.docx"), ("Todos os ficheiros", "*.*")],
        )
        if path:
            self._template_var.set(path)

    def _browse_contacts(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecionar ficheiro de contactos",
            filetypes=[("Folhas de cálculo Excel", "*.xlsx"), ("Todos os ficheiros", "*.*")],
        )
        if path:
            self._contacts_var.set(path)

    # ------------------------------------------------------------------
    # Send button handler
    # ------------------------------------------------------------------

    def _on_send(self) -> None:
        template_str = self._template_var.get().strip()
        contacts_str = self._contacts_var.get().strip()
        password = self._password_var.get()

        if not template_str:
            messagebox.showerror("Erro", "Selecione o ficheiro template (.docx).")
            return
        if not contacts_str:
            messagebox.showerror("Erro", "Selecione o ficheiro de contactos (.xlsx).")
            return

        try:
            delay_ms = int(self._delay_var.get())
            if not (0 <= delay_ms <= 10000):
                raise ValueError
        except (ValueError, tk.TclError):
            messagebox.showerror("Erro", "Pausa entre envios deve ser um inteiro entre 0 e 10000.")
            return

        dry_run = self._dryrun_var.get()
        if not dry_run and not password:
            messagebox.showerror("Erro", "Introduza a palavra-passe SMTP (ou ative o modo dry-run).")
            return

        self._send_btn.config(state="disabled")
        self._clear_log()
        self._progress["value"] = 0
        self._progress_label.config(text="A iniciar...")

        self._worker = threading.Thread(
            target=self._worker_thread,
            args=(
                Path(template_str),
                Path(contacts_str),
                password,
                delay_ms,
                dry_run,
            ),
            daemon=True,
        )
        self._worker.start()

    # ------------------------------------------------------------------
    # Worker thread
    # ------------------------------------------------------------------

    def _worker_thread(
        self,
        template_path: Path,
        contacts_path: Path,
        password: str,
        delay_ms: int,
        dry_run: bool,
    ) -> None:
        import pythoncom

        # COM must be initialized on the thread that uses it.
        pythoncom.CoInitialize()
        try:
            self._run_batch(template_path, contacts_path, password, delay_ms, dry_run)
        except Exception as exc:
            self._q.put((_MSG_ERROR, traceback.format_exc()))
        finally:
            pythoncom.CoUninitialize()

    def _run_batch(
        self,
        template_path: Path,
        contacts_path: Path,
        password: str,
        delay_ms: int,
        dry_run: bool,
    ) -> None:
        cfg = self._cfg
        log = self._log_ui

        # Resolve output directory relative to the exe / script location
        import sys as _sys
        if getattr(_sys, "frozen", False):
            exe_dir = Path(_sys.executable).parent
        else:
            exe_dir = Path(__file__).resolve().parent.parent
        output_dir = exe_dir / ("PDF" if dry_run else "Output")
        output_dir.mkdir(parents=True, exist_ok=True)

        setup_logger(output_dir)
        file_log = get_logger()

        # Pre-flight: files exist
        if not template_path.exists():
            raise FileNotFoundError(f"Template não encontrado: {template_path}")
        if not contacts_path.exists():
            raise FileNotFoundError(f"Contactos não encontrados: {contacts_path}")

        # Load participants
        participants = read_participants(contacts_path)
        if not participants:
            self._q.put((_MSG_DONE, {"total": 0, "ok": 0, "failed": [], "dry_run": dry_run}))
            return

        total = len(participants)
        self._progress.config(maximum=total)

        # Load email body
        body_text = ""
        if not dry_run:
            body_path = resolve_body_file(cfg)
            if body_path.exists():
                body_text = body_path.read_text(encoding="utf-8")
            else:
                log(f"AVISO: ficheiro de corpo de e-mail não encontrado: {body_path}")

        # Pre-flight: SMTP login (before generating any PDFs)
        mailer: Mailer | None = None
        if not dry_run:
            mailer = Mailer(cfg, password)
            try:
                log("A verificar credenciais SMTP...")
                mailer.preflight_login()
                log("Login SMTP OK.")
            except Exception as exc:
                mailer.close()
                raise RuntimeError(f"Falha no login SMTP: {exc}") from exc

        # Load template bytes once
        template_bytes = load_template_bytes(template_path)
        template_stem = template_path.stem

        ok_count = 0
        failures: list[tuple[str, str]] = []

        with WordConverter() as word:
            for idx, participant in enumerate(participants, start=1):
                self._q.put((
                    _MSG_PROGRESS,
                    {"idx": idx, "total": total, "name": participant.name},
                ))

                try:
                    # Fill DOCX in memory
                    filled_bytes = fill_template(template_bytes, participant.name)

                    # Write temp DOCX
                    pdf_name = make_pdf_filename(template_stem, participant.name)
                    pdf_path = output_dir / pdf_name

                    with tempfile.NamedTemporaryFile(
                        suffix=".docx", delete=False, dir=output_dir
                    ) as tmp:
                        tmp.write(filled_bytes)
                        tmp_path = Path(tmp.name)

                    try:
                        word.convert(tmp_path, pdf_path)
                    finally:
                        tmp_path.unlink(missing_ok=True)

                    log_line = f"[{idx}/{total}] {participant.name} -> PDF gerado"

                    if not dry_run and mailer is not None:
                        mailer.send(
                            participant.email,
                            participant.name,
                            pdf_path,
                            body_text,
                        )
                        log_line += f" -> enviado para {participant.email}"
                        if delay_ms > 0:
                            time.sleep(delay_ms / 1000)

                    log(log_line + " OK")
                    file_log.info(log_line)
                    ok_count += 1

                except Exception as exc:
                    reason = str(exc)
                    full_tb = traceback.format_exc()
                    failures.append((participant.name, reason))
                    log(f"[{idx}/{total}] FALHA {participant.name}: {reason}")
                    file_log.error("Falha em '%s': %s\n%s", participant.name, reason, full_tb)
                    if not cfg.run.continue_on_error:
                        break

        if mailer:
            mailer.close()

        self._q.put((
            _MSG_DONE,
            {"total": total, "ok": ok_count, "failed": failures, "dry_run": dry_run},
        ))

    # ------------------------------------------------------------------
    # Queue polling and UI updates (main thread)
    # ------------------------------------------------------------------

    def _poll_queue(self) -> None:
        try:
            while True:
                msg_type, payload = self._q.get_nowait()
                if msg_type == _MSG_LOG:
                    self._append_log(payload)
                elif msg_type == _MSG_PROGRESS:
                    self._update_progress(payload)
                elif msg_type == _MSG_DONE:
                    self._on_done(payload)
                elif msg_type == _MSG_ERROR:
                    self._on_fatal_error(payload)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    def _log_ui(self, text: str) -> None:
        """Thread-safe: put a log line into the queue."""
        self._q.put((_MSG_LOG, text))

    def _append_log(self, text: str) -> None:
        self._log_text.config(state="normal")
        self._log_text.insert("end", text + "\n")
        self._log_text.see("end")
        self._log_text.config(state="disabled")

    def _clear_log(self) -> None:
        self._log_text.config(state="normal")
        self._log_text.delete("1.0", "end")
        self._log_text.config(state="disabled")

    def _update_progress(self, payload: dict) -> None:
        idx, total, name = payload["idx"], payload["total"], payload["name"]
        self._progress["value"] = idx
        self._progress_label.config(text=f"{idx}/{total}   {name}")

    def _on_done(self, payload: dict) -> None:
        self._send_btn.config(state="normal")
        total = payload["total"]
        ok = payload["ok"]
        failed = payload["failed"]
        dry_run = payload["dry_run"]

        mode = "dry-run" if dry_run else "envio"
        summary = f"Concluído ({mode}).\nTotal: {total}  |  OK: {ok}  |  Falhas: {len(failed)}"
        if failed:
            lines = "\n".join(f"  - {name}: {reason}" for name, reason in failed)
            summary += f"\n\nDetalhes das falhas:\n{lines}"

        self._append_log(f"\n{summary}")
        messagebox.showinfo("Resumo", summary)

    def _on_fatal_error(self, tb: str) -> None:
        self._send_btn.config(state="normal")
        self._append_log(f"\nERRO FATAL:\n{tb}")
        messagebox.showerror("Erro fatal", tb[:600])
