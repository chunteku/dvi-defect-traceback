"""Desktop UI for the DVI Defect Trace Back tool.

Author: Kuo, Chun-Te Daniel <chun-te.daniel.kuo@intel.com>

Run with ``python defect_traceback_ui.py`` from the project directory.
"""

from __future__ import annotations

import math
import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk


PROJECT_DIR = Path(__file__).resolve().parent
SCRIPT_PATH = PROJECT_DIR / "defect_traceback.py"
DEFAULT_VISUAL_ID = "D6C58C6800165"
DEFAULT_OPS = "7597,7599,7664,7665,7666,7667"
AUTHOR = "Kuo, Chun-Te Daniel"
AUTHOR_EMAIL = "chun-te.daniel.kuo@intel.com"


class DefectTracebackUI:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("DVI Defect Trace Back")
        self.root.geometry("940x800")
        self.root.minsize(820, 700)
        self.root.configure(bg="#f2f5f9")

        self.messages: queue.Queue[tuple[str, str, str]] = queue.Queue()
        self.process: subprocess.Popen[str] | None = None
        self.running = False
        self.cancel_requested = False
        self.last_report: Path | None = None
        self.input_controls: list[tk.Widget] = []

        self.visual_id = tk.StringVar(value=DEFAULT_VISUAL_ID)
        self.input_path = tk.StringVar()
        self.sql_path = tk.StringVar()
        self.lot = tk.StringVar()
        self.output_dir = tk.StringVar(value=str(PROJECT_DIR))
        self.report_format = tk.StringVar(value="HTML")
        self.box_px = tk.StringVar(value="400")
        self.um_per_px = tk.StringVar(value="10.0")
        self.code_prefix = tk.StringVar(value="MI")
        self.operations = tk.StringVar(value=DEFAULT_OPS)
        self.flip_x = tk.BooleanVar(value=False)
        self.flip_y = tk.BooleanVar(value=False)
        self.no_mark = tk.BooleanVar(value=False)

        self._configure_style()
        self._build_layout()
        self.root.protocol("WM_DELETE_WINDOW", self._close)
        self.root.after(100, self._drain_messages)

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), background="#f2f5f9", foreground="#17263c")
        style.configure("Panel.TFrame", background="#ffffff")
        style.configure("Panel.TLabel", background="#ffffff", foreground="#26364d")
        style.configure("Muted.TLabel", background="#ffffff", foreground="#68778c", font=("Segoe UI", 9))
        style.configure("Section.TLabel", background="#ffffff", foreground="#17263c", font=("Segoe UI", 11, "bold"))
        style.configure("TEntry", padding=(7, 6), fieldbackground="#ffffff")
        style.configure("TCombobox", padding=(5, 5))
        style.configure("TButton", padding=(10, 6))
        style.configure("Run.TButton", background="#1769aa", foreground="#ffffff", font=("Segoe UI", 10, "bold"))
        style.map("Run.TButton", background=[("active", "#0f568f"), ("disabled", "#a9b8c8")])
        style.configure("Cancel.TButton", background="#b42318", foreground="#ffffff")
        style.map("Cancel.TButton", background=[("active", "#8f1c13")])

    def _build_layout(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        header = tk.Frame(self.root, bg="#123b63", padx=28, pady=20)
        header.grid(row=0, column=0, sticky="ew")
        title_row = tk.Frame(header, bg="#123b63")
        title_row.pack(fill="x")
        tk.Label(
            title_row,
            text="DVI Defect Trace Back",
            font=("Segoe UI", 19, "bold"),
            bg="#123b63",
            fg="#ffffff",
        ).pack(side="left")
        credit = tk.Frame(title_row, bg="#123b63")
        credit.pack(side="right", anchor="n")
        tk.Label(
            credit,
            text=f"Created by {AUTHOR}",
            font=("Segoe UI", 11, "bold"),
            bg="#123b63",
            fg="#ffffff",
        ).pack(anchor="e")
        tk.Label(
            credit,
            text=AUTHOR_EMAIL,
            font=("Segoe UI", 9),
            bg="#123b63",
            fg="#d7e6f4",
        ).pack(anchor="e")
        tk.Label(
            header,
            text="Trace defect locations across DVI operations and open the generated image report.",
            font=("Segoe UI", 10),
            bg="#123b63",
            fg="#d7e6f4",
        ).pack(anchor="w", pady=(4, 0))

        content = ttk.Frame(self.root, padding=(22, 16, 22, 14))
        content.grid(row=1, column=0, sticky="nsew")
        content.columnconfigure(0, weight=1)
        content.rowconfigure(3, weight=1)

        source = self._panel(content, 0, "1  |  Unit and data source")
        source.columnconfigure(1, weight=1)
        self._entry_row(source, 1, "Visual ID", self.visual_id)
        self._path_row(
            source,
            2,
            "Query result",
            self.input_path,
            self._browse_input,
            "Optional CSV/XLSX export. Leave blank to query Oracle using Kerberos.",
        )
        self._entry_row(source, 4, "Lot (optional)", self.lot)
        self._path_row(
            source,
            5,
            "Custom SQL (optional)",
            self.sql_path,
            self._browse_sql,
            "Used only when fetching from Oracle; accepts a query text or VG2 file.",
        )

        options = self._panel(content, 1, "2  |  Trace and crop settings")
        for column in (1, 3, 5, 7):
            options.columnconfigure(column, weight=1)
        self._compact_entry(options, 1, 0, "Trace operations", self.operations, width=28)
        self._compact_entry(options, 1, 2, "Defect code starts with", self.code_prefix, width=12)
        self._compact_entry(options, 2, 0, "Crop edge (px)", self.box_px, width=10)
        self._compact_entry(options, 2, 2, "Microns per pixel", self.um_per_px, width=10)

        checks = ttk.Frame(options, style="Panel.TFrame")
        checks.grid(row=2, column=4, columnspan=4, sticky="w", padx=(8, 0), pady=8)
        for text, variable in (
            ("Flip X", self.flip_x),
            ("Flip Y", self.flip_y),
            ("Hide defect marker", self.no_mark),
        ):
            check = ttk.Checkbutton(checks, text=text, variable=variable)
            check.pack(side="left", padx=(0, 10))
            self.input_controls.append(check)

        locations = self._panel(content, 2, "3  |  Report output")
        locations.columnconfigure(1, weight=1)
        self._path_row(locations, 1, "Save report in", self.output_dir, self._browse_output)
        ttk.Label(locations, text="Format", style="Panel.TLabel").grid(
            row=2, column=0, sticky="w", padx=(0, 12), pady=(8, 2)
        )
        format_box = ttk.Combobox(
            locations,
            textvariable=self.report_format,
            values=("HTML", "XLSX"),
            state="readonly",
            width=10,
        )
        format_box.grid(row=2, column=1, sticky="w", pady=(8, 2))
        self.input_controls.append(format_box)
        ttk.Label(
            locations,
            text="Images are copied to the local image_cache folder; source share files are not modified. "
            "1003 rotation is detected automatically (no flip needed).",
            style="Muted.TLabel",
        ).grid(row=3, column=1, sticky="w", pady=(6, 0))

        activity = ttk.Frame(content, style="Panel.TFrame", padding=14)
        activity.grid(row=3, column=0, sticky="nsew", pady=(12, 0))
        activity.columnconfigure(0, weight=1)
        activity.rowconfigure(1, weight=1)

        action_row = ttk.Frame(activity, style="Panel.TFrame")
        action_row.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        self.status = ttk.Label(action_row, text="Ready", style="Section.TLabel")
        self.status.pack(side="left")
        self.progress = ttk.Progressbar(action_row, mode="indeterminate", length=130)
        self.progress.pack(side="right", padx=(10, 0))
        self.open_button = ttk.Button(action_row, text="Open latest report", command=self._open_report, state="disabled")
        self.open_button.pack(side="right")
        self.cancel_button = ttk.Button(
            action_row,
            text="Cancel",
            command=self._cancel,
            style="Cancel.TButton",
            state="disabled",
        )
        self.cancel_button.pack(side="right", padx=(0, 8))
        self.run_button = ttk.Button(
            action_row,
            text="Run trace",
            command=self._start,
            style="Run.TButton",
        )
        self.run_button.pack(side="right", padx=(0, 8))

        self.log = tk.Text(
            activity,
            height=12,
            wrap="word",
            state="disabled",
            font=("Cascadia Mono", 9),
            bg="#101b2a",
            fg="#d7e2ee",
            insertbackground="#ffffff",
            relief="flat",
            padx=10,
            pady=9,
        )
        self.log.grid(row=1, column=0, sticky="nsew")
        log_scroll = ttk.Scrollbar(activity, orient="vertical", command=self.log.yview)
        log_scroll.grid(row=1, column=1, sticky="ns")
        self.log.configure(yscrollcommand=log_scroll.set)
        self._append_log("Choose a query result, or leave it blank to fetch data from Oracle.")

    def _panel(self, parent: ttk.Frame, row: int, title: str) -> ttk.Frame:
        panel = ttk.Frame(parent, style="Panel.TFrame", padding=(14, 11))
        panel.grid(row=row, column=0, sticky="ew", pady=(0, 10))
        panel.columnconfigure(1, weight=1)
        ttk.Label(panel, text=title, style="Section.TLabel").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 8)
        )
        return panel

    def _entry_row(self, parent: ttk.Frame, row: int, label: str, variable: tk.StringVar) -> None:
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(
            row=row, column=0, sticky="w", padx=(0, 12), pady=4
        )
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row, column=1, sticky="ew", pady=4)
        self.input_controls.append(entry)

    def _path_row(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        variable: tk.StringVar,
        browse_command,
        hint: str | None = None,
    ) -> None:
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(
            row=row, column=0, sticky="w", padx=(0, 12), pady=4
        )
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row, column=1, sticky="ew", pady=4)
        button = ttk.Button(parent, text="Browse...", command=browse_command)
        button.grid(row=row, column=2, sticky="e", padx=(8, 0), pady=4)
        self.input_controls.extend((entry, button))
        if hint:
            ttk.Label(parent, text=hint, style="Muted.TLabel").grid(
                row=row + 1, column=1, columnspan=2, sticky="w", pady=(0, 3)
            )

    def _compact_entry(
        self,
        parent: ttk.Frame,
        row: int,
        column: int,
        label: str,
        variable: tk.StringVar,
        width: int,
    ) -> None:
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(
            row=row, column=column, sticky="w", padx=(0, 8), pady=7
        )
        entry = ttk.Entry(parent, textvariable=variable, width=width)
        entry.grid(row=row, column=column + 1, sticky="ew", padx=(0, 14), pady=7)
        self.input_controls.append(entry)

    def _browse_input(self) -> None:
        path = filedialog.askopenfilename(
            title="Select DVI query result",
            filetypes=(("Query results", "*.xlsx *.xls *.csv *.tab *.txt"), ("All files", "*.*")),
        )
        if path:
            self.input_path.set(path)

    def _browse_sql(self) -> None:
        path = filedialog.askopenfilename(
            title="Select custom SQL query",
            filetypes=(("SQL query files", "*.txt *.sql *.vg2"), ("All files", "*.*")),
        )
        if path:
            self.sql_path.set(path)

    def _browse_output(self) -> None:
        path = filedialog.askdirectory(title="Select report output folder")
        if path:
            self.output_dir.set(path)

    def _start(self) -> None:
        if self.running:
            return
        visual_id = self.visual_id.get().strip()
        if not re.fullmatch(r"[A-Za-z0-9_.-]+", visual_id):
            messagebox.showerror("Invalid Visual ID", "Use only letters, digits, underscores, dots, and hyphens.")
            return
        try:
            box_px = int(self.box_px.get())
            um_per_px = float(self.um_per_px.get())
            if box_px < 2 or box_px % 2:
                raise ValueError("Crop edge must be a positive even number of pixels.")
            if not math.isfinite(um_per_px) or um_per_px <= 0:
                raise ValueError("Microns per pixel must be a finite number greater than zero.")
            operations = [int(value.strip()) for value in self.operations.get().split(",")]
            if not operations:
                raise ValueError("Enter at least one trace operation.")
        except ValueError as exc:
            messagebox.showerror("Check trace settings", str(exc) or "Enter valid numeric settings.")
            return

        input_path = self.input_path.get().strip()
        sql_path = self.sql_path.get().strip()
        lot = self.lot.get().strip()
        if input_path and not Path(input_path).is_file():
            messagebox.showerror("Query result not found", f"File does not exist:\n{input_path}")
            return
        if sql_path and not Path(sql_path).is_file():
            messagebox.showerror("SQL file not found", f"File does not exist:\n{sql_path}")
            return
        if input_path and (sql_path or lot):
            messagebox.showerror(
                "Fetch-only options",
                "Lot and custom SQL apply only to an Oracle fetch. Clear the query result to use them.",
            )
            return
        output_dir = Path(self.output_dir.get().strip() or PROJECT_DIR)
        if not output_dir.is_dir():
            messagebox.showerror("Output folder not found", f"Folder does not exist:\n{output_dir}")
            return

        output_path = output_dir / f"Defect_TraceBack_{visual_id}.{self.report_format.get().lower()}"
        command = [
            sys.executable,
            "-u",
            str(SCRIPT_PATH),
            visual_id,
            "--format",
            self.report_format.get().lower(),
            "--output",
            str(output_path),
            "--fetch-dir",
            str(PROJECT_DIR / "fetch_work"),
            "--cache-dir",
            str(PROJECT_DIR / "image_cache"),
            "--box-px",
            str(box_px),
            "--um-per-px",
            str(um_per_px),
            "--code-prefix",
            self.code_prefix.get().strip() or "MI",
            "--ops",
            ",".join(str(operation) for operation in operations),
        ]
        if input_path:
            command.extend(("--input", input_path))
        if lot:
            command.extend(("--lot", lot))
        if sql_path:
            command.extend(("--sql", sql_path))
        if self.flip_x.get():
            command.append("--flip-x")
        if self.flip_y.get():
            command.append("--flip-y")
        if self.no_mark.get():
            command.append("--no-mark")

        self.cancel_requested = False
        self.last_report = None
        self.open_button.configure(state="disabled")
        self._set_running(True)
        self.status.configure(text="Running trace...")
        self._append_log(f"Starting trace for {visual_id}")
        threading.Thread(
            target=self._run_process,
            args=(command, output_path),
            daemon=True,
        ).start()

    def _run_process(self, command: list[str], output_path: Path) -> None:
        try:
            process = subprocess.Popen(
                command,
                cwd=PROJECT_DIR,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            self.process = process
            if self.cancel_requested:
                process.terminate()
            if process.stdout is not None:
                for line in process.stdout:
                    self.messages.put(("log", line.rstrip(), ""))
            return_code = process.wait()
            self.messages.put(("done", str(return_code), str(output_path)))
        except OSError as exc:
            self.messages.put(("failed", f"Could not start the trace process: {exc}", ""))

    def _drain_messages(self) -> None:
        try:
            while True:
                kind, first, second = self.messages.get_nowait()
                if kind == "log":
                    self._append_log(first)
                elif kind == "failed":
                    self._append_log(first)
                    self.status.configure(text="Could not start")
                    self._set_running(False)
                elif kind == "done":
                    self.process = None
                    self._set_running(False)
                    if self.cancel_requested:
                        self.status.configure(text="Cancelled")
                        self._append_log("Trace cancelled.")
                    elif first == "0" and Path(second).is_file():
                        self.last_report = Path(second)
                        self.open_button.configure(state="normal")
                        self.status.configure(text="Report ready")
                        self._append_log(f"Report saved: {second}")
                    else:
                        self.status.configure(text=f"Trace failed (exit {first})")
                        self._append_log(f"Trace failed with exit code {first}. See details above.")
        except queue.Empty:
            pass
        self.root.after(100, self._drain_messages)

    def _set_running(self, running: bool) -> None:
        self.running = running
        state = "disabled" if running else "normal"
        for control in self.input_controls:
            control.configure(state=state)
        self.run_button.configure(state=state)
        self.cancel_button.configure(state="normal" if running else "disabled")
        if running:
            self.progress.start(12)
        else:
            self.progress.stop()

    def _cancel(self) -> None:
        if self.running:
            self.cancel_requested = True
            self.status.configure(text="Cancelling...")
        if self.process is not None and self.process.poll() is None:
            self.process.terminate()

    def _open_report(self) -> None:
        if self.last_report is None or not self.last_report.is_file():
            return
        if os.name == "nt":
            os.startfile(self.last_report)  # type: ignore[attr-defined]
        else:
            import webbrowser

            webbrowser.open(self.last_report.resolve().as_uri())

    def _append_log(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _close(self) -> None:
        if self.process is not None and self.process.poll() is None:
            self.process.terminate()
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    DefectTracebackUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
