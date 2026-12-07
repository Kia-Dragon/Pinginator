"""Tkinter GUI for Pinginator.

Only the main (Tk) thread touches widgets. The Scanner thread sends messages
through a queue which is polled every 100 ms.
"""

from __future__ import annotations

import math
import os
import queue
import sys
import tkinter as tk
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import __version__
from .dialogs import ColorPreviewDialog, SheetPicker
from .models import PingResult, RunInfo
from .pinger import RETRIES, RETRY_DELAY_S
from .report import EXPORT_FORMATS, default_report_name, export_report, fmt_ms
from .scanner import Scanner
from .settings import DEFAULTS, load_settings, reports_dir, save_settings, user_dir
from .targets import extract_targets_from_file, parse_targets
from .workbook_colorizer import plan_color_update, summary_lines
from .workbook_map import read_workbook_map

WORKBOOK_SUFFIXES = {".xlsx", ".xlsm"}

POLL_MS = 100
MAX_TABLE_ROWS = 5000          # Older rows scroll off the table; reports still include everything.

DELAY_RANGE = (0, 3600)
TIMEOUT_RANGE = (100, 60000)
LOOPS_RANGE = (1, 9999)

# key, heading, width, anchor, stretch
COLUMNS = (
    ("num", "#", 45, "e", False),
    ("loop", "Loop", 45, "e", False),
    ("target", "Target", 120, "w", False),
    ("sheet", "Sheet", 110, "w", False),          # shown only when the list has "# === Sheet ===" headings
    ("desc", "Description", 280, "w", False),
    ("ip", "Resolved IP", 110, "w", False),
    ("status", "Status", 110, "w", False),
    ("attempts", "Attempts", 70, "e", False),
    ("ms", "Time (ms)", 80, "e", False),
    ("time", "Timestamp", 150, "w", True),        # last column takes any extra width
)
NUMERIC_COLUMNS = {"num", "loop", "attempts", "ms"}


class InputError(ValueError):
    pass


def _fmt_number(value: float) -> str:
    return str(int(value)) if float(value).is_integer() else f"{value:g}"


def _read_number(var: tk.StringVar, label: str, lo: float, hi: float, cast=int):
    text = var.get().strip()
    try:
        value = cast(text)
    except ValueError:
        raise InputError(f"{label} must be a number.") from None
    if not (lo <= value <= hi):
        raise InputError(f"{label} must be between {lo} and {hi}.")
    return value


def _set_window_icon(root: tk.Tk) -> None:
    """Title-bar / taskbar icon: bundled inside the .exe, or packaging/ when run from source."""
    base = Path(getattr(sys, "_MEIPASS", "")) if getattr(sys, "frozen", False) \
        else Path(__file__).resolve().parent.parent / "packaging"
    icon = base / "pinginator.ico"
    if icon.is_file():
        try:
            root.iconbitmap(default=str(icon))
        except tk.TclError:
            pass


class PinginatorApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.settings = load_settings()
        self.queue: queue.Queue = queue.Queue()
        self.scanner: Scanner | None = None
        self.state = "idle"
        self.results: list[PingResult] = []
        self.run_info: RunInfo | None = None
        self.unexported = False
        self.target_stats: dict[str, list[int]] = {}   # target -> [replies, pings]
        self.row_count = 0
        self.total_targets = 0
        self.total_loops = 1
        self.position = (0, 0)
        self.sort_reverse: dict[str, bool] = {}
        self.source_workbook: Path | None = None   # workbook the targets were loaded from

        root.title(f"Pinginator {__version__}")
        _set_window_icon(root)
        root.minsize(940, 620)
        if self.settings.get("geometry"):
            try:
                root.geometry(self.settings["geometry"])
            except tk.TclError:
                pass

        self._build_vars()
        self._build_ui()
        self._set_state("idle")
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        root.after(POLL_MS, self._poll_queue)

    # ------------------------------------------------------------------ UI --
    def _build_vars(self) -> None:
        s = self.settings
        self.delay_var = tk.StringVar(value=_fmt_number(s["delay_seconds"]))
        self.timeout_var = tk.StringVar(value=str(s["timeout_ms"]))
        self.loop_var = tk.BooleanVar(value=s["loop_enabled"])
        self.max_loops_var = tk.StringVar(value=str(s["max_loops"]))
        fmt = s["export_format"] if s["export_format"] in EXPORT_FORMATS else DEFAULTS["export_format"]
        self.format_var = tk.StringVar(value=fmt)
        self.status_var = tk.StringVar(value="Ready. Enter targets and press Start.")
        self.counts_var = tk.StringVar(value="")
        self.delay_var.trace_add("write", lambda *_: self._on_delay_changed())
        self.loop_var.trace_add("write", lambda *_: self._update_loop_controls())

    def _build_ui(self) -> None:
        root = self.root
        root.columnconfigure(0, weight=1)
        root.rowconfigure(1, weight=1)

        top = ttk.Frame(root, padding=(10, 10, 10, 0))
        top.grid(row=0, column=0, sticky="nsew")
        top.columnconfigure(0, weight=1)

        # Targets
        tf = ttk.LabelFrame(top, text="Targets: IP addresses or hostnames, one per line", padding=6)
        tf.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        tf.columnconfigure(0, weight=1)
        tf.rowconfigure(0, weight=1)
        self.targets_text = tk.Text(tf, height=11, width=40, wrap="none", undo=True, font=("Consolas", 10))
        ys = ttk.Scrollbar(tf, orient="vertical", command=self.targets_text.yview)
        self.targets_text.configure(yscrollcommand=ys.set)
        self.targets_text.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        tbtns = ttk.Frame(tf)
        tbtns.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.load_btn = ttk.Button(tbtns, text="Load File…", command=self._load_file)
        self.load_btn.pack(side="left")
        self.clear_targets_btn = ttk.Button(tbtns, text="Clear", command=self._clear_targets)
        self.clear_targets_btn.pack(side="left", padx=(6, 0))
        ttk.Label(tbtns, text="Text after # is the description", foreground="#666").pack(side="right")

        # Settings and controls
        sf = ttk.LabelFrame(top, text="Settings", padding=10)
        sf.grid(row=0, column=1, sticky="nsew")
        ttk.Label(sf, text="Delay between pings:").grid(row=0, column=0, sticky="w", pady=3)
        self.delay_spin = ttk.Spinbox(sf, from_=DELAY_RANGE[0], to=DELAY_RANGE[1], increment=1,
                                      width=8, textvariable=self.delay_var)
        self.delay_spin.grid(row=0, column=1, sticky="w", padx=6)
        ttk.Label(sf, text="seconds").grid(row=0, column=2, sticky="w")

        ttk.Label(sf, text="Ping timeout:").grid(row=1, column=0, sticky="w", pady=3)
        self.timeout_spin = ttk.Spinbox(sf, from_=TIMEOUT_RANGE[0], to=TIMEOUT_RANGE[1], increment=100,
                                        width=8, textvariable=self.timeout_var)
        self.timeout_spin.grid(row=1, column=1, sticky="w", padx=6)
        ttk.Label(sf, text="ms").grid(row=1, column=2, sticky="w")

        self.loop_check = ttk.Checkbutton(sf, text="Loop continuously", variable=self.loop_var)
        self.loop_check.grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 3))
        ttk.Label(sf, text="Max loops:").grid(row=3, column=0, sticky="w", padx=(20, 0), pady=3)
        self.loops_spin = ttk.Spinbox(sf, from_=LOOPS_RANGE[0], to=LOOPS_RANGE[1], increment=1,
                                      width=8, textvariable=self.max_loops_var)
        self.loops_spin.grid(row=3, column=1, sticky="w", padx=6)

        ttk.Label(sf, text=f"Retries: {RETRIES} ({_fmt_number(RETRY_DELAY_S)} s after a failed ping)",
                  foreground="#666").grid(row=4, column=0, columnspan=3, sticky="w", pady=(8, 0))
        ttk.Label(sf, text="Delay can be changed during a scan.",
                  foreground="#666").grid(row=5, column=0, columnspan=3, sticky="w")

        ttk.Separator(sf).grid(row=6, column=0, columnspan=3, sticky="ew", pady=10)
        ctrl = ttk.Frame(sf)
        ctrl.grid(row=7, column=0, columnspan=3, sticky="ew")
        self.start_btn = ttk.Button(ctrl, text="▶ Start", command=self._start)
        self.pause_btn = ttk.Button(ctrl, text="⏸ Pause", command=self._toggle_pause)
        self.stop_btn = ttk.Button(ctrl, text="■ Stop", command=self._stop)
        for i, btn in enumerate((self.start_btn, self.pause_btn, self.stop_btn)):
            btn.grid(row=0, column=i, padx=(0 if i == 0 else 6, 0))

        # Results
        rf = ttk.LabelFrame(root, text="Results", padding=6)
        rf.grid(row=1, column=0, sticky="nsew", padx=10, pady=10)
        rf.columnconfigure(0, weight=1)
        rf.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(rf, columns=[c[0] for c in COLUMNS], show="headings", selectmode="extended")
        for key, heading, width, anchor, stretch in COLUMNS:
            # The stretching (last) column gets a left-aligned heading so it sits above its values.
            self.tree.heading(key, text=heading, anchor="w" if stretch else "center",
                              command=lambda k=key: self._sort_by(k))
            self.tree.column(key, width=width, minwidth=40, anchor=anchor, stretch=stretch)
        self._show_sheet_column(False)
        tys = ttk.Scrollbar(rf, orient="vertical", command=self.tree.yview)
        txs = ttk.Scrollbar(rf, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=tys.set, xscrollcommand=txs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        tys.grid(row=0, column=1, sticky="ns")
        txs.grid(row=1, column=0, sticky="ew")
        self.tree.tag_configure("ok", background="#e3f5e1")
        self.tree.tag_configure("retry", background="#fff4ce")
        self.tree.tag_configure("fail", background="#fde2e1")

        # Status and export
        bf = ttk.Frame(root, padding=(10, 0, 10, 10))
        bf.grid(row=2, column=0, sticky="ew")
        bf.columnconfigure(1, weight=1)
        self.progress = ttk.Progressbar(bf, mode="determinate", length=220)
        self.progress.grid(row=0, column=0, sticky="w")
        ttk.Label(bf, textvariable=self.status_var).grid(row=0, column=1, sticky="w", padx=10)
        ttk.Label(bf, textvariable=self.counts_var).grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

        ef = ttk.Frame(bf)
        ef.grid(row=0, column=2, rowspan=2, sticky="e")
        ttk.Label(ef, text="Format:").pack(side="left")
        self.format_combo = ttk.Combobox(ef, values=list(EXPORT_FORMATS), textvariable=self.format_var,
                                         state="readonly", width=6)
        self.format_combo.pack(side="left", padx=(4, 6))
        self.export_btn = ttk.Button(ef, text="Export Report…", command=self._export)
        self.export_btn.pack(side="left")
        self.workbook_btn = ttk.Button(ef, text="Update Workbook Colors…", command=self._update_workbook_colors)
        self.workbook_btn.pack(side="left", padx=(6, 0))
        self.clear_results_btn = ttk.Button(ef, text="Clear Results", command=self._clear_results)
        self.clear_results_btn.pack(side="left", padx=(6, 0))

    # --------------------------------------------------------------- state --
    def _set_state(self, state: str) -> None:
        self.state = state
        busy = state != "idle"
        for widget in (self.timeout_spin, self.loop_check, self.load_btn,
                       self.clear_targets_btn, self.clear_results_btn, self.workbook_btn):
            widget.state(["disabled"] if busy else ["!disabled"])
        self.targets_text.configure(state="disabled" if busy else "normal",
                                    background="#f0f0f0" if busy else "white")
        self.start_btn.state(["disabled"] if busy else ["!disabled"])
        self.pause_btn.state(["!disabled"] if state in ("running", "paused") else ["disabled"])
        self.stop_btn.state(["!disabled"] if state in ("running", "paused") else ["disabled"])
        self.pause_btn.configure(text="▶ Resume" if state == "paused" else "⏸ Pause")
        self._update_loop_controls()

    def _update_loop_controls(self) -> None:
        enabled = self.loop_var.get() and self.state == "idle"
        self.loops_spin.state(["!disabled"] if enabled else ["disabled"])

    def _position_text(self) -> str:
        loop, index = self.position
        return f"Loop {loop} / {self.total_loops} · Target {index} / {self.total_targets}"

    # ------------------------------------------------------------ actions --
    def _start(self) -> None:
        if self.scanner is not None:
            return
        try:
            delay = _read_number(self.delay_var, "Delay", *DELAY_RANGE, cast=float)
            timeout = _read_number(self.timeout_var, "Ping timeout", *TIMEOUT_RANGE)
            loops = _read_number(self.max_loops_var, "Max loops", *LOOPS_RANGE) if self.loop_var.get() else 1
        except InputError as exc:
            messagebox.showerror("Invalid setting", str(exc), parent=self.root)
            return

        parsed = parse_targets(self.targets_text.get("1.0", "end"))
        if parsed.problems:
            listing = "\n".join(f"Line {p.line}: {p.entry}  ({p.reason})" for p in parsed.problems[:15])
            if len(parsed.problems) > 15:
                listing += f"\n…and {len(parsed.problems) - 15} more"
            if not parsed.targets:
                messagebox.showerror("No valid targets", f"No valid targets were found:\n\n{listing}",
                                     parent=self.root)
                return
            if not messagebox.askyesno(
                    "Invalid entries",
                    f"{len(parsed.problems)} entr{'y' if len(parsed.problems) == 1 else 'ies'} "
                    f"will be skipped:\n\n{listing}\n\nContinue with {len(parsed.targets)} valid target(s)?",
                    parent=self.root):
                return
        if not parsed.targets:
            messagebox.showinfo("No targets", "Enter at least one IP address or hostname.", parent=self.root)
            return
        if self.results and self.unexported and not messagebox.askyesno(
                "Start new scan",
                "The current results have not been exported and will be cleared.\n\nStart a new scan anyway?",
                parent=self.root):
            return

        self._clear_results(confirm=False)
        self.total_targets = len(parsed.targets)
        self.total_loops = loops
        self.position = (1, 1)
        self.run_info = RunInfo(
            started=datetime.now(), timeout_ms=timeout, loop_enabled=self.loop_var.get(),
            max_loops=loops, retries=RETRIES, retry_delay_s=RETRY_DELAY_S,
            target_count=len(parsed.targets), delays_used=[],
        )
        self.progress.configure(maximum=len(parsed.targets) * loops, value=0)
        self.scanner = Scanner(parsed.targets, timeout_ms=timeout, delay_seconds=delay,
                               loops=loops, out_queue=self.queue, details=parsed.details)
        self._show_sheet_column(parsed.has_sheets)
        self._save_settings()
        self._set_state("running")
        dup = f" ({parsed.duplicates} duplicate(s) removed)" if parsed.duplicates else ""
        self.status_var.set(f"Starting: {len(parsed.targets)} target(s){dup}…")
        self.scanner.start()

    def _toggle_pause(self) -> None:
        if self.scanner is None:
            return
        if self.scanner.paused:
            self.scanner.resume()
            self._set_state("running")
            self.status_var.set(f"{self._position_text()} · Resuming…")
        else:
            self.scanner.pause()
            self._set_state("paused")
            self.status_var.set(f"{self._position_text()} · Pausing (current ping will finish)…")

    def _stop(self) -> None:
        if self.scanner is None:
            return
        self.scanner.stop()
        self._set_state("stopping")
        self.status_var.set("Stopping…")

    def _on_delay_changed(self) -> None:
        try:
            delay = _read_number(self.delay_var, "Delay", *DELAY_RANGE, cast=float)
        except InputError:
            return  # The user may be mid-edit; it is validated again on Start.
        if self.scanner is not None:
            self.scanner.delay_seconds = delay

    # -------------------------------------------------------- queue / data --
    def _poll_queue(self) -> None:
        try:
            for _ in range(1000):
                kind, data = self.queue.get_nowait()
                self._handle_message(kind, data)
        except queue.Empty:
            pass
        finally:
            self.root.after(POLL_MS, self._poll_queue)

    def _handle_message(self, kind: str, data: dict) -> None:
        if kind == "pinging":
            self.position = (data["loop"], data["index"])
            self.status_var.set(f"{self._position_text()} · Pinging {data['target']}…")
        elif kind == "retrying":
            self.status_var.set(f"{self._position_text()} · {data['status']} from {data['target']}, "
                                f"retrying in {_fmt_number(data['delay'])} s…")
        elif kind == "result":
            self._add_result(data["result"])
        elif kind == "waiting":
            if self.state == "stopping":
                return
            if data["paused"]:
                self.status_var.set(f"{self._position_text()} · Paused")
            else:
                self.status_var.set(f"{self._position_text()} · Next ping in {math.ceil(data['remaining'])} s")
        elif kind == "waited":
            if self.run_info is not None:
                self.run_info.delays_used.append(data["delay"])
        elif kind == "paused":
            self.status_var.set(f"{self._position_text()} · Paused")
        elif kind == "finished":
            self._on_finished(data["reason"], data.get("error"))

    def _add_result(self, r: PingResult) -> None:
        self.results.append(r)
        self.unexported = True
        stats = self.target_stats.setdefault(r.target, [0, 0])
        stats[1] += 1
        if r.reachable:
            stats[0] += 1

        self.row_count += 1
        tag = "fail" if not r.reachable else ("retry" if r.attempts > 1 else "ok")
        item = self.tree.insert("", "end", tags=(tag,), values=(
            self.row_count, r.loop, r.target, r.sheet, r.description, r.resolved_ip or "—", r.status,
            r.attempts, fmt_ms(r.response_ms), r.timestamp.strftime("%Y-%m-%d %H:%M:%S"),
        ))
        children = self.tree.get_children()
        if len(children) > MAX_TABLE_ROWS:
            self.tree.delete(*children[: len(children) - MAX_TABLE_ROWS])
        self.tree.see(item)
        self.progress.configure(value=len(self.results))
        self._update_counts()

    def _show_sheet_column(self, visible: bool) -> None:
        self.tree.configure(displaycolumns=[c[0] for c in COLUMNS if visible or c[0] != "sheet"])

    def _update_counts(self) -> None:
        if not self.target_stats:
            self.counts_var.set("")
            return
        acc = sum(1 for ok, n in self.target_stats.values() if ok == n)
        bad = sum(1 for ok, n in self.target_stats.values() if ok == 0)
        mixed = len(self.target_stats) - acc - bad
        self.counts_var.set(f"✔ Accessible: {acc}     ✖ Not accessible: {bad}     "
                            f"~ Intermittent: {mixed}     (targets checked: {len(self.target_stats)})")

    def _on_finished(self, reason: str, error: str | None) -> None:
        if self.run_info is not None:
            self.run_info.ended = datetime.now()
            self.run_info.stop_reason = reason
        self.scanner = None
        self._set_state("idle")
        label = {"completed": "Scan complete.", "stopped": "Scan stopped.",
                 "error": "Scan ended with an error."}.get(reason, "Scan finished.")
        self.status_var.set(f"{label} {len(self.results)} result(s) recorded. Use Export Report to save them.")
        if error:
            messagebox.showerror("Scan error", error, parent=self.root)

    def _clear_results(self, confirm: bool = True) -> None:
        if confirm and self.results and self.unexported and not messagebox.askyesno(
                "Clear results", "These results have not been exported. Clear them anyway?", parent=self.root):
            return
        self.tree.delete(*self.tree.get_children())
        self.results = []
        self.target_stats = {}
        self.row_count = 0
        self.unexported = False
        self.run_info = None
        self.progress.configure(value=0)
        self.counts_var.set("")
        if confirm:
            self.status_var.set("Results cleared.")

    def _sort_by(self, column: str) -> None:
        reverse = self.sort_reverse.get(column, False)
        items = [(self.tree.set(k, column), k) for k in self.tree.get_children("")]
        if column in NUMERIC_COLUMNS:
            def key(pair):
                text = pair[0].replace("<", "")
                try:
                    return (0, float(text) - (0.5 if pair[0].startswith("<") else 0))
                except ValueError:
                    return (1, 0.0)
        else:
            def key(pair):
                return pair[0].lower()
        items.sort(key=key, reverse=reverse)
        for pos, (_, k) in enumerate(items):
            self.tree.move(k, "", pos)
        self.sort_reverse[column] = not reverse
        for key_, heading, *_ in COLUMNS:
            arrow = (" ▼" if reverse else " ▲") if key_ == column else ""
            self.tree.heading(key_, text=heading + arrow)

    # ---------------------------------------------------------- files ------
    def _load_file(self) -> None:
        path = filedialog.askopenfilename(
            parent=self.root, title="Load target list",
            initialdir=self.settings.get("last_load_dir") or str(user_dir()),
            filetypes=[("Target lists", "*.txt *.csv *.xlsx *.xlsm"), ("Excel workbooks", "*.xlsx *.xlsm"),
                       ("Text files", "*.txt"), ("CSV files", "*.csv"), ("All files", "*.*")],
        )
        if not path:
            return
        is_workbook = Path(path).suffix.lower() in WORKBOOK_SUFFIXES
        try:
            entries = self._entries_from_workbook(Path(path)) if is_workbook else extract_targets_from_file(path)
        except OSError as exc:
            messagebox.showerror("Could not read file", str(exc), parent=self.root)
            return
        except Exception as exc:
            messagebox.showerror("Could not read workbook", f"{type(exc).__name__}: {exc}", parent=self.root)
            return
        if entries is None:
            return  # cancelled or nothing to load
        existing = self.targets_text.get("1.0", "end").strip()
        if existing:
            choice = messagebox.askyesnocancel(
                "Load targets", "Replace the current list?\n\nYes = replace\nNo = add to the end",
                parent=self.root)
            if choice is None:
                return
            if choice:
                self.targets_text.delete("1.0", "end")
            elif not self.targets_text.get("end-2c", "end-1c") == "\n":
                self.targets_text.insert("end", "\n")
        self.targets_text.insert("end", "\n".join(entries))
        self.settings["last_load_dir"] = str(Path(path).parent)
        if is_workbook:
            self.source_workbook = Path(path)
            self.settings["last_workbook"] = str(path)
            count = sum(1 for line in entries if line and not line.startswith("#"))
            self.status_var.set(f"Loaded {count} IP address(es) from {Path(path).name}.")
        else:
            self.status_var.set(f"Loaded {len(entries)} line(s) from {Path(path).name}.")

    def _entries_from_workbook(self, path: Path) -> list[str] | None:
        """Ask which sheets to use; return target lines with sheet headings and descriptions as comments."""
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        try:
            wmap = read_workbook_map(path)
        finally:
            self.root.config(cursor="")
        if wmap.total_ips == 0:
            messagebox.showinfo("No IP addresses", f"No IP addresses were found in {path.name}.", parent=self.root)
            return None
        picker = SheetPicker(self.root, wmap)
        picker.show()
        if not picker.result:
            return None
        lines: list[str] = []
        for name in picker.result:
            sheet = wmap.sheet(name)
            if lines:
                lines.append("")
            lines.append(f"# === {name} ===")
            for cell in sheet.ip_cells:
                note = f"{cell.coordinate} {cell.description}".strip()
                lines.append(f"{cell.ip:<16} # {note}")
        return lines

    def _update_workbook_colors(self) -> None:
        # Works without scan results too: then only an old-style legend is upgraded.
        default = self.source_workbook or (Path(self.settings["last_workbook"]) if self.settings.get("last_workbook") else None)
        path = filedialog.askopenfilename(
            parent=self.root, title="Choose the workbook to update",
            initialdir=str(default.parent) if default and default.parent.is_dir() else str(user_dir()),
            initialfile=default.name if default else "",
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        try:
            plan = plan_color_update(path, self.results)
        except Exception as exc:
            messagebox.showerror("Could not read workbook", f"{type(exc).__name__}: {exc}", parent=self.root)
            return
        finally:
            self.root.config(cursor="")
        self.settings["last_workbook"] = str(path)

        if not plan.has_work:
            reason = ("The workbook colors already match these results." if self.results else
                      "The workbook's legend is already up to date. Run a scan to update IP colors.")
            messagebox.showinfo("No changes needed", reason + "\n\n" + "\n".join(summary_lines(plan)),
                                parent=self.root)
            return
        dialog = ColorPreviewDialog(self.root, plan)
        dialog.show()
        result = dialog.result
        if result is None:
            return
        msg = f"Updated {result.cells_changed} IP cell color(s)"
        if result.legend_sheets:
            msg += f" and the legend on {result.legend_sheets} tab(s)"
        msg += "."
        if result.log_row:
            sheet, row = result.log_row.rsplit("!", 1)
            msg += f"\nAdded a revision-log entry on the '{sheet}' tab, row {row}."
        msg += f"\n\nSaved to:\n{result.output}"
        if result.backup:
            msg += f"\n\nBackup of the original:\n{result.backup}"
        self.status_var.set(f"Workbook updated: {result.cells_changed} cell(s) recolored in {result.output.name}.")
        if messagebox.askyesno("Workbook updated", msg + "\n\nOpen it now?", parent=self.root):
            try:
                os.startfile(result.output)  # type: ignore[attr-defined]
            except (AttributeError, OSError) as exc:
                messagebox.showerror("Could not open workbook", str(exc), parent=self.root)

    def _clear_targets(self) -> None:
        self.targets_text.delete("1.0", "end")

    def _export(self) -> None:
        if not self.results or self.run_info is None:
            messagebox.showinfo("Nothing to export", "Run a scan first.", parent=self.root)
            return
        fmt = self.format_var.get()
        spec = EXPORT_FORMATS[fmt]
        initial_dir = self.settings.get("last_export_dir") or ""
        if not initial_dir or not Path(initial_dir).is_dir():
            initial_dir = reports_dir()
            initial_dir.mkdir(parents=True, exist_ok=True)
        path = filedialog.asksaveasfilename(
            parent=self.root, title="Export report", initialdir=str(initial_dir),
            initialfile=default_report_name(spec.extension), defaultextension=spec.extension,
            filetypes=[(spec.description, f"*{spec.extension}"), ("All files", "*.*")],
        )
        if not path:
            return

        info = replace(self.run_info, delays_used=list(self.run_info.delays_used))
        if self.scanner is not None:
            info.ended = None
            info.stop_reason = "running"
            if not info.delays_used:
                info.delays_used.append(self.scanner.delay_seconds)
        try:
            export_report(fmt, path, list(self.results), info)
        except PermissionError:
            messagebox.showerror("Could not save report",
                                 f"Permission denied:\n{path}\n\nIf the file is open in Excel, close it and try again.",
                                 parent=self.root)
            return
        except Exception as exc:
            messagebox.showerror("Could not save report", f"{type(exc).__name__}: {exc}", parent=self.root)
            return

        self.settings["last_export_dir"] = str(Path(path).parent)
        self._save_settings()
        if self.scanner is None:
            self.unexported = False
        if messagebox.askyesno("Export complete", f"Report saved to:\n{path}\n\nOpen it now?", parent=self.root):
            try:
                os.startfile(path)  # type: ignore[attr-defined]  (Windows)
            except (AttributeError, OSError) as exc:
                messagebox.showerror("Could not open report", str(exc), parent=self.root)

    # -------------------------------------------------------- settings -----
    def _save_settings(self) -> None:
        s = self.settings
        for var, key, rng, cast in ((self.delay_var, "delay_seconds", DELAY_RANGE, float),
                                    (self.timeout_var, "timeout_ms", TIMEOUT_RANGE, int),
                                    (self.max_loops_var, "max_loops", LOOPS_RANGE, int)):
            try:
                value = _read_number(var, key, *rng, cast=cast)
                s[key] = int(value) if float(value).is_integer() else value
            except InputError:
                pass
        s["loop_enabled"] = bool(self.loop_var.get())
        s["export_format"] = self.format_var.get()
        try:
            if self.root.state() == "normal":
                s["geometry"] = self.root.geometry()
        except tk.TclError:
            pass
        save_settings(s)

    def _on_close(self) -> None:
        if self.scanner is not None:
            if not messagebox.askyesno("Exit Pinginator", "A scan is running. Stop it and exit?", parent=self.root):
                return
            self.scanner.stop()
        elif self.results and self.unexported:
            if not messagebox.askyesno("Exit Pinginator", "The results have not been exported. Exit anyway?",
                                       parent=self.root):
                return
        self._save_settings()
        self.root.destroy()


def main() -> None:
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass
        try:   # own taskbar button/icon instead of grouping under python.exe when run from source
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Pinginator")
        except (AttributeError, OSError):
            pass
    root = tk.Tk()
    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    PinginatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
