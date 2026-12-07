"""Modal dialogs: workbook sheet picker and the workbook color-update preview."""

from __future__ import annotations

import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .workbook_colorizer import (ApplyResult, ColorPlan, WorkbookLockedError, WorkbookUpdateError,
                                 apply_color_plan, backup_path_for, default_copy_path, summary_lines)
from .workbook_map import GREEN, RED, WHITE, YELLOW, WorkbookMap

_STATE_BG = {GREEN: "#d9f2d0", YELLOW: "#ffff66", RED: "#ffc7ce", WHITE: "#ffffff"}


def _fmt_version(value) -> str:
    """1.2000000000000002 -> '1.2'; 1 -> '1'; text as is."""
    if isinstance(value, float):
        return f"{value:.10g}"
    return "" if value is None else str(value)


class _Modal(tk.Toplevel):
    def __init__(self, parent: tk.Misc, title: str) -> None:
        super().__init__(parent)
        self.title(title)
        self.transient(parent)
        self.resizable(True, True)
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.bind("<Escape>", lambda _e: self.destroy())

    def show(self) -> None:
        self.update_idletasks()
        parent = self.master
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - self.winfo_width()) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - self.winfo_height()) // 3)
        self.geometry(f"+{x}+{y}")
        self.grab_set()
        self.focus_set()
        self.wait_window()


class SheetPicker(_Modal):
    """Choose which sheets of a workbook to load targets from. ``result`` is a list of names or None."""

    def __init__(self, parent: tk.Misc, wmap: WorkbookMap) -> None:
        super().__init__(parent, "Load targets from workbook")
        self.result: list[str] | None = None
        frm = ttk.Frame(self, padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=wmap.path.name, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(frm, text="Select the sheets to load IP addresses from:").pack(anchor="w", pady=(4, 8))

        self.vars: dict[str, tk.BooleanVar] = {}
        box = ttk.Frame(frm)
        box.pack(fill="both", expand=True)
        for sheet in wmap.sheets:
            count = len(sheet.ip_cells)
            var = tk.BooleanVar(value=count > 0)
            cb = ttk.Checkbutton(box, text=f"{sheet.name}   ({count} IP{'s' if count != 1 else ''})", variable=var)
            if count == 0:
                cb.state(["disabled"])
            cb.pack(anchor="w", pady=1)
            self.vars[sheet.name] = var

        sel = ttk.Frame(frm)
        sel.pack(fill="x", pady=(10, 0))
        ttk.Button(sel, text="Select all", command=lambda: self._set_all(True)).pack(side="left")
        ttk.Button(sel, text="Select none", command=lambda: self._set_all(False)).pack(side="left", padx=6)
        self.wmap = wmap

        btns = ttk.Frame(frm)
        btns.pack(fill="x", pady=(14, 0))
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(btns, text="Load", command=self._ok).pack(side="right", padx=6)
        self.bind("<Return>", lambda _e: self._ok())

    def _set_all(self, value: bool) -> None:
        for sheet in self.wmap.sheets:
            if sheet.ip_cells:
                self.vars[sheet.name].set(value)

    def _ok(self) -> None:
        chosen = [name for name, var in self.vars.items() if var.get()]
        if not chosen:
            messagebox.showinfo("No sheets selected", "Select at least one sheet.", parent=self)
            return
        self.result = chosen
        self.destroy()


class ColorPreviewDialog(_Modal):
    """Shows what will change, asks how to save, and applies. ``result`` is an ApplyResult or None."""

    def __init__(self, parent: tk.Misc, plan: ColorPlan) -> None:
        super().__init__(parent, "Update Workbook Colors")
        self.plan = plan
        self.result: ApplyResult | None = None
        src = Path(plan.workbook)
        self.minsize(760, 580)

        frm = ttk.Frame(self, padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(3, weight=1)

        ttk.Label(frm, text=f"Workbook: {src}", wraplength=900).grid(row=0, column=0, sticky="w")
        headline = f"{len(plan.changes)} IP cell(s) will change color"
        if plan.legend_sheets:
            headline += f" and the legend will be updated on {len(plan.legend_sheets)} tab(s)"
        rest = (" Apart from the revision-log entry below, nothing else in the workbook is modified."
                if plan.rev_log is not None else " Nothing else in the workbook is modified.")
        head = ttk.Frame(frm)
        head.grid(row=1, column=0, sticky="ew", pady=(8, 4))
        ttk.Label(head, text=headline + "." + rest, font=("Segoe UI", 10, "bold"),
                  wraplength=900).pack(anchor="w")
        for warning in plan.warnings:
            ttk.Label(head, text="⚠ " + warning, foreground="#b00020", font=("Segoe UI", 9, "bold"),
                      wraplength=900).pack(anchor="w", pady=(4, 0))

        lines = summary_lines(plan)
        summary = tk.Text(frm, height=min(len(lines), 10), wrap="word", relief="flat",
                          background=self.cget("background"), font=("Segoe UI", 9))
        summary.insert("1.0", "\n".join(lines))
        summary.configure(state="disabled")
        summary.grid(row=2, column=0, sticky="ew")

        tf = ttk.Frame(frm)
        tf.grid(row=3, column=0, sticky="nsew", pady=(8, 0))
        tf.columnconfigure(0, weight=1)
        tf.rowconfigure(0, weight=1)
        cols = (("sheet", "Sheet", 120), ("cell", "Cell", 55), ("ip", "IP Address", 120),
                ("desc", "Description", 230), ("from", "From", 80), ("to", "To", 80), ("why", "Why", 110))
        tree = ttk.Treeview(tf, columns=[c[0] for c in cols], show="headings", height=12)
        for key, heading, width in cols:
            tree.heading(key, text=heading)
            tree.column(key, width=width, stretch=key == "desc")
        for state, bg in _STATE_BG.items():
            tree.tag_configure(state, background=bg)
        for ch in plan.changes:
            tree.insert("", "end", tags=(ch.new_state,), values=(
                ch.sheet, ch.coordinate, ch.ip, ch.description, ch.old_state, ch.new_state, ch.reason))
        ys = ttk.Scrollbar(tf, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=ys.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")

        self.log_var = tk.BooleanVar(value=plan.rev_log is not None)
        if plan.rev_log is not None:
            log = plan.rev_log
            lf = ttk.LabelFrame(frm, text="Revision log", padding=8)
            lf.grid(row=4, column=0, sticky="ew", pady=(10, 0))
            lf.columnconfigure(0, weight=1)
            ttk.Checkbutton(lf, text=f"Add an entry to the '{log.sheet}' tab (row {log.next_row})",
                            variable=self.log_var).grid(row=0, column=0, sticky="w")
            version = _fmt_version(log.last_version) if log.ver_col else ""
            parts = [p for p in (version, date.today().isoformat(), plan.log_entry_text()) if p]
            ttk.Label(lf, text="   " + "  |  ".join(parts), foreground="#444",
                      wraplength=880).grid(row=1, column=0, sticky="w", pady=(4, 0))

        save = ttk.LabelFrame(frm, text="Save", padding=8)
        save.grid(row=5, column=0, sticky="ew", pady=(10, 0))
        save.columnconfigure(1, weight=1)
        self.mode = tk.StringVar(value="copy")
        self.copy_path = tk.StringVar(value=str(default_copy_path(src)))
        ttk.Radiobutton(save, text="Save as a new copy:", variable=self.mode, value="copy",
                        command=self._mode_changed).grid(row=0, column=0, sticky="w")
        self.path_entry = ttk.Entry(save, textvariable=self.copy_path)
        self.path_entry.grid(row=0, column=1, sticky="ew", padx=6)
        self.browse_btn = ttk.Button(save, text="Browse…", command=self._browse)
        self.browse_btn.grid(row=0, column=2)
        ttk.Radiobutton(save, text="Overwrite the original", variable=self.mode, value="overwrite",
                        command=self._mode_changed).grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Label(save, text=f"(a backup is saved first as {backup_path_for(src).name})",
                  foreground="#666").grid(row=1, column=1, columnspan=2, sticky="w", padx=6, pady=(6, 0))

        btns = ttk.Frame(frm)
        btns.grid(row=6, column=0, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="Apply", command=self._apply).pack(side="left")
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="left", padx=(6, 0))

    def _mode_changed(self) -> None:
        state = ["!disabled"] if self.mode.get() == "copy" else ["disabled"]
        self.path_entry.state(state)
        self.browse_btn.state(state)

    def _browse(self) -> None:
        current = Path(self.copy_path.get() or default_copy_path(Path(self.plan.workbook)))
        suffix = Path(self.plan.workbook).suffix
        path = filedialog.asksaveasfilename(
            parent=self, title="Save updated workbook as", initialdir=str(current.parent),
            initialfile=current.name, defaultextension=suffix,
            filetypes=[("Excel workbook", f"*{suffix}"), ("All files", "*.*")])
        if path:
            self.copy_path.set(path)

    def _apply(self) -> None:
        src = Path(self.plan.workbook)
        overwrite = self.mode.get() == "overwrite"
        if self.plan.warnings and not messagebox.askyesno(
                "Apply anyway?", "\n\n".join(self.plan.warnings) + "\n\nApply these changes anyway?",
                icon="warning", default="no", parent=self):
            return
        if overwrite:
            if not messagebox.askyesno(
                    "Overwrite original",
                    f"Overwrite {src.name}?\n\nA backup copy is saved first as {backup_path_for(src).name}.",
                    parent=self):
                return
            output = src
        else:
            text = self.copy_path.get().strip()
            if not text:
                messagebox.showerror("No file name", "Enter a file name for the new copy.", parent=self)
                return
            output = Path(text)
            if output.suffix.lower() != src.suffix.lower():
                output = output.with_name(output.name + src.suffix)
            if output.exists() and output.resolve() != src.resolve() and not messagebox.askyesno(
                    "Replace file", f"{output.name} already exists. Replace it?", parent=self):
                return
        try:
            self.config(cursor="watch")
            self.update_idletasks()
            self.result = apply_color_plan(self.plan, output, overwrite=overwrite, log_entry=self.log_var.get())
        except WorkbookLockedError as exc:
            messagebox.showerror("Workbook is open", str(exc), parent=self)
            return
        except WorkbookUpdateError as exc:
            messagebox.showerror("Could not update workbook", str(exc), parent=self)
            return
        except PermissionError as exc:
            messagebox.showerror("Could not update workbook",
                                 f"Permission denied:\n{exc.filename or output}\n\n"
                                 "If the file is open in Excel, close it and try again.", parent=self)
            return
        except Exception as exc:
            messagebox.showerror("Could not update workbook", f"{type(exc).__name__}: {exc}", parent=self)
            return
        finally:
            try:
                self.config(cursor="")
            except tk.TclError:
                pass
        self.destroy()
