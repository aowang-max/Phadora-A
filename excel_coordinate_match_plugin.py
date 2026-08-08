# -*- coding: utf-8 -*-
"""Excel coordinate matching plugin for Phadora-A.

English-only UI. Supports coordinate matching between two coordinate/property
blocks from the same workbook or from different workbooks.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import numpy as np
import pandas as pd


APP_TITLE = "Excel Coordinate Matching Plugin"


@dataclass
class TableConfig:
    path: Optional[Path] = None
    sheets: tuple[str, ...] = ()
    sheet: str = ""
    data: Optional[pd.DataFrame] = None
    columns: tuple[str, ...] = ()


class ExcelCoordinateMatchPlugin:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title(APP_TITLE)
        self.root.geometry("1500x920")
        self.root.minsize(1180, 720)

        self.table_a = TableConfig()
        self.table_b = TableConfig()
        self.matches: Optional[pd.DataFrame] = None
        self.source_a_clean: Optional[pd.DataFrame] = None
        self.source_b_clean: Optional[pd.DataFrame] = None
        self.metadata: dict[str, Any] = {}

        self._build_variables()
        self._configure_style()
        self._build_ui()

    # ------------------------------------------------------------
    # UI
    # ------------------------------------------------------------
    def _build_variables(self) -> None:
        self.a_path_var = tk.StringVar(value="No workbook loaded")
        self.b_path_var = tk.StringVar(value="No workbook loaded")
        self.a_sheet_var = tk.StringVar(value="")
        self.b_sheet_var = tk.StringVar(value="")
        self.a_x_var = tk.StringVar(value="")
        self.a_y_var = tk.StringVar(value="")
        self.b_x_var = tk.StringVar(value="")
        self.b_y_var = tk.StringVar(value="")
        self.match_mode_var = tk.StringVar(value="One-to-one nearest")
        self.tolerance_var = tk.StringVar(value="Auto")
        self.include_unmatched_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="Load source A and source B to begin.")
        self.preview_count_var = tk.StringVar(value="No matches yet")

    def _configure_style(self) -> None:
        try:
            style = ttk.Style(self.root)
            style.theme_use("clam")
            self.root.configure(background="#F0F0F0")
            self.root.option_add("*Font", "{Segoe UI} 9")
            style.configure("TFrame", background="#F0F0F0")
            style.configure("Panel.TFrame", background="#F5F5F5")
            style.configure("TLabel", background="#F0F0F0", foreground="#202020")
            style.configure("Panel.TLabel", background="#F5F5F5", foreground="#202020")
            style.configure("Muted.TLabel", background="#F5F5F5", foreground="#606060")
            style.configure("TLabelframe", background="#F5F5F5", bordercolor="#BDBDBD", relief="groove")
            style.configure("TLabelframe.Label", background="#F5F5F5", font=("Segoe UI", 9, "bold"))
            style.configure("TButton", padding=(7, 3))
            style.configure("Accent.TButton", padding=(7, 3), font=("Segoe UI", 9, "bold"))
            style.configure("Treeview", rowheight=24, font=("Segoe UI", 9))
            style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        except tk.TclError:
            pass

    def _build_ui(self) -> None:
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=0)
        self.root.grid_columnconfigure(1, weight=1)

        left = ttk.Frame(self.root, style="Panel.TFrame", padding=8)
        left.grid(row=0, column=0, sticky="nsw")
        left.grid_columnconfigure(0, weight=1)

        right = ttk.Frame(self.root, style="TFrame", padding=8)
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_rowconfigure(1, weight=1)
        right.grid_columnconfigure(0, weight=1)

        row = 0
        self._build_source_panel(left, row, "1. Source A", "a")
        row += 1
        self._build_source_panel(left, row, "2. Source B", "b")
        row += 1
        self._build_settings_panel(left, row)
        row += 1
        self._build_action_panel(left, row)
        left.grid_rowconfigure(row + 1, weight=1)

        ttk.Label(
            right,
            text="Match preview",
            font=("Segoe UI", 11, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.preview_tree = ttk.Treeview(right, show="headings")
        self.preview_tree.grid(row=1, column=0, sticky="nsew")
        vbar = ttk.Scrollbar(right, orient="vertical", command=self.preview_tree.yview)
        hbar = ttk.Scrollbar(right, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        vbar.grid(row=1, column=1, sticky="ns")
        hbar.grid(row=2, column=0, sticky="ew")

        status = ttk.Frame(right, style="TFrame")
        status.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        status.columnconfigure(0, weight=1)
        ttk.Label(status, textvariable=self.preview_count_var).grid(row=0, column=0, sticky="w")
        ttk.Label(status, textvariable=self.status_var, foreground="#505050").grid(row=1, column=0, sticky="w", pady=(2, 0))

    def _build_source_panel(self, parent: ttk.Frame, row: int, title: str, tag: str) -> None:
        group = ttk.Labelframe(parent, text=f" {title} ", padding=7)
        group.grid(row=row, column=0, sticky="ew", pady=(0, 7))
        group.grid_columnconfigure(1, weight=1)

        path_var = self.a_path_var if tag == "a" else self.b_path_var
        sheet_var = self.a_sheet_var if tag == "a" else self.b_sheet_var
        x_var = self.a_x_var if tag == "a" else self.b_x_var
        y_var = self.a_y_var if tag == "a" else self.b_y_var

        ttk.Button(group, text="Load Excel / CSV", command=lambda: self.load_table(tag)).grid(
            row=0, column=0, columnspan=2, sticky="ew"
        )
        if tag == "b":
            ttk.Button(group, text="Use same workbook as Source A", command=self.copy_source_a_to_b).grid(
                row=1, column=0, columnspan=2, sticky="ew", pady=(4, 0)
            )
            label_row = 2
        else:
            label_row = 1
        ttk.Label(group, textvariable=path_var, style="Muted.TLabel", wraplength=360, justify="left").grid(
            row=label_row, column=0, columnspan=2, sticky="w", pady=(5, 4)
        )

        r = label_row + 1
        ttk.Label(group, text="Worksheet", style="Panel.TLabel").grid(row=r, column=0, sticky="w", padx=(0, 6))
        sheet_combo = ttk.Combobox(group, textvariable=sheet_var, state="readonly", width=25)
        sheet_combo.grid(row=r, column=1, sticky="ew")
        sheet_combo.bind("<<ComboboxSelected>>", lambda _e=None, t=tag: self.on_sheet_changed(t))
        if tag == "a":
            self.a_sheet_combo = sheet_combo
        else:
            self.b_sheet_combo = sheet_combo

        r += 1
        ttk.Label(group, text="X column", style="Panel.TLabel").grid(row=r, column=0, sticky="w", pady=(4, 0), padx=(0, 6))
        x_combo = ttk.Combobox(group, textvariable=x_var, state="readonly", width=25)
        x_combo.grid(row=r, column=1, sticky="ew", pady=(4, 0))
        r += 1
        ttk.Label(group, text="Y column", style="Panel.TLabel").grid(row=r, column=0, sticky="w", pady=(4, 0), padx=(0, 6))
        y_combo = ttk.Combobox(group, textvariable=y_var, state="readonly", width=25)
        y_combo.grid(row=r, column=1, sticky="ew", pady=(4, 0))
        if tag == "a":
            self.a_x_combo = x_combo
            self.a_y_combo = y_combo
        else:
            self.b_x_combo = x_combo
            self.b_y_combo = y_combo

        r += 1
        ttk.Label(group, text="Performance columns", style="Panel.TLabel").grid(row=r, column=0, columnspan=2, sticky="w", pady=(6, 2))
        listbox = tk.Listbox(group, height=7, selectmode="extended", exportselection=False, activestyle="none")
        listbox.grid(row=r + 1, column=0, columnspan=2, sticky="ew")
        scroll = ttk.Scrollbar(group, orient="vertical", command=listbox.yview)
        listbox.configure(yscrollcommand=scroll.set)
        scroll.grid(row=r + 1, column=2, sticky="ns")
        if tag == "a":
            self.a_perf_listbox = listbox
        else:
            self.b_perf_listbox = listbox

    def _build_settings_panel(self, parent: ttk.Frame, row: int) -> None:
        group = ttk.Labelframe(parent, text=" 3. Matching settings ", padding=7)
        group.grid(row=row, column=0, sticky="ew", pady=(0, 7))
        group.grid_columnconfigure(1, weight=1)

        ttk.Label(group, text="Mode", style="Panel.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
        mode = ttk.Combobox(group, textvariable=self.match_mode_var, state="readonly", values=("One-to-one nearest", "One-to-many within tolerance"), width=25)
        mode.grid(row=0, column=1, sticky="ew")

        ttk.Label(group, text="Tolerance", style="Panel.TLabel").grid(row=1, column=0, sticky="w", pady=(5, 0), padx=(0, 6))
        tol = ttk.Entry(group, textvariable=self.tolerance_var, width=18)
        tol.grid(row=1, column=1, sticky="ew", pady=(5, 0))
        ttk.Label(group, text="Use a number in coordinate units, or Auto.", style="Muted.TLabel", wraplength=360).grid(row=2, column=0, columnspan=2, sticky="w", pady=(3, 0))

        ttk.Checkbutton(group, text="Include unmatched Source A rows", variable=self.include_unmatched_var).grid(row=3, column=0, columnspan=2, sticky="w", pady=(5, 0))

    def _build_action_panel(self, parent: ttk.Frame, row: int) -> None:
        group = ttk.Labelframe(parent, text=" 4. Preview and export ", padding=7)
        group.grid(row=row, column=0, sticky="ew")
        group.grid_columnconfigure(0, weight=1)
        ttk.Button(group, text="Preview match", style="Accent.TButton", command=self.preview_match).grid(row=0, column=0, sticky="ew")
        ttk.Button(group, text="Export matched Excel", command=self.export_match).grid(row=1, column=0, sticky="ew", pady=(5, 0))
        ttk.Label(
            group,
            text=(
                "Same workbook example: load the same Excel for Source A and Source B, "
                "then choose B/C as Source A coordinates and N/O as Source B coordinates."
            ),
            style="Muted.TLabel",
            wraplength=360,
            justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(7, 0))

    # ------------------------------------------------------------
    # Loading and column selection
    # ------------------------------------------------------------
    def load_table(self, tag: str) -> None:
        path_str = filedialog.askopenfilename(
            parent=self.root,
            title=f"Load Source {tag.upper()} Excel / CSV",
            filetypes=(
                ("Excel / CSV", "*.xlsx *.xlsm *.csv"),
                ("Excel workbooks", "*.xlsx *.xlsm"),
                ("CSV files", "*.csv"),
                ("All files", "*.*"),
            ),
        )
        if not path_str:
            return
        try:
            self._load_table_path(tag, Path(path_str))
        except Exception as exc:
            traceback.print_exc()
            messagebox.showerror("Load failed", str(exc), parent=self.root)

    def _load_table_path(self, tag: str, path: Path, sheet: Optional[str] = None) -> None:
        cfg = self.table_a if tag == "a" else self.table_b
        cfg.path = path
        suffix = path.suffix.lower()
        if suffix == ".csv":
            cfg.sheets = ("CSV",)
            cfg.sheet = "CSV"
        elif suffix in {".xlsx", ".xlsm"}:
            excel = pd.ExcelFile(path)
            cfg.sheets = tuple(str(s) for s in excel.sheet_names)
            cfg.sheet = sheet if sheet in cfg.sheets else (cfg.sheets[0] if cfg.sheets else "")
        else:
            raise ValueError("Only .xlsx, .xlsm, and .csv files are supported.")
        self._refresh_sheet_combo(tag)
        self._read_current_sheet(tag)
        self.status_var.set(f"Loaded Source {tag.upper()}: {path.name}")

    def copy_source_a_to_b(self) -> None:
        if self.table_a.path is None:
            messagebox.showwarning("No Source A", "Load Source A first.", parent=self.root)
            return
        try:
            self._load_table_path("b", self.table_a.path, self.a_sheet_var.get())
        except Exception as exc:
            traceback.print_exc()
            messagebox.showerror("Copy failed", str(exc), parent=self.root)

    def _refresh_sheet_combo(self, tag: str) -> None:
        cfg = self.table_a if tag == "a" else self.table_b
        combo = self.a_sheet_combo if tag == "a" else self.b_sheet_combo
        var = self.a_sheet_var if tag == "a" else self.b_sheet_var
        label = self.a_path_var if tag == "a" else self.b_path_var
        combo.configure(values=cfg.sheets)
        var.set(cfg.sheet)
        label.set(str(cfg.path) if cfg.path else "No workbook loaded")

    def on_sheet_changed(self, tag: str) -> None:
        cfg = self.table_a if tag == "a" else self.table_b
        sheet_var = self.a_sheet_var if tag == "a" else self.b_sheet_var
        cfg.sheet = sheet_var.get().strip()
        try:
            self._read_current_sheet(tag)
        except Exception as exc:
            traceback.print_exc()
            messagebox.showerror("Worksheet read failed", str(exc), parent=self.root)

    def _read_current_sheet(self, tag: str) -> None:
        cfg = self.table_a if tag == "a" else self.table_b
        if cfg.path is None:
            return
        if cfg.path.suffix.lower() == ".csv":
            df = pd.read_csv(cfg.path)
        else:
            df = pd.read_excel(cfg.path, sheet_name=cfg.sheet)
        df.columns = [str(c) for c in df.columns]
        cfg.data = df
        cfg.columns = tuple(df.columns)
        self._refresh_column_widgets(tag)

    def _refresh_column_widgets(self, tag: str) -> None:
        cfg = self.table_a if tag == "a" else self.table_b
        columns = list(cfg.columns)
        x_var, y_var = (self.a_x_var, self.a_y_var) if tag == "a" else (self.b_x_var, self.b_y_var)
        x_combo, y_combo = (self.a_x_combo, self.a_y_combo) if tag == "a" else (self.b_x_combo, self.b_y_combo)
        listbox = self.a_perf_listbox if tag == "a" else self.b_perf_listbox
        x_combo.configure(values=columns)
        y_combo.configure(values=columns)
        x_default = self._guess_column(columns, ("x", "x coordinate", "x_coord", "coordx", "pos x"), 0)
        y_default = self._guess_column(columns, ("y", "z", "y coordinate", "z coordinate", "y_coord", "z_coord", "coordy", "coordz", "pos y", "pos z"), 1)
        x_var.set(x_default)
        y_var.set(y_default)
        listbox.delete(0, "end")
        for col in columns:
            listbox.insert("end", col)
        # Select likely performance columns by default: all non-coordinate columns.
        for idx, col in enumerate(columns):
            if col not in {x_default, y_default}:
                listbox.selection_set(idx)

    @staticmethod
    def _guess_column(columns: list[str], candidates: tuple[str, ...], fallback_index: int) -> str:
        cleaned = {c: "".join(ch for ch in c.casefold() if ch.isalnum()) for c in columns}
        candidate_clean = ["".join(ch for ch in c.casefold() if ch.isalnum()) for c in candidates]
        for cand in candidate_clean:
            for original, value in cleaned.items():
                if value == cand:
                    return original
        for cand in candidate_clean:
            for original, value in cleaned.items():
                if cand and cand in value:
                    return original
        return columns[min(fallback_index, max(len(columns) - 1, 0))] if columns else ""

    def _selected_performance_columns(self, tag: str) -> list[str]:
        listbox = self.a_perf_listbox if tag == "a" else self.b_perf_listbox
        cfg = self.table_a if tag == "a" else self.table_b
        cols = list(cfg.columns)
        selected = [cols[int(i)] for i in listbox.curselection()]
        coord_cols = {self.a_x_var.get(), self.a_y_var.get()} if tag == "a" else {self.b_x_var.get(), self.b_y_var.get()}
        return [c for c in selected if c not in coord_cols]

    # ------------------------------------------------------------
    # Matching logic
    # ------------------------------------------------------------
    def _clean_source(self, tag: str) -> pd.DataFrame:
        cfg = self.table_a if tag == "a" else self.table_b
        if cfg.data is None:
            raise RuntimeError(f"Source {tag.upper()} has not been loaded.")
        x_col = self.a_x_var.get() if tag == "a" else self.b_x_var.get()
        y_col = self.a_y_var.get() if tag == "a" else self.b_y_var.get()
        perf_cols = self._selected_performance_columns(tag)
        if x_col not in cfg.data.columns or y_col not in cfg.data.columns:
            raise RuntimeError(f"Choose valid X/Y columns for Source {tag.upper()}.")
        df = cfg.data.copy()
        out = pd.DataFrame()
        out[f"{tag}_source_row"] = np.arange(2, 2 + len(df), dtype=int)
        out[f"{tag}_x"] = pd.to_numeric(df[x_col], errors="coerce")
        out[f"{tag}_y"] = pd.to_numeric(df[y_col], errors="coerce")
        for col in perf_cols:
            out[f"{tag}_{col}"] = df[col]
        out = out.dropna(subset=[f"{tag}_x", f"{tag}_y"]).reset_index(drop=True)
        if out.empty:
            raise ValueError(f"Source {tag.upper()} has no valid numeric coordinate pairs.")
        out[f"{tag}_index"] = np.arange(len(out), dtype=int)
        # Move index columns to the front.
        front = [f"{tag}_index", f"{tag}_source_row", f"{tag}_x", f"{tag}_y"]
        return out[front + [c for c in out.columns if c not in front]]

    def _parse_tolerance(self, b: pd.DataFrame) -> float:
        text = self.tolerance_var.get().strip()
        if text.casefold() != "auto":
            value = float(text)
            if not np.isfinite(value) or value < 0:
                raise ValueError("Tolerance must be a non-negative number or Auto.")
            return value
        coords = b[["b_x", "b_y"]].to_numpy(float)
        if len(coords) < 2:
            return 0.0
        nearest: list[float] = []
        for i, p in enumerate(coords):
            d = np.sqrt(np.sum((coords - p) ** 2, axis=1))
            d[i] = np.inf
            value = float(np.min(d))
            if np.isfinite(value):
                nearest.append(value)
        if not nearest:
            return 0.0
        return float(np.median(nearest) * 0.75)

    def calculate_matches(self) -> pd.DataFrame:
        a = self._clean_source("a")
        b = self._clean_source("b")
        tol = self._parse_tolerance(b)
        mode = self.match_mode_var.get()
        include_unmatched = bool(self.include_unmatched_var.get())

        a_coords = a[["a_x", "a_y"]].to_numpy(float)
        b_coords = b[["b_x", "b_y"]].to_numpy(float)
        records: list[pd.Series] = []
        match_rows: list[dict[str, Any]] = []

        if mode == "One-to-one nearest":
            candidate_pairs: list[tuple[float, int, int]] = []
            for ai, point in enumerate(a_coords):
                distances = np.sqrt(np.sum((b_coords - point) ** 2, axis=1))
                within = np.flatnonzero(distances <= tol)
                for bi in within:
                    candidate_pairs.append((float(distances[bi]), ai, int(bi)))
            candidate_pairs.sort(key=lambda item: item[0])
            used_a: set[int] = set()
            used_b: set[int] = set()
            for dist, ai, bi in candidate_pairs:
                if ai in used_a or bi in used_b:
                    continue
                used_a.add(ai)
                used_b.add(bi)
                row = {**a.iloc[ai].to_dict(), **b.iloc[bi].to_dict(), "match_distance": dist, "match_status": "matched"}
                match_rows.append(row)
            if include_unmatched:
                for ai in range(len(a)):
                    if ai not in used_a:
                        row = a.iloc[ai].to_dict()
                        for col in b.columns:
                            row[col] = np.nan
                        row["match_distance"] = np.nan
                        row["match_status"] = "unmatched_a"
                        match_rows.append(row)
        else:
            for ai, point in enumerate(a_coords):
                distances = np.sqrt(np.sum((b_coords - point) ** 2, axis=1))
                within = np.flatnonzero(distances <= tol)
                if len(within) == 0 and include_unmatched:
                    row = a.iloc[ai].to_dict()
                    for col in b.columns:
                        row[col] = np.nan
                    row["match_distance"] = np.nan
                    row["match_status"] = "unmatched_a"
                    match_rows.append(row)
                for bi in within:
                    row = {**a.iloc[ai].to_dict(), **b.iloc[int(bi)].to_dict(), "match_distance": float(distances[int(bi)]), "match_status": "matched"}
                    match_rows.append(row)

        result = pd.DataFrame(match_rows)
        if not result.empty:
            first = ["match_status", "match_distance", "a_index", "a_source_row", "a_x", "a_y", "b_index", "b_source_row", "b_x", "b_y"]
            result = result[[c for c in first if c in result.columns] + [c for c in result.columns if c not in first]]
        self.matches = result
        self.source_a_clean = a
        self.source_b_clean = b
        self.metadata = {
            "source_a_file": str(self.table_a.path or ""),
            "source_a_sheet": self.a_sheet_var.get(),
            "source_a_x_column": self.a_x_var.get(),
            "source_a_y_column": self.a_y_var.get(),
            "source_a_performance_columns": ", ".join(self._selected_performance_columns("a")),
            "source_b_file": str(self.table_b.path or ""),
            "source_b_sheet": self.b_sheet_var.get(),
            "source_b_x_column": self.b_x_var.get(),
            "source_b_y_column": self.b_y_var.get(),
            "source_b_performance_columns": ", ".join(self._selected_performance_columns("b")),
            "match_mode": mode,
            "tolerance_used": tol,
            "include_unmatched_source_a_rows": include_unmatched,
            "source_a_valid_points": int(len(a)),
            "source_b_valid_points": int(len(b)),
            "output_rows": int(len(result)),
            "matched_rows": int((result.get("match_status") == "matched").sum()) if not result.empty else 0,
        }
        return result

    def preview_match(self) -> None:
        try:
            result = self.calculate_matches()
            self._show_dataframe_preview(result)
            matched = self.metadata.get("matched_rows", 0)
            total = self.metadata.get("output_rows", 0)
            self.preview_count_var.set(f"Preview rows: {total}; matched rows: {matched}; tolerance: {self.metadata.get('tolerance_used'):.6g}")
            self.status_var.set("Match preview updated.")
        except Exception as exc:
            traceback.print_exc()
            messagebox.showerror("Match failed", str(exc), parent=self.root)
            self.status_var.set("Match failed. Review selected files, columns, and tolerance.")

    def _show_dataframe_preview(self, df: pd.DataFrame) -> None:
        self.preview_tree.delete(*self.preview_tree.get_children())
        if df is None or df.empty:
            self.preview_tree.configure(columns=[])
            return
        display = df.head(500).copy()
        cols = list(display.columns)
        self.preview_tree.configure(columns=cols)
        for col in cols:
            width = max(90, min(180, 8 * len(str(col)) + 30))
            self.preview_tree.heading(col, text=str(col))
            self.preview_tree.column(col, width=width, stretch=False)
        for _, row in display.iterrows():
            values = []
            for col in cols:
                value = row[col]
                if pd.isna(value):
                    values.append("")
                elif isinstance(value, float):
                    values.append(f"{value:.8g}")
                else:
                    values.append(str(value))
            self.preview_tree.insert("", "end", values=values)

    def export_match(self) -> None:
        try:
            result = self.calculate_matches()
            if result.empty:
                messagebox.showwarning("No output", "No matched or unmatched rows are available to export.", parent=self.root)
                return
            default = "coordinate_matched_properties.xlsx"
            path_str = filedialog.asksaveasfilename(
                parent=self.root,
                title="Export matched coordinate properties",
                defaultextension=".xlsx",
                initialfile=default,
                filetypes=(("Excel workbook", "*.xlsx"), ("All files", "*.*")),
            )
            if not path_str:
                return
            path = Path(path_str)
            metadata_df = pd.DataFrame([{"Parameter": k, "Value": v} for k, v in self.metadata.items()])
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                result.to_excel(writer, sheet_name="Matches", index=False)
                if self.source_a_clean is not None:
                    self.source_a_clean.to_excel(writer, sheet_name="SourceA_Clean", index=False)
                if self.source_b_clean is not None:
                    self.source_b_clean.to_excel(writer, sheet_name="SourceB_Clean", index=False)
                metadata_df.to_excel(writer, sheet_name="Metadata", index=False)
            self.status_var.set(f"Exported: {path}")
            self.preview_count_var.set(f"Exported {len(result)} rows to {path.name}")
            messagebox.showinfo("Export complete", f"Saved to:\n{path}", parent=self.root)
        except Exception as exc:
            traceback.print_exc()
            messagebox.showerror("Export failed", str(exc), parent=self.root)

    def run(self) -> int:
        self.root.mainloop()
        return 0


def main() -> int:
    app = ExcelCoordinateMatchPlugin()
    return app.run()


if __name__ == "__main__":
    raise SystemExit(main())
