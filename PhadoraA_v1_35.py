from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any, Iterable
import os
import re
import shutil
import subprocess
import sys

# Early plugin entry point. This must run before the main application selects
# Matplotlib's TkAgg backend, because the coordinate-refine plugin uses PySide6
# and the QtAgg canvas.
COORD_REFINE_PLUGIN_ARG = "--coord-refine-plugin"
EXCEL_MATCH_PLUGIN_ARG = "--excel-coordinate-match-plugin"
if COORD_REFINE_PLUGIN_ARG in sys.argv:
    from coordination_refine_plugin import main as _coord_refine_plugin_main
    raise SystemExit(_coord_refine_plugin_main())
if EXCEL_MATCH_PLUGIN_ARG in sys.argv:
    from excel_coordinate_match_plugin import main as _excel_match_plugin_main
    raise SystemExit(_excel_match_plugin_main())

import tkinter as tk
import ctypes
from tkinter import filedialog, messagebox, simpledialog, ttk

import matplotlib

# TkAgg is required because Matplotlib figures are embedded in this Tk desktop UI.
matplotlib.use("TkAgg")
matplotlib.rcParams["savefig.dpi"] = 600
matplotlib.rcParams["figure.dpi"] = 144
matplotlib.rcParams["font.family"] = ["Times New Roman", "DejaVu Serif"]
matplotlib.rcParams["axes.unicode_minus"] = False

import matplotlib.pyplot as plt
from matplotlib.backend_bases import MouseButton
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.collections import PatchCollection
from matplotlib.colors import Normalize, to_hex, to_rgba
from matplotlib.cm import ScalarMappable
from matplotlib.figure import Figure
from matplotlib.patches import Rectangle
from matplotlib.tri import LinearTriInterpolator, Triangulation
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

try:
    from scipy.optimize import curve_fit
except ImportError:  # Graceful runtime message when the fitting dependency is unavailable.
    curve_fit = None


# =========================================================
# Windows HiDPI / 2K display support
# =========================================================

def enable_windows_hidpi_awareness() -> None:
    """Enable native per-monitor DPI rendering before the Tk root is created."""
    if not sys.platform.startswith("win"):
        return
    try:
        # Windows 10/11: Per-Monitor DPI Awareness V2.
        ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
        return
    except Exception:
        pass
    try:
        # Windows 8.1 fallback.
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        return
    except Exception:
        pass
    try:
        # Legacy fallback.
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def configure_tk_hidpi(root: tk.Tk) -> None:
    """Scale Tk widgets from the active monitor DPI without double scaling."""
    try:
        pixels_per_inch = float(root.winfo_fpixels("1i"))
        scaling = max(1.0, min(2.5, pixels_per_inch / 72.0))
        root.tk.call("tk", "scaling", scaling)
    except Exception:
        pass


enable_windows_hidpi_awareness()

# =========================================================
# Application configuration
# =========================================================

APP_NAME = "Phadora-A v1.35"
APP_SUBTITLE = ""
APP_ICON_PNG = "phadora_a_phd_logo.png"
APP_ICON_HEADER_PNG = "phadora_a_phd_logo_48.png"
APP_ICON_ICO = "phadora_a_phd_logo.ico"
EDITED_FILE_SUFFIX = "_cluster_edited"


def app_resource_path(filename: str) -> Path:
    """Return a resource path that works both in source mode and PyInstaller one-file EXE mode."""
    bundle_dir = getattr(sys, "_MEIPASS", None)
    if bundle_dir:
        return Path(bundle_dir) / filename
    return Path(__file__).resolve().parent / filename

# Phase/cluster Excel layout. Positions are one-based Excel column positions.
SHEET_NAME = 0
EXCEL_HAS_HEADER = True
DAT_FILENAME_COLUMN = 1
X_COLUMN = 2
Y_COLUMN = 3
CLUSTER_COLUMN = 4

# Input and output behaviour.
PREFER_EXISTING_EDITED_FILE = True
DAT_SKIPROWS = 0

# Map labels.
PHASE_X_AXIS_LABEL = "X coordinate"
PHASE_Y_AXIS_LABEL = "Y coordinate"
PROPERTY_X_AXIS_LABEL = "X coordinate"
PROPERTY_Y_AXIS_LABEL = "Y coordinate"

# Interaction and map appearance.
FOREGROUND_POINT_SIZE = 44
SELECTED_POINT_SIZE = 134
PROPERTY_SELECTED_POINT_SIZE = 144
BACKGROUND_LIGHTENING = 0.76
PICK_RADIUS_PIXELS = 12
DRAG_THRESHOLD_PIXELS = 5

# XRD plot appearance.
XRD_LINEWIDTH = 1.05
XRD_ALPHA = 0.95
MULTI_XRD_CLUSTER_FAMILIES = (
    "Blues", "Reds", "Greens", "Purples", "Oranges",
    "BuGn", "PuRd", "YlOrBr", "GnBu", "Greys",
)
PROPERTY_COLORMAP = "viridis"

# Unified neutral-grey UI palette. All panels, labels, entries, toolbars, and
# embedded figures deliberately use the same restrained grey family.
APP_BACKGROUND = "#F0F0F0"
PANEL_BACKGROUND = "#F0F0F0"
PLOT_BACKGROUND = "#F7F7F7"
TEXT_COLOR = "#111111"
MUTED_TEXT_COLOR = "#555555"
ACCENT_COLOR = "#E7E7E7"
ACCENT_DARK_COLOR = "#DADADA"
BORDER_COLOR = "#777777"
DANGER_COLOR = "#9E2F2F"

# Phase-to-property nearest-neighbour matching. The automatic recommendation is
# derived from the median nearest-neighbour pitch of the property coordinates.
MATCH_TOLERANCE_RECOMMENDED_FACTOR = 0.75

# Property-map interpolation. Matplotlib triangulation is masked at long edges,
# so colours are interpolated only inside the automatically detected data boundary.
PROPERTY_INTERPOLATION_ALPHA = 0.42
PROPERTY_BOUNDARY_EDGE_FACTOR = 2.75
PROPERTY_INTERPOLATION_BASE_RESOLUTION = 220
PROPERTY_INTERPOLATION_MIN_RESOLUTION = 120
PROPERTY_INTERPOLATION_MAX_RESOLUTION = 360

# Lattice-parameter analysis. XRD peak positions are fitted with a local
# linear background and a pseudo-Voigt peak profile.
DEFAULT_XRAY_WAVELENGTH_ANGSTROM = 1.5406
LATTICE_PEAK_COUNT_MIN = 1
LATTICE_PEAK_COUNT_MAX = 12
LATTICE_EDGE_BASELINE_FRACTION = 0.10
LATTICE_EDGE_BASELINE_MIN_POINTS = 4
LATTICE_MIN_POINTS_PER_RANGE = 10
LATTICE_FIT_MAXFEV = 50000
# A batch is advanced one DAT file per Tk event-loop tick. This prevents Tk
# from becoming unresponsive while dozens of pseudo-Voigt fits are running.
BATCH_FILES_PER_TICK = 1
BATCH_NEXT_TICK_DELAY_MS = 1
# The detailed curve arrays are needed only for the currently displayed fit.
# Omitting them from non-reference batch results prevents multi-point jobs
# from retaining unnecessary curve arrays in memory.
BATCH_COMPACT_PEAK_ARRAY_KEYS = frozenset({
    "x_values", "raw_intensity", "baseline", "fit_subtracted", "fit_total",
})
# Lattice structures exposed in the UI. BCC and FCC are cubic; HCP
# has two independent lattice parameters a and c.
LATTICE_STRUCTURES = (
    "BCC (a)",
    "FCC (a)",
    "HCP (a, c)",
)
LATTICE_SCOPE_ACTIVE_TRACE = "Active displayed trace"
LATTICE_SCOPE_SELECTED_PHASE_POINTS = "Selected phase-map points"
LATTICE_ANALYSIS_SCOPES = (
    LATTICE_SCOPE_ACTIVE_TRACE,
    LATTICE_SCOPE_SELECTED_PHASE_POINTS,
)
LATTICE_HKL_DEFAULTS = {
    "BCC (a)": ["1 1 0", "2 0 0", "2 1 1", "2 2 0", "3 1 0", "2 2 2"],
    "FCC (a)": ["1 1 1", "2 0 0", "2 2 0", "3 1 1", "2 2 2", "4 0 0"],
    "HCP (a, c)": ["1 0 0", "0 0 2", "1 0 1", "1 0 2", "1 1 0", "1 0 3"],
}

# The DAT horizontal axis is deliberately explicit. The reciprocal-space
# conventions are written as 2pi/d or 1/d so datasets do not need ambiguous
# q/k labels.
XRD_AXIS_UNITS = {
    "2theta (deg)": {
        "kind": "two_theta",
        "plot_label": r"2$\theta$ (deg)",
        "short_label": "2theta (deg)",
        "range_suffix": "deg",
        "fwhm_suffix": "deg",
        "uses_wavelength": True,
        "conversion_note": "Bragg law: d = lambda / [2 sin(theta)].",
    },
    "2pi/d (nm)": {
        "kind": "two_pi_over_d_nm",
        "plot_label": r"2$\pi$/d (nm$^{-1}$)",
        "short_label": "2pi/d (nm)",
        "range_suffix": "1/nm",
        "fwhm_suffix": "1/nm",
        "uses_wavelength": False,
        "conversion_note": "Reciprocal-space convention: x = 2pi/d.",
    },
    "2pi/d (Angstrom)": {
        "kind": "two_pi_over_d_angstrom",
        "plot_label": r"2$\pi$/d (Angstrom$^{-1}$)",
        "short_label": "2pi/d (Angstrom)",
        "range_suffix": "1/Angstrom",
        "fwhm_suffix": "1/Angstrom",
        "uses_wavelength": False,
        "conversion_note": "Reciprocal-space convention: x = 2pi/d.",
    },
    "1/d (nm)": {
        "kind": "one_over_d_nm",
        "plot_label": r"1/d (nm$^{-1}$)",
        "short_label": "1/d (nm)",
        "range_suffix": "1/nm",
        "fwhm_suffix": "1/nm",
        "uses_wavelength": False,
        "conversion_note": "Reciprocal-space convention: x = 1/d.",
    },
    "1/d (Angstrom)": {
        "kind": "one_over_d_angstrom",
        "plot_label": r"1/d (Angstrom$^{-1}$)",
        "short_label": "1/d (Angstrom)",
        "range_suffix": "1/Angstrom",
        "fwhm_suffix": "1/Angstrom",
        "uses_wavelength": False,
        "conversion_note": "Reciprocal-space convention: x = 1/d.",
    },
}
XRD_AXIS_UNIT_CHOICES = tuple(XRD_AXIS_UNITS.keys())
DEFAULT_XRD_AXIS_UNIT = "2theta (deg)"

FLOAT_PATTERN = re.compile(
    r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][-+]?\d+)?"
)


# =========================================================
# Generic helpers
# =========================================================


def normalize_cluster_value(value) -> str:
    """Convert a cluster ID such as 0, 0.0, or '0' into a canonical string."""

    if pd.isna(value):
        raise ValueError("The cluster column contains an empty value.")

    text = str(value).strip()
    if re.fullmatch(r"[+-]?\d+(?:\.0+)?", text):
        integer_value = int(float(text))
        if integer_value < 0:
            raise ValueError(f"Cluster IDs must not be negative: {value}")
        return str(integer_value)

    raise ValueError(
        f"Cluster IDs must be non-negative integers. Invalid value: {value}"
    )


def cluster_sort_key(cluster_label: str) -> tuple[int, int | str]:
    """Sort numeric cluster labels numerically before any non-numeric label."""

    if re.fullmatch(r"\d+", str(cluster_label)):
        return 0, int(cluster_label)
    return 1, str(cluster_label)


def lighten_color(color, amount: float) -> tuple[float, float, float, float]:
    """Blend a Matplotlib colour toward white while retaining alpha."""

    red, green, blue, alpha = to_rgba(color)
    amount = float(np.clip(amount, 0.0, 1.0))
    return (
        red + (1.0 - red) * amount,
        green + (1.0 - green) * amount,
        blue + (1.0 - blue) * amount,
        alpha,
    )


def make_cell_edges(values: np.ndarray) -> np.ndarray:
    """Create data-coordinate cell edges from sorted coordinate centres."""

    centres = np.asarray(values, dtype=float)
    if centres.size == 0:
        raise ValueError("Cannot create map cell edges without coordinate values.")
    if centres.size == 1:
        half_width = 0.5
        return np.array([centres[0] - half_width, centres[0] + half_width])

    midpoints = (centres[:-1] + centres[1:]) / 2.0
    first_edge = centres[0] - (midpoints[0] - centres[0])
    last_edge = centres[-1] + (centres[-1] - midpoints[-1])
    return np.concatenate(([first_edge], midpoints, [last_edge]))


def build_dat_index(dat_dir: Path) -> dict[str, list[Path]]:
    """Recursively index DAT files by lowercase filename."""

    index: dict[str, list[Path]] = {}
    for path in dat_dir.rglob("*"):
        if path.is_file() and path.suffix.lower() == ".dat":
            index.setdefault(path.name.lower(), []).append(path)
    return index


def read_xrd_dat(dat_path: Path, skiprows: int = 0) -> tuple[np.ndarray, np.ndarray]:
    """Read common two-column XRD DAT data while ignoring text headers."""

    rows: list[list[float]] = []
    with dat_path.open("r", encoding="utf-8", errors="ignore") as file:
        for line_number, line in enumerate(file):
            if line_number < skiprows:
                continue

            line = line.strip()
            if not line or line.startswith(("#", ";", "!", "//", "*")):
                continue

            # Support decimal commas exported by some instruments.
            line = re.sub(r"(?<=\d),(?=\d)", ".", line)
            numbers = FLOAT_PATTERN.findall(line)
            if len(numbers) < 2:
                continue

            two_theta = float(numbers[0])
            intensity = float(numbers[1])
            if np.isfinite(two_theta) and np.isfinite(intensity):
                rows.append([two_theta, intensity])

    data = np.asarray(rows, dtype=float)
    if data.ndim != 2 or data.shape[0] < 2:
        raise ValueError(
            "At least two valid XRD data rows were not detected. "
            "Check DAT_SKIPROWS and the DAT file format."
        )
    return data[:, 0], data[:, 1]


def ensure_unique_column_names(columns: Iterable[object]) -> list[str]:
    """Return stable, unique, user-visible column names for imported Excel data."""

    seen: dict[str, int] = {}
    unique_names: list[str] = []
    for position, value in enumerate(columns, start=1):
        base = str(value).strip()
        if not base or base.lower() == "nan":
            base = f"Column_{position}"
        count = seen.get(base, 0)
        seen[base] = count + 1
        unique_names.append(base if count == 0 else f"{base}_{count + 1}")
    return unique_names


def format_number(value: object) -> str:
    """Format coordinate values compactly without converting strings needlessly."""

    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return str(value)

    if np.isfinite(numeric):
        return f"{numeric:g}"
    return str(value)


def format_coordinate(x_value: object, y_value: object) -> str:
    return f"({format_number(x_value)}, {format_number(y_value)})"


# =========================================================
# Main application
# =========================================================


class ClustarApp:
    """Resizable Tk dashboard for XRD clusters and linked property maps."""

    def __init__(self) -> None:
        self.root = tk.Tk()
        configure_tk_hidpi(self.root)
        self.root.title(APP_NAME)
        self.root.geometry("1680x1000")
        self.root.minsize(1220, 740)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._configure_window_icon()
        self._initial_workspace_maximized = False

        # ------------------------------
        # Phase/XRD project state
        # ------------------------------
        self.original_excel_file: Path | None = None
        self.input_excel_file: Path | None = None
        self.save_excel_file: Path | None = None
        self.dat_dir: Path | None = None
        self.excel_df: pd.DataFrame | None = None
        self.data_df: pd.DataFrame | None = None
        self.dat_index: dict[str, list[Path]] = {}
        self.workbook = None
        self.worksheet = None
        self.project_loaded = False

        # Phase-map grid and colour state.
        self.cluster_color_map: dict[str, tuple[float, float, float, float]] = {}
        self.cluster_family_map: dict[str, str] = {}
        self.selected_rows: set[int] = set()
        self.phase_x_values = np.array([], dtype=float)
        self.phase_y_values = np.array([], dtype=float)
        self.phase_x_edges = np.array([], dtype=float)
        self.phase_y_edges = np.array([], dtype=float)
        self._phase_x_position_to_index: dict[float, int] = {}
        self._phase_y_position_to_index: dict[float, int] = {}
        self._phase_cell_to_row_indices: dict[tuple[int, int], list[int]] = {}

        # ------------------------------
        # Performance/property project state
        # ------------------------------
        self.performance_excel_file: Path | None = None
        self.performance_raw_columns: list[str] = []
        self.performance_df: pd.DataFrame | None = None
        self.performance_metric_columns: list[str] = []
        self.performance_x_column = ""
        self.performance_y_column = ""
        self.current_property_column: str | None = None
        self.selected_performance_rows: set[int] = set()
        self.performance_x_values = np.array([], dtype=float)
        self.performance_y_values = np.array([], dtype=float)
        self.performance_x_edges = np.array([], dtype=float)
        self.performance_y_edges = np.array([], dtype=float)
        self._performance_grid_ready = False
        self.performance_coordinate_pitch: float | None = None
        self.recommended_match_tolerance: float | None = None
        self.property_interpolation_enabled = True

        # ------------------------------
        # XRD lattice-analysis state
        # ------------------------------
        self.current_xrd_traces: list[tuple[int, pd.Series, Path, np.ndarray, np.ndarray]] = []
        self._lattice_trace_choice_to_trace: dict[str, tuple[int, pd.Series, Path, np.ndarray, np.ndarray]] = {}
        self._lattice_peak_hkl_vars: list[tk.StringVar] = []
        self._lattice_peak_range_vars: list[tk.StringVar] = []
        self._lattice_peak_enabled_vars: list[tk.BooleanVar] = []
        self.lattice_peak_ranges: dict[int, tuple[float, float]] = {}
        # Batch results use the current peak-range / hkl recipe on every phase DAT.
        self.lattice_batch_results: list[dict[str, object]] = []
        self.lattice_batch_failures: list[dict[str, object]] = []
        self.lattice_batch_scope: str | None = None
        self._lattice_pick_peak_index: int | None = None
        self._lattice_pick_clicks: list[float] = []
        self._lattice_range_artists: list[object] = []
        self._lattice_fit_artists: list[object] = []
        self.lattice_last_result: dict[str, object] | None = None
        # Stateful, event-loop batch runner. It deliberately stays on the Tk
        # thread and processes one DAT at a time, avoiding unsafe Tk calls from
        # worker threads while keeping the interface responsive.
        self._lattice_batch_job: dict[str, Any] | None = None
        self._lattice_batch_cancel_requested = False

        # ------------------------------
        # Mouse/selection state
        # ------------------------------
        self._drag_start: tuple[float, float, float, float] | None = None
        self._dragging = False
        self._drag_additive = False
        self._control_key_down = False
        self._drag_rectangle: Rectangle | None = None
        self._phase_selection_artist = None
        self._property_selection_artist = None
        self._phase_map_has_been_drawn = False
        self._property_map_has_been_drawn = False

        # ------------------------------
        # User-facing variables
        # ------------------------------
        self.excel_source_var = tk.StringVar(value="Not selected")
        self.active_workbook_var = tk.StringVar(value="Not loaded")
        self.output_workbook_var = tk.StringVar(value="Not created")
        self.dat_dir_var = tk.StringVar(value="Not selected")
        self.performance_excel_var = tk.StringVar(value="Not imported")
        self.performance_info_var = tk.StringVar(value="No property dataset loaded")
        self.points_var = tk.StringVar(value="-")
        self.clusters_var = tk.StringVar(value="-")
        self.dat_count_var = tk.StringVar(value="-")
        self.selection_var = tk.StringVar(value="0")
        self.nearest_match_var = tk.StringVar(value="0")
        self.status_var = tk.StringVar(
            value="Load the phase workbook and DAT folder to begin."
        )
        self.trace_summary_var = tk.StringVar(
            value="No XRD pattern is currently displayed."
        )
        self.cluster_select_var = tk.StringVar(value="")
        self.property_select_var = tk.StringVar(value="")
        self.match_tolerance_var = tk.StringVar(value="Auto")
        self.recommended_tolerance_var = tk.StringVar(
            value="Recommended tolerance: import a property workbook first."
        )
        self.matching_rule_var = tk.StringVar(
            value="Matches farther than the tolerance are ignored."
        )

        # Lattice-analysis controls. The active trace is selected from the
        # currently displayed XRD curves; ranges are picked directly on the plot.
        self.lattice_scope_var = tk.StringVar(value=LATTICE_ANALYSIS_SCOPES[0])
        self.lattice_scope_help_var = tk.StringVar(
            value="Active displayed trace: only the selected reference XRD trace will be analysed."
        )
        self.lattice_trace_var = tk.StringVar(value="")
        self.lattice_structure_var = tk.StringVar(value=LATTICE_STRUCTURES[0])
        self.xrd_axis_unit_var = tk.StringVar(value=DEFAULT_XRD_AXIS_UNIT)
        self.lattice_wavelength_var = tk.StringVar(value=f"{DEFAULT_XRAY_WAVELENGTH_ANGSTROM:g}")
        self.lattice_axis_note_var = tk.StringVar(value=XRD_AXIS_UNITS[DEFAULT_XRD_AXIS_UNIT]["conversion_note"])
        self.lattice_peak_count_var = tk.StringVar(value="2")
        self.lattice_pick_status_var = tk.StringVar(value="Choose a peak row, then pick its left and right bounds on the XRD plot.")
        self.lattice_result_var = tk.StringVar(value="No lattice calculation has been run.")
        self.lattice_batch_progress_var = tk.StringVar(value="")
        self.lattice_export_phase_var = tk.BooleanVar(value=True)
        self.lattice_export_property_var = tk.BooleanVar(value=True)
        self._cluster_choice_to_label: dict[str, str] = {}

        self._configure_style()
        self._build_ui()
        self._refresh_lattice_scope_hint()
        self._bind_global_shortcuts()
        self._set_phase_placeholder(
            "Load a phase/cluster workbook and a DAT folder to display the phase map."
        )
        self._set_property_placeholder(
            "Import a property workbook to display one selected property map.\n\n"
            "The first two columns must be X and Y coordinates."
        )
        self._set_xrd_placeholder(
            "Select a phase-map point, then click the selected point again to display its XRD pattern."
        )
        # Open with the entire workflow visible: phase/property maps on top,
        # XRD/lattice analysis below, and every scrollable control panel at its top.
        # A second pass is scheduled after Windows has finished applying the
        # maximized geometry, so no manual sash dragging is needed at startup.
        self.root.after(80, self._initialize_expanded_workspace)
        self.root.after(520, self._initialize_expanded_workspace)

    # =====================================================
    # UI construction and visual styling
    # =====================================================

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        self.root.configure(background=APP_BACKGROUND)
        # Match standard Tk widget colours to the Ttk palette where possible.
        self.root.option_add("*Font", "{Segoe UI} 8")
        self.root.option_add("*Background", PANEL_BACKGROUND)
        self.root.option_add("*Foreground", TEXT_COLOR)
        self.root.option_add("*selectBackground", "#D9E8FB")
        self.root.option_add("*selectForeground", TEXT_COLOR)

        style.configure("TFrame", background=APP_BACKGROUND)
        style.configure("Panel.TFrame", background=PANEL_BACKGROUND)
        style.configure("Header.TFrame", background=APP_BACKGROUND)
        style.configure("TLabel", background=APP_BACKGROUND, foreground=TEXT_COLOR)
        style.configure("Panel.TLabel", background=PANEL_BACKGROUND, foreground=TEXT_COLOR)
        style.configure("Muted.TLabel", background=APP_BACKGROUND, foreground=MUTED_TEXT_COLOR)
        style.configure("PanelMuted.TLabel", background=PANEL_BACKGROUND, foreground=MUTED_TEXT_COLOR)
        style.configure(
            "AppTitle.TLabel", background=APP_BACKGROUND, foreground=TEXT_COLOR,
            font=("Segoe UI", 13, "bold"),
        )
        style.configure(
            "AppSubtitle.TLabel", background=APP_BACKGROUND, foreground=MUTED_TEXT_COLOR,
            font=("Segoe UI", 8),
        )
        style.configure(
            "SectionTitle.TLabel", background=PANEL_BACKGROUND, foreground=TEXT_COLOR,
            font=("Segoe UI", 8, "bold"),
        )
        style.configure(
            "SmallBold.TLabel", background=PANEL_BACKGROUND, foreground=TEXT_COLOR,
            font=("Segoe UI", 8, "bold"),
        )
        style.configure(
            "TLabelframe", background=PANEL_BACKGROUND, bordercolor=BORDER_COLOR,
            lightcolor=BORDER_COLOR, darkcolor=BORDER_COLOR, relief="groove",
            borderwidth=1,
        )
        style.configure(
            "TLabelframe.Label", background=PANEL_BACKGROUND, foreground=TEXT_COLOR,
            font=("Segoe UI", 8, "bold"),
        )
        style.configure(
            "TEntry", fieldbackground="#FFFFFF", background="#FFFFFF", foreground=TEXT_COLOR,
            bordercolor="#CFCFCF", lightcolor="#F7F7F7", darkcolor="#A9A9A9",
            padding=(4, 2),
        )
        style.configure(
            "TCombobox", fieldbackground="#FFFFFF", background="#FFFFFF",
            foreground=TEXT_COLOR, bordercolor="#CFCFCF", padding=(4, 2),
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", "#FFFFFF")],
            foreground=[("readonly", TEXT_COLOR)],
            selectbackground=[("readonly", "#FFFFFF")],
            selectforeground=[("readonly", TEXT_COLOR)],
        )
        style.configure(
            "TButton", font=("Segoe UI", 8), padding=(6, 2), foreground=TEXT_COLOR,
            background="#F7F7F7", bordercolor="#C9C9C9", lightcolor="#FFFFFF",
            darkcolor="#A8A8A8", relief="raised",
        )
        style.map(
            "TButton", background=[("active", "#EAEAEA"), ("pressed", "#DCDCDC"), ("disabled", "#EEEEEE")],
            foreground=[("disabled", "#989898")],
        )
        style.configure(
            "Accent.TButton", font=("Segoe UI", 8, "bold"), foreground=TEXT_COLOR,
            background="#E7E7E7", bordercolor="#8A8A8A", lightcolor="#FFFFFF",
            darkcolor="#A0A0A0", relief="raised",
        )
        style.map(
            "Accent.TButton", background=[("active", "#DBDBDB"), ("pressed", "#CFCFCF"), ("disabled", "#EEEEEE")],
            foreground=[("disabled", "#989898")],
        )
        style.configure(
            "Plugin.TButton", font=("Segoe UI", 8, "bold"), foreground=TEXT_COLOR,
            background="#F7F7F7", bordercolor="#8A8A8A", lightcolor="#FFFFFF",
            darkcolor="#A0A0A0", relief="raised", padding=(10, 6),
        )
        style.map(
            "Plugin.TButton", background=[("active", "#EAEAEA"), ("pressed", "#DCDCDC")],
            foreground=[("disabled", "#989898")],
        )
        style.configure(
            "Panel.TCheckbutton", background=PANEL_BACKGROUND, foreground=TEXT_COLOR,
            font=("Segoe UI", 8),
        )
        style.map(
            "Panel.TCheckbutton", background=[("active", PANEL_BACKGROUND)],
            foreground=[("disabled", "#989898")],
        )
        style.configure(
            "Treeview", rowheight=24, font=("Segoe UI", 8), background=PANEL_BACKGROUND,
            fieldbackground=PANEL_BACKGROUND, foreground=TEXT_COLOR, bordercolor=BORDER_COLOR,
        )
        style.configure(
            "Treeview.Heading", font=("Segoe UI", 8, "bold"), background="#E8E8E8",
            foreground=TEXT_COLOR, relief="flat",
        )
        style.map(
            "Treeview", background=[("selected", "#D0D0D0")],
            foreground=[("selected", TEXT_COLOR)],
        )
        style.configure("TSeparator", background=BORDER_COLOR)

    def _style_toolbar(self, toolbar) -> None:
        """Bring Matplotlib's native Tk toolbar into the neutral-grey UI palette."""

        try:
            toolbar.configure(background=PANEL_BACKGROUND)
        except tk.TclError:
            return
        for child in toolbar.winfo_children():
            try:
                child.configure(
                    background=PANEL_BACKGROUND,
                    activebackground="#D4D4D4",
                    highlightbackground=PANEL_BACKGROUND,
                    relief="flat",
                )
            except tk.TclError:
                pass
            # Ensure coordinate readout and any toolbar text use a clear serif font
            # instead of falling back to locale-dependent CJK fonts on Windows.
            try:
                widget_class = str(child.winfo_class()).lower()
                if widget_class in {"label", "entry", "ttk::label", "ttk::entry"}:
                    child.configure(font=("Times New Roman", 10), foreground=TEXT_COLOR)
            except tk.TclError:
                pass

    def _configure_window_icon(self) -> None:
        """Apply the PhD pixel logo to the window and keep PhotoImage references alive."""
        try:
            icon_png = app_resource_path(APP_ICON_PNG)
            if icon_png.exists():
                self._app_icon_image = tk.PhotoImage(file=str(icon_png))
                self.root.iconphoto(True, self._app_icon_image)
        except tk.TclError:
            self._app_icon_image = None
        except Exception:
            self._app_icon_image = None

        # On Windows, iconbitmap can improve the title-bar/taskbar icon when an ICO is available.
        try:
            icon_ico = app_resource_path(APP_ICON_ICO)
            if icon_ico.exists():
                self.root.iconbitmap(default=str(icon_ico))
        except tk.TclError:
            pass
        except Exception:
            pass


    def _build_ui(self) -> None:
        self.root.grid_rowconfigure(1, weight=1)
        self.root.grid_columnconfigure(0, weight=1)

        # Compact header: logo at left and plug-in launcher beside it.
        header = ttk.Frame(self.root, style="Header.TFrame", padding=(6, 3, 6, 3))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(0, weight=0)
        header.columnconfigure(1, weight=0)
        header.columnconfigure(2, weight=1)
        self._header_logo_image = None
        try:
            header_logo_path = app_resource_path(APP_ICON_HEADER_PNG)
            if header_logo_path.exists():
                self._header_logo_image = tk.PhotoImage(file=str(header_logo_path))
                ttk.Label(header, image=self._header_logo_image, style="TLabel").grid(
                    row=0, column=0, sticky="w", padx=(0, 8)
                )
        except tk.TclError:
            self._header_logo_image = None
        except Exception:
            self._header_logo_image = None

        # Main resizable dashboard. The left tool panel is deliberately scrollable,
        # which keeps every operation reachable on smaller laptop displays.
        self.main_pane = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        self.main_pane.grid(row=1, column=0, sticky="nsew", padx=5, pady=(0, 3))

        sidebar_outer = ttk.Frame(self.main_pane, style="Panel.TFrame")
        content = ttk.Frame(self.main_pane, style="Panel.TFrame", padding=3)
        self.main_pane.add(sidebar_outer, weight=0)
        self.main_pane.add(content, weight=1)

        sidebar_outer.grid_rowconfigure(0, weight=1)
        sidebar_outer.grid_columnconfigure(0, weight=1)
        self.sidebar_canvas = tk.Canvas(
            sidebar_outer,
            background=PANEL_BACKGROUND,
            highlightthickness=0,
            borderwidth=0,
        )
        self.sidebar_scrollbar = ttk.Scrollbar(
            sidebar_outer, orient="vertical", command=self.sidebar_canvas.yview
        )
        self.sidebar_canvas.configure(yscrollcommand=self.sidebar_scrollbar.set)
        self.sidebar_canvas.grid(row=0, column=0, sticky="nsew")
        self.sidebar_scrollbar.grid(row=0, column=1, sticky="ns")

        sidebar = ttk.Frame(self.sidebar_canvas, style="Panel.TFrame", padding=5)
        self._sidebar_window_id = self.sidebar_canvas.create_window(
            (0, 0), window=sidebar, anchor="nw"
        )
        sidebar.bind("<Configure>", self._on_sidebar_content_configure, add="+")
        self.sidebar_canvas.bind("<Configure>", self._on_sidebar_canvas_configure, add="+")
        self.root.bind_all("<MouseWheel>", self._on_sidebar_mousewheel, add="+")

        self._build_sidebar(sidebar)
        self._build_content(content)

        # Bottom status bar
        status_bar = ttk.Frame(self.root, style="Header.TFrame", padding=(8, 2, 8, 3))
        status_bar.grid(row=2, column=0, sticky="ew")
        status_bar.columnconfigure(0, weight=1)
        ttk.Label(status_bar, textvariable=self.status_var, style="Muted.TLabel").grid(
            row=0, column=0, sticky="w"
        )

    def _on_sidebar_content_configure(self, _event=None) -> None:
        """Keep the left-hand tool panel vertically scrollable."""

        if hasattr(self, "sidebar_canvas"):
            self.sidebar_canvas.configure(scrollregion=self.sidebar_canvas.bbox("all"))

    def _on_sidebar_canvas_configure(self, event) -> None:
        """Match the scrollable tool-panel width to the visible canvas width."""

        if hasattr(self, "sidebar_canvas"):
            self.sidebar_canvas.itemconfigure(self._sidebar_window_id, width=event.width)

    def _on_sidebar_mousewheel(self, event):
        """Scroll only when the pointer is over the left tool panel."""

        if not hasattr(self, "sidebar_canvas"):
            return None
        try:
            target = self.root.winfo_containing(event.x_root, event.y_root)
        except tk.TclError:
            return None
        while target is not None:
            if target == self.sidebar_canvas:
                if event.delta:
                    self.sidebar_canvas.yview_scroll(-int(event.delta / 120), "units")
                return "break"
            target = getattr(target, "master", None)
        return None

    def _build_sidebar(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        row = 0

        # XRD / phase project paths
        project = ttk.Labelframe(parent, text=" XRD / phase project ", padding=5)
        project.grid(row=row, column=0, sticky="ew")
        project.columnconfigure(0, weight=1)
        row += 1
        self._add_path_row(project, 0, "Source workbook", self.excel_source_var, self._select_excel_workbook)
        self._add_path_row(project, 1, "DAT root folder", self.dat_dir_var, self._select_dat_folder)

        project_actions = ttk.Frame(project, style="Panel.TFrame")
        project_actions.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(5, 0))
        project_actions.columnconfigure(0, weight=1)
        project_actions.columnconfigure(1, weight=1)
        ttk.Button(project_actions, text="Reload", command=self._reload_project).grid(
            row=0, column=0, sticky="ew", padx=(0, 3)
        )
        ttk.Button(project_actions, text="Open output", command=self._open_output_folder).grid(
            row=0, column=1, sticky="ew", padx=(3, 0)
        )

        # Imported property workbook
        property_data = ttk.Labelframe(parent, text=" Correlated property workbook ", padding=5)
        property_data.grid(row=row, column=0, sticky="ew", pady=(5, 0))
        property_data.columnconfigure(0, weight=1)
        row += 1
        self._add_path_row(
            property_data,
            0,
            "Property workbook",
            self.performance_excel_var,
            self._select_performance_workbook,
        )

        # Matching tolerance: distant nearest-neighbour assignments are rejected.
        matching = ttk.Labelframe(parent, text=" Phase-to-property matching tolerance ", padding=5)
        matching.grid(row=row, column=0, sticky="ew", pady=(5, 0))
        matching.columnconfigure(0, weight=1)
        matching.columnconfigure(1, weight=0)
        row += 1
        ttk.Label(matching, text="Maximum distance", style="Panel.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        self.match_tolerance_entry = ttk.Entry(
            matching, textvariable=self.match_tolerance_var, width=16
        )
        self.match_tolerance_entry.grid(row=1, column=0, sticky="ew", padx=(0, 5), pady=(2, 0))
        self.match_tolerance_entry.bind("<Return>", self._apply_match_tolerance)
        self.match_tolerance_entry.bind("<FocusOut>", self._apply_match_tolerance, add="+")
        ttk.Button(matching, text="Apply", command=self._apply_match_tolerance).grid(
            row=1, column=1, sticky="e", pady=(2, 0)
        )
        ttk.Button(matching, text="Use recommended", command=self._use_recommended_match_tolerance).grid(
            row=2, column=0, columnspan=2, sticky="ew", pady=(3, 0)
        )
        ttk.Label(
            matching, textvariable=self.recommended_tolerance_var,
            style="PanelMuted.TLabel", wraplength=275, justify="left",
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(2, 0))
        ttk.Label(
            matching, textvariable=self.matching_rule_var,
            style="PanelMuted.TLabel", wraplength=275, justify="left",
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(3, 0))

        # Selection summary and actions
        selection = ttk.Labelframe(parent, text=" Selection and actions ", padding=5)
        selection.grid(row=row, column=0, sticky="ew", pady=(5, 0))
        selection.columnconfigure(1, weight=1)
        row += 1
        self._add_summary_row(selection, 0, "Phase points", self.points_var)
        self._add_summary_row(selection, 1, "Cluster IDs", self.clusters_var)
        self._add_summary_row(selection, 2, "Indexed DAT files", self.dat_count_var)
        self._add_summary_row(selection, 3, "Selected phase points", self.selection_var)
        self._add_summary_row(selection, 4, "Accepted property matches", self.nearest_match_var)

        action_grid = ttk.Frame(selection, style="Panel.TFrame")
        action_grid.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(5, 0))
        action_grid.columnconfigure(0, weight=1)
        action_grid.columnconfigure(1, weight=1)
        ttk.Button(
            action_grid,
            text="Plot selected",
            style="Accent.TButton",
            command=self._show_selected_xrd_overlay,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 3), pady=(0, 5))
        ttk.Button(action_grid, text="Clear selection", command=self._clear_selection).grid(
            row=0, column=1, sticky="ew", padx=(3, 0), pady=(0, 5)
        )
        ttk.Button(action_grid, text="Change cluster", command=self._change_selected_clusters).grid(
            row=1, column=0, sticky="ew", padx=(0, 3), pady=(0, 5)
        )
        ttk.Button(action_grid, text="Export matches", command=self._export_selected_matches).grid(
            row=1, column=1, sticky="ew", padx=(3, 0), pady=(0, 5)
        )
        ttk.Button(action_grid, text="Clear XRD viewer", command=self._clear_xrd_viewer).grid(
            row=2, column=0, columnspan=2, sticky="ew"
        )

        # Compact interaction guide
        controls = ttk.Labelframe(parent, text=" Map controls ", padding=5)
        controls.grid(row=row, column=0, sticky="ew", pady=(5, 0))
        row += 1
        ttk.Label(
            controls,
            text=(
                "Left click: select. Click a selected point again: one XRD.\n"
                "Ctrl + click: add/remove points. Drag: box-select.\n"
                "Ctrl + drag: add a box. Multi-selection + click an outlined point: overlay.\n"
                "Right click: change cluster. P: plot selection. Esc: clear selection.\n"
                "Property links are accepted only within the matching tolerance."
            ),
            style="PanelMuted.TLabel",
            wraplength=275,
            justify="left",
        ).grid(row=0, column=0, sticky="w")

    def _build_content(self, parent: ttk.Frame) -> None:
        parent.grid_rowconfigure(0, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        self.content_pane = ttk.PanedWindow(parent, orient=tk.VERTICAL)
        self.content_pane.grid(row=0, column=0, sticky="nsew")

        maps_host = ttk.Frame(self.content_pane, style="Panel.TFrame", padding=2)
        xrd_panel = ttk.Frame(self.content_pane, style="Panel.TFrame", padding=5)
        self.content_pane.add(maps_host, weight=1)
        self.content_pane.add(xrd_panel, weight=1)

        self._build_maps_host(maps_host)
        self._build_xrd_panel(xrd_panel)

    def _build_maps_host(self, parent: ttk.Frame) -> None:
        parent.grid_rowconfigure(0, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        self.maps_pane = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        self.maps_pane.grid(row=0, column=0, sticky="nsew")

        phase_panel = ttk.Frame(self.maps_pane, style="Panel.TFrame", padding=(5, 5, 4, 5))
        property_panel = ttk.Frame(self.maps_pane, style="Panel.TFrame", padding=(4, 5, 5, 5))
        self.maps_pane.add(phase_panel, weight=1)
        self.maps_pane.add(property_panel, weight=1)

        self._build_phase_map_panel(phase_panel)
        self._build_property_map_panel(property_panel)

    def _build_phase_map_panel(self, parent: ttk.Frame) -> None:
        parent.grid_rowconfigure(1, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        header = ttk.Frame(parent, style="Panel.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=3, pady=(0, 5))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text="Phase / cluster map", style="SectionTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )

        ttk.Label(header, text="Bulk select cluster", style="PanelMuted.TLabel").grid(
            row=0, column=1, sticky="e", padx=(8, 5)
        )
        self.cluster_combo = ttk.Combobox(
            header,
            textvariable=self.cluster_select_var,
            state="readonly",
            width=16,
        )
        self.cluster_combo.grid(row=0, column=2, sticky="e")
        ttk.Button(header, text="Select", command=self._select_cluster_from_control).grid(
            row=0, column=3, sticky="e", padx=(5, 0)
        )

        figure_host = ttk.Frame(parent, style="Panel.TFrame")
        figure_host.grid(row=1, column=0, sticky="nsew")
        figure_host.grid_rowconfigure(0, weight=1)
        figure_host.grid_columnconfigure(0, weight=1)

        self.phase_fig = Figure(figsize=(7.5, 5.8), dpi=144, facecolor=PANEL_BACKGROUND)
        self.phase_ax = self.phase_fig.add_subplot(111)
        self.phase_canvas = FigureCanvasTkAgg(self.phase_fig, master=figure_host)
        self.phase_canvas_widget = self.phase_canvas.get_tk_widget()
        self.phase_canvas_widget.grid(row=0, column=0, sticky="nsew")
        self.phase_canvas_widget.bind("<Button-1>", self._focus_phase_canvas, add="+")

        toolbar_host = ttk.Frame(figure_host, style="Panel.TFrame")
        toolbar_host.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        self.phase_toolbar = NavigationToolbar2Tk(
            self.phase_canvas, toolbar_host, pack_toolbar=False
        )
        self.phase_toolbar.update()
        self.phase_toolbar.pack(fill="x")
        self._style_toolbar(self.phase_toolbar)

        self.phase_canvas.mpl_connect("button_press_event", self._on_phase_mouse_press)
        self.phase_canvas.mpl_connect("motion_notify_event", self._on_phase_mouse_motion)
        self.phase_canvas.mpl_connect("button_release_event", self._on_phase_mouse_release)
        self.phase_canvas.mpl_connect("key_press_event", self._on_phase_key_press)
        self.phase_canvas.mpl_connect("key_release_event", self._on_phase_key_release)

    def _build_property_map_panel(self, parent: ttk.Frame) -> None:
        parent.grid_rowconfigure(1, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        header = ttk.Frame(parent, style="Panel.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=3, pady=(0, 5))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text="Correlated property map", style="SectionTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(header, text="Property", style="PanelMuted.TLabel").grid(
            row=0, column=1, sticky="e", padx=(8, 5)
        )
        self.property_combo = ttk.Combobox(
            header,
            textvariable=self.property_select_var,
            state="readonly",
            width=18,
        )
        self.property_combo.grid(row=0, column=2, sticky="e")
        self.property_combo.bind("<<ComboboxSelected>>", self._on_property_column_changed)
        self.property_interpolation_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            header,
            text="Fill gaps",
            variable=self.property_interpolation_var,
            style="Panel.TCheckbutton",
            command=self._on_property_interpolation_changed,
        ).grid(row=0, column=3, sticky="e", padx=(8, 4))
        ttk.Button(header, text="Import Excel", command=self._select_performance_workbook).grid(
            row=0, column=4, sticky="e", padx=(5, 0)
        )

        figure_host = ttk.Frame(parent, style="Panel.TFrame")
        figure_host.grid(row=1, column=0, sticky="nsew")
        figure_host.grid_rowconfigure(0, weight=1)
        figure_host.grid_columnconfigure(0, weight=1)

        self.property_fig = Figure(figsize=(7.5, 5.8), dpi=144, facecolor=PANEL_BACKGROUND)
        self.property_ax = self.property_fig.add_subplot(111)
        self.property_canvas = FigureCanvasTkAgg(self.property_fig, master=figure_host)
        self.property_canvas_widget = self.property_canvas.get_tk_widget()
        self.property_canvas_widget.grid(row=0, column=0, sticky="nsew")

        toolbar_host = ttk.Frame(figure_host, style="Panel.TFrame")
        toolbar_host.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        self.property_toolbar = NavigationToolbar2Tk(
            self.property_canvas, toolbar_host, pack_toolbar=False
        )
        self.property_toolbar.update()
        self.property_toolbar.pack(fill="x")
        self._style_toolbar(self.property_toolbar)
        self.property_canvas.mpl_connect("button_press_event", self._on_non_phase_canvas_click)

    def _build_xrd_panel(self, parent: ttk.Frame) -> None:
        parent.grid_rowconfigure(1, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        title_row = ttk.Frame(parent, style="Panel.TFrame")
        title_row.grid(row=0, column=0, sticky="ew", padx=3, pady=(0, 5))
        title_row.columnconfigure(0, weight=1)
        ttk.Label(title_row, text="XRD pattern viewer", style="SectionTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(title_row, textvariable=self.trace_summary_var, style="PanelMuted.TLabel").grid(
            row=0, column=1, sticky="e"
        )

        self.xrd_pane = ttk.PanedWindow(parent, orient=tk.VERTICAL)
        self.xrd_pane.grid(row=1, column=0, sticky="nsew")

        # The top viewer is itself horizontally resizable: spectrum left, lattice
        # calculation controls right. The trace key remains in its own lower panel.
        self.viewer_pane = ttk.PanedWindow(self.xrd_pane, orient=tk.HORIZONTAL)
        key_host = ttk.Labelframe(self.xrd_pane, text=" Displayed patterns / trace key ", padding=5)
        self.xrd_pane.add(self.viewer_pane, weight=1)
        self.xrd_pane.add(key_host, weight=0)

        plot_host = ttk.Frame(self.viewer_pane, style="Panel.TFrame")
        lattice_host = ttk.Labelframe(
            self.viewer_pane,
            text=" Lattice parameter analysis ",
            padding=6,
        )
        self.viewer_pane.add(plot_host, weight=1)
        self.viewer_pane.add(lattice_host, weight=0)

        plot_host.grid_rowconfigure(0, weight=1)
        plot_host.grid_columnconfigure(0, weight=1)
        self.xrd_fig = Figure(figsize=(9.2, 4.5), dpi=144, facecolor=PANEL_BACKGROUND)
        self.xrd_ax = self.xrd_fig.add_subplot(111)
        self.xrd_canvas = FigureCanvasTkAgg(self.xrd_fig, master=plot_host)
        self.xrd_canvas_widget = self.xrd_canvas.get_tk_widget()
        self.xrd_canvas_widget.grid(row=0, column=0, sticky="nsew")
        self.xrd_canvas.mpl_connect("button_press_event", self._on_xrd_canvas_click)

        xrd_toolbar_host = ttk.Frame(plot_host, style="Panel.TFrame")
        xrd_toolbar_host.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        self.xrd_toolbar = NavigationToolbar2Tk(self.xrd_canvas, xrd_toolbar_host, pack_toolbar=False)
        self.xrd_toolbar.update()
        self.xrd_toolbar.pack(fill="x")
        self._style_toolbar(self.xrd_toolbar)

        self._build_lattice_panel(lattice_host)

        key_host.grid_rowconfigure(0, weight=1)
        key_host.grid_columnconfigure(0, weight=1)
        tree_host = ttk.Frame(key_host, style="Panel.TFrame")
        tree_host.grid(row=0, column=0, sticky="nsew")
        tree_host.grid_rowconfigure(0, weight=1)
        tree_host.grid_columnconfigure(0, weight=1)

        columns = ("line", "file", "cluster", "coordinate", "status")
        self.trace_tree = ttk.Treeview(
            tree_host,
            columns=columns,
            show="headings",
            selectmode="browse",
            height=5,
        )
        self.trace_tree.heading("line", text="Line")
        self.trace_tree.heading("file", text="DAT file")
        self.trace_tree.heading("cluster", text="Cluster")
        self.trace_tree.heading("coordinate", text="Coordinate")
        self.trace_tree.heading("status", text="Status")
        self.trace_tree.column("line", width=65, stretch=False, anchor="center")
        self.trace_tree.column("file", width=180, minwidth=145, anchor="w")
        self.trace_tree.column("cluster", width=86, minwidth=72, anchor="center")
        self.trace_tree.column("coordinate", width=160, minwidth=130, anchor="center")
        self.trace_tree.column("status", width=230, minwidth=160, anchor="w")
        self.trace_tree.grid(row=0, column=0, sticky="nsew")

        y_scroll = ttk.Scrollbar(tree_host, orient="vertical", command=self.trace_tree.yview)
        x_scroll = ttk.Scrollbar(tree_host, orient="horizontal", command=self.trace_tree.xview)
        self.trace_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

    def _build_lattice_panel(self, parent: ttk.Labelframe) -> None:
        """Build a compact, scrollable lattice-fit control panel beside the XRD plot."""

        parent.grid_rowconfigure(0, weight=1)
        parent.grid_columnconfigure(0, weight=1)
        self.lattice_canvas = tk.Canvas(
            parent,
            background=PANEL_BACKGROUND,
            highlightthickness=0,
            borderwidth=0,
            width=336,
        )
        self.lattice_scrollbar = ttk.Scrollbar(
            parent, orient="vertical", command=self.lattice_canvas.yview
        )
        self.lattice_canvas.configure(yscrollcommand=self.lattice_scrollbar.set)
        self.lattice_canvas.grid(row=0, column=0, sticky="nsew")
        self.lattice_scrollbar.grid(row=0, column=1, sticky="ns")
        content = ttk.Frame(self.lattice_canvas, style="Panel.TFrame", padding=(4, 3, 7, 5))
        self._lattice_canvas_window_id = self.lattice_canvas.create_window(
            (0, 0), window=content, anchor="nw"
        )
        content.bind("<Configure>", self._on_lattice_content_configure, add="+")
        self.lattice_canvas.bind("<Configure>", self._on_lattice_canvas_configure, add="+")
        self.root.bind_all("<MouseWheel>", self._on_lattice_mousewheel, add="+")
        content.columnconfigure(0, weight=1)

        row = 0
        scope_frame = ttk.Labelframe(content, text=" Analysis scope ", padding=7)
        scope_frame.grid(row=row, column=0, sticky="ew")
        scope_frame.columnconfigure(0, weight=1)
        ttk.Label(scope_frame, text="Calculate lattice parameters for", style="Panel.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        self.lattice_scope_combo = ttk.Combobox(
            scope_frame,
            textvariable=self.lattice_scope_var,
            values=LATTICE_ANALYSIS_SCOPES,
            state="readonly",
            width=28,
        )
        self.lattice_scope_combo.grid(row=1, column=0, sticky="ew", pady=(2, 4))
        self.lattice_scope_combo.bind("<<ComboboxSelected>>", self._on_lattice_scope_changed)
        ttk.Label(
            scope_frame,
            textvariable=self.lattice_scope_help_var,
            style="PanelMuted.TLabel",
            wraplength=300,
            justify="left",
        ).grid(row=2, column=0, sticky="w")
        row += 1

        ttk.Label(content, text="Reference XRD trace", style="SmallBold.TLabel").grid(
            row=row, column=0, sticky="w"
        )
        row += 1
        self.lattice_trace_combo = ttk.Combobox(
            content,
            textvariable=self.lattice_trace_var,
            state="readonly",
            width=36,
        )
        self.lattice_trace_combo.grid(row=row, column=0, sticky="ew", pady=(2, 7))
        self.lattice_trace_combo.bind("<<ComboboxSelected>>", self._on_lattice_trace_changed)
        row += 1

        crystal_frame = ttk.Labelframe(content, text=" Crystal, radiation, and X-axis ", padding=7)
        crystal_frame.grid(row=row, column=0, sticky="ew")
        crystal_frame.columnconfigure(0, weight=1)
        ttk.Label(crystal_frame, text="Crystal system", style="Panel.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        self.lattice_structure_combo = ttk.Combobox(
            crystal_frame,
            textvariable=self.lattice_structure_var,
            values=LATTICE_STRUCTURES,
            state="readonly",
            width=28,
        )
        self.lattice_structure_combo.grid(row=1, column=0, sticky="ew", pady=(2, 6))
        self.lattice_structure_combo.bind("<<ComboboxSelected>>", self._on_lattice_structure_changed)

        ttk.Label(crystal_frame, text="DAT X-axis unit", style="Panel.TLabel").grid(
            row=2, column=0, sticky="w"
        )
        self.xrd_axis_unit_combo = ttk.Combobox(
            crystal_frame,
            textvariable=self.xrd_axis_unit_var,
            values=XRD_AXIS_UNIT_CHOICES,
            state="readonly",
            width=28,
        )
        self.xrd_axis_unit_combo.grid(row=3, column=0, sticky="ew", pady=(2, 6))
        self.xrd_axis_unit_combo.bind("<<ComboboxSelected>>", self._on_xrd_axis_unit_changed)

        self.lattice_wavelength_label = ttk.Label(
            crystal_frame,
            text="X-ray wavelength (Angstrom)",
            style="Panel.TLabel",
        )
        self.lattice_wavelength_label.grid(row=4, column=0, sticky="w")
        self.lattice_wavelength_entry = ttk.Entry(
            crystal_frame, textvariable=self.lattice_wavelength_var, width=18
        )
        self.lattice_wavelength_entry.grid(row=5, column=0, sticky="ew", pady=(2, 3))
        ttk.Label(
            crystal_frame,
            textvariable=self.lattice_axis_note_var,
            style="PanelMuted.TLabel",
            wraplength=300,
            justify="left",
        ).grid(row=6, column=0, sticky="w")
        row += 1

        peaks_frame = ttk.Labelframe(content, text=" Peak selection and fitting ", padding=7)
        peaks_frame.grid(row=row, column=0, sticky="ew", pady=(8, 0))
        peaks_frame.columnconfigure(0, weight=1)
        ttk.Label(peaks_frame, text="Number of peaks", style="Panel.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        peak_count_choices = tuple(str(value) for value in range(LATTICE_PEAK_COUNT_MIN, LATTICE_PEAK_COUNT_MAX + 1))
        self.lattice_peak_count_combo = ttk.Combobox(
            peaks_frame,
            textvariable=self.lattice_peak_count_var,
            values=peak_count_choices,
            state="readonly",
            width=8,
        )
        self.lattice_peak_count_combo.grid(row=0, column=1, sticky="e")
        self.lattice_peak_count_combo.bind("<<ComboboxSelected>>", self._rebuild_lattice_peak_rows)
        ttk.Label(
            peaks_frame,
            text="Only enabled rows with a selected range are fitted. Unselected or disabled peaks are ignored, so missing reflections do not block the calculation.",
            style="PanelMuted.TLabel",
            wraplength=300,
            justify="left",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 5))
        self.lattice_peak_rows_frame = ttk.Frame(peaks_frame, style="Panel.TFrame")
        self.lattice_peak_rows_frame.grid(row=2, column=0, columnspan=2, sticky="ew")
        self.lattice_peak_rows_frame.columnconfigure(1, weight=1)
        row += 1

        range_actions = ttk.Frame(content, style="Panel.TFrame")
        range_actions.grid(row=row, column=0, sticky="ew", pady=(2, 0))
        range_actions.columnconfigure(0, weight=1)
        range_actions.columnconfigure(1, weight=1)
        range_actions.columnconfigure(2, weight=1)
        self.lattice_clear_ranges_button = ttk.Button(
            range_actions, text="Clear peak ranges", command=self._clear_lattice_peak_ranges
        )
        self.lattice_clear_ranges_button.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.lattice_fit_button = ttk.Button(
            range_actions,
            text="Fit peaks / calculate",
            style="Accent.TButton",
            command=self._fit_peaks_and_calculate_lattice,
        )
        self.lattice_fit_button.grid(row=0, column=1, sticky="ew", padx=3)
        self.lattice_cancel_button = ttk.Button(
            range_actions,
            text="Cancel batch",
            command=self._cancel_lattice_batch,
            state="disabled",
        )
        self.lattice_cancel_button.grid(row=0, column=2, sticky="ew", padx=(3, 0))
        row += 1

        batch_progress_frame = ttk.Frame(content, style="Panel.TFrame")
        batch_progress_frame.grid(row=row, column=0, sticky="ew", pady=(5, 0))
        batch_progress_frame.columnconfigure(0, weight=1)
        self.lattice_batch_progress_bar = ttk.Progressbar(
            batch_progress_frame, orient="horizontal", mode="determinate", maximum=1, value=0
        )
        self.lattice_batch_progress_bar.grid(row=0, column=0, sticky="ew")
        ttk.Label(
            batch_progress_frame,
            textvariable=self.lattice_batch_progress_var,
            style="PanelMuted.TLabel",
            wraplength=300,
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))
        row += 1

        ttk.Label(
            content,
            textvariable=self.lattice_pick_status_var,
            style="PanelMuted.TLabel",
            wraplength=275,
            justify="left",
        ).grid(row=row, column=0, sticky="w", pady=(2, 0))
        row += 1

        result_frame = ttk.Labelframe(content, text=" Lattice result ", padding=7)
        result_frame.grid(row=row, column=0, sticky="ew", pady=(8, 0))
        result_frame.columnconfigure(0, weight=1)
        ttk.Label(
            result_frame,
            textvariable=self.lattice_result_var,
            style="PanelMuted.TLabel",
            wraplength=270,
            justify="left",
        ).grid(row=0, column=0, sticky="w")
        result_columns = ("hkl", "position", "fwhm", "d", "a", "c")
        # The lattice panel is intentionally compact, so its result table can
        # be wider than the available panel width. Put the Treeview in its own
        # host and expose an explicit horizontal scrollbar for every column.
        result_tree_host = ttk.Frame(result_frame, style="Panel.TFrame")
        result_tree_host.grid(row=1, column=0, sticky="nsew", pady=(3, 0))
        result_tree_host.grid_rowconfigure(0, weight=1)
        result_tree_host.grid_columnconfigure(0, weight=1)
        self.lattice_result_tree = ttk.Treeview(
            result_tree_host,
            columns=result_columns,
            show="headings",
            height=6,
            selectmode="none",
        )
        self.lattice_result_tree.heading("hkl", text="hkl")
        self.lattice_result_tree.heading("position", text="Position")
        self.lattice_result_tree.heading("fwhm", text="FWHM")
        self.lattice_result_tree.heading("d", text="d (Angstrom)")
        self.lattice_result_tree.heading("a", text="a (Angstrom)")
        self.lattice_result_tree.heading("c", text="c (Angstrom)")
        self.lattice_result_tree.column("hkl", width=44, stretch=False, anchor="center")
        self.lattice_result_tree.column("position", width=112, stretch=False, anchor="center")
        self.lattice_result_tree.column("fwhm", width=95, stretch=False, anchor="center")
        self.lattice_result_tree.column("d", width=92, stretch=False, anchor="center")
        self.lattice_result_tree.column("a", width=84, stretch=False, anchor="center")
        self.lattice_result_tree.column("c", width=84, stretch=False, anchor="center")
        self.lattice_result_tree.grid(row=0, column=0, sticky="nsew")
        lattice_result_y_scroll = ttk.Scrollbar(
            result_tree_host, orient="vertical", command=self.lattice_result_tree.yview
        )
        lattice_result_x_scroll = ttk.Scrollbar(
            result_tree_host, orient="horizontal", command=self.lattice_result_tree.xview
        )
        self.lattice_result_tree.configure(
            yscrollcommand=lattice_result_y_scroll.set,
            xscrollcommand=lattice_result_x_scroll.set,
        )
        lattice_result_y_scroll.grid(row=0, column=1, sticky="ns")
        lattice_result_x_scroll.grid(row=1, column=0, sticky="ew")
        self._update_lattice_result_tree_headers()
        row += 1

        export_frame = ttk.Labelframe(content, text=" Export lattice calculation ", padding=7)
        export_frame.grid(row=row, column=0, sticky="ew", pady=(8, 0))
        export_frame.columnconfigure(0, weight=1)
        ttk.Checkbutton(
            export_frame,
            text="Include phase-map record and coordinates",
            variable=self.lattice_export_phase_var,
            style="Panel.TCheckbutton",
        ).grid(row=0, column=0, sticky="w")
        ttk.Checkbutton(
            export_frame,
            text="Include tolerance-accepted property record",
            variable=self.lattice_export_property_var,
            style="Panel.TCheckbutton",
        ).grid(row=1, column=0, sticky="w", pady=(3, 6))
        ttk.Button(
            export_frame,
            text="Export lattice result to Excel",
            command=self._export_lattice_result,
        ).grid(row=2, column=0, sticky="ew")

        self._rebuild_lattice_peak_rows()
        self._update_lattice_axis_controls()

    def _on_lattice_content_configure(self, _event=None) -> None:
        if hasattr(self, "lattice_canvas"):
            self.lattice_canvas.configure(scrollregion=self.lattice_canvas.bbox("all"))

    def _on_lattice_canvas_configure(self, event) -> None:
        if hasattr(self, "lattice_canvas"):
            self.lattice_canvas.itemconfigure(self._lattice_canvas_window_id, width=event.width)

    def _on_lattice_mousewheel(self, event):
        if not hasattr(self, "lattice_canvas"):
            return None
        try:
            target = self.root.winfo_containing(event.x_root, event.y_root)
        except tk.TclError:
            return None
        while target is not None:
            if target == self.lattice_canvas:
                if event.delta:
                    self.lattice_canvas.yview_scroll(-int(event.delta / 120), "units")
                return "break"
            target = getattr(target, "master", None)
        return None

    def _add_path_row(
        self,
        parent: ttk.Labelframe,
        index: int,
        label: str,
        variable: tk.StringVar,
        command,
    ) -> None:
        row = index * 2
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(
            row=row,
            column=0,
            columnspan=2,
            sticky="w",
            pady=(0 if index == 0 else 7, 2),
        )
        parent.columnconfigure(0, weight=1)
        ttk.Entry(parent, textvariable=variable, state="readonly").grid(
            row=row + 1, column=0, sticky="ew", padx=(0, 5)
        )
        if command is not None:
            ttk.Button(parent, text="…", width=3, command=command).grid(
                row=row + 1, column=1, sticky="e"
            )
        else:
            ttk.Label(parent, text="", style="Panel.TLabel", width=3).grid(
                row=row + 1, column=1, sticky="e"
            )

    def _add_summary_row(
        self,
        parent: ttk.Labelframe,
        row: int,
        label: str,
        variable: tk.StringVar,
    ) -> None:
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(
            row=row, column=0, sticky="w", pady=2
        )
        ttk.Label(parent, textvariable=variable, style="SmallBold.TLabel").grid(
            row=row, column=1, sticky="e", pady=2
        )

    def _maximize_initial_window(self) -> None:
        """Maximize the dashboard once so all major workflow panels are visible."""

        if self._initial_workspace_maximized:
            return
        try:
            if sys.platform.startswith("win"):
                self.root.state("zoomed")
            else:
                self.root.attributes("-zoomed", True)
            self._initial_workspace_maximized = True
        except tk.TclError:
            # Keep the configured 1680x1000 geometry if the window manager
            # does not support a maximized state.
            self._initial_workspace_maximized = True

    def _initialize_expanded_workspace(self) -> None:
        """Set an immediately usable, fully expanded first-view layout."""

        self._maximize_initial_window()
        try:
            self.root.update_idletasks()
        except tk.TclError:
            return
        self._set_initial_sash_positions()
        for canvas_name in ("sidebar_canvas", "lattice_canvas"):
            canvas = getattr(self, canvas_name, None)
            if canvas is not None:
                try:
                    canvas.yview_moveto(0.0)
                except tk.TclError:
                    pass

    def _set_initial_sash_positions(self) -> None:
        """Arrange all primary panes without requiring initial manual dragging."""

        try:
            main_width = max(self.main_pane.winfo_width(), 1220)
            sidebar_width = min(335, max(300, int(main_width * 0.19)))
            self.main_pane.sashpos(0, sidebar_width)
        except tk.TclError:
            pass
        try:
            maps_width = max(self.maps_pane.winfo_width(), 900)
            self.maps_pane.sashpos(0, int(maps_width * 0.50))
        except tk.TclError:
            pass
        try:
            content_height = max(self.content_pane.winfo_height(), 760)
            # Balanced opening view: maps and the XRD/lattice workspace both
            # receive roughly half of the available vertical working area.
            self.content_pane.sashpos(0, int(content_height * 0.50))
        except tk.TclError:
            pass
        try:
            xrd_height = max(self.xrd_pane.winfo_height(), 360)
            # Keep the complete XRD chart and lattice-analysis panel visible;
            # the trace-key table remains accessible directly below it.
            self.xrd_pane.sashpos(0, int(xrd_height * 0.79))
        except tk.TclError:
            pass
        try:
            viewer_width = max(self.viewer_pane.winfo_width(), 900)
            lattice_panel_width = min(360, max(295, int(viewer_width * 0.23)))
            self.viewer_pane.sashpos(0, max(540, viewer_width - lattice_panel_width))
        except (tk.TclError, AttributeError):
            pass

    def _refresh_lattice_scope_hint(self) -> None:
        """Update the batch-scope description with the current selected-point count."""

        if not hasattr(self, "lattice_scope_help_var"):
            return
        scope = self.lattice_scope_var.get()
        selected_count = len(self.selected_rows)
        if scope == LATTICE_SCOPE_SELECTED_PHASE_POINTS:
            if selected_count == 0:
                message = (
                    "Selected phase-map points: none selected. Select one or more "
                    "phase-map points before starting a batch lattice calculation."
                )
            elif selected_count == 1:
                message = (
                    "Selected phase-map points: 1 DAT will be calculated using the "
                    "enabled hkl rows and x-axis ranges below."
                )
            else:
                message = (
                    f"Selected phase-map points: {selected_count} DAT files will be "
                    "calculated using the enabled hkl rows and x-axis ranges below."
                )
        else:
            message = (
                "Active displayed trace: only the selected reference XRD trace will "
                "be analysed."
            )
        self.lattice_scope_help_var.set(message)

    def _on_lattice_scope_changed(self, _event=None) -> None:
        self._refresh_lattice_scope_hint()

    # =====================================================
    # Keyboard shortcuts
    # =====================================================

    def _bind_global_shortcuts(self) -> None:
        self.root.bind_all("<KeyPress-Control_L>", self._set_control_down, add="+")
        self.root.bind_all("<KeyPress-Control_R>", self._set_control_down, add="+")
        self.root.bind_all("<KeyRelease-Control_L>", self._set_control_up, add="+")
        self.root.bind_all("<KeyRelease-Control_R>", self._set_control_up, add="+")
        self.root.bind_all("<Escape>", self._on_escape, add="+")
        self.root.bind_all("<KeyPress-p>", self._on_global_plot_shortcut, add="+")
        self.root.bind_all("<KeyPress-P>", self._on_global_plot_shortcut, add="+")

    def _set_control_down(self, _event=None) -> None:
        self._control_key_down = True

    def _set_control_up(self, _event=None) -> None:
        self._control_key_down = False

    def _on_escape(self, _event=None) -> None:
        self._clear_selection()

    def _on_global_plot_shortcut(self, _event=None) -> None:
        if self.project_loaded and self.selected_rows:
            self._show_selected_xrd_overlay()

    # =====================================================
    # Phase/XRD project loading
    # =====================================================

    def _select_excel_workbook(self) -> None:
        filename = filedialog.askopenfilename(
            parent=self.root,
            title="Select the phase/cluster Excel workbook",
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not filename:
            return

        original_excel = Path(filename)
        if original_excel.suffix.lower() not in {".xlsx", ".xlsm"}:
            self._show_message(
                "Unsupported workbook",
                "Please select an .xlsx or .xlsm workbook.",
                "error",
            )
            return

        save_excel = original_excel.with_name(
            f"{original_excel.stem}{EDITED_FILE_SUFFIX}{original_excel.suffix}"
        )
        active_excel = original_excel
        if PREFER_EXISTING_EDITED_FILE and save_excel.exists():
            use_existing = messagebox.askyesno(
                title="Existing edited workbook found",
                message=(
                    "An edited workbook already exists:\n\n"
                    f"{save_excel.name}\n\n"
                    "Yes: continue editing that workbook.\n"
                    "No: restart from the selected original workbook and overwrite the edited copy."
                ),
                parent=self.root,
            )
            if use_existing:
                active_excel = save_excel

        self.original_excel_file = original_excel
        self.input_excel_file = active_excel
        self.save_excel_file = save_excel
        self._refresh_path_variables()
        if self.dat_dir is not None:
            self._load_project()
        else:
            self._set_status("Phase workbook selected. Select the DAT root folder to load the project.")

    def _select_dat_folder(self) -> None:
        folder = filedialog.askdirectory(
            parent=self.root,
            title="Select the root folder containing DAT XRD files",
            mustexist=True,
        )
        if not folder:
            return

        self.dat_dir = Path(folder)
        self._refresh_path_variables()
        if self.input_excel_file is not None:
            self._load_project()
        else:
            self._set_status("DAT root folder selected. Select the phase workbook to load the project.")

    def _reload_project(self) -> None:
        if self.input_excel_file is None or self.dat_dir is None:
            self._show_message(
                "Project paths are incomplete",
                "Select both a phase workbook and a DAT root folder first.",
                "warning",
            )
            return
        self._load_project()

    def _load_project(self) -> None:
        try:
            self._validate_project_paths()
            self.workbook, self.worksheet = self._prepare_editable_workbook()
            self.excel_df = self._read_phase_excel_table()
            self.data_df = self._prepare_phase_plot_data()
            self.dat_index = build_dat_index(self.dat_dir)

            self.cluster_color_map.clear()
            self.cluster_family_map.clear()
            self.selected_rows.clear()
            self.selected_performance_rows.clear()
            self._build_phase_spatial_index()
            for cluster_label in self.sorted_clusters():
                self._color_for_cluster(cluster_label)
                self._family_for_cluster(cluster_label)

            self.project_loaded = True
            self._refresh_cluster_choices()
            self._refresh_path_variables()
            self._refresh_project_summary()
            self._redraw_phase_map(preserve_view=False)
            self._sync_performance_selection(redraw=True)
            self._set_xrd_placeholder(
                "Select a phase-map point, then click the selected point again to display its XRD pattern."
            )
            self._set_status(
                f"Loaded {len(self.data_df)} phase coordinate record(s) from {self.input_excel_file.name}."
            )
        except Exception as error:
            self.project_loaded = False
            self.selected_rows.clear()
            self.selected_performance_rows.clear()
            self._refresh_project_summary()
            self._set_phase_placeholder("Phase project could not be loaded.")
            self._set_property_placeholder_if_no_dataset()
            self._set_xrd_placeholder("Phase project could not be loaded.")
            self._set_status(f"Project loading failed: {error}")
            self._show_message("Could not load phase project", str(error), "error")

    def _validate_project_paths(self) -> None:
        if self.input_excel_file is None or not self.input_excel_file.exists():
            raise FileNotFoundError("The active phase Excel workbook was not found.")
        if self.save_excel_file is None:
            raise FileNotFoundError("The edited phase Excel output path was not defined.")
        if self.dat_dir is None or not self.dat_dir.exists() or not self.dat_dir.is_dir():
            raise FileNotFoundError("The DAT root folder was not found.")

    def _prepare_editable_workbook(self):
        if self.input_excel_file is None or self.save_excel_file is None:
            raise RuntimeError("Phase workbook paths are not configured.")

        source = self.input_excel_file.resolve()
        target = self.save_excel_file.resolve()
        if source != target:
            shutil.copy2(self.input_excel_file, self.save_excel_file)
            self.input_excel_file = self.save_excel_file

        keep_vba = self.save_excel_file.suffix.lower() == ".xlsm"
        workbook = load_workbook(self.save_excel_file, keep_vba=keep_vba)
        worksheet = workbook.worksheets[SHEET_NAME] if isinstance(SHEET_NAME, int) else workbook[SHEET_NAME]
        return workbook, worksheet

    def _read_phase_excel_table(self) -> pd.DataFrame:
        if self.input_excel_file is None:
            raise RuntimeError("No active phase workbook is available.")
        header = 0 if EXCEL_HAS_HEADER else None
        dataframe = pd.read_excel(self.input_excel_file, sheet_name=SHEET_NAME, header=header)
        required_columns = max(DAT_FILENAME_COLUMN, X_COLUMN, Y_COLUMN, CLUSTER_COLUMN)
        if dataframe.shape[1] < required_columns:
            raise ValueError(
                f"The phase worksheet must contain at least {required_columns} columns."
            )
        return dataframe

    def _prepare_phase_plot_data(self) -> pd.DataFrame:
        if self.excel_df is None:
            raise RuntimeError("Phase Excel data were not loaded.")

        first_data_row = 2 if EXCEL_HAS_HEADER else 1
        dataframe = pd.DataFrame(
            {
                "dat_filename": self.excel_df.iloc[:, DAT_FILENAME_COLUMN - 1],
                "x": self.excel_df.iloc[:, X_COLUMN - 1],
                "y": self.excel_df.iloc[:, Y_COLUMN - 1],
                "cluster_raw": self.excel_df.iloc[:, CLUSTER_COLUMN - 1],
                "_excel_row": np.arange(first_data_row, first_data_row + len(self.excel_df), dtype=int),
            }
        )
        dataframe = dataframe.dropna(subset=["dat_filename", "x", "y", "cluster_raw"]).copy()
        dataframe["x"] = pd.to_numeric(dataframe["x"], errors="coerce")
        dataframe["y"] = pd.to_numeric(dataframe["y"], errors="coerce")
        dataframe = dataframe.dropna(subset=["x", "y"]).copy()
        dataframe["cluster"] = dataframe["cluster_raw"].apply(normalize_cluster_value)
        dataframe = dataframe[["dat_filename", "x", "y", "cluster", "_excel_row"]].reset_index(drop=True)
        if dataframe.empty:
            raise ValueError("No valid phase coordinate records were found in the workbook.")
        return dataframe

    def _write_clusters_to_excel(self, data_row_indices: Iterable[int], new_cluster: str) -> None:
        if self.data_df is None or self.workbook is None or self.worksheet is None:
            raise RuntimeError("No editable phase workbook is loaded.")
        if self.save_excel_file is None:
            raise RuntimeError("The edited phase workbook output path is not defined.")

        for data_row_index in data_row_indices:
            excel_row = int(self.data_df.at[data_row_index, "_excel_row"])
            self.worksheet.cell(row=excel_row, column=CLUSTER_COLUMN).value = int(new_cluster)
        self.workbook.save(self.save_excel_file)

    # =====================================================
    # Correlated property workbook import and mapping
    # =====================================================

    def _select_performance_workbook(self) -> None:
        filename = filedialog.askopenfilename(
            parent=self.root,
            title="Select the correlated property Excel workbook",
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not filename:
            return

        self.performance_excel_file = Path(filename)
        try:
            self._load_performance_workbook()
        except Exception as error:
            self.performance_excel_file = None
            self.performance_df = None
            self.performance_metric_columns = []
            self.current_property_column = None
            self.performance_coordinate_pitch = None
            self.recommended_match_tolerance = None
            self.match_tolerance_var.set("Auto")
            self.recommended_tolerance_var.set(
                "Recommended tolerance: import a property workbook first."
            )
            self.property_combo.configure(values=[])
            self.property_select_var.set("")
            self._refresh_path_variables()
            self._set_property_placeholder("Property workbook could not be loaded.")
            self._show_message("Could not load property workbook", str(error), "error")

    def _load_performance_workbook(self) -> None:
        if self.performance_excel_file is None:
            raise RuntimeError("No property workbook was selected.")
        if not self.performance_excel_file.exists():
            raise FileNotFoundError("The selected property workbook was not found.")

        raw = pd.read_excel(self.performance_excel_file, sheet_name=0, header=0)
        if raw.shape[1] < 3:
            raise ValueError(
                "The property worksheet must have at least three columns: X coordinate, Y coordinate, and one property column."
            )

        raw.columns = ensure_unique_column_names(raw.columns)
        self.performance_raw_columns = list(raw.columns)
        x_column = self.performance_raw_columns[0]
        y_column = self.performance_raw_columns[1]

        clean = raw.copy()
        clean["_source_excel_row"] = np.arange(2, 2 + len(clean), dtype=int)
        clean["_x"] = pd.to_numeric(clean[x_column], errors="coerce")
        clean["_y"] = pd.to_numeric(clean[y_column], errors="coerce")
        clean = clean.dropna(subset=["_x", "_y"]).reset_index(drop=True)
        if clean.empty:
            raise ValueError("No valid numeric coordinate pairs were found in columns 1 and 2.")

        metric_columns: list[str] = []
        for column in self.performance_raw_columns[2:]:
            values = pd.to_numeric(clean[column], errors="coerce")
            if values.notna().any():
                metric_columns.append(column)

        if not metric_columns:
            raise ValueError(
                "No numeric property columns were detected after the first two coordinate columns."
            )

        self.performance_df = clean
        self.performance_x_column = x_column
        self.performance_y_column = y_column
        self.performance_metric_columns = metric_columns
        self.current_property_column = metric_columns[0]
        self.property_select_var.set(self.current_property_column)
        self.property_combo.configure(values=metric_columns)
        self.selected_performance_rows.clear()
        self._build_performance_spatial_layout()
        self._refresh_path_variables()
        self._refresh_project_summary()
        self._sync_performance_selection(redraw=True)
        self.performance_info_var.set(
            f"{len(clean)} coordinate row(s); {len(metric_columns)} numeric property column(s)."
        )
        self._set_status(
            f"Imported property workbook {self.performance_excel_file.name}. "
            f"Showing {self.current_property_column}."
        )

    def _on_property_column_changed(self, _event=None) -> None:
        selected_column = self.property_select_var.get().strip()
        if not selected_column or selected_column not in self.performance_metric_columns:
            return
        self.current_property_column = selected_column
        self._redraw_property_map(preserve_view=False)
        self._set_status(f"Property map changed to {selected_column}.")

    def _build_performance_spatial_layout(self) -> None:
        if self.performance_df is None or self.performance_df.empty:
            self._performance_grid_ready = False
            self.performance_coordinate_pitch = None
            self.recommended_match_tolerance = None
            self.recommended_tolerance_var.set(
                "Recommended tolerance: import a property workbook first."
            )
            return

        self.performance_x_values = np.sort(self.performance_df["_x"].unique().astype(float))
        self.performance_y_values = np.sort(self.performance_df["_y"].unique().astype(float))
        self.performance_x_edges = make_cell_edges(self.performance_x_values)
        self.performance_y_edges = make_cell_edges(self.performance_y_values)
        self._performance_grid_ready = True

        self.performance_coordinate_pitch = self._estimate_property_coordinate_pitch()
        if self.performance_coordinate_pitch is None:
            self.recommended_match_tolerance = None
            self.recommended_tolerance_var.set(
                "Recommended tolerance: not available for this coordinate layout."
            )
            self.matching_rule_var.set(
                "Enter a maximum distance manually. Matches farther than it are ignored."
            )
            return

        self.recommended_match_tolerance = (
            MATCH_TOLERANCE_RECOMMENDED_FACTOR * self.performance_coordinate_pitch
        )
        self.match_tolerance_var.set(f"{self.recommended_match_tolerance:.6g}")
        self.recommended_tolerance_var.set(
            "Recommended: "
            f"{format_number(self.recommended_match_tolerance)} coordinate units "
            f"(75% of median property-point pitch {format_number(self.performance_coordinate_pitch)})."
        )
        self.matching_rule_var.set(
            "Only nearest property points within the maximum distance are linked, displayed, and exported."
        )

    def _estimate_property_coordinate_pitch(self) -> float | None:
        """Estimate a robust local property-map pitch without SciPy dependencies."""

        if self.performance_df is None or self.performance_df.empty:
            return None

        coordinates = self.performance_df[["_x", "_y"]].drop_duplicates().to_numpy(dtype=float)
        if len(coordinates) < 2:
            return None

        # For non-collinear coordinate clouds, Delaunay edges provide a scalable
        # approximation to each point's nearest neighbour distance.
        if len(coordinates) >= 3:
            try:
                triangulation = Triangulation(coordinates[:, 0], coordinates[:, 1])
                edges = triangulation.edges
                if edges.size:
                    edge_lengths = np.hypot(
                        coordinates[edges[:, 0], 0] - coordinates[edges[:, 1], 0],
                        coordinates[edges[:, 0], 1] - coordinates[edges[:, 1], 1],
                    )
                    nearest = np.full(len(coordinates), np.inf, dtype=float)
                    np.minimum.at(nearest, edges[:, 0], edge_lengths)
                    np.minimum.at(nearest, edges[:, 1], edge_lengths)
                    finite_nearest = nearest[np.isfinite(nearest) & (nearest > 0)]
                    if finite_nearest.size:
                        return float(np.median(finite_nearest))
            except (RuntimeError, ValueError):
                pass

        # Collinear or very small datasets: derive the pitch from unique axis gaps.
        candidate_steps: list[float] = []
        for axis_values in (coordinates[:, 0], coordinates[:, 1]):
            sorted_values = np.sort(np.unique(axis_values))
            gaps = np.diff(sorted_values)
            gaps = gaps[np.isfinite(gaps) & (gaps > 0)]
            if gaps.size:
                candidate_steps.append(float(np.median(gaps)))
        return float(min(candidate_steps)) if candidate_steps else None

    def _active_match_tolerance(self, strict: bool = False) -> float | None:
        """Return the user tolerance, falling back to the recommendation when appropriate."""

        if self.performance_df is None:
            return None
        raw_value = self.match_tolerance_var.get().strip()
        if not raw_value or raw_value.lower() in {"auto", "recommended"}:
            return self.recommended_match_tolerance
        try:
            tolerance = float(raw_value)
        except ValueError:
            if strict:
                raise ValueError("Maximum distance must be a non-negative number, 'Auto', or 'Recommended'.")
            return self.recommended_match_tolerance
        if not np.isfinite(tolerance) or tolerance < 0:
            if strict:
                raise ValueError("Maximum distance must be a finite non-negative number.")
            return self.recommended_match_tolerance
        return tolerance

    def _apply_match_tolerance(self, _event=None) -> None:
        if self.performance_df is None:
            return
        try:
            tolerance = self._active_match_tolerance(strict=True)
        except ValueError as error:
            self._show_message("Invalid matching tolerance", str(error), "warning")
            self._use_recommended_match_tolerance()
            return
        if tolerance is None:
            self._show_message(
                "No recommended tolerance available",
                "Import a valid property workbook or enter a non-negative maximum distance manually.",
                "warning",
            )
            return
        self.match_tolerance_var.set(f"{tolerance:.6g}")
        self._sync_performance_selection(redraw=True)
        self._set_status(
            f"Phase-to-property maximum matching distance set to {format_number(tolerance)} coordinate units."
        )

    def _use_recommended_match_tolerance(self) -> None:
        if self.recommended_match_tolerance is None:
            self._show_message(
                "No recommended tolerance available",
                "Import a valid property workbook or enter a non-negative maximum distance manually.",
                "warning",
            )
            return
        self.match_tolerance_var.set(f"{self.recommended_match_tolerance:.6g}")
        self._sync_performance_selection(redraw=True)
        self._set_status(
            "Applied the automatically recommended phase-to-property matching tolerance."
        )

    def _on_property_interpolation_changed(self) -> None:
        self.property_interpolation_enabled = bool(self.property_interpolation_var.get())
        self._redraw_property_map(preserve_view=True)

    # =====================================================
    # DAT location and embedded XRD display
    # =====================================================

    def _find_dat_file(self, filename_value) -> Path | None:
        if self.dat_dir is None:
            return None

        filename = str(filename_value).strip()
        raw_path = Path(filename)
        candidates: list[Path] = []
        if raw_path.is_absolute():
            candidates.append(raw_path)
        else:
            candidates.append(self.dat_dir / raw_path)

        if raw_path.suffix == "":
            if raw_path.is_absolute():
                candidates.append(raw_path.with_suffix(".dat"))
            else:
                candidates.append((self.dat_dir / raw_path).with_suffix(".dat"))

        for candidate in candidates:
            if candidate.exists() and candidate.is_file():
                return candidate

        basename = raw_path.name
        if Path(basename).suffix == "":
            basename = f"{basename}.dat"
        indexed_paths = self.dat_index.get(basename.lower(), [])
        if len(indexed_paths) > 1:
            print(f"Multiple DAT files named {basename} were found. Using: {indexed_paths[0]}")
        return indexed_paths[0] if indexed_paths else None

    def _show_xrd_plot(self, data_row_index: int) -> None:
        trace, reason = self._read_trace(data_row_index)
        if trace is None:
            self._show_message("Could not display XRD pattern", reason, "error")
            return

        self._render_xrd_traces([trace], selected_count=1, title="Selected XRD pattern")
        row = trace[1]
        self._set_status(
            f"Displayed {trace[2].name} at phase coordinate {format_coordinate(row['x'], row['y'])}."
        )

    def _show_selected_xrd_overlay(self) -> None:
        if not self.project_loaded or self.data_df is None:
            self._show_message("No project loaded", "Load a phase workbook and a DAT root folder first.", "warning")
            return

        selected_indices = sorted(self.selected_rows)
        if not selected_indices:
            self._show_message("No selected points", "Select one or more phase-map points before plotting XRD patterns.", "warning")
            return
        if len(selected_indices) == 1:
            self._show_xrd_plot(selected_indices[0])
            return

        traces: list[tuple[int, pd.Series, Path, np.ndarray, np.ndarray]] = []
        skipped: list[tuple[str, str]] = []
        for data_row_index in selected_indices:
            trace, reason = self._read_trace(data_row_index)
            if trace is None:
                filename = Path(str(self.data_df.at[data_row_index, "dat_filename"])).name
                skipped.append((filename, reason))
            else:
                traces.append(trace)

        if not traces:
            details = "\n".join(f"{name}: {reason}" for name, reason in skipped[:12])
            if len(skipped) > 12:
                details += "\n…"
            self._show_message(
                "No XRD patterns could be plotted",
                "None of the selected DAT files could be located and read.\n\n" + details,
                "error",
            )
            return

        traces.sort(key=lambda item: (cluster_sort_key(str(item[1]["cluster"])), int(item[0])))
        self._render_xrd_traces(
            traces,
            selected_count=len(selected_indices),
            title="Selected XRD patterns",
            skipped=skipped,
        )
        self._set_status(
            f"Displayed {len(traces)} XRD pattern(s) from {len(selected_indices)} selected phase point(s)."
        )

    def _read_trace(
        self, data_row_index: int
    ) -> tuple[tuple[int, pd.Series, Path, np.ndarray, np.ndarray] | None, str]:
        if self.data_df is None:
            return None, "No phase project is currently loaded."

        row = self.data_df.loc[data_row_index]
        dat_path = self._find_dat_file(row["dat_filename"])
        if dat_path is None:
            return None, "DAT file not found."

        try:
            two_theta, intensity = read_xrd_dat(dat_path, skiprows=DAT_SKIPROWS)
        except Exception as error:
            return None, str(error)
        return (data_row_index, row, dat_path, two_theta, intensity), ""

    def _render_xrd_traces(
        self,
        traces: list[tuple[int, pd.Series, Path, np.ndarray, np.ndarray]],
        selected_count: int,
        title: str,
        skipped: list[tuple[str, str]] | None = None,
    ) -> None:
        # A new XRD display is a fresh analysis context. Peak ranges and fitted
        # positions must never be silently reused for a different spectrum.
        self.current_xrd_traces = list(traces)
        self._reset_lattice_analysis(clear_trace=False, redraw=False)
        self.xrd_fig.clear()
        self.xrd_ax = self.xrd_fig.add_subplot(111)
        self.xrd_ax.set_facecolor(PLOT_BACKGROUND)
        self._clear_trace_table()

        traces_per_cluster: dict[str, int] = defaultdict(int)
        for _, row, _, _, _ in traces:
            traces_per_cluster[str(row["cluster"])] += 1
        trace_rank_within_cluster: dict[str, int] = defaultdict(int)

        for trace_number, (_, row, dat_path, two_theta, intensity) in enumerate(traces, start=1):
            cluster_label = str(row["cluster"])
            shade_rank = trace_rank_within_cluster[cluster_label]
            trace_rank_within_cluster[cluster_label] += 1
            color = self._color_for_overlay_trace(
                cluster_label,
                shade_rank,
                traces_per_cluster[cluster_label],
            )
            self.xrd_ax.plot(
                two_theta,
                intensity,
                color=color,
                linewidth=XRD_LINEWIDTH,
                alpha=XRD_ALPHA,
            )

            tag_name = f"trace_{trace_number}"
            self.trace_tree.tag_configure(tag_name, foreground=to_hex(color))
            self.trace_tree.insert(
                "",
                "end",
                values=(
                    "━━━━",
                    dat_path.name,
                    f"C{cluster_label}",
                    format_coordinate(row["x"], row["y"]),
                    "Plotted",
                ),
                tags=(tag_name,),
            )

        self.xrd_ax.set_xlabel(self._xrd_axis_plot_label(), fontsize=10.5, color=TEXT_COLOR)
        self.xrd_ax.set_ylabel("Intensity (a.u.)", fontsize=10.5, color=TEXT_COLOR)
        self.xrd_ax.set_title(
            f"{title} ({len(traces)} of {selected_count} selected phase point(s))",
            fontsize=11.2,
            color=TEXT_COLOR,
            pad=9,
        )
        self.xrd_ax.tick_params(colors=TEXT_COLOR, labelsize=9)
        self.xrd_ax.grid(alpha=0.19, color="#9BAFC2")
        self.xrd_fig.subplots_adjust(left=0.08, right=0.985, top=0.89, bottom=0.14)
        self.xrd_canvas.draw_idle()

        skipped = skipped or []
        for skipped_number, (filename, reason) in enumerate(skipped, start=1):
            tag_name = f"skipped_{skipped_number}"
            self.trace_tree.tag_configure(tag_name, foreground=DANGER_COLOR)
            self.trace_tree.insert(
                "", "end", values=("", filename, "-", "-", f"Skipped: {reason}"), tags=(tag_name,)
            )

        if skipped:
            self.trace_summary_var.set(f"{len(traces)} plotted; {len(skipped)} skipped")
        else:
            self.trace_summary_var.set(
                f"{len(traces)} pattern(s) shown; matching clusters use matching colour families"
            )
        self._update_lattice_trace_choices()
        self._refresh_lattice_annotations()

    def _set_xrd_placeholder(self, message: str) -> None:
        self.current_xrd_traces = []
        self._reset_lattice_analysis(clear_trace=True, redraw=False)
        self.xrd_fig.clear()
        self.xrd_ax = self.xrd_fig.add_subplot(111)
        self.xrd_ax.set_facecolor(PLOT_BACKGROUND)
        self.xrd_ax.axis("off")
        self.xrd_ax.text(
            0.5, 0.5, message,
            ha="center", va="center", transform=self.xrd_ax.transAxes,
            fontsize=8.9, color=MUTED_TEXT_COLOR, wrap=True, fontfamily="Segoe UI",
        )
        self.xrd_fig.subplots_adjust(left=0.04, right=0.985, top=0.94, bottom=0.06)
        self.xrd_canvas.draw_idle()
        self._clear_trace_table()
        self.trace_summary_var.set("No XRD pattern is currently displayed")

    def _clear_trace_table(self) -> None:
        for item in self.trace_tree.get_children():
            self.trace_tree.delete(item)

    def _clear_xrd_viewer(self) -> None:
        self._set_xrd_placeholder("XRD viewer cleared. The phase-map selection was retained.")
        self._set_status("XRD viewer cleared. The current phase selection was retained.")

    # =====================================================
    # Lattice-parameter analysis
    # =====================================================

    @staticmethod
    def _pseudo_voigt(
        x_values: np.ndarray,
        amplitude: float,
        centre: float,
        fwhm: float,
        eta: float,
    ) -> np.ndarray:
        """Area-unscaled pseudo-Voigt profile with peak height ``amplitude``."""

        width = max(abs(float(fwhm)), np.finfo(float).eps)
        relative = (np.asarray(x_values, dtype=float) - float(centre)) / width
        gaussian = np.exp(-4.0 * np.log(2.0) * relative**2)
        lorentzian = 1.0 / (1.0 + 4.0 * relative**2)
        return float(amplitude) * (float(eta) * lorentzian + (1.0 - float(eta)) * gaussian)

    def _xrd_toolbar_navigation_is_active(self) -> bool:
        return bool(getattr(self.xrd_toolbar, "mode", ""))

    def _on_xrd_canvas_click(self, event) -> None:
        """Handle direct peak-range selection before ordinary phase deselection."""

        if (
            self._lattice_pick_peak_index is not None
            and event.button == MouseButton.LEFT
            and event.inaxes is self.xrd_ax
            and event.xdata is not None
            and not self._xrd_toolbar_navigation_is_active()
        ):
            picked_x = float(event.xdata)
            self._lattice_pick_clicks.append(picked_x)
            peak_number = self._lattice_pick_peak_index + 1
            if len(self._lattice_pick_clicks) == 1:
                self.lattice_pick_status_var.set(
                    f"Peak {peak_number}: left bound = {picked_x:.4f} {self._xrd_axis_range_suffix()}. Click the right bound on the XRD plot."
                )
                self._refresh_lattice_annotations()
                return

            left_bound, right_bound = sorted(self._lattice_pick_clicks[:2])
            if np.isclose(left_bound, right_bound):
                self._lattice_pick_clicks = []
                self.lattice_pick_status_var.set(
                    f"Peak {peak_number}: bounds are identical. Click the left bound again."
                )
                return
            self.lattice_peak_ranges[self._lattice_pick_peak_index] = (left_bound, right_bound)
            self._lattice_pick_peak_index = None
            self._lattice_pick_clicks = []
            self.lattice_last_result = None
            self.lattice_batch_results = []
            self.lattice_batch_failures = []
            self.lattice_batch_scope = None
            self._clear_lattice_result_tree()
            self.lattice_result_var.set("Peak range updated. Fit the selected peak ranges to calculate lattice parameters.")
            self._update_lattice_peak_range_labels()
            self._refresh_lattice_annotations()
            self.lattice_pick_status_var.set(
                f"Range saved for peak {peak_number}: {left_bound:.4f}–{right_bound:.4f} {self._xrd_axis_range_suffix()}."
            )
            self._set_status(f"Saved XRD fit range for peak {peak_number}.")
            return

        # Outside of an active range-pick operation, preserve the existing rule
        # that a click in the XRD panel clears the phase-map selection.
        self._on_non_phase_canvas_click(event)

    def _update_lattice_trace_choices(self) -> None:
        """Populate the active-trace selector from the XRD curves currently shown."""

        choices: list[str] = []
        self._lattice_trace_choice_to_trace = {}
        for position, trace in enumerate(self.current_xrd_traces, start=1):
            _, row, dat_path, _, _ = trace
            choice = (
                f"{position}. {dat_path.name} | C{row['cluster']} | "
                f"{format_coordinate(row['x'], row['y'])}"
            )
            choices.append(choice)
            self._lattice_trace_choice_to_trace[choice] = trace
        self.lattice_trace_combo.configure(values=choices)
        if choices:
            self.lattice_trace_var.set(choices[0])
            self.lattice_pick_status_var.set(
                "Choose a peak row, then pick its left and right bounds on the XRD plot."
            )
        else:
            self.lattice_trace_var.set("")
            self.lattice_pick_status_var.set("Display an XRD trace before selecting peak ranges.")

    def _active_lattice_trace(
        self,
    ) -> tuple[int, pd.Series, Path, np.ndarray, np.ndarray] | None:
        trace = self._lattice_trace_choice_to_trace.get(self.lattice_trace_var.get())
        if trace is not None:
            return trace
        return self.current_xrd_traces[0] if self.current_xrd_traces else None

    def _on_lattice_trace_changed(self, _event=None) -> None:
        self._clear_lattice_peak_ranges()
        trace = self._active_lattice_trace()
        if trace is not None:
            self._set_status(f"Active lattice-analysis trace changed to {trace[2].name}.")

    def _xrd_axis_spec(self) -> dict[str, object]:
        """Return the selected DAT horizontal-axis convention."""

        return XRD_AXIS_UNITS.get(self.xrd_axis_unit_var.get(), XRD_AXIS_UNITS[DEFAULT_XRD_AXIS_UNIT])

    def _xrd_axis_plot_label(self) -> str:
        return str(self._xrd_axis_spec()["plot_label"])

    def _xrd_axis_short_label(self) -> str:
        return str(self._xrd_axis_spec()["short_label"])

    def _xrd_axis_range_suffix(self) -> str:
        return str(self._xrd_axis_spec()["range_suffix"])

    def _lattice_axis_requires_wavelength(self) -> bool:
        return bool(self._xrd_axis_spec()["uses_wavelength"])

    def _xrd_axis_conversion_note(self) -> str:
        return str(self._xrd_axis_spec()["conversion_note"])

    def _d_spacing_from_x_axis(self, position: float, wavelength: float | None) -> float:
        """Convert a fitted DAT x-position to d-spacing in Angstrom."""

        x_value = float(position)
        if not np.isfinite(x_value) or x_value <= 0:
            raise ValueError("The fitted peak position must be a finite positive x-axis value.")

        axis_kind = str(self._xrd_axis_spec()["kind"])
        if axis_kind == "two_theta":
            if wavelength is None or not np.isfinite(wavelength) or wavelength <= 0:
                raise ValueError("A positive X-ray wavelength is required when the DAT x-axis is 2theta.")
            theta_radians = np.deg2rad(x_value / 2.0)
            sine_theta = float(np.sin(theta_radians))
            if sine_theta <= 0:
                raise ValueError("The fitted 2theta value is physically invalid for Bragg-law conversion.")
            return float(wavelength / (2.0 * sine_theta))

        if axis_kind == "q_angstrom":
            return float(2.0 * np.pi / x_value)
        if axis_kind == "q_nm":
            return float(20.0 * np.pi / x_value)
        if axis_kind == "k_angstrom":
            return float(1.0 / x_value)
        if axis_kind == "k_nm":
            return float(10.0 / x_value)
        raise ValueError(f"Unsupported DAT x-axis convention: {self.xrd_axis_unit_var.get()}")

    def _update_lattice_result_tree_headers(self) -> None:
        if not hasattr(self, "lattice_result_tree"):
            return
        short_label = self._xrd_axis_short_label()
        self.lattice_result_tree.heading("position", text=f"Pos. ({short_label})")
        self.lattice_result_tree.heading("fwhm", text=f"FWHM ({self._xrd_axis_range_suffix()})")

    def _update_lattice_axis_controls(self) -> None:
        """Update labels/state that depend on whether the input axis is angular or reciprocal-space."""

        requires_wavelength = self._lattice_axis_requires_wavelength()
        if hasattr(self, "lattice_wavelength_label"):
            if requires_wavelength:
                self.lattice_wavelength_label.configure(text="X-ray wavelength (Angstrom)")
            else:
                self.lattice_wavelength_label.configure(text="X-ray wavelength (Angstrom; not used for q/k)")
        if hasattr(self, "lattice_wavelength_entry"):
            self.lattice_wavelength_entry.configure(state="normal" if requires_wavelength else "disabled")
        if hasattr(self, "lattice_axis_note_var"):
            self.lattice_axis_note_var.set(self._xrd_axis_conversion_note())
        self._update_lattice_result_tree_headers()

    def _on_xrd_axis_unit_changed(self, _event=None) -> None:
        """Apply a new DAT x-axis convention and invalidate incompatible picked ranges."""

        self._clear_lattice_peak_ranges()
        self._update_lattice_axis_controls()
        if hasattr(self, "xrd_ax"):
            self.xrd_ax.set_xlabel(self._xrd_axis_plot_label(), fontsize=10.5, color=TEXT_COLOR)
            try:
                self.xrd_canvas.draw_idle()
            except (tk.TclError, AttributeError):
                pass
        self.lattice_result_var.set(
            f"DAT x-axis set to {self._xrd_axis_short_label()}. Previous peak ranges and fitted results were cleared."
        )
        self._set_status(
            f"DAT x-axis convention changed to {self._xrd_axis_short_label()}; select peak ranges again before lattice fitting."
        )

    def _on_lattice_structure_changed(self, _event=None) -> None:
        self.lattice_last_result = None
        self.lattice_batch_results = []
        self.lattice_batch_failures = []
        self.lattice_batch_scope = None
        self._clear_lattice_result_tree()
        self.lattice_result_var.set(
            f"Structure set to {self.lattice_structure_var.get()}. Select any usable hkl/range rows; unselected reflections are ignored."
        )
        self._rebuild_lattice_peak_rows()

    def _requested_lattice_peak_count(self) -> int:
        try:
            requested = int(self.lattice_peak_count_var.get())
        except ValueError:
            requested = 2
        requested = int(np.clip(requested, LATTICE_PEAK_COUNT_MIN, LATTICE_PEAK_COUNT_MAX))
        self.lattice_peak_count_var.set(str(requested))
        return requested

    def _rebuild_lattice_peak_rows(self, _event=None) -> None:
        """Create optional hkl/range rows while retaining prior user entries."""

        peak_count = self._requested_lattice_peak_count()
        # Changing the configured peak list invalidates any previously fitted/exportable result.
        self.lattice_last_result = None
        self.lattice_batch_results = []
        self.lattice_batch_failures = []
        self.lattice_batch_scope = None
        old_hkls = [variable.get() for variable in self._lattice_peak_hkl_vars]
        old_enabled = [variable.get() for variable in self._lattice_peak_enabled_vars]
        old_ranges = dict(self.lattice_peak_ranges)
        defaults = LATTICE_HKL_DEFAULTS.get(
            self.lattice_structure_var.get(), LATTICE_HKL_DEFAULTS["BCC (a)"]
        )

        for child in self.lattice_peak_rows_frame.winfo_children():
            child.destroy()
        self._lattice_peak_hkl_vars = []
        self._lattice_peak_range_vars = []
        self._lattice_peak_enabled_vars = []
        self.lattice_peak_ranges = {
            index: bounds for index, bounds in old_ranges.items() if index < peak_count
        }
        if self._lattice_pick_peak_index is not None and self._lattice_pick_peak_index >= peak_count:
            self._lattice_pick_peak_index = None
            self._lattice_pick_clicks = []

        for index in range(peak_count):
            row_frame = ttk.Frame(self.lattice_peak_rows_frame, style="Panel.TFrame")
            row_frame.grid(row=index, column=0, sticky="ew", pady=(0 if index == 0 else 4, 0))
            row_frame.columnconfigure(3, weight=1)
            enabled_var = tk.BooleanVar(value=old_enabled[index] if index < len(old_enabled) else True)
            hkl_default = old_hkls[index] if index < len(old_hkls) else defaults[index % len(defaults)]
            hkl_var = tk.StringVar(value=hkl_default)
            range_var = tk.StringVar(value="Not selected")
            self._lattice_peak_enabled_vars.append(enabled_var)
            self._lattice_peak_hkl_vars.append(hkl_var)
            self._lattice_peak_range_vars.append(range_var)

            ttk.Checkbutton(
                row_frame,
                text="Use",
                variable=enabled_var,
                style="Panel.TCheckbutton",
            ).grid(row=0, column=0, sticky="w")
            ttk.Label(row_frame, text=f"P{index + 1}", style="Panel.TLabel", width=3).grid(
                row=0, column=1, sticky="w", padx=(2, 2)
            )
            ttk.Entry(row_frame, textvariable=hkl_var, width=9).grid(
                row=0, column=2, sticky="w", padx=(0, 4)
            )
            ttk.Button(
                row_frame,
                text="Pick",
                width=5,
                command=lambda peak_index=index: self._begin_lattice_range_selection(peak_index),
            ).grid(row=0, column=3, sticky="e", padx=(0, 4))
            ttk.Label(
                row_frame,
                textvariable=range_var,
                style="PanelMuted.TLabel",
                width=18,
            ).grid(row=0, column=4, sticky="e")
        self._update_lattice_peak_range_labels()
        self._on_lattice_content_configure()

    def _update_lattice_peak_range_labels(self) -> None:
        for index, variable in enumerate(self._lattice_peak_range_vars):
            bounds = self.lattice_peak_ranges.get(index)
            variable.set(
                f"{bounds[0]:.3f}–{bounds[1]:.3f} {self._xrd_axis_range_suffix()}" if bounds is not None else "Not selected"
            )

    def _begin_lattice_range_selection(self, peak_index: int) -> None:
        trace = self._active_lattice_trace()
        if trace is None:
            self._show_message(
                "No XRD trace displayed",
                "Display a single XRD pattern or an XRD overlay before selecting a peak range.",
                "warning",
            )
            return
        self._lattice_pick_peak_index = int(peak_index)
        self._lattice_pick_clicks = []
        hkl = self._lattice_peak_hkl_vars[peak_index].get().strip() or "h k l"
        self.lattice_pick_status_var.set(
            f"Peak {peak_index + 1} ({hkl}): click the LEFT bound on the XRD plot ({self._xrd_axis_short_label()})."
        )
        self._set_status(f"Peak-range pick mode active for peak {peak_index + 1}.")
        self._refresh_lattice_annotations()

    def _clear_lattice_peak_ranges(self) -> None:
        self.lattice_peak_ranges.clear()
        self._lattice_pick_peak_index = None
        self._lattice_pick_clicks = []
        self.lattice_last_result = None
        self.lattice_batch_results = []
        self.lattice_batch_failures = []
        self.lattice_batch_scope = None
        self._clear_lattice_result_tree()
        self.lattice_result_var.set("No lattice calculation has been run.")
        self.lattice_pick_status_var.set(
            "Choose a peak row, then pick its left and right bounds on the XRD plot."
        )
        self._update_lattice_peak_range_labels()
        self._refresh_lattice_annotations()

    def _reset_lattice_analysis(self, clear_trace: bool, redraw: bool = True) -> None:
        """Reset peak ranges/fits whenever the displayed spectra change."""

        self.lattice_peak_ranges.clear()
        self._lattice_pick_peak_index = None
        self._lattice_pick_clicks = []
        self.lattice_last_result = None
        self.lattice_batch_results = []
        self.lattice_batch_failures = []
        self.lattice_batch_scope = None
        self._clear_lattice_result_tree()
        self._update_lattice_peak_range_labels()
        if clear_trace:
            self._lattice_trace_choice_to_trace = {}
            self.lattice_trace_var.set("")
            if hasattr(self, "lattice_trace_combo"):
                self.lattice_trace_combo.configure(values=[])
            self.lattice_pick_status_var.set("Display an XRD trace before selecting peak ranges.")
        else:
            self.lattice_pick_status_var.set(
                "Choose a peak row, then pick its left and right bounds on the XRD plot."
            )
        self.lattice_result_var.set("No lattice calculation has been run.")
        if redraw:
            self._refresh_lattice_annotations()

    def _clear_lattice_plot_artists(self) -> None:
        for artist in [*self._lattice_range_artists, *self._lattice_fit_artists]:
            try:
                artist.remove()
            except (ValueError, AttributeError, NotImplementedError):
                pass
        self._lattice_range_artists = []
        self._lattice_fit_artists = []

    def _refresh_lattice_annotations(self) -> None:
        """Draw selected ranges plus fitted baselines/profiles on the embedded XRD axes."""

        if not hasattr(self, "xrd_ax"):
            return
        self._clear_lattice_plot_artists()
        for index, bounds in sorted(self.lattice_peak_ranges.items()):
            left_bound, right_bound = bounds
            span = self.xrd_ax.axvspan(
                left_bound, right_bound, color="#777777", alpha=0.09, zorder=4
            )
            left_line = self.xrd_ax.axvline(
                left_bound, color="#686868", linestyle="--", linewidth=0.75, alpha=0.85, zorder=5
            )
            right_line = self.xrd_ax.axvline(
                right_bound, color="#686868", linestyle="--", linewidth=0.75, alpha=0.85, zorder=5
            )
            self._lattice_range_artists.extend([span, left_line, right_line])

        if self._lattice_pick_peak_index is not None and self._lattice_pick_clicks:
            guide = self.xrd_ax.axvline(
                self._lattice_pick_clicks[0], color="#202020", linestyle=":", linewidth=1.1, zorder=6
            )
            self._lattice_range_artists.append(guide)

        result = self.lattice_last_result
        active_trace = self._active_lattice_trace()
        if result is not None and active_trace is not None and result.get("data_row_index") == active_trace[0]:
            for peak in result.get("peaks", []):
                baseline_line = self.xrd_ax.plot(
                    peak["x_values"],
                    peak["baseline"],
                    color="#595959",
                    linestyle="--",
                    linewidth=0.95,
                    alpha=0.95,
                    zorder=6,
                )[0]
                fit_line = self.xrd_ax.plot(
                    peak["x_values"],
                    peak["fit_total"],
                    color="#A73B3B",
                    linewidth=1.25,
                    alpha=0.98,
                    zorder=7,
                )[0]
                centre_line = self.xrd_ax.axvline(
                    peak["centre_x_axis"], color="#A73B3B", linewidth=0.85, alpha=0.85, zorder=7
                )
                self._lattice_fit_artists.extend([baseline_line, fit_line, centre_line])
        try:
            self.xrd_canvas.draw_idle()
        except (tk.TclError, AttributeError):
            pass

    @staticmethod
    def _parse_hkl(value: str) -> tuple[int, int, int]:
        """Parse `1 1 1`, `1,1,1`, or `(111)` into an hkl integer triplet."""

        text = str(value).strip().replace("(", "").replace(")", "").replace("[", "").replace("]", "")
        compact = re.sub(r"\s+", "", text)
        if re.fullmatch(r"[0-9]{3}", compact):
            hkl = tuple(int(character) for character in compact)
        else:
            tokens = re.findall(r"[-+]?\d+", text)
            if len(tokens) != 3:
                raise ValueError("Enter h k l as three integers, for example: 1 1 1 or 2, 0, 0.")
            hkl = tuple(int(token) for token in tokens)
        if hkl == (0, 0, 0):
            raise ValueError("The hkl indices cannot all be zero.")
        return hkl

    def _validated_lattice_wavelength(self) -> float | None:
        """Validate radiation only for angular 2theta input data."""

        if not self._lattice_axis_requires_wavelength():
            return None
        try:
            wavelength = float(self.lattice_wavelength_var.get().strip())
        except ValueError as error:
            raise ValueError("X-ray wavelength must be a positive number in Angstrom for 2theta input data.") from error
        if not np.isfinite(wavelength) or wavelength <= 0:
            raise ValueError("X-ray wavelength must be a finite positive number in Angstrom for 2theta input data.")
        return wavelength

    def _fit_one_lattice_peak(
        self,
        x_axis: np.ndarray,
        intensity: np.ndarray,
        bounds: tuple[float, float],
        hkl: tuple[int, int, int],
        peak_number: int,
        wavelength: float | None,
    ) -> dict[str, object]:
        """Fit one selected x-axis range with linear background + pseudo-Voigt model."""

        left_bound, right_bound = sorted(map(float, bounds))
        mask = (x_axis >= left_bound) & (x_axis <= right_bound)
        x_values = np.asarray(x_axis[mask], dtype=float)
        y_values = np.asarray(intensity[mask], dtype=float)
        unit_label = self._xrd_axis_short_label()
        if x_values.size < LATTICE_MIN_POINTS_PER_RANGE:
            raise ValueError(
                f"Peak {peak_number}: the selected range contains only {x_values.size} data point(s). "
                f"Select a wider interval with at least {LATTICE_MIN_POINTS_PER_RANGE} points."
            )
        order = np.argsort(x_values)
        x_values, y_values = x_values[order], y_values[order]
        if np.any(np.diff(x_values) <= 0):
            unique_x, unique_indices = np.unique(x_values, return_index=True)
            x_values, y_values = unique_x, y_values[unique_indices]
        if x_values.size < LATTICE_MIN_POINTS_PER_RANGE:
            raise ValueError(f"Peak {peak_number}: insufficient unique {unit_label} positions in the selected range.")

        edge_points = int(
            np.clip(
                round(x_values.size * LATTICE_EDGE_BASELINE_FRACTION),
                LATTICE_EDGE_BASELINE_MIN_POINTS,
                max(LATTICE_EDGE_BASELINE_MIN_POINTS, x_values.size // 3),
            )
        )
        edge_points = min(edge_points, max(2, x_values.size // 3))
        left_background = float(np.median(y_values[:edge_points]))
        right_background = float(np.median(y_values[-edge_points:]))
        baseline = left_background + (right_background - left_background) * (
            (x_values - x_values[0]) / (x_values[-1] - x_values[0])
        )
        y_subtracted = y_values - baseline
        peak_height = float(np.max(y_subtracted))
        if not np.isfinite(peak_height) or peak_height <= 0:
            raise ValueError(
                f"Peak {peak_number}: no positive peak signal remains after the endpoint linear-background subtraction."
            )

        x_spacing = float(np.median(np.diff(x_values)))
        interval_width = float(x_values[-1] - x_values[0])
        initial_centre = float(x_values[int(np.argmax(y_subtracted))])
        initial_fwhm = max(interval_width / 8.0, x_spacing * 3.0)
        lower_fwhm = max(x_spacing * 0.4, np.finfo(float).eps)
        upper_fwhm = max(interval_width * 2.0, lower_fwhm * 1.5)

        if curve_fit is None:
            raise RuntimeError(
                "Pseudo-Voigt fitting requires SciPy. Install it with: py -3 -m pip install scipy"
            )
        try:
            parameters, _ = curve_fit(
                self._pseudo_voigt,
                x_values,
                y_subtracted,
                p0=(peak_height, initial_centre, initial_fwhm, 0.5),
                bounds=(
                    (0.0, x_values[0], lower_fwhm, 0.0),
                    (np.inf, x_values[-1], upper_fwhm, 1.0),
                ),
                maxfev=LATTICE_FIT_MAXFEV,
            )
        except Exception as error:
            raise RuntimeError(f"Peak {peak_number}: pseudo-Voigt fit failed: {error}") from error

        amplitude, centre, fwhm, eta = (float(value) for value in parameters)
        fit_subtracted = self._pseudo_voigt(x_values, amplitude, centre, fwhm, eta)
        fit_total = baseline + fit_subtracted
        residual_sum = float(np.sum((y_subtracted - fit_subtracted) ** 2))
        total_sum = float(np.sum((y_subtracted - np.mean(y_subtracted)) ** 2))
        r_squared = 1.0 - residual_sum / total_sum if total_sum > 0 else np.nan
        d_spacing = self._d_spacing_from_x_axis(centre, wavelength)

        return {
            "peak_number": peak_number,
            "h": hkl[0],
            "k": hkl[1],
            "l": hkl[2],
            "hkl": f"{hkl[0]} {hkl[1]} {hkl[2]}",
            "x_axis_unit": self._xrd_axis_short_label(),
            "x_axis_mode": str(self._xrd_axis_spec()["kind"]),
            "range_left_x_axis": left_bound,
            "range_right_x_axis": right_bound,
            "centre_x_axis": centre,
            "fwhm_x_axis": fwhm,
            "fwhm_unit": self._xrd_axis_range_suffix(),
            "d_spacing_angstrom": d_spacing,
            "amplitude": amplitude,
            "eta": eta,
            "r_squared": r_squared,
            "background_left_intensity": left_background,
            "background_right_intensity": right_background,
            "x_values": x_values,
            "raw_intensity": y_values,
            "baseline": baseline,
            "fit_subtracted": fit_subtracted,
            "fit_total": fit_total,
        }

    def _systematic_absence_warnings(
        self,
        hkls: np.ndarray,
        structure: str,
    ) -> list[str]:
        """Return non-blocking reflection-condition warnings for cubic lattices."""

        warnings: list[str] = []
        for h_value, k_value, l_value in hkls.astype(int):
            label = f"({h_value}{k_value}{l_value})"
            if structure == "BCC (a)" and (h_value + k_value + l_value) % 2 != 0:
                warnings.append(f"{label} is forbidden by the ideal BCC h+k+l=2n condition.")
            if structure == "FCC (a)":
                parity = (abs(h_value) % 2, abs(k_value) % 2, abs(l_value) % 2)
                if not (parity[0] == parity[1] == parity[2]):
                    warnings.append(f"{label} is forbidden by the ideal FCC all-even/all-odd condition.")
        return warnings

    @staticmethod
    def _fmt_lattice_value(value: object, digits: int = 6) -> str:
        try:
            numeric = float(value)
        except (TypeError, ValueError):
            return "—"
        return f"{numeric:.{digits}f}" if np.isfinite(numeric) else "—"

    def _reflection_lattice_metrics(self, peak: dict[str, object], structure: str) -> tuple[float, float]:
        """Return reflection-specific a/c when an individual reflection identifies it."""

        d_value = float(peak["d_spacing_angstrom"])
        h_value, k_value, l_value = (int(peak["h"]), int(peak["k"]), int(peak["l"]))
        if structure in {"BCC (a)", "FCC (a)"}:
            factor = h_value**2 + k_value**2 + l_value**2
            return (d_value * np.sqrt(factor), np.nan) if factor > 0 else (np.nan, np.nan)
        if structure == "HCP (a, c)":
            basal = 4.0 / 3.0 * (h_value**2 + h_value * k_value + k_value**2)
            axial = l_value**2
            a_value = d_value * np.sqrt(basal) if basal > 0 and axial == 0 else np.nan
            c_value = d_value * np.sqrt(axial) if axial > 0 and basal == 0 else np.nan
            return a_value, c_value
        return np.nan, np.nan

    def _solve_lattice_parameters(self, peaks: list[dict[str, object]]) -> dict[str, object]:
        """Calculate BCC/FCC/HCP lattice constants from however many peaks succeeded.

        A requested reflection does not need to be fitted. For HCP, a and c are
        returned whenever the available hkl rows provide enough independent
        information. If only a pure basal or pure axial reflection exists, the
        identifiable parameter is still reported and the other remains blank.
        """

        if not peaks:
            raise ValueError("No peak could be fitted for the selected trace.")

        structure = self.lattice_structure_var.get()
        d_values = np.asarray([float(peak["d_spacing_angstrom"]) for peak in peaks], dtype=float)
        inverse_d_squared = 1.0 / d_values**2
        hkls = np.asarray([[int(peak["h"]), int(peak["k"]), int(peak["l"])] for peak in peaks], dtype=float)
        h, k, l = hkls[:, 0], hkls[:, 1], hkls[:, 2]
        warnings = self._systematic_absence_warnings(hkls, structure)

        if structure in {"BCC (a)", "FCC (a)"}:
            factors = h**2 + k**2 + l**2
            valid = factors > 0
            a_each = d_values[valid] * np.sqrt(factors[valid])
            a_value = float(np.mean(a_each)) if a_each.size else np.nan
            predicted = factors / a_value**2 if np.isfinite(a_value) and a_value > 0 else np.full_like(inverse_d_squared, np.nan)
            return {
                "structure": structure,
                "parameters": {"a (Å)": a_value, "c (Å)": np.nan},
                "spread": {"a std (Å)": float(np.std(a_each, ddof=1)) if len(a_each) > 1 else 0.0},
                "residual_rmse_inverse_d2": float(np.sqrt(np.nanmean((inverse_d_squared - predicted) ** 2))) if np.all(np.isfinite(predicted)) else np.nan,
                "required_rank": 1,
                "matrix_rank": 1,
                "parameter_note": "Cubic lattice: c is not an independent parameter.",
                "warnings": warnings,
            }

        if structure != "HCP (a, c)":
            raise ValueError(f"Unsupported crystal structure: {structure}")

        basal = 4.0 / 3.0 * (h**2 + h * k + k**2)
        axial = l**2
        design_matrix = np.column_stack((basal, axial))
        matrix_rank = int(np.linalg.matrix_rank(design_matrix))
        parameters: dict[str, float] = {"a (Å)": np.nan, "c (Å)": np.nan}
        spread: dict[str, float] = {}
        predicted = np.full_like(inverse_d_squared, np.nan)
        note = ""

        if matrix_rank >= 2:
            coefficients, _, _, _ = np.linalg.lstsq(design_matrix, inverse_d_squared, rcond=None)
            if np.all(np.isfinite(coefficients)) and np.all(coefficients > 0):
                parameters["a (Å)"] = float(1.0 / np.sqrt(coefficients[0]))
                parameters["c (Å)"] = float(1.0 / np.sqrt(coefficients[1]))
                predicted = design_matrix @ coefficients
                note = "a and c fitted jointly from independent HCP reflections."
            else:
                note = "The available HCP reflections produced non-positive metric coefficients; a and c are not reported."
        elif np.all(np.isclose(axial, 0.0)) and np.any(basal > 0):
            coefficient = float(np.dot(basal, inverse_d_squared) / np.dot(basal, basal))
            if coefficient > 0 and np.isfinite(coefficient):
                parameters["a (Å)"] = float(1.0 / np.sqrt(coefficient))
                predicted = basal * coefficient
                note = "Only a is identifiable because all fitted HCP reflections have l = 0."
            else:
                note = "Only a is theoretically identifiable, but the fitted metric coefficient is invalid."
        elif np.all(np.isclose(basal, 0.0)) and np.any(axial > 0):
            coefficient = float(np.dot(axial, inverse_d_squared) / np.dot(axial, axial))
            if coefficient > 0 and np.isfinite(coefficient):
                parameters["c (Å)"] = float(1.0 / np.sqrt(coefficient))
                predicted = axial * coefficient
                note = "Only c is identifiable because all fitted HCP reflections have h = k = 0."
            else:
                note = "Only c is theoretically identifiable, but the fitted metric coefficient is invalid."
        else:
            # Rank-deficient mixed hkl information, e.g. only one general (hkl).
            coefficients, _, _, _ = np.linalg.lstsq(design_matrix, inverse_d_squared, rcond=None)
            predicted = design_matrix @ coefficients
            note = "The available HCP reflections do not independently determine both a and c. Add another non-collinear hkl reflection when available."

        rmse = float(np.sqrt(np.nanmean((inverse_d_squared - predicted) ** 2))) if np.all(np.isfinite(predicted)) else np.nan
        return {
            "structure": structure,
            "parameters": parameters,
            "spread": spread,
            "residual_rmse_inverse_d2": rmse,
            "required_rank": 2,
            "matrix_rank": matrix_rank,
            "parameter_note": note,
            "warnings": warnings,
        }

    def _selected_lattice_peak_specs(self) -> list[dict[str, object]]:
        """Return only optional peak rows that are both enabled and range-selected."""

        specifications: list[dict[str, object]] = []
        for index, enabled_var in enumerate(self._lattice_peak_enabled_vars):
            if not enabled_var.get() or index not in self.lattice_peak_ranges:
                continue
            hkl_text = self._lattice_peak_hkl_vars[index].get().strip()
            if not hkl_text:
                continue
            try:
                hkl = self._parse_hkl(hkl_text)
            except ValueError as error:
                raise ValueError(f"Peak {index + 1}: {error}") from error
            specifications.append(
                {
                    "row_index": index,
                    "peak_number": index + 1,
                    "hkl": hkl,
                    "bounds": self.lattice_peak_ranges[index],
                }
            )
        if not specifications:
            raise ValueError(
                "No enabled peak range is available. Enable at least one row, enter h k l, and select its x-axis range. Unselected rows are intentionally ignored."
            )
        return specifications

    def _fit_trace_lattice(
        self,
        trace: tuple[int, pd.Series, Path, np.ndarray, np.ndarray],
        peak_specs: list[dict[str, object]],
        wavelength: float | None,
    ) -> dict[str, object]:
        """Fit all available selected reflections for one DAT trace without forcing every one to succeed."""

        data_row_index, row, dat_path, x_axis, intensity = trace
        fitted_peaks: list[dict[str, object]] = []
        failed_peaks: list[dict[str, object]] = []
        for specification in peak_specs:
            try:
                fitted_peaks.append(
                    self._fit_one_lattice_peak(
                        x_axis,
                        intensity,
                        specification["bounds"],
                        specification["hkl"],
                        int(specification["peak_number"]),
                        wavelength,
                    )
                )
            except Exception as error:
                failed_peaks.append(
                    {
                        "peak_number": int(specification["peak_number"]),
                        "hkl": " ".join(str(value) for value in specification["hkl"]),
                        "range": specification["bounds"],
                        "reason": str(error),
                    }
                )
        if not fitted_peaks:
            reasons = "; ".join(f"P{item['peak_number']}: {item['reason']}" for item in failed_peaks[:3])
            raise RuntimeError(f"No selected reflection could be fitted for {dat_path.name}. {reasons}")
        lattice = self._solve_lattice_parameters(fitted_peaks)
        return {
            "data_row_index": int(data_row_index),
            "trace_row": row.copy(),
            "dat_path": dat_path,
            "wavelength_angstrom": wavelength,
            "x_axis_unit": self._xrd_axis_short_label(),
            "x_axis_mode": str(self._xrd_axis_spec()["kind"]),
            "x_axis_conversion": self._xrd_axis_conversion_note(),
            "structure": self.lattice_structure_var.get(),
            "peaks": fitted_peaks,
            "failed_peaks": failed_peaks,
            "requested_peak_count": len(peak_specs),
            "lattice": lattice,
        }

    def _analyse_selected_phase_dat_files(
        self,
        peak_specs: list[dict[str, object]],
        wavelength: float | None,
        reference_trace: tuple[int, pd.Series, Path, np.ndarray, np.ndarray] | None,
    ) -> tuple[list[dict[str, object]], list[dict[str, object]], dict[str, object] | None]:
        """Apply the selected fitting recipe to the currently selected phase-map DAT files."""

        if self.data_df is None:
            raise ValueError("Load a phase workbook before analysing selected phase-map points.")
        selected_indices = sorted(int(index) for index in self.selected_rows if int(index) in self.data_df.index)
        if not selected_indices:
            raise ValueError("Select one or more phase-map points before starting a batch lattice calculation.")
        successes: list[dict[str, object]] = []
        failures: list[dict[str, object]] = []
        total = len(selected_indices)
        reference_result: dict[str, object] | None = None
        reference_index = int(reference_trace[0]) if reference_trace is not None else None

        for position, data_row_index in enumerate(selected_indices, start=1):
            row = self.data_df.loc[data_row_index]
            dat_path = self._find_dat_file(row["dat_filename"])
            if dat_path is None:
                failures.append(
                    {
                        "data_row_index": int(data_row_index),
                        "dat_filename": str(row["dat_filename"]),
                        "reason": "DAT file was not found.",
                    }
                )
                continue
            try:
                two_theta, intensity = read_xrd_dat(dat_path, skiprows=DAT_SKIPROWS)
                trace = (int(data_row_index), row, dat_path, two_theta, intensity)
                result = self._fit_trace_lattice(trace, peak_specs, wavelength)
                if reference_index is not None and int(data_row_index) == reference_index:
                    reference_result = result
                    successes.append(result)
                else:
                    successes.append(self._compact_batch_lattice_result(result))
            except Exception as error:
                failures.append(
                    {
                        "data_row_index": int(data_row_index),
                        "dat_filename": dat_path.name,
                        "reason": str(error),
                    }
                )
            if position == 1 or position % 20 == 0 or position == total:
                self._set_status(f"Batch lattice calculation: {position}/{total} DAT files processed.")
                try:
                    self.root.update_idletasks()
                except tk.TclError:
                    pass

        if reference_result is None and successes:
            reference_result = successes[0]
        return successes, failures, reference_result

    def _compact_batch_lattice_result(self, result: dict[str, object]) -> dict[str, object]:
        """Drop curve arrays from an export-only batch result.

        Raw/fitted arrays are only needed for the one trace shown in the XRD
        viewer. Keeping them for every DAT is the main source of memory growth
        in large batch jobs.
        """

        compact = dict(result)
        trace_row = result.get("trace_row")
        compact["trace_row"] = trace_row.copy() if isinstance(trace_row, pd.Series) else trace_row
        compact["peaks"] = [
            {
                key: value
                for key, value in peak.items()
                if key not in BATCH_COMPACT_PEAK_ARRAY_KEYS
            }
            for peak in result.get("peaks", [])
        ]
        compact["failed_peaks"] = [dict(item) for item in result.get("failed_peaks", [])]
        return compact

    def _set_lattice_batch_running_state(self, running: bool) -> None:
        """Toggle only the controls whose live values affect batch fitting."""

        if hasattr(self, "lattice_fit_button"):
            self.lattice_fit_button.configure(state="disabled" if running else "normal")
        if hasattr(self, "lattice_cancel_button"):
            self.lattice_cancel_button.configure(state="normal" if running else "disabled")
        if hasattr(self, "lattice_clear_ranges_button"):
            self.lattice_clear_ranges_button.configure(state="disabled" if running else "normal")

        comboboxes = (
            "lattice_scope_combo",
            "lattice_trace_combo",
            "lattice_structure_combo",
            "xrd_axis_unit_combo",
            "lattice_peak_count_combo",
        )
        for attribute in comboboxes:
            widget = getattr(self, attribute, None)
            if widget is not None:
                try:
                    widget.configure(state="disabled" if running else "readonly")
                except tk.TclError:
                    pass
        if hasattr(self, "lattice_wavelength_entry"):
            try:
                normal_state = "normal" if self._lattice_axis_requires_wavelength() else "disabled"
                self.lattice_wavelength_entry.configure(state="disabled" if running else normal_state)
            except tk.TclError:
                pass
        try:
            self.root.configure(cursor="watch" if running else "")
        except tk.TclError:
            pass

    def _cancel_lattice_batch(self) -> None:
        """Request a graceful stop after the DAT file currently being fitted."""

        if self._lattice_batch_job is None:
            return
        self._lattice_batch_cancel_requested = True
        if hasattr(self, "lattice_cancel_button"):
            self.lattice_cancel_button.configure(state="disabled")
        self.lattice_batch_progress_var.set(
            "Cancellation requested; finishing the current DAT file before stopping."
        )
        self._set_status("Batch lattice calculation cancellation requested.")

    def _start_lattice_batch(
        self,
        peak_specs: list[dict[str, object]],
        wavelength: float | None,
        reference_trace: tuple[int, pd.Series, Path, np.ndarray, np.ndarray] | None,
    ) -> None:
        """Start a non-blocking lattice job for the currently selected phase-map points."""

        if self.data_df is None or self.data_df.empty:
            raise ValueError("Load a phase workbook before analysing selected phase-map points.")
        if self._lattice_batch_job is not None:
            self._show_message(
                "Batch calculation already running",
                "Wait for the current batch to finish or use Cancel batch.",
                "warning",
            )
            return

        # Snapshot the current phase-map selection. The batch must only process
        # these DAT files; it must never silently expand to the full workbook.
        selected_indices = sorted(
            int(data_row_index)
            for data_row_index in self.selected_rows
            if int(data_row_index) in self.data_df.index
        )
        if not selected_indices:
            raise ValueError(
                "No phase-map points are selected. Select one or more phase-map "
                "points, then choose 'Selected phase-map points' and run the fit."
            )

        # Resolve paths once. Every recipe input is copied at start so the batch
        # stays internally consistent even if the user later edits optional rows
        # or changes the visual selection.
        jobs: list[tuple[int, pd.Series, Path | None]] = []
        for data_row_index in selected_indices:
            row = self.data_df.loc[data_row_index].copy()
            dat_path = self._find_dat_file(row["dat_filename"])
            jobs.append((int(data_row_index), row, dat_path))

        reference_index = int(reference_trace[0]) if reference_trace is not None else None
        recipe = [
            {
                "row_index": int(specification["row_index"]),
                "peak_number": int(specification["peak_number"]),
                "hkl": tuple(int(value) for value in specification["hkl"]),
                "bounds": tuple(float(value) for value in specification["bounds"]),
            }
            for specification in peak_specs
        ]
        self._lattice_batch_job = {
            "jobs": jobs,
            "peak_specs": recipe,
            "wavelength": wavelength,
            "reference_index": reference_index,
            "position": 0,
            "successes": [],
            "failures": [],
            "reference_result": None,
            "first_success_result": None,
        }
        self._lattice_batch_cancel_requested = False
        self.lattice_batch_results = []
        self.lattice_batch_failures = []
        self.lattice_batch_scope = LATTICE_SCOPE_SELECTED_PHASE_POINTS
        self.lattice_last_result = None
        self._clear_lattice_result_tree()
        total = len(jobs)
        self.lattice_batch_progress_bar.configure(maximum=max(total, 1), value=0)
        self.lattice_batch_progress_var.set(
            f"Selected-point batch queued: 0/{total} DAT files processed."
        )
        self.lattice_result_var.set(
            "Selected-point batch lattice calculation is running. Only the phase-map "
            "points selected when the batch started will be processed."
        )
        self._set_lattice_batch_running_state(True)
        self._set_status(
            f"Batch lattice calculation started for {total} selected phase-map DAT file(s)."
        )
        self.root.after(BATCH_NEXT_TICK_DELAY_MS, self._process_next_lattice_batch_tick)

    def _process_next_lattice_batch_tick(self) -> None:
        """Process a bounded number of DAT files, then return control to Tk."""

        job = self._lattice_batch_job
        if job is None:
            return
        if self._lattice_batch_cancel_requested:
            self._finish_lattice_batch(cancelled=True)
            return

        jobs = job["jobs"]
        total = len(jobs)
        processed_this_tick = 0
        while (
            job["position"] < total
            and processed_this_tick < BATCH_FILES_PER_TICK
            and not self._lattice_batch_cancel_requested
        ):
            data_row_index, row, dat_path = jobs[job["position"]]
            try:
                if dat_path is None:
                    raise FileNotFoundError("DAT file was not found.")
                x_axis, intensity = read_xrd_dat(dat_path, skiprows=DAT_SKIPROWS)
                trace = (int(data_row_index), row, dat_path, x_axis, intensity)
                full_result = self._fit_trace_lattice(trace, job["peak_specs"], job["wavelength"])
                if job["first_success_result"] is None:
                    job["first_success_result"] = full_result
                if job["reference_index"] is not None and int(data_row_index) == int(job["reference_index"]):
                    job["reference_result"] = full_result
                    job["successes"].append(full_result)
                else:
                    job["successes"].append(self._compact_batch_lattice_result(full_result))
            except Exception as error:
                job["failures"].append(
                    {
                        "data_row_index": int(data_row_index),
                        "dat_filename": dat_path.name if isinstance(dat_path, Path) else str(row["dat_filename"]),
                        "reason": str(error),
                    }
                )
            job["position"] += 1
            processed_this_tick += 1

        position = int(job["position"])
        self.lattice_batch_progress_bar.configure(value=position)
        self.lattice_batch_progress_var.set(
            f"Batch running: {position}/{total} DAT files processed; "
            f"{len(job['successes'])} successful, {len(job['failures'])} skipped/failed."
        )
        self._set_status(
            f"Batch lattice calculation: {position}/{total} DAT files processed."
        )

        if self._lattice_batch_cancel_requested:
            self._finish_lattice_batch(cancelled=True)
        elif position >= total:
            self._finish_lattice_batch(cancelled=False)
        else:
            self.root.after(BATCH_NEXT_TICK_DELAY_MS, self._process_next_lattice_batch_tick)

    def _finish_lattice_batch(self, cancelled: bool) -> None:
        """Commit compact results, restore the UI, and refresh the reference fit."""

        job = self._lattice_batch_job
        if job is None:
            return
        successes = list(job["successes"])
        failures = list(job["failures"])
        display_result = job["reference_result"] or job["first_success_result"]
        total = len(job["jobs"])
        processed = int(job["position"])

        self._lattice_batch_job = None
        self._lattice_batch_cancel_requested = False
        self._set_lattice_batch_running_state(False)
        self.lattice_batch_results = successes
        self.lattice_batch_failures = failures
        self.lattice_batch_scope = (
            f"{LATTICE_SCOPE_SELECTED_PHASE_POINTS} (partial; cancelled)" if cancelled else LATTICE_SCOPE_SELECTED_PHASE_POINTS
        )
        self.lattice_last_result = display_result
        self._clear_lattice_result_tree()
        if display_result is not None:
            self._refresh_lattice_result_tree()
            self._refresh_lattice_annotations()

        if cancelled:
            self.lattice_batch_progress_var.set(
                f"Batch cancelled after {processed}/{total} DAT files; "
                f"{len(successes)} successful result(s) are available for export."
            )
        else:
            self.lattice_batch_progress_var.set(
                f"Batch complete: {len(successes)} successful, {len(failures)} skipped/failed out of {total} DAT files."
            )

        if not successes:
            self.lattice_result_var.set(
                f"Batch {'cancelled' if cancelled else 'finished'}: no usable lattice result was produced. "
                "Review the selected ranges/hkl values and export Batch_failures for details."
            )
            self._show_message(
                "Batch lattice calculation",
                "No DAT file produced a usable lattice result. Review the selected ranges/hkl values.",
                "warning",
            )
            return

        active_lattice = display_result["lattice"] if display_result is not None else successes[0]["lattice"]
        active_peak_count = len(display_result["peaks"]) if display_result is not None else len(successes[0]["peaks"])
        prefix = "Batch cancelled" if cancelled else "Batch complete"
        self.lattice_result_var.set(
            f"{prefix}: {len(successes)} successful, {len(failures)} skipped/failed.\n"
            + self._format_lattice_result(active_lattice, job["wavelength"], active_peak_count)
        )
        self._set_status(
            f"{prefix}: {len(successes)} of {processed} processed DAT files yielded lattice results. "
            "Use Export lattice result to Excel to save all available results."
        )

    def _fit_peaks_and_calculate_lattice(self) -> None:
        if self._lattice_batch_job is not None:
            self._show_message(
                "Batch calculation already running",
                "Wait for the current batch to finish or use Cancel batch.",
                "warning",
            )
            return
        reference_trace = self._active_lattice_trace()
        if reference_trace is None:
            self._show_message("No XRD trace displayed", "Display an XRD trace before selecting lattice-fit ranges.", "warning")
            return
        try:
            wavelength = self._validated_lattice_wavelength()
            peak_specs = self._selected_lattice_peak_specs()
        except Exception as error:
            self.lattice_last_result = None
            self.lattice_batch_results = []
            self.lattice_batch_failures = []
            self._clear_lattice_result_tree()
            self.lattice_result_var.set("Lattice calculation needs at least one enabled, range-selected hkl row.")
            self._show_message("Lattice calculation failed", str(error), "error")
            return

        scope = self.lattice_scope_var.get()
        if scope == LATTICE_SCOPE_SELECTED_PHASE_POINTS:
            try:
                self._start_lattice_batch(peak_specs, wavelength, reference_trace)
            except Exception as error:
                self._show_message("Batch lattice calculation failed", str(error), "error")
            return

        try:
            result = self._fit_trace_lattice(reference_trace, peak_specs, wavelength)
        except Exception as error:
            self.lattice_last_result = None
            self.lattice_batch_results = []
            self.lattice_batch_failures = []
            self._clear_lattice_result_tree()
            self.lattice_result_var.set("Lattice calculation failed. Review the message and adjust the selected ranges or hkl values.")
            self._show_message("Lattice calculation failed", str(error), "error")
            return

        self.lattice_last_result = result
        self.lattice_batch_results = []
        self.lattice_batch_failures = []
        self.lattice_batch_scope = "Active displayed trace"
        self.lattice_batch_progress_var.set("")
        self._refresh_lattice_result_tree()
        self.lattice_result_var.set(
            self._format_lattice_result(result["lattice"], wavelength, len(result["peaks"]))
        )
        self._refresh_lattice_annotations()
        skipped = len(result.get("failed_peaks", []))
        self._set_status(
            f"Calculated {result['structure']} lattice parameters from {len(result['peaks'])} fitted peak(s)"
            + (f"; {skipped} optional peak(s) were skipped." if skipped else ".")
        )

    def _format_lattice_result(
        self,
        lattice: dict[str, object],
        wavelength: float | None,
        peak_count: int,
    ) -> str:
        parameter_text = "; ".join(
            f"{label} = {ClustarApp._fmt_lattice_value(value)}" for label, value in lattice["parameters"].items()
        )
        spread = lattice.get("spread", {})
        spread_text = "; ".join(
            f"{label} = {ClustarApp._fmt_lattice_value(value, 4)}" for label, value in spread.items()
        )
        if self._lattice_axis_requires_wavelength() and wavelength is not None:
            conversion_line = (
                f"Input axis = {self._xrd_axis_short_label()}; lambda = {wavelength:.6g} Angstrom; "
                f"reciprocal-space RMSE = {ClustarApp._fmt_lattice_value(lattice.get('residual_rmse_inverse_d2'), 4)}"
            )
        else:
            conversion_line = (
                f"Input axis = {self._xrd_axis_short_label()}; {self._xrd_axis_conversion_note()} "
                f"Reciprocal-space RMSE = {ClustarApp._fmt_lattice_value(lattice.get('residual_rmse_inverse_d2'), 4)}"
            )
        lines = [
            f"{lattice['structure']} | {peak_count} fitted peak(s)",
            parameter_text,
            conversion_line,
        ]
        if spread_text:
            lines.insert(2, spread_text)
        note = str(lattice.get("parameter_note", "")).strip()
        if note:
            lines.append(note)
        warnings = lattice.get("warnings", [])
        if warnings:
            lines.append("Reflection warning: " + " ".join(str(item) for item in warnings))
        return "\n".join(lines)

    def _clear_lattice_result_tree(self) -> None:
        if not hasattr(self, "lattice_result_tree"):
            return
        for item in self.lattice_result_tree.get_children():
            self.lattice_result_tree.delete(item)

    def _refresh_lattice_result_tree(self) -> None:
        self._clear_lattice_result_tree()
        if self.lattice_last_result is None:
            return
        structure = str(self.lattice_last_result.get("structure", self.lattice_structure_var.get()))
        self._update_lattice_result_tree_headers()
        for peak in self.lattice_last_result.get("peaks", []):
            a_value, c_value = self._reflection_lattice_metrics(peak, structure)
            self.lattice_result_tree.insert(
                "",
                "end",
                values=(
                    peak["hkl"],
                    f"{peak['centre_x_axis']:.5f}",
                    f"{peak['fwhm_x_axis']:.5f}",
                    f"{peak['d_spacing_angstrom']:.6f}",
                    self._fmt_lattice_value(a_value),
                    self._fmt_lattice_value(c_value),
                ),
            )

    def _phase_export_record_for_trace(self, trace_row: pd.Series) -> dict[str, object]:
        record: dict[str, object] = {
            "phase_dat_filename": trace_row["dat_filename"],
            "phase_x": trace_row["x"],
            "phase_y": trace_row["y"],
            "phase_cluster": trace_row["cluster"],
            "phase_excel_row": trace_row["_excel_row"],
        }
        if self.excel_df is not None:
            source_position = int(trace_row["_excel_row"]) - (2 if EXCEL_HAS_HEADER else 1)
            if 0 <= source_position < len(self.excel_df):
                source = self.excel_df.iloc[source_position]
                for column, value in source.items():
                    record[f"phase__{column}"] = value
        return record

    def _property_export_record_for_phase_row(self, phase_row_index: int) -> dict[str, object]:
        record: dict[str, object] = {}
        match = self._nearest_performance_match(phase_row_index)
        if match is None:
            record["property_match_status"] = "No tolerance-accepted nearest property coordinate"
            record["nearest_coordinate_distance"] = np.nan
            return record
        property_position, distance = match
        property_row = self.performance_df.iloc[property_position] if self.performance_df is not None else None
        if property_row is None:
            return record
        record.update(
            {
                "property_match_status": "Accepted nearest coordinate",
                "nearest_property_excel_row": property_row["_source_excel_row"],
                "nearest_property_x": property_row["_x"],
                "nearest_property_y": property_row["_y"],
                "nearest_coordinate_distance": distance,
                "maximum_match_distance": self._active_match_tolerance(strict=False),
            }
        )
        for column in self.performance_raw_columns:
            record[f"property__{column}"] = property_row[column]
        return record

    def _lattice_summary_record(self, result: dict[str, object]) -> dict[str, object]:
        """Flatten one DAT lattice calculation for the export summary table."""

        lattice = result["lattice"]
        trace_row = result["trace_row"]
        peaks = result.get("peaks", [])
        record: dict[str, object] = {
            "dat_filename": Path(str(result["dat_path"])).name,
            "phase_x": trace_row["x"],
            "phase_y": trace_row["y"],
            "cluster": trace_row["cluster"],
            "phase_excel_row": trace_row["_excel_row"],
            "crystal_structure": result["structure"],
            "x_axis_unit": result.get("x_axis_unit", self._xrd_axis_short_label()),
            "x_axis_conversion": result.get("x_axis_conversion", self._xrd_axis_conversion_note()),
            "xray_wavelength_angstrom": result["wavelength_angstrom"] if result["wavelength_angstrom"] is not None else np.nan,
            "requested_peak_ranges": result.get("requested_peak_count", len(peaks)),
            "fitted_peak_count": len(peaks),
            "skipped_peak_count": len(result.get("failed_peaks", [])),
            "mean_fwhm_x_axis": float(np.mean([float(item["fwhm_x_axis"]) for item in peaks])) if peaks else np.nan,
            "fwhm_unit": peaks[0]["fwhm_unit"] if peaks else self._xrd_axis_range_suffix(),
            "mean_d_spacing_angstrom": float(np.mean([float(item["d_spacing_angstrom"]) for item in peaks])) if peaks else np.nan,
            "a_angstrom": lattice["parameters"].get("a (Å)", np.nan),
            "c_angstrom": lattice["parameters"].get("c (Å)", np.nan),
            "a_std_angstrom": lattice.get("spread", {}).get("a std (Å)", np.nan),
            "reciprocal_space_rmse": lattice.get("residual_rmse_inverse_d2", np.nan),
            "parameter_note": lattice.get("parameter_note", ""),
            "reflection_warning": " | ".join(str(item) for item in lattice.get("warnings", [])),
            "skipped_peak_reason": " | ".join(
                f"P{item['peak_number']} {item['hkl']}: {item['reason']}"
                for item in result.get("failed_peaks", [])
            ),
        }
        return record

    def _lattice_peak_export_records(self, result: dict[str, object]) -> list[dict[str, object]]:
        records: list[dict[str, object]] = []
        structure = str(result["structure"])
        for peak in result.get("peaks", []):
            a_value, c_value = self._reflection_lattice_metrics(peak, structure)
            record = {
                "dat_filename": Path(str(result["dat_path"])).name,
                "phase_x": result["trace_row"]["x"],
                "phase_y": result["trace_row"]["y"],
                "cluster": result["trace_row"]["cluster"],
                "crystal_structure": structure,
                "x_axis_unit": result.get("x_axis_unit", self._xrd_axis_short_label()),
                "x_axis_conversion": result.get("x_axis_conversion", self._xrd_axis_conversion_note()),
                "xray_wavelength_angstrom": result["wavelength_angstrom"] if result["wavelength_angstrom"] is not None else np.nan,
                "peak_position_x_axis": peak["centre_x_axis"],
                "fwhm_x_axis": peak["fwhm_x_axis"],
                "fwhm_unit": peak["fwhm_unit"],
                "reflection_a_angstrom": a_value,
                "reflection_c_angstrom": c_value,
            }
            record.update(
                {
                    key: value
                    for key, value in peak.items()
                    if key not in {"x_values", "raw_intensity", "baseline", "fit_subtracted", "fit_total"}
                }
            )
            records.append(record)
        return records

    def _export_lattice_result(self) -> None:
        if self.lattice_last_result is None and not self.lattice_batch_results:
            self._show_message(
                "No lattice result available",
                "Fit at least one selected peak range before exporting.",
                "warning",
            )
            return

        is_batch = bool(self.lattice_batch_results)
        results = self.lattice_batch_results if is_batch else [self.lattice_last_result]
        results = [result for result in results if result is not None]
        if not results:
            self._show_message("No lattice result available", "No successful DAT fit is available for export.", "warning")
            return

        default_dir = self.save_excel_file.parent if self.save_excel_file is not None else Path.cwd()
        default_name = "lattice_batch_selected_phase_points.xlsx" if is_batch else f"lattice_{Path(str(results[0]['dat_path'])).stem}.xlsx"
        filename = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export lattice calculation",
            initialdir=str(default_dir),
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not filename:
            return

        summary_records: list[dict[str, object]] = []
        peak_records: list[dict[str, object]] = []
        context_records: list[dict[str, object]] = []
        for result in results:
            summary = self._lattice_summary_record(result)
            phase_row_index = int(result["data_row_index"])
            context: dict[str, object] = {}
            if self.lattice_export_phase_var.get():
                context.update(self._phase_export_record_for_trace(result["trace_row"]))
            if self.lattice_export_property_var.get():
                context.update(self._property_export_record_for_phase_row(phase_row_index))
            if context:
                context_records.append({"dat_filename": summary["dat_filename"], **context})
                # Keep the primary match status and distance beside every batch result.
                summary.update({key: value for key, value in context.items() if key.startswith("property_match") or key.startswith("nearest_") or key == "maximum_match_distance"})
            summary_records.append(summary)
            peak_records.extend(self._lattice_peak_export_records(result))

        summary_dataframe = pd.DataFrame(summary_records)
        peak_dataframe = pd.DataFrame(peak_records)
        context_dataframe = pd.DataFrame(context_records)
        failure_dataframe = pd.DataFrame(self.lattice_batch_failures)
        metadata = pd.DataFrame(
            {
                "Item": [
                    "Analysis scope",
                    "Successful DAT calculations",
                    "Failed/skipped DAT calculations",
                    "Crystal structure",
                    "DAT X-axis unit",
                    "DAT X-axis conversion",
                    "X-ray wavelength (Angstrom)",
                    "Peak background method",
                    "Peak profile method",
                    "Peak width export",
                    "Peak-row policy",
                    "Phase workbook",
                    "Property workbook",
                    "Property map column",
                    "Maximum accepted matching distance",
                ],
                "Value": [
                    self.lattice_batch_scope or "Active displayed trace",
                    len(results),
                    len(self.lattice_batch_failures) if is_batch else 0,
                    self.lattice_structure_var.get(),
                    self._xrd_axis_short_label(),
                    self._xrd_axis_conversion_note(),
                    self.lattice_wavelength_var.get() if self._lattice_axis_requires_wavelength() else "Not used for q/k input axes",
                    "Straight line through robust median intensities at the selected left and right range edges.",
                    "Pseudo-Voigt fit after endpoint linear-background subtraction.",
                    "Peak_fits includes one FWHM value per fitted reflection, expressed in the selected DAT x-axis unit.",
                    "Only enabled rows with a selected range are attempted; unselected or failed peaks are skipped.",
                    str(self.input_excel_file) if self.input_excel_file else "",
                    str(self.performance_excel_file) if self.performance_excel_file else "",
                    self.current_property_column or "",
                    self._active_match_tolerance(strict=False),
                ],
            }
        )

        try:
            output_path = Path(filename)
            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                summary_dataframe.to_excel(writer, sheet_name="Lattice_summary", index=False)
                peak_dataframe.to_excel(writer, sheet_name="Peak_fits", index=False)
                if not context_dataframe.empty:
                    context_dataframe.to_excel(writer, sheet_name="Phase_property_context", index=False)
                if is_batch and not failure_dataframe.empty:
                    failure_dataframe.to_excel(writer, sheet_name="Batch_failures", index=False)
                metadata.to_excel(writer, sheet_name="Metadata", index=False)

            workbook = load_workbook(output_path)
            for sheet in workbook.worksheets:
                sheet.freeze_panes = "A2"
                for cell in sheet[1]:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="626262")
                for column_cells in sheet.columns:
                    values = [len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells]
                    sheet.column_dimensions[column_cells[0].column_letter].width = min(max(max(values) + 2, 12), 52)
            workbook.save(output_path)
        except Exception as error:
            self._show_message("Lattice export failed", str(error), "error")
            return

        self._set_status(f"Exported {len(results)} lattice calculation result(s) to {output_path.name}.")
        self._show_message("Lattice export completed", f"Saved lattice calculation to:\n{output_path}", "info")

    # =====================================================
    # Cluster editing and cluster-bulk selection
    # =====================================================

    def sorted_clusters(self) -> list[str]:
        if self.data_df is None:
            return []
        return sorted(self.data_df["cluster"].unique().tolist(), key=cluster_sort_key)

    def _refresh_cluster_choices(self) -> None:
        self._cluster_choice_to_label = {}
        choices: list[str] = []
        for cluster in self.sorted_clusters():
            choice = f"Cluster {cluster}"
            choices.append(choice)
            self._cluster_choice_to_label[choice] = cluster
        self.cluster_combo.configure(values=choices)
        if choices:
            if self.cluster_select_var.get() not in choices:
                self.cluster_select_var.set(choices[0])
        else:
            self.cluster_select_var.set("")

    def _select_cluster_from_control(self) -> None:
        if not self.project_loaded or self.data_df is None:
            self._show_message("No project loaded", "Load a phase workbook first.", "warning")
            return
        cluster_label = self._cluster_choice_to_label.get(self.cluster_select_var.get())
        if cluster_label is None:
            self._show_message("No cluster selected", "Choose a cluster ID from the list first.", "warning")
            return
        selected = set(
            self.data_df.index[self.data_df["cluster"] == cluster_label].to_numpy(dtype=int).tolist()
        )
        self._set_selected_rows(selected)
        self._set_status(f"Selected {len(selected)} phase point(s) in cluster {cluster_label}.")

    def _ask_new_cluster_for_selection(self, data_row_indices: list[int]) -> str | None:
        if self.data_df is None:
            return None

        existing = ", ".join(self.sorted_clusters()[:30])
        if len(self.sorted_clusters()) > 30:
            existing += ", …"
        current = sorted(
            {str(self.data_df.at[index, "cluster"]) for index in data_row_indices},
            key=cluster_sort_key,
        )
        if len(data_row_indices) == 1:
            row = self.data_df.loc[data_row_indices[0]]
            description = (
                f"Selected point: {Path(str(row['dat_filename'])).name}\n"
                f"Coordinate: {format_coordinate(row['x'], row['y'])}\n"
                f"Current cluster: {row['cluster']}"
            )
        else:
            description = (
                f"Selected points: {len(data_row_indices)}\n"
                f"Current cluster IDs: {', '.join(current)}"
            )

        while True:
            answer = simpledialog.askstring(
                title="Change cluster",
                prompt=(
                    f"{description}\n\n"
                    f"Existing cluster IDs: {existing}\n\n"
                    "Enter the new cluster ID for all selected points.\n"
                    "Only non-negative integers are allowed, for example: 0, 1, 2, 10."
                ),
                parent=self.root,
            )
            if answer is None:
                return None
            candidate = answer.strip()
            if re.fullmatch(r"\d+", candidate):
                return str(int(candidate))
            messagebox.showwarning(
                "Invalid cluster ID",
                "The cluster ID must be a non-negative integer, for example: 0, 1, 2, or 10.",
                parent=self.root,
            )

    def _change_selected_clusters(self) -> None:
        if not self.project_loaded or self.data_df is None:
            self._show_message("No project loaded", "Load a phase workbook and a DAT folder first.", "warning")
            return
        if not self.selected_rows:
            self._show_message("No selected points", "Select one or more phase-map points first.", "warning")
            return

        indices = sorted(self.selected_rows)
        new_cluster = self._ask_new_cluster_for_selection(indices)
        if new_cluster is None:
            return

        old_clusters = {self.data_df.at[index, "cluster"] for index in indices}
        if old_clusters == {new_cluster}:
            self._set_status("Cluster IDs were not changed.")
            return

        try:
            self._write_clusters_to_excel(indices, new_cluster)
        except Exception as error:
            self._show_message(
                "Could not save phase workbook",
                f"The cluster change could not be written to:\n{self.save_excel_file}\n\n{error}",
                "error",
            )
            return

        self.data_df.loc[indices, "cluster"] = new_cluster
        self._color_for_cluster(new_cluster)
        self._family_for_cluster(new_cluster)
        self._refresh_cluster_choices()
        self._redraw_phase_map(preserve_view=True)
        self._sync_performance_selection(redraw=True)
        self._refresh_project_summary()
        self._set_status(
            f"Updated {len(indices)} phase point(s) to cluster {new_cluster} and saved the edited workbook."
        )

    # =====================================================
    # Phase/property map colours, grids, and drawing
    # =====================================================

    def _build_phase_spatial_index(self) -> None:
        if self.data_df is None or self.data_df.empty:
            return
        self.phase_x_values = np.sort(self.data_df["x"].unique().astype(float))
        self.phase_y_values = np.sort(self.data_df["y"].unique().astype(float))
        self.phase_x_edges = make_cell_edges(self.phase_x_values)
        self.phase_y_edges = make_cell_edges(self.phase_y_values)
        self._phase_x_position_to_index = {
            float(value): position for position, value in enumerate(self.phase_x_values)
        }
        self._phase_y_position_to_index = {
            float(value): position for position, value in enumerate(self.phase_y_values)
        }
        self._phase_cell_to_row_indices = {}
        for row_index, row in self.data_df.iterrows():
            x_position = self._phase_x_position_to_index[float(row["x"])]
            y_position = self._phase_y_position_to_index[float(row["y"])]
            self._phase_cell_to_row_indices.setdefault((x_position, y_position), []).append(int(row_index))

    def _color_for_cluster(self, cluster_label: str) -> tuple[float, float, float, float]:
        if cluster_label in self.cluster_color_map:
            return self.cluster_color_map[cluster_label]
        color_index = len(self.cluster_color_map)
        color = plt.get_cmap("tab20")(color_index) if color_index < 20 else plt.get_cmap("hsv")(
            (color_index * 0.61803398875) % 1.0
        )
        self.cluster_color_map[cluster_label] = to_rgba(color)
        return self.cluster_color_map[cluster_label]

    def _family_for_cluster(self, cluster_label: str) -> str:
        if cluster_label not in self.cluster_family_map:
            self.cluster_family_map[cluster_label] = MULTI_XRD_CLUSTER_FAMILIES[
                len(self.cluster_family_map) % len(MULTI_XRD_CLUSTER_FAMILIES)
            ]
        return self.cluster_family_map[cluster_label]

    def _color_for_overlay_trace(
        self, cluster_label: str, shade_rank: int, traces_in_cluster: int
    ) -> tuple[float, float, float, float]:
        colormap = plt.get_cmap(self._family_for_cluster(cluster_label))
        if traces_in_cluster <= 1:
            shade = 0.78
        else:
            shade = float(np.linspace(0.48, 0.93, traces_in_cluster)[shade_rank])
        return to_rgba(colormap(shade))

    def _phase_background_collection(self) -> PatchCollection:
        if self.data_df is None:
            return PatchCollection([])
        patches: list[Rectangle] = []
        facecolors: list[tuple[float, float, float, float]] = []
        for _, row in self.data_df.iterrows():
            x_index = self._phase_x_position_to_index[float(row["x"])]
            y_index = self._phase_y_position_to_index[float(row["y"])]
            left, right = self.phase_x_edges[x_index], self.phase_x_edges[x_index + 1]
            bottom, top = self.phase_y_edges[y_index], self.phase_y_edges[y_index + 1]
            patches.append(Rectangle((left, bottom), right - left, top - bottom))
            facecolors.append(
                lighten_color(self._color_for_cluster(str(row["cluster"])), BACKGROUND_LIGHTENING)
            )
        return PatchCollection(
            patches,
            facecolor=facecolors,
            edgecolor="none",
            linewidth=0.0,
            antialiased=False,
            zorder=1,
        )

    def _property_tile_collection(
        self, values: np.ndarray, valid_rows: np.ndarray, norm: Normalize
    ) -> PatchCollection:
        """Fallback edge-free property tiles when interpolation is unavailable."""

        if self.performance_df is None:
            return PatchCollection([])

        x_to_index = {float(value): position for position, value in enumerate(self.performance_x_values)}
        y_to_index = {float(value): position for position, value in enumerate(self.performance_y_values)}
        cmap = plt.get_cmap(PROPERTY_COLORMAP)
        patches: list[Rectangle] = []
        facecolors: list[tuple[float, float, float, float]] = []
        for position in valid_rows:
            row = self.performance_df.iloc[int(position)]
            x_index = x_to_index[float(row["_x"])]
            y_index = y_to_index[float(row["_y"])]
            left, right = self.performance_x_edges[x_index], self.performance_x_edges[x_index + 1]
            bottom, top = self.performance_y_edges[y_index], self.performance_y_edges[y_index + 1]
            patches.append(Rectangle((left, bottom), right - left, top - bottom))
            colour = list(to_rgba(cmap(norm(values[int(position)]))))
            colour[3] = PROPERTY_INTERPOLATION_ALPHA
            facecolors.append(tuple(colour))
        return PatchCollection(
            patches,
            facecolor=facecolors,
            edgecolor="none",
            linewidth=0.0,
            antialiased=False,
            zorder=1,
        )

    def _property_interpolation_data(
        self, values: np.ndarray, valid_positions: np.ndarray
    ) -> tuple[np.ndarray, np.ndarray, np.ndarray] | None:
        """Aggregate duplicate coordinates before triangulated interpolation."""

        if self.performance_df is None or valid_positions.size < 3:
            return None
        table = pd.DataFrame(
            {
                "x": self.performance_df.iloc[valid_positions]["_x"].to_numpy(dtype=float),
                "y": self.performance_df.iloc[valid_positions]["_y"].to_numpy(dtype=float),
                "value": values[valid_positions],
            }
        )
        grouped = table.groupby(["x", "y"], as_index=False, sort=False)["value"].mean()
        if len(grouped) < 3:
            return None
        x_values = grouped["x"].to_numpy(dtype=float)
        y_values = grouped["y"].to_numpy(dtype=float)
        z_values = grouped["value"].to_numpy(dtype=float)
        coordinates = np.column_stack((x_values, y_values))
        if np.linalg.matrix_rank(coordinates - np.mean(coordinates, axis=0)) < 2:
            return None
        return x_values, y_values, z_values

    def _draw_property_interpolation(self, values: np.ndarray, valid_positions: np.ndarray, norm: Normalize) -> bool:
        """Render a transparent, boundary-aware triangulated property surface."""

        interpolation_data = self._property_interpolation_data(values, valid_positions)
        if interpolation_data is None:
            return False
        x_values, y_values, z_values = interpolation_data

        try:
            triangulation = Triangulation(x_values, y_values)
        except (RuntimeError, ValueError):
            return False

        triangles = triangulation.triangles
        if triangles.size == 0:
            return False

        triangle_x = x_values[triangles]
        triangle_y = y_values[triangles]
        edge_lengths = np.stack(
            (
                np.hypot(triangle_x[:, 0] - triangle_x[:, 1], triangle_y[:, 0] - triangle_y[:, 1]),
                np.hypot(triangle_x[:, 1] - triangle_x[:, 2], triangle_y[:, 1] - triangle_y[:, 2]),
                np.hypot(triangle_x[:, 2] - triangle_x[:, 0], triangle_y[:, 2] - triangle_y[:, 0]),
            ),
            axis=1,
        )
        coordinate_pitch = self.performance_coordinate_pitch
        if coordinate_pitch is None or coordinate_pitch <= 0:
            coordinate_pitch = self._estimate_property_coordinate_pitch()
        if coordinate_pitch is None or coordinate_pitch <= 0:
            return False

        # Long Delaunay edges bridge large unmeasured gaps. Masking them forms a
        # data-supported boundary and prevents colour from leaking beyond the map.
        max_supported_edge = PROPERTY_BOUNDARY_EDGE_FACTOR * coordinate_pitch
        triangulation.set_mask(np.max(edge_lengths, axis=1) > max_supported_edge)
        if triangulation.mask is not None and np.all(triangulation.mask):
            return False

        x_span = float(np.ptp(x_values))
        y_span = float(np.ptp(y_values))
        if x_span <= 0 or y_span <= 0:
            return False
        aspect_ratio = x_span / y_span
        x_resolution = int(np.clip(
            PROPERTY_INTERPOLATION_BASE_RESOLUTION * np.sqrt(aspect_ratio),
            PROPERTY_INTERPOLATION_MIN_RESOLUTION,
            PROPERTY_INTERPOLATION_MAX_RESOLUTION,
        ))
        y_resolution = int(np.clip(
            PROPERTY_INTERPOLATION_BASE_RESOLUTION / np.sqrt(aspect_ratio),
            PROPERTY_INTERPOLATION_MIN_RESOLUTION,
            PROPERTY_INTERPOLATION_MAX_RESOLUTION,
        ))
        x_grid = np.linspace(np.min(x_values), np.max(x_values), x_resolution)
        y_grid = np.linspace(np.min(y_values), np.max(y_values), y_resolution)
        grid_x, grid_y = np.meshgrid(x_grid, y_grid)

        try:
            interpolator = LinearTriInterpolator(triangulation, z_values)
            grid_values = interpolator(grid_x, grid_y)
        except (RuntimeError, ValueError):
            return False
        if np.ma.count(grid_values) == 0:
            return False

        cmap = plt.get_cmap(PROPERTY_COLORMAP).copy()
        cmap.set_bad((0.0, 0.0, 0.0, 0.0))
        self.property_ax.pcolormesh(
            grid_x,
            grid_y,
            grid_values,
            shading="auto",
            cmap=cmap,
            norm=norm,
            alpha=PROPERTY_INTERPOLATION_ALPHA,
            edgecolors="none",
            antialiased=False,
            zorder=1,
        )
        return True

    def _set_phase_placeholder(self, message: str) -> None:
        self.phase_fig.clear()
        self.phase_ax = self.phase_fig.add_subplot(111)
        self.phase_ax.set_facecolor(PLOT_BACKGROUND)
        self.phase_ax.axis("off")
        self.phase_ax.text(
            0.5, 0.5, message,
            ha="center", va="center", transform=self.phase_ax.transAxes,
            fontsize=8.9, color=MUTED_TEXT_COLOR, wrap=True, fontfamily="Segoe UI",
        )
        self.phase_fig.subplots_adjust(left=0.04, right=0.97, top=0.94, bottom=0.06)
        self.phase_canvas.draw_idle()
        self._phase_map_has_been_drawn = False

    def _set_property_placeholder(self, message: str) -> None:
        self.property_fig.clear()
        self.property_ax = self.property_fig.add_subplot(111)
        self.property_ax.set_facecolor(PLOT_BACKGROUND)
        self.property_ax.axis("off")
        self.property_ax.text(
            0.5, 0.5, message,
            ha="center", va="center", transform=self.property_ax.transAxes,
            fontsize=8.9, color=MUTED_TEXT_COLOR, wrap=True, fontfamily="Segoe UI",
        )
        self.property_fig.subplots_adjust(left=0.04, right=0.97, top=0.94, bottom=0.06)
        self.property_canvas.draw_idle()
        self._property_map_has_been_drawn = False

    def _set_property_placeholder_if_no_dataset(self) -> None:
        if self.performance_df is None:
            self._set_property_placeholder(
                "Import a property workbook to display one selected property map.\n\n"
                "The first two columns must be X and Y coordinates."
            )

    def _redraw_phase_map(self, preserve_view: bool = True) -> None:
        if not self.project_loaded or self.data_df is None:
            self._set_phase_placeholder("Load a phase project to display the phase / cluster map.")
            return

        previous_xlim = previous_ylim = None
        if preserve_view and self._phase_map_has_been_drawn:
            previous_xlim = self.phase_ax.get_xlim()
            previous_ylim = self.phase_ax.get_ylim()

        self.phase_ax.clear()
        self.phase_ax.set_facecolor(PLOT_BACKGROUND)
        self._phase_selection_artist = None
        self._drag_rectangle = None
        self.phase_ax.add_collection(self._phase_background_collection())

        for cluster_label in self.sorted_clusters():
            group = self.data_df[self.data_df["cluster"] == cluster_label]
            self.phase_ax.scatter(
                group["x"], group["y"],
                s=FOREGROUND_POINT_SIZE,
                marker="o",
                color=self._color_for_cluster(cluster_label),
                edgecolors="none",
                linewidths=0.0,
                alpha=1.0,
                label=f"Cluster {cluster_label}",
                zorder=3,
            )

        self.phase_ax.set_xlabel(PHASE_X_AXIS_LABEL, fontsize=10.2, color=TEXT_COLOR)
        self.phase_ax.set_ylabel(PHASE_Y_AXIS_LABEL, fontsize=10.2, color=TEXT_COLOR)
        self.phase_ax.set_title("Phase / cluster map", fontsize=11.2, color=TEXT_COLOR, pad=8)
        self.phase_ax.tick_params(colors=TEXT_COLOR, labelsize=8.8)
        self.phase_ax.set_aspect("equal", adjustable="box")
        self.phase_ax.grid(False)
        self.phase_ax.margins(0.0)
        self.phase_ax.legend(
            title="Cluster",
            loc="upper left",
            bbox_to_anchor=(1.015, 1.0),
            borderaxespad=0,
            fontsize=8.2,
            title_fontsize=8.8,
            frameon=True,
            facecolor=PANEL_BACKGROUND,
            edgecolor=BORDER_COLOR,
        )
        self.phase_fig.subplots_adjust(left=0.10, right=0.78, top=0.90, bottom=0.12)

        if previous_xlim is not None and previous_ylim is not None:
            self.phase_ax.set_xlim(previous_xlim)
            self.phase_ax.set_ylim(previous_ylim)
        else:
            self.phase_ax.set_xlim(self.phase_x_edges[0], self.phase_x_edges[-1])
            self.phase_ax.set_ylim(self.phase_y_edges[0], self.phase_y_edges[-1])

        self._draw_phase_selection_overlay()
        self._create_drag_rectangle()
        self._phase_map_has_been_drawn = True
        self.phase_canvas.draw_idle()

    def _redraw_property_map(self, preserve_view: bool = True) -> None:
        if self.performance_df is None or self.current_property_column is None:
            self._set_property_placeholder(
                "Import a property workbook to display one selected property map.\n\n"
                "The first two columns must be X and Y coordinates."
            )
            return

        previous_xlim = previous_ylim = None
        if preserve_view and self._property_map_has_been_drawn:
            previous_xlim = self.property_ax.get_xlim()
            previous_ylim = self.property_ax.get_ylim()

        self.property_fig.clear()
        self.property_ax = self.property_fig.add_subplot(111)
        self.property_ax.set_facecolor(PLOT_BACKGROUND)
        self._property_selection_artist = None

        values = pd.to_numeric(
            self.performance_df[self.current_property_column], errors="coerce"
        ).to_numpy(dtype=float)
        valid_mask = np.isfinite(values)
        valid_positions = np.flatnonzero(valid_mask)
        if valid_positions.size == 0:
            self._set_property_placeholder(
                f"The selected property '{self.current_property_column}' has no numeric values."
            )
            return

        finite_values = values[valid_mask]
        value_min, value_max = float(np.nanmin(finite_values)), float(np.nanmax(finite_values))
        if np.isclose(value_min, value_max):
            padding = max(abs(value_min) * 0.01, 1.0)
            norm = Normalize(vmin=value_min - padding, vmax=value_max + padding)
        else:
            norm = Normalize(vmin=value_min, vmax=value_max)

        interpolation_drawn = False
        if self.property_interpolation_enabled:
            interpolation_drawn = self._draw_property_interpolation(values, valid_positions, norm)

        # If triangulation is not possible (for example, collinear data), retain
        # the previous edge-free cell representation as a transparent fallback.
        if not interpolation_drawn:
            if self._performance_grid_ready:
                self.property_ax.add_collection(
                    self._property_tile_collection(values, valid_positions, norm)
                )
            else:
                self.property_ax.scatter(
                    self.performance_df.loc[valid_mask, "_x"],
                    self.performance_df.loc[valid_mask, "_y"],
                    c=finite_values,
                    cmap=PROPERTY_COLORMAP,
                    norm=norm,
                    s=85,
                    marker="s",
                    edgecolors="none",
                    alpha=PROPERTY_INTERPOLATION_ALPHA,
                    zorder=1,
                )

        # Measured points remain fully saturated above the transparent interpolation.
        self.property_ax.scatter(
            self.performance_df.loc[valid_mask, "_x"],
            self.performance_df.loc[valid_mask, "_y"],
            c=finite_values,
            cmap=PROPERTY_COLORMAP,
            norm=norm,
            s=30,
            marker="o",
            edgecolors="none",
            alpha=0.98,
            zorder=3,
        )

        title_suffix = " — interpolated" if interpolation_drawn else ""
        self.property_ax.set_xlabel(PROPERTY_X_AXIS_LABEL, fontsize=10.2, color=TEXT_COLOR)
        self.property_ax.set_ylabel(PROPERTY_Y_AXIS_LABEL, fontsize=10.2, color=TEXT_COLOR)
        self.property_ax.set_title(
            f"{self.current_property_column}{title_suffix}",
            fontsize=11.2, color=TEXT_COLOR, pad=8,
        )
        self.property_ax.tick_params(colors=TEXT_COLOR, labelsize=8.8)
        self.property_ax.set_aspect("equal", adjustable="box")
        self.property_ax.grid(False)
        self.property_ax.margins(0.0)

        sm = ScalarMappable(norm=norm, cmap=plt.get_cmap(PROPERTY_COLORMAP))
        sm.set_array(finite_values)
        colorbar = self.property_fig.colorbar(sm, ax=self.property_ax, shrink=0.88, pad=0.025)
        colorbar.set_label(self.current_property_column, color=TEXT_COLOR, fontsize=9)
        colorbar.ax.tick_params(labelsize=8, colors=TEXT_COLOR)
        colorbar.outline.set_edgecolor(BORDER_COLOR)

        self.property_fig.subplots_adjust(left=0.10, right=0.89, top=0.90, bottom=0.12)
        if previous_xlim is not None and previous_ylim is not None:
            self.property_ax.set_xlim(previous_xlim)
            self.property_ax.set_ylim(previous_ylim)
        elif self._performance_grid_ready:
            self.property_ax.set_xlim(self.performance_x_edges[0], self.performance_x_edges[-1])
            self.property_ax.set_ylim(self.performance_y_edges[0], self.performance_y_edges[-1])

        self._draw_property_selection_overlay()
        self._property_map_has_been_drawn = True
        self.property_canvas.draw_idle()

    def _draw_phase_selection_overlay(self) -> None:
        if not self.selected_rows or self.data_df is None:
            return
        selected = self.data_df.loc[sorted(self.selected_rows)]
        self._phase_selection_artist = self.phase_ax.scatter(
            selected["x"], selected["y"],
            s=SELECTED_POINT_SIZE,
            marker="o",
            facecolors="none",
            edgecolors="#111820",
            linewidths=1.5,
            zorder=7,
        )

    def _draw_property_selection_overlay(self) -> None:
        if not self.selected_performance_rows or self.performance_df is None:
            return
        selected = self.performance_df.iloc[sorted(self.selected_performance_rows)]
        self._property_selection_artist = self.property_ax.scatter(
            selected["_x"], selected["_y"],
            s=PROPERTY_SELECTED_POINT_SIZE,
            marker="o",
            facecolors="none",
            edgecolors="#111820",
            linewidths=1.5,
            zorder=7,
        )

    def _create_drag_rectangle(self) -> None:
        self._drag_rectangle = Rectangle(
            (0.0, 0.0), 0.0, 0.0,
            fill=False,
            edgecolor="#111820",
            linewidth=1.1,
            linestyle="--",
            visible=False,
            zorder=8,
        )
        self.phase_ax.add_patch(self._drag_rectangle)

    # =====================================================
    # Synchronisation between phase and property maps
    # =====================================================

    def _nearest_performance_match(self, phase_row_index: int) -> tuple[int, float] | None:
        """Return the nearest property row only when it satisfies the max-distance tolerance."""

        if self.data_df is None or self.performance_df is None or self.performance_df.empty:
            return None
        row = self.data_df.loc[phase_row_index]
        coordinates = self.performance_df[["_x", "_y"]].to_numpy(dtype=float)
        delta = coordinates - np.array([float(row["x"]), float(row["y"])])
        distance_squared = np.einsum("ij,ij->i", delta, delta)
        position = int(np.argmin(distance_squared))
        distance = float(np.sqrt(distance_squared[position]))
        tolerance = self._active_match_tolerance(strict=False)
        if tolerance is not None and distance > tolerance:
            return None
        return position, distance

    def _sync_performance_selection(self, redraw: bool = True) -> None:
        """Mirror only tolerance-accepted phase matches on the property map."""

        if self.performance_df is None:
            self.selected_performance_rows.clear()
            self.nearest_match_var.set("0")
            return

        matched: set[int] = set()
        accepted_phase_count = 0
        selected_count = len(self.selected_rows)
        if self.project_loaded:
            for phase_row_index in sorted(self.selected_rows):
                match = self._nearest_performance_match(phase_row_index)
                if match is not None:
                    accepted_phase_count += 1
                    matched.add(match[0])
        selection_changed = matched != self.selected_performance_rows
        self.selected_performance_rows = matched
        if selected_count:
            self.nearest_match_var.set(f"{accepted_phase_count}/{selected_count}")
        else:
            self.nearest_match_var.set("0")
        if redraw or selection_changed:
            self._redraw_property_map(preserve_view=True)

    # =====================================================
    # Export selected phase/property matches
    # =====================================================

    def _export_selected_matches(self) -> None:
        if not self.project_loaded or self.data_df is None:
            self._show_message("No phase project loaded", "Load a phase workbook first.", "warning")
            return
        if self.performance_df is None:
            self._show_message(
                "No property workbook loaded",
                "Import the correlated property Excel workbook before exporting matches.",
                "warning",
            )
            return
        if not self.selected_rows:
            self._show_message("No selected phase points", "Select one or more phase-map points first.", "warning")
            return

        records: list[dict[str, object]] = []
        for phase_row_index in sorted(self.selected_rows):
            phase = self.data_df.loc[phase_row_index]
            match = self._nearest_performance_match(phase_row_index)
            if match is None:
                continue
            property_position, distance = match
            property_row = self.performance_df.iloc[property_position]
            record: dict[str, object] = {
                "phase_dat_filename": phase["dat_filename"],
                "phase_x": phase["x"],
                "phase_y": phase["y"],
                "phase_cluster": phase["cluster"],
                "phase_excel_row": phase["_excel_row"],
                "nearest_property_excel_row": property_row["_source_excel_row"],
                "nearest_property_x": property_row["_x"],
                "nearest_property_y": property_row["_y"],
                "nearest_coordinate_distance": distance,
                "maximum_match_distance": self._active_match_tolerance(strict=False),
            }
            for column in self.performance_raw_columns:
                record[f"property__{column}"] = property_row[column]
            records.append(record)

        if not records:
            self._show_message("No exportable matches", "No nearest property coordinates could be resolved.", "warning")
            return

        export_dataframe = pd.DataFrame(records)
        default_dir = (
            self.save_excel_file.parent
            if self.save_excel_file is not None
            else self.performance_excel_file.parent if self.performance_excel_file else Path.cwd()
        )
        default_name = "phase_property_nearest_matches.xlsx"
        filename = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export selected phase-to-property matches",
            initialdir=str(default_dir),
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not filename:
            return

        try:
            output_path = Path(filename)
            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                export_dataframe.to_excel(writer, sheet_name="Selected_matches", index=False)
                metadata = pd.DataFrame(
                    {
                        "Item": [
                            "Phase workbook",
                            "Property workbook",
                            "Phase selection count",
                            "Property map column",
                            "Maximum accepted matching distance",
                            "Recommended matching distance",
                            "Match rule",
                        ],
                        "Value": [
                            str(self.input_excel_file) if self.input_excel_file else "",
                            str(self.performance_excel_file) if self.performance_excel_file else "",
                            len(self.selected_rows),
                            self.current_property_column or "",
                            self._active_match_tolerance(strict=False),
                            self.recommended_match_tolerance,
                            "Nearest Euclidean neighbour accepted only when its distance is not greater than the configured maximum.",
                        ],
                    }
                )
                metadata.to_excel(writer, sheet_name="Metadata", index=False)

            workbook = load_workbook(output_path)
            for sheet in workbook.worksheets:
                sheet.freeze_panes = "A2"
                for cell in sheet[1]:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="626262")
                for column_cells in sheet.columns:
                    values = [len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells]
                    sheet.column_dimensions[column_cells[0].column_letter].width = min(max(max(values) + 2, 12), 45)
            workbook.save(output_path)
        except Exception as error:
            self._show_message("Export failed", str(error), "error")
            return

        self._set_status(f"Exported {len(export_dataframe)} selected phase-to-property match(es) to {output_path.name}.")
        self._show_message(
            "Export completed",
            f"Exported {len(export_dataframe)} selected match(es) to:\n{output_path}",
            "info",
        )

    # =====================================================
    # Phase-map mouse interaction
    # =====================================================

    def _toolbar_navigation_is_active(self) -> bool:
        return bool(getattr(self.phase_toolbar, "mode", ""))

    @staticmethod
    def _key_is_control(key) -> bool:
        return str(key).lower() in {"control", "ctrl", "control_l", "control_r"}

    def _on_phase_key_press(self, event) -> None:
        if self._key_is_control(event.key):
            self._control_key_down = True

    def _on_phase_key_release(self, event) -> None:
        if self._key_is_control(event.key):
            self._control_key_down = False

    def _event_has_control(self, event) -> bool:
        key = str(getattr(event, "key", "") or "").lower()
        return self._control_key_down or "control" in key or "ctrl" in key

    def _focus_phase_canvas(self, _event=None) -> None:
        try:
            self.phase_canvas_widget.focus_set()
        except tk.TclError:
            pass

    def _on_phase_mouse_press(self, event) -> None:
        if not self.project_loaded or self._toolbar_navigation_is_active():
            return

        # A click on the phase canvas outside the data axes clears all active selections.
        if event.button == MouseButton.LEFT and event.inaxes is not self.phase_ax:
            self._clear_selection()
            self._drag_start = None
            self._dragging = False
            self._drag_additive = False
            return

        if event.inaxes is not self.phase_ax:
            return

        if event.button == MouseButton.LEFT:
            if event.xdata is None or event.ydata is None:
                self._clear_selection()
                return
            self._drag_start = (
                float(event.x), float(event.y), float(event.xdata), float(event.ydata)
            )
            self._dragging = False
            self._drag_additive = self._event_has_control(event)
        elif event.button == MouseButton.RIGHT:
            self._handle_phase_right_click(event)

    def _on_phase_mouse_motion(self, event) -> None:
        if (
            self._drag_start is None
            or self._toolbar_navigation_is_active()
            or event.inaxes is not self.phase_ax
        ):
            return
        start_x, start_y, start_data_x, start_data_y = self._drag_start
        if np.hypot(event.x - start_x, event.y - start_y) < DRAG_THRESHOLD_PIXELS:
            return
        if event.xdata is None or event.ydata is None:
            return
        self._dragging = True
        self._update_drag_rectangle(start_data_x, start_data_y, float(event.xdata), float(event.ydata))

    def _on_phase_mouse_release(self, event) -> None:
        if event.button != MouseButton.LEFT or self._drag_start is None:
            return

        _, _, start_data_x, start_data_y = self._drag_start
        additive = self._drag_additive
        self._drag_start = None
        self._drag_additive = False
        if self._toolbar_navigation_is_active():
            return

        if self._dragging:
            self._hide_drag_rectangle()
            self._dragging = False
            release_data = self._release_phase_data_position(event)
            if release_data is None:
                return
            self._select_rows_in_phase_rectangle(
                start_data_x, start_data_y, release_data[0], release_data[1], additive
            )
            return

        self._dragging = False
        if event.inaxes is not self.phase_ax:
            return

        cell_row_index = self._get_phase_row_at_event(event)
        marker_row_index = self._get_nearest_phase_row_by_screen_distance(event)

        # Ctrl + click only changes selection; it never opens XRD.
        if additive:
            if cell_row_index is None:
                return
            updated = set(self.selected_rows)
            if cell_row_index in updated:
                updated.remove(cell_row_index)
            else:
                updated.add(cell_row_index)
            self._set_selected_rows(updated)
            return

        # Only a direct hit on an already-outlined marker opens a multi-pattern overlay.
        if (
            len(self.selected_rows) > 1
            and marker_row_index is not None
            and marker_row_index in self.selected_rows
        ):
            self._show_selected_xrd_overlay()
            return

        if cell_row_index is None:
            self._clear_selection()
            return

        if self.selected_rows == {cell_row_index}:
            self._show_xrd_plot(cell_row_index)
        else:
            self._set_selected_rows({cell_row_index})

    def _on_non_phase_canvas_click(self, event) -> None:
        """Clicking the property/XRD canvas counts as clicking outside the phase map."""

        if event.button == MouseButton.LEFT and self.selected_rows:
            self._clear_selection()

    def _handle_phase_right_click(self, event) -> None:
        cell_row_index = self._get_phase_row_at_event(event)
        if cell_row_index is not None and cell_row_index not in self.selected_rows:
            self._set_selected_rows({cell_row_index})
        if self.selected_rows:
            self._change_selected_clusters()

    def _release_phase_data_position(self, event) -> tuple[float, float] | None:
        if event.xdata is not None and event.ydata is not None:
            return float(event.xdata), float(event.ydata)
        try:
            data_x, data_y = self.phase_ax.transData.inverted().transform((event.x, event.y))
        except Exception:
            return None
        x_min, x_max = sorted(self.phase_ax.get_xlim())
        y_min, y_max = sorted(self.phase_ax.get_ylim())
        return float(np.clip(data_x, x_min, x_max)), float(np.clip(data_y, y_min, y_max))

    def _update_drag_rectangle(self, x_start: float, y_start: float, x_end: float, y_end: float) -> None:
        if self._drag_rectangle is None:
            return
        left, right = sorted((x_start, x_end))
        bottom, top = sorted((y_start, y_end))
        self._drag_rectangle.set_xy((left, bottom))
        self._drag_rectangle.set_width(right - left)
        self._drag_rectangle.set_height(top - bottom)
        self._drag_rectangle.set_visible(True)
        self.phase_canvas.draw_idle()

    def _hide_drag_rectangle(self) -> None:
        if self._drag_rectangle is not None:
            self._drag_rectangle.set_visible(False)
            self.phase_canvas.draw_idle()

    def _select_rows_in_phase_rectangle(
        self,
        x_start: float,
        y_start: float,
        x_end: float,
        y_end: float,
        additive: bool,
    ) -> None:
        if self.data_df is None:
            return
        left, right = sorted((x_start, x_end))
        bottom, top = sorted((y_start, y_end))
        mask = self.data_df["x"].between(left, right, inclusive="both") & self.data_df["y"].between(
            bottom, top, inclusive="both"
        )
        selected = set(self.data_df.index[mask].to_numpy(dtype=int).tolist())
        if additive:
            selected.update(self.selected_rows)
        self._set_selected_rows(selected)

    def _get_phase_row_at_event(self, event) -> int | None:
        if not self.project_loaded:
            return None
        if event.xdata is not None and event.ydata is not None:
            row = self._get_phase_row_from_cell(float(event.xdata), float(event.ydata))
            if row is not None:
                return row
        return self._get_nearest_phase_row_by_screen_distance(event)

    def _get_phase_row_from_cell(self, data_x: float, data_y: float) -> int | None:
        if (
            self.phase_x_edges.size == 0
            or self.phase_y_edges.size == 0
            or not (
                self.phase_x_edges[0] <= data_x <= self.phase_x_edges[-1]
                and self.phase_y_edges[0] <= data_y <= self.phase_y_edges[-1]
            )
        ):
            return None
        x_index = int(np.searchsorted(self.phase_x_edges, data_x, side="right") - 1)
        y_index = int(np.searchsorted(self.phase_y_edges, data_y, side="right") - 1)
        x_index = min(max(x_index, 0), len(self.phase_x_values) - 1)
        y_index = min(max(y_index, 0), len(self.phase_y_values) - 1)
        rows = self._phase_cell_to_row_indices.get((x_index, y_index), [])
        return int(rows[0]) if rows else None

    def _get_nearest_phase_row_by_screen_distance(self, event) -> int | None:
        if self.data_df is None or self.data_df.empty:
            return None
        coordinates = self.data_df[["x", "y"]].to_numpy(dtype=float)
        display_coordinates = self.phase_ax.transData.transform(coordinates)
        mouse_xy = np.array([event.x, event.y], dtype=float)
        squared_distances = np.sum((display_coordinates - mouse_xy) ** 2, axis=1)
        position = int(np.argmin(squared_distances))
        if squared_distances[position] > PICK_RADIUS_PIXELS**2:
            return None
        return int(self.data_df.index[position])

    def _set_selected_rows(self, selected_rows: Iterable[int]) -> None:
        if self.data_df is None:
            self.selected_rows.clear()
            return
        valid = {int(index) for index in selected_rows if int(index) in self.data_df.index}
        self.selected_rows = valid
        self._draw_or_refresh_phase_selection()
        self._sync_performance_selection(redraw=True)
        self._refresh_project_summary()
        self._refresh_lattice_scope_hint()

    def _draw_or_refresh_phase_selection(self) -> None:
        if not self._phase_map_has_been_drawn:
            return
        if self._phase_selection_artist is not None:
            try:
                self._phase_selection_artist.remove()
            except (ValueError, AttributeError):
                pass
        self._phase_selection_artist = None
        self._draw_phase_selection_overlay()
        self.phase_canvas.draw_idle()

    def _clear_selection(self) -> None:
        if not self.selected_rows and not self.selected_performance_rows:
            return
        self.selected_rows.clear()
        self.selected_performance_rows.clear()
        self._draw_or_refresh_phase_selection()
        self._redraw_property_map(preserve_view=True)
        self._refresh_project_summary()
        self._refresh_lattice_scope_hint()
        self._set_status("Cleared the phase and linked property selections.")

    # =====================================================
    # Paths, status, and application lifecycle
    # =====================================================

    def _refresh_path_variables(self) -> None:
        self.excel_source_var.set(str(self.original_excel_file) if self.original_excel_file else "Not selected")
        self.active_workbook_var.set(str(self.input_excel_file) if self.input_excel_file else "Not loaded")
        self.output_workbook_var.set(str(self.save_excel_file) if self.save_excel_file else "Not created")
        self.dat_dir_var.set(str(self.dat_dir) if self.dat_dir else "Not selected")
        self.performance_excel_var.set(
            str(self.performance_excel_file) if self.performance_excel_file else "Not imported"
        )

    def _refresh_project_summary(self) -> None:
        if self.project_loaded and self.data_df is not None:
            self.points_var.set(str(len(self.data_df)))
            self.clusters_var.set(str(len(self.sorted_clusters())))
            self.dat_count_var.set(str(sum(len(paths) for paths in self.dat_index.values())))
            self.selection_var.set(str(len(self.selected_rows)))
        else:
            self.points_var.set("-")
            self.clusters_var.set("-")
            self.dat_count_var.set("-")
            self.selection_var.set("0")
        self.nearest_match_var.set(str(len(self.selected_performance_rows)))
        self._refresh_lattice_scope_hint()

    def _set_status(self, message: str) -> None:
        self.status_var.set(message)
        print(f"[{APP_NAME}] {message}")

    def _open_output_folder(self) -> None:
        if self.save_excel_file is None:
            self._show_message("No output folder", "Load a phase workbook first.", "warning")
            return
        folder = self.save_excel_file.parent
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(folder))  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except Exception as error:
            self._show_message("Could not open output folder", str(error), "error")

    def _show_message(self, title: str, message: str, level: str = "info") -> None:
        if level == "error":
            messagebox.showerror(title, message, parent=self.root)
        elif level == "warning":
            messagebox.showwarning(title, message, parent=self.root)
        else:
            messagebox.showinfo(title, message, parent=self.root)

    def _on_close(self) -> None:
        # A scheduled batch tick may still be pending. Mark it cancelled before
        # destroying Tk so no further work is requested from a closed UI.
        self._lattice_batch_cancel_requested = True
        self._lattice_batch_job = None
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def run(self) -> None:
        self.root.mainloop()



# =========================================================
# One-to-one property linkage and enriched trace-table update
# =========================================================
#
# This section deliberately extends the stable dashboard implementation above
# rather than altering its core map/XRD/lattice routines. It adds coordinate-level
# one-to-one phase-to-property matching, selected-property averages, an enriched
# trace table, and export-ready lattice/property context.

_BASE_CLUSTAR_INIT = ClustarApp.__init__
_BASE_SELECT_PERFORMANCE_WORKBOOK = ClustarApp._select_performance_workbook
_BASE_FIT_PEAKS_AND_CALCULATE_LATTICE = ClustarApp._fit_peaks_and_calculate_lattice
_BASE_FINISH_LATTICE_BATCH = ClustarApp._finish_lattice_batch
_BASE_CLEAR_LATTICE_PEAK_RANGES = ClustarApp._clear_lattice_peak_ranges
_BASE_RESET_LATTICE_ANALYSIS = ClustarApp._reset_lattice_analysis


def _enhanced_init(self: ClustarApp) -> None:
    # Coordinate-level maps: if several DAT records share one phase coordinate,
    # they intentionally inherit the same unique property-coordinate match.
    self.phase_to_property_matches: dict[int, tuple[int, float]] = {}
    self.trace_property_matches: dict[int, tuple[int, float]] = {}
    self.trace_lattice_results_by_row: dict[int, dict[str, object]] = {}
    self._trace_skipped_records: list[tuple[str, str]] = []
    self._trace_color_by_row: dict[int, tuple[float, float, float, float]] = {}
    self._trace_tree_property_columns: list[tuple[str, str]] = []
    self._trace_tree_fwhm_columns: list[str] = []
    _BASE_CLUSTAR_INIT(self)
    self._refresh_property_average_table()


def _build_property_map_panel_one_to_one(self: ClustarApp, parent: ttk.Frame) -> None:
    """Build the property map with a live selected-property average table beside it."""

    parent.grid_rowconfigure(1, weight=1)
    parent.grid_columnconfigure(0, weight=1)

    header = ttk.Frame(parent, style="Panel.TFrame")
    header.grid(row=0, column=0, sticky="ew", padx=3, pady=(0, 5))
    header.columnconfigure(0, weight=1)
    ttk.Label(header, text="Correlated property map", style="SectionTitle.TLabel").grid(
        row=0, column=0, sticky="w"
    )
    ttk.Label(header, text="Property", style="PanelMuted.TLabel").grid(
        row=0, column=1, sticky="e", padx=(8, 5)
    )
    self.property_combo = ttk.Combobox(
        header,
        textvariable=self.property_select_var,
        state="readonly",
        width=18,
    )
    self.property_combo.grid(row=0, column=2, sticky="e")
    self.property_combo.bind("<<ComboboxSelected>>", self._on_property_column_changed)
    self.property_interpolation_var = tk.BooleanVar(value=True)
    ttk.Checkbutton(
        header,
        text="Fill gaps",
        variable=self.property_interpolation_var,
        style="Panel.TCheckbutton",
        command=self._on_property_interpolation_changed,
    ).grid(row=0, column=3, sticky="e", padx=(8, 4))
    ttk.Button(header, text="Import Excel", command=self._select_performance_workbook).grid(
        row=0, column=4, sticky="e", padx=(5, 0)
    )

    content_pane = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
    content_pane.grid(row=1, column=0, sticky="nsew")

    figure_host = ttk.Frame(content_pane, style="Panel.TFrame")
    figure_host.grid_rowconfigure(0, weight=1)
    figure_host.grid_columnconfigure(0, weight=1)
    summary_host = ttk.Labelframe(content_pane, text=" Selected property averages ", padding=5)
    summary_host.grid_rowconfigure(1, weight=1)
    summary_host.grid_columnconfigure(0, weight=1)
    content_pane.add(figure_host, weight=3)
    content_pane.add(summary_host, weight=1)
    self.property_content_pane = content_pane

    self.property_average_info_var = tk.StringVar(
        master=self.root,
        value="No selected phase-to-property matches.",
    )
    ttk.Label(
        summary_host,
        textvariable=self.property_average_info_var,
        style="PanelMuted.TLabel",
        justify="left",
        wraplength=250,
    ).grid(row=0, column=0, sticky="ew", pady=(0, 5))

    average_tree_host = ttk.Frame(summary_host, style="Panel.TFrame")
    average_tree_host.grid(row=1, column=0, sticky="nsew")
    average_tree_host.grid_rowconfigure(0, weight=1)
    average_tree_host.grid_columnconfigure(0, weight=1)
    self.property_average_tree = ttk.Treeview(
        average_tree_host,
        columns=("property", "n", "mean"),
        show="headings",
        selectmode="none",
        height=11,
    )
    self.property_average_tree.heading("property", text="Property")
    self.property_average_tree.heading("n", text="n")
    self.property_average_tree.heading("mean", text="Mean")
    self.property_average_tree.column("property", width=155, minwidth=125, anchor="w")
    self.property_average_tree.column("n", width=42, minwidth=40, anchor="center", stretch=False)
    self.property_average_tree.column("mean", width=105, minwidth=85, anchor="e")
    self.property_average_tree.grid(row=0, column=0, sticky="nsew")
    average_y_scroll = ttk.Scrollbar(
        average_tree_host, orient="vertical", command=self.property_average_tree.yview
    )
    average_x_scroll = ttk.Scrollbar(
        average_tree_host, orient="horizontal", command=self.property_average_tree.xview
    )
    self.property_average_tree.configure(
        yscrollcommand=average_y_scroll.set,
        xscrollcommand=average_x_scroll.set,
    )
    average_y_scroll.grid(row=0, column=1, sticky="ns")
    average_x_scroll.grid(row=1, column=0, sticky="ew")

    self.property_fig = Figure(figsize=(7.2, 5.8), dpi=144, facecolor=PANEL_BACKGROUND)
    self.property_ax = self.property_fig.add_subplot(111)
    self.property_canvas = FigureCanvasTkAgg(self.property_fig, master=figure_host)
    self.property_canvas_widget = self.property_canvas.get_tk_widget()
    self.property_canvas_widget.grid(row=0, column=0, sticky="nsew")

    toolbar_host = ttk.Frame(figure_host, style="Panel.TFrame")
    toolbar_host.grid(row=1, column=0, sticky="ew", pady=(2, 0))
    self.property_toolbar = NavigationToolbar2Tk(
        self.property_canvas, toolbar_host, pack_toolbar=False
    )
    self.property_toolbar.update()
    self.property_toolbar.pack(fill="x")
    self._style_toolbar(self.property_toolbar)
    self.property_canvas.mpl_connect("button_press_event", self._on_non_phase_canvas_click)

    def _place_property_sash() -> None:
        try:
            width = int(content_pane.winfo_width())
            if width > 300:
                content_pane.sashpos(0, int(width * 0.72))
        except (tk.TclError, AttributeError):
            pass

    self.root.after(260, _place_property_sash)


def _build_xrd_panel_one_to_one(self: ClustarApp, parent: ttk.Frame) -> None:
    """Build the XRD panel with a dynamically widening property/lattice trace table."""

    parent.grid_rowconfigure(1, weight=1)
    parent.grid_columnconfigure(0, weight=1)

    title_row = ttk.Frame(parent, style="Panel.TFrame")
    title_row.grid(row=0, column=0, sticky="ew", padx=3, pady=(0, 5))
    title_row.columnconfigure(0, weight=1)
    ttk.Label(title_row, text="XRD pattern viewer", style="SectionTitle.TLabel").grid(
        row=0, column=0, sticky="w"
    )
    ttk.Label(title_row, textvariable=self.trace_summary_var, style="PanelMuted.TLabel").grid(
        row=0, column=1, sticky="e"
    )

    self.xrd_pane = ttk.PanedWindow(parent, orient=tk.VERTICAL)
    self.xrd_pane.grid(row=1, column=0, sticky="nsew")

    self.viewer_pane = ttk.PanedWindow(self.xrd_pane, orient=tk.HORIZONTAL)
    key_host = ttk.Labelframe(
        self.xrd_pane,
        text=" Displayed patterns / phase-property-lattice table ",
        padding=5,
    )
    self.xrd_pane.add(self.viewer_pane, weight=1)
    self.xrd_pane.add(key_host, weight=0)

    plot_host = ttk.Frame(self.viewer_pane, style="Panel.TFrame")
    lattice_host = ttk.Labelframe(
        self.viewer_pane,
        text=" Lattice parameter analysis ",
        padding=6,
    )
    self.viewer_pane.add(plot_host, weight=1)
    self.viewer_pane.add(lattice_host, weight=0)

    plot_host.grid_rowconfigure(0, weight=1)
    plot_host.grid_columnconfigure(0, weight=1)
    self.xrd_fig = Figure(figsize=(9.2, 4.5), dpi=144, facecolor=PANEL_BACKGROUND)
    self.xrd_ax = self.xrd_fig.add_subplot(111)
    self.xrd_canvas = FigureCanvasTkAgg(self.xrd_fig, master=plot_host)
    self.xrd_canvas_widget = self.xrd_canvas.get_tk_widget()
    self.xrd_canvas_widget.grid(row=0, column=0, sticky="nsew")
    self.xrd_canvas.mpl_connect("button_press_event", self._on_xrd_canvas_click)

    xrd_toolbar_host = ttk.Frame(plot_host, style="Panel.TFrame")
    xrd_toolbar_host.grid(row=1, column=0, sticky="ew", pady=(2, 0))
    self.xrd_toolbar = NavigationToolbar2Tk(self.xrd_canvas, xrd_toolbar_host, pack_toolbar=False)
    self.xrd_toolbar.update()
    self.xrd_toolbar.pack(fill="x")
    self._style_toolbar(self.xrd_toolbar)

    self._build_lattice_panel(lattice_host)

    key_host.grid_rowconfigure(0, weight=1)
    key_host.grid_columnconfigure(0, weight=1)
    tree_host = ttk.Frame(key_host, style="Panel.TFrame")
    tree_host.grid(row=0, column=0, sticky="nsew")
    tree_host.grid_rowconfigure(0, weight=1)
    tree_host.grid_columnconfigure(0, weight=1)

    self._trace_tree_base_columns = (
        "line", "file", "cluster", "phase_coordinate", "property_coordinate",
        "property_row", "distance", "status",
    )
    self.trace_tree = ttk.Treeview(
        tree_host,
        columns=self._trace_tree_base_columns,
        show="headings",
        selectmode="browse",
        height=6,
    )
    self.trace_tree.grid(row=0, column=0, sticky="nsew")
    y_scroll = ttk.Scrollbar(tree_host, orient="vertical", command=self.trace_tree.yview)
    x_scroll = ttk.Scrollbar(tree_host, orient="horizontal", command=self.trace_tree.xview)
    self.trace_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")
    self._configure_trace_tree_columns()


def _format_table_value_one_to_one(value: object, precision: int = 6) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, (int, float, np.integer, np.floating)):
        numeric = float(value)
        if np.isfinite(numeric):
            return f"{numeric:.{precision}g}"
        return ""
    return str(value)


def _coordinate_level_one_to_one_matches(
    self: ClustarApp,
    phase_row_indices: Iterable[int],
) -> dict[int, tuple[int, float]]:
    """Return a one-to-one coordinate match map for the requested phase records.

    The assignment is done on *unique phase coordinates*, rather than individual
    DAT rows. Consequently, multiple DAT files recorded at one physical phase-map
    coordinate inherit that coordinate's single property-row association. This is
    the appropriate one-to-one rule for a map with repeated DAT records at a
    coordinate, while still preventing two different phase coordinates from
    consuming the same property coordinate.
    """

    if self.data_df is None or self.performance_df is None or self.performance_df.empty:
        return {}

    valid_indices = sorted({
        int(index) for index in phase_row_indices if int(index) in self.data_df.index
    })
    if not valid_indices:
        return {}

    coordinate_groups: dict[tuple[float, float], list[int]] = {}
    for row_index in valid_indices:
        row = self.data_df.loc[row_index]
        key = (float(row["x"]), float(row["y"]))
        coordinate_groups.setdefault(key, []).append(row_index)
    phase_coordinates = np.asarray(list(coordinate_groups.keys()), dtype=float)
    property_coordinates = self.performance_df[["_x", "_y"]].to_numpy(dtype=float)
    if property_coordinates.size == 0:
        return {}

    delta = phase_coordinates[:, None, :] - property_coordinates[None, :, :]
    distances = np.sqrt(np.sum(delta**2, axis=2))
    tolerance = self._active_match_tolerance(strict=False)
    if tolerance is None:
        allowed = np.isfinite(distances)
        scale = max(float(np.nanmax(distances)) if distances.size else 1.0, 1.0)
    else:
        allowed = distances <= float(tolerance) + 1e-12
        scale = max(float(tolerance), 1e-12)

    if not np.any(allowed):
        return {}

    phase_count, property_count = distances.shape
    # Each phase coordinate gets a dedicated dummy column, allowing an unmatched
    # outcome. Valid edges always cost < dummy edges, so the assignment maximizes
    # accepted matches first, then minimizes their total distance.
    cost = np.full((phase_count, property_count + phase_count), 3.0, dtype=float)
    cost[:, property_count:] = 1.5
    scaled_distances = distances / scale
    cost[:, :property_count][allowed] = np.minimum(scaled_distances[allowed], 1.0)

    assigned_pairs: list[tuple[int, int]] = []
    try:
        from scipy.optimize import linear_sum_assignment

        assigned_phase, assigned_property = linear_sum_assignment(cost)
        assigned_pairs = [
            (int(phase_position), int(property_position))
            for phase_position, property_position in zip(assigned_phase, assigned_property)
            if property_position < property_count and allowed[phase_position, property_position]
        ]
    except Exception:
        # A dependency-free greedy fallback retains the one-to-one constraint.
        candidates: list[tuple[float, int, int]] = []
        for phase_position in range(phase_count):
            for property_position in np.flatnonzero(allowed[phase_position]):
                candidates.append((
                    float(distances[phase_position, property_position]),
                    int(phase_position),
                    int(property_position),
                ))
        used_phase: set[int] = set()
        used_property: set[int] = set()
        for distance, phase_position, property_position in sorted(candidates):
            if phase_position in used_phase or property_position in used_property:
                continue
            used_phase.add(phase_position)
            used_property.add(property_position)
            assigned_pairs.append((phase_position, property_position))

    mapping: dict[int, tuple[int, float]] = {}
    coordinate_keys = list(coordinate_groups.keys())
    for phase_position, property_position in assigned_pairs:
        key = coordinate_keys[phase_position]
        distance = float(distances[phase_position, property_position])
        for phase_row_index in coordinate_groups[key]:
            mapping[int(phase_row_index)] = (int(property_position), distance)
    return mapping


def _property_record_from_match(
    self: ClustarApp,
    phase_row_index: int,
    match: tuple[int, float] | None,
) -> dict[str, object]:
    record: dict[str, object] = {}
    if match is None or self.performance_df is None:
        record["property_match_status"] = "No tolerance-accepted one-to-one property coordinate"
        record["nearest_coordinate_distance"] = np.nan
        record["maximum_match_distance"] = self._active_match_tolerance(strict=False)
        return record

    property_position, distance = match
    property_row = self.performance_df.iloc[int(property_position)]
    record.update(
        {
            "property_match_status": "Accepted one-to-one coordinate match",
            "nearest_property_excel_row": property_row["_source_excel_row"],
            "nearest_property_x": property_row["_x"],
            "nearest_property_y": property_row["_y"],
            "nearest_coordinate_distance": float(distance),
            "maximum_match_distance": self._active_match_tolerance(strict=False),
        }
    )
    for column in self.performance_raw_columns:
        record[f"property__{column}"] = property_row[column]
    return record


def _nearest_performance_match_one_to_one(
    self: ClustarApp, phase_row_index: int
) -> tuple[int, float] | None:
    """Return the cached coordinate-level one-to-one match where applicable."""

    phase_row_index = int(phase_row_index)
    if phase_row_index in getattr(self, "phase_to_property_matches", {}):
        return self.phase_to_property_matches[phase_row_index]
    # Selected but unmatched phase coordinates must stay unmatched; do not fall
    # back to an already assigned property point.
    if phase_row_index in self.selected_rows:
        return None
    return _coordinate_level_one_to_one_matches(self, [phase_row_index]).get(phase_row_index)


def _refresh_property_average_table_one_to_one(self: ClustarApp) -> None:
    tree = getattr(self, "property_average_tree", None)
    info_var = getattr(self, "property_average_info_var", None)
    if tree is None or info_var is None:
        return
    for item in tree.get_children():
        tree.delete(item)

    if self.performance_df is None or not self.performance_metric_columns:
        info_var.set("Import a property workbook to calculate selected-property averages.")
        return

    positions = sorted({int(position) for position, _ in self.phase_to_property_matches.values()})
    selected_count = len(self.selected_rows)
    if not positions:
        if selected_count:
            info_var.set(
                f"0 of {selected_count} selected phase coordinate(s) have a tolerance-accepted one-to-one property match."
            )
        else:
            info_var.set("Select phase-map points to calculate property averages.")
        return

    info_var.set(
        f"{len(positions)} one-to-one property coordinate(s) linked to "
        f"{selected_count} selected phase DAT record(s)."
    )
    for column in self.performance_metric_columns:
        values = pd.to_numeric(self.performance_df.iloc[positions][column], errors="coerce")
        finite = values[np.isfinite(values.to_numpy(dtype=float, na_value=np.nan))]
        mean_value = float(finite.mean()) if len(finite) else np.nan
        tree.insert(
            "",
            "end",
            values=(column, int(len(finite)), _format_table_value_one_to_one(mean_value)),
        )


def _refresh_project_summary_one_to_one(self: ClustarApp) -> None:
    # Retain the existing overall point/cluster/DAT counters but make the match
    # counter explicit as accepted-coordinate matches / selected phase records.
    if self.project_loaded and self.data_df is not None:
        self.points_var.set(str(len(self.data_df)))
        self.clusters_var.set(str(len(self.sorted_clusters())))
        self.dat_count_var.set(str(sum(len(paths) for paths in self.dat_index.values())))
        self.selection_var.set(str(len(self.selected_rows)))
    else:
        self.points_var.set("-")
        self.clusters_var.set("-")
        self.dat_count_var.set("-")
        self.selection_var.set("0")
    if self.selected_rows:
        self.nearest_match_var.set(f"{len(self.phase_to_property_matches)}/{len(self.selected_rows)}")
    else:
        self.nearest_match_var.set("0")
    self._refresh_lattice_scope_hint()


def _sync_performance_selection_one_to_one(self: ClustarApp, redraw: bool = True) -> None:
    """Synchronize phase selection with unique property coordinates and averages."""

    if self.performance_df is None:
        self.phase_to_property_matches = {}
        self.selected_performance_rows.clear()
        self.nearest_match_var.set("0")
        self._refresh_property_average_table()
        return

    mapping = _coordinate_level_one_to_one_matches(self, self.selected_rows)
    matched_positions = {int(position) for position, _ in mapping.values()}
    selection_changed = (
        mapping != self.phase_to_property_matches
        or matched_positions != self.selected_performance_rows
    )
    self.phase_to_property_matches = mapping
    self.selected_performance_rows = matched_positions
    if self.selected_rows:
        self.nearest_match_var.set(f"{len(mapping)}/{len(self.selected_rows)}")
    else:
        self.nearest_match_var.set("0")
    self._refresh_property_average_table()

    # The XRD trace table is a display snapshot. Recompute its own coordinate
    # assignment when a property workbook/tolerance changes so values remain valid.
    if self.current_xrd_traces:
        trace_indices = [int(trace[0]) for trace in self.current_xrd_traces]
        self.trace_property_matches = _coordinate_level_one_to_one_matches(self, trace_indices)
        self._refresh_trace_table()

    if redraw or selection_changed:
        self._redraw_property_map(preserve_view=True)


def _configure_trace_tree_columns_one_to_one(self: ClustarApp) -> None:
    tree = getattr(self, "trace_tree", None)
    if tree is None:
        return

    base_columns = getattr(
        self,
        "_trace_tree_base_columns",
        ("line", "file", "cluster", "phase_coordinate", "property_coordinate", "property_row", "distance", "status"),
    )
    property_columns = [
        (f"property_{position}", column)
        for position, column in enumerate(self.performance_metric_columns)
    ]
    results = list(getattr(self, "trace_lattice_results_by_row", {}).values())
    fwhm_count = max((len(result.get("peaks", [])) for result in results), default=0)
    fwhm_columns = [f"fwhm_p{index}" for index in range(1, fwhm_count + 1)]
    lattice_columns = ("lattice_a", "lattice_c", "mean_fwhm", *fwhm_columns)
    columns = (
        "line", "file", "cluster", "phase_coordinate", "property_coordinate",
        "property_row", "distance", *[item[0] for item in property_columns],
        *lattice_columns, "status",
    )
    tree.configure(columns=columns)
    self._trace_tree_property_columns = property_columns
    self._trace_tree_fwhm_columns = fwhm_columns

    column_specifications: dict[str, tuple[str, int, int, str, bool]] = {
        "line": ("Line", 60, 55, "center", False),
        "file": ("DAT file", 180, 135, "w", True),
        "cluster": ("Cluster", 72, 60, "center", False),
        "phase_coordinate": ("DAT coordinate", 145, 125, "center", True),
        "property_coordinate": ("Property coordinate", 155, 135, "center", True),
        "property_row": ("Property row", 90, 80, "center", False),
        "distance": ("Match distance", 105, 95, "e", False),
        "lattice_a": ("a (Angstrom)", 96, 88, "e", False),
        "lattice_c": ("c (Angstrom)", 96, 88, "e", False),
        "mean_fwhm": ("Mean FWHM", 106, 94, "e", False),
        "status": ("Status", 205, 160, "w", True),
    }
    for column_id, title, width, minimum, anchor, stretch in [
        (column_id, *column_specifications[column_id]) for column_id in column_specifications if column_id in columns
    ]:
        tree.heading(column_id, text=title)
        tree.column(column_id, width=width, minwidth=minimum, anchor=anchor, stretch=stretch)

    for column_id, label in property_columns:
        tree.heading(column_id, text=label)
        tree.column(column_id, width=112, minwidth=92, anchor="e", stretch=False)
    for position, column_id in enumerate(fwhm_columns, start=1):
        tree.heading(column_id, text=f"FWHM P{position}")
        tree.column(column_id, width=98, minwidth=86, anchor="e", stretch=False)


def _clear_trace_table_one_to_one(self: ClustarApp) -> None:
    tree = getattr(self, "trace_tree", None)
    if tree is not None:
        for item in tree.get_children():
            tree.delete(item)
    self.trace_property_matches = {}
    self.trace_lattice_results_by_row = {}
    self._trace_skipped_records = []
    self._trace_color_by_row = {}
    self._configure_trace_tree_columns()


def _refresh_trace_table_one_to_one(self: ClustarApp) -> None:
    tree = getattr(self, "trace_tree", None)
    if tree is None:
        return
    self._configure_trace_tree_columns()
    for item in tree.get_children():
        tree.delete(item)

    for trace_number, trace in enumerate(self.current_xrd_traces, start=1):
        row_index, row, dat_path, _x_axis, _intensity = trace
        match = self.trace_property_matches.get(int(row_index))
        property_coordinate = ""
        property_row_number = ""
        distance = ""
        property_values: list[str] = [""] * len(self._trace_tree_property_columns)
        if match is not None and self.performance_df is not None:
            property_position, match_distance = match
            property_row = self.performance_df.iloc[int(property_position)]
            property_coordinate = format_coordinate(property_row["_x"], property_row["_y"])
            property_row_number = _format_table_value_one_to_one(property_row["_source_excel_row"])
            distance = _format_table_value_one_to_one(match_distance)
            property_values = [
                _format_table_value_one_to_one(property_row[column])
                for _, column in self._trace_tree_property_columns
            ]

        lattice_result = self.trace_lattice_results_by_row.get(int(row_index))
        a_value = c_value = mean_fwhm = ""
        fwhm_values: list[str] = [""] * len(self._trace_tree_fwhm_columns)
        status = "Plotted"
        if lattice_result is not None:
            lattice = lattice_result.get("lattice", {})
            parameters = lattice.get("parameters", {}) if isinstance(lattice, dict) else {}
            a_value = _format_table_value_one_to_one(parameters.get("a (Å)", np.nan))
            c_value = _format_table_value_one_to_one(parameters.get("c (Å)", np.nan))
            peaks = list(lattice_result.get("peaks", []))
            if peaks:
                mean_fwhm = _format_table_value_one_to_one(
                    float(np.mean([float(peak["fwhm_x_axis"]) for peak in peaks]))
                )
                for position, peak in enumerate(peaks[: len(fwhm_values)]):
                    fwhm_values[position] = _format_table_value_one_to_one(peak["fwhm_x_axis"])
            status = "Plotted; lattice fitted"

        values = (
            "━━━━",
            dat_path.name,
            f"C{row['cluster']}",
            format_coordinate(row["x"], row["y"]),
            property_coordinate,
            property_row_number,
            distance,
            *property_values,
            a_value,
            c_value,
            mean_fwhm,
            *fwhm_values,
            status,
        )
        tag_name = f"trace_{trace_number}"
        colour = self._trace_color_by_row.get(int(row_index), (0.2, 0.2, 0.2, 1.0))
        tree.tag_configure(tag_name, foreground=to_hex(colour))
        tree.insert("", "end", values=values, tags=(tag_name,))

    for skipped_number, (filename, reason) in enumerate(self._trace_skipped_records, start=1):
        values = [""] * len(tree["columns"])
        columns = list(tree["columns"])
        values[columns.index("file")] = filename
        values[columns.index("status")] = f"Skipped: {reason}"
        tag_name = f"skipped_{skipped_number}"
        tree.tag_configure(tag_name, foreground=DANGER_COLOR)
        tree.insert("", "end", values=values, tags=(tag_name,))


def _render_xrd_traces_one_to_one(
    self: ClustarApp,
    traces: list[tuple[int, pd.Series, Path, np.ndarray, np.ndarray]],
    selected_count: int,
    title: str,
    skipped: list[tuple[str, str]] | None = None,
) -> None:
    """Render spectra and populate a property/lattice-aware trace table."""

    self.current_xrd_traces = list(traces)
    self._reset_lattice_analysis(clear_trace=False, redraw=False)
    self._clear_trace_table()
    self.trace_property_matches = _coordinate_level_one_to_one_matches(
        self, [int(trace[0]) for trace in traces]
    )
    self._trace_skipped_records = list(skipped or [])

    self.xrd_fig.clear()
    self.xrd_ax = self.xrd_fig.add_subplot(111)
    self.xrd_ax.set_facecolor(PLOT_BACKGROUND)

    traces_per_cluster: dict[str, int] = defaultdict(int)
    for _, row, _, _, _ in traces:
        traces_per_cluster[str(row["cluster"])] += 1
    trace_rank_within_cluster: dict[str, int] = defaultdict(int)
    self._trace_color_by_row = {}

    for trace_number, (row_index, row, _dat_path, x_axis, intensity) in enumerate(traces, start=1):
        cluster_label = str(row["cluster"])
        shade_rank = trace_rank_within_cluster[cluster_label]
        trace_rank_within_cluster[cluster_label] += 1
        color = self._color_for_overlay_trace(
            cluster_label,
            shade_rank,
            traces_per_cluster[cluster_label],
        )
        self._trace_color_by_row[int(row_index)] = color
        self.xrd_ax.plot(
            x_axis,
            intensity,
            color=color,
            linewidth=XRD_LINEWIDTH,
            alpha=XRD_ALPHA,
        )

    self.xrd_ax.set_xlabel(self._xrd_axis_plot_label(), fontsize=10.5, color=TEXT_COLOR)
    self.xrd_ax.set_ylabel("Intensity (a.u.)", fontsize=10.5, color=TEXT_COLOR)
    self.xrd_ax.set_title(
        f"{title} ({len(traces)} of {selected_count} selected phase point(s))",
        fontsize=11.2,
        color=TEXT_COLOR,
        pad=9,
    )
    self.xrd_ax.tick_params(colors=TEXT_COLOR, labelsize=9)
    self.xrd_ax.grid(alpha=0.19, color="#9BAFC2")
    self.xrd_fig.subplots_adjust(left=0.08, right=0.985, top=0.89, bottom=0.14)
    self.xrd_canvas.draw_idle()

    if skipped:
        self.trace_summary_var.set(f"{len(traces)} plotted; {len(skipped)} skipped")
    else:
        self.trace_summary_var.set(
            f"{len(traces)} pattern(s) shown; phase-property matches are coordinate-level one-to-one"
        )
    self._refresh_trace_table()
    self._update_lattice_trace_choices()
    self._refresh_lattice_annotations()


def _sync_trace_lattice_results_one_to_one(self: ClustarApp) -> None:
    """Append active/batch lattice values to the corresponding displayed trace rows."""

    result_map: dict[int, dict[str, object]] = {}
    for result in self.lattice_batch_results:
        if result is not None:
            result_map[int(result["data_row_index"])] = result
    if self.lattice_last_result is not None:
        result_map[int(self.lattice_last_result["data_row_index"])] = self.lattice_last_result
    self.trace_lattice_results_by_row = result_map
    self._refresh_trace_table()


def _fit_peaks_and_calculate_lattice_one_to_one(self: ClustarApp) -> None:
    _BASE_FIT_PEAKS_AND_CALCULATE_LATTICE(self)
    if self._lattice_batch_job is None:
        self._sync_trace_lattice_results()


def _finish_lattice_batch_one_to_one(self: ClustarApp, cancelled: bool) -> None:
    _BASE_FINISH_LATTICE_BATCH(self, cancelled)
    self._sync_trace_lattice_results()


def _clear_lattice_peak_ranges_one_to_one(self: ClustarApp) -> None:
    _BASE_CLEAR_LATTICE_PEAK_RANGES(self)
    self.trace_lattice_results_by_row = {}
    self._refresh_trace_table()


def _reset_lattice_analysis_one_to_one(self: ClustarApp, clear_trace: bool, redraw: bool = True) -> None:
    _BASE_RESET_LATTICE_ANALYSIS(self, clear_trace=clear_trace, redraw=redraw)
    self.trace_lattice_results_by_row = {}
    # During early UI construction the trace tree may not exist yet.
    self._refresh_trace_table()


def _clear_selection_one_to_one(self: ClustarApp) -> None:
    if not self.selected_rows and not self.selected_performance_rows and not self.phase_to_property_matches:
        return
    self.selected_rows.clear()
    self.selected_performance_rows.clear()
    self.phase_to_property_matches = {}
    self._draw_or_refresh_phase_selection()
    self._redraw_property_map(preserve_view=True)
    self._refresh_property_average_table()
    self._refresh_project_summary()
    self._refresh_lattice_scope_hint()
    self._set_status("Cleared the phase and linked one-to-one property selections.")


def _select_performance_workbook_one_to_one(self: ClustarApp) -> None:
    _BASE_SELECT_PERFORMANCE_WORKBOOK(self)
    if self.performance_df is None:
        self.phase_to_property_matches = {}
        self.selected_performance_rows.clear()
        self._refresh_property_average_table()
        if self.current_xrd_traces:
            self.trace_property_matches = {}
            self._refresh_trace_table()


def _property_export_record_for_phase_row_one_to_one(
    self: ClustarApp,
    phase_row_index: int,
) -> dict[str, object]:
    phase_row_index = int(phase_row_index)
    if phase_row_index in self.selected_rows:
        match = self.phase_to_property_matches.get(phase_row_index)
    else:
        match = _coordinate_level_one_to_one_matches(self, [phase_row_index]).get(phase_row_index)
    return _property_record_from_match(self, phase_row_index, match)


def _export_selected_matches_one_to_one(self: ClustarApp) -> None:
    if not self.project_loaded or self.data_df is None:
        self._show_message("No phase project loaded", "Load a phase workbook first.", "warning")
        return
    if self.performance_df is None:
        self._show_message(
            "No property workbook loaded",
            "Import the correlated property Excel workbook before exporting matches.",
            "warning",
        )
        return
    if not self.selected_rows:
        self._show_message("No selected phase points", "Select one or more phase-map points first.", "warning")
        return

    matches = _coordinate_level_one_to_one_matches(self, self.selected_rows)
    records: list[dict[str, object]] = []
    for phase_row_index in sorted(self.selected_rows):
        phase = self.data_df.loc[phase_row_index]
        record: dict[str, object] = {
            "phase_dat_filename": phase["dat_filename"],
            "phase_x": phase["x"],
            "phase_y": phase["y"],
            "phase_cluster": phase["cluster"],
            "phase_excel_row": phase["_excel_row"],
        }
        record.update(_property_record_from_match(self, phase_row_index, matches.get(phase_row_index)))
        records.append(record)

    default_dir = (
        self.save_excel_file.parent
        if self.save_excel_file is not None
        else self.performance_excel_file.parent if self.performance_excel_file else Path.cwd()
    )
    filename = filedialog.asksaveasfilename(
        parent=self.root,
        title="Export selected one-to-one phase-to-property matches",
        initialdir=str(default_dir),
        initialfile="phase_property_one_to_one_matches.xlsx",
        defaultextension=".xlsx",
        filetypes=[("Excel workbook", "*.xlsx")],
    )
    if not filename:
        return

    average_records: list[dict[str, object]] = []
    matched_positions = sorted({int(position) for position, _ in matches.values()})
    for column in self.performance_metric_columns:
        values = pd.to_numeric(self.performance_df.iloc[matched_positions][column], errors="coerce") if matched_positions else pd.Series(dtype=float)
        average_records.append(
            {
                "property": column,
                "matched_coordinate_count": int(values.notna().sum()),
                "mean": float(values.mean()) if values.notna().any() else np.nan,
            }
        )
    try:
        output_path = Path(filename)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            pd.DataFrame(records).to_excel(writer, sheet_name="One_to_one_matches", index=False)
            pd.DataFrame(average_records).to_excel(writer, sheet_name="Selected_property_averages", index=False)
            pd.DataFrame(
                {
                    "Item": [
                        "Matching rule",
                        "Match tolerance",
                        "Selected phase DAT records",
                        "Matched property coordinates",
                    ],
                    "Value": [
                        "Global minimum-distance one-to-one assignment between unique phase coordinates and property rows. DAT duplicates at one phase coordinate share that coordinate match.",
                        self._active_match_tolerance(strict=False),
                        len(self.selected_rows),
                        len(matched_positions),
                    ],
                }
            ).to_excel(writer, sheet_name="Metadata", index=False)
        _style_excel_export_one_to_one(output_path)
    except Exception as error:
        self._show_message("Match export failed", str(error), "error")
        return
    self._set_status(f"Exported {len(records)} selected one-to-one phase/property record(s) to {output_path.name}.")
    self._show_message("Match export completed", f"Saved selected matches to:\n{output_path}", "info")


def _style_excel_export_one_to_one(output_path: Path) -> None:
    workbook = load_workbook(output_path)
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="626262")
        for column_cells in sheet.columns:
            values = [len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells]
            sheet.column_dimensions[column_cells[0].column_letter].width = min(max(max(values) + 2, 12), 52)
    workbook.save(output_path)


def _export_lattice_result_one_to_one(self: ClustarApp) -> None:
    if self.lattice_last_result is None and not self.lattice_batch_results:
        self._show_message(
            "No lattice result available",
            "Fit at least one selected peak range before exporting.",
            "warning",
        )
        return

    is_batch = bool(self.lattice_batch_results)
    results = self.lattice_batch_results if is_batch else [self.lattice_last_result]
    results = [result for result in results if result is not None]
    if not results:
        self._show_message("No lattice result available", "No successful DAT fit is available for export.", "warning")
        return

    default_dir = self.save_excel_file.parent if self.save_excel_file is not None else Path.cwd()
    default_name = (
        "lattice_batch_selected_phase_points_one_to_one.xlsx"
        if is_batch
        else f"lattice_{Path(str(results[0]['dat_path'])).stem}_one_to_one.xlsx"
    )
    filename = filedialog.asksaveasfilename(
        parent=self.root,
        title="Export lattice calculation with one-to-one property context",
        initialdir=str(default_dir),
        initialfile=default_name,
        defaultextension=".xlsx",
        filetypes=[("Excel workbook", "*.xlsx")],
    )
    if not filename:
        return

    result_indices = [int(result["data_row_index"]) for result in results]
    result_matches = _coordinate_level_one_to_one_matches(self, result_indices)
    summary_records: list[dict[str, object]] = []
    peak_records: list[dict[str, object]] = []
    context_records: list[dict[str, object]] = []

    for result in results:
        phase_row_index = int(result["data_row_index"])
        summary = self._lattice_summary_record(result)
        context: dict[str, object] = {}
        if self.lattice_export_phase_var.get():
            context.update(self._phase_export_record_for_trace(result["trace_row"]))
        if self.lattice_export_property_var.get():
            context.update(
                _property_record_from_match(self, phase_row_index, result_matches.get(phase_row_index))
            )
        # Each exported lattice row intentionally contains the phase record,
        # the one-to-one property record, and the lattice summary together.
        summary.update(context)
        peaks = list(result.get("peaks", []))
        for peak in peaks:
            peak_number = int(peak.get("peak_number", 0))
            summary[f"peak_{peak_number}_hkl"] = peak.get("hkl", "")
            summary[f"peak_{peak_number}_position_{peak.get('fwhm_unit', self._xrd_axis_range_suffix())}"] = peak.get("centre_x_axis", np.nan)
            summary[f"peak_{peak_number}_fwhm_{peak.get('fwhm_unit', self._xrd_axis_range_suffix())}"] = peak.get("fwhm_x_axis", np.nan)
        summary_records.append(summary)
        context_records.append({"dat_filename": summary["dat_filename"], **context})

        for peak_record in self._lattice_peak_export_records(result):
            peak_record.update(context)
            peak_records.append(peak_record)

    matched_positions = sorted({int(position) for position, _ in result_matches.values()})
    average_records: list[dict[str, object]] = []
    if self.performance_df is not None:
        for column in self.performance_metric_columns:
            values = pd.to_numeric(self.performance_df.iloc[matched_positions][column], errors="coerce") if matched_positions else pd.Series(dtype=float)
            average_records.append(
                {
                    "property": column,
                    "matched_coordinate_count": int(values.notna().sum()),
                    "mean": float(values.mean()) if values.notna().any() else np.nan,
                }
            )

    metadata = pd.DataFrame(
        {
            "Item": [
                "Analysis scope",
                "Successful DAT calculations",
                "Failed/skipped DAT calculations",
                "Crystal structure",
                "DAT X-axis unit",
                "DAT X-axis conversion",
                "X-ray wavelength (Angstrom)",
                "Peak background method",
                "Peak profile method",
                "Peak width export",
                "Phase-to-property matching rule",
                "Maximum accepted matching distance",
                "Phase workbook",
                "Property workbook",
            ],
            "Value": [
                self.lattice_batch_scope or "Active displayed trace",
                len(results),
                len(self.lattice_batch_failures) if is_batch else 0,
                self.lattice_structure_var.get(),
                self._xrd_axis_short_label(),
                self._xrd_axis_conversion_note(),
                self.lattice_wavelength_var.get() if self._lattice_axis_requires_wavelength() else "Not used for reciprocal-space input axes",
                "Straight line through robust median intensities at the selected left and right range edges.",
                "Pseudo-Voigt fit after endpoint linear-background subtraction.",
                "Peak_fits includes one FWHM value per fitted reflection, expressed in the selected DAT x-axis unit.",
                "Global minimum-distance one-to-one assignment between unique phase coordinates and property rows. DAT duplicates at one phase coordinate share that coordinate match.",
                self._active_match_tolerance(strict=False),
                str(self.input_excel_file) if self.input_excel_file else "",
                str(self.performance_excel_file) if self.performance_excel_file else "",
            ],
        }
    )

    try:
        output_path = Path(filename)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            pd.DataFrame(summary_records).to_excel(writer, sheet_name="Lattice_summary", index=False)
            pd.DataFrame(peak_records).to_excel(writer, sheet_name="Peak_fits", index=False)
            pd.DataFrame(context_records).to_excel(writer, sheet_name="Phase_property_context", index=False)
            if average_records:
                pd.DataFrame(average_records).to_excel(writer, sheet_name="Selected_property_averages", index=False)
            if is_batch and self.lattice_batch_failures:
                pd.DataFrame(self.lattice_batch_failures).to_excel(writer, sheet_name="Batch_failures", index=False)
            metadata.to_excel(writer, sheet_name="Metadata", index=False)
        _style_excel_export_one_to_one(output_path)
    except Exception as error:
        self._show_message("Lattice export failed", str(error), "error")
        return

    self._set_status(f"Exported {len(results)} lattice calculation result(s) with property/FWHM context to {output_path.name}.")
    self._show_message("Lattice export completed", f"Saved lattice calculation to:\n{output_path}", "info")


def _d_spacing_from_x_axis_one_to_one(
    self: ClustarApp, position: float, wavelength: float | None
) -> float:
    """Convert a fitted position using one of the five explicit axis conventions."""

    x_value = float(position)
    if not np.isfinite(x_value) or x_value <= 0:
        raise ValueError("The fitted peak position must be a finite positive x-axis value.")
    axis_kind = str(self._xrd_axis_spec()["kind"])
    if axis_kind == "two_theta":
        if wavelength is None or not np.isfinite(wavelength) or wavelength <= 0:
            raise ValueError("A positive X-ray wavelength is required when the DAT x-axis is 2theta.")
        theta_radians = np.deg2rad(x_value / 2.0)
        sine_theta = float(np.sin(theta_radians))
        if sine_theta <= 0:
            raise ValueError("The fitted 2theta value is physically invalid for Bragg-law conversion.")
        return float(wavelength / (2.0 * sine_theta))
    if axis_kind == "two_pi_over_d_angstrom":
        return float(2.0 * np.pi / x_value)
    if axis_kind == "two_pi_over_d_nm":
        return float(20.0 * np.pi / x_value)
    if axis_kind == "one_over_d_angstrom":
        return float(1.0 / x_value)
    if axis_kind == "one_over_d_nm":
        return float(10.0 / x_value)
    raise ValueError(f"Unsupported DAT x-axis convention: {self.xrd_axis_unit_var.get()}")


def _update_lattice_axis_controls_one_to_one(self: ClustarApp) -> None:
    requires_wavelength = self._lattice_axis_requires_wavelength()
    if hasattr(self, "lattice_wavelength_label"):
        if requires_wavelength:
            self.lattice_wavelength_label.configure(text="X-ray wavelength (Angstrom)")
        else:
            self.lattice_wavelength_label.configure(text="X-ray wavelength (Angstrom; not used here)")
    if hasattr(self, "lattice_wavelength_entry"):
        self.lattice_wavelength_entry.configure(state="normal" if requires_wavelength else "disabled")
    if hasattr(self, "lattice_axis_note_var"):
        self.lattice_axis_note_var.set(self._xrd_axis_conversion_note())
    self._update_lattice_result_tree_headers()


# Apply the enhancements before the application object is constructed.
ClustarApp.__init__ = _enhanced_init
ClustarApp._build_property_map_panel = _build_property_map_panel_one_to_one
ClustarApp._build_xrd_panel = _build_xrd_panel_one_to_one
ClustarApp._configure_trace_tree_columns = _configure_trace_tree_columns_one_to_one
ClustarApp._clear_trace_table = _clear_trace_table_one_to_one
ClustarApp._refresh_trace_table = _refresh_trace_table_one_to_one
ClustarApp._render_xrd_traces = _render_xrd_traces_one_to_one
ClustarApp._nearest_performance_match = _nearest_performance_match_one_to_one
ClustarApp._sync_performance_selection = _sync_performance_selection_one_to_one
ClustarApp._refresh_property_average_table = _refresh_property_average_table_one_to_one
ClustarApp._refresh_project_summary = _refresh_project_summary_one_to_one
ClustarApp._clear_selection = _clear_selection_one_to_one
ClustarApp._property_export_record_for_phase_row = _property_export_record_for_phase_row_one_to_one
ClustarApp._export_selected_matches = _export_selected_matches_one_to_one
ClustarApp._export_lattice_result = _export_lattice_result_one_to_one
ClustarApp._fit_peaks_and_calculate_lattice = _fit_peaks_and_calculate_lattice_one_to_one
ClustarApp._finish_lattice_batch = _finish_lattice_batch_one_to_one
ClustarApp._clear_lattice_peak_ranges = _clear_lattice_peak_ranges_one_to_one
ClustarApp._reset_lattice_analysis = _reset_lattice_analysis_one_to_one
ClustarApp._select_performance_workbook = _select_performance_workbook_one_to_one
ClustarApp._d_spacing_from_x_axis = _d_spacing_from_x_axis_one_to_one
ClustarApp._update_lattice_axis_controls = _update_lattice_axis_controls_one_to_one


# =========================================================
# Direct property-map selection and integrated lattice-table update
# =========================================================
#
# This final extension fixes three workflow issues:
#   1) measured property points can be selected directly on the property map;
#   2) lattice results are written into the phase-property table immediately,
#      including one FWHM column per fitted reflection;
#   3) the redundant lattice-result table is removed from the control panel.
#
# Phase-to-property assignment remains coordinate-level one-to-one. Direct
# property picks are an additional, explicit selection source for the averages
# panel; they do not modify the phase-to-property assignment itself.

_PREVIOUS_FINAL_INIT = ClustarApp.__init__
_PREVIOUS_BUILD_PROPERTY_MAP_PANEL_FINAL = ClustarApp._build_property_map_panel
_PREVIOUS_BUILD_LATTICE_PANEL_FINAL = ClustarApp._build_lattice_panel
_PREVIOUS_PROCESS_NEXT_LATTICE_TICK_FINAL = ClustarApp._process_next_lattice_batch_tick
_PREVIOUS_SELECT_PERFORMANCE_WORKBOOK_FINAL = ClustarApp._select_performance_workbook


def _event_uses_control_final(event) -> bool:
    """Return True when Matplotlib reports a Ctrl-modified mouse event."""

    key = str(getattr(event, "key", "") or "").lower()
    return "control" in key or "ctrl" in key


def _final_init_property_direct_lattice_table(self: ClustarApp) -> None:
    # Keep phase-linked property coordinates separate from manually clicked
    # property coordinates. The visible overlay and averages use their union.
    self.phase_linked_property_rows: set[int] = set()
    self.manual_property_rows: set[int] = set()
    self._trace_tree_peak_columns: list[tuple[str, int, str, str]] = []
    _PREVIOUS_FINAL_INIT(self)
    self._refresh_property_average_table()


def _build_property_map_panel_property_direct(self: ClustarApp, parent: ttk.Frame) -> None:
    """Build the property view with direct point-selection support."""

    parent.grid_rowconfigure(1, weight=1)
    parent.grid_columnconfigure(0, weight=1)

    header = ttk.Frame(parent, style="Panel.TFrame")
    header.grid(row=0, column=0, sticky="ew", padx=3, pady=(0, 5))
    header.columnconfigure(0, weight=1)
    ttk.Label(header, text="Correlated property map", style="SectionTitle.TLabel").grid(
        row=0, column=0, sticky="w"
    )
    ttk.Label(header, text="Property", style="PanelMuted.TLabel").grid(
        row=0, column=1, sticky="e", padx=(8, 5)
    )
    self.property_combo = ttk.Combobox(
        header,
        textvariable=self.property_select_var,
        state="readonly",
        width=18,
    )
    self.property_combo.grid(row=0, column=2, sticky="e")
    self.property_combo.bind("<<ComboboxSelected>>", self._on_property_column_changed)
    self.property_interpolation_var = tk.BooleanVar(value=True)
    ttk.Checkbutton(
        header,
        text="Fill gaps",
        variable=self.property_interpolation_var,
        style="Panel.TCheckbutton",
        command=self._on_property_interpolation_changed,
    ).grid(row=0, column=3, sticky="e", padx=(8, 4))
    ttk.Button(header, text="Import Excel", command=self._select_performance_workbook).grid(
        row=0, column=4, sticky="e", padx=(5, 0)
    )

    content_pane = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
    content_pane.grid(row=1, column=0, sticky="nsew")

    figure_host = ttk.Frame(content_pane, style="Panel.TFrame")
    figure_host.grid_rowconfigure(0, weight=1)
    figure_host.grid_columnconfigure(0, weight=1)
    summary_host = ttk.Labelframe(content_pane, text=" Selected property averages ", padding=5)
    summary_host.grid_rowconfigure(1, weight=1)
    summary_host.grid_columnconfigure(0, weight=1)
    content_pane.add(figure_host, weight=3)
    content_pane.add(summary_host, weight=1)
    self.property_content_pane = content_pane

    self.property_average_info_var = tk.StringVar(
        master=self.root,
        value="Select phase-map or measured property points to calculate averages.",
    )
    ttk.Label(
        summary_host,
        textvariable=self.property_average_info_var,
        style="PanelMuted.TLabel",
        justify="left",
        wraplength=258,
    ).grid(row=0, column=0, sticky="ew", pady=(0, 5))

    average_tree_host = ttk.Frame(summary_host, style="Panel.TFrame")
    average_tree_host.grid(row=1, column=0, sticky="nsew")
    average_tree_host.grid_rowconfigure(0, weight=1)
    average_tree_host.grid_columnconfigure(0, weight=1)
    self.property_average_tree = ttk.Treeview(
        average_tree_host,
        columns=("property", "n", "mean"),
        show="headings",
        selectmode="none",
        height=11,
    )
    self.property_average_tree.heading("property", text="Property")
    self.property_average_tree.heading("n", text="n")
    self.property_average_tree.heading("mean", text="Mean")
    self.property_average_tree.column("property", width=155, minwidth=125, anchor="w")
    self.property_average_tree.column("n", width=42, minwidth=40, anchor="center", stretch=False)
    self.property_average_tree.column("mean", width=105, minwidth=85, anchor="e")
    self.property_average_tree.grid(row=0, column=0, sticky="nsew")
    average_y_scroll = ttk.Scrollbar(
        average_tree_host, orient="vertical", command=self.property_average_tree.yview
    )
    average_x_scroll = ttk.Scrollbar(
        average_tree_host, orient="horizontal", command=self.property_average_tree.xview
    )
    self.property_average_tree.configure(
        yscrollcommand=average_y_scroll.set,
        xscrollcommand=average_x_scroll.set,
    )
    average_y_scroll.grid(row=0, column=1, sticky="ns")
    average_x_scroll.grid(row=1, column=0, sticky="ew")

    self.property_fig = Figure(figsize=(7.2, 5.8), dpi=144, facecolor=PANEL_BACKGROUND)
    self.property_ax = self.property_fig.add_subplot(111)
    self.property_canvas = FigureCanvasTkAgg(self.property_fig, master=figure_host)
    self.property_canvas_widget = self.property_canvas.get_tk_widget()
    self.property_canvas_widget.grid(row=0, column=0, sticky="nsew")

    toolbar_host = ttk.Frame(figure_host, style="Panel.TFrame")
    toolbar_host.grid(row=1, column=0, sticky="ew", pady=(2, 0))
    self.property_toolbar = NavigationToolbar2Tk(
        self.property_canvas, toolbar_host, pack_toolbar=False
    )
    self.property_toolbar.update()
    self.property_toolbar.pack(fill="x")
    self._style_toolbar(self.property_toolbar)

    # Deliberately do not bind _on_non_phase_canvas_click here: a property-map
    # click must select a measured property point rather than clear phase data.
    self.property_canvas.mpl_connect("button_press_event", self._on_property_canvas_click)

    def _place_property_sash() -> None:
        try:
            width = int(content_pane.winfo_width())
            if width > 300:
                content_pane.sashpos(0, int(width * 0.72))
        except (tk.TclError, AttributeError):
            pass

    self.root.after(260, _place_property_sash)


def _build_lattice_panel_without_result_table(self: ClustarApp, parent: ttk.Labelframe) -> None:
    """Retain all lattice controls but remove the redundant per-trace result pane."""

    _PREVIOUS_BUILD_LATTICE_PANEL_FINAL(self, parent)
    tree = getattr(self, "lattice_result_tree", None)
    if tree is None:
        return
    try:
        result_frame = tree.master.master
        result_frame.destroy()
    except (tk.TclError, AttributeError):
        pass
    # Later fit routines still call lattice-result refresh helpers. They become
    # harmless no-ops because the authoritative results now live in trace_tree.
    self.lattice_result_tree = None


def _clear_hidden_lattice_result_tree(self: ClustarApp) -> None:
    return


def _refresh_hidden_lattice_result_tree(self: ClustarApp) -> None:
    return


def _update_hidden_lattice_result_tree_headers(self: ClustarApp) -> None:
    return


def _property_position_at_event(self: ClustarApp, event) -> int | None:
    """Return a measured property-row position only for a genuine point hit."""

    if self.performance_df is None or self.performance_df.empty:
        return None
    if event.inaxes is not self.property_ax or event.xdata is None or event.ydata is None:
        return None
    coordinates = self.performance_df[["_x", "_y"]].to_numpy(dtype=float)
    finite = np.isfinite(coordinates).all(axis=1)
    if not np.any(finite):
        return None
    valid_positions = np.flatnonzero(finite)
    display_coordinates = self.property_ax.transData.transform(coordinates[finite])
    mouse_xy = np.array([event.x, event.y], dtype=float)
    squared_distances = np.sum((display_coordinates - mouse_xy) ** 2, axis=1)
    nearest_local = int(np.argmin(squared_distances))
    # Points are drawn at 30 pt²; retain an intentionally conservative 11 px
    # click radius so background/interpolation clicks do not count as a point.
    if float(squared_distances[nearest_local]) > 11.0**2:
        return None
    return int(valid_positions[nearest_local])


def _on_property_canvas_click_final(self: ClustarApp, event) -> None:
    """Select measured property coordinates directly for the averages panel."""

    if event.button != MouseButton.LEFT:
        return
    toolbar_mode = str(getattr(getattr(self, "property_toolbar", None), "mode", "") or "")
    if toolbar_mode:
        return
    if self.performance_df is None:
        self._set_status("Import a property workbook before selecting property-map points.")
        return

    position = self._property_position_at_event(event)
    additive = _event_uses_control_final(event)
    if position is None:
        # A normal empty click clears only the manually clicked property points;
        # linked phase-to-property selections remain intact.
        if not additive and self.manual_property_rows:
            self.manual_property_rows.clear()
            self._sync_performance_selection(redraw=True)
            self._set_status("Cleared directly selected property-map points.")
        return

    updated = set(self.manual_property_rows)
    if additive:
        if position in updated:
            updated.remove(position)
        else:
            updated.add(position)
    else:
        updated = {position}
    self.manual_property_rows = updated
    self._sync_performance_selection(redraw=True)
    coordinate = self.performance_df.iloc[position]
    action = "added" if additive else "selected"
    self._set_status(
        f"Direct property point {action}: {format_coordinate(coordinate['_x'], coordinate['_y'])}. "
        "Use Ctrl + click to add/remove further property points."
    )


def _sync_performance_selection_property_direct(self: ClustarApp, redraw: bool = True) -> None:
    """Keep one-to-one phase links and direct property picks as separate sources."""

    if self.performance_df is None:
        self.phase_to_property_matches = {}
        self.phase_linked_property_rows = set()
        self.manual_property_rows = set()
        self.selected_performance_rows.clear()
        self.nearest_match_var.set("0")
        self._refresh_property_average_table()
        return

    mapping = _coordinate_level_one_to_one_matches(self, self.selected_rows)
    linked_positions = {int(position) for position, _ in mapping.values()}
    valid_manual = {
        int(position)
        for position in getattr(self, "manual_property_rows", set())
        if 0 <= int(position) < len(self.performance_df)
    }
    visible_positions = linked_positions | valid_manual
    selection_changed = (
        mapping != getattr(self, "phase_to_property_matches", {})
        or linked_positions != getattr(self, "phase_linked_property_rows", set())
        or visible_positions != self.selected_performance_rows
    )
    self.phase_to_property_matches = mapping
    self.phase_linked_property_rows = linked_positions
    self.manual_property_rows = valid_manual
    self.selected_performance_rows = visible_positions

    if self.selected_rows:
        self.nearest_match_var.set(f"{len(mapping)}/{len(self.selected_rows)}")
    elif valid_manual:
        self.nearest_match_var.set(f"{len(valid_manual)} direct")
    else:
        self.nearest_match_var.set("0")

    self._refresh_property_average_table()
    if self.current_xrd_traces:
        trace_indices = [int(trace[0]) for trace in self.current_xrd_traces]
        self.trace_property_matches = _coordinate_level_one_to_one_matches(self, trace_indices)
        self._refresh_trace_table()
    if redraw or selection_changed:
        self._redraw_property_map(preserve_view=True)


def _refresh_property_average_table_property_direct(self: ClustarApp) -> None:
    """Show averages for the visible union of phase-linked and direct selections."""

    tree = getattr(self, "property_average_tree", None)
    info_var = getattr(self, "property_average_info_var", None)
    if tree is None or info_var is None:
        return
    for item in tree.get_children():
        tree.delete(item)

    if self.performance_df is None or not self.performance_metric_columns:
        info_var.set("Import a property workbook with numeric performance columns to calculate averages.")
        return

    positions = sorted(int(position) for position in self.selected_performance_rows)
    linked = set(getattr(self, "phase_linked_property_rows", set()))
    manual = set(getattr(self, "manual_property_rows", set()))
    direct_only = manual - linked
    if not positions:
        info_var.set("Select phase-map points or click measured property points to calculate averages.")
        return

    info_parts: list[str] = []
    if linked:
        info_parts.append(f"{len(linked)} phase-linked")
    if direct_only:
        info_parts.append(f"{len(direct_only)} directly selected")
    if manual & linked:
        info_parts.append(f"{len(manual & linked)} overlapping direct pick(s)")
    source_text = " + ".join(info_parts) if info_parts else "selected"
    info_var.set(
        f"Averages from {len(positions)} unique property coordinate(s): {source_text}.\n"
        "Property-map click selects one point; Ctrl + click adds/removes points."
    )

    for column in self.performance_metric_columns:
        values = pd.to_numeric(self.performance_df.iloc[positions][column], errors="coerce")
        finite = values[np.isfinite(values.to_numpy(dtype=float, na_value=np.nan))]
        mean_value = float(finite.mean()) if len(finite) else np.nan
        tree.insert("", "end", values=(column, int(len(finite)), _format_table_value_one_to_one(mean_value)))


def _peak_column_metadata_from_results_final(self: ClustarApp) -> list[tuple[str, int, str, str]]:
    """Return stable FWHM columns keyed by the original peak number, not fit order."""

    metadata: dict[int, tuple[str, str]] = {}
    for result in getattr(self, "trace_lattice_results_by_row", {}).values():
        for peak in list(result.get("peaks", [])):
            try:
                number = int(peak.get("peak_number", 0))
            except (TypeError, ValueError):
                continue
            if number <= 0:
                continue
            label = str(peak.get("hkl", "")).strip()
            unit = str(peak.get("fwhm_unit", self._xrd_axis_range_suffix()))
            metadata.setdefault(number, (label, unit))
    return [(f"fwhm_p{number}", number, *metadata[number]) for number in sorted(metadata)]


def _configure_trace_tree_columns_property_direct(self: ClustarApp) -> None:
    """Configure phase/property columns plus mean lattice constants and per-peak FWHM."""

    tree = getattr(self, "trace_tree", None)
    if tree is None:
        return

    property_columns = [
        (f"property_{position}", column)
        for position, column in enumerate(self.performance_metric_columns)
    ]
    peak_columns = _peak_column_metadata_from_results_final(self)
    columns = (
        "line", "file", "cluster", "phase_coordinate", "property_coordinate",
        "property_row", "distance", *[item[0] for item in property_columns],
        "lattice_a", "lattice_c", *[item[0] for item in peak_columns], "status",
    )
    tree.configure(columns=columns)
    self._trace_tree_property_columns = property_columns
    self._trace_tree_peak_columns = peak_columns
    self._trace_tree_fwhm_columns = [item[0] for item in peak_columns]

    specifications: dict[str, tuple[str, int, int, str, bool]] = {
        "line": ("Line", 60, 55, "center", False),
        "file": ("DAT file", 180, 135, "w", True),
        "cluster": ("Cluster", 72, 60, "center", False),
        "phase_coordinate": ("DAT coordinate", 145, 125, "center", True),
        "property_coordinate": ("Property coordinate", 155, 135, "center", True),
        "property_row": ("Property row", 90, 80, "center", False),
        "distance": ("Match distance", 105, 95, "e", False),
        "lattice_a": ("a mean (Angstrom)", 118, 98, "e", False),
        "lattice_c": ("c mean (Angstrom)", 118, 98, "e", False),
        "status": ("Status", 210, 165, "w", True),
    }
    for column_id, (title, width, minimum, anchor, stretch) in specifications.items():
        if column_id in columns:
            tree.heading(column_id, text=title)
            tree.column(column_id, width=width, minwidth=minimum, anchor=anchor, stretch=stretch)

    for column_id, label in property_columns:
        tree.heading(column_id, text=label)
        tree.column(column_id, width=112, minwidth=92, anchor="e", stretch=False)
    for column_id, number, hkl, unit in peak_columns:
        hkl_suffix = f" ({hkl})" if hkl else ""
        tree.heading(column_id, text=f"FWHM P{number}{hkl_suffix} [{unit}]")
        tree.column(column_id, width=126, minwidth=100, anchor="e", stretch=False)


def _refresh_trace_table_property_direct(self: ClustarApp) -> None:
    """Refresh the single authoritative phase-property-lattice table."""

    tree = getattr(self, "trace_tree", None)
    if tree is None:
        return
    self._configure_trace_tree_columns()
    for item in tree.get_children():
        tree.delete(item)

    for trace_number, trace in enumerate(self.current_xrd_traces, start=1):
        row_index, row, dat_path, _x_axis, _intensity = trace
        match = self.trace_property_matches.get(int(row_index))
        property_coordinate = ""
        property_row_number = ""
        distance = ""
        property_values: list[str] = [""] * len(self._trace_tree_property_columns)
        if match is not None and self.performance_df is not None:
            property_position, match_distance = match
            property_row = self.performance_df.iloc[int(property_position)]
            property_coordinate = format_coordinate(property_row["_x"], property_row["_y"])
            property_row_number = _format_table_value_one_to_one(property_row["_source_excel_row"])
            distance = _format_table_value_one_to_one(match_distance)
            property_values = [
                _format_table_value_one_to_one(property_row[column])
                for _, column in self._trace_tree_property_columns
            ]

        lattice_result = self.trace_lattice_results_by_row.get(int(row_index))
        a_value = c_value = ""
        fwhm_by_peak: dict[int, str] = {}
        status = "Plotted"
        if lattice_result is not None:
            lattice = lattice_result.get("lattice", {})
            parameters = lattice.get("parameters", {}) if isinstance(lattice, dict) else {}
            a_value = _format_table_value_one_to_one(parameters.get("a (Å)", np.nan))
            c_value = _format_table_value_one_to_one(parameters.get("c (Å)", np.nan))
            peaks = list(lattice_result.get("peaks", []))
            for peak in peaks:
                try:
                    peak_number = int(peak.get("peak_number", 0))
                except (TypeError, ValueError):
                    continue
                if peak_number > 0:
                    fwhm_by_peak[peak_number] = _format_table_value_one_to_one(peak.get("fwhm_x_axis", np.nan))
            failed_count = len(lattice_result.get("failed_peaks", []))
            status = f"Lattice fitted: {len(peaks)} peak(s)"
            if failed_count:
                status += f"; {failed_count} skipped"

        fwhm_values = [
            fwhm_by_peak.get(peak_number, "")
            for _column_id, peak_number, _hkl, _unit in self._trace_tree_peak_columns
        ]
        values = (
            "━━━━",
            dat_path.name,
            f"C{row['cluster']}",
            format_coordinate(row["x"], row["y"]),
            property_coordinate,
            property_row_number,
            distance,
            *property_values,
            a_value,
            c_value,
            *fwhm_values,
            status,
        )
        tag_name = f"trace_{trace_number}"
        colour = self._trace_color_by_row.get(int(row_index), (0.2, 0.2, 0.2, 1.0))
        tree.tag_configure(tag_name, foreground=to_hex(colour))
        tree.insert("", "end", values=values, tags=(tag_name,))

    for skipped_number, (filename, reason) in enumerate(self._trace_skipped_records, start=1):
        values = [""] * len(tree["columns"])
        columns = list(tree["columns"])
        values[columns.index("file")] = filename
        values[columns.index("status")] = f"Skipped: {reason}"
        tag_name = f"skipped_{skipped_number}"
        tree.tag_configure(tag_name, foreground=DANGER_COLOR)
        tree.insert("", "end", values=values, tags=(tag_name,))


def _sync_trace_lattice_results_property_direct(self: ClustarApp) -> None:
    """Synchronize active, in-progress, and completed batch fits into trace_tree."""

    result_map: dict[int, dict[str, object]] = {}

    def _add_result(result: object) -> None:
        if not isinstance(result, dict):
            return
        try:
            row_index = int(result.get("data_row_index"))
        except (TypeError, ValueError):
            return
        result_map[row_index] = result

    for result in getattr(self, "lattice_batch_results", []):
        _add_result(result)
    job = getattr(self, "_lattice_batch_job", None)
    if isinstance(job, dict):
        for result in job.get("successes", []):
            _add_result(result)
    _add_result(getattr(self, "lattice_last_result", None))
    self.trace_lattice_results_by_row = result_map
    if getattr(self, "current_xrd_traces", None):
        self._refresh_trace_table()


def _process_next_lattice_batch_tick_property_direct(self: ClustarApp) -> None:
    """Refresh the table after every chunk, not only after a batch finishes."""

    _PREVIOUS_PROCESS_NEXT_LATTICE_TICK_FINAL(self)
    self._sync_trace_lattice_results()


def _clear_selection_property_direct(self: ClustarApp) -> None:
    self.manual_property_rows.clear()
    self.phase_linked_property_rows.clear()
    self.phase_to_property_matches = {}
    self.selected_rows.clear()
    self.selected_performance_rows.clear()
    self._draw_or_refresh_phase_selection()
    self._redraw_property_map(preserve_view=True)
    self._refresh_property_average_table()
    self._refresh_project_summary()
    self._refresh_lattice_scope_hint()
    self._set_status("Cleared phase, phase-linked property, and direct property selections.")


def _select_performance_workbook_property_direct(self: ClustarApp) -> None:
    # Row positions are workbook-specific. Clear all manual property picks before
    # loading another property workbook so stale positions cannot be reused.
    self.manual_property_rows.clear()
    self.phase_linked_property_rows.clear()
    _PREVIOUS_SELECT_PERFORMANCE_WORKBOOK_FINAL(self)
    self._sync_performance_selection(redraw=True)


# Apply the final workflow refinements before the application object is constructed.
ClustarApp.__init__ = _final_init_property_direct_lattice_table
ClustarApp._build_property_map_panel = _build_property_map_panel_property_direct
ClustarApp._build_lattice_panel = _build_lattice_panel_without_result_table
ClustarApp._on_property_canvas_click = _on_property_canvas_click_final
ClustarApp._sync_performance_selection = _sync_performance_selection_property_direct
ClustarApp._refresh_property_average_table = _refresh_property_average_table_property_direct
ClustarApp._configure_trace_tree_columns = _configure_trace_tree_columns_property_direct
ClustarApp._refresh_trace_table = _refresh_trace_table_property_direct
ClustarApp._sync_trace_lattice_results = _sync_trace_lattice_results_property_direct
ClustarApp._process_next_lattice_batch_tick = _process_next_lattice_batch_tick_property_direct
ClustarApp._clear_selection = _clear_selection_property_direct
ClustarApp._select_performance_workbook = _select_performance_workbook_property_direct
ClustarApp._clear_lattice_result_tree = _clear_hidden_lattice_result_tree
ClustarApp._refresh_lattice_result_tree = _refresh_hidden_lattice_result_tree
ClustarApp._update_lattice_result_tree_headers = _update_hidden_lattice_result_tree_headers



# =========================================================
# Phadora-A stable extensions: column mapping and detached views
# =========================================================
# This section intentionally contains no circular coordinate correction code.
# The application remains focused on phase-map / property-map / XRD / lattice workflows.

import base64
import io

_PREVIOUS_PHADORA_INIT = ClustarApp.__init__
_PREVIOUS_PHADORA_BUILD_SIDEBAR = ClustarApp._build_sidebar
_PREVIOUS_PHADORA_READ_PHASE_EXCEL = ClustarApp._read_phase_excel_table
_PREVIOUS_PHADORA_PREPARE_PHASE_DATA = ClustarApp._prepare_phase_plot_data
_PREVIOUS_PHADORA_WRITE_CLUSTERS = ClustarApp._write_clusters_to_excel


def _phadora_init(self: ClustarApp) -> None:
    self.phase_column_mapping: dict[str, str] = {}
    self.phase_column_excel_indices: dict[str, int] = {}
    self.property_coordinate_mapping: dict[str, str] = {}
    self._detached_windows: list[tk.Toplevel] = []
    _PREVIOUS_PHADORA_INIT(self)


def _normalised_column_text(value: object) -> str:
    return str(value).strip().lower().replace("_", " ").replace("-", " ")


def _best_column_choice(columns: list[str], keywords: tuple[str, ...], fallback_index: int) -> str:
    if not columns:
        return ""
    lowered = [_normalised_column_text(column) for column in columns]
    for keyword in keywords:
        keyword_lower = keyword.lower()
        for column, text_value in zip(columns, lowered):
            if keyword_lower in text_value:
                return column
    index = min(max(fallback_index, 0), len(columns) - 1)
    return columns[index]


def _show_column_mapping_dialog(
    self: ClustarApp,
    title: str,
    columns: list[str],
    fields: list[tuple[str, str, str]],
) -> dict[str, str] | None:
    """Modal combobox dialog used for phase and property coordinate columns.

    fields: [(internal_key, user_label, default_column), ...]
    """

    if not columns:
        self._show_message(title, "No columns were detected in the selected workbook.", "error")
        return None

    dialog = tk.Toplevel(self.root)
    dialog.title(title)
    dialog.transient(self.root)
    dialog.grab_set()
    dialog.configure(background=PANEL_BACKGROUND)
    dialog.resizable(False, False)

    container = ttk.Frame(dialog, style="Panel.TFrame", padding=14)
    container.grid(row=0, column=0, sticky="nsew")
    container.columnconfigure(1, weight=1)

    ttk.Label(
        container,
        text="Select which Excel columns should be used by Phadora-A.",
        style="SmallBold.TLabel",
    ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 4))

    variables: dict[str, tk.StringVar] = {}
    for row_number, (key, label, default_column) in enumerate(fields, start=1):
        ttk.Label(container, text=label, style="Panel.TLabel").grid(
            row=row_number, column=0, sticky="w", padx=(0, 10), pady=4
        )
        variable = tk.StringVar(master=dialog, value=default_column if default_column in columns else columns[0])
        variables[key] = variable
        combo = ttk.Combobox(
            container,
            textvariable=variable,
            values=columns,
            state="readonly",
            width=36,
        )
        combo.grid(row=row_number, column=1, sticky="ew", pady=4)

    result: dict[str, str] | None = None

    def on_ok() -> None:
        nonlocal result
        chosen = {key: variable.get() for key, variable in variables.items()}
        # X and Y must be different. DAT/cluster may technically be any column,
        # but duplicate semantic mappings are usually accidental, so warn for common mistakes.
        if "x" in chosen and "y" in chosen and chosen["x"] == chosen["y"]:
            messagebox.showerror("Invalid column mapping", "X and Y columns must be different.", parent=dialog)
            return
        if "dat" in chosen and not chosen["dat"]:
            messagebox.showerror("Invalid column mapping", "Choose a DAT filename column.", parent=dialog)
            return
        if "cluster" in chosen and not chosen["cluster"]:
            messagebox.showerror("Invalid column mapping", "Choose a cluster column.", parent=dialog)
            return
        result = chosen
        dialog.destroy()

    def on_cancel() -> None:
        nonlocal result
        result = None
        dialog.destroy()

    buttons = ttk.Frame(container, style="Panel.TFrame")
    buttons.grid(row=len(fields) + 1, column=0, columnspan=2, sticky="ew", pady=(12, 0))
    buttons.columnconfigure(0, weight=1)
    buttons.columnconfigure(1, weight=1)
    ttk.Button(buttons, text="OK", style="Accent.TButton", command=on_ok).grid(
        row=0, column=0, sticky="ew", padx=(0, 4)
    )
    ttk.Button(buttons, text="Cancel", command=on_cancel).grid(
        row=0, column=1, sticky="ew", padx=(4, 0)
    )

    dialog.bind("<Return>", lambda _event: on_ok())
    dialog.bind("<Escape>", lambda _event: on_cancel())
    self.root.update_idletasks()
    try:
        x = self.root.winfo_rootx() + max(60, int(self.root.winfo_width() * 0.25))
        y = self.root.winfo_rooty() + max(60, int(self.root.winfo_height() * 0.18))
        dialog.geometry(f"+{x}+{y}")
    except tk.TclError:
        pass
    dialog.wait_window()
    return result


def _read_phase_excel_table_phadora(self: ClustarApp) -> pd.DataFrame:
    if self.input_excel_file is None:
        raise RuntimeError("No active phase workbook is available.")
    header = 0 if EXCEL_HAS_HEADER else None
    dataframe = pd.read_excel(self.input_excel_file, sheet_name=SHEET_NAME, header=header)
    if dataframe.shape[1] < 4:
        raise ValueError(
            "The phase worksheet must contain at least four columns: DAT filename, X coordinate, Y coordinate, and cluster."
        )
    dataframe.columns = ensure_unique_column_names(dataframe.columns)
    columns = list(dataframe.columns)
    defaults = {
        "dat": _best_column_choice(columns, ("dat", "file", "filename", "pattern", "xrd"), 0),
        "x": _best_column_choice(columns, ("x coordinate", "x_coord", "x", "pos x"), 1),
        "y": _best_column_choice(columns, ("z coordinate", "y coordinate", "z_coord", "y_coord", "z", "y", "pos z", "pos y"), 2),
        "cluster": _best_column_choice(columns, ("cluster", "phase", "label", "class"), 3),
    }
    mapping = self._show_column_mapping_dialog(
        "Phase workbook column mapping",
        columns,
        [
            ("dat", "DAT filename column", defaults["dat"]),
            ("x", "Phase map X column", defaults["x"]),
            ("y", "Phase map Y/Z column", defaults["y"]),
            ("cluster", "Cluster / phase label column", defaults["cluster"]),
        ],
    )
    if mapping is None:
        raise RuntimeError("Phase workbook column mapping was cancelled.")
    self.phase_column_mapping = mapping
    self.phase_column_excel_indices = {key: columns.index(column) + 1 for key, column in mapping.items()}
    return dataframe


def _prepare_phase_plot_data_phadora(self: ClustarApp) -> pd.DataFrame:
    if self.excel_df is None:
        raise RuntimeError("Phase Excel data were not loaded.")
    mapping = getattr(self, "phase_column_mapping", {}) or {}
    required = ("dat", "x", "y", "cluster")
    if not all(key in mapping for key in required):
        raise RuntimeError("Phase workbook column mapping is incomplete.")

    first_data_row = 2 if EXCEL_HAS_HEADER else 1
    dataframe = pd.DataFrame(
        {
            "dat_filename": self.excel_df[mapping["dat"]],
            "x": self.excel_df[mapping["x"]],
            "y": self.excel_df[mapping["y"]],
            "cluster_raw": self.excel_df[mapping["cluster"]],
            "_excel_row": np.arange(first_data_row, first_data_row + len(self.excel_df), dtype=int),
        }
    )
    dataframe = dataframe.dropna(subset=["dat_filename", "x", "y", "cluster_raw"]).copy()
    dataframe["x"] = pd.to_numeric(dataframe["x"], errors="coerce")
    dataframe["y"] = pd.to_numeric(dataframe["y"], errors="coerce")
    dataframe = dataframe.dropna(subset=["x", "y"]).copy()
    dataframe["cluster"] = dataframe["cluster_raw"].apply(normalize_cluster_value)
    dataframe = dataframe[["dat_filename", "x", "y", "cluster", "_excel_row"]].reset_index(drop=True)
    if dataframe.empty:
        raise ValueError("No valid phase coordinate records were found using the selected column mapping.")
    return dataframe


def _write_clusters_to_excel_phadora(self: ClustarApp, data_row_indices: Iterable[int], new_cluster: str) -> None:
    if self.data_df is None or self.workbook is None or self.worksheet is None:
        raise RuntimeError("No editable phase workbook is loaded.")
    if self.save_excel_file is None:
        raise RuntimeError("The edited phase workbook output path is not defined.")
    cluster_excel_column = int(getattr(self, "phase_column_excel_indices", {}).get("cluster", CLUSTER_COLUMN))
    for data_row_index in data_row_indices:
        excel_row = int(self.data_df.at[data_row_index, "_excel_row"])
        self.worksheet.cell(row=excel_row, column=cluster_excel_column).value = int(new_cluster)
    self.workbook.save(self.save_excel_file)


def _load_performance_workbook_phadora(self: ClustarApp) -> None:
    if self.performance_excel_file is None:
        raise RuntimeError("No property workbook was selected.")
    if not self.performance_excel_file.exists():
        raise FileNotFoundError("The selected property workbook was not found.")

    raw = pd.read_excel(self.performance_excel_file, sheet_name=0, header=0)
    if raw.shape[1] < 3:
        raise ValueError(
            "The property worksheet must have at least three columns: X coordinate, Y coordinate, and one property column."
        )

    raw.columns = ensure_unique_column_names(raw.columns)
    self.performance_raw_columns = list(raw.columns)
    columns = self.performance_raw_columns
    defaults = {
        "x": _best_column_choice(columns, ("x coordinate", "x_coord", "x", "pos x"), 0),
        "y": _best_column_choice(columns, ("y coordinate", "z coordinate", "y_coord", "z_coord", "y", "z", "pos y", "pos z"), 1),
    }
    mapping = self._show_column_mapping_dialog(
        "Property workbook coordinate mapping",
        columns,
        [
            ("x", "Property map X column", defaults["x"]),
            ("y", "Property map Y/Z column", defaults["y"]),
        ],
    )
    if mapping is None:
        raise RuntimeError("Property workbook coordinate mapping was cancelled.")
    self.property_coordinate_mapping = mapping
    x_column = mapping["x"]
    y_column = mapping["y"]

    clean = raw.copy()
    clean["_source_excel_row"] = np.arange(2, 2 + len(clean), dtype=int)
    clean["_x"] = pd.to_numeric(clean[x_column], errors="coerce")
    clean["_y"] = pd.to_numeric(clean[y_column], errors="coerce")
    clean = clean.dropna(subset=["_x", "_y"]).reset_index(drop=True)
    if clean.empty:
        raise ValueError("No valid numeric coordinate pairs were found using the selected X/Y columns.")

    metric_columns: list[str] = []
    for column in self.performance_raw_columns:
        if column in {x_column, y_column}:
            continue
        values = pd.to_numeric(clean[column], errors="coerce")
        if values.notna().any():
            metric_columns.append(column)

    if not metric_columns:
        raise ValueError(
            "No numeric property columns were detected after excluding the selected X/Y coordinate columns."
        )

    self.performance_df = clean
    self.performance_x_column = x_column
    self.performance_y_column = y_column
    self.performance_metric_columns = metric_columns
    self.current_property_column = metric_columns[0]
    self.property_select_var.set(self.current_property_column)
    self.property_combo.configure(values=metric_columns)
    self.selected_performance_rows.clear()
    self._build_performance_spatial_layout()
    self._refresh_path_variables()
    self._refresh_project_summary()
    self._sync_performance_selection(redraw=True)
    self.performance_info_var.set(
        f"{len(clean)} coordinate row(s); {len(metric_columns)} numeric property column(s). X={x_column}; Y/Z={y_column}."
    )
    self._set_status(
        f"Imported property workbook {self.performance_excel_file.name}. "
        f"X={x_column}; Y/Z={y_column}; showing {self.current_property_column}."
    )


def _build_sidebar_phadora(self: ClustarApp, parent: ttk.Frame) -> None:
    _PREVIOUS_PHADORA_BUILD_SIDEBAR(self, parent)
    next_row = parent.grid_size()[1]
    detach = ttk.Labelframe(parent, text=" Detached views ", padding=5)
    detach.grid(row=next_row, column=0, sticky="ew", pady=(5, 0))
    detach.columnconfigure(0, weight=1)
    detach.columnconfigure(1, weight=1)
    ttk.Label(
        detach,
        text="Open a snapshot of a map or viewer in a separate window for side-by-side observation.",
        style="PanelMuted.TLabel",
        wraplength=275,
        justify="left",
    ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 7))
    ttk.Button(detach, text="Phase map", command=lambda: self._open_detached_figure("Phase map", self.phase_fig)).grid(
        row=1, column=0, sticky="ew", padx=(0, 3), pady=(0, 5)
    )
    ttk.Button(detach, text="Property map", command=lambda: self._open_detached_figure("Property map", self.property_fig)).grid(
        row=1, column=1, sticky="ew", padx=(3, 0), pady=(0, 5)
    )
    ttk.Button(detach, text="XRD viewer", command=lambda: self._open_detached_figure("XRD pattern viewer", self.xrd_fig)).grid(
        row=2, column=0, sticky="ew", padx=(0, 3)
    )
    ttk.Button(detach, text="Pattern table", command=self._open_detached_trace_table).grid(
        row=2, column=1, sticky="ew", padx=(3, 0)
    )


def _figure_to_photoimage(self: ClustarApp, figure: Figure, dpi: int = 170) -> tk.PhotoImage:
    buffer = io.BytesIO()
    figure.savefig(buffer, format="png", dpi=dpi, facecolor=figure.get_facecolor(), bbox_inches="tight")
    encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
    return tk.PhotoImage(data=encoded)


def _open_detached_figure(self: ClustarApp, title: str, figure: Figure) -> None:
    window = tk.Toplevel(self.root)
    window.title(f"{APP_NAME} — {title}")
    window.geometry("980x760")
    window.configure(background=PANEL_BACKGROUND)
    self._detached_windows.append(window)

    header = ttk.Frame(window, style="Panel.TFrame", padding=(8, 8, 8, 4))
    header.pack(fill="x")
    ttk.Label(header, text=title, style="SectionTitle.TLabel").pack(side="left")

    body = ttk.Frame(window, style="Panel.TFrame", padding=6)
    body.pack(fill="both", expand=True)
    body.grid_rowconfigure(0, weight=1)
    body.grid_columnconfigure(0, weight=1)
    canvas = tk.Canvas(body, background=PLOT_BACKGROUND, highlightthickness=0)
    y_scroll = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
    x_scroll = ttk.Scrollbar(body, orient="horizontal", command=canvas.xview)
    canvas.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
    canvas.grid(row=0, column=0, sticky="nsew")
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")

    image_id_holder = {"id": None}

    def refresh() -> None:
        try:
            photo = self._figure_to_photoimage(figure)
            canvas._phadora_photo = photo  # keep image alive
            canvas.delete("all")
            image_id_holder["id"] = canvas.create_image(0, 0, image=photo, anchor="nw")
            canvas.configure(scrollregion=(0, 0, photo.width(), photo.height()))
        except Exception as error:
            messagebox.showerror("Could not refresh detached view", str(error), parent=window)

    ttk.Button(header, text="Refresh snapshot", command=refresh).pack(side="right")
    refresh()


def _open_detached_trace_table(self: ClustarApp) -> None:
    window = tk.Toplevel(self.root)
    window.title(f"{APP_NAME} — Displayed patterns table")
    window.geometry("1160x420")
    window.configure(background=PANEL_BACKGROUND)
    self._detached_windows.append(window)

    frame = ttk.Frame(window, style="Panel.TFrame", padding=8)
    frame.pack(fill="both", expand=True)
    frame.grid_rowconfigure(0, weight=1)
    frame.grid_columnconfigure(0, weight=1)

    columns = list(self.trace_tree["columns"])
    tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
    for column in columns:
        tree.heading(column, text=self.trace_tree.heading(column).get("text", column))
        width = int(self.trace_tree.column(column).get("width", 120))
        tree.column(column, width=width, minwidth=min(width, 80), anchor=self.trace_tree.column(column).get("anchor", "w"))
    for item in self.trace_tree.get_children(""):
        tree.insert("", "end", values=self.trace_tree.item(item, "values"))
    tree.grid(row=0, column=0, sticky="nsew")
    y_scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")


ClustarApp.__init__ = _phadora_init
ClustarApp._show_column_mapping_dialog = _show_column_mapping_dialog
ClustarApp._read_phase_excel_table = _read_phase_excel_table_phadora
ClustarApp._prepare_phase_plot_data = _prepare_phase_plot_data_phadora
ClustarApp._write_clusters_to_excel = _write_clusters_to_excel_phadora
ClustarApp._load_performance_workbook = _load_performance_workbook_phadora
ClustarApp._build_sidebar = _build_sidebar_phadora
ClustarApp._figure_to_photoimage = _figure_to_photoimage
ClustarApp._open_detached_figure = _open_detached_figure
ClustarApp._open_detached_trace_table = _open_detached_trace_table



# =========================================================
# Phadora-A inline column mapping and drag-detachable viewers
# =========================================================
# This final layer removes the modal column-mapping workflow. Excel sheets and
# coordinate/label columns are selected directly from the left sidebar. It also
# removes the previous fixed "Detached views" button panel and replaces it with
# Alt-drag detachable viewer windows for maps, the XRD viewer, and the table.

_PREVIOUS_INLINE_INIT = ClustarApp.__init__
_PREVIOUS_INLINE_PREPARE_EDITABLE_WORKBOOK = ClustarApp._prepare_editable_workbook
_PREVIOUS_INLINE_LOAD_PROJECT = ClustarApp._load_project
_PREVIOUS_INLINE_REFRESH_PATH_VARIABLES = ClustarApp._refresh_path_variables
_PREVIOUS_INLINE_GET_NEAREST_PHASE = ClustarApp._get_nearest_phase_row_by_screen_distance


def _ensure_inline_mapping_variables(self: ClustarApp) -> None:
    """Create Tk variables for inline workbook/column selectors after root exists."""
    if getattr(self, "_inline_mapping_variables_ready", False):
        return
    self._inline_mapping_variables_ready = True

    # Phase workbook metadata and selectors.
    self.phase_file_status_var = tk.StringVar(master=self.root, value="No mapping file loaded")
    self.phase_sheet_var = tk.StringVar(master=self.root, value="")
    self.phase_dat_column_var = tk.StringVar(master=self.root, value="")
    self.phase_x_column_var = tk.StringVar(master=self.root, value="")
    self.phase_y_column_var = tk.StringVar(master=self.root, value="")
    self.phase_cluster_column_var = tk.StringVar(master=self.root, value="")
    self.phase_background_cluster_var = tk.StringVar(master=self.root, value="")
    self.phase_hide_background_var = tk.BooleanVar(master=self.root, value=False)
    self.phase_workbook_sheet_names: list[str] = []
    self.phase_sheet_columns: dict[str, list[str]] = {}
    self.phase_column_mapping = {}
    self.phase_column_excel_indices = {}

    # Property workbook metadata and selectors.
    self.property_file_status_var = tk.StringVar(master=self.root, value="No property file loaded")
    self.property_sheet_var = tk.StringVar(master=self.root, value="")
    self.property_x_column_var = tk.StringVar(master=self.root, value="")
    self.property_y_column_var = tk.StringVar(master=self.root, value="")
    self.property_workbook_sheet_names: list[str] = []
    self.property_sheet_columns: dict[str, list[str]] = {}
    self.property_coordinate_mapping = {}

    self.detach_hint_var = tk.StringVar(
        master=self.root,
        value="Alt + drag a map, XRD viewer, or pattern table to open a detachable live snapshot window.",
    )


def _set_combo_values(combo: ttk.Combobox, values: Iterable[str], variable: tk.StringVar, default: str = "") -> None:
    values_list = list(values)
    combo.configure(values=values_list)
    if default and default in values_list:
        variable.set(default)
    elif variable.get() in values_list:
        pass
    elif values_list:
        variable.set(values_list[0])
    else:
        variable.set("")


def _worksheet_names(path: Path) -> list[str]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return list(pd.ExcelFile(path).sheet_names)
    return ["CSV"]


def _read_header_columns(path: Path, sheet_name: str) -> list[str]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        table = pd.read_excel(path, sheet_name=sheet_name, header=0, nrows=0)
    elif suffix == ".csv":
        table = pd.read_csv(path, header=0, nrows=0)
    else:
        raise ValueError("Unsupported mapping file format. Use .xlsx, .xlsm, .xls, or .csv.")
    return ensure_unique_column_names(table.columns)


def _read_mapping_table(path: Path, sheet_name: str) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        table = pd.read_excel(path, sheet_name=sheet_name, header=0)
    elif suffix == ".csv":
        table = pd.read_csv(path, header=0)
    else:
        raise ValueError("Unsupported mapping file format. Use .xlsx, .xlsm, .xls, or .csv.")
    table.columns = ensure_unique_column_names(table.columns)
    return table


def _default_column(columns: list[str], keywords: tuple[str, ...], fallback_index: int) -> str:
    return _best_column_choice(columns, keywords, fallback_index)


def _build_sidebar_inline_columns(self: ClustarApp, parent: ttk.Frame) -> None:
    self._ensure_inline_mapping_variables()
    parent.columnconfigure(0, weight=1)
    row = 0

    # 1. Phase mapping file and worksheet.
    phase_data = ttk.Labelframe(parent, text=" 1. Phase mapping data ", padding=5)
    phase_data.grid(row=row, column=0, sticky="ew")
    phase_data.columnconfigure(0, weight=1)
    row += 1
    ttk.Button(
        phase_data,
        text="Load Excel / CSV",
        command=self._select_excel_workbook,
    ).grid(row=0, column=0, sticky="ew", pady=(0, 4))
    ttk.Label(
        phase_data,
        textvariable=self.phase_file_status_var,
        style="Panel.TLabel",
        wraplength=265,
        justify="left",
    ).grid(row=1, column=0, sticky="w", pady=(0, 4))
    sheet_row = ttk.Frame(phase_data, style="Panel.TFrame")
    sheet_row.grid(row=2, column=0, sticky="ew")
    sheet_row.columnconfigure(1, weight=1)
    ttk.Label(sheet_row, text="Worksheet", style="Panel.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
    self.phase_sheet_combo = ttk.Combobox(
        sheet_row,
        textvariable=self.phase_sheet_var,
        state="readonly",
        width=18,
    )
    self.phase_sheet_combo.grid(row=0, column=1, sticky="ew")
    self.phase_sheet_combo.bind("<<ComboboxSelected>>", self._on_phase_sheet_changed)
    ttk.Button(
        phase_data,
        text="Select DAT root folder",
        command=self._select_dat_folder,
    ).grid(row=3, column=0, sticky="ew", pady=(5, 2))
    ttk.Label(
        phase_data,
        textvariable=self.dat_dir_var,
        style="PanelMuted.TLabel",
        wraplength=265,
        justify="left",
    ).grid(row=4, column=0, sticky="w")

    # 2. Phase columns and background preview.
    phase_columns = ttk.Labelframe(parent, text=" 2. Columns and background ", padding=5)
    phase_columns.grid(row=row, column=0, sticky="ew", pady=(5, 0))
    phase_columns.columnconfigure(1, weight=1)
    row += 1
    self.phase_dat_column_combo = self._add_inline_column_selector(
        phase_columns, 0, "DAT file column", self.phase_dat_column_var
    )
    self.phase_x_column_combo = self._add_inline_column_selector(
        phase_columns, 1, "X column", self.phase_x_column_var
    )
    self.phase_y_column_combo = self._add_inline_column_selector(
        phase_columns, 2, "Y column", self.phase_y_column_var
    )
    self.phase_cluster_column_combo = self._add_inline_column_selector(
        phase_columns, 3, "Cluster / Phase column", self.phase_cluster_column_var
    )
    ttk.Label(phase_columns, text="Background cluster", style="Panel.TLabel").grid(
        row=4, column=0, sticky="w", pady=(3, 0)
    )
    self.phase_background_cluster_combo = ttk.Combobox(
        phase_columns,
        textvariable=self.phase_background_cluster_var,
        state="readonly",
        width=18,
    )
    self.phase_background_cluster_combo.grid(row=4, column=1, sticky="ew", padx=(8, 0), pady=(3, 0))
    self.phase_background_cluster_combo.bind("<<ComboboxSelected>>", lambda _event=None: self._redraw_phase_map(preserve_view=True))
    ttk.Checkbutton(
        phase_columns,
        text="Hide background in preview",
        variable=self.phase_hide_background_var,
        style="Panel.TCheckbutton",
        command=lambda: self._redraw_phase_map(preserve_view=True),
    ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(2, 0))
    ttk.Button(
        phase_columns,
        text="Apply phase mapping",
        style="Accent.TButton",
        command=self._apply_phase_mapping_from_sidebar,
    ).grid(row=6, column=0, columnspan=2, sticky="ew", pady=(5, 0))

    # 3. Property mapping file and worksheet.
    property_data = ttk.Labelframe(parent, text=" 3. Property mapping data ", padding=5)
    property_data.grid(row=row, column=0, sticky="ew", pady=(5, 0))
    property_data.columnconfigure(0, weight=1)
    row += 1
    ttk.Button(
        property_data,
        text="Load Excel / CSV",
        command=self._select_performance_workbook,
    ).grid(row=0, column=0, sticky="ew", pady=(0, 4))
    ttk.Label(
        property_data,
        textvariable=self.property_file_status_var,
        style="Panel.TLabel",
        wraplength=265,
        justify="left",
    ).grid(row=1, column=0, sticky="w", pady=(0, 4))
    property_sheet_row = ttk.Frame(property_data, style="Panel.TFrame")
    property_sheet_row.grid(row=2, column=0, sticky="ew")
    property_sheet_row.columnconfigure(1, weight=1)
    ttk.Label(property_sheet_row, text="Worksheet", style="Panel.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
    self.property_sheet_combo = ttk.Combobox(
        property_sheet_row,
        textvariable=self.property_sheet_var,
        state="readonly",
        width=18,
    )
    self.property_sheet_combo.grid(row=0, column=1, sticky="ew")
    self.property_sheet_combo.bind("<<ComboboxSelected>>", self._on_property_sheet_changed)

    # 4. Property coordinate columns.
    property_columns = ttk.Labelframe(parent, text=" 4. Property columns ", padding=5)
    property_columns.grid(row=row, column=0, sticky="ew", pady=(5, 0))
    property_columns.columnconfigure(1, weight=1)
    row += 1
    self.property_x_column_combo_sidebar = self._add_inline_column_selector(
        property_columns, 0, "X column", self.property_x_column_var
    )
    self.property_y_column_combo_sidebar = self._add_inline_column_selector(
        property_columns, 1, "Y column", self.property_y_column_var
    )
    ttk.Button(
        property_columns,
        text="Apply property mapping",
        style="Accent.TButton",
        command=self._apply_property_mapping_from_sidebar,
    ).grid(row=2, column=0, columnspan=2, sticky="ew", pady=(5, 0))

    # Matching tolerance.
    matching = ttk.Labelframe(parent, text=" Phase-to-property matching tolerance ", padding=5)
    matching.grid(row=row, column=0, sticky="ew", pady=(5, 0))
    matching.columnconfigure(0, weight=1)
    matching.columnconfigure(1, weight=0)
    row += 1
    ttk.Label(matching, text="Maximum distance", style="Panel.TLabel").grid(row=0, column=0, sticky="w")
    self.match_tolerance_entry = ttk.Entry(matching, textvariable=self.match_tolerance_var, width=16)
    self.match_tolerance_entry.grid(row=1, column=0, sticky="ew", padx=(0, 5), pady=(2, 0))
    self.match_tolerance_entry.bind("<Return>", self._apply_match_tolerance)
    self.match_tolerance_entry.bind("<FocusOut>", self._apply_match_tolerance, add="+")
    ttk.Button(matching, text="Apply", command=self._apply_match_tolerance).grid(row=1, column=1, sticky="e", pady=(2, 0))
    ttk.Button(matching, text="Use recommended", command=self._use_recommended_match_tolerance).grid(row=2, column=0, columnspan=2, sticky="ew", pady=(3, 0))
    ttk.Label(matching, textvariable=self.recommended_tolerance_var, style="PanelMuted.TLabel", wraplength=275, justify="left").grid(row=3, column=0, columnspan=2, sticky="w", pady=(2, 0))
    ttk.Label(matching, textvariable=self.matching_rule_var, style="PanelMuted.TLabel", wraplength=275, justify="left").grid(row=4, column=0, columnspan=2, sticky="w", pady=(3, 0))

    # Selection actions.
    selection = ttk.Labelframe(parent, text=" Selection and actions ", padding=5)
    selection.grid(row=row, column=0, sticky="ew", pady=(5, 0))
    selection.columnconfigure(1, weight=1)
    row += 1
    self._add_summary_row(selection, 0, "Phase points", self.points_var)
    self._add_summary_row(selection, 1, "Cluster IDs", self.clusters_var)
    self._add_summary_row(selection, 2, "Indexed DAT files", self.dat_count_var)
    self._add_summary_row(selection, 3, "Selected phase points", self.selection_var)
    self._add_summary_row(selection, 4, "Accepted property matches", self.nearest_match_var)
    action_grid = ttk.Frame(selection, style="Panel.TFrame")
    action_grid.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(5, 0))
    action_grid.columnconfigure(0, weight=1)
    action_grid.columnconfigure(1, weight=1)
    ttk.Button(action_grid, text="Plot selected", style="Accent.TButton", command=self._show_selected_xrd_overlay).grid(row=0, column=0, sticky="ew", padx=(0, 3), pady=(0, 5))
    ttk.Button(action_grid, text="Clear selection", command=self._clear_selection).grid(row=0, column=1, sticky="ew", padx=(3, 0), pady=(0, 5))
    ttk.Button(action_grid, text="Change cluster", command=self._change_selected_clusters).grid(row=1, column=0, sticky="ew", padx=(0, 3), pady=(0, 5))
    ttk.Button(action_grid, text="Export matches", command=self._export_selected_matches).grid(row=1, column=1, sticky="ew", padx=(3, 0), pady=(0, 5))
    ttk.Button(action_grid, text="Clear XRD viewer", command=self._clear_xrd_viewer).grid(row=2, column=0, columnspan=2, sticky="ew")

    # Map controls and detachable-view instructions.
    controls = ttk.Labelframe(parent, text=" Map controls ", padding=5)
    controls.grid(row=row, column=0, sticky="ew", pady=(5, 0))
    ttk.Label(
        controls,
        text=(
            "Left click: select. Ctrl + click: add/remove points. Drag: box-select.\n"
            "Right click: change cluster. P: plot selection. Esc: clear selection.\n"
            "Alt + drag a map, XRD viewer, or pattern table to open a detachable live snapshot window."
        ),
        style="PanelMuted.TLabel",
        wraplength=275,
        justify="left",
    ).grid(row=0, column=0, sticky="w")


def _add_inline_column_selector(self: ClustarApp, parent: ttk.Frame, row: int, label: str, variable: tk.StringVar) -> ttk.Combobox:
    ttk.Label(parent, text=label, style="Panel.TLabel").grid(row=row, column=0, sticky="w", pady=(6 if row else 0, 0))
    combo = ttk.Combobox(parent, textvariable=variable, state="readonly", width=18)
    combo.grid(row=row, column=1, sticky="ew", padx=(8, 0), pady=(6 if row else 0, 0))
    return combo


def _select_excel_workbook_inline(self: ClustarApp) -> None:
    self._ensure_inline_mapping_variables()
    filename = filedialog.askopenfilename(
        parent=self.root,
        title="Select the phase/cluster mapping workbook",
        filetypes=[("Excel workbooks", "*.xlsx *.xlsm *.xls"), ("CSV files", "*.csv"), ("All files", "*.*")],
    )
    if not filename:
        return
    original_excel = Path(filename)
    if original_excel.suffix.lower() == ".csv":
        # CSV can be previewed as a mapping table, but cluster editing requires an Excel workbook.
        self._show_message("CSV phase project not supported", "Phase projects must be .xlsx or .xlsm so edited clusters can be saved.", "warning")
        return
    if original_excel.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
        self._show_message("Unsupported workbook", "Please select an .xlsx, .xlsm, or .xls workbook.", "error")
        return

    save_excel = original_excel.with_name(f"{original_excel.stem}{EDITED_FILE_SUFFIX}{original_excel.suffix}")
    active_excel = original_excel
    if PREFER_EXISTING_EDITED_FILE and save_excel.exists():
        use_existing = messagebox.askyesno(
            title="Existing edited workbook found",
            message=(
                "An edited workbook already exists:\n\n"
                f"{save_excel.name}\n\n"
                "Yes: continue editing that workbook.\n"
                "No: restart from the selected original workbook and overwrite the edited copy."
            ),
            parent=self.root,
        )
        if use_existing:
            active_excel = save_excel

    self.original_excel_file = original_excel
    self.input_excel_file = active_excel
    self.save_excel_file = save_excel
    try:
        self._load_phase_workbook_metadata()
    except Exception as error:
        self.original_excel_file = None
        self.input_excel_file = None
        self.save_excel_file = None
        self.phase_file_status_var.set("No mapping file loaded")
        self._show_message("Could not read phase workbook", str(error), "error")
        return
    self._refresh_path_variables()
    self._set_status("Phase workbook loaded. Choose worksheet/columns, select DAT root folder, then apply phase mapping.")


def _select_dat_folder_inline(self: ClustarApp) -> None:
    folder = filedialog.askdirectory(parent=self.root, title="Select the root folder containing DAT XRD files", mustexist=True)
    if not folder:
        return
    self.dat_dir = Path(folder)
    self._refresh_path_variables()
    self._set_status("DAT root folder selected. Press Apply phase mapping when the workbook columns are set.")


def _load_phase_workbook_metadata(self: ClustarApp) -> None:
    self._ensure_inline_mapping_variables()
    if self.input_excel_file is None:
        return
    sheets = _worksheet_names(self.input_excel_file)
    self.phase_workbook_sheet_names = sheets
    _set_combo_values(self.phase_sheet_combo, sheets, self.phase_sheet_var, sheets[0] if sheets else "")
    self._on_phase_sheet_changed()
    self.phase_file_status_var.set(f"Loaded: {self.input_excel_file.name}")


def _on_phase_sheet_changed(self: ClustarApp, _event=None) -> None:
    self._ensure_inline_mapping_variables()
    if self.input_excel_file is None:
        return
    sheet = self.phase_sheet_var.get().strip()
    if not sheet:
        return
    try:
        columns = _read_header_columns(self.input_excel_file, sheet)
    except Exception as error:
        self._show_message("Could not read worksheet", str(error), "error")
        return
    self.phase_sheet_columns[sheet] = columns
    _set_combo_values(self.phase_dat_column_combo, columns, self.phase_dat_column_var, _default_column(columns, ("dat", "file", "filename", "pattern", "xrd"), 0))
    _set_combo_values(self.phase_x_column_combo, columns, self.phase_x_column_var, _default_column(columns, ("x coordinate", "x_coord", "x", "pos x"), 1))
    _set_combo_values(self.phase_y_column_combo, columns, self.phase_y_column_var, _default_column(columns, ("z coordinate", "y coordinate", "z_coord", "y_coord", "z", "y", "pos z", "pos y"), 2))
    _set_combo_values(self.phase_cluster_column_combo, columns, self.phase_cluster_column_var, _default_column(columns, ("cluster", "phase", "label", "class"), 3))


def _apply_phase_mapping_from_sidebar(self: ClustarApp) -> None:
    self._ensure_inline_mapping_variables()
    if self.input_excel_file is None:
        self._show_message("No phase workbook", "Load a phase mapping workbook first.", "warning")
        return
    if self.dat_dir is None:
        self._show_message("No DAT folder", "Select the DAT root folder first.", "warning")
        return
    columns = self.phase_sheet_columns.get(self.phase_sheet_var.get(), [])
    mapping = {
        "dat": self.phase_dat_column_var.get().strip(),
        "x": self.phase_x_column_var.get().strip(),
        "y": self.phase_y_column_var.get().strip(),
        "cluster": self.phase_cluster_column_var.get().strip(),
    }
    missing = [key for key, value in mapping.items() if value not in columns]
    if missing:
        self._show_message("Incomplete phase mapping", "Choose valid DAT, X, Y, and cluster columns before applying.", "warning")
        return
    if mapping["x"] == mapping["y"]:
        self._show_message("Invalid phase mapping", "X and Y columns must be different.", "warning")
        return
    self.phase_column_mapping = mapping
    self.phase_column_excel_indices = {key: columns.index(column) + 1 for key, column in mapping.items()}
    self._load_project()
    self._update_phase_background_cluster_choices()


def _prepare_editable_workbook_inline(self: ClustarApp):
    if self.input_excel_file is None or self.save_excel_file is None:
        raise RuntimeError("Phase workbook paths are not configured.")
    source = self.input_excel_file.resolve()
    target = self.save_excel_file.resolve()
    if source != target:
        shutil.copy2(self.input_excel_file, self.save_excel_file)
        self.input_excel_file = self.save_excel_file
    keep_vba = self.save_excel_file.suffix.lower() == ".xlsm"
    workbook = load_workbook(self.save_excel_file, keep_vba=keep_vba)
    sheet = getattr(self, "phase_sheet_var", tk.StringVar(value="")).get().strip()
    if sheet and sheet in workbook.sheetnames:
        worksheet = workbook[sheet]
    else:
        worksheet = workbook.worksheets[0]
    return workbook, worksheet


def _read_phase_excel_table_inline(self: ClustarApp) -> pd.DataFrame:
    if self.input_excel_file is None:
        raise RuntimeError("No active phase workbook is available.")
    sheet = self.phase_sheet_var.get().strip()
    if not sheet:
        raise RuntimeError("Choose a phase worksheet before loading the project.")
    dataframe = _read_mapping_table(self.input_excel_file, sheet)
    if dataframe.shape[1] < 4:
        raise ValueError("The phase worksheet must contain at least four columns.")
    return dataframe


def _prepare_phase_plot_data_inline(self: ClustarApp) -> pd.DataFrame:
    if self.excel_df is None:
        raise RuntimeError("Phase Excel data were not loaded.")
    mapping = getattr(self, "phase_column_mapping", {}) or {}
    required = ("dat", "x", "y", "cluster")
    if not all(key in mapping and mapping[key] in self.excel_df.columns for key in required):
        raise RuntimeError("Choose DAT, X, Y, and cluster columns in the sidebar, then press Apply phase mapping.")
    first_data_row = 2 if EXCEL_HAS_HEADER else 1
    dataframe = pd.DataFrame({
        "dat_filename": self.excel_df[mapping["dat"]],
        "x": self.excel_df[mapping["x"]],
        "y": self.excel_df[mapping["y"]],
        "cluster_raw": self.excel_df[mapping["cluster"]],
        "_excel_row": np.arange(first_data_row, first_data_row + len(self.excel_df), dtype=int),
    })
    dataframe = dataframe.dropna(subset=["dat_filename", "x", "y", "cluster_raw"]).copy()
    dataframe["x"] = pd.to_numeric(dataframe["x"], errors="coerce")
    dataframe["y"] = pd.to_numeric(dataframe["y"], errors="coerce")
    dataframe = dataframe.dropna(subset=["x", "y"]).copy()
    dataframe["cluster"] = dataframe["cluster_raw"].apply(normalize_cluster_value)
    dataframe = dataframe[["dat_filename", "x", "y", "cluster", "_excel_row"]].reset_index(drop=True)
    if dataframe.empty:
        raise ValueError("No valid phase coordinate records were found using the selected column mapping.")
    return dataframe


def _write_clusters_to_excel_inline(self: ClustarApp, data_row_indices: Iterable[int], new_cluster: str) -> None:
    if self.data_df is None or self.workbook is None or self.worksheet is None:
        raise RuntimeError("No editable phase workbook is loaded.")
    if self.save_excel_file is None:
        raise RuntimeError("The edited phase workbook output path is not defined.")
    cluster_excel_column = int(getattr(self, "phase_column_excel_indices", {}).get("cluster", CLUSTER_COLUMN))
    for data_row_index in data_row_indices:
        excel_row = int(self.data_df.at[data_row_index, "_excel_row"])
        self.worksheet.cell(row=excel_row, column=cluster_excel_column).value = int(new_cluster)
    self.workbook.save(self.save_excel_file)


def _select_performance_workbook_inline(self: ClustarApp) -> None:
    self._ensure_inline_mapping_variables()
    filename = filedialog.askopenfilename(
        parent=self.root,
        title="Select the correlated property workbook",
        filetypes=[("Excel workbooks", "*.xlsx *.xlsm *.xls"), ("CSV files", "*.csv"), ("All files", "*.*")],
    )
    if not filename:
        return
    self.performance_excel_file = Path(filename)
    try:
        self._load_property_workbook_metadata()
    except Exception as error:
        self.performance_excel_file = None
        self.property_file_status_var.set("No property file loaded")
        self._show_message("Could not read property workbook", str(error), "error")
        return
    self._refresh_path_variables()
    self._set_status("Property workbook loaded. Choose worksheet and X/Y columns, then apply property mapping.")


def _load_property_workbook_metadata(self: ClustarApp) -> None:
    self._ensure_inline_mapping_variables()
    if self.performance_excel_file is None:
        return
    sheets = _worksheet_names(self.performance_excel_file)
    self.property_workbook_sheet_names = sheets
    _set_combo_values(self.property_sheet_combo, sheets, self.property_sheet_var, sheets[0] if sheets else "")
    self._on_property_sheet_changed()
    self.property_file_status_var.set(f"Loaded: {self.performance_excel_file.name}")


def _on_property_sheet_changed(self: ClustarApp, _event=None) -> None:
    self._ensure_inline_mapping_variables()
    if self.performance_excel_file is None:
        return
    sheet = self.property_sheet_var.get().strip()
    if not sheet:
        return
    try:
        columns = _read_header_columns(self.performance_excel_file, sheet)
    except Exception as error:
        self._show_message("Could not read worksheet", str(error), "error")
        return
    self.property_sheet_columns[sheet] = columns
    _set_combo_values(self.property_x_column_combo_sidebar, columns, self.property_x_column_var, _default_column(columns, ("x coordinate", "x_coord", "x", "pos x"), 0))
    _set_combo_values(self.property_y_column_combo_sidebar, columns, self.property_y_column_var, _default_column(columns, ("y coordinate", "z coordinate", "y_coord", "z_coord", "y", "z", "pos y", "pos z"), 1))


def _apply_property_mapping_from_sidebar(self: ClustarApp) -> None:
    self._ensure_inline_mapping_variables()
    if self.performance_excel_file is None:
        self._show_message("No property workbook", "Load a property workbook first.", "warning")
        return
    columns = self.property_sheet_columns.get(self.property_sheet_var.get(), [])
    x_column = self.property_x_column_var.get().strip()
    y_column = self.property_y_column_var.get().strip()
    if x_column not in columns or y_column not in columns:
        self._show_message("Incomplete property mapping", "Choose valid X and Y columns before applying.", "warning")
        return
    if x_column == y_column:
        self._show_message("Invalid property mapping", "X and Y columns must be different.", "warning")
        return
    self.property_coordinate_mapping = {"x": x_column, "y": y_column}
    try:
        self._load_performance_workbook()
    except Exception as error:
        self.performance_df = None
        self.performance_metric_columns = []
        self.current_property_column = None
        self.performance_coordinate_pitch = None
        self.recommended_match_tolerance = None
        self.match_tolerance_var.set("Auto")
        self.recommended_tolerance_var.set("Recommended tolerance: import a property workbook first.")
        self.property_combo.configure(values=[])
        self.property_select_var.set("")
        self._refresh_path_variables()
        self._set_property_placeholder("Property workbook could not be loaded.")
        self._show_message("Could not load property workbook", str(error), "error")


def _load_performance_workbook_inline(self: ClustarApp) -> None:
    if self.performance_excel_file is None:
        raise RuntimeError("No property workbook was selected.")
    if not self.performance_excel_file.exists():
        raise FileNotFoundError("The selected property workbook was not found.")
    sheet = self.property_sheet_var.get().strip()
    if not sheet:
        raise RuntimeError("Choose a property worksheet before applying property mapping.")
    raw = _read_mapping_table(self.performance_excel_file, sheet)
    if raw.shape[1] < 3:
        raise ValueError("The property worksheet must have at least three columns: X coordinate, Y coordinate, and one property column.")
    self.performance_raw_columns = list(raw.columns)
    mapping = getattr(self, "property_coordinate_mapping", {}) or {}
    x_column = mapping.get("x") or self.property_x_column_var.get().strip()
    y_column = mapping.get("y") or self.property_y_column_var.get().strip()
    if x_column not in raw.columns or y_column not in raw.columns:
        raise RuntimeError("Choose valid property X and Y columns in the sidebar first.")

    clean = raw.copy()
    clean["_source_excel_row"] = np.arange(2, 2 + len(clean), dtype=int)
    clean["_x"] = pd.to_numeric(clean[x_column], errors="coerce")
    clean["_y"] = pd.to_numeric(clean[y_column], errors="coerce")
    clean = clean.dropna(subset=["_x", "_y"]).reset_index(drop=True)
    if clean.empty:
        raise ValueError("No valid numeric coordinate pairs were found using the selected X/Y columns.")

    metric_columns: list[str] = []
    for column in self.performance_raw_columns:
        if column in {x_column, y_column}:
            continue
        values = pd.to_numeric(clean[column], errors="coerce")
        if values.notna().any():
            metric_columns.append(column)
    if not metric_columns:
        raise ValueError("No numeric property columns were detected after excluding the selected X/Y coordinate columns.")

    self.performance_df = clean
    self.performance_x_column = x_column
    self.performance_y_column = y_column
    self.performance_metric_columns = metric_columns
    self.current_property_column = metric_columns[0]
    self.property_select_var.set(self.current_property_column)
    self.property_combo.configure(values=metric_columns)
    self.manual_property_rows.clear() if hasattr(self, "manual_property_rows") else None
    self.selected_performance_rows.clear()
    self._build_performance_spatial_layout()
    self._refresh_path_variables()
    self._refresh_project_summary()
    self._sync_performance_selection(redraw=True)
    self.performance_info_var.set(f"{len(clean)} coordinate row(s); {len(metric_columns)} numeric property column(s). X={x_column}; Y/Z={y_column}.")
    self._set_status(f"Imported property workbook {self.performance_excel_file.name}. X={x_column}; Y/Z={y_column}; showing {self.current_property_column}.")


def _update_phase_background_cluster_choices(self: ClustarApp) -> None:
    self._ensure_inline_mapping_variables()
    choices = ["None"] + [f"Cluster {cluster}" for cluster in self.sorted_clusters()]
    if hasattr(self, "phase_background_cluster_combo"):
        _set_combo_values(self.phase_background_cluster_combo, choices, self.phase_background_cluster_var, "None")


def _background_cluster_value(self: ClustarApp) -> str | None:
    value = getattr(self, "phase_background_cluster_var", tk.StringVar(value="None")).get().strip()
    if not value or value == "None":
        return None
    return value.replace("Cluster ", "", 1).strip()


def _redraw_phase_map_inline(self: ClustarApp, preserve_view: bool = True) -> None:
    if not self.project_loaded or self.data_df is None:
        self._set_phase_placeholder("Load a phase project to display the phase / cluster map.")
        return
    previous_xlim = previous_ylim = None
    if preserve_view and self._phase_map_has_been_drawn:
        previous_xlim = self.phase_ax.get_xlim()
        previous_ylim = self.phase_ax.get_ylim()

    background_cluster = self._background_cluster_value()
    hide_background = bool(getattr(self, "phase_hide_background_var", tk.BooleanVar(value=False)).get()) and background_cluster is not None
    visible_df = self.data_df
    if hide_background:
        visible_df = self.data_df[self.data_df["cluster"].astype(str) != str(background_cluster)]

    self.phase_ax.clear()
    self.phase_ax.set_facecolor(PLOT_BACKGROUND)
    self._phase_selection_artist = None
    self._drag_rectangle = None

    # Tile-like pale background for visible points only.
    patches: list[Rectangle] = []
    facecolors: list[tuple[float, float, float, float]] = []
    for _, row_value in visible_df.iterrows():
        x_index = self._phase_x_position_to_index[float(row_value["x"])]
        y_index = self._phase_y_position_to_index[float(row_value["y"])]
        left, right = self.phase_x_edges[x_index], self.phase_x_edges[x_index + 1]
        bottom, top = self.phase_y_edges[y_index], self.phase_y_edges[y_index + 1]
        patches.append(Rectangle((left, bottom), right - left, top - bottom))
        facecolors.append(lighten_color(self._color_for_cluster(str(row_value["cluster"])), BACKGROUND_LIGHTENING))
    if patches:
        self.phase_ax.add_collection(PatchCollection(patches, facecolor=facecolors, edgecolor="none", linewidth=0.0, antialiased=False, zorder=1))

    for cluster_label in self.sorted_clusters():
        if hide_background and str(cluster_label) == str(background_cluster):
            continue
        group = visible_df[visible_df["cluster"] == cluster_label]
        if group.empty:
            continue
        self.phase_ax.scatter(
            group["x"], group["y"],
            s=FOREGROUND_POINT_SIZE,
            marker="o",
            color=self._color_for_cluster(cluster_label),
            edgecolors="none",
            linewidths=0.0,
            alpha=1.0,
            label=f"Cluster {cluster_label}",
            zorder=3,
        )

    self.phase_ax.set_xlabel(PHASE_X_AXIS_LABEL, fontsize=10.2, color=TEXT_COLOR)
    self.phase_ax.set_ylabel(PHASE_Y_AXIS_LABEL, fontsize=10.2, color=TEXT_COLOR)
    self.phase_ax.set_title("Phase / cluster map", fontsize=11.2, color=TEXT_COLOR, pad=8)
    self.phase_ax.tick_params(colors=TEXT_COLOR, labelsize=8.8)
    self.phase_ax.set_aspect("equal", adjustable="box")
    self.phase_ax.grid(False)
    self.phase_ax.margins(0.0)
    if not visible_df.empty:
        self.phase_ax.legend(
            title="Cluster",
            loc="upper left",
            bbox_to_anchor=(1.015, 1.0),
            borderaxespad=0,
            fontsize=8.2,
            title_fontsize=8.8,
            frameon=True,
            facecolor=PANEL_BACKGROUND,
            edgecolor=BORDER_COLOR,
        )
    self.phase_fig.subplots_adjust(left=0.10, right=0.78, top=0.90, bottom=0.12)
    if previous_xlim is not None and previous_ylim is not None:
        self.phase_ax.set_xlim(previous_xlim)
        self.phase_ax.set_ylim(previous_ylim)
    else:
        self.phase_ax.set_xlim(self.phase_x_edges[0], self.phase_x_edges[-1])
        self.phase_ax.set_ylim(self.phase_y_edges[0], self.phase_y_edges[-1])

    # Draw selection only for currently visible phase rows.
    if self.selected_rows:
        visible_indices = set(map(int, visible_df.index.tolist()))
        selected_indices = [index for index in sorted(self.selected_rows) if index in visible_indices]
        if selected_indices:
            selected = self.data_df.loc[selected_indices]
            self._phase_selection_artist = self.phase_ax.scatter(
                selected["x"], selected["y"],
                s=SELECTED_POINT_SIZE,
                marker="o",
                facecolors="none",
                edgecolors="#111820",
                linewidths=1.5,
                zorder=7,
            )
    self._create_drag_rectangle()
    self._phase_map_has_been_drawn = True
    self.phase_canvas.draw_idle()


def _get_phase_row_from_cell_inline(self: ClustarApp, data_x: float, data_y: float) -> int | None:
    row = ClustarApp.__dict__.get("_get_phase_row_from_cell_base", None)
    # This function is installed after a base copy is saved below.
    if callable(row):
        result = row(self, data_x, data_y)
    else:
        result = None
    if result is None or self.data_df is None:
        return result
    background_cluster = self._background_cluster_value()
    if bool(getattr(self, "phase_hide_background_var", tk.BooleanVar(value=False)).get()) and background_cluster is not None:
        try:
            if str(self.data_df.at[int(result), "cluster"]) == str(background_cluster):
                return None
        except Exception:
            return None
    return result


def _get_nearest_phase_row_by_screen_distance_inline(self: ClustarApp, event) -> int | None:
    if self.data_df is None or self.data_df.empty:
        return None
    data = self.data_df
    background_cluster = self._background_cluster_value()
    if bool(getattr(self, "phase_hide_background_var", tk.BooleanVar(value=False)).get()) and background_cluster is not None:
        data = data[data["cluster"].astype(str) != str(background_cluster)]
    if data.empty:
        return None
    coordinates = data[["x", "y"]].to_numpy(dtype=float)
    display_coordinates = self.phase_ax.transData.transform(coordinates)
    mouse_xy = np.array([event.x, event.y], dtype=float)
    squared_distances = np.sum((display_coordinates - mouse_xy) ** 2, axis=1)
    position = int(np.argmin(squared_distances))
    if squared_distances[position] > PICK_RADIUS_PIXELS**2:
        return None
    return int(data.index[position])


def _refresh_path_variables_inline(self: ClustarApp) -> None:
    _PREVIOUS_INLINE_REFRESH_PATH_VARIABLES(self)
    if getattr(self, "_inline_mapping_variables_ready", False):
        self.phase_file_status_var.set(f"Loaded: {self.input_excel_file.name}" if self.input_excel_file else "No mapping file loaded")
        self.property_file_status_var.set(f"Loaded: {self.performance_excel_file.name}" if self.performance_excel_file else "No property file loaded")


def _load_project_inline_after(self: ClustarApp) -> None:
    _PREVIOUS_INLINE_LOAD_PROJECT(self)
    if getattr(self, "project_loaded", False):
        self._update_phase_background_cluster_choices()


def _inline_init(self: ClustarApp) -> None:
    _PREVIOUS_INLINE_INIT(self)
    self.root.after(350, self._enable_alt_drag_detachable_views)


# ------------------------------
# Alt-drag detachable live snapshots
# ------------------------------

def _enable_alt_drag_detachable_views(self: ClustarApp) -> None:
    if getattr(self, "_alt_drag_detach_bound", False):
        return
    self._alt_drag_detach_bound = True
    bindings = [
        (getattr(self, "phase_canvas_widget", None), "Phase map", getattr(self, "phase_fig", None), "figure"),
        (getattr(self, "property_canvas_widget", None), "Property map", getattr(self, "property_fig", None), "figure"),
        (getattr(self, "xrd_canvas_widget", None), "XRD pattern viewer", getattr(self, "xrd_fig", None), "figure"),
        (getattr(self, "trace_tree", None), "Displayed patterns / phase-property-lattice table", None, "table"),
    ]
    for widget, title, figure, kind in bindings:
        if widget is None:
            continue
        widget.bind("<Alt-ButtonPress-1>", lambda event, t=title, f=figure, k=kind: self._start_alt_detach_drag(event, t, f, k), add="+")
        widget.bind("<Alt-B1-Motion>", self._maybe_open_alt_detached_view, add="+")


def _start_alt_detach_drag(self: ClustarApp, event, title: str, figure: Figure | None, kind: str) -> str:
    self._alt_detach_drag = {
        "x_root": int(event.x_root),
        "y_root": int(event.y_root),
        "title": title,
        "figure": figure,
        "kind": kind,
        "opened": False,
    }
    return "break"


def _maybe_open_alt_detached_view(self: ClustarApp, event) -> str:
    state = getattr(self, "_alt_detach_drag", None)
    if not state or state.get("opened"):
        return "break"
    dx = abs(int(event.x_root) - int(state["x_root"]))
    dy = abs(int(event.y_root) - int(state["y_root"]))
    if dx + dy < 28:
        return "break"
    state["opened"] = True
    if state["kind"] == "table":
        self._open_auto_detached_trace_table()
    else:
        self._open_auto_detached_figure(str(state["title"]), state["figure"])
    return "break"


def _open_auto_detached_figure(self: ClustarApp, title: str, figure: Figure | None) -> None:
    if figure is None:
        return
    window = tk.Toplevel(self.root)
    window.title(f"{APP_NAME} — {title}")
    window.geometry("1040x780")
    window.configure(background=PANEL_BACKGROUND)
    try:
        self._detached_windows.append(window)
    except Exception:
        pass
    header = ttk.Frame(window, style="Panel.TFrame", padding=(8, 8, 8, 4))
    header.pack(fill="x")
    ttk.Label(header, text=f"{title}  ·  live snapshot", style="SectionTitle.TLabel").pack(side="left")
    body = ttk.Frame(window, style="Panel.TFrame", padding=6)
    body.pack(fill="both", expand=True)
    body.grid_rowconfigure(0, weight=1)
    body.grid_columnconfigure(0, weight=1)
    canvas = tk.Canvas(body, background=PLOT_BACKGROUND, highlightthickness=0)
    y_scroll = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
    x_scroll = ttk.Scrollbar(body, orient="horizontal", command=canvas.xview)
    canvas.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
    canvas.grid(row=0, column=0, sticky="nsew")
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")
    auto_refresh = tk.BooleanVar(master=window, value=True)

    def refresh() -> None:
        if not window.winfo_exists():
            return
        try:
            photo = self._figure_to_photoimage(figure, dpi=180)
            canvas._phadora_photo = photo
            canvas.delete("all")
            canvas.create_image(0, 0, image=photo, anchor="nw")
            canvas.configure(scrollregion=(0, 0, photo.width(), photo.height()))
        except Exception as error:
            canvas.delete("all")
            canvas.create_text(12, 12, text=f"Could not refresh view: {error}", anchor="nw", fill=TEXT_COLOR)

    def schedule() -> None:
        if not window.winfo_exists():
            return
        if auto_refresh.get():
            refresh()
        window.after(1200, schedule)

    ttk.Checkbutton(header, text="Auto refresh", variable=auto_refresh, style="Panel.TCheckbutton").pack(side="right", padx=(8, 0))
    ttk.Button(header, text="Refresh now", command=refresh).pack(side="right")
    refresh()
    schedule()


def _open_auto_detached_trace_table(self: ClustarApp) -> None:
    window = tk.Toplevel(self.root)
    window.title(f"{APP_NAME} — Displayed patterns table")
    window.geometry("1180x430")
    window.configure(background=PANEL_BACKGROUND)
    try:
        self._detached_windows.append(window)
    except Exception:
        pass
    header = ttk.Frame(window, style="Panel.TFrame", padding=(8, 8, 8, 4))
    header.pack(fill="x")
    ttk.Label(header, text="Displayed patterns table · live snapshot", style="SectionTitle.TLabel").pack(side="left")
    frame = ttk.Frame(window, style="Panel.TFrame", padding=8)
    frame.pack(fill="both", expand=True)
    frame.grid_rowconfigure(0, weight=1)
    frame.grid_columnconfigure(0, weight=1)
    columns = list(self.trace_tree["columns"])
    tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
    for column in columns:
        tree.heading(column, text=self.trace_tree.heading(column).get("text", column))
        width = int(self.trace_tree.column(column).get("width", 120))
        tree.column(column, width=width, minwidth=min(width, 80), anchor=self.trace_tree.column(column).get("anchor", "w"))
    tree.grid(row=0, column=0, sticky="nsew")
    y_scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")
    auto_refresh = tk.BooleanVar(master=window, value=True)

    def refresh() -> None:
        for item in tree.get_children(""):
            tree.delete(item)
        for item in self.trace_tree.get_children(""):
            tree.insert("", "end", values=self.trace_tree.item(item, "values"))

    def schedule() -> None:
        if not window.winfo_exists():
            return
        if auto_refresh.get():
            refresh()
        window.after(1200, schedule)

    ttk.Checkbutton(header, text="Auto refresh", variable=auto_refresh, style="Panel.TCheckbutton").pack(side="right", padx=(8, 0))
    ttk.Button(header, text="Refresh now", command=refresh).pack(side="right")
    refresh()
    schedule()


# Install final inline-column and draggable-detach workflow.
# Save the base cell hit-test before replacing it with background-aware behaviour.
ClustarApp._get_phase_row_from_cell_base = ClustarApp._get_phase_row_from_cell
ClustarApp._ensure_inline_mapping_variables = _ensure_inline_mapping_variables
ClustarApp._add_inline_column_selector = _add_inline_column_selector
ClustarApp._build_sidebar = _build_sidebar_inline_columns
ClustarApp._select_excel_workbook = _select_excel_workbook_inline
ClustarApp._select_dat_folder = _select_dat_folder_inline
ClustarApp._load_phase_workbook_metadata = _load_phase_workbook_metadata
ClustarApp._on_phase_sheet_changed = _on_phase_sheet_changed
ClustarApp._apply_phase_mapping_from_sidebar = _apply_phase_mapping_from_sidebar
ClustarApp._prepare_editable_workbook = _prepare_editable_workbook_inline
ClustarApp._read_phase_excel_table = _read_phase_excel_table_inline
ClustarApp._prepare_phase_plot_data = _prepare_phase_plot_data_inline
ClustarApp._write_clusters_to_excel = _write_clusters_to_excel_inline
ClustarApp._select_performance_workbook = _select_performance_workbook_inline
ClustarApp._load_property_workbook_metadata = _load_property_workbook_metadata
ClustarApp._on_property_sheet_changed = _on_property_sheet_changed
ClustarApp._apply_property_mapping_from_sidebar = _apply_property_mapping_from_sidebar
ClustarApp._load_performance_workbook = _load_performance_workbook_inline
ClustarApp._update_phase_background_cluster_choices = _update_phase_background_cluster_choices
ClustarApp._background_cluster_value = _background_cluster_value
ClustarApp._redraw_phase_map = _redraw_phase_map_inline
ClustarApp._get_phase_row_from_cell = _get_phase_row_from_cell_inline
ClustarApp._get_nearest_phase_row_by_screen_distance = _get_nearest_phase_row_by_screen_distance_inline
ClustarApp._refresh_path_variables = _refresh_path_variables_inline
ClustarApp._load_project = _load_project_inline_after
ClustarApp._enable_alt_drag_detachable_views = _enable_alt_drag_detachable_views
ClustarApp._start_alt_detach_drag = _start_alt_detach_drag
ClustarApp._maybe_open_alt_detached_view = _maybe_open_alt_detached_view
ClustarApp._open_auto_detached_figure = _open_auto_detached_figure
ClustarApp._open_auto_detached_trace_table = _open_auto_detached_trace_table
ClustarApp.__init__ = _inline_init


# =========================================================
# Coordinate Refine Plugin launcher
# =========================================================
# The photo-assisted edge-correction plugin is kept as its own PySide6 module
# (coordination_refine_plugin.py) together with core.py and rectification.py.
# It is launched in a separate process so the Tk main application and the Qt
# plugin do not compete for the same GUI event loop.


def _plugin_process_command(argument: str) -> list[str]:
    if getattr(sys, "frozen", False):
        return [str(Path(sys.executable).resolve()), argument]
    return [str(Path(sys.executable).resolve()), str(Path(__file__).resolve()), argument]


def _plugin_process_cwd() -> str:
    return str(Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent)


def _coordinate_refine_plugin_command() -> list[str]:
    return _plugin_process_command(COORD_REFINE_PLUGIN_ARG)


def _excel_match_plugin_command() -> list[str]:
    return _plugin_process_command(EXCEL_MATCH_PLUGIN_ARG)


def _open_coordinate_refine_plugin(self: ClustarApp) -> None:
    try:
        subprocess.Popen(_coordinate_refine_plugin_command(), cwd=_plugin_process_cwd())
        self._set_status("Coordinate Refine Plugin launched in a separate window.")
    except Exception as error:
        self._show_message("Coordinate Refine Plugin", f"Could not launch the plugin:\n{error}", "error")


def _open_excel_match_plugin(self: ClustarApp) -> None:
    try:
        subprocess.Popen(_excel_match_plugin_command(), cwd=_plugin_process_cwd())
        self._set_status("Excel Coordinate Matching Plugin launched in a separate window.")
    except Exception as error:
        self._show_message("Excel Coordinate Matching Plugin", f"Could not launch the plugin:\n{error}", "error")


_PREVIOUS_BUILD_UI_COORD_REFINE_QT = ClustarApp._build_ui


def _build_ui_with_coordinate_refine_qt_plugin(self: ClustarApp) -> None:
    _PREVIOUS_BUILD_UI_COORD_REFINE_QT(self)
    try:
        header_candidates = self.root.grid_slaves(row=0, column=0)
        if header_candidates:
            header = header_candidates[0]
            header.columnconfigure(0, weight=0)
            header.columnconfigure(1, weight=0)
            header.columnconfigure(2, weight=0)
            header.columnconfigure(3, weight=1)
            self.coordinate_refine_button = ttk.Button(
                header,
                text="Coordinate Refine Plugin",
                command=self._open_coordinate_refine_plugin,
                width=24,
                style="Plugin.TButton",
            )
            self.coordinate_refine_button.grid(
                row=0, column=1, sticky="w", padx=(4, 0), pady=0
            )
            self.excel_match_button = ttk.Button(
                header,
                text="Excel Match Plugin",
                command=self._open_excel_match_plugin,
                width=22,
                style="Plugin.TButton",
            )
            self.excel_match_button.grid(
                row=0, column=2, sticky="w", padx=(6, 0), pady=0
            )
    except Exception:
        pass


ClustarApp._open_coordinate_refine_plugin = _open_coordinate_refine_plugin
ClustarApp._open_excel_match_plugin = _open_excel_match_plugin
ClustarApp._build_ui = _build_ui_with_coordinate_refine_qt_plugin




# =========================================================
# v1.33 refinements: phase boundary export and custom X/Y-axis display ranges
# =========================================================
# This layer is intentionally small and reversible. It keeps the compact UI and
# all existing XRD/property/lattice behavior, then adds phase-map plotting tools
# requested for manuscript figure preparation.


def _v131_ensure_phase_display_variables(self: ClustarApp) -> None:
    if getattr(self, "_v131_phase_display_variables_ready", False):
        return
    self._v131_phase_display_variables_ready = True
    self.phase_custom_x_range_var = tk.BooleanVar(master=self.root, value=False)
    self.phase_x_min_var = tk.StringVar(master=self.root, value="")
    self.phase_x_max_var = tk.StringVar(master=self.root, value="")
    self.phase_custom_y_range_var = tk.BooleanVar(master=self.root, value=False)
    self.phase_y_min_var = tk.StringVar(master=self.root, value="")
    self.phase_y_max_var = tk.StringVar(master=self.root, value="")


def _v131_parse_optional_float(text_value: str, label: str) -> float | None:
    text_value = str(text_value).strip()
    if not text_value:
        return None
    try:
        value = float(text_value)
    except Exception as error:
        raise ValueError(f"{label} must be a numeric value.") from error
    if not np.isfinite(value):
        raise ValueError(f"{label} must be finite.")
    return value


def _v131_phase_boundary_points(self: ClustarApp) -> pd.DataFrame:
    if self.data_df is None or self.data_df.empty:
        raise RuntimeError("Load and apply a phase mapping first.")
    data = self.data_df.copy()
    background_cluster = self._background_cluster_value() if hasattr(self, "_background_cluster_value") else None
    if background_cluster is not None:
        data = data[data["cluster"].astype(str) != str(background_cluster)].copy()
    data = data.dropna(subset=["x", "y"]).copy()
    if len(data) < 3:
        raise RuntimeError("At least three non-background phase points are required to define a boundary.")
    return data


def _v131_convex_hull(points: np.ndarray) -> np.ndarray:
    points = np.asarray(points, dtype=float)
    points = points[np.all(np.isfinite(points), axis=1)]
    if len(points) < 3:
        return points
    points = np.unique(points, axis=0)
    if len(points) < 3:
        return points
    order = np.lexsort((points[:, 1], points[:, 0]))
    pts = points[order]

    def cross(o, a, b):
        return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])

    lower = []
    for p in pts:
        while len(lower) >= 2 and cross(lower[-2], lower[-1], p) <= 0:
            lower.pop()
        lower.append(p)
    upper = []
    for p in pts[::-1]:
        while len(upper) >= 2 and cross(upper[-2], upper[-1], p) <= 0:
            upper.pop()
        upper.append(p)
    hull = np.asarray(lower[:-1] + upper[:-1], dtype=float)
    return hull


def _v131_export_phase_boundary(self: ClustarApp) -> None:
    try:
        data = self._v131_phase_boundary_points()
        coords = data[["x", "y"]].to_numpy(dtype=float)
        hull = self._v131_convex_hull(coords)
        if len(hull) < 3:
            raise RuntimeError("The non-background boundary could not be calculated from the current points.")
        closed = np.vstack([hull, hull[0]])
        boundary = pd.DataFrame({
            "boundary_index": np.arange(1, len(closed) + 1, dtype=int),
            "x_boundary": closed[:, 0],
            "y_boundary": closed[:, 1],
        })
        points = data[["x", "y", "cluster", "dat_filename"]].copy() if "dat_filename" in data.columns else data[["x", "y", "cluster"]].copy()
        metadata = pd.DataFrame([
            ("software", APP_NAME),
            ("source_phase_workbook", str(self.input_excel_file or "")),
            ("background_cluster_excluded", str(self._background_cluster_value() if hasattr(self, "_background_cluster_value") else None)),
            ("non_background_point_count", int(len(data))),
            ("boundary_point_count_closed", int(len(boundary))),
            ("method", "2D convex hull of currently loaded non-background phase points"),
            ("note", "The first boundary point is repeated at the end to form a closed curve for plotting."),
        ], columns=["parameter", "value"])
        default_name = "phase_non_background_boundary.xlsx"
        if self.save_excel_file is not None:
            default_name = f"{self.save_excel_file.stem}_non_background_boundary.xlsx"
            initial = str(self.save_excel_file.with_name(default_name))
        else:
            initial = default_name
        filename = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export non-background phase boundary",
            initialfile=Path(initial).name,
            initialdir=str(Path(initial).parent) if Path(initial).parent != Path('.') else None,
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx"), ("All files", "*.*")],
        )
        if not filename:
            return
        output = Path(filename)
        if output.suffix.lower() != ".xlsx":
            output = output.with_suffix(".xlsx")
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            boundary.to_excel(writer, sheet_name="Boundary", index=False)
            points.to_excel(writer, sheet_name="NonBackgroundPoints", index=False)
            metadata.to_excel(writer, sheet_name="Metadata", index=False)
        self._set_status(f"Exported non-background phase boundary to {output.name}.")
    except Exception as error:
        self._show_message("Boundary export failed", str(error), "error")


_PREVIOUS_V131_BUILD_SIDEBAR = ClustarApp._build_sidebar
_PREVIOUS_V131_REDRAW_PHASE_MAP = ClustarApp._redraw_phase_map
_PREVIOUS_V131_LOAD_PROJECT = ClustarApp._load_project


def _v131_build_sidebar(self: ClustarApp, parent: ttk.Frame) -> None:
    self._v131_ensure_phase_display_variables()
    _PREVIOUS_V131_BUILD_SIDEBAR(self, parent)
    display = ttk.Labelframe(parent, text=" Phase display / figure export ", padding=5)
    try:
        next_row = max((int(child.grid_info().get("row", 0)) for child in parent.winfo_children()), default=-1) + 1
    except Exception:
        next_row = 999
    display.grid(row=next_row, column=0, sticky="ew", pady=(5, 0))
    display.columnconfigure(1, weight=1)

    ttk.Checkbutton(
        display,
        text="Use custom phase-map X range",
        variable=self.phase_custom_x_range_var,
        style="Panel.TCheckbutton",
        command=lambda: self._redraw_phase_map(preserve_view=False),
    ).grid(row=0, column=0, columnspan=2, sticky="w")
    ttk.Label(display, text="X min", style="Panel.TLabel").grid(row=1, column=0, sticky="w", pady=(3, 0))
    xmin_entry = ttk.Entry(display, textvariable=self.phase_x_min_var, width=12)
    xmin_entry.grid(row=1, column=1, sticky="ew", padx=(6, 0), pady=(3, 0))
    ttk.Label(display, text="X max", style="Panel.TLabel").grid(row=2, column=0, sticky="w", pady=(3, 0))
    xmax_entry = ttk.Entry(display, textvariable=self.phase_x_max_var, width=12)
    xmax_entry.grid(row=2, column=1, sticky="ew", padx=(6, 0), pady=(3, 0))

    ttk.Checkbutton(
        display,
        text="Use custom phase-map Y range",
        variable=self.phase_custom_y_range_var,
        style="Panel.TCheckbutton",
        command=lambda: self._redraw_phase_map(preserve_view=False),
    ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(5, 0))
    ttk.Label(display, text="Y min", style="Panel.TLabel").grid(row=4, column=0, sticky="w", pady=(3, 0))
    ymin_entry = ttk.Entry(display, textvariable=self.phase_y_min_var, width=12)
    ymin_entry.grid(row=4, column=1, sticky="ew", padx=(6, 0), pady=(3, 0))
    ttk.Label(display, text="Y max", style="Panel.TLabel").grid(row=5, column=0, sticky="w", pady=(3, 0))
    ymax_entry = ttk.Entry(display, textvariable=self.phase_y_max_var, width=12)
    ymax_entry.grid(row=5, column=1, sticky="ew", padx=(6, 0), pady=(3, 0))
    for entry in (xmin_entry, xmax_entry, ymin_entry, ymax_entry):
        entry.bind("<Return>", lambda _event=None: self._redraw_phase_map(preserve_view=False))
        entry.bind("<FocusOut>", lambda _event=None: self._redraw_phase_map(preserve_view=False), add="+")
    buttons = ttk.Frame(display, style="Panel.TFrame")
    buttons.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(5, 0))
    buttons.columnconfigure(0, weight=1)
    buttons.columnconfigure(1, weight=1)
    ttk.Button(buttons, text="Apply X/Y range", command=lambda: self._redraw_phase_map(preserve_view=False)).grid(row=0, column=0, sticky="ew", padx=(0, 3))
    ttk.Button(buttons, text="Export boundary", command=self._v131_export_phase_boundary).grid(row=0, column=1, sticky="ew", padx=(3, 0))


def _v131_redraw_phase_map(self: ClustarApp, preserve_view: bool = True) -> None:
    _PREVIOUS_V131_REDRAW_PHASE_MAP(self, preserve_view=preserve_view)
    try:
        self._v131_ensure_phase_display_variables()
        redraw_needed = False
        if bool(self.phase_custom_x_range_var.get()):
            xmin = _v131_parse_optional_float(self.phase_x_min_var.get(), "X min")
            xmax = _v131_parse_optional_float(self.phase_x_max_var.get(), "X max")
            if xmin is not None and xmax is not None:
                if xmin >= xmax:
                    raise ValueError("X min must be smaller than X max.")
                self.phase_ax.set_xlim(xmin, xmax)
                redraw_needed = True
        if bool(self.phase_custom_y_range_var.get()):
            ymin = _v131_parse_optional_float(self.phase_y_min_var.get(), "Y min")
            ymax = _v131_parse_optional_float(self.phase_y_max_var.get(), "Y max")
            if ymin is not None and ymax is not None:
                if ymin >= ymax:
                    raise ValueError("Y min must be smaller than Y max.")
                self.phase_ax.set_ylim(ymin, ymax)
                redraw_needed = True
        if redraw_needed:
            self.phase_canvas.draw_idle()
    except Exception as error:
        self.status_var.set(f"Custom phase-map X/Y range ignored: {error}")


def _v131_load_project(self: ClustarApp) -> None:
    _PREVIOUS_V131_LOAD_PROJECT(self)
    try:
        self._v131_ensure_phase_display_variables()
        if self.project_loaded and self.data_df is not None:
            if not bool(self.phase_custom_x_range_var.get()):
                xmin = float(pd.to_numeric(self.data_df["x"], errors="coerce").min())
                xmax = float(pd.to_numeric(self.data_df["x"], errors="coerce").max())
                if np.isfinite(xmin) and np.isfinite(xmax):
                    self.phase_x_min_var.set(f"{xmin:.8g}")
                    self.phase_x_max_var.set(f"{xmax:.8g}")
            if not bool(self.phase_custom_y_range_var.get()):
                ymin = float(pd.to_numeric(self.data_df["y"], errors="coerce").min())
                ymax = float(pd.to_numeric(self.data_df["y"], errors="coerce").max())
                if np.isfinite(ymin) and np.isfinite(ymax):
                    self.phase_y_min_var.set(f"{ymin:.8g}")
                    self.phase_y_max_var.set(f"{ymax:.8g}")
    except Exception:
        pass


ClustarApp._v131_ensure_phase_display_variables = _v131_ensure_phase_display_variables
ClustarApp._v131_convex_hull = staticmethod(_v131_convex_hull)
ClustarApp._v131_phase_boundary_points = _v131_phase_boundary_points
ClustarApp._v131_export_phase_boundary = _v131_export_phase_boundary
ClustarApp._build_sidebar = _v131_build_sidebar
ClustarApp._redraw_phase_map = _v131_redraw_phase_map
ClustarApp._load_project = _v131_load_project


# =========================================================
# Program entry point
# =========================================================

def _run_coordinate_refine_plugin_entrypoint() -> int:
    # Imported only when the plugin process is requested. This keeps normal
    # Phadora-A startup independent from PySide6 initialization.
    from coordination_refine_plugin import main as plugin_main
    return int(plugin_main())


def _run_excel_match_plugin_entrypoint() -> int:
    from excel_coordinate_match_plugin import main as plugin_main
    return int(plugin_main())


if __name__ == "__main__":
    if COORD_REFINE_PLUGIN_ARG in sys.argv:
        raise SystemExit(_run_coordinate_refine_plugin_entrypoint())
    if EXCEL_MATCH_PLUGIN_ARG in sys.argv:
        raise SystemExit(_run_excel_match_plugin_entrypoint())
    app = ClustarApp()
    app.run()
