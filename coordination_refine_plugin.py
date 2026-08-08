# -*- coding: utf-8 -*-
"""English-only UI for photo-assisted thin-film edge correction."""

from __future__ import annotations

import sys
import traceback
from pathlib import Path
from typing import Any, Optional

import numpy as np
import pandas as pd

from PySide6.QtCore import Qt, QSignalBlocker
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QSplitter,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.backends.backend_qtagg import NavigationToolbar2QT
from matplotlib.figure import Figure
from matplotlib.transforms import Affine2D

from core import (
    CorrectionResult,
    CutLine,
    NO_BACKGROUND_TOKEN,
    is_no_background_selection,
    auto_find_column,
    center_keep_sign,
    correct_x_by_row_custom_edge,
    custom_boundary_polygon,
    line_circle_chord,
    normalize_label,
)
from rectification import (
    ImageRectificationDialog,
    load_image_rgba,
    save_image_rgba,
)


class MapCanvas(FigureCanvasQTAgg):
    def __init__(self, parent: Optional[QWidget] = None):
        self.figure = Figure(figsize=(6, 6), dpi=100)
        self.ax = self.figure.add_subplot(111)
        super().__init__(self.figure)

        self.setParent(parent)
        self.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Expanding,
        )
        self.updateGeometry()


class ThinFilmPhotoEdgeWindow(QMainWindow):
    HANDLE_HIT_DISTANCE_PX = 14.0

    def __init__(self):
        super().__init__()

        self.setWindowTitle(
            "Coordinate Refine Plugin — Phandora-A v1.31"
        )
        self.resize(1700, 980)

        self.input_path: Optional[Path] = None
        self.excel_file: Optional[pd.ExcelFile] = None
        self.df: Optional[pd.DataFrame] = None
        self.result: Optional[CorrectionResult] = None

        self.cluster_codes: Optional[np.ndarray] = None
        self.cluster_names: list[str] = []

        self.cut_lines: list[CutLine] = []

        self.reference_image_path: Optional[Path] = None
        self.reference_image_raw: Optional[np.ndarray] = None
        self.reference_image_display: Optional[np.ndarray] = None
        self.reference_image_anchor: tuple[float, float] = (0.0, 0.0)
        self.reference_rectification_metadata: dict[str, Any] = {}

        self.interaction_mode = "normal"
        self.drag_mode: Optional[str] = None
        self.line_start: Optional[tuple[float, float]] = None
        self.line_current: Optional[tuple[float, float]] = None

        self.image_drag_start: Optional[tuple[float, float]] = None
        self.image_drag_origin: Optional[tuple[float, float]] = None

        self._updating_widgets = False

        self._build_ui()
        self._connect_plot_events()

        self.setStatusBar(QStatusBar())
        self.statusBar().showMessage(
            "Load mapping data to begin."
        )

    # --------------------------------------------------------
    # UI construction
    # --------------------------------------------------------

    def _build_ui(self) -> None:
        root = QWidget()
        self.setCentralWidget(root)

        root_layout = QHBoxLayout(root)
        root_layout.setContentsMargins(6, 6, 6, 6)

        main_splitter = QSplitter(Qt.Orientation.Horizontal)
        root_layout.addWidget(main_splitter)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setMinimumWidth(360)
        scroll.setMaximumWidth(520)
        scroll.setSizePolicy(
            QSizePolicy.Policy.Preferred,
            QSizePolicy.Policy.Expanding,
        )

        sidebar = QWidget()
        sidebar.setMinimumWidth(340)
        sidebar.setSizePolicy(
            QSizePolicy.Policy.Preferred,
            QSizePolicy.Policy.Expanding,
        )
        self.sidebar_layout = QVBoxLayout(sidebar)
        self.sidebar_layout.setContentsMargins(8, 8, 8, 8)
        self.sidebar_layout.setSpacing(8)
        scroll.setWidget(sidebar)

        self._build_file_group()
        self._build_column_group()
        self._build_photo_group()
        self._build_circle_group()
        self._build_cut_group()
        self._build_origin_rotation_group()
        self._build_correction_group()
        self._build_action_group()

        self.sidebar_layout.addStretch(1)
        main_splitter.addWidget(scroll)

        plot_splitter = QSplitter(Qt.Orientation.Horizontal)

        original_widget = QWidget()
        original_layout = QVBoxLayout(original_widget)
        original_layout.setContentsMargins(0, 0, 0, 0)

        original_label = QLabel(
            "Original map: photograph at the back, mapping points above it, "
            "dashed full circle, straight cuts, and final target boundary"
        )
        original_label.setWordWrap(True)
        original_layout.addWidget(original_label)

        self.original_canvas = MapCanvas()
        self.original_toolbar = NavigationToolbar2QT(
            self.original_canvas,
            self,
        )
        original_layout.addWidget(self.original_toolbar)
        original_layout.addWidget(self.original_canvas, 1)

        corrected_widget = QWidget()
        corrected_layout = QVBoxLayout(corrected_widget)
        corrected_layout.setContentsMargins(0, 0, 0, 0)

        corrected_label = QLabel(
            "Corrected preview: Y remains unchanged and X is remapped row by row"
        )
        corrected_label.setWordWrap(True)
        corrected_layout.addWidget(corrected_label)

        self.corrected_canvas = MapCanvas()
        self.corrected_toolbar = NavigationToolbar2QT(
            self.corrected_canvas,
            self,
        )
        corrected_layout.addWidget(self.corrected_toolbar)
        corrected_layout.addWidget(self.corrected_canvas, 1)

        plot_splitter.addWidget(original_widget)
        plot_splitter.addWidget(corrected_widget)
        plot_splitter.setStretchFactor(0, 1)
        plot_splitter.setStretchFactor(1, 1)

        main_splitter.addWidget(plot_splitter)
        main_splitter.setStretchFactor(0, 0)
        main_splitter.setStretchFactor(1, 1)

    def _build_file_group(self) -> None:
        group = QGroupBox("1. Mapping Data")
        layout = QVBoxLayout(group)

        self.load_data_button = QPushButton("Load Excel / CSV")
        self.load_data_button.clicked.connect(
            self.choose_input_file
        )
        layout.addWidget(self.load_data_button)

        self.file_label = QLabel("No mapping file loaded")
        self.file_label.setWordWrap(True)
        self.file_label.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        layout.addWidget(self.file_label)

        form = QFormLayout()
        self.sheet_combo = QComboBox()
        self.sheet_combo.currentIndexChanged.connect(
            self.on_sheet_changed
        )
        form.addRow("Worksheet", self.sheet_combo)
        layout.addLayout(form)

        self.sidebar_layout.addWidget(group)

    def _build_column_group(self) -> None:
        group = QGroupBox("2. Columns and Background")
        form = QFormLayout(group)

        self.x_combo = QComboBox()
        self.y_combo = QComboBox()
        self.cluster_combo = QComboBox()
        self.background_combo = QComboBox()

        self.x_combo.currentIndexChanged.connect(
            self.on_data_setting_changed
        )
        self.y_combo.currentIndexChanged.connect(
            self.on_data_setting_changed
        )
        self.cluster_combo.currentIndexChanged.connect(
            self.on_cluster_column_changed
        )
        self.background_combo.currentIndexChanged.connect(
            self.on_background_changed
        )

        form.addRow("X column", self.x_combo)
        form.addRow("Y column", self.y_combo)
        form.addRow("Cluster / Phase column", self.cluster_combo)
        form.addRow("Background cluster", self.background_combo)

        self.hide_background_check = QCheckBox(
            "Hide background in preview"
        )
        self.hide_background_check.stateChanged.connect(
            self.refresh_plots
        )
        form.addRow(self.hide_background_check)

        self.point_opacity_spin = QSpinBox()
        self.point_opacity_spin.setRange(5, 100)
        self.point_opacity_spin.setValue(88)
        self.point_opacity_spin.valueChanged.connect(
            self.refresh_plots
        )
        form.addRow("Point opacity (%)", self.point_opacity_spin)

        self.sidebar_layout.addWidget(group)

    def _build_photo_group(self) -> None:
        group = QGroupBox("3. Reference Photograph")
        layout = QVBoxLayout(group)

        row = QHBoxLayout()

        self.load_image_button = QPushButton("Load Reference Image")
        self.load_image_button.clicked.connect(
            self.choose_reference_image
        )
        row.addWidget(self.load_image_button)

        self.remove_image_button = QPushButton("Remove Image")
        self.remove_image_button.clicked.connect(
            self.remove_reference_image
        )
        row.addWidget(self.remove_image_button)

        layout.addLayout(row)

        self.image_label = QLabel("No reference image loaded")
        self.image_label.setWordWrap(True)
        self.image_label.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        layout.addWidget(self.image_label)

        rectification_row = QHBoxLayout()

        self.rectify_image_button = QPushButton(
            "Rectify / Calibrate Image"
        )
        self.rectify_image_button.clicked.connect(
            self.open_rectification_dialog
        )
        rectification_row.addWidget(self.rectify_image_button)

        self.save_rectified_button = QPushButton(
            "Save Rectified Image"
        )
        self.save_rectified_button.clicked.connect(
            self.save_rectified_image
        )
        rectification_row.addWidget(self.save_rectified_button)

        layout.addLayout(rectification_row)

        self.show_image_check = QCheckBox("Show reference image")
        self.show_image_check.setChecked(True)
        self.show_image_check.stateChanged.connect(
            self.refresh_plots
        )
        layout.addWidget(self.show_image_check)

        self.lock_image_check = QCheckBox("Lock image transform")
        self.lock_image_check.stateChanged.connect(
            self.on_image_lock_changed
        )
        layout.addWidget(self.lock_image_check)

        self.move_image_button = QPushButton("Move Image by Drag")
        self.move_image_button.setCheckable(True)
        self.move_image_button.toggled.connect(
            self.on_move_image_mode_toggled
        )
        layout.addWidget(self.move_image_button)

        form = QFormLayout()

        self.image_center_x_spin = self._make_double_spin()
        self.image_center_y_spin = self._make_double_spin()
        self.image_scale_spin = self._make_double_spin(
            minimum=1e-9,
            maximum=1e9,
            value=1.0,
            decimals=9,
        )
        self.image_rotation_spin = self._make_double_spin(
            minimum=-3600.0,
            maximum=3600.0,
            value=0.0,
            decimals=4,
        )

        self.image_opacity_spin = QSpinBox()
        self.image_opacity_spin.setRange(0, 100)
        self.image_opacity_spin.setValue(45)

        for widget in [
            self.image_center_x_spin,
            self.image_center_y_spin,
            self.image_scale_spin,
            self.image_rotation_spin,
        ]:
            widget.valueChanged.connect(
                self.on_image_transform_changed
            )

        self.image_opacity_spin.valueChanged.connect(
            self.on_image_transform_changed
        )

        form.addRow("Image center X", self.image_center_x_spin)
        form.addRow("Image center Y", self.image_center_y_spin)
        form.addRow("Image scale (units/pixel)", self.image_scale_spin)
        form.addRow("Image rotation (deg)", self.image_rotation_spin)
        form.addRow("Image opacity (%)", self.image_opacity_spin)

        layout.addLayout(form)

        reset_row = QHBoxLayout()

        self.reset_image_transform_button = QPushButton(
            "Reset Overlay Transform"
        )
        self.reset_image_transform_button.clicked.connect(
            self.reset_image_transform
        )
        reset_row.addWidget(self.reset_image_transform_button)

        self.align_image_to_circle_button = QPushButton(
            "Align Image Anchor to Circle"
        )
        self.align_image_to_circle_button.clicked.connect(
            self.align_image_anchor_to_circle
        )
        reset_row.addWidget(self.align_image_to_circle_button)

        layout.addLayout(reset_row)

        note = QLabel(
            "Aspect ratio is always locked. In Move Image mode, drag the "
            "photograph to translate it. Use the mouse wheel to scale it; "
            "hold Shift while scrolling to rotate it."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color: #555;")
        layout.addWidget(note)

        self.sidebar_layout.addWidget(group)

    def _build_circle_group(self) -> None:
        group = QGroupBox("4. Ideal Circle")
        layout = QVBoxLayout(group)
        form = QFormLayout()

        self.center_x_spin = self._make_double_spin()
        self.center_y_spin = self._make_double_spin()
        self.radius_spin = self._make_double_spin(
            minimum=1e-6,
            maximum=1e9,
            value=50.0,
        )

        self.center_x_spin.valueChanged.connect(
            self.on_circle_widget_changed
        )
        self.center_y_spin.valueChanged.connect(
            self.on_circle_widget_changed
        )
        self.radius_spin.valueChanged.connect(
            self.on_circle_widget_changed
        )

        form.addRow("Center X", self.center_x_spin)
        form.addRow("Center Y", self.center_y_spin)
        form.addRow("Radius", self.radius_spin)
        layout.addLayout(form)

        row = QHBoxLayout()

        self.set_center_button = QPushButton(
            "Set Center by Click"
        )
        self.set_center_button.setCheckable(True)
        self.set_center_button.toggled.connect(
            self.on_set_center_mode_toggled
        )
        row.addWidget(self.set_center_button)

        self.auto_circle_button = QPushButton(
            "Initialize from Film"
        )
        self.auto_circle_button.clicked.connect(
            self.auto_initialize_circle
        )
        row.addWidget(self.auto_circle_button)

        layout.addLayout(row)

        hint = QLabel(
            "Normal mode: drag the center cross to move the circle; drag "
            "the white handle to change radius; use the mouse wheel for "
            "fine radius adjustment."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #555;")
        layout.addWidget(hint)

        self.sidebar_layout.addWidget(group)

    def _build_cut_group(self) -> None:
        group = QGroupBox("5. Straight Cut Edges")
        layout = QVBoxLayout(group)

        self.draw_cut_button = QPushButton(
            "Draw Straight Cut"
        )
        self.draw_cut_button.setCheckable(True)
        self.draw_cut_button.toggled.connect(
            self.on_draw_cut_mode_toggled
        )
        layout.addWidget(self.draw_cut_button)

        instructions = QLabel(
            "Click and drag across the dashed circle. The segment between "
            "the two circle intersections becomes a perfect straight edge. "
            "The side containing the circle center is retained."
        )
        instructions.setWordWrap(True)
        instructions.setStyleSheet("color: #555;")
        layout.addWidget(instructions)

        self.cut_list = QListWidget()
        self.cut_list.setMinimumHeight(110)
        layout.addWidget(self.cut_list)

        row = QHBoxLayout()

        self.delete_cut_button = QPushButton(
            "Delete Selected"
        )
        self.delete_cut_button.clicked.connect(
            self.delete_selected_cut
        )
        row.addWidget(self.delete_cut_button)

        self.undo_cut_button = QPushButton("Undo Last")
        self.undo_cut_button.clicked.connect(
            self.undo_last_cut
        )
        row.addWidget(self.undo_cut_button)

        self.clear_cuts_button = QPushButton("Clear All")
        self.clear_cuts_button.clicked.connect(
            self.clear_all_cuts
        )
        row.addWidget(self.clear_cuts_button)

        layout.addLayout(row)
        self.sidebar_layout.addWidget(group)

    def _build_origin_rotation_group(self) -> None:
        group = QGroupBox("6. Origin Shift and Rotation")
        layout = QVBoxLayout(group)

        self.enable_origin_rotation_check = QCheckBox(
            "Shift selected origin to (0, 0) and rotate film points"
        )
        self.enable_origin_rotation_check.setChecked(False)
        self.enable_origin_rotation_check.stateChanged.connect(
            self.preview_correction
        )
        layout.addWidget(self.enable_origin_rotation_check)

        self.skip_shape_correction_check = QCheckBox(
            "Rotation-only mode: skip circle / straight-cut fitting"
        )
        self.skip_shape_correction_check.setChecked(False)
        self.skip_shape_correction_check.stateChanged.connect(
            self.on_skip_shape_mode_changed
        )
        layout.addWidget(self.skip_shape_correction_check)

        form = QFormLayout()
        self.origin_x_spin = self._make_double_spin(
            minimum=-1e12,
            maximum=1e12,
            value=0.0,
            decimals=9,
        )
        self.origin_y_spin = self._make_double_spin(
            minimum=-1e12,
            maximum=1e12,
            value=0.0,
            decimals=9,
        )
        self.rotation_angle_spin = self._make_double_spin(
            minimum=-3600.0,
            maximum=3600.0,
            value=0.0,
            decimals=4,
        )

        for widget in [
            self.origin_x_spin,
            self.origin_y_spin,
            self.rotation_angle_spin,
        ]:
            widget.valueChanged.connect(self.preview_correction)

        form.addRow("Origin X", self.origin_x_spin)
        form.addRow("Origin Y", self.origin_y_spin)
        form.addRow("Rotation angle (deg)", self.rotation_angle_spin)
        layout.addLayout(form)

        row = QHBoxLayout()
        self.use_circle_center_origin_button = QPushButton(
            "Use Circle Center"
        )
        self.use_circle_center_origin_button.clicked.connect(
            self.use_circle_center_as_origin
        )
        row.addWidget(self.use_circle_center_origin_button)

        self.use_film_centroid_origin_button = QPushButton(
            "Use Film Centroid"
        )
        self.use_film_centroid_origin_button.clicked.connect(
            self.use_film_centroid_as_origin
        )
        row.addWidget(self.use_film_centroid_origin_button)
        layout.addLayout(row)

        note = QLabel(
            "In rotation-only mode, the loaded coordinates are shifted and rotated directly. "
            "Otherwise, row-wise correction is calculated first, then the selected origin is translated to (0, 0). "
            "Non-background points are then rotated around (0, 0). If No background is "
            "selected, all finite points are treated as film points."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color: #555;")
        layout.addWidget(note)

        self.sidebar_layout.addWidget(group)

    def _build_correction_group(self) -> None:
        group = QGroupBox("7. Row-wise X Correction")
        layout = QVBoxLayout(group)
        form = QFormLayout()

        self.use_y_tolerance_check = QCheckBox(
            "Use Y-row tolerance"
        )
        self.use_y_tolerance_check.stateChanged.connect(
            self.on_tolerance_mode_changed
        )
        form.addRow(self.use_y_tolerance_check)

        self.y_tolerance_spin = self._make_double_spin(
            minimum=1e-12,
            maximum=1e9,
            value=0.01,
            decimals=10,
        )
        self.y_tolerance_spin.setEnabled(False)
        self.y_tolerance_spin.valueChanged.connect(
            self.on_data_setting_changed
        )
        form.addRow("Y-row tolerance", self.y_tolerance_spin)

        self.y_decimals_spin = QSpinBox()
        self.y_decimals_spin.setRange(0, 12)
        self.y_decimals_spin.setValue(6)
        self.y_decimals_spin.valueChanged.connect(
            self.on_data_setting_changed
        )
        form.addRow("Y decimal places", self.y_decimals_spin)

        layout.addLayout(form)

        self.transform_background_check = QCheckBox(
            "Transform background points in valid film rows"
        )
        self.transform_background_check.setChecked(True)
        self.transform_background_check.stateChanged.connect(
            self.preview_correction
        )
        layout.addWidget(self.transform_background_check)

        note = QLabel(
            "Y coordinates are never changed. A film row can only be "
            "corrected if the target geometry has a horizontal interval "
            "at the same Y coordinate."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color: #555;")
        layout.addWidget(note)

        self.sidebar_layout.addWidget(group)

    def _build_action_group(self) -> None:
        group = QGroupBox("8. Preview and Export")
        layout = QVBoxLayout(group)

        self.preview_button = QPushButton(
            "Update Corrected Preview"
        )
        self.preview_button.clicked.connect(
            self.preview_correction
        )
        layout.addWidget(self.preview_button)

        self.export_button = QPushButton(
            "Export Corrected Excel"
        )
        self.export_button.clicked.connect(
            self.export_result
        )
        layout.addWidget(self.export_button)

        self.diagnostics_label = QLabel(
            "No correction has been calculated."
        )
        self.diagnostics_label.setWordWrap(True)
        self.diagnostics_label.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        layout.addWidget(self.diagnostics_label)

        self.sidebar_layout.addWidget(group)

    def _make_double_spin(
        self,
        minimum: float = -1e9,
        maximum: float = 1e9,
        value: float = 0.0,
        decimals: int = 6,
    ) -> QDoubleSpinBox:
        spin = QDoubleSpinBox()
        spin.setRange(minimum, maximum)
        spin.setDecimals(decimals)
        spin.setValue(value)
        spin.setKeyboardTracking(False)
        spin.setSingleStep(1.0)
        return spin

    # --------------------------------------------------------
    # Mapping data loading
    # --------------------------------------------------------

    def choose_input_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Mapping Data",
            "",
            (
                "Data files (*.xlsx *.xlsm *.xls *.csv);;"
                "Excel files (*.xlsx *.xlsm *.xls);;"
                "CSV files (*.csv);;"
                "All files (*.*)"
            ),
        )

        if not path:
            return

        try:
            self.load_input_file(Path(path))
        except Exception as exc:
            self.show_error("Load Failed", exc)

    def load_input_file(self, path: Path) -> None:
        self.input_path = path
        self.file_label.setText(str(path))

        self.cut_lines.clear()
        self.update_cut_list()

        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()

        suffix = path.suffix.lower()

        if suffix == ".csv":
            self.excel_file = None
            self.sheet_combo.addItem("CSV")
            self.sheet_combo.setEnabled(False)
            self.sheet_combo.blockSignals(False)

            self.df = pd.read_csv(path)
            self.after_dataframe_loaded()
            return

        if suffix not in {".xlsx", ".xlsm", ".xls"}:
            self.sheet_combo.blockSignals(False)
            raise ValueError(
                "Only Excel and CSV files are supported."
            )

        self.excel_file = pd.ExcelFile(path)
        self.sheet_combo.addItems(
            self.excel_file.sheet_names
        )
        self.sheet_combo.setEnabled(True)
        self.sheet_combo.blockSignals(False)

        self.load_current_sheet()

    def on_sheet_changed(self) -> None:
        if self.excel_file is None:
            return

        try:
            self.load_current_sheet()
        except Exception as exc:
            self.show_error(
                "Worksheet Read Failed",
                exc,
            )

    def load_current_sheet(self) -> None:
        if (
            self.input_path is None
            or self.excel_file is None
        ):
            return

        sheet = self.sheet_combo.currentText()
        self.df = pd.read_excel(
            self.input_path,
            sheet_name=sheet,
        )

        self.after_dataframe_loaded()

    def after_dataframe_loaded(self) -> None:
        if self.df is None:
            return

        self.df.columns = [
            str(column)
            for column in self.df.columns
        ]

        columns = list(self.df.columns)

        if not columns:
            raise ValueError(
                "The selected table has no columns."
            )

        for combo in [
            self.x_combo,
            self.y_combo,
            self.cluster_combo,
        ]:
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(columns)
            combo.blockSignals(False)

        self.set_combo_text(
            self.x_combo,
            auto_find_column(columns, "x")
            or columns[0],
        )
        self.set_combo_text(
            self.y_combo,
            auto_find_column(columns, "y")
            or columns[min(1, len(columns) - 1)],
        )
        self.set_combo_text(
            self.cluster_combo,
            auto_find_column(columns, "cluster")
            or columns[-1],
        )

        self.populate_background_values()
        self.auto_initialize_circle()

        if self.reference_image_display is not None:
            self.align_image_anchor_to_circle()

        self.refresh_plots()
        self.preview_correction()

        self.statusBar().showMessage(
            f"Loaded {len(self.df)} rows and "
            f"{len(columns)} columns."
        )

    def set_combo_text(
        self,
        combo: QComboBox,
        text: str,
    ) -> None:
        index = combo.findText(text)
        if index >= 0:
            combo.setCurrentIndex(index)

    def populate_background_values(self) -> None:
        if self.df is None:
            return

        cluster_col = self.cluster_combo.currentText()

        if (
            not cluster_col
            or cluster_col not in self.df.columns
        ):
            return

        counts = self.df[
            cluster_col
        ].value_counts(dropna=False)

        self.background_combo.blockSignals(True)
        self.background_combo.clear()
        self.background_combo.addItem("No background", userData=NO_BACKGROUND_TOKEN)

        for value, count in counts.items():
            display_value = (
                "NaN"
                if pd.isna(value)
                else str(value)
            )

            self.background_combo.addItem(
                f"{display_value} ({int(count)} points)",
                userData=value,
            )

        if self.background_combo.count() > 0:
            self.background_combo.setCurrentIndex(0)

        self.background_combo.blockSignals(False)

    def selected_background_value(self) -> Any:
        return self.background_combo.currentData()

    def current_columns(
        self,
    ) -> tuple[str, str, str]:
        return (
            self.x_combo.currentText(),
            self.y_combo.currentText(),
            self.cluster_combo.currentText(),
        )

    # --------------------------------------------------------
    # Reference photograph
    # --------------------------------------------------------

    def choose_reference_image(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Reference Photograph",
            "",
            (
                "Image files (*.png *.jpg *.jpeg *.bmp *.tif *.tiff);;"
                "All files (*.*)"
            ),
        )

        if not path:
            return

        try:
            image_path = Path(path)
            image_rgba = load_image_rgba(image_path)

            self.reference_image_path = image_path
            self.reference_image_raw = image_rgba
            self.reference_image_display = image_rgba.copy()

            height, width = image_rgba.shape[:2]
            self.reference_image_anchor = (
                0.5 * (width - 1),
                0.5 * (height - 1),
            )
            self.reference_rectification_metadata = {
                "mode": "unrectified_loaded_image",
                "output_width_px": width,
                "output_height_px": height,
            }

            self.image_label.setText(str(image_path))
            self.show_image_check.setChecked(True)

            self.reset_image_transform()
            self.refresh_plots()

        except Exception as exc:
            self.show_error(
                "Image Load Failed",
                exc,
            )

    def remove_reference_image(self) -> None:
        self.reference_image_path = None
        self.reference_image_raw = None
        self.reference_image_display = None
        self.reference_image_anchor = (0.0, 0.0)
        self.reference_rectification_metadata = {}
        self.image_label.setText(
            "No reference image loaded"
        )
        self.set_interaction_mode("normal")
        self.refresh_plots()

    def open_rectification_dialog(self) -> None:
        if self.reference_image_raw is None:
            QMessageBox.warning(
                self,
                "No Reference Image",
                "Load a reference photograph first.",
            )
            return

        dialog = ImageRectificationDialog(
            self.reference_image_raw,
            self,
        )

        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        try:
            result = dialog.result_data()

            self.reference_image_display = (
                result.image_rgba
            )
            self.reference_image_anchor = (
                result.anchor_pixel
            )
            self.reference_rectification_metadata = (
                dict(result.metadata)
            )

            self._updating_widgets = True
            try:
                if result.units_per_pixel is not None:
                    with QSignalBlocker(
                        self.image_scale_spin
                    ):
                        self.image_scale_spin.setValue(
                            result.units_per_pixel
                        )

                with QSignalBlocker(
                    self.image_rotation_spin
                ):
                    self.image_rotation_spin.setValue(0.0)
            finally:
                self._updating_widgets = False

            self.align_image_anchor_to_circle()
            self.show_image_check.setChecked(True)

            mode = result.metadata.get(
                "mode",
                "unknown",
            )

            self.image_label.setText(
                f"{self.reference_image_path}\n"
                f"Rectification: {mode}"
            )

            self.refresh_plots()

        except Exception as exc:
            self.show_error(
                "Rectification Apply Failed",
                exc,
            )

    def save_rectified_image(self) -> None:
        if self.reference_image_display is None:
            QMessageBox.warning(
                self,
                "No Rectified Image",
                "Load and rectify a reference image first.",
            )
            return

        default_name = (
            f"{self.reference_image_path.stem}_rectified.png"
            if self.reference_image_path is not None
            else "rectified_reference.png"
        )

        path, _ = QFileDialog.getSaveFileName(
            self,
            "Save Rectified Image",
            default_name,
            "PNG image (*.png)",
        )

        if not path:
            return

        output = Path(path)

        if output.suffix.lower() != ".png":
            output = output.with_suffix(".png")

        try:
            save_image_rgba(
                output,
                self.reference_image_display,
            )

            QMessageBox.information(
                self,
                "Image Saved",
                f"Saved to:\n{output}",
            )

        except Exception as exc:
            self.show_error(
                "Image Save Failed",
                exc,
            )

    def reset_image_transform(self) -> None:
        self._updating_widgets = True

        try:
            with QSignalBlocker(
                self.image_rotation_spin
            ):
                self.image_rotation_spin.setValue(0.0)

            with QSignalBlocker(
                self.image_opacity_spin
            ):
                self.image_opacity_spin.setValue(45)

            if self.df is not None:
                with QSignalBlocker(
                    self.image_center_x_spin
                ):
                    self.image_center_x_spin.setValue(
                        self.center_x_spin.value()
                    )

                with QSignalBlocker(
                    self.image_center_y_spin
                ):
                    self.image_center_y_spin.setValue(
                        self.center_y_spin.value()
                    )

                if self.reference_image_display is not None:
                    stored_scale = self.reference_rectification_metadata.get(
                        "units_per_pixel"
                    )

                    if stored_scale is not None:
                        recommended_scale = float(stored_scale)
                    else:
                        height, width = (
                            self.reference_image_display.shape[:2]
                        )
                        diameter_px = max(min(width, height), 1)
                        recommended_scale = (
                            2.0
                            * self.radius_spin.value()
                            / diameter_px
                        )

                    with QSignalBlocker(
                        self.image_scale_spin
                    ):
                        self.image_scale_spin.setValue(
                            recommended_scale
                        )

            else:
                with QSignalBlocker(
                    self.image_center_x_spin
                ):
                    self.image_center_x_spin.setValue(0.0)

                with QSignalBlocker(
                    self.image_center_y_spin
                ):
                    self.image_center_y_spin.setValue(0.0)

        finally:
            self._updating_widgets = False

        self.refresh_plots()

    def align_image_anchor_to_circle(self) -> None:
        self._updating_widgets = True

        try:
            with QSignalBlocker(
                self.image_center_x_spin
            ):
                self.image_center_x_spin.setValue(
                    self.center_x_spin.value()
                )

            with QSignalBlocker(
                self.image_center_y_spin
            ):
                self.image_center_y_spin.setValue(
                    self.center_y_spin.value()
                )

        finally:
            self._updating_widgets = False

        self.refresh_plots()

    def on_image_lock_changed(self) -> None:
        locked = self.lock_image_check.isChecked()

        if locked and self.interaction_mode == "move_image":
            self.set_interaction_mode("normal")

        self.move_image_button.setEnabled(
            not locked
        )

    def on_move_image_mode_toggled(
        self,
        checked: bool,
    ) -> None:
        if checked:
            if self.lock_image_check.isChecked():
                with QSignalBlocker(
                    self.move_image_button
                ):
                    self.move_image_button.setChecked(False)
                return

            self.set_interaction_mode("move_image")

        elif self.interaction_mode == "move_image":
            self.set_interaction_mode("normal")

    def on_image_transform_changed(self) -> None:
        if self._updating_widgets:
            return
        self.refresh_plots()

    # --------------------------------------------------------
    # Shared settings
    # --------------------------------------------------------

    def on_cluster_column_changed(self) -> None:
        self.populate_background_values()
        self.auto_initialize_circle()
        self.refresh_plots()
        self.preview_correction()

    def on_background_changed(self) -> None:
        self.refresh_plots()
        self.preview_correction()

    def on_data_setting_changed(self) -> None:
        self.refresh_plots()
        self.preview_correction()

    def on_tolerance_mode_changed(self) -> None:
        enabled = (
            self.use_y_tolerance_check.isChecked()
        )

        self.y_tolerance_spin.setEnabled(enabled)
        self.y_decimals_spin.setEnabled(not enabled)
        self.preview_correction()

    def on_circle_widget_changed(self) -> None:
        if self._updating_widgets:
            return

        self.refresh_plots()
        self.preview_correction()

    def y_tolerance(self) -> Optional[float]:
        if self.use_y_tolerance_check.isChecked():
            return float(
                self.y_tolerance_spin.value()
            )
        return None

    # --------------------------------------------------------
    # Interaction modes
    # --------------------------------------------------------

    def on_set_center_mode_toggled(
        self,
        checked: bool,
    ) -> None:
        if checked:
            self.set_interaction_mode("set_center")
        elif self.interaction_mode == "set_center":
            self.set_interaction_mode("normal")

    def on_draw_cut_mode_toggled(
        self,
        checked: bool,
    ) -> None:
        if checked:
            self.set_interaction_mode("draw_cut")
        elif self.interaction_mode == "draw_cut":
            self.set_interaction_mode("normal")

    def set_interaction_mode(
        self,
        mode: str,
    ) -> None:
        self.interaction_mode = mode
        self.drag_mode = None
        self.line_start = None
        self.line_current = None
        self.image_drag_start = None
        self.image_drag_origin = None

        with QSignalBlocker(self.set_center_button):
            self.set_center_button.setChecked(
                mode == "set_center"
            )

        with QSignalBlocker(self.draw_cut_button):
            self.draw_cut_button.setChecked(
                mode == "draw_cut"
            )

        with QSignalBlocker(self.move_image_button):
            self.move_image_button.setChecked(
                mode == "move_image"
            )

        self.set_center_button.setText(
            "Click Original Map"
            if mode == "set_center"
            else "Set Center by Click"
        )

        self.draw_cut_button.setText(
            "Drag a Line on the Map"
            if mode == "draw_cut"
            else "Draw Straight Cut"
        )

        self.move_image_button.setText(
            "Drag the Photograph"
            if mode == "move_image"
            else "Move Image by Drag"
        )

        messages = {
            "set_center": (
                "Click the original map to set the ideal circle center."
            ),
            "draw_cut": (
                "Click and drag across the dashed circle to add a straight edge."
            ),
            "move_image": (
                "Drag the photograph. Scroll to scale; Shift+scroll to rotate."
            ),
            "normal": "Normal interaction mode.",
        }

        self.statusBar().showMessage(
            messages.get(mode, "Normal interaction mode.")
        )

        if mode in {"set_center", "draw_cut", "move_image"}:
            self._deactivate_original_toolbar()

        self.plot_original()

    def _deactivate_original_toolbar(self) -> None:
        """Disable Matplotlib pan/zoom before custom map interactions.

        This keeps Draw Straight Cut usable after the user zooms into the
        Original Mapping with Photo panel. The current axis limits are kept;
        only the toolbar interaction mode is switched off.
        """
        toolbar = getattr(self, "original_toolbar", None)
        if toolbar is None:
            return
        try:
            mode_text = str(getattr(toolbar, "mode", "") or "").lower()
            if "zoom" in mode_text:
                toolbar.zoom()
            elif "pan" in mode_text:
                toolbar.pan()
        except Exception:
            pass

    def on_skip_shape_mode_changed(self) -> None:
        if self.skip_shape_correction_check.isChecked() and not self.enable_origin_rotation_check.isChecked():
            with QSignalBlocker(self.enable_origin_rotation_check):
                self.enable_origin_rotation_check.setChecked(True)
        self.preview_correction()

    # --------------------------------------------------------
    # Circle control
    # --------------------------------------------------------

    def auto_initialize_circle(self) -> None:
        if self.df is None:
            return

        try:
            x_col, y_col, cluster_col = (
                self.current_columns()
            )

            x = pd.to_numeric(
                self.df[x_col],
                errors="coerce",
            ).to_numpy(float)

            y = pd.to_numeric(
                self.df[y_col],
                errors="coerce",
            ).to_numpy(float)

            labels = (
                self.df[cluster_col]
                .map(normalize_label)
                .to_numpy()
            )

            background_value = self.selected_background_value()
            if is_no_background_selection(background_value):
                film = np.isfinite(x) & np.isfinite(y)
            else:
                background = normalize_label(background_value)
                film = (
                    np.isfinite(x)
                    & np.isfinite(y)
                    & (labels != background)
                )

            if int(film.sum()) < 3:
                return

            x_film = x[film]
            y_film = y[film]

            center_x = float(
                (np.min(x_film) + np.max(x_film)) / 2.0
            )
            center_y = float(
                (np.min(y_film) + np.max(y_film)) / 2.0
            )

            horizontal_half = float(
                (np.max(x_film) - np.min(x_film)) / 2.0
            )
            vertical_half = float(
                (np.max(y_film) - np.min(y_film)) / 2.0
            )

            radius = max(
                horizontal_half,
                vertical_half,
                1e-6,
            )

            self.set_circle_values(
                center_x,
                center_y,
                radius,
                run_preview=True,
            )

        except Exception:
            return

    def set_circle_values(
        self,
        center_x: float,
        center_y: float,
        radius: float,
        run_preview: bool,
    ) -> None:
        self._updating_widgets = True

        try:
            with QSignalBlocker(
                self.center_x_spin
            ):
                self.center_x_spin.setValue(center_x)

            with QSignalBlocker(
                self.center_y_spin
            ):
                self.center_y_spin.setValue(center_y)

            with QSignalBlocker(
                self.radius_spin
            ):
                self.radius_spin.setValue(
                    max(radius, 1e-6)
                )

        finally:
            self._updating_widgets = False

        self.plot_original()

        if run_preview:
            self.preview_correction()

    # --------------------------------------------------------
    # Cut management
    # --------------------------------------------------------

    def update_cut_list(self) -> None:
        self.cut_list.clear()

        center_x = self.center_x_spin.value()
        center_y = self.center_y_spin.value()
        radius = self.radius_spin.value()

        for index, line in enumerate(
            self.cut_lines,
            start=1,
        ):
            distance = line.distance_to_point(
                center_x,
                center_y,
            )

            state = (
                "active"
                if distance < radius
                else "outside circle"
            )

            self.cut_list.addItem(
                f"Cut {index}: angle {line.angle_deg:.1f}°, "
                f"offset {distance:.4g} ({state})"
            )

    def add_cut_line(
        self,
        start: tuple[float, float],
        end: tuple[float, float],
    ) -> None:
        line = CutLine(
            x1=float(start[0]),
            y1=float(start[1]),
            x2=float(end[0]),
            y2=float(end[1]),
        )

        if line.length <= 1e-9:
            raise ValueError(
                "The drawn line is too short."
            )

        center_x = self.center_x_spin.value()
        center_y = self.center_y_spin.value()
        radius = self.radius_spin.value()

        center_keep_sign(
            line,
            center_x,
            center_y,
        )

        if (
            line_circle_chord(
                line,
                center_x,
                center_y,
                radius,
            )
            is None
        ):
            raise ValueError(
                "The line must cross the dashed circle at two points."
            )

        self.cut_lines.append(line)
        self.update_cut_list()
        self.refresh_plots()
        self.preview_correction()

    def delete_selected_cut(self) -> None:
        row = self.cut_list.currentRow()

        if 0 <= row < len(self.cut_lines):
            del self.cut_lines[row]
            self.update_cut_list()
            self.refresh_plots()
            self.preview_correction()

    def undo_last_cut(self) -> None:
        if self.cut_lines:
            self.cut_lines.pop()
            self.update_cut_list()
            self.refresh_plots()
            self.preview_correction()

    def clear_all_cuts(self) -> None:
        if not self.cut_lines:
            return

        answer = QMessageBox.question(
            self,
            "Clear All Cuts",
            "Remove all straight cut edges?",
        )

        if answer != QMessageBox.StandardButton.Yes:
            return

        self.cut_lines.clear()
        self.update_cut_list()
        self.refresh_plots()
        self.preview_correction()

    # --------------------------------------------------------
    # Plotting
    # --------------------------------------------------------

    def refresh_plots(self) -> None:
        self.update_cut_list()
        self.plot_original()

        if self.result is not None:
            self.plot_corrected()

    def build_cluster_codes(self) -> None:
        if self.df is None:
            return

        _, _, cluster_col = self.current_columns()

        text = self.df[cluster_col].map(
            lambda value: (
                str(value)
                if not pd.isna(value)
                else "NaN"
            )
        )

        codes, names = pd.factorize(
            text,
            sort=True,
        )

        self.cluster_codes = codes
        self.cluster_names = list(names)

    def display_mask(
        self,
        corrected: bool,
    ) -> np.ndarray:
        if self.df is None:
            return np.array([], dtype=bool)

        x_col, y_col, cluster_col = (
            self.current_columns()
        )

        if corrected and self.result is not None:
            x_column = "x_final" if "x_final" in self.result.data.columns else "x_corrected"
            y_column = "y_final" if "y_final" in self.result.data.columns else "y_corrected"
            x = self.result.data[x_column].to_numpy(float)
            y = self.result.data[y_column].to_numpy(float)
        else:
            x = pd.to_numeric(
                self.df[x_col],
                errors="coerce",
            ).to_numpy(float)
            y = pd.to_numeric(
                self.df[y_col],
                errors="coerce",
            ).to_numpy(float)

        mask = np.isfinite(x) & np.isfinite(y)

        if (
            self.hide_background_check.isChecked()
            and not is_no_background_selection(self.selected_background_value())
        ):
            labels = (
                self.df[cluster_col]
                .map(normalize_label)
                .to_numpy()
            )
            background = normalize_label(
                self.selected_background_value()
            )
            mask &= labels != background

        return mask

    def draw_reference_image(self, ax) -> None:
        if (
            self.reference_image_display is None
            or not self.show_image_check.isChecked()
        ):
            return

        image = self.reference_image_display
        height, width = image.shape[:2]
        anchor_x, anchor_y = self.reference_image_anchor

        extent = [
            -anchor_x,
            width - 1 - anchor_x,
            -(height - 1 - anchor_y),
            anchor_y,
        ]

        artist = ax.imshow(
            image,
            origin="upper",
            extent=extent,
            alpha=self.image_opacity_spin.value() / 100.0,
            interpolation="bilinear",
            zorder=0,
        )

        transform = (
            Affine2D()
            .scale(self.image_scale_spin.value())
            .rotate_deg(self.image_rotation_spin.value())
            .translate(
                self.image_center_x_spin.value(),
                self.image_center_y_spin.value(),
            )
            + ax.transData
        )

        artist.set_transform(transform)

    def plot_original(self) -> None:
        canvas = self.original_canvas
        ax = canvas.ax
        ax.clear()

        if self.df is None:
            ax.set_title("No mapping data loaded")
            canvas.draw_idle()
            return

        try:
            self.build_cluster_codes()

            x_col, y_col, _ = (
                self.current_columns()
            )

            x = pd.to_numeric(
                self.df[x_col],
                errors="coerce",
            ).to_numpy(float)
            y = pd.to_numeric(
                self.df[y_col],
                errors="coerce",
            ).to_numpy(float)

            mask = self.display_mask(
                corrected=False
            )

            self.draw_reference_image(ax)

            ax.scatter(
                x[mask],
                y[mask],
                c=self.cluster_codes[mask],
                s=13,
                marker="s",
                cmap="tab20",
                edgecolors="none",
                alpha=self._point_alpha(),
                zorder=2,
            )

            center_x = self.center_x_spin.value()
            center_y = self.center_y_spin.value()
            radius = self.radius_spin.value()

            theta = np.linspace(
                0.0,
                2.0 * np.pi,
                721,
            )

            ax.plot(
                center_x + radius * np.cos(theta),
                center_y + radius * np.sin(theta),
                linestyle="--",
                linewidth=1.8,
                color="gray",
                label="Ideal full circle",
                zorder=3,
            )

            polygon = custom_boundary_polygon(
                center_x,
                center_y,
                radius,
                self.cut_lines,
            )

            if len(polygon) > 0:
                closed_polygon = np.vstack(
                    [polygon, polygon[0]]
                )

                ax.plot(
                    closed_polygon[:, 0],
                    closed_polygon[:, 1],
                    linewidth=2.4,
                    color="black",
                    label="Custom target boundary",
                    zorder=5,
                )

            for index, line in enumerate(
                self.cut_lines,
                start=1,
            ):
                chord = line_circle_chord(
                    line,
                    center_x,
                    center_y,
                    radius,
                )

                if chord is None:
                    continue

                (x1, y1), (x2, y2) = chord

                ax.plot(
                    [x1, x2],
                    [y1, y2],
                    linewidth=2.0,
                    color="tab:red",
                    alpha=0.9,
                    zorder=6,
                )

                ax.text(
                    0.5 * (x1 + x2),
                    0.5 * (y1 + y2),
                    str(index),
                    fontsize=9,
                    ha="center",
                    va="center",
                    color="tab:red",
                    zorder=7,
                )

            ax.scatter(
                [center_x],
                [center_y],
                marker="+",
                s=180,
                linewidths=2.5,
                color="black",
                zorder=9,
            )

            ax.scatter(
                [center_x + radius],
                [center_y],
                marker="o",
                s=75,
                facecolors="white",
                edgecolors="black",
                linewidths=2,
                zorder=10,
            )

            if (
                self.line_start is not None
                and self.line_current is not None
            ):
                ax.plot(
                    [
                        self.line_start[0],
                        self.line_current[0],
                    ],
                    [
                        self.line_start[1],
                        self.line_current[1],
                    ],
                    linewidth=2.0,
                    color="tab:orange",
                    zorder=12,
                )

            ax.set_title(
                "Original Mapping with Rectified Photograph"
            )
            ax.set_xlabel(x_col)
            ax.set_ylabel(y_col)
            ax.set_aspect("equal", adjustable="box")
            ax.grid(alpha=0.18)

            self.set_reasonable_limits(
                ax,
                x[mask],
                y[mask],
                center_x,
                center_y,
                radius,
            )

            ax.legend(
                loc="best",
                fontsize=8,
            )

            canvas.draw_idle()

        except Exception as exc:
            ax.set_title(f"Plot failed: {exc}")
            canvas.draw_idle()

    def plot_corrected(self) -> None:
        canvas = self.corrected_canvas
        ax = canvas.ax
        ax.clear()

        if self.df is None or self.result is None:
            ax.set_title(
                "No corrected preview available"
            )
            canvas.draw_idle()
            return

        try:
            x_column = "x_final" if "x_final" in self.result.data.columns else "x_corrected"
            y_column = "y_final" if "y_final" in self.result.data.columns else "y_corrected"
            x = self.result.data[x_column].to_numpy(float)
            y = self.result.data[y_column].to_numpy(float)

            mask = self.display_mask(
                corrected=True
            )

            ax.scatter(
                x[mask],
                y[mask],
                c=self.cluster_codes[mask],
                s=13,
                marker="s",
                cmap="tab20",
                edgecolors="none",
                alpha=self._point_alpha(),
                zorder=1,
            )

            center_x = self.center_x_spin.value()
            center_y = self.center_y_spin.value()
            radius = self.radius_spin.value()

            theta = np.linspace(
                0.0,
                2.0 * np.pi,
                721,
            )

            ax.plot(
                center_x + radius * np.cos(theta),
                center_y + radius * np.sin(theta),
                linestyle="--",
                linewidth=1.6,
                color="gray",
                label="Ideal full circle",
                zorder=3,
            )

            polygon = custom_boundary_polygon(
                center_x,
                center_y,
                radius,
                self.cut_lines,
            )

            if len(polygon) > 0:
                closed_polygon = np.vstack(
                    [polygon, polygon[0]]
                )

                ax.plot(
                    closed_polygon[:, 0],
                    closed_polygon[:, 1],
                    linewidth=2.4,
                    color="black",
                    label="Custom target boundary",
                    zorder=5,
                )

            ax.scatter(
                [center_x],
                [center_y],
                marker="+",
                s=150,
                linewidths=2.2,
                color="black",
                zorder=7,
            )

            ax.set_title(
                "Corrected / Final Map"
            )
            ax.set_xlabel("x_final")
            ax.set_ylabel("y_final")
            ax.set_aspect("equal", adjustable="box")
            ax.grid(alpha=0.18)

            self.set_reasonable_limits(
                ax,
                x[mask],
                y[mask],
                center_x,
                center_y,
                radius,
            )

            ax.legend(
                loc="best",
                fontsize=8,
            )

            canvas.draw_idle()

        except Exception as exc:
            ax.set_title(
                f"Corrected plot failed: {exc}"
            )
            canvas.draw_idle()

    def set_reasonable_limits(
        self,
        ax,
        x: np.ndarray,
        y: np.ndarray,
        center_x: float,
        center_y: float,
        radius: float,
    ) -> None:
        finite_x = x[np.isfinite(x)]
        finite_y = y[np.isfinite(y)]

        if len(finite_x) == 0 or len(finite_y) == 0:
            return

        xmin = min(
            float(np.min(finite_x)),
            center_x - radius,
        )
        xmax = max(
            float(np.max(finite_x)),
            center_x + radius,
        )
        ymin = min(
            float(np.min(finite_y)),
            center_y - radius,
        )
        ymax = max(
            float(np.max(finite_y)),
            center_y + radius,
        )

        span = max(
            xmax - xmin,
            ymax - ymin,
            1e-9,
        )

        pad = 0.05 * span
        midpoint_x = 0.5 * (xmin + xmax)
        midpoint_y = 0.5 * (ymin + ymax)

        ax.set_xlim(
            midpoint_x - span / 2 - pad,
            midpoint_x + span / 2 + pad,
        )
        ax.set_ylim(
            midpoint_y - span / 2 - pad,
            midpoint_y + span / 2 + pad,
        )

    # --------------------------------------------------------
    # Mouse interaction
    # --------------------------------------------------------

    def _connect_plot_events(self) -> None:
        canvas = self.original_canvas

        canvas.mpl_connect(
            "button_press_event",
            self.on_plot_press,
        )
        canvas.mpl_connect(
            "motion_notify_event",
            self.on_plot_motion,
        )
        canvas.mpl_connect(
            "button_release_event",
            self.on_plot_release,
        )
        canvas.mpl_connect(
            "scroll_event",
            self.on_plot_scroll,
        )

    def pixel_distance(
        self,
        event,
        data_x: float,
        data_y: float,
    ) -> float:
        pixel_x, pixel_y = (
            self.original_canvas.ax.transData.transform(
                (data_x, data_y)
            )
        )

        return float(
            np.hypot(
                event.x - pixel_x,
                event.y - pixel_y,
            )
        )

    def on_plot_press(self, event) -> None:
        toolbar_active = bool(getattr(self.original_toolbar, "mode", "")) and self.interaction_mode == "normal"
        if (
            self.df is None
            or event.inaxes is not self.original_canvas.ax
            or event.xdata is None
            or event.ydata is None
            or toolbar_active
        ):
            return

        if self.interaction_mode == "set_center":
            self.set_circle_values(
                float(event.xdata),
                float(event.ydata),
                self.radius_spin.value(),
                run_preview=True,
            )
            self.set_interaction_mode("normal")
            return

        if self.interaction_mode == "draw_cut":
            self.line_start = (
                float(event.xdata),
                float(event.ydata),
            )
            self.line_current = self.line_start
            self.plot_original()
            return

        if self.interaction_mode == "move_image":
            if (
                self.reference_image_display is None
                or self.lock_image_check.isChecked()
            ):
                return

            self.image_drag_start = (
                float(event.xdata),
                float(event.ydata),
            )
            self.image_drag_origin = (
                self.image_center_x_spin.value(),
                self.image_center_y_spin.value(),
            )
            return

        center_x = self.center_x_spin.value()
        center_y = self.center_y_spin.value()
        radius = self.radius_spin.value()

        center_distance = self.pixel_distance(
            event,
            center_x,
            center_y,
        )
        handle_distance = self.pixel_distance(
            event,
            center_x + radius,
            center_y,
        )

        if center_distance <= self.HANDLE_HIT_DISTANCE_PX:
            self.drag_mode = "center"

        elif handle_distance <= self.HANDLE_HIT_DISTANCE_PX:
            self.drag_mode = "radius"

        else:
            self.drag_mode = None

    def on_plot_motion(self, event) -> None:
        if (
            self.df is None
            or event.inaxes is not self.original_canvas.ax
            or event.xdata is None
            or event.ydata is None
        ):
            return

        if (
            self.interaction_mode == "draw_cut"
            and self.line_start is not None
        ):
            self.line_current = (
                float(event.xdata),
                float(event.ydata),
            )
            self.plot_original()
            return

        if (
            self.interaction_mode == "move_image"
            and self.image_drag_start is not None
            and self.image_drag_origin is not None
        ):
            delta_x = event.xdata - self.image_drag_start[0]
            delta_y = event.ydata - self.image_drag_start[1]

            self._updating_widgets = True
            try:
                with QSignalBlocker(
                    self.image_center_x_spin
                ):
                    self.image_center_x_spin.setValue(
                        self.image_drag_origin[0] + delta_x
                    )

                with QSignalBlocker(
                    self.image_center_y_spin
                ):
                    self.image_center_y_spin.setValue(
                        self.image_drag_origin[1] + delta_y
                    )
            finally:
                self._updating_widgets = False

            self.plot_original()
            return

        if self.drag_mode == "center":
            self.set_circle_values(
                float(event.xdata),
                float(event.ydata),
                self.radius_spin.value(),
                run_preview=False,
            )

        elif self.drag_mode == "radius":
            center_x = self.center_x_spin.value()
            center_y = self.center_y_spin.value()

            radius = float(
                np.hypot(
                    event.xdata - center_x,
                    event.ydata - center_y,
                )
            )

            self.set_circle_values(
                center_x,
                center_y,
                max(radius, 1e-6),
                run_preview=False,
            )

    def on_plot_release(self, event) -> None:
        if self.interaction_mode == "draw_cut":
            if (
                self.line_start is not None
                and self.line_current is not None
            ):
                start = self.line_start
                end = self.line_current

                self.line_start = None
                self.line_current = None

                try:
                    self.add_cut_line(start, end)
                except Exception as exc:
                    QMessageBox.warning(
                        self,
                        "Cut Line Rejected",
                        str(exc),
                    )
                    self.plot_original()

            return

        if self.interaction_mode == "move_image":
            self.image_drag_start = None
            self.image_drag_origin = None
            return

        if self.drag_mode is not None:
            self.drag_mode = None
            self.update_cut_list()
            self.preview_correction()

    def on_plot_scroll(self, event) -> None:
        toolbar_active = bool(getattr(self.original_toolbar, "mode", "")) and self.interaction_mode == "normal"
        if (
            self.df is None
            or event.inaxes is not self.original_canvas.ax
            or toolbar_active
        ):
            return

        if (
            self.interaction_mode == "move_image"
            and self.reference_image_display is not None
            and not self.lock_image_check.isChecked()
        ):
            key = (event.key or "").lower()

            if "shift" in key:
                new_rotation = (
                    self.image_rotation_spin.value()
                    + 1.0 * float(event.step)
                )
                self.image_rotation_spin.setValue(
                    new_rotation
                )
            else:
                factor = 1.03 ** float(event.step)
                new_scale = max(
                    self.image_scale_spin.value()
                    * factor,
                    1e-12,
                )
                self.image_scale_spin.setValue(
                    new_scale
                )

            return

        if self.interaction_mode != "normal":
            return

        factor = 1.03 ** float(event.step)
        new_radius = max(
            self.radius_spin.value() * factor,
            1e-6,
        )

        self.set_circle_values(
            self.center_x_spin.value(),
            self.center_y_spin.value(),
            new_radius,
            run_preview=True,
        )

    # --------------------------------------------------------
    # Correction and export
    # --------------------------------------------------------

    def use_circle_center_as_origin(self) -> None:
        self._updating_widgets = True
        try:
            with QSignalBlocker(self.origin_x_spin):
                self.origin_x_spin.setValue(self.center_x_spin.value())
            with QSignalBlocker(self.origin_y_spin):
                self.origin_y_spin.setValue(self.center_y_spin.value())
        finally:
            self._updating_widgets = False
        self.enable_origin_rotation_check.setChecked(True)
        self.preview_correction()

    def use_film_centroid_as_origin(self) -> None:
        if self.df is None:
            return
        try:
            x_col, y_col, cluster_col = self.current_columns()
            if self.result is not None and "x_corrected" in self.result.data.columns:
                x = self.result.data["x_corrected"].to_numpy(float)
                y = self.result.data["y_corrected"].to_numpy(float)
                is_background = self.result.data["is_background"].to_numpy(bool)
            else:
                x = pd.to_numeric(self.df[x_col], errors="coerce").to_numpy(float)
                y = pd.to_numeric(self.df[y_col], errors="coerce").to_numpy(float)
                if is_no_background_selection(self.selected_background_value()):
                    is_background = np.zeros_like(x, dtype=bool)
                else:
                    labels = self.df[cluster_col].map(normalize_label).to_numpy()
                    background = normalize_label(self.selected_background_value())
                    is_background = labels == background
            mask = np.isfinite(x) & np.isfinite(y) & (~is_background)
            if int(mask.sum()) == 0:
                return
            center_x = float(np.mean(x[mask]))
            center_y = float(np.mean(y[mask]))
            self._updating_widgets = True
            try:
                with QSignalBlocker(self.origin_x_spin):
                    self.origin_x_spin.setValue(center_x)
                with QSignalBlocker(self.origin_y_spin):
                    self.origin_y_spin.setValue(center_y)
            finally:
                self._updating_widgets = False
            self.enable_origin_rotation_check.setChecked(True)
            self.preview_correction()
        except Exception as exc:
            self.show_error("Origin Calculation Failed", exc)

    def _point_alpha(self) -> float:
        try:
            return max(0.05, min(1.0, self.point_opacity_spin.value() / 100.0))
        except Exception:
            return 0.88

    def build_rotation_only_result(self) -> CorrectionResult:
        if self.df is None:
            raise RuntimeError("Load mapping data first.")
        x_col, y_col, cluster_col = self.current_columns()
        x = pd.to_numeric(self.df[x_col], errors="coerce").to_numpy(float)
        y = pd.to_numeric(self.df[y_col], errors="coerce").to_numpy(float)
        finite = np.isfinite(x) & np.isfinite(y)
        if is_no_background_selection(self.selected_background_value()):
            is_background = np.zeros_like(finite, dtype=bool)
        else:
            labels = self.df[cluster_col].map(normalize_label).to_numpy()
            background = normalize_label(self.selected_background_value())
            is_background = labels == background
        is_film = finite & (~is_background)
        if int(is_film.sum()) < 1:
            raise ValueError("No finite non-background points were found for direct shift/rotation.")

        result_data = self.df.copy()
        result_data["x_corrected"] = x
        result_data["y_corrected"] = y
        result_data["is_background"] = is_background
        result_data["y_row_group"] = y

        cuts_df = pd.DataFrame(
            [
                {
                    "cut_index": index,
                    "x1": line.x1,
                    "y1": line.y1,
                    "x2": line.x2,
                    "y2": line.y2,
                    "angle_deg": line.angle_deg,
                    "distance_from_center": line.distance_to_point(
                        self.center_x_spin.value(),
                        self.center_y_spin.value(),
                    ),
                }
                for index, line in enumerate(self.cut_lines, start=1)
            ]
        )
        try:
            polygon = custom_boundary_polygon(
                self.center_x_spin.value(),
                self.center_y_spin.value(),
                self.radius_spin.value(),
                list(self.cut_lines),
            )
        except Exception:
            polygon = np.empty((0, 2), dtype=float)
        target_boundary = pd.DataFrame(polygon, columns=["x_target_boundary", "y_target_boundary"])
        row_model = pd.DataFrame([
            {
                "status": "skipped_shape_correction_direct_shift_rotation",
                "all_point_count": int(finite.sum()),
                "film_point_count": int(is_film.sum()),
            }
        ])
        boundary_check = pd.DataFrame()
        diagnostics = {
            "film_point_count": int(is_film.sum()),
            "background_point_count": int(np.sum(finite & is_background)),
            "no_background_selected": bool(is_no_background_selection(self.selected_background_value())),
            "film_row_count": int(len(np.unique(y[is_film]))),
            "background_only_row_count": 0,
            "cut_line_count": len(self.cut_lines),
            "target_radius": float(self.radius_spin.value()),
            "max_abs_left_error": np.nan,
            "max_abs_right_error": np.nan,
            "shape_correction_skipped": True,
        }
        return CorrectionResult(
            data=result_data,
            row_model=row_model,
            boundary_check=boundary_check,
            cuts=cuts_df,
            target_boundary=target_boundary,
            diagnostics=diagnostics,
        )

    def apply_origin_rotation_to_result(self) -> None:
        if self.result is None:
            return

        data = self.result.data
        x_base = data["x_corrected"].to_numpy(float)
        y_base = data["y_corrected"].to_numpy(float)

        if self.enable_origin_rotation_check.isChecked():
            origin_x = float(self.origin_x_spin.value())
            origin_y = float(self.origin_y_spin.value())
            angle_deg = float(self.rotation_angle_spin.value())
            x_shifted = x_base - origin_x
            y_shifted = y_base - origin_y
            x_final = x_shifted.copy()
            y_final = y_shifted.copy()

            if "is_background" in data.columns:
                film_mask = (~data["is_background"].to_numpy(bool)) & np.isfinite(x_shifted) & np.isfinite(y_shifted)
            else:
                film_mask = np.isfinite(x_shifted) & np.isfinite(y_shifted)

            theta = np.deg2rad(angle_deg)
            cosine = float(np.cos(theta))
            sine = float(np.sin(theta))
            x_film = x_shifted[film_mask]
            y_film = y_shifted[film_mask]
            x_final[film_mask] = cosine * x_film - sine * y_film
            y_final[film_mask] = sine * x_film + cosine * y_film
        else:
            origin_x = 0.0
            origin_y = 0.0
            angle_deg = 0.0
            x_shifted = x_base.copy()
            y_shifted = y_base.copy()
            x_final = x_base.copy()
            y_final = y_base.copy()

        data["x_origin_shifted"] = x_shifted
        data["y_origin_shifted"] = y_shifted
        data["x_final"] = x_final
        data["y_final"] = y_final
        data["origin_x_used"] = origin_x
        data["origin_y_used"] = origin_y
        data["rotation_angle_deg_used"] = angle_deg

        self.result.diagnostics["origin_rotation_enabled"] = bool(
            self.enable_origin_rotation_check.isChecked()
        )
        self.result.diagnostics["origin_x"] = origin_x
        self.result.diagnostics["origin_y"] = origin_y
        self.result.diagnostics["rotation_angle_deg"] = angle_deg

    def preview_correction(self) -> None:
        if self.df is None:
            return

        try:
            x_col, y_col, cluster_col = (
                self.current_columns()
            )

            if self.skip_shape_correction_check.isChecked():
                self.result = self.build_rotation_only_result()
            else:
                self.result = (
                    correct_x_by_row_custom_edge(
                        data=self.df,
                        x_col=x_col,
                        y_col=y_col,
                        cluster_col=cluster_col,
                        background_cluster=(
                            self.selected_background_value()
                        ),
                        center_x=self.center_x_spin.value(),
                        center_y=self.center_y_spin.value(),
                        target_radius=self.radius_spin.value(),
                        cut_lines=list(self.cut_lines),
                        y_group_tolerance=(
                            self.y_tolerance()
                        ),
                        y_round_decimals=(
                            self.y_decimals_spin.value()
                        ),
                        transform_background=(
                            self.transform_background_check
                            .isChecked()
                        ),
                    )
                )

            self.apply_origin_rotation_to_result()
            diagnostics = self.result.diagnostics

            self.diagnostics_label.setText(
                f"Film points: {diagnostics['film_point_count']}\n"
                f"Film rows: {diagnostics['film_row_count']}\n"
                f"Straight cuts: {diagnostics['cut_line_count']}\n"
                f"Maximum left-edge error: "
                f"{diagnostics['max_abs_left_error']:.3g}\n"
                f"Maximum right-edge error: "
                f"{diagnostics['max_abs_right_error']:.3g}\n"
                f"Origin/rotation: "
                f"{'on' if diagnostics.get('origin_rotation_enabled') else 'off'}\n"
                f"Shape correction: "
                f"{'skipped' if diagnostics.get('shape_correction_skipped') else 'row-wise'}"
            )

            self.diagnostics_label.setStyleSheet(
                "color: #1b5e20;"
            )

            self.plot_corrected()
            self.statusBar().showMessage(
                "Corrected preview updated."
            )

        except Exception as exc:
            self.result = None

            self.diagnostics_label.setText(
                str(exc)
            )
            self.diagnostics_label.setStyleSheet(
                "color: #b00020; font-weight: bold;"
            )

            ax = self.corrected_canvas.ax
            ax.clear()
            ax.set_title(
                f"Correction unavailable: {exc}"
            )
            self.corrected_canvas.draw_idle()

            self.statusBar().showMessage(
                "The current geometry cannot be corrected."
            )

    def export_result(self) -> None:
        if self.df is None:
            QMessageBox.warning(
                self,
                "No Data",
                "Load mapping data first.",
            )
            return

        self.preview_correction()

        if self.result is None:
            QMessageBox.warning(
                self,
                "Cannot Export",
                "The current geometry cannot be corrected. "
                "Adjust the circle or cut lines first.",
            )
            return

        default_name = (
            f"{self.input_path.stem}"
            "_photo_assisted_corrected.xlsx"
            if self.input_path is not None
            else "photo_assisted_corrected.xlsx"
        )

        default_path = (
            self.input_path.with_name(default_name)
            if self.input_path is not None
            else Path(default_name)
        )

        path, _ = QFileDialog.getSaveFileName(
            self,
            "Export Corrected Data",
            str(default_path),
            "Excel Workbook (*.xlsx)",
        )

        if not path:
            return

        output_path = Path(path)

        if output_path.suffix.lower() != ".xlsx":
            output_path = output_path.with_suffix(
                ".xlsx"
            )

        try:
            x_col, y_col, cluster_col = (
                self.current_columns()
            )

            parameter_rows: list[
                tuple[str, Any]
            ] = [
                (
                    "input_file",
                    str(self.input_path or ""),
                ),
                (
                    "worksheet",
                    self.sheet_combo.currentText(),
                ),
                ("x_column", x_col),
                ("y_column", y_col),
                ("cluster_column", cluster_col),
                (
                    "background_cluster",
                    self.selected_background_value(),
                ),
                ("center_x", self.center_x_spin.value()),
                ("center_y", self.center_y_spin.value()),
                ("target_radius", self.radius_spin.value()),
                (
                    "use_y_row_tolerance",
                    self.use_y_tolerance_check.isChecked(),
                ),
                (
                    "y_row_tolerance",
                    self.y_tolerance(),
                ),
                (
                    "y_decimal_places",
                    self.y_decimals_spin.value(),
                ),
                (
                    "transform_background_in_valid_rows",
                    self.transform_background_check.isChecked(),
                ),
                (
                    "skip_shape_correction_direct_shift_rotation",
                    self.skip_shape_correction_check.isChecked(),
                ),
                (
                    "mapping_point_opacity_percent",
                    self.point_opacity_spin.value(),
                ),
                (
                    "origin_rotation_enabled",
                    self.enable_origin_rotation_check.isChecked(),
                ),
                (
                    "origin_x",
                    self.origin_x_spin.value(),
                ),
                (
                    "origin_y",
                    self.origin_y_spin.value(),
                ),
                (
                    "rotation_angle_deg",
                    self.rotation_angle_spin.value(),
                ),
                (
                    "rotation_applies_to",
                    "all finite points" if is_no_background_selection(self.selected_background_value()) else "non-background points",
                ),
                (
                    "reference_image_path",
                    str(self.reference_image_path or ""),
                ),
                (
                    "reference_image_visible",
                    self.show_image_check.isChecked(),
                ),
                (
                    "reference_image_center_x",
                    self.image_center_x_spin.value(),
                ),
                (
                    "reference_image_center_y",
                    self.image_center_y_spin.value(),
                ),
                (
                    "reference_image_scale_units_per_pixel",
                    self.image_scale_spin.value(),
                ),
                (
                    "reference_image_rotation_deg",
                    self.image_rotation_spin.value(),
                ),
                (
                    "reference_image_opacity_percent",
                    self.image_opacity_spin.value(),
                ),
                (
                    "reference_image_anchor_x_px",
                    self.reference_image_anchor[0],
                ),
                (
                    "reference_image_anchor_y_px",
                    self.reference_image_anchor[1],
                ),
            ]

            for key, value in (
                self.reference_rectification_metadata.items()
            ):
                parameter_rows.append(
                    (f"rectification_{key}", value)
                )

            for key, value in (
                self.result.diagnostics.items()
            ):
                parameter_rows.append(
                    (key, value)
                )

            parameters_df = pd.DataFrame(
                parameter_rows,
                columns=["parameter", "value"],
            )

            with pd.ExcelWriter(
                output_path,
                engine="openpyxl",
            ) as writer:
                self.result.data.to_excel(
                    writer,
                    sheet_name="CorrectedData",
                    index=False,
                )

                self.result.row_model.to_excel(
                    writer,
                    sheet_name="RowMappingModel",
                    index=False,
                )

                self.result.boundary_check.to_excel(
                    writer,
                    sheet_name="BoundaryCheck",
                    index=False,
                )

                self.result.cuts.to_excel(
                    writer,
                    sheet_name="CutLines",
                    index=False,
                )

                self.result.target_boundary.to_excel(
                    writer,
                    sheet_name="TargetBoundary",
                    index=False,
                )

                parameters_df.to_excel(
                    writer,
                    sheet_name="Parameters",
                    index=False,
                )

            if self.reference_image_display is not None:
                image_output = output_path.with_name(
                    f"{output_path.stem}_rectified_reference.png"
                )
                save_image_rgba(
                    image_output,
                    self.reference_image_display,
                )

            QMessageBox.information(
                self,
                "Export Complete",
                f"Saved to:\n{output_path}",
            )

            self.statusBar().showMessage(
                f"Exported: {output_path}"
            )

        except Exception as exc:
            self.show_error(
                "Export Failed",
                exc,
            )

    # --------------------------------------------------------
    # Error handling
    # --------------------------------------------------------

    def show_error(
        self,
        title: str,
        exc: Exception,
    ) -> None:
        traceback.print_exc()

        QMessageBox.critical(
            self,
            title,
            str(exc),
        )


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName(
        "ThinFilmPhotoAssistedEdgeCorrection"
    )

    window = ThinFilmPhotoEdgeWindow()
    window.show()

    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
