# -*- coding: utf-8 -*-
"""Photograph loading, rectification, and interactive calibration dialog."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

import cv2
import numpy as np
from PIL import Image, ImageOps

from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.backends.backend_qtagg import NavigationToolbar2QT
from matplotlib.figure import Figure
from matplotlib.patches import Ellipse, Rectangle


def load_image_rgba(path: Path) -> np.ndarray:
    """Load an image with EXIF orientation applied and return RGBA."""
    with Image.open(path) as image:
        image = ImageOps.exif_transpose(image)
        image = image.convert("RGBA")
        return np.asarray(image)


def save_image_rgba(path: Path, image_rgba: np.ndarray) -> None:
    """Save an RGBA NumPy image."""
    Image.fromarray(image_rgba.astype(np.uint8), mode="RGBA").save(path)


@dataclass
class RectificationResult:
    image_rgba: np.ndarray
    anchor_pixel: tuple[float, float]
    units_per_pixel: Optional[float]
    metadata: dict[str, Any]


def normalized_ellipse_parameters(
    ellipse: tuple[
        tuple[float, float],
        tuple[float, float],
        float,
    ]
) -> tuple[float, float, float, float, float]:
    """
    Return center_x, center_y, major_diameter, minor_diameter,
    major_axis_angle_deg.
    """
    (center_x, center_y), (diameter_1, diameter_2), angle = ellipse

    if diameter_1 >= diameter_2:
        major = float(diameter_1)
        minor = float(diameter_2)
        major_angle = float(angle)
    else:
        major = float(diameter_2)
        minor = float(diameter_1)
        major_angle = float(angle + 90.0)

    major_angle %= 180.0

    return (
        float(center_x),
        float(center_y),
        major,
        minor,
        major_angle,
    )


def fit_ellipse_from_points(
    points: np.ndarray,
) -> tuple[float, float, float, float, float]:
    """Fit an ellipse and return normalized parameters."""
    if len(points) < 5:
        raise ValueError("At least five ellipse-edge points are required.")

    cv_points = np.asarray(points, dtype=np.float32).reshape(-1, 1, 2)
    ellipse = cv2.fitEllipse(cv_points)

    center_x, center_y, major, minor, angle = (
        normalized_ellipse_parameters(ellipse)
    )

    if major <= 0 or minor <= 0:
        raise ValueError("The fitted ellipse is invalid.")

    return center_x, center_y, major, minor, angle


def affine_rectify_ellipse(
    image_rgba: np.ndarray,
    ellipse_parameters: tuple[float, float, float, float, float],
    physical_diameter: float,
) -> RectificationResult:
    """
    Rotate the fitted ellipse to its principal axes and scale its minor
    axis until the ellipse becomes a circle.
    """
    center_x, center_y, major, minor, angle_deg = ellipse_parameters

    if physical_diameter <= 0:
        raise ValueError("Physical disk diameter must be positive.")

    theta = np.deg2rad(angle_deg)
    cosine = np.cos(theta)
    sine = np.sin(theta)

    # Rotate by -angle so that the major axis becomes horizontal.
    rotation_minus = np.array(
        [
            [cosine, sine],
            [-sine, cosine],
        ],
        dtype=float,
    )

    scale_minor = major / minor
    anisotropic_scale = np.array(
        [
            [1.0, 0.0],
            [0.0, scale_minor],
        ],
        dtype=float,
    )

    linear = anisotropic_scale @ rotation_minus
    center = np.array([center_x, center_y], dtype=float)

    matrix = np.zeros((2, 3), dtype=float)
    matrix[:, :2] = linear
    matrix[:, 2] = -linear @ center

    height, width = image_rgba.shape[:2]

    corners = np.array(
        [
            [0.0, 0.0, 1.0],
            [width - 1.0, 0.0, 1.0],
            [width - 1.0, height - 1.0, 1.0],
            [0.0, height - 1.0, 1.0],
        ],
        dtype=float,
    )

    transformed_corners = (matrix @ corners.T).T
    minimum = transformed_corners.min(axis=0)
    maximum = transformed_corners.max(axis=0)

    margin = 24.0
    translation = -minimum + margin
    matrix[:, 2] += translation

    output_width = int(np.ceil(maximum[0] - minimum[0] + 2.0 * margin))
    output_height = int(np.ceil(maximum[1] - minimum[1] + 2.0 * margin))

    output_width = max(output_width, 2)
    output_height = max(output_height, 2)

    rectified = cv2.warpAffine(
        image_rgba,
        matrix.astype(np.float32),
        (output_width, output_height),
        flags=cv2.INTER_CUBIC,
        borderMode=cv2.BORDER_CONSTANT,
        borderValue=(0, 0, 0, 0),
    )

    center_h = np.array([center_x, center_y, 1.0], dtype=float)
    rectified_center = matrix @ center_h

    units_per_pixel = float(physical_diameter / major)

    metadata = {
        "mode": "ellipse_fit",
        "source_center_x_px": center_x,
        "source_center_y_px": center_y,
        "source_major_diameter_px": major,
        "source_minor_diameter_px": minor,
        "source_major_axis_angle_deg": angle_deg,
        "minor_axis_stretch": scale_minor,
        "physical_disk_diameter": physical_diameter,
        "units_per_pixel": units_per_pixel,
        "output_width_px": output_width,
        "output_height_px": output_height,
    }

    return RectificationResult(
        image_rgba=rectified,
        anchor_pixel=(
            float(rectified_center[0]),
            float(rectified_center[1]),
        ),
        units_per_pixel=units_per_pixel,
        metadata=metadata,
    )


def rectify_four_point_perspective(
    image_rgba: np.ndarray,
    points: np.ndarray,
    physical_width: float,
    physical_height: float,
    output_long_side_px: int,
) -> RectificationResult:
    """Rectify a planar rectangle from TL, TR, BR, BL source points."""
    if len(points) != 4:
        raise ValueError(
            "Exactly four source points are required in this order: "
            "top-left, top-right, bottom-right, bottom-left."
        )

    if physical_width <= 0 or physical_height <= 0:
        raise ValueError("Physical width and height must be positive.")

    if output_long_side_px < 100:
        raise ValueError("Output long side must be at least 100 pixels.")

    pixels_per_unit = output_long_side_px / max(
        physical_width,
        physical_height,
    )

    output_width = max(
        2,
        int(round(physical_width * pixels_per_unit)),
    )
    output_height = max(
        2,
        int(round(physical_height * pixels_per_unit)),
    )

    source = np.asarray(points, dtype=np.float32)
    destination = np.array(
        [
            [0.0, 0.0],
            [output_width - 1.0, 0.0],
            [output_width - 1.0, output_height - 1.0],
            [0.0, output_height - 1.0],
        ],
        dtype=np.float32,
    )

    homography = cv2.getPerspectiveTransform(source, destination)

    rectified = cv2.warpPerspective(
        image_rgba,
        homography,
        (output_width, output_height),
        flags=cv2.INTER_CUBIC,
        borderMode=cv2.BORDER_CONSTANT,
        borderValue=(0, 0, 0, 0),
    )

    units_per_pixel_x = physical_width / max(output_width - 1, 1)
    units_per_pixel_y = physical_height / max(output_height - 1, 1)
    units_per_pixel = float(
        0.5 * (units_per_pixel_x + units_per_pixel_y)
    )

    metadata = {
        "mode": "four_point_perspective",
        "physical_width": physical_width,
        "physical_height": physical_height,
        "output_width_px": output_width,
        "output_height_px": output_height,
        "units_per_pixel_x": units_per_pixel_x,
        "units_per_pixel_y": units_per_pixel_y,
        "units_per_pixel": units_per_pixel,
        "source_points_order": "top-left, top-right, bottom-right, bottom-left",
    }

    return RectificationResult(
        image_rgba=rectified,
        anchor_pixel=(
            0.5 * (output_width - 1),
            0.5 * (output_height - 1),
        ),
        units_per_pixel=units_per_pixel,
        metadata=metadata,
    )


def no_rectification_result(
    image_rgba: np.ndarray,
) -> RectificationResult:
    """Return the original image for free transform only."""
    height, width = image_rgba.shape[:2]

    return RectificationResult(
        image_rgba=image_rgba.copy(),
        anchor_pixel=(
            0.5 * (width - 1),
            0.5 * (height - 1),
        ),
        units_per_pixel=None,
        metadata={
            "mode": "free_transform_only",
            "output_width_px": width,
            "output_height_px": height,
        },
    )


def auto_suggest_ellipse(
    image_rgba: np.ndarray,
) -> tuple[float, float, float, float, float]:
    """Experimental automatic ellipse suggestion from image contours."""
    rgb = image_rgba[:, :, :3]
    gray = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY)
    blurred = cv2.GaussianBlur(gray, (7, 7), 1.5)
    edges = cv2.Canny(blurred, 50, 150)

    contours, _ = cv2.findContours(
        edges,
        cv2.RETR_LIST,
        cv2.CHAIN_APPROX_NONE,
    )

    height, width = gray.shape
    image_area = float(width * height)
    image_center = np.array(
        [0.5 * width, 0.5 * height],
        dtype=float,
    )
    image_diagonal = float(np.hypot(width, height))

    best_score = -np.inf
    best_parameters: Optional[
        tuple[float, float, float, float, float]
    ] = None

    for contour in contours:
        if len(contour) < 20:
            continue

        try:
            parameters = normalized_ellipse_parameters(
                cv2.fitEllipse(contour)
            )
        except cv2.error:
            continue

        center_x, center_y, major, minor, angle = parameters

        if major <= 0 or minor <= 0:
            continue

        ellipse_area = np.pi * major * minor / 4.0
        area_fraction = ellipse_area / image_area
        axis_ratio = minor / major

        if not (0.03 <= area_fraction <= 1.2):
            continue

        if not (0.25 <= axis_ratio <= 1.0):
            continue

        if major < 0.15 * min(width, height):
            continue

        center_distance = np.linalg.norm(
            np.array([center_x, center_y]) - image_center
        ) / max(image_diagonal, 1e-9)

        contour_length = cv2.arcLength(contour, True)
        expected_circumference = np.pi * (
            3.0 * (major + minor)
            - np.sqrt(
                max(
                    (3.0 * major + minor)
                    * (major + 3.0 * minor),
                    0.0,
                )
            )
        )

        coverage = min(
            contour_length / max(expected_circumference, 1e-9),
            1.5,
        )

        score = (
            4.0 * area_fraction
            + 1.5 * axis_ratio
            + 1.0 * coverage
            - 1.5 * center_distance
        )

        if score > best_score:
            best_score = score
            best_parameters = parameters

    if best_parameters is None:
        raise ValueError(
            "No reliable ellipse candidate was found. "
            "Select visible disk-edge points manually."
        )

    return best_parameters


def sample_ellipse_points(
    parameters: tuple[float, float, float, float, float],
    count: int = 36,
) -> np.ndarray:
    """Generate points on an ellipse for visual inspection and refitting."""
    center_x, center_y, major, minor, angle_deg = parameters

    theta = np.linspace(
        0.0,
        2.0 * np.pi,
        count,
        endpoint=False,
    )

    local = np.column_stack(
        [
            0.5 * major * np.cos(theta),
            0.5 * minor * np.sin(theta),
        ]
    )

    angle = np.deg2rad(angle_deg)
    rotation = np.array(
        [
            [np.cos(angle), -np.sin(angle)],
            [np.sin(angle), np.cos(angle)],
        ]
    )

    return local @ rotation.T + np.array(
        [center_x, center_y]
    )


class RectificationCanvas(FigureCanvasQTAgg):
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


class ImageRectificationDialog(QDialog):
    """Interactive photograph rectification dialog."""

    def __init__(
        self,
        image_rgba: np.ndarray,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)

        self.setWindowTitle("Reference Image Rectification")
        self.resize(1450, 850)

        self.original_image = image_rgba.copy()
        self.working_image = image_rgba.copy()
        self.points: list[tuple[float, float]] = []

        self.preview_result: Optional[RectificationResult] = None
        self.fitted_ellipse: Optional[
            tuple[float, float, float, float, float]
        ] = None

        self.crop_start: Optional[tuple[float, float]] = None
        self.crop_current: Optional[tuple[float, float]] = None
        self.crop_mode = False
        self._source_plot_initialized = False
        self._reset_source_view_next = True

        self._build_ui()
        self._connect_events()
        self.update_instruction_text()
        self.plot_source()
        self.plot_preview()

    def _build_ui(self) -> None:
        root_layout = QVBoxLayout(self)

        top_layout = QHBoxLayout()
        root_layout.addLayout(top_layout)

        controls_group = QGroupBox("Rectification Settings")
        controls_layout = QVBoxLayout(controls_group)

        form = QFormLayout()

        self.mode_combo = QComboBox()
        self.mode_combo.addItems(
            [
                "Ellipse Fit",
                "Four-Point Perspective",
                "Free Transform Only",
            ]
        )
        self.mode_combo.currentIndexChanged.connect(
            self.on_mode_changed
        )
        form.addRow("Mode", self.mode_combo)

        self.physical_diameter_spin = QDoubleSpinBox()
        self.physical_diameter_spin.setRange(1e-6, 1e9)
        self.physical_diameter_spin.setDecimals(6)
        self.physical_diameter_spin.setValue(100.0)
        self.physical_diameter_spin.setKeyboardTracking(False)
        form.addRow(
            "Physical disk diameter",
            self.physical_diameter_spin,
        )

        self.physical_width_spin = QDoubleSpinBox()
        self.physical_width_spin.setRange(1e-6, 1e9)
        self.physical_width_spin.setDecimals(6)
        self.physical_width_spin.setValue(100.0)
        self.physical_width_spin.setKeyboardTracking(False)
        form.addRow(
            "Perspective physical width",
            self.physical_width_spin,
        )

        self.physical_height_spin = QDoubleSpinBox()
        self.physical_height_spin.setRange(1e-6, 1e9)
        self.physical_height_spin.setDecimals(6)
        self.physical_height_spin.setValue(100.0)
        self.physical_height_spin.setKeyboardTracking(False)
        form.addRow(
            "Perspective physical height",
            self.physical_height_spin,
        )

        self.output_long_side_spin = QSpinBox()
        self.output_long_side_spin.setRange(200, 5000)
        self.output_long_side_spin.setValue(1400)
        form.addRow(
            "Perspective output long side",
            self.output_long_side_spin,
        )

        controls_layout.addLayout(form)

        self.instruction_label = QLabel()
        self.instruction_label.setWordWrap(True)
        self.instruction_label.setStyleSheet("color: #444;")
        controls_layout.addWidget(self.instruction_label)

        point_buttons = QHBoxLayout()

        self.undo_point_button = QPushButton("Undo Point")
        self.undo_point_button.clicked.connect(self.undo_point)
        point_buttons.addWidget(self.undo_point_button)

        self.clear_points_button = QPushButton("Clear Points")
        self.clear_points_button.clicked.connect(self.clear_points)
        point_buttons.addWidget(self.clear_points_button)

        controls_layout.addLayout(point_buttons)

        self.auto_ellipse_button = QPushButton(
            "Auto Suggest Ellipse (Experimental)"
        )
        self.auto_ellipse_button.clicked.connect(
            self.auto_suggest_ellipse_clicked
        )
        controls_layout.addWidget(self.auto_ellipse_button)

        crop_buttons = QHBoxLayout()

        self.crop_button = QPushButton("Crop by Drag")
        self.crop_button.setCheckable(True)
        self.crop_button.toggled.connect(
            self.on_crop_mode_toggled
        )
        crop_buttons.addWidget(self.crop_button)

        self.reset_source_button = QPushButton("Reset Source Image")
        self.reset_source_button.clicked.connect(
            self.reset_source_image
        )
        crop_buttons.addWidget(self.reset_source_button)

        controls_layout.addLayout(crop_buttons)

        self.calculate_button = QPushButton("Calculate Preview")
        self.calculate_button.clicked.connect(
            self.calculate_preview
        )
        controls_layout.addWidget(self.calculate_button)

        self.point_count_label = QLabel("Selected points: 0")
        controls_layout.addWidget(self.point_count_label)

        controls_layout.addStretch(1)
        top_layout.addWidget(controls_group, 0)

        source_widget = QWidget()
        source_layout = QVBoxLayout(source_widget)
        source_layout.setContentsMargins(0, 0, 0, 0)
        source_layout.addWidget(QLabel("Source Photograph"))

        self.source_canvas = RectificationCanvas()
        self.source_toolbar = NavigationToolbar2QT(
            self.source_canvas,
            self,
        )
        source_layout.addWidget(self.source_toolbar)
        source_layout.addWidget(self.source_canvas, 1)

        preview_widget = QWidget()
        preview_layout = QVBoxLayout(preview_widget)
        preview_layout.setContentsMargins(0, 0, 0, 0)
        preview_layout.addWidget(QLabel("Rectified Preview"))

        self.preview_canvas = RectificationCanvas()
        self.preview_toolbar = NavigationToolbar2QT(
            self.preview_canvas,
            self,
        )
        preview_layout.addWidget(self.preview_toolbar)
        preview_layout.addWidget(self.preview_canvas, 1)

        top_layout.addWidget(source_widget, 1)
        top_layout.addWidget(preview_widget, 1)

        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok
            | QDialogButtonBox.StandardButton.Cancel
        )

        self.apply_button = button_box.button(
            QDialogButtonBox.StandardButton.Ok
        )
        self.apply_button.setText("Apply Rectification")
        self.apply_button.setEnabled(False)

        button_box.accepted.connect(self.accept_result)
        button_box.rejected.connect(self.reject)

        root_layout.addWidget(button_box)

        self.on_mode_changed()

    def _connect_events(self) -> None:
        canvas = self.source_canvas

        canvas.mpl_connect(
            "button_press_event",
            self.on_source_press,
        )
        canvas.mpl_connect(
            "motion_notify_event",
            self.on_source_motion,
        )
        canvas.mpl_connect(
            "button_release_event",
            self.on_source_release,
        )

    def current_mode(self) -> str:
        return self.mode_combo.currentText()

    def on_mode_changed(self) -> None:
        mode = self.current_mode()

        ellipse_mode = mode == "Ellipse Fit"
        perspective_mode = mode == "Four-Point Perspective"

        self.physical_diameter_spin.setEnabled(ellipse_mode)
        self.auto_ellipse_button.setEnabled(ellipse_mode)

        self.physical_width_spin.setEnabled(perspective_mode)
        self.physical_height_spin.setEnabled(perspective_mode)
        self.output_long_side_spin.setEnabled(perspective_mode)

        self.points.clear()
        self.fitted_ellipse = None
        self.preview_result = None
        self.apply_button.setEnabled(False)

        self.update_instruction_text()
        self.update_point_count()
        self._reset_source_view_next = True
        self.plot_source()
        self.plot_preview()

    def update_instruction_text(self) -> None:
        mode = self.current_mode()

        if mode == "Ellipse Fit":
            text = (
                "Click at least five visible points on the real disk edge. "
                "Use points distributed around the visible circumference and "
                "avoid clamps, shadows, labels, and painted marks. "
                "Then click Calculate Preview."
            )
        elif mode == "Four-Point Perspective":
            text = (
                "Click exactly four coplanar reference points in this order: "
                "top-left, top-right, bottom-right, bottom-left. "
                "The reference rectangle must lie in the same physical plane "
                "as the disk surface."
            )
        else:
            text = (
                "No perspective correction will be applied. "
                "The original photograph will be returned for manual overlay "
                "translation, uniform scaling, and rotation."
            )

        if self.crop_mode:
            text = (
                "Crop mode is active. Click and drag a rectangle on the "
                "source photograph, then release to crop."
            )

        self.instruction_label.setText(text)

    def update_point_count(self) -> None:
        self.point_count_label.setText(
            f"Selected points: {len(self.points)}"
        )

    def on_crop_mode_toggled(self, checked: bool) -> None:
        self.crop_mode = checked
        self.crop_start = None
        self.crop_current = None

        self.crop_button.setText(
            "Drag Crop Rectangle"
            if checked
            else "Crop by Drag"
        )

        self.update_instruction_text()
        self.plot_source()

    def reset_source_image(self) -> None:
        self.working_image = self.original_image.copy()
        self.points.clear()
        self.fitted_ellipse = None
        self.preview_result = None
        self.apply_button.setEnabled(False)
        self.update_point_count()
        self.plot_source()
        self.plot_preview()

    def undo_point(self) -> None:
        if self.points:
            self.points.pop()
            self.fitted_ellipse = None
            self.preview_result = None
            self.apply_button.setEnabled(False)
            self.update_point_count()
            self.plot_source()
            self.plot_preview()

    def clear_points(self) -> None:
        self.points.clear()
        self.fitted_ellipse = None
        self.preview_result = None
        self.apply_button.setEnabled(False)
        self.update_point_count()
        self.plot_source()
        self.plot_preview()

    def auto_suggest_ellipse_clicked(self) -> None:
        try:
            parameters = auto_suggest_ellipse(
                self.working_image
            )

            self.fitted_ellipse = parameters
            sampled = sample_ellipse_points(
                parameters,
                count=36,
            )
            self.points = [
                (float(point[0]), float(point[1]))
                for point in sampled
            ]

            self.update_point_count()
            self.plot_source()

            QMessageBox.information(
                self,
                "Automatic Suggestion",
                "An ellipse candidate was generated. "
                "Inspect the overlay carefully before applying it. "
                "Manual edge-point selection is more reliable when the "
                "photograph contains clamps, shadows, or strong background edges.",
            )

        except Exception as exc:
            QMessageBox.warning(
                self,
                "Automatic Suggestion Failed",
                str(exc),
            )

    def calculate_preview(self) -> None:
        try:
            mode = self.current_mode()

            if mode == "Ellipse Fit":
                points = np.asarray(self.points, dtype=float)
                self.fitted_ellipse = fit_ellipse_from_points(points)

                self.preview_result = affine_rectify_ellipse(
                    self.working_image,
                    self.fitted_ellipse,
                    self.physical_diameter_spin.value(),
                )

            elif mode == "Four-Point Perspective":
                points = np.asarray(self.points, dtype=float)

                self.preview_result = rectify_four_point_perspective(
                    self.working_image,
                    points,
                    self.physical_width_spin.value(),
                    self.physical_height_spin.value(),
                    self.output_long_side_spin.value(),
                )

            else:
                self.preview_result = no_rectification_result(
                    self.working_image
                )

            self.apply_button.setEnabled(True)
            self.plot_source()
            self.plot_preview()

        except Exception as exc:
            self.preview_result = None
            self.apply_button.setEnabled(False)

            QMessageBox.warning(
                self,
                "Rectification Failed",
                str(exc),
            )

    def accept_result(self) -> None:
        if self.preview_result is None:
            self.calculate_preview()

        if self.preview_result is not None:
            self.accept()

    def result_data(self) -> RectificationResult:
        if self.preview_result is None:
            raise RuntimeError(
                "No rectification result is available."
            )
        return self.preview_result

    def on_source_press(self, event) -> None:
        if (
            event.inaxes is not self.source_canvas.ax
            or event.xdata is None
            or event.ydata is None
            or (self.source_toolbar.mode and not self.crop_mode)
        ):
            return

        if self.crop_mode:
            self.crop_start = (
                float(event.xdata),
                float(event.ydata),
            )
            self.crop_current = self.crop_start
            self.plot_source()
            return

        mode = self.current_mode()

        if mode == "Free Transform Only":
            return

        if mode == "Four-Point Perspective" and len(self.points) >= 4:
            QMessageBox.information(
                self,
                "Four Points Already Selected",
                "Use Undo Point or Clear Points before selecting another point.",
            )
            return

        self.points.append(
            (float(event.xdata), float(event.ydata))
        )
        self.fitted_ellipse = None
        self.preview_result = None
        self.apply_button.setEnabled(False)
        self.update_point_count()
        self.plot_source()
        self.plot_preview()

    def on_source_motion(self, event) -> None:
        if (
            not self.crop_mode
            or self.crop_start is None
            or event.inaxes is not self.source_canvas.ax
            or event.xdata is None
            or event.ydata is None
        ):
            return

        self.crop_current = (
            float(event.xdata),
            float(event.ydata),
        )
        self.plot_source()

    def on_source_release(self, event) -> None:
        if (
            not self.crop_mode
            or self.crop_start is None
            or self.crop_current is None
        ):
            return

        x1, y1 = self.crop_start
        x2, y2 = self.crop_current

        self.crop_start = None
        self.crop_current = None

        height, width = self.working_image.shape[:2]

        left = int(np.floor(min(x1, x2)))
        right = int(np.ceil(max(x1, x2)))
        top = int(np.floor(min(y1, y2)))
        bottom = int(np.ceil(max(y1, y2)))

        left = int(np.clip(left, 0, width - 1))
        right = int(np.clip(right, 1, width))
        top = int(np.clip(top, 0, height - 1))
        bottom = int(np.clip(bottom, 1, height))

        if right - left < 20 or bottom - top < 20:
            QMessageBox.warning(
                self,
                "Crop Rejected",
                "The selected crop rectangle is too small.",
            )
            self.plot_source()
            return

        self.working_image = self.working_image[
            top:bottom,
            left:right,
        ].copy()

        self.points.clear()
        self.fitted_ellipse = None
        self.preview_result = None
        self.apply_button.setEnabled(False)
        self.update_point_count()

        self.crop_button.setChecked(False)
        self._reset_source_view_next = True
        self.plot_source()
        self.plot_preview()

    def plot_source(self) -> None:
        ax = self.source_canvas.ax
        previous_xlim = ax.get_xlim()
        previous_ylim = ax.get_ylim()
        preserve_view = bool(getattr(self, "_source_plot_initialized", False)) and not bool(getattr(self, "_reset_source_view_next", False))
        ax.clear()

        ax.imshow(
            self.working_image,
            origin="upper",
        )

        if self.points:
            points = np.asarray(self.points)
            ax.scatter(
                points[:, 0],
                points[:, 1],
                s=38,
                facecolors="none",
                edgecolors="red",
                linewidths=1.8,
                zorder=5,
            )

            for index, point in enumerate(
                points,
                start=1,
            ):
                ax.text(
                    point[0] + 4,
                    point[1] - 4,
                    str(index),
                    color="red",
                    fontsize=8,
                    zorder=6,
                )

        mode = self.current_mode()
        ellipse_parameters = self.fitted_ellipse

        if (
            ellipse_parameters is None
            and mode == "Ellipse Fit"
            and len(self.points) >= 5
        ):
            try:
                ellipse_parameters = fit_ellipse_from_points(
                    np.asarray(self.points)
                )
            except Exception:
                ellipse_parameters = None

        if ellipse_parameters is not None:
            center_x, center_y, major, minor, angle = (
                ellipse_parameters
            )

            patch = Ellipse(
                (center_x, center_y),
                width=major,
                height=minor,
                angle=angle,
                fill=False,
                linewidth=2.2,
                edgecolor="lime",
                zorder=4,
            )
            ax.add_patch(patch)

            ax.scatter(
                [center_x],
                [center_y],
                marker="+",
                s=120,
                color="lime",
                linewidths=2,
                zorder=6,
            )

        if mode == "Four-Point Perspective" and len(self.points) >= 2:
            points = np.asarray(self.points)

            ax.plot(
                points[:, 0],
                points[:, 1],
                linewidth=1.5,
                color="cyan",
                zorder=4,
            )

            if len(points) == 4:
                closed = np.vstack([points, points[0]])
                ax.plot(
                    closed[:, 0],
                    closed[:, 1],
                    linewidth=2.0,
                    color="cyan",
                    zorder=4,
                )

        if (
            self.crop_start is not None
            and self.crop_current is not None
        ):
            x1, y1 = self.crop_start
            x2, y2 = self.crop_current

            rectangle = Rectangle(
                (min(x1, x2), min(y1, y2)),
                abs(x2 - x1),
                abs(y2 - y1),
                fill=False,
                edgecolor="yellow",
                linewidth=2,
                zorder=10,
            )
            ax.add_patch(rectangle)

        ax.set_title("Source Photograph")
        if preserve_view:
            ax.set_xlim(previous_xlim)
            ax.set_ylim(previous_ylim)
        else:
            ax.set_xlim(0, self.working_image.shape[1])
            ax.set_ylim(self.working_image.shape[0], 0)
        ax.set_aspect("equal", adjustable="box")
        self._source_plot_initialized = True
        self._reset_source_view_next = False
        self.source_canvas.draw_idle()

    def plot_preview(self) -> None:
        ax = self.preview_canvas.ax
        ax.clear()

        if self.preview_result is None:
            ax.text(
                0.5,
                0.5,
                "Click Calculate Preview",
                transform=ax.transAxes,
                ha="center",
                va="center",
                fontsize=14,
            )
            ax.set_axis_off()
        else:
            ax.imshow(
                self.preview_result.image_rgba,
                origin="upper",
            )

            anchor_x, anchor_y = (
                self.preview_result.anchor_pixel
            )

            ax.scatter(
                [anchor_x],
                [anchor_y],
                marker="+",
                s=140,
                linewidths=2,
                color="red",
            )

            ax.set_title("Rectified Preview")
            ax.set_xlim(
                0,
                self.preview_result.image_rgba.shape[1],
            )
            ax.set_ylim(
                self.preview_result.image_rgba.shape[0],
                0,
            )
            ax.set_aspect("equal", adjustable="box")

        self.preview_canvas.draw_idle()
