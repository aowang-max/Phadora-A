# -*- coding: utf-8 -*-
"""Geometry and row-wise coordinate correction logic."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Optional

import numpy as np
import pandas as pd




NO_BACKGROUND_TOKEN = "__PHANDORA_NO_BACKGROUND__"


def is_no_background_selection(value: Any) -> bool:
    """Return True when the UI explicitly requests no background cluster."""
    return isinstance(value, str) and value == NO_BACKGROUND_TOKEN


def normalize_label(value: Any) -> str:
    """Normalize cluster values so that 1, 1.0, and '1' can match."""
    if pd.isna(value):
        return ""

    text = str(value).strip()

    try:
        number = float(text)
        if number.is_integer():
            return str(int(number))
    except Exception:
        pass

    return text.casefold()


def auto_find_column(columns: list[str], kind: str) -> Optional[str]:
    """Guess the X, Y, or Cluster column from common names."""
    cleaned = {
        col: "".join(ch for ch in col.casefold() if ch.isalnum())
        for col in columns
    }

    candidates = {
        "x": [
            "x",
            "xcoordinate",
            "xcoord",
            "coordx",
            "xposition",
            "positionx",
            "xmm",
        ],
        "y": [
            "y",
            "ycoordinate",
            "ycoord",
            "coordy",
            "yposition",
            "positiony",
            "ymm",
        ],
        "cluster": [
            "cluster",
            "phase",
            "class",
            "label",
            "clusternumber",
            "phasecluster",
        ],
    }[kind]

    for candidate in candidates:
        for original, value in cleaned.items():
            if value == candidate:
                return original

    for candidate in candidates:
        for original, value in cleaned.items():
            if candidate in value:
                return original

    return None


def make_row_key(
    y: np.ndarray,
    tolerance: Optional[float],
    decimals: int,
) -> np.ndarray:
    """Group nearly equal Y values into the same scan row."""
    y = np.asarray(y, dtype=float)

    if tolerance is None:
        return np.round(y, decimals=decimals)

    if tolerance <= 0:
        raise ValueError("Y-row tolerance must be positive.")

    return np.round(y / tolerance) * tolerance


@dataclass
class CutLine:
    """Infinite line defined by two user-drawn points."""

    x1: float
    y1: float
    x2: float
    y2: float

    @property
    def dx(self) -> float:
        return self.x2 - self.x1

    @property
    def dy(self) -> float:
        return self.y2 - self.y1

    @property
    def length(self) -> float:
        return float(np.hypot(self.dx, self.dy))

    @property
    def angle_deg(self) -> float:
        return float(np.degrees(np.arctan2(self.dy, self.dx)))

    def signed_cross(self, x: float, y: float) -> float:
        return self.dx * (y - self.y1) - self.dy * (x - self.x1)

    def distance_to_point(self, x: float, y: float) -> float:
        if self.length <= 1e-15:
            return np.inf
        return abs(self.signed_cross(x, y)) / self.length


def center_keep_sign(
    line: CutLine,
    center_x: float,
    center_y: float,
) -> float:
    """Return the sign that retains the side containing the circle center."""
    value = line.signed_cross(center_x, center_y)

    if abs(value) <= 1e-12 * max(line.length, 1.0):
        raise ValueError(
            "A cut line cannot pass through the circle center because "
            "the retained side would be ambiguous."
        )

    return 1.0 if value > 0 else -1.0


def line_circle_chord(
    line: CutLine,
    center_x: float,
    center_y: float,
    radius: float,
) -> Optional[tuple[tuple[float, float], tuple[float, float]]]:
    """Return the two line-circle intersection points."""
    vx = line.dx
    vy = line.dy
    length2 = vx * vx + vy * vy

    if length2 <= 1e-20:
        return None

    projection = (
        (center_x - line.x1) * vx
        + (center_y - line.y1) * vy
    ) / length2

    px = line.x1 + projection * vx
    py = line.y1 + projection * vy
    distance2 = (px - center_x) ** 2 + (py - center_y) ** 2

    if distance2 >= radius**2:
        return None

    half_parameter = np.sqrt(
        max(radius**2 - distance2, 0.0) / length2
    )

    point_1 = (
        px - half_parameter * vx,
        py - half_parameter * vy,
    )
    point_2 = (
        px + half_parameter * vx,
        py + half_parameter * vy,
    )

    return point_1, point_2


def clip_polygon_with_line(
    polygon: np.ndarray,
    line: CutLine,
    keep_sign: float,
) -> np.ndarray:
    """Clip a polygon by the center-side half-plane of one line."""
    if polygon.size == 0:
        return polygon

    output: list[np.ndarray] = []
    count = len(polygon)

    def signed_value(point: np.ndarray) -> float:
        return keep_sign * line.signed_cross(
            float(point[0]),
            float(point[1]),
        )

    for index in range(count):
        current = polygon[index]
        previous = polygon[index - 1]

        current_value = signed_value(current)
        previous_value = signed_value(previous)

        current_inside = current_value >= -1e-12
        previous_inside = previous_value >= -1e-12

        if current_inside:
            if not previous_inside:
                denominator = previous_value - current_value
                if abs(denominator) > 1e-20:
                    t = previous_value / denominator
                    output.append(previous + t * (current - previous))
            output.append(current)

        elif previous_inside:
            denominator = previous_value - current_value
            if abs(denominator) > 1e-20:
                t = previous_value / denominator
                output.append(previous + t * (current - previous))

    if not output:
        return np.empty((0, 2), dtype=float)

    return np.asarray(output, dtype=float)


def custom_boundary_polygon(
    center_x: float,
    center_y: float,
    radius: float,
    cut_lines: list[CutLine],
    circle_samples: int = 1440,
) -> np.ndarray:
    """Build the target boundary as a circle clipped by all cut lines."""
    theta = np.linspace(
        0.0,
        2.0 * np.pi,
        circle_samples,
        endpoint=False,
    )

    polygon = np.column_stack(
        [
            center_x + radius * np.cos(theta),
            center_y + radius * np.sin(theta),
        ]
    )

    for line in cut_lines:
        sign = center_keep_sign(line, center_x, center_y)
        polygon = clip_polygon_with_line(polygon, line, sign)

        if polygon.size == 0:
            break

    return polygon


def target_interval_at_y(
    y_value: float,
    center_x: float,
    center_y: float,
    radius: float,
    cut_lines: list[CutLine],
) -> Optional[tuple[float, float]]:
    """Return the horizontal target interval at one Y coordinate."""
    dy_circle = y_value - center_y

    if abs(dy_circle) > radius + 1e-12:
        return None

    half_width = float(
        np.sqrt(max(radius**2 - dy_circle**2, 0.0))
    )

    left = center_x - half_width
    right = center_x + half_width

    for line in cut_lines:
        sign = center_keep_sign(line, center_x, center_y)

        # sign * [dx*(y-y1) - dy*(x-x1)] >= 0
        coefficient_x = -sign * line.dy
        constant = sign * (
            line.dx * (y_value - line.y1)
            + line.dy * line.x1
        )

        if abs(coefficient_x) <= 1e-14:
            if constant < -1e-12:
                return None
            continue

        boundary_x = -constant / coefficient_x

        if coefficient_x > 0:
            left = max(left, boundary_x)
        else:
            right = min(right, boundary_x)

        if left > right + 1e-12:
            return None

    if left > right:
        midpoint = 0.5 * (left + right)
        left = midpoint
        right = midpoint

    return float(left), float(right)


@dataclass
class CorrectionResult:
    data: pd.DataFrame
    row_model: pd.DataFrame
    boundary_check: pd.DataFrame
    cuts: pd.DataFrame
    target_boundary: pd.DataFrame
    diagnostics: dict[str, Any]


def correct_x_by_row_custom_edge(
    data: pd.DataFrame,
    x_col: str,
    y_col: str,
    cluster_col: str,
    background_cluster: Any,
    center_x: float,
    center_y: float,
    target_radius: float,
    cut_lines: list[CutLine],
    y_group_tolerance: Optional[float],
    y_round_decimals: int,
    transform_background: bool,
) -> CorrectionResult:
    """Keep Y unchanged and remap X row by row to the custom target."""
    if target_radius <= 0:
        raise ValueError("Target radius must be positive.")

    required = [x_col, y_col, cluster_col]
    missing = [col for col in required if col not in data.columns]

    if missing:
        raise KeyError(f"Missing columns: {missing}")

    x = pd.to_numeric(data[x_col], errors="coerce").to_numpy(float)
    y = pd.to_numeric(data[y_col], errors="coerce").to_numpy(float)
    finite = np.isfinite(x) & np.isfinite(y)

    labels = data[cluster_col].map(normalize_label).to_numpy()
    no_background = is_no_background_selection(background_cluster)
    if no_background:
        is_background = np.zeros_like(finite, dtype=bool)
        background_norm = ""
    else:
        background_norm = normalize_label(background_cluster)
        is_background = labels == background_norm
    is_film = finite & (~is_background)

    if int(is_film.sum()) < 10:
        raise ValueError(
            f"Only {int(is_film.sum())} film points were found. "
            "Check the background cluster and selected columns."
        )

    for index, line in enumerate(cut_lines, start=1):
        if line.length <= 1e-12:
            raise ValueError(f"Cut line {index} has zero length.")
        center_keep_sign(line, center_x, center_y)

    row_key = make_row_key(
        y,
        tolerance=y_group_tolerance,
        decimals=y_round_decimals,
    )

    x_new = x.copy()
    row_records: list[dict[str, Any]] = []
    boundary_records: list[dict[str, Any]] = []
    invalid_film_rows: list[float] = []

    unique_rows = np.unique(row_key[finite])

    for key in np.sort(unique_rows):
        row_mask = finite & (row_key == key)
        film_mask = row_mask & is_film

        row_positions = np.flatnonzero(row_mask)
        film_positions = np.flatnonzero(film_mask)
        y_row = float(np.median(y[row_positions]))

        target_interval = target_interval_at_y(
            y_value=y_row,
            center_x=center_x,
            center_y=center_y,
            radius=target_radius,
            cut_lines=cut_lines,
        )

        if len(film_positions) == 0:
            row_records.append(
                {
                    "y_row": y_row,
                    "all_point_count": len(row_positions),
                    "film_point_count": 0,
                    "old_left": np.nan,
                    "old_right": np.nan,
                    "old_width": np.nan,
                    "target_left": (
                        np.nan if target_interval is None else target_interval[0]
                    ),
                    "target_right": (
                        np.nan if target_interval is None else target_interval[1]
                    ),
                    "target_width": (
                        np.nan
                        if target_interval is None
                        else target_interval[1] - target_interval[0]
                    ),
                    "x_scale": np.nan,
                    "x_shift": np.nan,
                    "status": "background_only_unchanged",
                }
            )
            continue

        if target_interval is None:
            invalid_film_rows.append(y_row)
            continue

        target_left, target_right = target_interval
        target_width = target_right - target_left

        old_left = float(np.min(x[film_positions]))
        old_right = float(np.max(x[film_positions]))
        old_width = old_right - old_left

        if len(film_positions) >= 2 and old_width > 1e-12:
            scale = target_width / old_width
            shift = target_left - scale * old_left

            positions_to_transform = (
                row_positions
                if transform_background
                else film_positions
            )

            x_new[positions_to_transform] = (
                scale * x[positions_to_transform] + shift
            )
            status = "affine_scaled"

        else:
            target_midpoint = 0.5 * (
                target_left + target_right
            )
            single_x = float(x[film_positions[0]])
            scale = 1.0
            shift = target_midpoint - single_x

            positions_to_transform = (
                row_positions
                if transform_background
                else film_positions
            )

            x_new[positions_to_transform] = (
                x[positions_to_transform] + shift
            )
            status = "single_point_shifted"

        corrected_left = float(np.min(x_new[film_positions]))
        corrected_right = float(np.max(x_new[film_positions]))

        row_records.append(
            {
                "y_row": y_row,
                "all_point_count": len(row_positions),
                "film_point_count": len(film_positions),
                "old_left": old_left,
                "old_right": old_right,
                "old_width": old_width,
                "target_left": target_left,
                "target_right": target_right,
                "target_width": target_width,
                "x_scale": scale,
                "x_shift": shift,
                "status": status,
            }
        )

        boundary_records.append(
            {
                "y_row": y_row,
                "corrected_left": corrected_left,
                "target_left": target_left,
                "left_error": corrected_left - target_left,
                "corrected_right": corrected_right,
                "target_right": target_right,
                "right_error": corrected_right - target_right,
            }
        )

    if invalid_film_rows:
        examples = ", ".join(
            f"{value:.6g}"
            for value in invalid_film_rows[:8]
        )

        raise ValueError(
            "The custom target boundary does not exist at one or more "
            "Y rows that still contain film points. Because Y is fixed, "
            "those rows cannot be corrected. Invalid Y examples: "
            f"{examples}"
        )

    result_data = data.copy()
    result_data["x_corrected"] = x_new
    result_data["y_corrected"] = y
    result_data["is_background"] = is_background
    result_data["y_row_group"] = row_key

    row_model = pd.DataFrame(row_records)
    boundary_check = pd.DataFrame(boundary_records)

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
                    center_x,
                    center_y,
                ),
                "intersects_current_circle": (
                    line_circle_chord(
                        line,
                        center_x,
                        center_y,
                        target_radius,
                    )
                    is not None
                ),
            }
            for index, line in enumerate(cut_lines, start=1)
        ]
    )

    polygon = custom_boundary_polygon(
        center_x,
        center_y,
        target_radius,
        cut_lines,
    )

    target_boundary_df = pd.DataFrame(
        polygon,
        columns=["x_target_boundary", "y_target_boundary"],
    )

    if len(boundary_check) > 0:
        max_left_error = float(
            boundary_check["left_error"].abs().max()
        )
        max_right_error = float(
            boundary_check["right_error"].abs().max()
        )
    else:
        max_left_error = np.nan
        max_right_error = np.nan

    diagnostics = {
        "film_point_count": int(is_film.sum()),
        "background_point_count": int(
            np.sum(finite & is_background)
        ),
        "no_background_selected": bool(no_background),
        "film_row_count": int(
            np.sum(row_model["film_point_count"] > 0)
        ),
        "background_only_row_count": int(
            np.sum(row_model["film_point_count"] == 0)
        ),
        "cut_line_count": len(cut_lines),
        "target_radius": float(target_radius),
        "max_abs_left_error": max_left_error,
        "max_abs_right_error": max_right_error,
    }

    return CorrectionResult(
        data=result_data,
        row_model=row_model,
        boundary_check=boundary_check,
        cuts=cuts_df,
        target_boundary=target_boundary_df,
        diagnostics=diagnostics,
    )
