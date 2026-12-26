"""Deterministic geometry, overlap, and text-overflow auditor for PPTX presentations."""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Literal

from pptx.presentation import Presentation

from officepilot.compiler.theme import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN

EMU_PER_INCH = 914_400.0
_BOUNDS_EPSILON_IN = 0.02
_OVERLAP_EPSILON_IN = 0.02
_BG_PREFIXES = ("bg_", "card_bg_", "rule_", "accent_bar_")


@dataclass(frozen=True, slots=True)
class LayoutIssue:
    """Single layout geometry or text-overflow finding."""

    slide_number: int
    shape_name: str
    severity: Literal["WARNING", "BLOCKER"]
    kind: Literal["OUT_OF_BOUNDS", "OVERLAP", "TEXT_OVERFLOW"]
    message: str


@dataclass(frozen=True, slots=True)
class _Box:
    name: str
    left: float
    top: float
    right: float
    bottom: float

    @property
    def width(self) -> float:
        return self.right - self.left

    @property
    def height(self) -> float:
        return self.bottom - self.top


def _to_inches(emu: int) -> float:
    return emu / EMU_PER_INCH


def _is_background_shape(name: str) -> bool:
    return name.startswith(_BG_PREFIXES)


def _boxes_overlap(a: _Box, b: _Box) -> bool:
    overlap_x = min(a.right, b.right) - max(a.left, b.left)
    overlap_y = min(a.bottom, b.bottom) - max(a.top, b.top)
    return overlap_x > _OVERLAP_EPSILON_IN and overlap_y > _OVERLAP_EPSILON_IN


def _estimate_text_height_in(shape: object, box: _Box) -> tuple[float, bool] | None:
    """Estimate wrapped text height in inches; return (required_h, has_overflow_risk)."""
    if not getattr(shape, "has_text_frame", False):
        return None
    tf = shape.text_frame  # type: ignore[attr-defined]
    text = tf.text or ""
    if not text.strip():
        return None

    margin_l = _to_inches(tf.margin_left or 0)
    margin_r = _to_inches(tf.margin_right or 0)
    margin_t = _to_inches(tf.margin_top or 0)
    margin_b = _to_inches(tf.margin_bottom or 0)
    usable_w = max(box.width - margin_l - margin_r, 0.1)
    usable_h = max(box.height - margin_t - margin_b, 0.05)

    total_h = 0.0
    for para in tf.paragraphs:
        p_text = para.text or ""
        font_pt = 10.0
        for run in para.runs:
            if run.font.size is not None:
                font_pt = float(run.font.size.pt)
                break
        if font_pt <= 0:
            font_pt = 10.0
        # Average glyph width approximation for Calibri/Arial ~0.50em.
        avg_char_in = (font_pt / 72.0) * 0.50
        chars_per_line = max(int(usable_w / max(avg_char_in, 0.01)), 1)
        lines = 0
        for seg in p_text.split("\n"):
            lines += max(1, math.ceil(len(seg) / chars_per_line))
        line_h_in = (font_pt / 72.0) * 1.18
        total_h += lines * line_h_in

    # Allow 15% breathing room for slight cross-platform font-metric differences.
    return total_h, total_h > (usable_h * 1.15)


def audit_presentation_layout(prs: Presentation) -> list[LayoutIssue]:
    """Inspect all slides for out-of-bounds shapes, collisions, and text overflow."""
    slide_w = _to_inches(prs.slide_width) if prs.slide_width else SLIDE_WIDTH_IN
    slide_h = _to_inches(prs.slide_height) if prs.slide_height else SLIDE_HEIGHT_IN
    issues: list[LayoutIssue] = []

    for slide_idx, slide in enumerate(prs.slides, start=1):
        content_boxes: list[_Box] = []

        for shape in slide.shapes:
            left = _to_inches(shape.left)
            top = _to_inches(shape.top)
            right = left + _to_inches(shape.width)
            bottom = top + _to_inches(shape.height)
            name = shape.name or f"shape_{shape.shape_id}"
            box = _Box(name=name, left=left, top=top, right=right, bottom=bottom)

            if (
                left < -_BOUNDS_EPSILON_IN
                or top < -_BOUNDS_EPSILON_IN
                or right > slide_w + _BOUNDS_EPSILON_IN
                or bottom > slide_h + _BOUNDS_EPSILON_IN
            ):
                issues.append(
                    LayoutIssue(
                        slide_number=slide_idx,
                        shape_name=name,
                        severity="BLOCKER",
                        kind="OUT_OF_BOUNDS",
                        message=(
                            f"Shape '{name}' exceeds slide bounds "
                            f"({left:.2f},{top:.2f})-({right:.2f},{bottom:.2f}) "
                            f"vs canvas ({slide_w:.2f}x{slide_h:.2f})."
                        ),
                    )
                )

            if not _is_background_shape(name):
                content_boxes.append(box)
                overflow = _estimate_text_height_in(shape, box)
                if overflow is not None and overflow[1]:
                    req_h = overflow[0]
                    issues.append(
                        LayoutIssue(
                            slide_number=slide_idx,
                            shape_name=name,
                            severity="WARNING",
                            kind="TEXT_OVERFLOW",
                            message=(
                                f"Text in '{name}' needs ~{req_h:.2f}\" height "
                                f"inside {box.height:.2f}\" box."
                            ),
                        )
                    )

        for i in range(len(content_boxes)):
            for j in range(i + 1, len(content_boxes)):
                a = content_boxes[i]
                b = content_boxes[j]
                if _boxes_overlap(a, b):
                    issues.append(
                        LayoutIssue(
                            slide_number=slide_idx,
                            shape_name=f"{a.name} <-> {b.name}",
                            severity="BLOCKER",
                            kind="OVERLAP",
                            message=(
                                f"Shapes '{a.name}' and '{b.name}' overlap on slide {slide_idx}."
                            ),
                        )
                    )

    return issues
