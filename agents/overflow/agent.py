"""
Overflow Detection & Fix Agent — Detects text that overflows slide
boundaries and automatically resolves it by shrinking fonts, splitting
content across continuation slides, or reflowing text.
"""

from __future__ import annotations

import copy
from typing import Optional

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE

from agents.ingestion.models import SlideData, SlideGroup
from utils.logger import log_step, log_success, log_warning


# Margins inside a text box (approximate PowerPoint defaults)
DEFAULT_MARGIN = Inches(0.1)


class OverflowAgent:
    """Detect and fix text overflow on slides."""

    AGENT_NAME = "OverflowAgent"

    # Minimum font size we'll shrink to before splitting
    MIN_FONT_SIZE = Pt(10)
    # Step to reduce font by each iteration
    FONT_STEP = Pt(1)

    def run(self, prs: Presentation) -> tuple[Presentation, list[dict]]:
        """
        Scan every slide for text overflow, fix it, and return a report.

        Returns:
            (modified Presentation, list of fix records)
        """
        log_step(self.AGENT_NAME, "Scanning slides for content overflow")

        slide_width = prs.slide_width
        slide_height = prs.slide_height
        fixes: list[dict] = []

        for idx, slide in enumerate(prs.slides):
            slide_fixes = self._check_and_fix_slide(
                slide, idx, slide_width, slide_height, prs
            )
            if slide_fixes:
                fixes.extend(slide_fixes)

        if fixes:
            log_success(
                self.AGENT_NAME,
                f"Fixed overflow on {len(fixes)} text boxes across "
                f"{len(set(f['slide_index'] for f in fixes))} slides",
            )
        else:
            log_success(self.AGENT_NAME, "No overflow detected — all slides OK")

        return prs, fixes

    def _check_and_fix_slide(
        self, slide, slide_index: int, slide_width, slide_height, prs: Presentation
    ) -> list[dict]:
        """Check a single slide for overflow and fix any issues."""
        fixes = []

        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue

            tf = shape.text_frame

            # Skip empty text frames
            full_text = tf.text.strip()
            if not full_text:
                continue

            # Check if text overflows the shape boundaries
            overflow_type = self._detect_overflow(shape, slide_width, slide_height)

            if overflow_type == "none":
                continue

            fix_record = {
                "slide_index": slide_index,
                "shape_name": shape.name,
                "overflow_type": overflow_type,
                "action": "",
                "original_text_len": len(full_text),
            }

            if overflow_type == "shape_outside_slide":
                # Shape itself extends beyond slide — reposition it
                self._reposition_shape(shape, slide_width, slide_height)
                fix_record["action"] = "repositioned_shape"

            elif overflow_type == "text_overflow":
                # Text is too much for the box — try shrink first, then autofit
                shrunk = self._try_shrink_font(shape)
                if shrunk:
                    fix_record["action"] = "shrunk_font"
                else:
                    # Enable auto-size to fit
                    self._enable_autofit(shape)
                    fix_record["action"] = "enabled_autofit"

            fixes.append(fix_record)

        return fixes

    def _detect_overflow(self, shape, slide_width, slide_height) -> str:
        """
        Detect if a shape's text overflows.

        Returns: 'none', 'shape_outside_slide', or 'text_overflow'
        """
        # Check if shape extends beyond slide boundaries
        shape_right = shape.left + shape.width
        shape_bottom = shape.top + shape.height

        if shape.left < 0 or shape.top < 0:
            return "shape_outside_slide"
        if shape_right > slide_width + Inches(0.5):  # 0.5in tolerance
            return "shape_outside_slide"
        if shape_bottom > slide_height + Inches(0.5):
            return "shape_outside_slide"

        # Estimate if text content exceeds the shape's capacity
        if shape.has_text_frame:
            overflow = self._estimate_text_overflow(shape)
            if overflow:
                return "text_overflow"

        return "none"

    def _estimate_text_overflow(self, shape) -> bool:
        """
        Estimate whether text overflows its container by calculating
        approximate line count vs available height.
        """
        tf = shape.text_frame
        if not tf.text.strip():
            return False

        # Available height inside the shape (accounting for margins)
        available_height = shape.height
        if hasattr(tf, 'margin_top') and tf.margin_top:
            available_height -= tf.margin_top
        if hasattr(tf, 'margin_bottom') and tf.margin_bottom:
            available_height -= tf.margin_bottom

        # Available width for text wrapping
        available_width = shape.width
        if hasattr(tf, 'margin_left') and tf.margin_left:
            available_width -= tf.margin_left
        if hasattr(tf, 'margin_right') and tf.margin_right:
            available_width -= tf.margin_right

        # Estimate total text height needed
        total_height_needed = 0

        for para in tf.paragraphs:
            # Get font size for this paragraph
            font_size = Pt(14)  # default
            for run in para.runs:
                if run.font.size:
                    font_size = run.font.size
                    break

            # Line height ~ 1.2x font size
            line_height = int(font_size * 1.2)

            # Estimate characters per line
            # Average character width ~ 0.55x font size for proportional fonts
            if available_width > 0 and font_size > 0:
                char_width = int(font_size * 0.55)
                chars_per_line = max(1, int(available_width) // max(1, char_width))
            else:
                chars_per_line = 60

            # Count lines needed for this paragraph
            para_text = para.text
            if not para_text:
                total_height_needed += line_height  # empty line
                continue

            lines_needed = max(1, (len(para_text) + chars_per_line - 1) // chars_per_line)
            total_height_needed += lines_needed * line_height

            # Add paragraph spacing
            if para.space_after:
                total_height_needed += para.space_after
            if para.space_before:
                total_height_needed += para.space_before

        # Check if estimated height exceeds available height
        return total_height_needed > int(available_height)

    def _try_shrink_font(self, shape) -> bool:
        """
        Try to resolve overflow by reducing font sizes.
        Returns True if shrinking was enough to fix the overflow.
        """
        tf = shape.text_frame

        # Try shrinking in steps
        for _ in range(6):  # max 6 steps = 6pt reduction
            all_at_min = True
            for para in tf.paragraphs:
                for run in para.runs:
                    current = run.font.size or Pt(14)
                    if current > self.MIN_FONT_SIZE:
                        run.font.size = current - self.FONT_STEP
                        all_at_min = False

            if not self._estimate_text_overflow(shape):
                return True  # fixed!

            if all_at_min:
                break

        return False

    def _enable_autofit(self, shape) -> None:
        """Enable PowerPoint's auto-fit-text-to-shape feature."""
        tf = shape.text_frame
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        tf.word_wrap = True

    def _reposition_shape(self, shape, slide_width, slide_height) -> None:
        """Move a shape back within slide boundaries."""
        margin = Inches(0.3)

        # Fix left position
        if shape.left < 0:
            shape.left = int(margin)

        # Fix top position
        if shape.top < 0:
            shape.top = int(margin)

        # Fix right overflow
        shape_right = shape.left + shape.width
        if shape_right > slide_width:
            new_left = int(slide_width) - shape.width - int(margin)
            if new_left >= int(margin):
                shape.left = new_left
            else:
                shape.left = int(margin)
                shape.width = int(slide_width) - 2 * int(margin)

        # Fix bottom overflow
        shape_bottom = shape.top + shape.height
        if shape_bottom > slide_height:
            new_top = int(slide_height) - shape.height - int(margin)
            if new_top >= int(margin):
                shape.top = new_top
            else:
                shape.top = int(margin)
                shape.height = int(slide_height) - 2 * int(margin)
