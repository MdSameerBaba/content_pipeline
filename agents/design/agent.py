"""
Design & Theme Agent — Applies the Geometry/Pastel UX theme to slide groups,
injects brand icon, normalizes fonts, colors, and spacing.
"""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

from agents.ingestion.models import SlideGroup, SlideData
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


def _hex_to_rgb(hex_color: str) -> RGBColor:
    """Convert a hex color string to pptx RGBColor."""
    hex_color = hex_color.lstrip("#")
    return RGBColor(
        int(hex_color[0:2], 16),
        int(hex_color[2:4], 16),
        int(hex_color[4:6], 16),
    )


class DesignAgent:
    """Apply Geometry/Pastel UX theme and brand icon to slide groups."""

    AGENT_NAME = "DesignAgent"

    # Theme colors from settings
    BG_COLOR = settings.theme_bg_color
    TITLE_COLOR = settings.theme_title_color
    BODY_COLOR = settings.theme_body_color
    ACCENT_COLOR = settings.theme_accent_color

    # Font settings
    TITLE_FONT = "Segoe UI"
    TITLE_SIZE = Pt(36)
    BODY_FONT = "Segoe UI"
    BODY_SIZE = Pt(18)
    SUBTITLE_SIZE = Pt(22)

    # Icon positioning (relative to slide dimensions)
    ICON_RIGHT_MARGIN_PCT = 0.10  # 10% from right
    ICON_TOP_MARGIN_PCT = 0.05   # 5% from top
    ICON_WIDTH_PCT = 0.08        # 8% of slide width

    def __init__(self, icon_path: str | Path | None = None):
        self.icon_path = Path(icon_path) if icon_path else None
        if self.icon_path and not self.icon_path.exists():
            log_warning(self.AGENT_NAME, f"Icon file not found: {self.icon_path}")
            self.icon_path = None

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(
        self,
        prs: Presentation,
        slide_groups: list[SlideGroup],
    ) -> Presentation:
        """
        Apply theme to an entire presentation.

        Args:
            prs: python-pptx Presentation object
            slide_groups: slide groups from IngestAgent (used for metadata)

        Returns:
            Modified Presentation with theme applied.
        """
        log_step(self.AGENT_NAME, "Applying Geometry/Pastel UX theme")

        slide_width = prs.slide_width
        slide_height = prs.slide_height

        for slide in prs.slides:
            self._apply_background(slide, slide_width, slide_height)
            self._style_text(slide)
            self._add_accent_shapes(slide, slide_width, slide_height)

            if self.icon_path:
                self._inject_icon(slide, slide_width, slide_height)

        log_success(
            self.AGENT_NAME,
            f"Theme applied to {len(prs.slides)} slides"
            + (f" with icon [{self.icon_path.name}]" if self.icon_path else ""),
        )
        return prs

    # ------------------------------------------------------------------
    # Background
    # ------------------------------------------------------------------

    def _apply_background(self, slide, slide_width, slide_height) -> None:
        """Set the slide background to the theme pastel color."""
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = _hex_to_rgb(self.BG_COLOR)

    # ------------------------------------------------------------------
    # Text styling
    # ------------------------------------------------------------------

    def _style_text(self, slide) -> None:
        """Normalize fonts, colors, and sizes across all text shapes."""
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue

            is_title = shape == slide.shapes.title if slide.shapes.title else False

            # Also detect subtitle / heading shapes by placeholder index
            is_subtitle = False
            try:
                pf = shape.placeholder_format
                if pf is not None:
                    ph_idx = pf.idx
                    if ph_idx in (1,) and is_title is False:
                        is_subtitle = False  # body placeholder
                    elif ph_idx == 0:
                        is_title = True
            except (ValueError, AttributeError):
                pass  # shape is not a placeholder — skip

            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if is_title:
                        run.font.name = self.TITLE_FONT
                        run.font.size = self.TITLE_SIZE
                        run.font.bold = True
                        run.font.color.rgb = _hex_to_rgb(self.TITLE_COLOR)
                    else:
                        run.font.name = self.BODY_FONT
                        # If text is short (likely a heading/label), make it bigger & bold
                        text_len = len(run.text.strip()) if run.text else 0
                        para_text = para.text.strip() if para.text else ""
                        is_heading_line = text_len > 0 and len(para_text) < 60 and para.level == 0
                        if is_heading_line and not any(c in para_text for c in ['.', ',', ';']) and para_text == para_text.strip():
                            run.font.size = self.SUBTITLE_SIZE
                            run.font.bold = True
                            run.font.color.rgb = _hex_to_rgb(self.TITLE_COLOR)
                        else:
                            run.font.size = self.BODY_SIZE
                            run.font.bold = False
                            run.font.color.rgb = _hex_to_rgb(self.BODY_COLOR)

    # ------------------------------------------------------------------
    # Accent shapes (geometric decoration)
    # ------------------------------------------------------------------

    def _add_accent_shapes(self, slide, slide_width, slide_height) -> None:
        """Add subtle geometric accent shapes to the slide."""
        accent_rgb = _hex_to_rgb(self.ACCENT_COLOR)

        # Top accent bar
        bar_height = Inches(0.06)
        bar_width = int(slide_width * 0.35)
        left = Inches(0.5)
        top = int(slide_height) - int(Inches(0.5))

        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            left,
            top,
            bar_width,
            bar_height,
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = accent_rgb
        shape.line.fill.background()  # no border

        # Small accent square in bottom-left
        sq_size = Inches(0.15)
        sq_left = Inches(0.3)
        sq_top = int(slide_height) - int(Inches(0.35))

        sq = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            sq_left,
            sq_top,
            sq_size,
            sq_size,
        )
        sq.fill.solid()
        sq.fill.fore_color.rgb = _hex_to_rgb("#9B8FE8")  # lighter accent
        sq.line.fill.background()
        sq.rotation = 45.0

    # ------------------------------------------------------------------
    # Icon injection
    # ------------------------------------------------------------------

    def _inject_icon(self, slide, slide_width, slide_height) -> None:
        """Place the brand icon in the top-right corner of the slide."""
        if not self.icon_path:
            return

        icon_width = int(slide_width * self.ICON_WIDTH_PCT)
        left = int(slide_width * (1 - self.ICON_RIGHT_MARGIN_PCT)) - icon_width
        top = int(slide_height * self.ICON_TOP_MARGIN_PCT)

        try:
            slide.shapes.add_picture(
                str(self.icon_path),
                left,
                top,
                width=icon_width,
            )
        except Exception as e:
            log_warning(self.AGENT_NAME, f"Failed to inject icon: {e}")
