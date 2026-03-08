"""
Ingestion Agent — Parses PPTX files, extracts slide data,
clusters slides into logical groups of 15–20, and auto-generates
ToC and Summary slides for each group.
"""

from __future__ import annotations

import hashlib
import re
import uuid
from pathlib import Path
from typing import Optional

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN

from agents.ingestion.models import (
    ImageData,
    SlideData,
    SlideGroup,
    SlideType,
)
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


class IngestAgent:
    """Parse a PPTX file and produce logical slide groups."""

    AGENT_NAME = "IngestAgent"

    def __init__(
        self,
        min_group_size: int | None = None,
        max_group_size: int | None = None,
    ):
        self.min_group_size = min_group_size or settings.min_slides_per_group
        self.max_group_size = max_group_size or settings.max_slides_per_group

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(self, pptx_path: str | Path) -> list[SlideGroup]:
        """
        Main entry point.  Accepts a .pptx file path and returns
        a list of SlideGroup objects ready for downstream agents.
        """
        pptx_path = Path(pptx_path)
        if not pptx_path.exists():
            raise FileNotFoundError(f"PPTX file not found: {pptx_path}")
        if pptx_path.suffix.lower() != ".pptx":
            raise ValueError(f"Expected a .pptx file, got: {pptx_path.suffix}")

        log_step(self.AGENT_NAME, f"Parsing [bold]{pptx_path.name}[/bold]")

        prs = Presentation(str(pptx_path))
        slides = self._extract_slides(prs)
        log_step(self.AGENT_NAME, f"Extracted {len(slides)} slides")

        groups = self._cluster_slides(slides)
        log_step(self.AGENT_NAME, f"Created {len(groups)} logical groups")

        # Generate ToC and Summary for each group
        for group in groups:
            group.toc_slide = self._make_toc_slide(group)
            group.summary_slide = self._make_summary_slide(group)

        log_success(self.AGENT_NAME, f"Ingestion complete — {len(groups)} groups ready")
        return groups

    # ------------------------------------------------------------------
    # Slide extraction
    # ------------------------------------------------------------------

    def _extract_slides(self, prs: Presentation) -> list[SlideData]:
        """Extract structured data from every slide in the presentation."""
        slides: list[SlideData] = []

        for idx, slide in enumerate(prs.slides):
            title = self._get_slide_title(slide)
            content = self._get_slide_content(slide)
            notes = self._get_slide_notes(slide)
            images = self._get_slide_images(slide)
            layout_name = slide.slide_layout.name if slide.slide_layout else ""
            shapes_count = len(slide.shapes)

            slide_type = self._classify_slide(title, content, layout_name)

            slides.append(
                SlideData(
                    index=idx,
                    title=title,
                    content=content,
                    notes=notes,
                    images=images,
                    has_icon=any(img.name and "icon" in img.name.lower() for img in images),
                    slide_type=slide_type,
                    layout_name=layout_name,
                    shapes_count=shapes_count,
                )
            )

        return slides

    def _get_slide_title(self, slide) -> str:
        """Extract the title from a slide."""
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            return slide.shapes.title.text_frame.text.strip()

        # Fallback: find the largest text shape
        best = ""
        best_size = 0

        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        size = run.font.size or 0
                        if isinstance(size, (int, Emu)) and size > best_size:
                            best_size = size if isinstance(size, int) else int(size)
                            best = shape.text_frame.text.strip()
        return best

    def _get_slide_content(self, slide) -> str:
        """Extract all text content from a slide (excluding the title)."""
        texts: list[str] = []
        title_text = self._get_slide_title(slide)

        for shape in slide.shapes:
            if shape.has_text_frame:
                shape_text = shape.text_frame.text.strip()
                if shape_text and shape_text != title_text:
                    texts.append(shape_text)

            if shape.has_table:
                table = shape.table
                for row in table.rows:
                    row_texts = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                    if row_texts:
                        texts.append(" | ".join(row_texts))

        return "\n".join(texts)

    def _get_slide_notes(self, slide) -> str:
        """Extract speaker notes from a slide."""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            return slide.notes_slide.notes_text_frame.text.strip()
        return ""

    def _get_slide_images(self, slide) -> list[ImageData]:
        """Extract image metadata from a slide."""
        images: list[ImageData] = []

        for shape in slide.shapes:
            if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                try:
                    image = shape.image
                    blob = image.blob if image else None
                    images.append(
                        ImageData(
                            name=getattr(image, "filename", f"image_{shape.shape_id}"),
                            content_type=image.content_type if image else "unknown",
                            width=shape.width,
                            height=shape.height,
                            blob=blob,
                            is_broken=blob is None or len(blob) == 0,
                        )
                    )
                except Exception as e:
                    images.append(
                        ImageData(
                            name=f"image_{shape.shape_id}",
                            content_type="unknown",
                            is_broken=True,
                        )
                    )
                    log_warning(self.AGENT_NAME, f"Could not extract image from shape {shape.shape_id}: {e}")

        return images

    def _classify_slide(self, title: str, content: str, layout_name: str) -> SlideType:
        """Classify a slide by its likely type."""
        title_lower = title.lower()
        layout_lower = layout_name.lower()

        if "title" in layout_lower and not content.strip():
            return SlideType.TITLE
        if any(k in title_lower for k in ("table of contents", "toc", "agenda", "outline")):
            return SlideType.TOC
        if any(k in title_lower for k in ("summary", "recap", "conclusion", "key takeaways")):
            return SlideType.SUMMARY
        if any(k in layout_lower for k in ("section", "divider")):
            return SlideType.SECTION

        return SlideType.CONTENT

    # ------------------------------------------------------------------
    # Clustering
    # ------------------------------------------------------------------

    def _cluster_slides(self, slides: list[SlideData]) -> list[SlideGroup]:
        """
        Cluster slides into logical groups of min_group_size – max_group_size.

        Strategy:
        1. Look for natural section boundaries (title slides, section headers).
        2. Fall back to even splitting if no boundaries found.
        3. Use title similarity as tiebreaker for where to split.
        """
        if len(slides) <= self.max_group_size:
            return [
                SlideGroup(
                    group_id=self._gen_id(),
                    title=self._group_title(slides),
                    slides=slides,
                )
            ]

        # Find section boundary indices
        boundaries = [0]
        for i, s in enumerate(slides):
            if s.slide_type in (SlideType.TITLE, SlideType.SECTION) and i > 0:
                boundaries.append(i)

        # Build groups respecting boundaries + size limits
        groups: list[SlideGroup] = []
        current_start = 0

        while current_start < len(slides):
            # Find the best split point
            ideal_end = min(current_start + self.max_group_size, len(slides))

            # Check if there's a boundary within the window
            split_at = ideal_end
            for b in sorted(boundaries):
                if current_start < b <= ideal_end and (b - current_start) >= self.min_group_size:
                    split_at = b
                    break

            # If remaining slides would be too small, absorb them
            remaining = len(slides) - split_at
            if 0 < remaining < self.min_group_size:
                split_at = len(slides)

            group_slides = slides[current_start:split_at]
            groups.append(
                SlideGroup(
                    group_id=self._gen_id(),
                    title=self._group_title(group_slides),
                    slides=group_slides,
                )
            )
            current_start = split_at

        return groups

    def _group_title(self, slides: list[SlideData]) -> str:
        """Derive a group title from its slides."""
        for s in slides:
            if s.title:
                return s.title
        return "Untitled Group"

    # ------------------------------------------------------------------
    # ToC / Summary generation
    # ------------------------------------------------------------------

    def _make_toc_slide(self, group: SlideGroup) -> SlideData:
        """Create a Table of Contents slide for the group."""
        toc_items = []
        for i, s in enumerate(group.slides, 1):
            if s.title:
                toc_items.append(f"{i}. {s.title}")
        content = "\n".join(toc_items) if toc_items else "No slide titles available"

        return SlideData(
            index=-1,
            title=f"Table of Contents — {group.title}",
            content=content,
            slide_type=SlideType.TOC,
        )

    def _make_summary_slide(self, group: SlideGroup) -> SlideData:
        """Create a Summary slide for the group."""
        key_points = []
        for s in group.slides:
            if s.title:
                key_points.append(f"• {s.title}")
        content = "Key Topics Covered:\n" + "\n".join(key_points[:10])

        return SlideData(
            index=-2,
            title=f"Summary — {group.title}",
            content=content,
            slide_type=SlideType.SUMMARY,
        )

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _gen_id() -> str:
        return uuid.uuid4().hex[:12]
