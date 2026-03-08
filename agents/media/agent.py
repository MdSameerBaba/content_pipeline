"""
Media Recovery Agent — Detects broken/missing images in slides,
attempts to restore from uploads folder or regenerate using
HuggingFace Inference API (Stable Diffusion XL).
"""

from __future__ import annotations

import hashlib
import io
from pathlib import Path
from typing import Optional

import httpx
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from agents.ingestion.models import (
    ImageData,
    MediaRecoveryRecord,
    MediaRecoveryReport,
    SlideData,
    SlideGroup,
)
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


class MediaAgent:
    """Detect and recover broken/missing images in slides."""

    AGENT_NAME = "MediaAgent"

    HF_API_URL = "https://api-inference.huggingface.co/models/"

    def __init__(self, uploads_dir: str | Path | None = None):
        self.uploads_dir = Path(uploads_dir) if uploads_dir else settings.uploads_dir
        self.hf_token = settings.hf_token
        self.hf_model = settings.hf_image_model

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(
        self,
        prs: Presentation,
        slide_groups: list[SlideGroup],
    ) -> tuple[Presentation, MediaRecoveryReport]:
        """
        Scan slides for broken images and attempt recovery.

        Args:
            prs: python-pptx Presentation object
            slide_groups: slide groups with image metadata

        Returns:
            Tuple of (modified Presentation, MediaRecoveryReport)
        """
        log_step(self.AGENT_NAME, "Scanning for broken/missing images")

        report = MediaRecoveryReport()
        available_images = self._scan_uploads_folder()

        for slide in prs.slides:
            slide_idx = list(prs.slides).index(slide)

            for shape in slide.shapes:
                if shape.shape_type != 13:  # Not a picture
                    continue

                try:
                    blob = shape.image.blob
                    if blob and len(blob) > 0:
                        continue  # Image is fine
                except Exception:
                    pass  # Broken image

                report.total_broken += 1
                record = self._recover_image(
                    slide, shape, slide_idx, available_images, slide_groups
                )
                report.records.append(record)

                if record.action == "restored":
                    report.total_restored += 1
                elif record.action == "regenerated":
                    report.total_regenerated += 1
                else:
                    report.total_failed += 1

        log_success(
            self.AGENT_NAME,
            f"Media recovery complete — {report.total_broken} broken, "
            f"{report.total_restored} restored, "
            f"{report.total_regenerated} regenerated, "
            f"{report.total_failed} failed",
        )
        return prs, report

    # ------------------------------------------------------------------
    # Recovery logic
    # ------------------------------------------------------------------

    def _recover_image(
        self,
        slide,
        shape,
        slide_idx: int,
        available_images: dict[str, Path],
        slide_groups: list[SlideGroup],
    ) -> MediaRecoveryRecord:
        """Attempt to recover a single broken image."""
        image_name = getattr(shape.image, "filename", f"image_{shape.shape_id}") if hasattr(shape, "image") else f"image_{shape.shape_id}"

        # Strategy 1: Match by name in uploads folder
        for name, path in available_images.items():
            if name.lower() in image_name.lower() or image_name.lower() in name.lower():
                try:
                    left, top, width, height = shape.left, shape.top, shape.width, shape.height
                    slide.shapes._spTree.remove(shape._element)
                    slide.shapes.add_picture(str(path), left, top, width, height)
                    log_step(self.AGENT_NAME, f"Restored image from uploads: {name}")
                    return MediaRecoveryRecord(
                        slide_index=slide_idx,
                        original_name=image_name,
                        action="restored",
                        new_path=str(path),
                    )
                except Exception as e:
                    log_warning(self.AGENT_NAME, f"Failed to restore {name}: {e}")

        # Strategy 2: Generate with HuggingFace API
        if self.hf_token:
            prompt = self._build_image_prompt(slide_idx, slide_groups)
            try:
                image_bytes = self._generate_image(prompt)
                if image_bytes:
                    # Save generated image
                    output_path = settings.outputs_dir / f"generated_slide{slide_idx}_{shape.shape_id}.png"
                    output_path.parent.mkdir(parents=True, exist_ok=True)
                    output_path.write_bytes(image_bytes)

                    # Replace in slide
                    left, top, width, height = shape.left, shape.top, shape.width, shape.height
                    slide.shapes._spTree.remove(shape._element)
                    slide.shapes.add_picture(str(output_path), left, top, width, height)

                    log_step(self.AGENT_NAME, f"Generated replacement image for slide {slide_idx}")
                    return MediaRecoveryRecord(
                        slide_index=slide_idx,
                        original_name=image_name,
                        action="regenerated",
                        new_path=str(output_path),
                        prompt_used=prompt,
                    )
            except Exception as e:
                log_error(self.AGENT_NAME, f"Image generation failed: {e}")

        return MediaRecoveryRecord(
            slide_index=slide_idx,
            original_name=image_name,
            action="failed",
            error="No matching image in uploads and HF generation unavailable",
        )

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def _scan_uploads_folder(self) -> dict[str, Path]:
        """Scan uploads folder for available images."""
        images = {}
        if self.uploads_dir.exists():
            for f in self.uploads_dir.iterdir():
                if f.suffix.lower() in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".svg", ".webp"):
                    images[f.stem] = f
        log_step(self.AGENT_NAME, f"Found {len(images)} images in uploads folder")
        return images

    def _build_image_prompt(self, slide_idx: int, slide_groups: list[SlideGroup]) -> str:
        """Build a prompt for image generation based on slide context."""
        # Find the slide data
        for group in slide_groups:
            for slide in group.slides:
                if slide.index == slide_idx:
                    parts = ["Professional presentation illustration for:"]
                    if slide.title:
                        parts.append(slide.title)
                    if slide.content:
                        parts.append(slide.content[:200])
                    parts.append("Style: clean, modern, pastel colors, geometric, flat design")
                    return " ".join(parts)

        return "Professional presentation illustration, clean modern design, pastel colors"

    def _generate_image(self, prompt: str) -> Optional[bytes]:
        """Generate an image using HuggingFace Inference API."""
        url = f"{self.HF_API_URL}{self.hf_model}"
        headers = {"Authorization": f"Bearer {self.hf_token}"}

        response = httpx.post(
            url,
            headers=headers,
            json={"inputs": prompt},
            timeout=60.0,
        )
        response.raise_for_status()

        # Verify it's a valid image
        img = Image.open(io.BytesIO(response.content))
        img.verify()

        return response.content
