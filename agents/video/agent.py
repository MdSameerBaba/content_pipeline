"""
Video Generation Agent — Combines themed PPTX slides with per-slide 
voice-over audio into a narrated MP4 video presentation.

Uses PowerPoint COM automation on Windows to export high-quality slide
images, then composites with moviepy.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Optional

from PIL import Image
from moviepy import (
    ImageClip,
    AudioFileClip,
    CompositeAudioClip,
    concatenate_videoclips,
)

from agents.ingestion.models import SlideGroup, VoiceReport
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


# Default duration per slide when there's no audio (seconds)
DEFAULT_SLIDE_DURATION = 5.0

# Video resolution
VIDEO_WIDTH = 1920
VIDEO_HEIGHT = 1080
VIDEO_FPS = 1  # slides are static, low FPS saves space


class VideoAgent:
    """Generate narrated MP4 video from themed PPTX + voice-over audio."""

    AGENT_NAME = "VideoAgent"

    def __init__(self, output_dir: str | Path | None = None):
        self.output_dir = Path(output_dir) if output_dir else settings.outputs_dir / "video"
        self.output_dir.mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(
        self,
        pptx_path: str | Path,
        audio_dir: str | Path | None = None,
        voice_report: VoiceReport | None = None,
    ) -> dict:
        """
        Generate an MP4 video from the presentation.

        Args:
            pptx_path: Path to the themed .pptx file
            audio_dir: Directory containing slide_N.mp3 audio files
            voice_report: Optional VoiceReport for audio file mapping

        Returns:
            dict with 'video_path', 'duration', 'slide_count', 'slides_with_audio'
        """
        pptx_path = Path(pptx_path)
        log_step(self.AGENT_NAME, f"Generating video from {pptx_path.name}")

        # Step 1: Export slides to images
        log_step(self.AGENT_NAME, "Exporting slides to images")
        slides_dir = self.output_dir / "slide_images"
        slides_dir.mkdir(parents=True, exist_ok=True)

        slide_images = self._export_slides_to_images(pptx_path, slides_dir)
        if not slide_images:
            log_error(self.AGENT_NAME, "No slide images exported — aborting video generation")
            return {"video_path": None, "error": "Failed to export slides"}

        log_step(self.AGENT_NAME, f"Exported {len(slide_images)} slide images")

        # Step 2: Map audio files to slides
        audio_map = self._build_audio_map(audio_dir, voice_report, len(slide_images))
        slides_with_audio = sum(1 for v in audio_map.values() if v is not None)
        log_step(
            self.AGENT_NAME,
            f"Audio mapped: {slides_with_audio}/{len(slide_images)} slides have narration",
        )

        # Step 3: Build video clips
        log_step(self.AGENT_NAME, "Compositing video")
        video_path = self._build_video(slide_images, audio_map)

        if video_path and video_path.exists():
            size_mb = video_path.stat().st_size / (1024 * 1024)
            log_success(
                self.AGENT_NAME,
                f"Video saved: {video_path.name} ({size_mb:.1f} MB)",
            )
            return {
                "video_path": str(video_path),
                "duration": self._get_video_duration(video_path),
                "slide_count": len(slide_images),
                "slides_with_audio": slides_with_audio,
            }
        else:
            log_error(self.AGENT_NAME, "Video generation failed")
            return {"video_path": None, "error": "Build failed"}

    # ------------------------------------------------------------------
    # Slide export — Windows PowerPoint COM
    # ------------------------------------------------------------------

    def _export_slides_to_images(
        self, pptx_path: Path, output_dir: Path
    ) -> list[Path]:
        """
        Export each slide as a PNG image.

        On Windows: Uses PowerPoint COM automation for pixel-perfect export.
        Fallback: Uses python-pptx + Pillow for basic rendering.
        """
        # Try PowerPoint COM first (best quality on Windows)
        if os.name == "nt":
            images = self._export_via_com(pptx_path, output_dir)
            if images:
                return images

        # Fallback: basic rendering from python-pptx shapes
        return self._export_via_pptx_render(pptx_path, output_dir)

    def _export_via_com(self, pptx_path: Path, output_dir: Path) -> list[Path]:
        """Export slides using PowerPoint COM automation (Windows only)."""
        try:
            import comtypes.client

            powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
            powerpoint.Visible = 1  # must be visible for some export operations

            abs_pptx = str(pptx_path.resolve())
            abs_output = str(output_dir.resolve())

            presentation = powerpoint.Presentations.Open(abs_pptx, WithWindow=False)

            # Export all slides as PNG
            presentation.SaveAs(abs_output, 18)  # 18 = ppSaveAsPNG

            presentation.Close()
            powerpoint.Quit()

            # Collect exported images (PowerPoint creates Slide1.PNG, Slide2.PNG, etc.)
            images = sorted(
                output_dir.rglob("*.PNG"),
                key=lambda p: self._extract_slide_number(p.name),
            )

            if not images:
                images = sorted(
                    output_dir.rglob("*.png"),
                    key=lambda p: self._extract_slide_number(p.name),
                )

            return images

        except ImportError:
            log_warning(
                self.AGENT_NAME,
                "comtypes not installed — falling back to python-pptx rendering. "
                "Install with: pip install comtypes",
            )
            return []
        except Exception as e:
            log_warning(self.AGENT_NAME, f"PowerPoint COM export failed: {e}")
            return []

    def _export_via_pptx_render(
        self, pptx_path: Path, output_dir: Path
    ) -> list[Path]:
        """
        Fallback: Render slides to images using python-pptx + Pillow.
        This creates a basic visual representation — not pixel-perfect,
        but good enough for narrated video.
        """
        from pptx import Presentation
        from pptx.util import Emu

        prs = Presentation(str(pptx_path))
        slide_width = prs.slide_width
        slide_height = prs.slide_height

        # Calculate scale to target resolution
        scale_x = VIDEO_WIDTH / Emu(slide_width).inches
        scale_y = VIDEO_HEIGHT / Emu(slide_height).inches
        # Use DPI that maps to our target resolution (PPTX is 10in x 7.5in default)
        dpi_x = VIDEO_WIDTH / (Emu(slide_width).inches or 10)
        dpi_y = VIDEO_HEIGHT / (Emu(slide_height).inches or 7.5)

        images = []
        for idx, slide in enumerate(prs.slides):
            img = self._render_slide(slide, prs, idx)
            img_path = output_dir / f"slide_{idx:03d}.png"
            img.save(str(img_path), "PNG")
            images.append(img_path)

        return images

    def _render_slide(self, slide, prs, slide_index: int) -> Image.Image:
        """
        Render a single slide to a Pillow Image.
        Draws background, text shapes, and embedded images.
        """
        from pptx.util import Emu, Pt

        slide_w_in = Emu(prs.slide_width).inches or 10
        slide_h_in = Emu(prs.slide_height).inches or 7.5

        # Create image at video resolution
        img = Image.new("RGB", (VIDEO_WIDTH, VIDEO_HEIGHT), color=(248, 244, 255))

        try:
            from PIL import ImageDraw, ImageFont

            draw = ImageDraw.Draw(img)

            # Scale factor from EMU to pixels
            emu_to_px_x = VIDEO_WIDTH / prs.slide_width
            emu_to_px_y = VIDEO_HEIGHT / prs.slide_height

            # Draw shapes
            for shape in slide.shapes:
                # Draw embedded images
                if shape.shape_type == 13:  # Picture
                    try:
                        blob = shape.image.blob
                        if blob:
                            from io import BytesIO
                            pic = Image.open(BytesIO(blob))
                            x = int(shape.left * emu_to_px_x)
                            y = int(shape.top * emu_to_px_y)
                            w = int(shape.width * emu_to_px_x)
                            h = int(shape.height * emu_to_px_y)
                            pic = pic.resize((max(1, w), max(1, h)), Image.LANCZOS)
                            if pic.mode == "RGBA":
                                img.paste(pic, (x, y), pic)
                            else:
                                img.paste(pic, (x, y))
                    except Exception:
                        pass

                # Draw text
                if shape.has_text_frame:
                    x = int(shape.left * emu_to_px_x)
                    y = int(shape.top * emu_to_px_y)
                    w = int(shape.width * emu_to_px_x)

                    for para in shape.text_frame.paragraphs:
                        text = para.text.strip()
                        if not text:
                            y += 20
                            continue

                        # Determine font size
                        font_size = 14
                        is_bold = False
                        text_color = (68, 68, 68)  # default body

                        for run in para.runs:
                            if run.font.size:
                                font_size = max(8, int(Pt(1).emu and run.font.size / Pt(1) or 14))
                            if run.font.bold:
                                is_bold = True
                            if run.font.color and run.font.color.rgb:
                                rgb = run.font.color.rgb
                                text_color = (rgb[0], rgb[1], rgb[2])

                        # Scale font size to video resolution
                        scaled_font = int(font_size * (VIDEO_WIDTH / 960))

                        try:
                            font = ImageFont.truetype("segoeui.ttf", scaled_font)
                        except (OSError, IOError):
                            try:
                                font = ImageFont.truetype("arial.ttf", scaled_font)
                            except (OSError, IOError):
                                font = ImageFont.load_default()

                        # Word wrap
                        lines = self._wrap_text(draw, text, font, w - 20)
                        for line in lines:
                            draw.text((x + 10, y), line, fill=text_color, font=font)
                            y += scaled_font + 4

                        y += 8  # paragraph spacing

        except ImportError:
            # Pillow ImageDraw not available — use blank slide
            pass

        return img

    def _wrap_text(self, draw, text: str, font, max_width: int) -> list[str]:
        """Word-wrap text to fit within max_width pixels."""
        words = text.split()
        lines = []
        current = ""

        for word in words:
            test = f"{current} {word}".strip()
            bbox = draw.textbbox((0, 0), test, font=font)
            text_width = bbox[2] - bbox[0]

            if text_width <= max_width:
                current = test
            else:
                if current:
                    lines.append(current)
                current = word

        if current:
            lines.append(current)

        return lines or [text]

    # ------------------------------------------------------------------
    # Audio mapping
    # ------------------------------------------------------------------

    def _build_audio_map(
        self,
        audio_dir: str | Path | None,
        voice_report: VoiceReport | None,
        slide_count: int,
    ) -> dict[int, Optional[Path]]:
        """
        Build a mapping of slide_index → audio file path.
        Returns None for slides without audio.
        """
        audio_map: dict[int, Optional[Path]] = {i: None for i in range(slide_count)}

        # Try from voice report first
        if voice_report and voice_report.audio_files:
            for audio_file in voice_report.audio_files:
                path = Path(audio_file)
                if path.exists():
                    idx = self._extract_slide_number(path.stem)
                    if 0 <= idx < slide_count:
                        audio_map[idx] = path

        # Try from audio directory
        if audio_dir:
            audio_path = Path(audio_dir)
            if audio_path.exists():
                for f in sorted(audio_path.glob("slide_*.mp3")):
                    idx = self._extract_slide_number(f.stem)
                    if 0 <= idx < slide_count and audio_map.get(idx) is None:
                        audio_map[idx] = f

                # Also check for .wav files
                for f in sorted(audio_path.glob("slide_*.wav")):
                    idx = self._extract_slide_number(f.stem)
                    if 0 <= idx < slide_count and audio_map.get(idx) is None:
                        audio_map[idx] = f

        return audio_map

    # ------------------------------------------------------------------
    # Video composition
    # ------------------------------------------------------------------

    def _build_video(
        self,
        slide_images: list[Path],
        audio_map: dict[int, Optional[Path]],
    ) -> Optional[Path]:
        """Composite slide images + audio into final MP4."""
        try:
            clips = []

            for idx, img_path in enumerate(slide_images):
                audio_path = audio_map.get(idx)

                if audio_path and audio_path.exists():
                    # Load audio to get duration
                    audio_clip = AudioFileClip(str(audio_path))
                    duration = audio_clip.duration + 1.0  # +1s buffer at end

                    # Create image clip matching audio duration
                    slide_clip = (
                        ImageClip(str(img_path))
                        .with_duration(duration)
                        .resized((VIDEO_WIDTH, VIDEO_HEIGHT))
                        .with_audio(audio_clip)
                    )
                else:
                    # No audio — show slide for default duration
                    slide_clip = (
                        ImageClip(str(img_path))
                        .with_duration(DEFAULT_SLIDE_DURATION)
                        .resized((VIDEO_WIDTH, VIDEO_HEIGHT))
                    )

                clips.append(slide_clip)
                log_step(
                    self.AGENT_NAME,
                    f"Slide {idx + 1}/{len(slide_images)} "
                    f"({'with audio' if audio_path else f'{DEFAULT_SLIDE_DURATION}s static'})",
                )

            if not clips:
                return None

            # Concatenate all clips
            final = concatenate_videoclips(clips, method="compose")

            # Check if there's any audio in the final clip
            has_audio = any(audio_map.get(i) is not None for i in range(len(slide_images)))

            # Write output
            output_path = self.output_dir / "presentation.mp4"
            write_kwargs = dict(
                fps=VIDEO_FPS,
                codec="libx264",
                preset="medium",
                threads=4,
                logger=None,  # suppress moviepy progress bar
            )
            if has_audio:
                write_kwargs["audio_codec"] = "aac"
            else:
                write_kwargs["audio"] = False
                log_warning(self.AGENT_NAME, "No audio tracks — generating silent video")

            final.write_videofile(str(output_path), **write_kwargs)

            # Cleanup
            final.close()
            for clip in clips:
                clip.close()

            return output_path

        except Exception as e:
            log_error(self.AGENT_NAME, f"Video composition failed: {e}")
            import traceback
            traceback.print_exc()
            return None

    # ------------------------------------------------------------------
    # Utility
    # ------------------------------------------------------------------

    def _extract_slide_number(self, name: str) -> int:
        """Extract slide number from filename like 'slide_3' or 'Slide5'."""
        import re

        match = re.search(r"(\d+)", name)
        return int(match.group(1)) if match else 0

    def _get_video_duration(self, video_path: Path) -> float:
        """Get video duration in seconds."""
        try:
            clip = AudioFileClip(str(video_path))
            duration = clip.duration
            clip.close()
            return duration
        except Exception:
            return 0.0
