"""
Voice-Over Agent — Generates voice audio from speaker notes using ElevenLabs
(primary) or Microsoft Edge TTS (free fallback), then validates with Whisper
transcription and flags divergences.
"""

from __future__ import annotations

import asyncio
import io
import os
from difflib import SequenceMatcher
from pathlib import Path
from typing import Optional

# Ensure ffmpeg is on PATH for Whisper (uses imageio-ffmpeg bundled binary)
try:
    import imageio_ffmpeg
    _ffmpeg_dir = str(Path(imageio_ffmpeg.get_ffmpeg_exe()).parent)
    if _ffmpeg_dir not in os.environ.get("PATH", ""):
        os.environ["PATH"] = _ffmpeg_dir + os.pathsep + os.environ.get("PATH", "")
except ImportError:
    pass

import httpx

from agents.ingestion.models import (
    SlideData,
    SlideGroup,
    TranscriptDiff,
    VoiceReport,
)
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


class VoiceAgent:
    """Generate voice-over audio from speaker notes and QA with transcription."""

    AGENT_NAME = "VoiceAgent"

    ELEVENLABS_API = "https://api.elevenlabs.io/v1"

    # Edge TTS voice (high-quality, free, no API key)
    EDGE_TTS_VOICE = "en-US-GuyNeural"  # natural male; alternatives: en-US-JennyNeural, en-US-AriaNeural

    def __init__(self, output_dir: str | Path | None = None):
        self.output_dir = Path(output_dir) if output_dir else settings.outputs_dir / "audio"
        self.output_dir.mkdir(parents=True, exist_ok=True)

        self.api_key = settings.elevenlabs_api_key
        self.voice_id = settings.elevenlabs_voice_id
        self.whisper_model_size = settings.whisper_model_size
        self.divergence_threshold = settings.voice_divergence_threshold
        self._tts_engine: str = ""  # will be set during run

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(self, slide_groups: list[SlideGroup]) -> VoiceReport:
        """
        Generate voice-over audio for all slides with speaker notes.

        Uses ElevenLabs API if key is available, falls back to edge-tts (free).
        Returns a VoiceReport with audio file paths, transcript diffs,
        and flagged slides.
        """
        report = VoiceReport()

        all_slides = []
        for group in slide_groups:
            all_slides.extend(group.slides)

        slides_with_notes = [s for s in all_slides if s.notes and s.notes.strip()]
        log_step(
            self.AGENT_NAME,
            f"Generating voice-over for {len(slides_with_notes)} slides with notes",
        )

        if not slides_with_notes:
            return report

        # Determine TTS engine
        if self.api_key:
            self._tts_engine = "elevenlabs"
            log_step(self.AGENT_NAME, "Using ElevenLabs TTS (primary)")
        else:
            self._tts_engine = "edge-tts"
            log_step(self.AGENT_NAME, "Using Microsoft Edge TTS (free fallback)")

        for slide in slides_with_notes:
            audio_path = self._generate_audio(slide)

            # If ElevenLabs failed, auto-fallback to edge-tts
            if audio_path is None and self._tts_engine == "elevenlabs":
                log_warning(self.AGENT_NAME, "ElevenLabs failed — switching to edge-tts fallback")
                self._tts_engine = "edge-tts"
                audio_path = self._generate_audio(slide)

            if audio_path:
                report.audio_files.append(str(audio_path))

                # Transcribe and diff
                transcript = self._transcribe(audio_path)
                if transcript:
                    diff = self._compute_diff(slide, transcript)
                    report.transcript_diffs.append(diff)
                    if diff.flagged:
                        report.flagged_slides.append(slide.index)

        log_success(
            self.AGENT_NAME,
            f"Voice-over complete ({self._tts_engine}) — {len(report.audio_files)} audio files, "
            f"{len(report.flagged_slides)} flagged for review",
        )
        return report

    # ------------------------------------------------------------------
    # TTS generation
    # ------------------------------------------------------------------

    def _generate_audio(self, slide: SlideData) -> Optional[Path]:
        """Generate audio using the selected TTS engine."""
        if self._tts_engine == "elevenlabs":
            return self._generate_audio_elevenlabs(slide)
        else:
            return self._generate_audio_edge_tts(slide)

    def _generate_audio_elevenlabs(self, slide: SlideData) -> Optional[Path]:
        """Generate audio from speaker notes using ElevenLabs API."""
        url = f"{self.ELEVENLABS_API}/text-to-speech/{self.voice_id}"

        headers = {
            "xi-api-key": self.api_key,
            "Content-Type": "application/json",
        }

        payload = {
            "text": slide.notes,
            "model_id": "eleven_monolingual_v1",
            "voice_settings": {
                "stability": 0.5,
                "similarity_boost": 0.75,
            },
        }

        try:
            response = httpx.post(
                url,
                headers=headers,
                json=payload,
                timeout=30.0,
            )
            response.raise_for_status()

            output_path = self.output_dir / f"slide_{slide.index}.mp3"
            output_path.write_bytes(response.content)

            log_step(self.AGENT_NAME, f"Generated audio: {output_path.name}")
            return output_path

        except Exception as e:
            log_error(self.AGENT_NAME, f"TTS failed for slide {slide.index}: {e}")
            return None

    # ------------------------------------------------------------------
    # Edge TTS generation (free fallback)
    # ------------------------------------------------------------------

    def _generate_audio_edge_tts(self, slide: SlideData) -> Optional[Path]:
        """Generate audio from speaker notes using Microsoft Edge TTS (free)."""
        try:
            import edge_tts

            output_path = self.output_dir / f"slide_{slide.index}.mp3"

            async def _synthesize():
                communicate = edge_tts.Communicate(
                    text=slide.notes,
                    voice=self.EDGE_TTS_VOICE,
                )
                await communicate.save(str(output_path))

            # Run async synthesis
            try:
                loop = asyncio.get_running_loop()
            except RuntimeError:
                loop = None

            if loop and loop.is_running():
                # If we're already in an async context, create a new thread
                import concurrent.futures
                with concurrent.futures.ThreadPoolExecutor() as pool:
                    pool.submit(lambda: asyncio.run(_synthesize())).result()
            else:
                asyncio.run(_synthesize())

            if output_path.exists() and output_path.stat().st_size > 0:
                log_step(self.AGENT_NAME, f"Generated audio (edge-tts): {output_path.name}")
                return output_path
            else:
                log_error(self.AGENT_NAME, f"Edge TTS produced empty file for slide {slide.index}")
                return None

        except ImportError:
            log_error(self.AGENT_NAME, "edge-tts not installed. Install with: pip install edge-tts")
            return None
        except Exception as e:
            log_error(self.AGENT_NAME, f"Edge TTS failed for slide {slide.index}: {e}")
            return None

    # ------------------------------------------------------------------
    # Whisper transcription
    # ------------------------------------------------------------------

    def _transcribe(self, audio_path: Path) -> Optional[str]:
        """Transcribe audio using local Whisper model."""
        try:
            import whisper

            model = whisper.load_model(self.whisper_model_size)
            result = model.transcribe(str(audio_path))
            transcript = result.get("text", "").strip()

            log_step(self.AGENT_NAME, f"Transcribed: {audio_path.name}")
            return transcript

        except ImportError:
            log_warning(
                self.AGENT_NAME,
                "Whisper not installed — skipping transcription. "
                "Install with: pip install openai-whisper",
            )
            return None
        except Exception as e:
            log_error(self.AGENT_NAME, f"Transcription failed for {audio_path.name}: {e}")
            return None

    # ------------------------------------------------------------------
    # Diff comparison
    # ------------------------------------------------------------------

    def _compute_diff(self, slide: SlideData, transcript: str) -> TranscriptDiff:
        """Compare speaker notes against transcript and compute divergence."""
        original = slide.notes.lower().strip()
        trans = transcript.lower().strip()

        # Use SequenceMatcher for similarity ratio
        similarity = SequenceMatcher(None, original, trans).ratio()
        divergence_pct = round(1.0 - similarity, 4)

        flagged = divergence_pct > self.divergence_threshold

        if flagged:
            log_warning(
                self.AGENT_NAME,
                f"Slide {slide.index}: transcript divergence {divergence_pct:.1%} "
                f"(threshold: {self.divergence_threshold:.0%})",
            )

        return TranscriptDiff(
            slide_index=slide.index,
            original_notes=slide.notes,
            transcript=transcript,
            divergence_pct=divergence_pct,
            flagged=flagged,
        )
