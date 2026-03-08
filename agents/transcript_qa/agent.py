"""
Transcript QA Agent — Validates and corrects TTS-generated audio transcripts
against original speaker notes.

Performs:
1. Whisper transcription of audio files
2. Semantic alignment between transcript and original notes
3. LLM-powered correction of transcription errors
4. Divergence flagging for human review
"""

from __future__ import annotations

import json
import os
import re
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

from agents.ingestion.models import (
    SlideData,
    SlideGroup,
    TranscriptCorrection,
    TranscriptQAReport,
    VoiceReport,
)
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


class TranscriptQAAgent:
    """
    Validate voice-over transcripts against original speaker notes,
    correct errors, and flag significant divergences.
    """

    AGENT_NAME = "TranscriptQAAgent"

    def __init__(self):
        self.divergence_threshold = settings.voice_divergence_threshold
        self.groq_client = None
        if settings.groq_api_key:
            try:
                from groq import Groq
                self.groq_client = Groq(api_key=settings.groq_api_key)
            except ImportError:
                log_warning(self.AGENT_NAME, "Groq SDK not installed")

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(
        self,
        slide_groups: list[SlideGroup],
        voice_report: VoiceReport,
        audio_dir: Path | str | None = None,
    ) -> TranscriptQAReport:
        """
        Run transcript QA on all generated audio files.

        1. Transcribe each audio file with Whisper
        2. Compare against original speaker notes
        3. Use LLM to correct and align transcripts
        4. Report divergences and corrections
        """
        report = TranscriptQAReport()

        # Build slide lookup
        slide_map: dict[int, SlideData] = {}
        for group in slide_groups:
            for slide in group.slides:
                slide_map[slide.index] = slide

        # Get audio files from voice report
        audio_files = voice_report.audio_files if voice_report else []

        if not audio_files:
            log_warning(self.AGENT_NAME, "No audio files to QA — skipping")
            return report

        log_step(
            self.AGENT_NAME,
            f"Running transcript QA on {len(audio_files)} audio files",
        )

        audio_dir_path = Path(audio_dir) if audio_dir else None

        for audio_path_str in audio_files:
            audio_path = Path(audio_path_str)
            if not audio_path.exists():
                log_warning(self.AGENT_NAME, f"Audio file not found: {audio_path}")
                continue

            # Extract slide index from filename (slide_N.mp3)
            match = re.search(r'slide_(\d+)', audio_path.stem)
            if not match:
                continue

            slide_index = int(match.group(1))
            slide = slide_map.get(slide_index)
            if not slide or not slide.notes:
                continue

            # Step 1: Transcribe
            transcript = self._transcribe(audio_path)
            if not transcript:
                continue

            report.total_slides_checked += 1

            # Step 2: Compute similarity
            similarity = SequenceMatcher(
                None,
                slide.notes.lower().strip(),
                transcript.lower().strip(),
            ).ratio()

            alignment_score = round(similarity, 4)

            # Step 3: Correct with LLM if divergence detected
            corrected = transcript
            corrections_made = []

            if similarity < (1.0 - self.divergence_threshold):
                corrected, corrections_made = self._correct_transcript(
                    slide.notes, transcript
                )
                report.total_corrections += len(corrections_made)

            correction = TranscriptCorrection(
                slide_index=slide_index,
                original_notes=slide.notes,
                raw_transcript=transcript,
                corrected_transcript=corrected,
                corrections_made=corrections_made,
                alignment_score=alignment_score,
            )
            report.corrections.append(correction)

        # Compute average alignment
        if report.corrections:
            report.avg_alignment_score = round(
                sum(c.alignment_score for c in report.corrections)
                / len(report.corrections),
                4,
            )

        log_success(
            self.AGENT_NAME,
            f"Transcript QA complete — {report.total_slides_checked} slides checked, "
            f"{report.total_corrections} corrections, "
            f"avg alignment: {report.avg_alignment_score:.1%}",
        )
        return report

    # ------------------------------------------------------------------
    # Whisper transcription
    # ------------------------------------------------------------------

    def _transcribe(self, audio_path: Path) -> Optional[str]:
        """Transcribe audio using local Whisper model."""
        try:
            import whisper

            model = whisper.load_model(settings.whisper_model_size)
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
            log_error(
                self.AGENT_NAME,
                f"Transcription failed for {audio_path.name}: {e}",
            )
            return None

    # ------------------------------------------------------------------
    # LLM-powered transcript correction
    # ------------------------------------------------------------------

    def _correct_transcript(
        self, original_notes: str, transcript: str
    ) -> tuple[str, list[str]]:
        """
        Use Groq LLM to correct transcript errors by comparing against
        original speaker notes.
        """
        if not self.groq_client:
            return transcript, []

        prompt = f"""You are a transcript correction expert. Compare the TTS transcript against the original speaker notes and identify corrections needed.

ORIGINAL SPEAKER NOTES:
{original_notes}

TTS TRANSCRIPT (from Whisper):
{transcript}

Tasks:
1. Identify words/phrases that were incorrectly transcribed
2. Provide the corrected transcript
3. List each correction made

Respond in JSON format:
{{
  "corrected_transcript": "the full corrected transcript here",
  "corrections": [
    "Changed 'incorrect word' to 'correct word'",
    "Fixed technical term 'xyz' pronunciation"
  ]
}}"""

        try:
            response = self.groq_client.chat.completions.create(
                model=settings.groq_model,
                messages=[
                    {
                        "role": "system",
                        "content": "You are a precise transcript correction agent. Respond only with valid JSON.",
                    },
                    {"role": "user", "content": prompt},
                ],
                temperature=0.2,
                max_tokens=2000,
            )

            content = response.choices[0].message.content.strip()

            # Extract JSON
            json_match = re.search(r'\{.*\}', content, re.DOTALL)
            if json_match:
                result = json.loads(json_match.group())
                corrected = result.get("corrected_transcript", transcript)
                corrections = result.get("corrections", [])

                if corrections:
                    log_step(
                        self.AGENT_NAME,
                        f"Made {len(corrections)} corrections to transcript",
                    )

                return corrected, corrections

        except Exception as e:
            log_error(self.AGENT_NAME, f"LLM correction failed: {e}")

        return transcript, []
