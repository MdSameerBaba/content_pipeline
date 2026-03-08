"""
Speaker Notes Agent — Generates professional speaker notes for each slide
using Groq API (free tier, Llama 3), with timing hints and transition cues.
"""

from __future__ import annotations

import asyncio
import time
from typing import Optional

from groq import Groq

from agents.ingestion.models import SlideData, SlideGroup
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


SYSTEM_PROMPT = """You are an expert presenter and speaking coach. Your job is to write
speaker notes for a presentation slide. Follow these rules:

1. Write 3-5 sentences in natural spoken language (conversational, not robotic).
2. Include a timing hint at the start, e.g., "~2 min".
3. End with a transition cue to the next slide, e.g., "This leads us to…" or "Next, we'll explore…"
4. Match the tone to the content — be enthusiastic for introductions, precise for technical slides,
   reflective for summaries.
5. If existing notes are provided, enhance them rather than replacing.
6. Do NOT repeat the slide text verbatim — add value, context, and emphasis guidance.
"""


class SpeakerNotesAgent:
    """Generate and inject speaker notes into slide groups using Groq API (Llama 3)."""

    AGENT_NAME = "SpeakerNotes"

    def __init__(self, max_concurrent: int | None = None):
        self.max_concurrent = min(max_concurrent or settings.max_concurrent_api_calls, 5)
        self.client = Groq(api_key=settings.groq_api_key)
        self.model = settings.groq_model

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(self, slide_groups: list[SlideGroup]) -> list[SlideGroup]:
        """
        Generate speaker notes for all slides in all groups.

        Returns the same slide groups with notes populated.
        """
        log_step(self.AGENT_NAME, "Generating speaker notes via Groq API (Llama 3)")

        total_slides = sum(len(g.slides) for g in slide_groups)
        log_step(self.AGENT_NAME, f"Processing {total_slides} slides across {len(slide_groups)} groups")

        # Run async batch generation
        asyncio.run(self._generate_all(slide_groups))

        log_success(self.AGENT_NAME, f"Speaker notes generated for {total_slides} slides")
        return slide_groups

    # ------------------------------------------------------------------
    # Async batch processing
    # ------------------------------------------------------------------

    async def _generate_all(self, slide_groups: list[SlideGroup]) -> None:
        """Process all slides with rate-limited concurrency."""
        semaphore = asyncio.Semaphore(self.max_concurrent)

        tasks = []
        for group in slide_groups:
            for i, slide in enumerate(group.slides):
                next_slide = group.slides[i + 1] if i + 1 < len(group.slides) else None
                tasks.append(self._generate_one(semaphore, slide, next_slide))

        await asyncio.gather(*tasks, return_exceptions=True)

    async def _generate_one(
        self,
        semaphore: asyncio.Semaphore,
        slide: SlideData,
        next_slide: SlideData | None,
    ) -> None:
        """Generate notes for a single slide."""
        async with semaphore:
            try:
                notes = await asyncio.to_thread(
                    self._call_groq, slide, next_slide
                )
                slide.notes = notes
            except Exception as e:
                log_error(
                    self.AGENT_NAME,
                    f"Failed to generate notes for slide {slide.index}: {e}",
                )
                if not slide.notes:
                    slide.notes = f"[Auto-generation failed: {e}]"

    # ------------------------------------------------------------------
    # Groq API call
    # ------------------------------------------------------------------

    def _call_groq(self, slide: SlideData, next_slide: SlideData | None) -> str:
        """Call Groq API to generate speaker notes for a slide."""
        user_content = self._build_user_prompt(slide, next_slide)

        response = self.client.chat.completions.create(
            model=self.model,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": user_content},
            ],
            max_tokens=512,
            temperature=0.7,
        )

        return response.choices[0].message.content.strip()

    def _build_user_prompt(self, slide: SlideData, next_slide: SlideData | None) -> str:
        """Build the user prompt."""
        parts = [
            f"**Slide Title:** {slide.title or 'Untitled'}",
            f"**Slide Content:**\n{slide.content or 'No content'}",
        ]

        if slide.notes:
            parts.append(f"**Existing Notes:**\n{slide.notes}")

        if next_slide:
            parts.append(f"**Next Slide Title:** {next_slide.title or 'Untitled'}")

        parts.append(
            "\nWrite speaker notes for this slide following the system instructions."
        )

        return "\n\n".join(parts)
