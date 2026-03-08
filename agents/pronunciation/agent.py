"""
Pronunciation Agent — Scans speaker notes for technical terms and jargon,
generates pronunciation guides (IPA + phonetic), and produces SSML hints
for improved TTS quality.

Uses Groq LLM to identify challenging terms and generate pronunciation guidance.
"""

from __future__ import annotations

import json
import re
from typing import Optional

from agents.ingestion.models import (
    PronunciationEntry,
    PronunciationReport,
    SlideGroup,
)
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


# Common technical terms with known pronunciation challenges
KNOWN_PRONUNCIATIONS: dict[str, str] = {
    "kubernetes": "koo-ber-NET-eez",
    "nginx": "engine-X",
    "sql": "S-Q-L or sequel",
    "gui": "GOO-ee",
    "api": "A-P-I",
    "oauth": "OH-auth",
    "yaml": "YAM-ul",
    "json": "JAY-son",
    "regex": "REJ-ex",
    "sudo": "SOO-doo",
    "linux": "LIN-ux",
    "cli": "C-L-I",
    "sdk": "S-D-K",
    "aws": "A-W-S",
    "azure": "AZH-er",
    "pytorch": "PIE-torch",
    "tensorflow": "TEN-sor-flow",
    "llm": "L-L-M",
    "gpt": "G-P-T",
    "rag": "R-A-G (retrieval augmented generation)",
    "llama": "LAH-mah",
    "langchain": "LANG-chain",
    "chromadb": "CROW-mah-D-B",
    "pptx": "P-P-T-X",
    "huggingface": "HUG-ging-face",
    "fastapi": "fast-A-P-I",
    "uvicorn": "YOU-vi-corn",
    "async": "AY-sink",
    "await": "ah-WAIT",
    "agile": "AJ-ile",
    "scrum": "SKRUM",
    "devops": "dev-OPS",
    "ci/cd": "C-I / C-D",
    "saas": "SAS (rhymes with class)",
    "paas": "PAS (rhymes with class)",
    "iaas": "I-A-S",
    "ieee": "I-triple-E",
    "autonomy": "aw-TON-oh-mee",
    "autonomous": "aw-TON-oh-mus",
    "agentic": "ay-JEN-tik",
    "orchestration": "OR-keh-STRAY-shun",
    "idempotent": "eye-dem-POH-tent",
    "webhook": "WEB-hook",
}


class PronunciationAgent:
    """
    Scan speaker notes for technical terms and generate pronunciation guides
    with IPA/phonetic spellings and SSML markup for TTS improvement.
    """

    AGENT_NAME = "PronunciationAgent"

    def __init__(self):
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

    def run(self, slide_groups: list[SlideGroup]) -> PronunciationReport:
        """
        Scan all slides with speaker notes for technical terms,
        generate pronunciation guides.
        """
        report = PronunciationReport()

        all_slides = []
        for group in slide_groups:
            all_slides.extend(group.slides)

        slides_with_notes = [s for s in all_slides if s.notes and s.notes.strip()]
        log_step(
            self.AGENT_NAME,
            f"Scanning {len(slides_with_notes)} slides for pronunciation challenges",
        )

        all_terms: set[str] = set()
        slide_terms: dict[int, list[str]] = {}

        for slide in slides_with_notes:
            terms = self._extract_technical_terms(slide.notes)
            slide_terms[slide.index] = terms
            all_terms.update(t.lower() for t in terms)
            report.total_terms_scanned += len(terms)

        log_step(self.AGENT_NAME, f"Found {len(all_terms)} unique technical terms")

        # Check against known pronunciations first
        for slide in slides_with_notes:
            terms = slide_terms.get(slide.index, [])
            for term in terms:
                lower_term = term.lower()

                # Check known pronunciations
                if lower_term in KNOWN_PRONUNCIATIONS:
                    entry = PronunciationEntry(
                        term=term,
                        phonetic=KNOWN_PRONUNCIATIONS[lower_term],
                        context=self._get_term_context(slide.notes, term),
                        slide_index=slide.index,
                        ssml_hint=self._generate_ssml(term, KNOWN_PRONUNCIATIONS[lower_term]),
                    )
                    report.entries.append(entry)

        # Use LLM for unknown technical terms
        unknown_terms = [
            t for t in all_terms
            if t.lower() not in KNOWN_PRONUNCIATIONS
        ]

        if unknown_terms and self.groq_client:
            llm_entries = self._get_llm_pronunciations(unknown_terms, slides_with_notes, slide_terms)
            report.entries.extend(llm_entries)

        report.total_flagged = len(report.entries)

        # Deduplicate by term (keep first occurrence)
        seen = set()
        unique_entries = []
        for entry in report.entries:
            key = entry.term.lower()
            if key not in seen:
                seen.add(key)
                unique_entries.append(entry)
        report.entries = unique_entries
        report.total_flagged = len(unique_entries)

        log_success(
            self.AGENT_NAME,
            f"Pronunciation guide: {report.total_flagged} terms flagged "
            f"from {report.total_terms_scanned} scanned",
        )
        return report

    # ------------------------------------------------------------------
    # Term extraction
    # ------------------------------------------------------------------

    def _extract_technical_terms(self, text: str) -> list[str]:
        """
        Extract technical terms from text that may need pronunciation guidance.

        Identifies: acronyms (ALL CAPS), camelCase, snake_case, hyphenated terms,
        version numbers, terms with digits, and words with unusual patterns.
        """
        terms: list[str] = []

        # Acronyms (2+ uppercase letters)
        acronyms = re.findall(r'\b[A-Z]{2,}\b', text)
        terms.extend(acronyms)

        # CamelCase / PascalCase words
        camel = re.findall(r'\b[A-Z][a-z]+(?:[A-Z][a-z]+)+\b', text)
        terms.extend(camel)

        # snake_case terms
        snake = re.findall(r'\b[a-z]+(?:_[a-z]+)+\b', text)
        terms.extend(snake)

        # Hyphenated technical terms
        hyphenated = re.findall(r'\b[a-zA-Z]+(?:-[a-zA-Z]+)+\b', text)
        # Filter out common English hyphenated words
        common_hyphens = {"well-known", "state-of-the-art", "real-time", "high-level", "low-level"}
        terms.extend(h for h in hyphenated if h.lower() not in common_hyphens)

        # Terms with digits (v2, GPT-4, etc.)
        digit_terms = re.findall(r'\b[a-zA-Z]+[\d]+[a-zA-Z]*\b', text)
        terms.extend(digit_terms)

        # Known technical patterns
        for word in text.split():
            cleaned = re.sub(r'[^\w/-]', '', word)
            if cleaned.lower() in KNOWN_PRONUNCIATIONS:
                terms.append(cleaned)

        return list(set(terms))

    def _get_term_context(self, text: str, term: str) -> str:
        """Get the sentence containing the term for context."""
        sentences = re.split(r'[.!?]+', text)
        for sentence in sentences:
            if term.lower() in sentence.lower():
                return sentence.strip()[:120]
        return ""

    # ------------------------------------------------------------------
    # SSML generation
    # ------------------------------------------------------------------

    def _generate_ssml(self, term: str, phonetic: str) -> str:
        """Generate SSML phoneme markup for TTS engines."""
        # Clean phonetic to a simple IPA-like representation
        return f'<phoneme alphabet="x-sampa" ph="{phonetic}">{term}</phoneme>'

    # ------------------------------------------------------------------
    # LLM pronunciation lookup
    # ------------------------------------------------------------------

    def _get_llm_pronunciations(
        self,
        terms: list[str],
        slides: list,
        slide_terms: dict[int, list[str]],
    ) -> list[PronunciationEntry]:
        """Use Groq LLM to generate pronunciation guides for unknown terms."""
        entries = []

        # Batch terms into groups of 20
        batch_size = 20
        for i in range(0, len(terms), batch_size):
            batch = terms[i:i + batch_size]
            batch_entries = self._query_llm_batch(batch)
            entries.extend(batch_entries)

        # Map entries back to slides
        for entry in entries:
            for slide_idx, terms_list in slide_terms.items():
                if any(t.lower() == entry.term.lower() for t in terms_list):
                    entry.slide_index = slide_idx
                    break

        return entries

    def _query_llm_batch(self, terms: list[str]) -> list[PronunciationEntry]:
        """Query Groq LLM for pronunciation of a batch of terms."""
        if not self.groq_client:
            return []

        prompt = f"""You are a pronunciation expert. For each technical term below, provide:
1. The phonetic pronunciation (simple English phonetic, not IPA)
2. Any notes on common mispronunciations

Terms: {', '.join(terms)}

Respond in JSON array format:
[
  {{"term": "example", "phonetic": "eg-ZAM-pul", "note": "stress on second syllable"}}
]

Only include terms that genuinely have pronunciation challenges (not common English words).
Return an empty array [] if none of the terms have pronunciation issues."""

        try:
            response = self.groq_client.chat.completions.create(
                model=settings.groq_model,
                messages=[
                    {"role": "system", "content": "You are a pronunciation expert for technical presentations. Respond only with valid JSON."},
                    {"role": "user", "content": prompt},
                ],
                temperature=0.3,
                max_tokens=2000,
            )

            content = response.choices[0].message.content.strip()

            # Extract JSON from response
            json_match = re.search(r'\[.*\]', content, re.DOTALL)
            if json_match:
                items = json.loads(json_match.group())
                entries = []
                for item in items:
                    if isinstance(item, dict) and "term" in item:
                        entry = PronunciationEntry(
                            term=item["term"],
                            phonetic=item.get("phonetic", ""),
                            context=item.get("note", ""),
                            ssml_hint=self._generate_ssml(
                                item["term"], item.get("phonetic", "")
                            ),
                        )
                        entries.append(entry)
                return entries

        except Exception as e:
            log_error(self.AGENT_NAME, f"LLM pronunciation query failed: {e}")

        return []
