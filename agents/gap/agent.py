"""
Content Gap Agent — Uses RAG to compare slide content against a book draft
and identify topics missing from the presentation.
"""

from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Optional

from agents.ingestion.models import (
    GapReport,
    SlideData,
    SlideGroup,
    SuggestedSlide,
)
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


class GapAgent:
    """RAG-based content gap analysis: slides vs. book draft."""

    AGENT_NAME = "GapAgent"

    def __init__(self):
        self._index = None
        self._collection = None

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(
        self,
        slide_groups: list[SlideGroup],
        book_draft_path: str | Path,
    ) -> GapReport:
        """
        Analyze content gaps between the slide deck and book draft.

        Args:
            slide_groups: parsed slide groups from IngestAgent
            book_draft_path: path to the book draft (PDF, MD, or TXT)

        Returns:
            GapReport with covered topics, missing topics, and suggested slides.
        """
        book_draft_path = Path(book_draft_path)
        if not book_draft_path.exists():
            log_error(self.AGENT_NAME, f"Book draft not found: {book_draft_path}")
            return GapReport()

        log_step(self.AGENT_NAME, f"Indexing book draft: {book_draft_path.name}")

        # 1. Load and chunk book
        book_sections = self._load_book(book_draft_path)
        log_step(self.AGENT_NAME, f"Extracted {len(book_sections)} sections from book")

        # 2. Build vector index
        self._build_index(book_sections)

        # 3. Collect all slide topics
        slide_topics = self._extract_slide_topics(slide_groups)
        log_step(self.AGENT_NAME, f"Found {len(slide_topics)} unique slide topics")

        # 4. Find coverage
        covered, missing = self._analyze_coverage(slide_topics, book_sections)

        # 5. Suggest new slides for missing topics
        suggestions = self._suggest_slides(missing)

        coverage_score = (
            len(covered) / len(book_sections) * 100 if book_sections else 0
        )

        report = GapReport(
            covered_topics=covered,
            missing_topics=missing,
            suggested_slides=suggestions,
            coverage_score=round(coverage_score, 1),
            total_book_sections=len(book_sections),
            total_slide_topics=len(slide_topics),
        )

        log_success(
            self.AGENT_NAME,
            f"Gap analysis complete — {len(covered)} covered, {len(missing)} missing "
            f"({report.coverage_score}% coverage)",
        )
        return report

    # ------------------------------------------------------------------
    # Book loading
    # ------------------------------------------------------------------

    def _load_book(self, path: Path) -> list[str]:
        """Load and chunk the book draft into sections."""
        suffix = path.suffix.lower()

        if suffix in (".md", ".txt"):
            return self._load_text_file(path)
        elif suffix == ".pdf":
            return self._load_pdf(path)
        else:
            log_warning(self.AGENT_NAME, f"Unsupported format {suffix}, trying as text")
            return self._load_text_file(path)

    def _load_text_file(self, path: Path) -> list[str]:
        """Load a markdown or text file and split into sections."""
        text = path.read_text(encoding="utf-8", errors="replace")
        return self._chunk_text(text)

    def _load_pdf(self, path: Path) -> list[str]:
        """Load a PDF file and extract text sections."""
        try:
            from llama_index.readers.file import PDFReader

            reader = PDFReader()
            documents = reader.load_data(file=path)
            full_text = "\n\n".join(doc.text for doc in documents)
            return self._chunk_text(full_text)
        except ImportError:
            log_warning(
                self.AGENT_NAME,
                "llama-index PDF reader not available. Install llama-index-readers-file.",
            )
            # Fallback: try PyPDF2 or pdfplumber
            try:
                import pdfplumber

                with pdfplumber.open(str(path)) as pdf:
                    full_text = "\n\n".join(
                        page.extract_text() or "" for page in pdf.pages
                    )
                return self._chunk_text(full_text)
            except ImportError:
                log_error(self.AGENT_NAME, "No PDF reader available")
                return []

    def _chunk_text(self, text: str, max_chunk_size: int = 1000) -> list[str]:
        """Split text into chunks by headings or paragraph boundaries."""
        # Split by markdown headings first
        sections = re.split(r"\n#{1,3}\s+", text)
        sections = [s.strip() for s in sections if s.strip()]

        # Further chunk if sections are too large
        final_chunks = []
        for section in sections:
            if len(section) <= max_chunk_size:
                final_chunks.append(section)
            else:
                # Split by double newlines (paragraphs)
                paragraphs = section.split("\n\n")
                current = ""
                for para in paragraphs:
                    if len(current) + len(para) > max_chunk_size and current:
                        final_chunks.append(current.strip())
                        current = para
                    else:
                        current += "\n\n" + para if current else para
                if current.strip():
                    # If a single block is still too large, force-split by size
                    remaining = current.strip()
                    while len(remaining) > max_chunk_size:
                        final_chunks.append(remaining[:max_chunk_size])
                        remaining = remaining[max_chunk_size:]
                    if remaining:
                        final_chunks.append(remaining)

        return final_chunks

    # ------------------------------------------------------------------
    # Vector index
    # ------------------------------------------------------------------

    def _build_index(self, sections: list[str]) -> None:
        """Build a ChromaDB vector index from book sections."""
        try:
            import chromadb

            client = chromadb.PersistentClient(path=str(settings.chroma_path))

            # Create or get collection
            collection_name = "book_draft"
            self._collection = client.get_or_create_collection(
                name=collection_name,
                metadata={"hnsw:space": "cosine"},
            )

            # Upsert sections
            ids = [hashlib.md5(s.encode()).hexdigest()[:16] for s in sections]
            self._collection.upsert(
                ids=ids,
                documents=sections,
            )

            log_step(self.AGENT_NAME, f"Indexed {len(sections)} sections into ChromaDB")

        except ImportError:
            log_warning(self.AGENT_NAME, "ChromaDB not available — using keyword fallback")
            self._collection = None

    # ------------------------------------------------------------------
    # Coverage analysis
    # ------------------------------------------------------------------

    def _extract_slide_topics(self, slide_groups: list[SlideGroup]) -> list[str]:
        """Extract unique topics from slide titles and content."""
        topics = set()
        for group in slide_groups:
            for slide in group.slides:
                if slide.title:
                    topics.add(slide.title)
                # Extract key phrases from content
                if slide.content:
                    sentences = slide.content.split("\n")
                    for s in sentences[:3]:  # first 3 lines as topic indicators
                        s = s.strip().strip("•-–—")
                        if s and len(s) > 10:
                            topics.add(s.strip())
        return list(topics)

    def _analyze_coverage(
        self,
        slide_topics: list[str],
        book_sections: list[str],
    ) -> tuple[list[str], list[str]]:
        """
        Compare slide topics against book sections to find coverage gaps.

        Uses vector search if available, falls back to keyword matching.
        """
        covered = []
        missing = []

        for section in book_sections:
            # Get a section "title" (first line or first ~80 chars)
            section_title = section.split("\n")[0][:80].strip()

            if self._collection:
                # Vector similarity search
                results = self._collection.query(
                    query_texts=[section_title],
                    n_results=3,
                )
                # Check if any slide topic is semantically close
                # ChromaDB returns distances (lower = more similar for cosine)
                if results and results["distances"]:
                    min_distance = min(results["distances"][0]) if results["distances"][0] else 1.0
                    if min_distance < 0.5:  # threshold for "covered"
                        covered.append(section_title)
                        continue

            # Keyword fallback
            section_words = set(re.findall(r"\w{4,}", section.lower()))
            matched = False
            for topic in slide_topics:
                topic_words = set(re.findall(r"\w{4,}", topic.lower()))
                overlap = len(section_words & topic_words)
                if overlap >= 3:  # at least 3 shared meaningful words
                    covered.append(section_title)
                    matched = True
                    break

            if not matched:
                missing.append(section_title)

        return covered, missing

    # ------------------------------------------------------------------
    # Slide suggestions
    # ------------------------------------------------------------------

    def _suggest_slides(self, missing_topics: list[str]) -> list[SuggestedSlide]:
        """Generate slide suggestions for missing topics."""
        suggestions = []
        for topic in missing_topics[:20]:  # limit to top 20 suggestions
            suggestions.append(
                SuggestedSlide(
                    title=f"NEW: {topic}",
                    key_points=[
                        f"Cover key concepts from: {topic[:60]}",
                        "Include practical examples",
                        "Add visual diagram if applicable",
                    ],
                    source_section=topic,
                    confidence=0.7,
                    rationale=f"This topic appears in the book draft but is not covered in any slide.",
                )
            )
        return suggestions
