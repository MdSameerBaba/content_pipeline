"""Data models for the Ingestion Agent and shared across the pipeline."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Optional


class SlideType(str, Enum):
    """Type classification for slides."""
    CONTENT = "content"
    TOC = "toc"
    SUMMARY = "summary"
    TITLE = "title"
    SECTION = "section"


@dataclass
class ImageData:
    """Represents an image extracted from a slide."""
    name: str
    content_type: str
    width: Optional[int] = None
    height: Optional[int] = None
    blob: Optional[bytes] = None
    source_path: Optional[str] = None
    is_broken: bool = False

    def __repr__(self) -> str:
        return f"ImageData(name={self.name!r}, broken={self.is_broken})"


@dataclass
class SlideData:
    """Represents a single parsed slide from a PPTX file."""
    index: int
    title: str
    content: str = ""
    notes: str = ""
    images: list[ImageData] = field(default_factory=list)
    has_icon: bool = False
    slide_type: SlideType = SlideType.CONTENT
    layout_name: str = ""
    shapes_count: int = 0
    metadata: dict[str, Any] = field(default_factory=dict)

    @property
    def text_summary(self) -> str:
        """Return a combined text summary of the slide for embedding/search."""
        parts = []
        if self.title:
            parts.append(self.title)
        if self.content:
            parts.append(self.content)
        if self.notes:
            parts.append(self.notes)
        return "\n".join(parts)

    def __repr__(self) -> str:
        return f"SlideData(index={self.index}, title={self.title!r})"


@dataclass
class SlideGroup:
    """Represents a logical group of slides (batch of 15–20)."""
    group_id: str
    title: str
    slides: list[SlideData] = field(default_factory=list)
    toc_slide: Optional[SlideData] = None
    summary_slide: Optional[SlideData] = None
    metadata: dict[str, Any] = field(default_factory=dict)

    @property
    def all_slides(self) -> list[SlideData]:
        """Return all slides including ToC and Summary."""
        result = []
        if self.toc_slide:
            result.append(self.toc_slide)
        result.extend(self.slides)
        if self.summary_slide:
            result.append(self.summary_slide)
        return result

    @property
    def slide_count(self) -> int:
        return len(self.all_slides)

    def __repr__(self) -> str:
        return f"SlideGroup(id={self.group_id!r}, title={self.title!r}, slides={len(self.slides)})"


@dataclass
class SuggestedSlide:
    """A slide suggested by the Content Gap Agent."""
    title: str
    key_points: list[str] = field(default_factory=list)
    source_section: str = ""
    confidence: float = 0.0
    rationale: str = ""


@dataclass
class GapReport:
    """Report from the Content Gap Agent comparing slides to book draft."""
    covered_topics: list[str] = field(default_factory=list)
    missing_topics: list[str] = field(default_factory=list)
    suggested_slides: list[SuggestedSlide] = field(default_factory=list)
    coverage_score: float = 0.0
    total_book_sections: int = 0
    total_slide_topics: int = 0

    def to_dict(self) -> dict[str, Any]:
        """Serialize to dictionary for JSON export."""
        return {
            "covered_topics": self.covered_topics,
            "missing_topics": self.missing_topics,
            "suggested_slides": [
                {
                    "title": s.title,
                    "key_points": s.key_points,
                    "source_section": s.source_section,
                    "confidence": s.confidence,
                    "rationale": s.rationale,
                }
                for s in self.suggested_slides
            ],
            "coverage_score": self.coverage_score,
            "total_book_sections": self.total_book_sections,
            "total_slide_topics": self.total_slide_topics,
        }


@dataclass
class MediaRecoveryRecord:
    """Record of a single media recovery action."""
    slide_index: int
    original_name: str
    action: str  # "restored", "regenerated", "failed"
    new_path: Optional[str] = None
    prompt_used: Optional[str] = None
    error: Optional[str] = None


@dataclass
class MediaRecoveryReport:
    """Report from the Media Recovery Agent."""
    records: list[MediaRecoveryRecord] = field(default_factory=list)
    total_broken: int = 0
    total_restored: int = 0
    total_regenerated: int = 0
    total_failed: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {
            "total_broken": self.total_broken,
            "total_restored": self.total_restored,
            "total_regenerated": self.total_regenerated,
            "total_failed": self.total_failed,
            "records": [
                {
                    "slide_index": r.slide_index,
                    "original_name": r.original_name,
                    "action": r.action,
                    "new_path": r.new_path,
                    "prompt_used": r.prompt_used,
                    "error": r.error,
                }
                for r in self.records
            ],
        }


@dataclass
class TranscriptDiff:
    """Diff between speaker notes and voice-over transcript."""
    slide_index: int
    original_notes: str
    transcript: str
    divergence_pct: float
    flagged: bool = False


@dataclass
class VoiceReport:
    """Report from the Voice-Over Agent."""
    audio_files: list[str] = field(default_factory=list)
    transcript_diffs: list[TranscriptDiff] = field(default_factory=list)
    flagged_slides: list[int] = field(default_factory=list)
    total_audio_duration_sec: float = 0.0

    def to_dict(self) -> dict[str, Any]:
        return {
            "audio_files": self.audio_files,
            "flagged_slides": self.flagged_slides,
            "total_audio_duration_sec": self.total_audio_duration_sec,
            "transcript_diffs": [
                {
                    "slide_index": d.slide_index,
                    "divergence_pct": d.divergence_pct,
                    "flagged": d.flagged,
                }
                for d in self.transcript_diffs
            ],
        }


@dataclass
class PronunciationEntry:
    """A technical term with pronunciation guidance."""
    term: str
    phonetic: str  # IPA or simplified phonetic spelling
    context: str = ""  # which slide / sentence it appears in
    slide_index: int = -1
    ssml_hint: str = ""  # SSML <phoneme> markup for TTS


@dataclass
class PronunciationReport:
    """Report from the Pronunciation Agent."""
    entries: list[PronunciationEntry] = field(default_factory=list)
    total_terms_scanned: int = 0
    total_flagged: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {
            "total_terms_scanned": self.total_terms_scanned,
            "total_flagged": self.total_flagged,
            "entries": [
                {
                    "term": e.term,
                    "phonetic": e.phonetic,
                    "context": e.context,
                    "slide_index": e.slide_index,
                    "ssml_hint": e.ssml_hint,
                }
                for e in self.entries
            ],
        }


@dataclass
class TranscriptCorrection:
    """A corrected transcript segment aligned to original notes."""
    slide_index: int
    original_notes: str
    raw_transcript: str
    corrected_transcript: str
    corrections_made: list[str] = field(default_factory=list)
    alignment_score: float = 0.0


@dataclass
class TranscriptQAReport:
    """Report from the Transcript QA Agent."""
    corrections: list[TranscriptCorrection] = field(default_factory=list)
    total_slides_checked: int = 0
    total_corrections: int = 0
    avg_alignment_score: float = 0.0

    def to_dict(self) -> dict[str, Any]:
        return {
            "total_slides_checked": self.total_slides_checked,
            "total_corrections": self.total_corrections,
            "avg_alignment_score": self.avg_alignment_score,
            "corrections": [
                {
                    "slide_index": c.slide_index,
                    "corrections_made": c.corrections_made,
                    "alignment_score": c.alignment_score,
                }
                for c in self.corrections
            ],
        }


@dataclass
class ReviewFlag:
    """A single review item flagged for human attention."""
    slide_index: int
    category: str  # "pronunciation", "transcript_qa", "overflow", "gap", "media"
    severity: str  # "info", "warning", "critical"
    message: str
    agent_source: str = ""
    auto_fixable: bool = False


@dataclass
class ReviewReport:
    """Aggregated review report flagging items for human reviewer."""
    flags: list[ReviewFlag] = field(default_factory=list)
    total_flags: int = 0
    critical_count: int = 0
    warning_count: int = 0
    info_count: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {
            "total_flags": self.total_flags,
            "critical_count": self.critical_count,
            "warning_count": self.warning_count,
            "info_count": self.info_count,
            "flags": [
                {
                    "slide_index": f.slide_index,
                    "category": f.category,
                    "severity": f.severity,
                    "message": f.message,
                    "agent_source": f.agent_source,
                    "auto_fixable": f.auto_fixable,
                }
                for f in self.flags
            ],
        }


@dataclass
class PipelineResult:
    """Final result from the pipeline orchestrator."""
    output_files: list[str] = field(default_factory=list)
    gap_report: Optional[GapReport] = None
    media_report: Optional[MediaRecoveryReport] = None
    voice_report: Optional[VoiceReport] = None
    pronunciation_report: Optional[PronunciationReport] = None
    transcript_qa_report: Optional[TranscriptQAReport] = None
    review_report: Optional[ReviewReport] = None
    errors: list[str] = field(default_factory=list)
    run_id: str = ""
    status: str = "completed"
