"""
Review Flag Agent — Aggregates issues from all pipeline agents and generates
a unified review report for human reviewers.

Flags items by severity (critical / warning / info) across categories:
- Pronunciation issues
- Transcript QA divergences
- Overflow fixes applied
- Content gaps detected
- Media recovery actions
- Voice-over failures
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Optional

from agents.ingestion.models import (
    GapReport,
    MediaRecoveryReport,
    PronunciationReport,
    ReviewFlag,
    ReviewReport,
    TranscriptQAReport,
    VoiceReport,
)
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning


class ReviewFlagAgent:
    """
    Aggregate results from all pipeline agents and flag items
    requiring human review, organized by severity and category.
    """

    AGENT_NAME = "ReviewFlagAgent"

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(
        self,
        gap_report: Optional[GapReport] = None,
        voice_report: Optional[VoiceReport] = None,
        media_report: Optional[MediaRecoveryReport] = None,
        pronunciation_report: Optional[PronunciationReport] = None,
        transcript_qa_report: Optional[TranscriptQAReport] = None,
        overflow_fixes: Optional[list[dict]] = None,
    ) -> ReviewReport:
        """
        Aggregate all agent reports into a unified review report.
        """
        report = ReviewReport()

        log_step(self.AGENT_NAME, "Aggregating review flags from all agents...")

        # 1. Content gap flags
        if gap_report:
            self._flag_gaps(report, gap_report)

        # 2. Voice-over flags
        if voice_report:
            self._flag_voice_issues(report, voice_report)

        # 3. Media recovery flags
        if media_report:
            self._flag_media_issues(report, media_report)

        # 4. Pronunciation flags
        if pronunciation_report:
            self._flag_pronunciation(report, pronunciation_report)

        # 5. Transcript QA flags
        if transcript_qa_report:
            self._flag_transcript_qa(report, transcript_qa_report)

        # 6. Overflow fix flags
        if overflow_fixes:
            self._flag_overflow(report, overflow_fixes)

        # Compute totals
        report.total_flags = len(report.flags)
        report.critical_count = sum(1 for f in report.flags if f.severity == "critical")
        report.warning_count = sum(1 for f in report.flags if f.severity == "warning")
        report.info_count = sum(1 for f in report.flags if f.severity == "info")

        log_success(
            self.AGENT_NAME,
            f"Review report: {report.total_flags} flags "
            f"({report.critical_count} critical, "
            f"{report.warning_count} warning, "
            f"{report.info_count} info)",
        )
        return report

    # ------------------------------------------------------------------
    # Gap analysis flags
    # ------------------------------------------------------------------

    def _flag_gaps(self, report: ReviewReport, gap_report: GapReport) -> None:
        """Flag missing content topics from gap analysis."""
        for topic in gap_report.missing_topics:
            report.flags.append(ReviewFlag(
                slide_index=-1,
                category="gap",
                severity="warning",
                message=f"Missing topic not covered in slides: {topic}",
                agent_source="GapAgent",
                auto_fixable=False,
            ))

        if gap_report.coverage_score < 50:
            report.flags.append(ReviewFlag(
                slide_index=-1,
                category="gap",
                severity="critical",
                message=f"Low content coverage score: {gap_report.coverage_score}% "
                        f"(< 50% threshold)",
                agent_source="GapAgent",
                auto_fixable=False,
            ))

        for suggestion in gap_report.suggested_slides:
            report.flags.append(ReviewFlag(
                slide_index=-1,
                category="gap",
                severity="info",
                message=f"Suggested new slide: '{suggestion.title}' "
                        f"(confidence: {suggestion.confidence:.0%})",
                agent_source="GapAgent",
                auto_fixable=False,
            ))

    # ------------------------------------------------------------------
    # Voice-over flags
    # ------------------------------------------------------------------

    def _flag_voice_issues(self, report: ReviewReport, voice_report: VoiceReport) -> None:
        """Flag voice-over issues (transcript divergences, failures)."""
        for diff in voice_report.transcript_diffs:
            if diff.flagged:
                report.flags.append(ReviewFlag(
                    slide_index=diff.slide_index,
                    category="voice",
                    severity="warning",
                    message=f"Transcript divergence {diff.divergence_pct:.1%} "
                            f"exceeds threshold — TTS may have mispronounced content",
                    agent_source="VoiceAgent",
                    auto_fixable=False,
                ))

        for slide_idx in voice_report.flagged_slides:
            if not any(
                f.slide_index == slide_idx and f.category == "voice"
                for f in report.flags
            ):
                report.flags.append(ReviewFlag(
                    slide_index=slide_idx,
                    category="voice",
                    severity="warning",
                    message="Slide flagged for voice-over review",
                    agent_source="VoiceAgent",
                    auto_fixable=False,
                ))

    # ------------------------------------------------------------------
    # Media recovery flags
    # ------------------------------------------------------------------

    def _flag_media_issues(
        self, report: ReviewReport, media_report: MediaRecoveryReport
    ) -> None:
        """Flag media recovery actions and failures."""
        for record in media_report.records:
            if record.action == "failed":
                report.flags.append(ReviewFlag(
                    slide_index=record.slide_index,
                    category="media",
                    severity="critical",
                    message=f"Failed to recover media '{record.original_name}': "
                            f"{record.error or 'unknown error'}",
                    agent_source="MediaAgent",
                    auto_fixable=False,
                ))
            elif record.action == "regenerated":
                report.flags.append(ReviewFlag(
                    slide_index=record.slide_index,
                    category="media",
                    severity="info",
                    message=f"AI-regenerated image for '{record.original_name}' "
                            f"— verify quality",
                    agent_source="MediaAgent",
                    auto_fixable=False,
                ))

    # ------------------------------------------------------------------
    # Pronunciation flags
    # ------------------------------------------------------------------

    def _flag_pronunciation(
        self, report: ReviewReport, pron_report: PronunciationReport
    ) -> None:
        """Flag pronunciation challenges for TTS review."""
        for entry in pron_report.entries:
            report.flags.append(ReviewFlag(
                slide_index=entry.slide_index,
                category="pronunciation",
                severity="info",
                message=f"Technical term '{entry.term}' — pronounce as: {entry.phonetic}",
                agent_source="PronunciationAgent",
                auto_fixable=True,
            ))

    # ------------------------------------------------------------------
    # Transcript QA flags
    # ------------------------------------------------------------------

    def _flag_transcript_qa(
        self, report: ReviewReport, qa_report: TranscriptQAReport
    ) -> None:
        """Flag transcript corrections and alignment issues."""
        for correction in qa_report.corrections:
            if correction.corrections_made:
                severity = "warning" if correction.alignment_score < 0.8 else "info"
                report.flags.append(ReviewFlag(
                    slide_index=correction.slide_index,
                    category="transcript_qa",
                    severity=severity,
                    message=f"Transcript alignment {correction.alignment_score:.1%} — "
                            f"{len(correction.corrections_made)} corrections: "
                            f"{'; '.join(correction.corrections_made[:3])}",
                    agent_source="TranscriptQAAgent",
                    auto_fixable=True,
                ))

    # ------------------------------------------------------------------
    # Overflow flags
    # ------------------------------------------------------------------

    def _flag_overflow(
        self, report: ReviewReport, overflow_fixes: list[dict]
    ) -> None:
        """Flag overflow fixes that were auto-applied."""
        for fix in overflow_fixes:
            slide_idx = fix.get("slide_index", -1)
            fix_type = fix.get("fix_type", "unknown")
            report.flags.append(ReviewFlag(
                slide_index=slide_idx,
                category="overflow",
                severity="info",
                message=f"Auto-fixed overflow: {fix_type} — verify text is readable",
                agent_source="OverflowAgent",
                auto_fixable=True,
            ))

    # ------------------------------------------------------------------
    # Report saving
    # ------------------------------------------------------------------

    def save_report(self, report: ReviewReport, output_dir: Path | str) -> Path:
        """Save review report to JSON file."""
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)

        report_path = output_dir / "review_report.json"
        report_path.write_text(
            json.dumps(report.to_dict(), indent=2, ensure_ascii=False),
            encoding="utf-8",
        )

        log_step(self.AGENT_NAME, f"Saved review report: {report_path.name}")
        return report_path
