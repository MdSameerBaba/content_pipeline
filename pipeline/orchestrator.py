"""
Pipeline Orchestrator — Connects all agents into a working pipeline
with checkpointing, fail-fast error handling, and CLI entry point.

Execution order (P0 → P1):
  1. IngestAgent  → slide_groups
  2. DesignAgent  → themed presentation
  3. GapAgent     → gap_report
  4. SpeakerNotes → notes injected
  5. [Save checkpoint — human review gate]
  6. MediaAgent   → image recovery  (P1)
  7. VoiceAgent   → voice-over      (P1)
  8. Save final outputs
"""

from __future__ import annotations

import argparse
import json
import sys
import uuid
from datetime import datetime
from pathlib import Path
from typing import Optional

from pptx import Presentation

from agents.ingestion.agent import IngestAgent
from agents.ingestion.models import (
    GapReport,
    MediaRecoveryReport,
    PipelineResult,
    PronunciationReport,
    ReviewReport,
    SlideGroup,
    TranscriptQAReport,
    VoiceReport,
)
from agents.design.agent import DesignAgent
from agents.gap.agent import GapAgent
from agents.speaker.agent import SpeakerNotesAgent
from agents.overflow.agent import OverflowAgent
from agents.structure.agent import ModuleStructureAgent
from agents.media.agent import MediaAgent
from agents.voice.agent import VoiceAgent
from agents.video.agent import VideoAgent
from agents.pronunciation.agent import PronunciationAgent
from agents.transcript_qa.agent import TranscriptQAAgent
from agents.review.agent import ReviewFlagAgent
from config.settings import settings
from utils.logger import log_step, log_success, log_error, log_warning, console


class Pipeline:
    """
    Main orchestrator that runs all agents in sequence with
    checkpointing and error recovery.
    """

    AGENT_NAME = "Pipeline"

    def __init__(
        self,
        pptx_path: str | Path,
        icon_path: str | Path | None = None,
        book_draft_path: str | Path | None = None,
        output_dir: str | Path | None = None,
        run_p1: bool = False,
    ):
        self.pptx_path = Path(pptx_path)
        self.icon_path = Path(icon_path) if icon_path else None
        self.book_draft_path = Path(book_draft_path) if book_draft_path else None
        self.output_dir = Path(output_dir) if output_dir else settings.outputs_dir

        self.run_p1 = run_p1
        self.run_id = datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6]
        self.run_dir = self.output_dir / self.run_id
        self.state_file = self.run_dir / "pipeline_state.json"

        self.errors: list[str] = []
        self.state: dict = {}

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(self) -> PipelineResult:
        """Execute the full pipeline. Returns PipelineResult."""
        settings.ensure_dirs()
        self.run_dir.mkdir(parents=True, exist_ok=True)

        console.rule(f"[bold cyan]Pipeline Run: {self.run_id}[/bold cyan]")
        log_step(self.AGENT_NAME, f"Input: {self.pptx_path.name}")
        log_step(self.AGENT_NAME, f"Output: {self.run_dir}")

        result = PipelineResult(run_id=self.run_id)

        try:
            # ── Phase 0: Ingestion ───────────────────────────────────
            slide_groups = self._run_ingestion()
            self._checkpoint("ingestion", {"groups": len(slide_groups)})

            # ── Phase 0: Design ──────────────────────────────────────
            prs = Presentation(str(self.pptx_path))
            prs = self._run_design(prs, slide_groups)
            self._checkpoint("design", {"status": "complete"})
            # ── Phase 0: Module Structure ───────────────────────────────
            prs, slide_groups, structure_actions = self._run_module_structure(prs, slide_groups)
            self._checkpoint("module_structure", {"actions": len(structure_actions)})

            # ── Phase 0: Overflow Detection & Fix ─────────────────────
            prs, overflow_fixes = self._run_overflow_check(prs)
            self._checkpoint("overflow_fix", {"fixes": len(overflow_fixes)})
            # ── Phase 0: Gap Analysis ────────────────────────────────
            gap_report = None
            if self.book_draft_path and self.book_draft_path.exists():
                gap_report = self._run_gap_analysis(slide_groups)
                self._checkpoint("gap_analysis", {"coverage": gap_report.coverage_score})
                result.gap_report = gap_report
            else:
                log_warning(self.AGENT_NAME, "No book draft provided — skipping gap analysis")

            # ── Phase 0: Speaker Notes ───────────────────────────────
            if settings.groq_api_key:
                slide_groups = self._run_speaker_notes(slide_groups)
                self._checkpoint("speaker_notes", {"status": "complete"})

                # Write notes back into the PPTX
                self._inject_notes_into_pptx(prs, slide_groups)
            else:
                log_warning(self.AGENT_NAME, "No Groq API key — skipping speaker notes")

            # ── Save P0 outputs ──────────────────────────────────────
            output_files = self._save_outputs(prs, slide_groups, gap_report)
            result.output_files = output_files
            self._checkpoint("p0_complete", {"files": output_files})

            console.rule("[bold green]P0 Complete — Ready for Human Review[/bold green]")

            # ── Phase 1: Post-Review Agents (optional) ────────────────
            if self.run_p1:
                log_step(self.AGENT_NAME, "Running P1 agents...")

                prs_p1 = Presentation(str(output_files[0])) if output_files else prs

                # ── P1: Media Recovery ─────────────────────────────────
                media_report = self._run_media_recovery(prs_p1, slide_groups)
                result.media_report = media_report
                self._checkpoint("media_recovery", media_report.to_dict())

                # ── P1: Pronunciation Check ────────────────────────────
                pronunciation_report = self._run_pronunciation_check(slide_groups)
                result.pronunciation_report = pronunciation_report
                self._checkpoint("pronunciation", pronunciation_report.to_dict())

                # ── P1: Voice-Over (TTS) ───────────────────────────────
                voice_report = self._run_voice_over(slide_groups)
                result.voice_report = voice_report
                self._checkpoint("voice_over", voice_report.to_dict())

                # ── P1: Transcript QA ──────────────────────────────────
                audio_dir = self.run_dir / "audio"
                transcript_qa_report = self._run_transcript_qa(
                    slide_groups, voice_report, audio_dir
                )
                result.transcript_qa_report = transcript_qa_report
                self._checkpoint("transcript_qa", transcript_qa_report.to_dict())

                # Save P1 outputs
                p1_path = self.run_dir / "final_themed.pptx"
                prs_p1.save(str(p1_path))
                result.output_files.append(str(p1_path))

                # ── P1: Video Generation ───────────────────────────────
                pptx_for_video = str(p1_path) if p1_path.exists() else str(output_files[0])
                video_result = self._run_video_generation(
                    pptx_for_video, audio_dir, voice_report
                )
                self._checkpoint("video_generation", video_result)
                if video_result.get("video_path"):
                    result.output_files.append(video_result["video_path"])

                # ── P1: Review Flag Aggregation ────────────────────────
                review_report = self._run_review_flagging(
                    gap_report=gap_report,
                    voice_report=voice_report,
                    media_report=media_report,
                    pronunciation_report=pronunciation_report,
                    transcript_qa_report=transcript_qa_report,
                    overflow_fixes=overflow_fixes,
                )
                result.review_report = review_report
                self._checkpoint("review_flags", review_report.to_dict())

                # Save review report JSON
                review_agent = ReviewFlagAgent()
                review_path = review_agent.save_report(review_report, self.run_dir)
                result.output_files.append(str(review_path))

                console.rule("[bold green]P1 Complete — Full Pipeline Done[/bold green]")

        except Exception as e:
            log_error(self.AGENT_NAME, f"Pipeline failed: {e}")
            self.errors.append(str(e))
            result.status = "failed"
            import traceback
            traceback.print_exc()

        result.errors = self.errors

        # Save final state
        self._checkpoint("final", {
            "status": result.status,
            "errors": result.errors,
            "output_files": result.output_files,
        })

        return result

    # ------------------------------------------------------------------
    # Agent runners
    # ------------------------------------------------------------------

    def _run_ingestion(self) -> list[SlideGroup]:
        log_step(self.AGENT_NAME, "─── Running Ingestion Agent ───")
        agent = IngestAgent()
        return agent.run(self.pptx_path)

    def _run_design(self, prs: Presentation, groups: list[SlideGroup]) -> Presentation:
        log_step(self.AGENT_NAME, "─── Running Design Agent ───")
        agent = DesignAgent(icon_path=self.icon_path)
        return agent.run(prs, groups)

    def _run_gap_analysis(self, groups: list[SlideGroup]) -> GapReport:
        log_step(self.AGENT_NAME, "─── Running Gap Analysis Agent ───")
        agent = GapAgent()
        return agent.run(groups, self.book_draft_path)

    def _run_speaker_notes(self, groups: list[SlideGroup]) -> list[SlideGroup]:
        log_step(self.AGENT_NAME, "─── Running Speaker Notes Agent ───")
        agent = SpeakerNotesAgent()
        return agent.run(groups)

    def _run_module_structure(
        self, prs: Presentation, groups: list[SlideGroup]
    ) -> tuple[Presentation, list[SlideGroup], list[dict]]:
        log_step(self.AGENT_NAME, "─── Running Module Structure Agent ───")
        agent = ModuleStructureAgent()
        return agent.run(prs, groups)

    def _run_overflow_check(
        self, prs: Presentation
    ) -> tuple[Presentation, list[dict]]:
        log_step(self.AGENT_NAME, "─── Running Overflow Detection Agent ───")
        agent = OverflowAgent()
        return agent.run(prs)

    def _run_media_recovery(
        self, prs: Presentation, groups: list[SlideGroup]
    ) -> MediaRecoveryReport:
        log_step(self.AGENT_NAME, "─── Running Media Recovery Agent ───")
        agent = MediaAgent()
        _, report = agent.run(prs, groups)
        return report

    def _run_voice_over(self, groups: list[SlideGroup]) -> VoiceReport:
        log_step(self.AGENT_NAME, "─── Running Voice-Over Agent ───")
        agent = VoiceAgent(output_dir=self.run_dir / "audio")
        return agent.run(groups)

    def _run_pronunciation_check(
        self, groups: list[SlideGroup]
    ) -> PronunciationReport:
        log_step(self.AGENT_NAME, "─── Running Pronunciation Agent ───")
        agent = PronunciationAgent()
        return agent.run(groups)

    def _run_transcript_qa(
        self,
        groups: list[SlideGroup],
        voice_report: VoiceReport,
        audio_dir: Path,
    ) -> TranscriptQAReport:
        log_step(self.AGENT_NAME, "─── Running Transcript QA Agent ───")
        agent = TranscriptQAAgent()
        return agent.run(groups, voice_report, audio_dir)

    def _run_review_flagging(
        self,
        gap_report: Optional[GapReport] = None,
        voice_report: Optional[VoiceReport] = None,
        media_report: Optional[MediaRecoveryReport] = None,
        pronunciation_report: Optional[PronunciationReport] = None,
        transcript_qa_report: Optional[TranscriptQAReport] = None,
        overflow_fixes: Optional[list[dict]] = None,
    ) -> ReviewReport:
        log_step(self.AGENT_NAME, "─── Running Review Flag Agent ───")
        agent = ReviewFlagAgent()
        return agent.run(
            gap_report=gap_report,
            voice_report=voice_report,
            media_report=media_report,
            pronunciation_report=pronunciation_report,
            transcript_qa_report=transcript_qa_report,
            overflow_fixes=overflow_fixes,
        )

    def _run_video_generation(
        self,
        pptx_path: str,
        audio_dir: Path,
        voice_report: VoiceReport | None = None,
    ) -> dict:
        log_step(self.AGENT_NAME, "─── Running Video Generation Agent ───")
        agent = VideoAgent(output_dir=self.run_dir / "video")
        return agent.run(
            pptx_path=pptx_path,
            audio_dir=str(audio_dir) if audio_dir.exists() else None,
            voice_report=voice_report,
        )

    # ------------------------------------------------------------------
    # Notes injection
    # ------------------------------------------------------------------

    def _inject_notes_into_pptx(
        self, prs: Presentation, slide_groups: list[SlideGroup]
    ) -> None:
        """Write generated notes back into the PPTX slides."""
        slide_notes_map = {}
        for group in slide_groups:
            for slide_data in group.slides:
                if slide_data.index >= 0 and slide_data.notes:
                    slide_notes_map[slide_data.index] = slide_data.notes

        for idx, slide in enumerate(prs.slides):
            if idx in slide_notes_map:
                notes_slide = slide.notes_slide
                notes_slide.notes_text_frame.text = slide_notes_map[idx]

        log_step(self.AGENT_NAME, f"Injected notes into {len(slide_notes_map)} slides")

    # ------------------------------------------------------------------
    # Output saving
    # ------------------------------------------------------------------

    def _save_outputs(
        self,
        prs: Presentation,
        groups: list[SlideGroup],
        gap_report: Optional[GapReport],
    ) -> list[str]:
        """Save all outputs to the run directory."""
        output_files = []

        # Save themed PPTX
        pptx_out = self.run_dir / "themed_presentation.pptx"
        prs.save(str(pptx_out))
        output_files.append(str(pptx_out))
        log_step(self.AGENT_NAME, f"Saved: {pptx_out.name}")

        # Save gap report
        if gap_report:
            gap_out = self.run_dir / "gap_report.json"
            gap_out.write_text(
                json.dumps(gap_report.to_dict(), indent=2, ensure_ascii=False),
                encoding="utf-8",
            )
            output_files.append(str(gap_out))
            log_step(self.AGENT_NAME, f"Saved: {gap_out.name}")

        # Save slide groups metadata
        groups_out = self.run_dir / "slide_groups.json"
        groups_data = []
        for g in groups:
            groups_data.append({
                "group_id": g.group_id,
                "title": g.title,
                "slide_count": g.slide_count,
                "slides": [
                    {"index": s.index, "title": s.title, "type": s.slide_type.value}
                    for s in g.slides
                ],
            })
        groups_out.write_text(
            json.dumps(groups_data, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        output_files.append(str(groups_out))

        return output_files

    # ------------------------------------------------------------------
    # Checkpointing
    # ------------------------------------------------------------------

    def _checkpoint(self, stage: str, data: dict) -> None:
        """Save pipeline state checkpoint for recovery."""
        self.state[stage] = {
            "timestamp": datetime.now().isoformat(),
            "data": data,
        }
        self.state_file.write_text(
            json.dumps(self.state, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )


# ======================================================================
# CLI Entry Point
# ======================================================================

def main():
    parser = argparse.ArgumentParser(
        description="AI Content Pipeline — PPT Automation System",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # P0 only (ingest, design, gap analysis, speaker notes)
  python -m pipeline.orchestrator --pptx input.pptx --icon brand.png --book draft.pdf

  # Full pipeline including P1 (media recovery, voice-over)
  python -m pipeline.orchestrator --pptx input.pptx --icon brand.png --book draft.pdf --p1

  # Minimal run (no book, no icon)
  python -m pipeline.orchestrator --pptx input.pptx
        """,
    )

    parser.add_argument("--pptx", required=True, help="Path to input PPTX file")
    parser.add_argument("--icon", default=None, help="Path to brand icon PNG")
    parser.add_argument("--book", default=None, help="Path to book draft (PDF/MD/TXT)")
    parser.add_argument("--output", default=None, help="Output directory (default: ./outputs/)")
    parser.add_argument("--p1", action="store_true", help="Also run P1 agents (media, voice)")

    args = parser.parse_args()

    pipeline = Pipeline(
        pptx_path=args.pptx,
        icon_path=args.icon,
        book_draft_path=args.book,
        output_dir=args.output,
        run_p1=args.p1,
    )

    result = pipeline.run()

    # Print summary
    console.print()
    console.rule("[bold]Pipeline Summary[/bold]")
    console.print(f"  Run ID:  {result.run_id}")
    console.print(f"  Status:  {'[green]' + result.status + '[/green]' if result.status == 'completed' else '[red]' + result.status + '[/red]'}")
    console.print(f"  Files:   {len(result.output_files)}")

    if result.gap_report:
        console.print(f"  Coverage: {result.gap_report.coverage_score}%")
        console.print(f"  Missing:  {len(result.gap_report.missing_topics)} topics")

    if result.pronunciation_report:
        console.print(f"  Pronunciation: {result.pronunciation_report.total_flagged} terms flagged")

    if result.transcript_qa_report:
        console.print(
            f"  Transcript QA: {result.transcript_qa_report.total_slides_checked} checked, "
            f"{result.transcript_qa_report.total_corrections} corrections, "
            f"avg alignment: {result.transcript_qa_report.avg_alignment_score:.1%}"
        )

    if result.review_report:
        rr = result.review_report
        console.print(
            f"  Review Flags: {rr.total_flags} total "
            f"([red]{rr.critical_count} critical[/red], "
            f"[yellow]{rr.warning_count} warning[/yellow], "
            f"[blue]{rr.info_count} info[/blue])"
        )

    if result.errors:
        console.print(f"  [red]Errors:  {len(result.errors)}[/red]")
        for err in result.errors:
            console.print(f"    → {err}")

    console.print()

    sys.exit(0 if result.status == "completed" else 1)


if __name__ == "__main__":
    main()
