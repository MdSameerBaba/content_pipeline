"""Tests for pipeline models and orchestrator."""

import json
import tempfile
from pathlib import Path

import pytest

from agents.ingestion.models import (
    GapReport,
    MediaRecoveryReport,
    MediaRecoveryRecord,
    PipelineResult,
    SuggestedSlide,
    TranscriptDiff,
    VoiceReport,
)


class TestGapReportSerialization:
    def test_full_roundtrip(self):
        report = GapReport(
            covered_topics=["ML Basics", "Neural Nets"],
            missing_topics=["Transformers", "RL"],
            suggested_slides=[
                SuggestedSlide(
                    title="Transformers",
                    key_points=["Attention mechanism", "BERT", "GPT"],
                    source_section="Chapter 5",
                    confidence=0.85,
                )
            ],
            coverage_score=60.0,
            total_book_sections=5,
            total_slide_topics=3,
        )

        d = report.to_dict()
        serialized = json.dumps(d)
        loaded = json.loads(serialized)

        assert loaded["coverage_score"] == 60.0
        assert len(loaded["suggested_slides"]) == 1
        assert loaded["suggested_slides"][0]["title"] == "Transformers"


class TestMediaRecoveryReport:
    def test_to_dict(self):
        report = MediaRecoveryReport(
            total_broken=3,
            total_restored=1,
            total_regenerated=1,
            total_failed=1,
            records=[
                MediaRecoveryRecord(
                    slide_index=0,
                    original_name="img1.png",
                    action="restored",
                    new_path="/path/to/img1.png",
                ),
                MediaRecoveryRecord(
                    slide_index=1,
                    original_name="img2.png",
                    action="regenerated",
                    prompt_used="test prompt",
                ),
                MediaRecoveryRecord(
                    slide_index=2,
                    original_name="img3.png",
                    action="failed",
                    error="No source available",
                ),
            ],
        )

        d = report.to_dict()
        assert d["total_broken"] == 3
        assert len(d["records"]) == 3
        assert d["records"][0]["action"] == "restored"


class TestVoiceReport:
    def test_to_dict(self):
        report = VoiceReport(
            audio_files=["slide_0.mp3", "slide_1.mp3"],
            transcript_diffs=[
                TranscriptDiff(
                    slide_index=0,
                    original_notes="Hello world",
                    transcript="Hello world",
                    divergence_pct=0.0,
                    flagged=False,
                ),
                TranscriptDiff(
                    slide_index=1,
                    original_notes="Technical content",
                    transcript="Something different",
                    divergence_pct=0.45,
                    flagged=True,
                ),
            ],
            flagged_slides=[1],
            total_audio_duration_sec=120.5,
        )

        d = report.to_dict()
        assert len(d["audio_files"]) == 2
        assert d["flagged_slides"] == [1]
        assert d["transcript_diffs"][1]["flagged"] is True


class TestPipelineResult:
    def test_defaults(self):
        result = PipelineResult()
        assert result.status == "completed"
        assert result.errors == []
        assert result.output_files == []

    def test_with_errors(self):
        result = PipelineResult(
            status="failed",
            errors=["Something broke"],
            run_id="test_123",
        )
        assert result.status == "failed"
        assert len(result.errors) == 1
