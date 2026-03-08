"""Tests for the Gap Agent."""

import tempfile
from pathlib import Path

import pytest

from agents.ingestion.models import SlideData, SlideGroup, GapReport


class TestGapAgent:
    """Test GapAgent content analysis."""

    def test_import(self):
        from agents.gap.agent import GapAgent
        agent = GapAgent()
        assert agent is not None

    def test_chunk_text_by_headings(self):
        from agents.gap.agent import GapAgent
        agent = GapAgent()

        text = """# Chapter 1
Introduction content here.

# Chapter 2
Second chapter content.

# Chapter 3
Third chapter content."""

        chunks = agent._chunk_text(text)
        assert len(chunks) >= 3

    def test_chunk_text_large_section(self):
        from agents.gap.agent import GapAgent
        agent = GapAgent()

        text = "A" * 2000
        chunks = agent._chunk_text(text, max_chunk_size=500)
        assert len(chunks) >= 1
        for chunk in chunks:
            assert len(chunk) <= 500 + 100  # allow some overflow

    def test_extract_slide_topics(self):
        from agents.gap.agent import GapAgent
        agent = GapAgent()

        groups = [
            SlideGroup(
                group_id="g1",
                title="Group 1",
                slides=[
                    SlideData(index=0, title="Machine Learning Basics", content="Introduction to ML concepts"),
                    SlideData(index=1, title="Neural Networks", content="Deep learning fundamentals"),
                ],
            )
        ]

        topics = agent._extract_slide_topics(groups)
        assert "Machine Learning Basics" in topics
        assert "Neural Networks" in topics

    def test_run_with_text_file(self):
        from agents.gap.agent import GapAgent
        agent = GapAgent()

        groups = [
            SlideGroup(
                group_id="g1",
                title="Test",
                slides=[
                    SlideData(index=0, title="Topic Alpha", content="Alpha content details"),
                    SlideData(index=1, title="Topic Beta", content="Beta content details"),
                ],
            )
        ]

        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".md", delete=False, encoding="utf-8"
        ) as f:
            f.write("# Topic Alpha\nAlpha book section.\n\n# Topic Gamma\nGamma section not in slides.\n")
            f.flush()

            try:
                report = agent.run(groups, f.name)
                assert isinstance(report, GapReport)
                assert report.total_book_sections >= 2
            finally:
                Path(f.name).unlink()

    def test_missing_file_returns_empty(self):
        from agents.gap.agent import GapAgent
        agent = GapAgent()

        report = agent.run([], "nonexistent_book.pdf")
        assert isinstance(report, GapReport)
        assert len(report.missing_topics) == 0


class TestGapReport:
    def test_to_dict(self):
        report = GapReport(
            covered_topics=["A", "B"],
            missing_topics=["C"],
            coverage_score=66.7,
            total_book_sections=3,
            total_slide_topics=2,
        )
        d = report.to_dict()
        assert d["coverage_score"] == 66.7
        assert len(d["covered_topics"]) == 2
        assert len(d["missing_topics"]) == 1
