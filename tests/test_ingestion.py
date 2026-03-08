"""Tests for the Ingestion Agent."""

from pathlib import Path
from unittest.mock import MagicMock, patch
import tempfile

import pytest

from agents.ingestion.models import SlideData, SlideGroup, SlideType, ImageData


class TestSlideData:
    """Test SlideData model."""

    def test_text_summary_combines_fields(self):
        slide = SlideData(
            index=0,
            title="Test Title",
            content="Test content here",
            notes="Speaker notes here",
        )
        summary = slide.text_summary
        assert "Test Title" in summary
        assert "Test content here" in summary
        assert "Speaker notes here" in summary

    def test_text_summary_handles_empty(self):
        slide = SlideData(index=0, title="", content="", notes="")
        assert slide.text_summary == ""

    def test_repr(self):
        slide = SlideData(index=5, title="My Slide")
        assert "5" in repr(slide)
        assert "My Slide" in repr(slide)


class TestSlideGroup:
    """Test SlideGroup model."""

    def test_all_slides_includes_toc_and_summary(self):
        slides = [SlideData(index=i, title=f"Slide {i}") for i in range(3)]
        toc = SlideData(index=-1, title="ToC", slide_type=SlideType.TOC)
        summary = SlideData(index=-2, title="Summary", slide_type=SlideType.SUMMARY)

        group = SlideGroup(
            group_id="test",
            title="Test Group",
            slides=slides,
            toc_slide=toc,
            summary_slide=summary,
        )

        all_slides = group.all_slides
        assert len(all_slides) == 5
        assert all_slides[0].slide_type == SlideType.TOC
        assert all_slides[-1].slide_type == SlideType.SUMMARY

    def test_slide_count(self):
        slides = [SlideData(index=i, title=f"S{i}") for i in range(10)]
        group = SlideGroup(group_id="x", title="X", slides=slides)
        assert group.slide_count == 10

    def test_slide_count_with_toc_summary(self):
        slides = [SlideData(index=i, title=f"S{i}") for i in range(10)]
        toc = SlideData(index=-1, title="ToC")
        summary = SlideData(index=-2, title="Summary")
        group = SlideGroup(
            group_id="x", title="X", slides=slides,
            toc_slide=toc, summary_slide=summary,
        )
        assert group.slide_count == 12


class TestIngestAgent:
    """Test IngestAgent with mocked PPTX files."""

    def test_import(self):
        """Verify the agent can be imported."""
        from agents.ingestion.agent import IngestAgent
        agent = IngestAgent()
        assert agent is not None

    def test_file_not_found_raises(self):
        from agents.ingestion.agent import IngestAgent
        agent = IngestAgent()
        with pytest.raises(FileNotFoundError):
            agent.run("nonexistent.pptx")

    def test_wrong_extension_raises(self):
        from agents.ingestion.agent import IngestAgent
        agent = IngestAgent()

        tmp_path = None
        try:
            with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as f:
                f.write(b"not a pptx")
                tmp_path = f.name
            with pytest.raises(ValueError, match="Expected a .pptx file"):
                agent.run(tmp_path)
        finally:
            if tmp_path:
                Path(tmp_path).unlink(missing_ok=True)

    def test_clustering_small_deck(self):
        """A deck with fewer slides than max should produce 1 group."""
        from agents.ingestion.agent import IngestAgent
        agent = IngestAgent(max_group_size=20)

        slides = [SlideData(index=i, title=f"Slide {i}", content=f"Content {i}") for i in range(5)]
        groups = agent._cluster_slides(slides)

        assert len(groups) == 1
        assert len(groups[0].slides) == 5

    def test_clustering_large_deck(self):
        """A deck with 40 slides should produce 2 groups."""
        from agents.ingestion.agent import IngestAgent
        agent = IngestAgent(min_group_size=15, max_group_size=20)

        slides = [SlideData(index=i, title=f"Slide {i}", content=f"Content {i}") for i in range(40)]
        groups = agent._cluster_slides(slides)

        assert len(groups) >= 2
        for group in groups:
            assert len(group.slides) >= agent.min_group_size or group == groups[-1]

    def test_toc_generation(self):
        from agents.ingestion.agent import IngestAgent
        agent = IngestAgent()

        slides = [SlideData(index=i, title=f"Topic {i}") for i in range(5)]
        group = SlideGroup(group_id="test", title="Test", slides=slides)

        toc = agent._make_toc_slide(group)
        assert toc.slide_type == SlideType.TOC
        assert "Topic 0" in toc.content
        assert "Topic 4" in toc.content

    def test_summary_generation(self):
        from agents.ingestion.agent import IngestAgent
        agent = IngestAgent()

        slides = [SlideData(index=i, title=f"Topic {i}") for i in range(5)]
        group = SlideGroup(group_id="test", title="Test", slides=slides)

        summary = agent._make_summary_slide(group)
        assert summary.slide_type == SlideType.SUMMARY
        assert "Topic 0" in summary.content


class TestImageData:
    def test_broken_image(self):
        img = ImageData(name="test.png", content_type="image/png", is_broken=True)
        assert img.is_broken

    def test_repr(self):
        img = ImageData(name="logo.png", content_type="image/png")
        assert "logo.png" in repr(img)
