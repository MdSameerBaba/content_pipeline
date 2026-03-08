"""
Module Structure Agent — Ensures each slide module/group has proper
intro, content, and conclusion slides. Generates missing ones using
LLM or template-based approach.
"""

from __future__ import annotations

import re
from typing import Optional

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

from agents.ingestion.models import SlideData, SlideGroup, SlideType
from config.settings import settings
from utils.logger import log_step, log_success, log_warning

try:
    from groq import Groq

    GROQ_AVAILABLE = True
except ImportError:
    GROQ_AVAILABLE = False


def _hex_to_rgb(hex_color: str) -> RGBColor:
    hex_color = hex_color.lstrip("#")
    return RGBColor(
        int(hex_color[0:2], 16),
        int(hex_color[2:4], 16),
        int(hex_color[4:6], 16),
    )


class ModuleStructureAgent:
    """Ensure each slide group has an intro slide, content slides, and a conclusion slide."""

    AGENT_NAME = "StructureAgent"

    # Keywords that indicate an intro slide already exists
    INTRO_KEYWORDS = (
        "introduction", "intro", "overview", "welcome", "agenda",
        "about", "objectives", "goals", "outline",
    )
    # Keywords that indicate a conclusion slide already exists
    CONCLUSION_KEYWORDS = (
        "conclusion", "summary", "recap", "takeaway", "key takeaways",
        "wrap up", "wrap-up", "closing", "thank you", "thanks",
        "questions", "q&a", "next steps", "what's next",
    )

    def __init__(self):
        self.groq_client = None
        if GROQ_AVAILABLE and settings.groq_api_key:
            self.groq_client = Groq(api_key=settings.groq_api_key)

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def run(
        self,
        prs: Presentation,
        slide_groups: list[SlideGroup],
    ) -> tuple[Presentation, list[SlideGroup], list[dict]]:
        """
        Analyze each module's structure and add intro/conclusion
        slides where missing.

        Returns:
            (modified Presentation, updated slide_groups, list of actions taken)
        """
        log_step(self.AGENT_NAME, f"Checking module structure for {len(slide_groups)} groups")

        actions: list[dict] = []

        for group in slide_groups:
            has_intro = self._has_intro(group)
            has_conclusion = self._has_conclusion(group)

            if not has_intro:
                intro_slide = self._create_intro_slide(prs, group)
                if intro_slide:
                    # Insert intro at the beginning of the group
                    group.slides.insert(0, intro_slide)
                    actions.append({
                        "group_id": group.group_id,
                        "group_title": group.title,
                        "action": "added_intro_slide",
                        "slide_title": intro_slide.title,
                    })
                    log_step(
                        self.AGENT_NAME,
                        f"Added intro slide to module: {group.title}",
                    )

            if not has_conclusion:
                conclusion_slide = self._create_conclusion_slide(prs, group)
                if conclusion_slide:
                    # Append conclusion at the end of the group
                    group.slides.append(conclusion_slide)
                    actions.append({
                        "group_id": group.group_id,
                        "group_title": group.title,
                        "action": "added_conclusion_slide",
                        "slide_title": conclusion_slide.title,
                    })
                    log_step(
                        self.AGENT_NAME,
                        f"Added conclusion slide to module: {group.title}",
                    )

            if has_intro and has_conclusion:
                log_step(
                    self.AGENT_NAME,
                    f"Module '{group.title}' already has intro + conclusion",
                )

        total_added = len(actions)
        if total_added > 0:
            log_success(self.AGENT_NAME, f"Added {total_added} structural slides")
        else:
            log_success(self.AGENT_NAME, "All modules have proper structure")

        return prs, slide_groups, actions

    # ------------------------------------------------------------------
    # Detection
    # ------------------------------------------------------------------

    def _has_intro(self, group: SlideGroup) -> bool:
        """Check if the group already has an intro-like slide."""
        if not group.slides:
            return False

        # Check first 2 slides
        for slide in group.slides[:2]:
            title_lower = (slide.title or "").lower().strip()
            if any(kw in title_lower for kw in self.INTRO_KEYWORDS):
                return True
            if slide.slide_type in (SlideType.TITLE, SlideType.TOC):
                return True

        return False

    def _has_conclusion(self, group: SlideGroup) -> bool:
        """Check if the group already has a conclusion-like slide."""
        if not group.slides:
            return False

        # Check last 2 slides
        for slide in group.slides[-2:]:
            title_lower = (slide.title or "").lower().strip()
            if any(kw in title_lower for kw in self.CONCLUSION_KEYWORDS):
                return True
            if slide.slide_type == SlideType.SUMMARY:
                return True

        return False

    # ------------------------------------------------------------------
    # Slide Generation
    # ------------------------------------------------------------------

    def _create_intro_slide(
        self, prs: Presentation, group: SlideGroup
    ) -> Optional[SlideData]:
        """Create an intro slide for a module."""
        # Gather topic info from the group's slides
        topic_titles = [s.title for s in group.slides if s.title]

        # Generate intro content
        if self.groq_client:
            intro_content = self._generate_intro_with_llm(group.title, topic_titles)
        else:
            intro_content = self._generate_intro_template(group.title, topic_titles)

        # Create the actual slide in the presentation
        slide_layout = self._get_best_layout(prs, "title")
        slide = prs.slides.add_slide(slide_layout)

        # Set title
        intro_title = f"Module: {group.title}"
        if slide.shapes.title:
            slide.shapes.title.text = intro_title

        # Add content (subtopics list)
        for shape in slide.placeholders:
            if shape.placeholder_format.idx == 1:  # body placeholder
                tf = shape.text_frame
                tf.clear()
                tf.text = intro_content
                break
        else:
            # No body placeholder — add a text box
            txBox = slide.shapes.add_textbox(
                Inches(0.8), Inches(2.0),
                prs.slide_width - Inches(1.6), Inches(4.0),
            )
            txBox.text_frame.text = intro_content
            txBox.text_frame.word_wrap = True

        # Create SlideData for tracking
        new_index = len(prs.slides) - 1
        return SlideData(
            index=new_index,
            title=intro_title,
            content=intro_content,
            slide_type=SlideType.SECTION,
        )

    def _create_conclusion_slide(
        self, prs: Presentation, group: SlideGroup
    ) -> Optional[SlideData]:
        """Create a conclusion/summary slide for a module."""
        topic_titles = [s.title for s in group.slides if s.title]

        # Generate conclusion content
        if self.groq_client:
            conclusion_content = self._generate_conclusion_with_llm(
                group.title, topic_titles
            )
        else:
            conclusion_content = self._generate_conclusion_template(
                group.title, topic_titles
            )

        # Create the actual slide
        slide_layout = self._get_best_layout(prs, "content")
        slide = prs.slides.add_slide(slide_layout)

        conclusion_title = f"Summary: {group.title}"
        if slide.shapes.title:
            slide.shapes.title.text = conclusion_title

        for shape in slide.placeholders:
            if shape.placeholder_format.idx == 1:
                tf = shape.text_frame
                tf.clear()
                tf.text = conclusion_content
                break
        else:
            txBox = slide.shapes.add_textbox(
                Inches(0.8), Inches(2.0),
                prs.slide_width - Inches(1.6), Inches(4.0),
            )
            txBox.text_frame.text = conclusion_content
            txBox.text_frame.word_wrap = True

        new_index = len(prs.slides) - 1
        return SlideData(
            index=new_index,
            title=conclusion_title,
            content=conclusion_content,
            slide_type=SlideType.SUMMARY,
        )

    # ------------------------------------------------------------------
    # LLM-powered content generation
    # ------------------------------------------------------------------

    def _generate_intro_with_llm(
        self, module_title: str, topic_titles: list[str]
    ) -> str:
        """Use Groq/Llama to generate a compelling intro for the module."""
        topics_list = "\n".join(f"- {t}" for t in topic_titles[:10])
        prompt = f"""Write a brief, engaging introduction for a presentation module titled "{module_title}".

The module covers these topics:
{topics_list}

Requirements:
- 2-3 sentences setting context and why this matters
- Then list the key topics as bullet points with "•" prefix
- Conversational, professional tone
- Do NOT include the module title itself — just the intro text
- Keep it concise (under 120 words)"""

        try:
            response = self.groq_client.chat.completions.create(
                model=settings.groq_model,
                messages=[
                    {"role": "system", "content": "You write concise, engaging presentation content."},
                    {"role": "user", "content": prompt},
                ],
                max_tokens=256,
                temperature=0.7,
            )
            return response.choices[0].message.content.strip()
        except Exception as e:
            log_warning(self.AGENT_NAME, f"LLM intro generation failed: {e}")
            return self._generate_intro_template(module_title, topic_titles)

    def _generate_conclusion_with_llm(
        self, module_title: str, topic_titles: list[str]
    ) -> str:
        """Use Groq/Llama to generate a conclusion for the module."""
        topics_list = "\n".join(f"- {t}" for t in topic_titles[:10])
        prompt = f"""Write a concise conclusion/summary for a presentation module titled "{module_title}".

Topics covered:
{topics_list}

Requirements:
- Start with "Key Takeaways:" as a header line
- List 3-5 key takeaways as bullet points with "•" prefix
- End with a forward-looking sentence about implications or next steps
- Professional tone
- Keep it under 100 words"""

        try:
            response = self.groq_client.chat.completions.create(
                model=settings.groq_model,
                messages=[
                    {"role": "system", "content": "You write concise, engaging presentation content."},
                    {"role": "user", "content": prompt},
                ],
                max_tokens=256,
                temperature=0.7,
            )
            return response.choices[0].message.content.strip()
        except Exception as e:
            log_warning(self.AGENT_NAME, f"LLM conclusion generation failed: {e}")
            return self._generate_conclusion_template(module_title, topic_titles)

    # ------------------------------------------------------------------
    # Template-based fallback content
    # ------------------------------------------------------------------

    def _generate_intro_template(
        self, module_title: str, topic_titles: list[str]
    ) -> str:
        """Generate intro content using a template (no LLM needed)."""
        lines = [f"In this module, we will explore {module_title}.", ""]
        lines.append("Topics covered:")
        for t in topic_titles[:8]:
            lines.append(f"• {t}")
        return "\n".join(lines)

    def _generate_conclusion_template(
        self, module_title: str, topic_titles: list[str]
    ) -> str:
        """Generate conclusion content using a template (no LLM needed)."""
        lines = ["Key Takeaways:", ""]
        for t in topic_titles[:5]:
            lines.append(f"• {t}")
        lines.append("")
        lines.append("These concepts form the foundation for the next steps ahead.")
        return "\n".join(lines)

    # ------------------------------------------------------------------
    # Layout helpers
    # ------------------------------------------------------------------

    def _get_best_layout(self, prs: Presentation, preference: str) -> object:
        """Find the best matching slide layout."""
        preference_lower = preference.lower()

        for layout in prs.slide_layouts:
            name_lower = layout.name.lower()
            if preference_lower in name_lower:
                return layout

        # Fallback: return first layout with at least a title placeholder
        for layout in prs.slide_layouts:
            for ph in layout.placeholders:
                if ph.placeholder_format.idx == 0:  # title
                    return layout

        # Last resort: first layout
        return prs.slide_layouts[0]
