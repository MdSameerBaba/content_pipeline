"""
AI Content Pipeline — Product Web Application

Multi-step wizard interface for:
1. Upload PPTX + reference material
2. Review suggested module splits
3. Track pipeline phases in real-time
4. Review & edit speaker notes
5. Choose voice settings & generate video
6. Download final video
"""

from __future__ import annotations

import asyncio
import json
import os
import shutil
import threading
import uuid
from datetime import datetime
from pathlib import Path
from typing import Optional

from fastapi import (
    FastAPI,
    File,
    Form,
    HTTPException,
    Request,
    UploadFile,
)
from fastapi.responses import (
    FileResponse,
    HTMLResponse,
    JSONResponse,
    StreamingResponse,
)
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

# Ensure ffmpeg is on PATH
try:
    import imageio_ffmpeg
    _ffmpeg_dir = str(Path(imageio_ffmpeg.get_ffmpeg_exe()).parent)
    if _ffmpeg_dir not in os.environ.get("PATH", ""):
        os.environ["PATH"] = _ffmpeg_dir + os.pathsep + os.environ.get("PATH", "")
except ImportError:
    pass

from config.settings import settings


def _add_global_title_and_agenda(
    prs,
    slide_groups: list,
    filename: str,
) -> tuple:
    """
    Insert a Title slide at position 0 and an Agenda slide at position 1.
    Also adds a Conclusion slide at the very end.
    Moves existing slides to accommodate.
    """
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from agents.ingestion.models import SlideData, SlideType
    import re
    import copy
    from lxml import etree

    slide_width = prs.slide_width
    slide_height = prs.slide_height

    # Determine a nice presentation title from filename
    title_text = Path(filename).stem.replace("_", " ").replace("-", " ")
    # Capitalize words
    title_text = " ".join(w.capitalize() for w in title_text.split())

    # Collect all topic titles for agenda
    all_topics = []
    for group in slide_groups:
        for slide in group.slides:
            if slide.title and slide.title.strip():
                all_topics.append(slide.title.strip())

    # --- Helper: find a layout ---
    def _find_layout(keyword):
        for layout in prs.slide_layouts:
            if keyword.lower() in layout.name.lower():
                return layout
        return prs.slide_layouts[0]

    # Helper to move a slide to a specific position
    def _move_slide_to(prs, from_idx, to_idx):
        """Move a slide from from_idx to to_idx in the slide list."""
        sldIdLst = prs.part._element.sldIdLst
        sldId_list = list(sldIdLst)
        el = sldId_list[from_idx]
        sldIdLst.remove(el)
        if to_idx >= len(list(sldIdLst)):
            sldIdLst.append(el)
        else:
            ref = list(sldIdLst)[to_idx]
            sldIdLst.insert(sldIdLst.index(ref), el)

    # ── 1. Title Slide ──
    title_layout = _find_layout("title")
    title_slide = prs.slides.add_slide(title_layout)

    if title_slide.shapes.title:
        title_slide.shapes.title.text = title_text

    # Add subtitle
    for shape in title_slide.placeholders:
        if shape.placeholder_format.idx == 1:
            shape.text = "AI-Enhanced Narrated Presentation"
            break
    else:
        sub = title_slide.shapes.add_textbox(
            Inches(1.5), Inches(4.0),
            slide_width - Inches(3.0), Inches(1.0),
        )
        tf = sub.text_frame
        tf.text = "AI-Enhanced Narrated Presentation"
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER

    # Move to position 0
    _move_slide_to(prs, len(prs.slides) - 1, 0)

    # ── 2. Agenda Slide ──
    agenda_layout = _find_layout("content")
    agenda_slide = prs.slides.add_slide(agenda_layout)

    if agenda_slide.shapes.title:
        agenda_slide.shapes.title.text = "Agenda"

    agenda_items = all_topics[:15]  # cap at 15 items
    agenda_text = "\n".join(f"\u2022 {t}" for t in agenda_items)

    for shape in agenda_slide.placeholders:
        if shape.placeholder_format.idx == 1:
            shape.text_frame.clear()
            shape.text_frame.text = agenda_text
            shape.text_frame.word_wrap = True
            break
    else:
        txBox = agenda_slide.shapes.add_textbox(
            Inches(0.8), Inches(1.8),
            slide_width - Inches(1.6), slide_height - Inches(2.5),
        )
        txBox.text_frame.text = agenda_text
        txBox.text_frame.word_wrap = True

    # Move to position 1
    _move_slide_to(prs, len(prs.slides) - 1, 1)

    # ── 3. Conclusion / Thank You Slide ──
    conclusion_layout = _find_layout("title")
    conclusion_slide = prs.slides.add_slide(conclusion_layout)

    if conclusion_slide.shapes.title:
        conclusion_slide.shapes.title.text = "Thank You"

    for shape in conclusion_slide.placeholders:
        if shape.placeholder_format.idx == 1:
            shape.text = "Questions & Discussion"
            break
    else:
        sub = conclusion_slide.shapes.add_textbox(
            Inches(1.5), Inches(4.0),
            slide_width - Inches(3.0), Inches(1.0),
        )
        tf = sub.text_frame
        tf.text = "Questions & Discussion"
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER

    # Conclusion stays at the end (already appended last)

    # ── Update slide indexes in slide_groups ──
    # Title slide = index 0, Agenda = index 1, then all others shifted by 2
    title_data = SlideData(
        index=0,
        title=title_text,
        content="AI-Enhanced Narrated Presentation",
        slide_type=SlideType.TITLE,
    )
    agenda_data = SlideData(
        index=1,
        title="Agenda",
        content=agenda_text,
        slide_type=SlideType.TOC,
    )
    conclusion_data = SlideData(
        index=len(prs.slides) - 1,
        title="Thank You",
        content="Questions & Discussion",
        slide_type=SlideType.SUMMARY,
    )

    # Shift all existing slide indexes by +2
    for group in slide_groups:
        for slide in group.slides:
            slide.index += 2

    # Insert title & agenda at start of first group
    if slide_groups:
        slide_groups[0].slides.insert(0, agenda_data)
        slide_groups[0].slides.insert(0, title_data)
        # Add conclusion to last group
        slide_groups[-1].slides.append(conclusion_data)

    return prs, slide_groups

# ── App setup ────────────────────────────────────────────────────────
app = FastAPI(title="AI Content Pipeline", version="2.0.0")

WEBAPP_DIR = Path(__file__).parent
TEMPLATES_DIR = WEBAPP_DIR / "templates"
STATIC_DIR = WEBAPP_DIR / "static"

templates = Jinja2Templates(directory=str(TEMPLATES_DIR))
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

# In-memory session store (production would use Redis/DB)
sessions: dict[str, dict] = {}


# ── Pydantic models ─────────────────────────────────────────────────

class ModuleSplitChoice(BaseModel):
    session_id: str
    max_per_group: int = 20
    min_per_group: int = 15


class NotesUpdate(BaseModel):
    session_id: str
    slide_index: int
    notes: str


class RegenerateNotes(BaseModel):
    session_id: str
    slide_index: int


class VoiceSettings(BaseModel):
    session_id: str
    voice_id: str = "en-US-GuyNeural"
    target_duration_min: int = 10


# ── Helpers ──────────────────────────────────────────────────────────

def _get_session(session_id: str) -> dict:
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    return sessions[session_id]


def _emit_progress(session_id: str, phase: str, status: str, message: str, progress: int = 0):
    """Store progress event for SSE streaming."""
    session = sessions.get(session_id, {})
    if "progress_events" not in session:
        session["progress_events"] = []
    session["progress_events"].append({
        "phase": phase,
        "status": status,
        "message": message,
        "progress": progress,
        "timestamp": datetime.now().isoformat(),
    })


# ── Routes: Pages ───────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    """Landing page — upload step."""
    return templates.TemplateResponse("index.html", {"request": request})


# ── Routes: Step 1 — Upload ─────────────────────────────────────────

@app.post("/api/upload")
async def upload_files(
    pptx_file: UploadFile = File(...),
    reference_file: Optional[UploadFile] = File(None),
    logo_file: Optional[UploadFile] = File(None),
):
    """Upload PPTX, optional reference material, and optional logo. Returns session with module split suggestions."""
    session_id = uuid.uuid4().hex[:12]
    run_dir = settings.outputs_dir / f"run_{session_id}"
    run_dir.mkdir(parents=True, exist_ok=True)
    uploads_dir = run_dir / "uploads"
    uploads_dir.mkdir(exist_ok=True)

    # Save PPTX
    pptx_path = uploads_dir / pptx_file.filename
    with open(pptx_path, "wb") as f:
        content = await pptx_file.read()
        f.write(content)

    # Save reference material
    ref_path = None
    if reference_file and reference_file.filename:
        ref_path = uploads_dir / reference_file.filename
        with open(ref_path, "wb") as f:
            content = await reference_file.read()
            f.write(content)

    # Save logo
    logo_path = None
    if logo_file and logo_file.filename:
        logo_path = uploads_dir / logo_file.filename
        with open(logo_path, "wb") as f:
            content = await logo_file.read()
            f.write(content)

    # Run ingestion to get slide data for module split suggestions
    from agents.ingestion.agent import IngestAgent
    from pptx import Presentation

    agent = IngestAgent()
    slide_groups = agent.run(pptx_path)

    total_slides = sum(len(g.slides) for g in slide_groups)

    # Generate split suggestions
    suggestions = []
    for group_size in [10, 15, 20, 25]:
        if group_size >= total_slides:
            num_modules = 1
        else:
            num_modules = max(1, total_slides // group_size)
        suggestions.append({
            "slides_per_module": group_size,
            "num_modules": num_modules,
            "label": f"{num_modules} module{'s' if num_modules > 1 else ''} ({group_size} slides each)",
        })

    # Deduplicate
    seen = set()
    unique = []
    for s in suggestions:
        key = s["num_modules"]
        if key not in seen:
            seen.add(key)
            unique.append(s)
    suggestions = unique

    # Extract slide titles for preview
    slides_preview = []
    for group in slide_groups:
        for slide in group.slides:
            slides_preview.append({
                "index": slide.index,
                "title": slide.title or f"Slide {slide.index + 1}",
                "content_preview": (slide.content or "")[:100],
                "has_notes": bool(slide.notes and slide.notes.strip()),
            })

    # Store session
    sessions[session_id] = {
        "session_id": session_id,
        "run_dir": str(run_dir),
        "pptx_path": str(pptx_path),
        "pptx_filename": pptx_file.filename,
        "ref_path": str(ref_path) if ref_path else None,
        "logo_path": str(logo_path) if logo_path else None,
        "total_slides": total_slides,
        "slide_groups": slide_groups,
        "slides_preview": slides_preview,
        "suggestions": suggestions,
        "step": "module_split",
        "progress_events": [],
        "speaker_notes": {},
        "voice_settings": {"voice_id": "en-US-GuyNeural", "target_duration_min": 10},
    }

    return JSONResponse({
        "session_id": session_id,
        "filename": pptx_file.filename,
        "total_slides": total_slides,
        "slides_preview": slides_preview,
        "suggestions": suggestions,
        "has_reference": ref_path is not None,
        "has_logo": logo_path is not None,
    })


# ── Routes: Step 2 — Module Split & Start P0 ────────────────────────

@app.post("/api/start-pipeline")
async def start_pipeline(data: ModuleSplitChoice):
    """Accept module split choice and start P0 pipeline in background."""
    session = _get_session(data.session_id)
    session["step"] = "processing"
    session["max_per_group"] = data.max_per_group
    session["min_per_group"] = data.min_per_group
    session["pipeline_status"] = "running"
    session["phases"] = {
        "ingestion": "pending",
        "design": "pending",
        "module_structure": "pending",
        "overflow": "pending",
        "gap_analysis": "pending",
        "speaker_notes": "pending",
    }

    # Run pipeline in background thread
    thread = threading.Thread(
        target=_run_p0_pipeline,
        args=(data.session_id,),
        daemon=True,
    )
    thread.start()

    return JSONResponse({"status": "started", "session_id": data.session_id})


def _run_p0_pipeline(session_id: str):
    """Run P0 pipeline phases with progress tracking."""
    session = sessions[session_id]
    pptx_path = Path(session["pptx_path"])
    run_dir = Path(session["run_dir"])
    ref_path = Path(session["ref_path"]) if session.get("ref_path") else None

    try:
        from pptx import Presentation
        from agents.ingestion.agent import IngestAgent
        from agents.design.agent import DesignAgent
        from agents.structure.agent import ModuleStructureAgent
        from agents.overflow.agent import OverflowAgent
        from agents.gap.agent import GapAgent
        from agents.speaker.agent import SpeakerNotesAgent

        # Phase 1: Ingestion
        session["phases"]["ingestion"] = "running"
        _emit_progress(session_id, "ingestion", "running", "Parsing PPTX file...", 5)

        ingest = IngestAgent()
        ingest.max_per_group = session.get("max_per_group", 20)
        ingest.min_per_group = session.get("min_per_group", 15)
        slide_groups = ingest.run(pptx_path)
        session["slide_groups"] = slide_groups

        session["phases"]["ingestion"] = "complete"
        total = sum(len(g.slides) for g in slide_groups)
        _emit_progress(session_id, "ingestion", "complete",
                       f"Extracted {total} slides in {len(slide_groups)} module(s)", 15)

        # Phase 2: Module Structure (BEFORE design so new slides get themed too)
        session["phases"]["module_structure"] = "running"
        _emit_progress(session_id, "module_structure", "running", "Adding title, agenda & conclusion slides...", 20)

        prs = Presentation(str(pptx_path))
        structure = ModuleStructureAgent()
        prs, slide_groups, actions = structure.run(prs, slide_groups)

        # Also add a global Title slide at position 0 and Agenda slide at position 1
        prs, slide_groups = _add_global_title_and_agenda(prs, slide_groups, session.get("pptx_filename", "Presentation"))

        session["slide_groups"] = slide_groups

        session["phases"]["module_structure"] = "complete"
        _emit_progress(session_id, "module_structure", "complete",
                       f"Structure verified ({len(actions)} adjustments + title/agenda added)", 30)

        # Phase 3: Design (applies theme to ALL slides including new structural ones)
        session["phases"]["design"] = "running"
        _emit_progress(session_id, "design", "running", "Applying Geometry/Pastel UX theme...", 35)

        logo_path = session.get("logo_path")
        design = DesignAgent(icon_path=logo_path)
        prs = design.run(prs, slide_groups)

        session["phases"]["design"] = "complete"
        _emit_progress(session_id, "design", "complete",
                       "Theme applied to all slides" + (" with logo" if logo_path else ""), 45)
        # Phase 4: Overflow
        session["phases"]["overflow"] = "running"
        _emit_progress(session_id, "overflow", "running", "Detecting & fixing content overflow...", 50)

        overflow = OverflowAgent()
        prs, overflow_fixes = overflow.run(prs)
        session["overflow_fixes"] = overflow_fixes

        session["phases"]["overflow"] = "complete"
        _emit_progress(session_id, "overflow", "complete",
                       f"Fixed {len(overflow_fixes)} overflow issues", 60)

        # Phase 5: Gap Analysis
        if ref_path and ref_path.exists():
            session["phases"]["gap_analysis"] = "running"
            _emit_progress(session_id, "gap_analysis", "running", "Running RAG gap analysis...", 65)

            gap = GapAgent()
            gap_report = gap.run(slide_groups, ref_path)
            session["gap_report"] = gap_report

            session["phases"]["gap_analysis"] = "complete"
            _emit_progress(session_id, "gap_analysis", "complete",
                           f"Coverage: {gap_report.coverage_score}%, {len(gap_report.missing_topics)} gaps", 75)
        else:
            session["phases"]["gap_analysis"] = "skipped"
            _emit_progress(session_id, "gap_analysis", "skipped", "No reference material — skipped", 75)

        # Phase 6: Speaker Notes
        session["phases"]["speaker_notes"] = "running"
        _emit_progress(session_id, "speaker_notes", "running", "Generating speaker notes via AI...", 80)

        if settings.groq_api_key:
            speaker = SpeakerNotesAgent()
            slide_groups = speaker.run(slide_groups)
            session["slide_groups"] = slide_groups

            # Inject notes into PPTX
            slide_notes_map = {}
            for group in slide_groups:
                for slide_data in group.slides:
                    if slide_data.index >= 0 and slide_data.notes:
                        slide_notes_map[slide_data.index] = slide_data.notes

            for idx, slide in enumerate(prs.slides):
                if idx in slide_notes_map:
                    notes_slide = slide.notes_slide
                    notes_slide.notes_text_frame.text = slide_notes_map[idx]

        session["phases"]["speaker_notes"] = "complete"
        _emit_progress(session_id, "speaker_notes", "complete", "Speaker notes generated for all slides", 95)

        # Save P0 PPTX
        p0_path = run_dir / "themed_presentation.pptx"
        prs.save(str(p0_path))
        session["p0_pptx_path"] = str(p0_path)
        session["prs_saved"] = True

        # Build notes data for review
        notes_data = []
        for group in slide_groups:
            for slide in group.slides:
                notes_data.append({
                    "index": slide.index,
                    "title": slide.title or f"Slide {slide.index + 1}",
                    "content_preview": (slide.content or "")[:200],
                    "notes": slide.notes or "",
                })
        session["notes_data"] = notes_data

        session["pipeline_status"] = "p0_complete"
        session["step"] = "review_notes"
        _emit_progress(session_id, "complete", "complete", "P0 pipeline complete — review speaker notes", 100)

    except Exception as e:
        session["pipeline_status"] = "failed"
        import traceback
        tb = traceback.format_exc()
        print(f"\n{'='*60}\n[P0 PIPELINE ERROR]\n{tb}{'='*60}\n")
        session["error"] = tb
        _emit_progress(session_id, "error", "error", f"Pipeline failed: {str(e)}", -1)


# ── Routes: Progress SSE ────────────────────────────────────────────

@app.get("/api/progress/{session_id}")
async def progress_stream(session_id: str):
    """Server-Sent Events stream for pipeline progress."""
    async def event_generator():
        last_index = 0
        while True:
            session = sessions.get(session_id)
            if not session:
                yield f"data: {json.dumps({'phase': 'error', 'status': 'error', 'message': 'Session not found'})}\n\n"
                break

            events = session.get("progress_events", [])
            while last_index < len(events):
                event = events[last_index]
                yield f"data: {json.dumps(event)}\n\n"
                last_index += 1

                if event.get("status") in ("complete", "error") and event.get("phase") in ("complete", "error"):
                    return

            if session.get("pipeline_status") in ("p0_complete", "failed", "p1_complete"):
                # Send final status
                if last_index == 0 or (events and events[-1].get("phase") not in ("complete", "error")):
                    yield f"data: {json.dumps({'phase': 'complete', 'status': session['pipeline_status'], 'message': 'Done', 'progress': 100})}\n\n"
                return

            await asyncio.sleep(0.5)

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "Connection": "keep-alive"},
    )


# ── Routes: Step 3 — Review Speaker Notes ───────────────────────────

@app.get("/api/notes/{session_id}")
async def get_notes(session_id: str):
    """Get all speaker notes for review."""
    session = _get_session(session_id)
    return JSONResponse({
        "session_id": session_id,
        "notes": session.get("notes_data", []),
        "step": session.get("step"),
    })


@app.post("/api/notes/update")
async def update_note(data: NotesUpdate):
    """Manually update a slide's speaker notes."""
    session = _get_session(data.session_id)

    # Update in notes_data
    for note in session.get("notes_data", []):
        if note["index"] == data.slide_index:
            note["notes"] = data.notes
            break

    # Update in slide_groups
    for group in session.get("slide_groups", []):
        for slide in group.slides:
            if slide.index == data.slide_index:
                slide.notes = data.notes
                break

    return JSONResponse({"status": "updated", "slide_index": data.slide_index})


@app.post("/api/notes/regenerate")
async def regenerate_note(data: RegenerateNotes):
    """Regenerate speaker notes for a specific slide using AI."""
    session = _get_session(data.session_id)

    # Find the slide
    target_slide = None
    for group in session.get("slide_groups", []):
        for slide in group.slides:
            if slide.index == data.slide_index:
                target_slide = slide
                break

    if not target_slide:
        raise HTTPException(status_code=404, detail="Slide not found")

    # Re-generate using Groq
    if settings.groq_api_key:
        from groq import Groq
        client = Groq(api_key=settings.groq_api_key)

        prompt = f"""You are an expert presenter. Write speaker notes for this slide:

Title: {target_slide.title}
Content: {target_slide.content}

Requirements:
- 3-5 sentences in natural spoken language
- Include a timing hint (e.g. '~2 min')
- Add 1 transition cue to next slide
- Professional, engaging tone"""

        response = client.chat.completions.create(
            model=settings.groq_model,
            messages=[
                {"role": "system", "content": "You are an expert presenter creating speaker notes."},
                {"role": "user", "content": prompt},
            ],
            temperature=0.7,
            max_tokens=500,
        )

        new_notes = response.choices[0].message.content.strip()
        target_slide.notes = new_notes

        # Update notes_data
        for note in session.get("notes_data", []):
            if note["index"] == data.slide_index:
                note["notes"] = new_notes
                break

        return JSONResponse({
            "status": "regenerated",
            "slide_index": data.slide_index,
            "notes": new_notes,
        })

    raise HTTPException(status_code=500, detail="No LLM API key configured")


@app.post("/api/notes/approve")
async def approve_notes(request: Request):
    """Approve all speaker notes and move to voice settings step."""
    body = await request.json()
    session_id = body.get("session_id")
    session = _get_session(session_id)
    session["step"] = "voice_settings"
    session["notes_approved"] = True

    # ── Sync notes_data → slide_groups (defensive) ──
    notes_data = session.get("notes_data", [])
    notes_map = {n["index"]: n["notes"] for n in notes_data if n.get("notes")}
    synced = 0
    for group in session.get("slide_groups", []):
        for slide in group.slides:
            if slide.index in notes_map:
                slide.notes = notes_map[slide.index]
                synced += 1
    print(f"[approve] Synced {synced} notes from notes_data → slide_groups")

    # Write approved notes back into the PPTX
    from pptx import Presentation as Prs
    p0_path = session.get("p0_pptx_path")
    if p0_path and Path(p0_path).exists():
        prs = Prs(p0_path)
        for note in notes_data:
            idx = note["index"]
            if idx < len(prs.slides) and note["notes"]:
                notes_slide = prs.slides[idx].notes_slide
                notes_slide.notes_text_frame.text = note["notes"]
        prs.save(p0_path)

    return JSONResponse({"status": "approved", "step": "voice_settings"})


# ── Routes: Step 4 — Voice Settings & Generate ──────────────────────

@app.get("/api/voices")
async def list_voices():
    """List available TTS voices."""
    voices = [
        {"id": "en-US-GuyNeural", "name": "Guy", "gender": "Male", "accent": "US"},
        {"id": "en-US-JennyNeural", "name": "Jenny", "gender": "Female", "accent": "US"},
        {"id": "en-US-AriaNeural", "name": "Aria", "gender": "Female", "accent": "US"},
        {"id": "en-US-AndrewNeural", "name": "Andrew", "gender": "Male", "accent": "US"},
        {"id": "en-US-EmmaNeural", "name": "Emma", "gender": "Female", "accent": "US"},
        {"id": "en-US-BrianNeural", "name": "Brian", "gender": "Male", "accent": "US"},
        {"id": "en-US-ChristopherNeural", "name": "Christopher", "gender": "Male", "accent": "US"},
        {"id": "en-US-EricNeural", "name": "Eric", "gender": "Male", "accent": "US"},
        {"id": "en-US-MichelleNeural", "name": "Michelle", "gender": "Female", "accent": "US"},
        {"id": "en-US-RogerNeural", "name": "Roger", "gender": "Male", "accent": "US"},
        {"id": "en-US-AvaNeural", "name": "Ava", "gender": "Female", "accent": "US"},
        {"id": "en-GB-RyanNeural", "name": "Ryan", "gender": "Male", "accent": "British"},
        {"id": "en-GB-SoniaNeural", "name": "Sonia", "gender": "Female", "accent": "British"},
        {"id": "en-IN-PrabhatNeural", "name": "Prabhat", "gender": "Male", "accent": "Indian"},
        {"id": "en-IN-NeerjaNeural", "name": "Neerja", "gender": "Female", "accent": "Indian"},
    ]
    return JSONResponse({"voices": voices})


@app.get("/api/voice-preview/{voice_id}")
async def voice_preview(voice_id: str):
    """Generate a short voice sample and return as audio."""
    import tempfile
    import edge_tts

    sample_text = "Hello! This is a preview of how I sound as your presentation narrator. I hope you like my voice!"

    with tempfile.NamedTemporaryFile(suffix=".mp3", delete=False) as tmp:
        tmp_path = tmp.name

    try:
        communicate = edge_tts.Communicate(sample_text, voice_id)
        await communicate.save(tmp_path)
        return FileResponse(
            tmp_path,
            media_type="audio/mpeg",
            filename=f"preview_{voice_id}.mp3",
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Voice preview failed: {str(e)}")


@app.post("/api/generate")
async def start_generation(data: VoiceSettings):
    """Start P1 generation (voice-over + video) in background."""
    session = _get_session(data.session_id)
    session["voice_settings"] = {
        "voice_id": data.voice_id,
        "target_duration_min": data.target_duration_min,
    }
    session["step"] = "generating"
    session["pipeline_status"] = "generating"
    session["progress_events"] = []  # reset progress

    session["p1_phases"] = {
        "pronunciation": "pending",
        "voice_over": "pending",
        "transcript_qa": "pending",
        "video": "pending",
        "review": "pending",
    }

    thread = threading.Thread(
        target=_run_p1_pipeline,
        args=(data.session_id,),
        daemon=True,
    )
    thread.start()

    return JSONResponse({"status": "generating", "session_id": data.session_id})


def _run_p1_pipeline(session_id: str):
    """Run P1 pipeline: pronunciation, voice-over, transcript QA, video."""
    session = sessions[session_id]
    run_dir = Path(session["run_dir"])
    p0_path = session.get("p0_pptx_path", "")
    slide_groups = session.get("slide_groups", [])
    voice_settings = session.get("voice_settings", {})

    # ── CRITICAL: Re-sync notes from approved notes_data into slide objects ──
    # This guarantees VoiceAgent sees notes even if in-memory references drifted.
    notes_data = session.get("notes_data", [])
    notes_map = {n["index"]: n["notes"] for n in notes_data if n.get("notes")}
    synced = 0
    for group in slide_groups:
        for slide in group.slides:
            if slide.index in notes_map:
                slide.notes = notes_map[slide.index]
                synced += 1

    total_slides = sum(len(g.slides) for g in slide_groups)
    notes_count = sum(1 for g in slide_groups for s in g.slides if s.notes and s.notes.strip())
    print(f"[P1] Note sync: {synced} synced from notes_data, {notes_count}/{total_slides} slides have notes")

    try:
        from agents.pronunciation.agent import PronunciationAgent
        from agents.voice.agent import VoiceAgent
        from agents.transcript_qa.agent import TranscriptQAAgent
        from agents.video.agent import VideoAgent
        from agents.review.agent import ReviewFlagAgent

        # Phase 1: Pronunciation
        session["p1_phases"]["pronunciation"] = "running"
        _emit_progress(session_id, "pronunciation", "running", "Scanning for pronunciation challenges...", 10)

        pron_agent = PronunciationAgent()
        pron_report = pron_agent.run(slide_groups)

        session["p1_phases"]["pronunciation"] = "complete"
        session["pronunciation_report"] = pron_report
        _emit_progress(session_id, "pronunciation", "complete",
                       f"Flagged {pron_report.total_flagged} terms", 20)

        # Phase 2: Voice-Over with selected voice
        session["p1_phases"]["voice_over"] = "running"
        _emit_progress(session_id, "voice_over", "running",
                       f"Generating narration with {voice_settings.get('voice_id', 'default')}...", 25)

        # Patch the voice agent to use selected voice
        voice_agent = VoiceAgent(output_dir=run_dir / "audio")
        voice_agent.EDGE_TTS_VOICE = voice_settings.get("voice_id", "en-US-GuyNeural")
        voice_report = voice_agent.run(slide_groups)

        session["p1_phases"]["voice_over"] = "complete"
        session["voice_report"] = voice_report
        _emit_progress(session_id, "voice_over", "complete",
                       f"Generated {len(voice_report.audio_files)} audio files", 50)

        # Phase 3: Transcript QA
        session["p1_phases"]["transcript_qa"] = "running"
        _emit_progress(session_id, "transcript_qa", "running", "Running transcript QA...", 55)

        qa_agent = TranscriptQAAgent()
        qa_report = qa_agent.run(slide_groups, voice_report, run_dir / "audio")

        session["p1_phases"]["transcript_qa"] = "complete"
        session["transcript_qa_report"] = qa_report
        _emit_progress(session_id, "transcript_qa", "complete",
                       f"Checked {qa_report.total_slides_checked} slides, "
                       f"avg alignment: {qa_report.avg_alignment_score:.1%}", 70)

        # Phase 4: Video Generation
        session["p1_phases"]["video"] = "running"
        _emit_progress(session_id, "video", "running", "Compositing narrated video...", 75)

        video_agent = VideoAgent(output_dir=run_dir / "video")
        audio_dir = run_dir / "audio"
        video_result = video_agent.run(
            pptx_path=p0_path,
            audio_dir=str(audio_dir) if audio_dir.exists() else None,
            voice_report=voice_report,
        )

        session["video_result"] = video_result

        video_path = video_result.get("video_path")
        if video_path and Path(video_path).exists():
            size_mb = round(Path(video_path).stat().st_size / (1024 * 1024), 1)
            session["video_path"] = video_path
            session["p1_phases"]["video"] = "complete"
            _emit_progress(session_id, "video", "complete",
                           f"Video saved ({size_mb} MB)", 90)
        else:
            err_msg = video_result.get("error", "Unknown error")
            session["video_path"] = None
            session["p1_phases"]["video"] = "complete"
            _emit_progress(session_id, "video", "complete",
                           f"Video generation issue: {err_msg} — PPTX still available for download", 90)

        # Phase 5: Review Report
        session["p1_phases"]["review"] = "running"
        _emit_progress(session_id, "review", "running", "Generating review report...", 92)

        review_agent = ReviewFlagAgent()
        review_report = review_agent.run(
            gap_report=session.get("gap_report"),
            voice_report=voice_report,
            pronunciation_report=pron_report,
            transcript_qa_report=qa_report,
            overflow_fixes=session.get("overflow_fixes", []),
        )
        review_agent.save_report(review_report, run_dir)

        session["p1_phases"]["review"] = "complete"
        session["review_report"] = review_report

        session["pipeline_status"] = "p1_complete"
        session["step"] = "download"

        if session.get("video_path"):
            _emit_progress(session_id, "complete", "complete", "Pipeline complete — video ready for download!", 100)
        else:
            _emit_progress(session_id, "complete", "complete", "Pipeline complete — themed PPTX ready for download (video unavailable)", 100)

    except Exception as e:
        session["pipeline_status"] = "failed"
        import traceback
        session["error"] = traceback.format_exc()
        _emit_progress(session_id, "error", "error", f"Generation failed: {str(e)}", -1)


# ── Routes: Step 5 — Download ───────────────────────────────────────

@app.get("/api/status/{session_id}")
async def get_status(session_id: str):
    """Get current session status and available data."""
    session = _get_session(session_id)

    result = {
        "session_id": session_id,
        "step": session.get("step"),
        "pipeline_status": session.get("pipeline_status"),
        "filename": session.get("pptx_filename"),
        "total_slides": session.get("total_slides"),
        "phases": session.get("phases", {}),
        "p1_phases": session.get("p1_phases", {}),
    }

    if session.get("video_path"):
        vpath = Path(session["video_path"])
        if vpath.exists():
            result["video_ready"] = True
            result["video_size_mb"] = round(vpath.stat().st_size / (1024 * 1024), 1)

    if session.get("review_report"):
        rr = session["review_report"]
        result["review_summary"] = {
            "total_flags": rr.total_flags,
            "critical": rr.critical_count,
            "warning": rr.warning_count,
            "info": rr.info_count,
        }

    return JSONResponse(result)


@app.get("/api/download/{session_id}/video")
async def download_video(session_id: str):
    """Download the generated video."""
    session = _get_session(session_id)
    video_path = session.get("video_path")

    if not video_path or not Path(video_path).exists():
        raise HTTPException(status_code=404, detail="Video not ready yet")

    return FileResponse(
        video_path,
        media_type="video/mp4",
        filename=f"{Path(session.get('pptx_filename', 'presentation')).stem}_narrated.mp4",
    )


@app.get("/api/download/{session_id}/pptx")
async def download_pptx(session_id: str):
    """Download the themed PPTX."""
    session = _get_session(session_id)
    pptx_path = session.get("p0_pptx_path")

    if not pptx_path or not Path(pptx_path).exists():
        raise HTTPException(status_code=404, detail="PPTX not ready")

    return FileResponse(
        pptx_path,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        filename=f"{Path(session.get('pptx_filename', 'presentation')).stem}_themed.pptx",
    )


# ── Main entry point ────────────────────────────────────────────────

def main():
    import uvicorn
    uvicorn.run(
        "services.webapp.app:app",
        host="0.0.0.0",
        port=8080,
        reload=True,
    )


if __name__ == "__main__":
    main()
