"""
Review Dashboard — FastAPI + Jinja2 web interface for reviewing
pipeline outputs, approving/rejecting slide groups, and downloading files.
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

from config.settings import settings

app = FastAPI(title="AI Content Pipeline — Review Dashboard", version="1.0.0")

TEMPLATES_DIR = Path(__file__).parent / "templates"
templates = Jinja2Templates(directory=str(TEMPLATES_DIR))


# ------------------------------------------------------------------
# Pydantic models
# ------------------------------------------------------------------

class RejectPayload(BaseModel):
    notes: str = ""


# ------------------------------------------------------------------
# Helpers
# ------------------------------------------------------------------

def _get_outputs_dir() -> Path:
    return settings.outputs_dir


def _list_runs() -> list[dict]:
    """List all pipeline runs from the outputs directory."""
    runs = []
    outputs = _get_outputs_dir()
    if not outputs.exists():
        return runs

    for run_dir in sorted(outputs.iterdir(), reverse=True):
        if not run_dir.is_dir():
            continue

        state_file = run_dir / "pipeline_state.json"
        state = {}
        if state_file.exists():
            state = json.loads(state_file.read_text(encoding="utf-8"))

        # Read run state for approval info
        run_state_file = run_dir / "run_state.json"
        run_state = {}
        if run_state_file.exists():
            run_state = json.loads(run_state_file.read_text(encoding="utf-8"))

        # Count files
        pptx_files = list(run_dir.glob("*.pptx"))
        json_files = list(run_dir.glob("*.json"))

        runs.append({
            "run_id": run_dir.name,
            "path": str(run_dir),
            "timestamp": state.get("final", {}).get("timestamp", run_dir.name[:15]),
            "status": state.get("final", {}).get("data", {}).get("status", "unknown"),
            "pptx_count": len(pptx_files),
            "has_gap_report": (run_dir / "gap_report.json").exists(),
            "approvals": run_state,
        })

    return runs


def _get_run_detail(run_id: str) -> dict:
    """Get detailed info about a pipeline run."""
    run_dir = _get_outputs_dir() / run_id
    if not run_dir.exists():
        raise HTTPException(status_code=404, detail=f"Run not found: {run_id}")

    # Pipeline state
    state = {}
    state_file = run_dir / "pipeline_state.json"
    if state_file.exists():
        state = json.loads(state_file.read_text(encoding="utf-8"))

    # Slide groups
    groups = []
    groups_file = run_dir / "slide_groups.json"
    if groups_file.exists():
        groups = json.loads(groups_file.read_text(encoding="utf-8"))

    # Gap report
    gap_report = None
    gap_file = run_dir / "gap_report.json"
    if gap_file.exists():
        gap_report = json.loads(gap_file.read_text(encoding="utf-8"))

    # Run state (approvals)
    run_state = {}
    run_state_file = run_dir / "run_state.json"
    if run_state_file.exists():
        run_state = json.loads(run_state_file.read_text(encoding="utf-8"))

    # Files
    files = [
        {"name": f.name, "size_kb": round(f.stat().st_size / 1024, 1), "type": f.suffix}
        for f in sorted(run_dir.iterdir())
        if f.is_file() and f.suffix in (".pptx", ".json", ".mp3")
    ]

    return {
        "run_id": run_id,
        "state": state,
        "groups": groups,
        "gap_report": gap_report,
        "run_state": run_state,
        "files": files,
    }


def _update_run_state(run_id: str, group_id: str, status: str, notes: str = "") -> None:
    """Update the approval state for a group."""
    run_dir = _get_outputs_dir() / run_id
    run_state_file = run_dir / "run_state.json"

    run_state = {}
    if run_state_file.exists():
        run_state = json.loads(run_state_file.read_text(encoding="utf-8"))

    run_state[group_id] = {
        "status": status,
        "notes": notes,
        "timestamp": datetime.now().isoformat(),
    }

    run_state_file.write_text(
        json.dumps(run_state, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


# ------------------------------------------------------------------
# Routes
# ------------------------------------------------------------------

@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    """Show list of pipeline runs."""
    runs = _list_runs()
    return templates.TemplateResponse("index.html", {"request": request, "runs": runs})


@app.get("/run/{run_id}", response_class=HTMLResponse)
async def run_detail(request: Request, run_id: str):
    """Show detail view for a pipeline run."""
    detail = _get_run_detail(run_id)
    return templates.TemplateResponse("run_detail.html", {"request": request, **detail})


@app.post("/approve/{run_id}/{group_id}")
async def approve_group(run_id: str, group_id: str):
    """Mark a slide group as approved."""
    _update_run_state(run_id, group_id, "approved")
    return RedirectResponse(url=f"/run/{run_id}", status_code=303)


@app.post("/reject/{run_id}/{group_id}")
async def reject_group(run_id: str, group_id: str, payload: RejectPayload = None):
    """Mark a slide group as rejected with optional notes."""
    notes = payload.notes if payload else ""
    _update_run_state(run_id, group_id, "rejected", notes=notes)
    return RedirectResponse(url=f"/run/{run_id}", status_code=303)


@app.get("/download/{run_id}/{filename}")
async def download_file(run_id: str, filename: str):
    """Download a file from a pipeline run."""
    file_path = _get_outputs_dir() / run_id / filename
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(
        str(file_path),
        media_type="application/octet-stream",
        filename=filename,
    )


@app.get("/api/runs")
async def api_list_runs():
    """API endpoint: list all runs."""
    return _list_runs()


@app.get("/api/run/{run_id}")
async def api_run_detail(run_id: str):
    """API endpoint: run detail."""
    return _get_run_detail(run_id)
