# ⚡ AI Content Pipeline — PPT Automation System

Industrial-grade, agentic pipeline for PowerPoint content creation, design transformation, gap analysis, speaker notes & voice-over — built on free-tier infrastructure.

## Architecture

```
INPUT → ORCHESTRATION → AGENT LAYER → SERVICES → OUTPUT
  │          │               │             │          │
  ├─ PPTX    ├─ Pipeline     ├─ Ingest     ├─ Claude  ├─ Themed PPTX
  ├─ Book    ├─ Checkpoint   ├─ Design     ├─ Chroma  ├─ Speaker Notes
  ├─ Icon    ├─ Error Bus    ├─ Gap        ├─ pptx    ├─ Gap Report
  └─ Config  └─ P0→P1 Gate  ├─ Speaker    ├─ Whisper ├─ Voiceover Audio
                              ├─ Media     ├─ 11Labs  └─ Review Dashboard
                              └─ Voice     └─ Redis
```

## 6 Specialized Agents

| Agent | Priority | What it does |
|-------|----------|-------------|
| **IngestAgent** | P0 | Parse PPTX, cluster slides into groups of 15–20, generate ToC + Summary |
| **DesignAgent** | P0 | Apply Geometry/Pastel UX theme, inject brand icon, normalize styling |
| **GapAgent** | P0 | RAG-based semantic diff between slides and book draft |
| **SpeakerNotesAgent** | P0 | Generate speaker notes via Claude API with timing + transitions |
| **MediaAgent** | P1 | Detect broken images, restore from uploads or generate via AI |
| **VoiceAgent** | P1 | TTS from speaker notes (ElevenLabs), QA via Whisper transcription |

## Quick Start

### 1. Setup

```bash
cd ppt-pipeline

# Create virtual environment
python -m venv .venv
.venv\Scripts\activate       # Windows
# source .venv/bin/activate  # macOS/Linux

# Install dependencies
pip install -r requirements.txt

# Copy and configure environment
copy .env.example .env
# Edit .env with your API keys
```

### 2. Run the Pipeline

```bash
# P0 only (ingest → design → gap analysis → speaker notes)
python -m pipeline.orchestrator --pptx input.pptx --icon brand.png --book draft.pdf

# Full pipeline including P1 (media recovery, voice-over)
python -m pipeline.orchestrator --pptx input.pptx --icon brand.png --book draft.pdf --p1

# Minimal run (no book, no icon)
python -m pipeline.orchestrator --pptx input.pptx
```

### 3. Review Dashboard

```bash
uvicorn services.dashboard.app:app --reload --port 8000
# Open http://localhost:8000
```

### 4. Run Tests

```bash
pytest tests/ -v
```

## Project Structure

```
ppt-pipeline/
├── agents/
│   ├── ingestion/        # Parse PPTX, cluster, generate ToC/Summary
│   │   ├── agent.py
│   │   └── models.py     # Shared data models for entire pipeline
│   ├── design/           # Theme application + icon injection
│   │   └── agent.py
│   ├── gap/              # RAG content gap analysis
│   │   └── agent.py
│   ├── speaker/          # Claude-powered speaker notes
│   │   └── agent.py
│   ├── media/            # Broken image recovery + AI generation
│   │   └── agent.py
│   └── voice/            # TTS + Whisper transcription QA
│       └── agent.py
├── pipeline/
│   ├── orchestrator.py   # Main pipeline + CLI entry point
│   └── __main__.py
├── services/
│   └── dashboard/        # FastAPI review UI
│       ├── app.py
│       └── templates/
├── config/
│   └── settings.py       # Central configuration
├── utils/
│   └── logger.py         # Rich logging
├── tests/
├── uploads/              # Input files
├── outputs/              # Pipeline outputs
├── .env.example
├── requirements.txt
└── README.md
```

## Tech Stack (100% Free Tier)

| Layer | Tool | License |
|-------|------|---------|
| LLM Core | Claude API (Sonnet/Opus) | Free trial credits |
| PPT I/O | python-pptx | MIT |
| Vector Store | ChromaDB | Apache 2.0 |
| Document RAG | LlamaIndex | MIT |
| Image AI | HuggingFace SDXL | Free tier |
| Voice TTS | ElevenLabs | Free tier (10k chars) |
| Speech-to-Text | Whisper (local) | MIT |
| Web UI | FastAPI + Jinja2 | Apache |
| Queue | Redis | BSD |

## Pipeline Execution Flow

```
P0 (fail-fast):
  1. IngestAgent  → parse + cluster slides
  2. DesignAgent  → apply theme + icon
  3. GapAgent     → RAG gap analysis vs book
  4. SpeakerNotes → inject AI-generated notes
  5. Save outputs → human review gate

P1 (after approval):
  6. MediaAgent   → recover broken images
  7. VoiceAgent   → generate audio + QA
  8. Save final   → complete
```

## Target: 15 Mar 2026
