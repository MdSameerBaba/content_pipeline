"""Application configuration loaded from environment variables."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent.parent


@dataclass
class Settings:
    """Central configuration for the AI Content Pipeline."""

    # --- API Keys ---
    anthropic_api_key: str = os.getenv("ANTHROPIC_API_KEY", "")
    gemini_api_key: str = os.getenv("GEMINI_API_KEY", "")
    groq_api_key: str = os.getenv("GROQ_API_KEY", "")
    elevenlabs_api_key: str = os.getenv("ELEVENLABS_API_KEY", "")
    hf_token: str = os.getenv("HF_TOKEN", "")

    # --- Model config ---
    claude_model: str = os.getenv("CLAUDE_MODEL", "claude-opus-4-6")
    gemini_model: str = os.getenv("GEMINI_MODEL", "gemini-2.0-flash")
    groq_model: str = os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile")

    # --- Paths ---
    uploads_dir: Path = Path(os.getenv("UPLOADS_DIR", str(BASE_DIR / "uploads")))
    outputs_dir: Path = Path(os.getenv("OUTPUTS_DIR", str(BASE_DIR / "outputs")))
    chroma_path: Path = Path(os.getenv("CHROMA_PATH", str(BASE_DIR / "chroma_db")))

    # --- Redis ---
    redis_url: str = os.getenv("REDIS_URL", "redis://localhost:6379")

    # --- Pipeline config ---
    max_slides_per_group: int = int(os.getenv("MAX_SLIDES_PER_GROUP", "20"))
    min_slides_per_group: int = int(os.getenv("MIN_SLIDES_PER_GROUP", "15"))
    max_concurrent_api_calls: int = int(os.getenv("MAX_CONCURRENT_API_CALLS", "10"))

    # --- Design theme ---
    theme_bg_color: str = os.getenv("THEME_BG_COLOR", "#F8F4FF")
    theme_title_color: str = os.getenv("THEME_TITLE_COLOR", "#2D2B55")
    theme_body_color: str = os.getenv("THEME_BODY_COLOR", "#444444")
    theme_accent_color: str = os.getenv("THEME_ACCENT_COLOR", "#7C6AF7")

    # --- Voice config ---
    elevenlabs_voice_id: str = os.getenv("ELEVENLABS_VOICE_ID", "21m00Tcm4TlvDq8ikWAM")  # default Rachel
    whisper_model_size: str = os.getenv("WHISPER_MODEL_SIZE", "base")
    voice_divergence_threshold: float = float(os.getenv("VOICE_DIVERGENCE_THRESHOLD", "0.20"))

    # --- HuggingFace Inference ---
    hf_image_model: str = os.getenv(
        "HF_IMAGE_MODEL",
        "stabilityai/stable-diffusion-xl-base-1.0",
    )

    def ensure_dirs(self) -> None:
        """Create required directories if they don't exist."""
        self.uploads_dir.mkdir(parents=True, exist_ok=True)
        self.outputs_dir.mkdir(parents=True, exist_ok=True)
        self.chroma_path.mkdir(parents=True, exist_ok=True)


# Singleton
settings = Settings()
