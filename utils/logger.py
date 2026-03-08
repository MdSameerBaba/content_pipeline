"""Centralized logging utility using Rich for pretty console output."""

from __future__ import annotations

import logging
import sys
from datetime import datetime

from rich.console import Console
from rich.logging import RichHandler

console = Console()

_LOG_FORMAT = "%(message)s"


def get_logger(name: str, level: int = logging.INFO) -> logging.Logger:
    """Get a configured logger with Rich formatting."""
    logger = logging.getLogger(name)

    if not logger.handlers:
        handler = RichHandler(
            console=console,
            show_time=True,
            show_path=False,
            markup=True,
            rich_tracebacks=True,
        )
        handler.setFormatter(logging.Formatter(_LOG_FORMAT))
        logger.addHandler(handler)
        logger.setLevel(level)

    return logger


def log_step(agent_name: str, message: str) -> None:
    """Log a pipeline step with timestamp."""
    ts = datetime.now().strftime("%H:%M:%S")
    console.print(f"[dim]{ts}[/dim] [bold cyan][{agent_name}][/bold cyan] {message}")


def log_success(agent_name: str, message: str) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    console.print(f"[dim]{ts}[/dim] [bold green]✓ [{agent_name}][/bold green] {message}")


def log_error(agent_name: str, message: str) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    console.print(f"[dim]{ts}[/dim] [bold red]✗ [{agent_name}][/bold red] {message}")


def log_warning(agent_name: str, message: str) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    console.print(f"[dim]{ts}[/dim] [bold yellow]⚠ [{agent_name}][/bold yellow] {message}")
