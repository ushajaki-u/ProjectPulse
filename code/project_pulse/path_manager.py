"""Centralized path management for Project Pulse."""

import os
from pathlib import Path

_WORKSPACE = os.environ.get("PROJECT_WORKSPACE_DIR")
ROOT = Path(_WORKSPACE).resolve() if _WORKSPACE else Path(__file__).resolve().parent


def resolve(value):
    path = Path(value)
    return path if path.is_absolute() else ROOT / path


def ensure():
    for folder in (
        ROOT / "output" / "data",
        ROOT / "output" / "reports",
        ROOT / "output" / "logs",
    ):
        folder.mkdir(parents=True, exist_ok=True)