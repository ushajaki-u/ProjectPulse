"""Centralized path management for Project Pulse ."""

from pathlib import Path

ROOT = Path(__file__).resolve().parent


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
