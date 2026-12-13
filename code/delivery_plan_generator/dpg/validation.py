"""Reusable value and domain validation helpers."""
from __future__ import annotations

import re
from datetime import date
from typing import Any

from .models import Project, TimelineItem

VALID_DIVISIONS = {"daily", "weekly", "monthly", "quarterly"}
VALID_SHAPES = {"star", "diamond", "circle", "triangle"}
VALID_OUTPUTS = {"swimlane", "gantt", "excel_grouped_plan"}
NAMED_COLORS = {
    "red": "C00000",
    "amber": "FFC000",
    "green": "70AD47",
    "blue": "4472C4",
    "navy": "1F4E78",
    "gray": "A5A5A5",
    "purple": "7030A0",
    "teal": "00A6A6",
    "orange": "ED7D31",
    "light_blue": "9DC3E6",
}


class ConfigError(Exception):
    """Actionable configuration error."""


class PlanValidationError(ConfigError):
    """Invalid value in the validated delivery-plan domain model."""


def parse_date(value: Any, label: str) -> date:
    """Parse a strict YYYY-MM-DD value or raise an actionable error."""
    if not isinstance(value, str):
        raise ConfigError(f"ERROR: {label} must be a date string in YYYY-MM-DD format.")

    try:
        parsed = date.fromisoformat(value)
    except ValueError:
        raise ConfigError(
            f"ERROR: {label} '{value}' is not a valid date. Use YYYY-MM-DD."
        )

    if parsed.isoformat() != value:
        raise ConfigError(
            f"ERROR: {label} '{value}' must use YYYY-MM-DD format."
        )
    return parsed


def normalize_color(value: Any, label: str) -> str:
    """Convert a supported color name or #RRGGBB value to six-digit hex."""
    if not isinstance(value, str):
        raise ConfigError(
            f"ERROR: {label} must be a named color or #RRGGBB value."
        )
    if value in NAMED_COLORS:
        return NAMED_COLORS[value]
    if re.fullmatch(r"#[0-9A-Fa-f]{6}", value):
        return value[1:].upper()

    supported = ", ".join(NAMED_COLORS)
    raise ConfigError(
        f"ERROR: {label} '{value}' is invalid. Use one of {supported} or #RRGGBB."
    )


def _require_mapping(value: Any, label: str) -> dict:
    if not isinstance(value, dict):
        raise ConfigError(f"ERROR: {label} must be a JSON object.")
    return value


def _require_text(value: Any, label: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ConfigError(f"ERROR: {label} must be a non-empty string.")
    return value.strip()


def _dependencies(value: Any, item_label: str) -> list[str]:
    if value is None:
        return []
    if not isinstance(value, list) or any(
        not isinstance(item_id, str) or not item_id.strip() for item_id in value
    ):
        raise ConfigError(
            f"ERROR: {item_label} depends_on must be a list of non-empty item IDs."
        )
    if len(value) != len(set(value)):
        raise ConfigError(
            f"ERROR: {item_label} contains duplicate dependency references."
        )
    return value[:]


def _check_bounds(
    item_id: str, item_date: date, project_start: date, project_end: date
) -> None:
    if item_date < project_start or item_date > project_end:
        raise ConfigError(
            f"ERROR: Work item '{item_id}' date {item_date} is outside Project "
            f"period {project_start} through {project_end}."
        )


def validate_dependencies(project: Project) -> None:
    """Validate globally unique IDs and an acyclic dependency graph."""
    items = project.all_items()
    items_by_id: dict[str, TimelineItem] = {}

    for item in items:
        if item.id in items_by_id:
            raise ConfigError(
                f"ERROR: Duplicate work item ID '{item.id}'. IDs must be globally unique."
            )
        items_by_id[item.id] = item

    graph: dict[str, list[str]] = {}
    for item in items:
        graph[item.id] = []
        for dependency_id in item.depends_on:
            if dependency_id == item.id:
                raise ConfigError(
                    f"ERROR: Work item '{item.id}' cannot depend on itself."
                )
            if dependency_id not in items_by_id:
                raise ConfigError(
                    f"ERROR: Work item '{item.id}' references unknown dependency ID "
                    f"'{dependency_id}'."
                )
            graph[item.id].append(dependency_id)

    visiting: set[str] = set()
    visited: set[str] = set()

    def visit(item_id: str) -> None:
        if item_id in visiting:
            raise ConfigError(
                f"ERROR: Circular dependency detected involving '{item_id}'."
            )
        if item_id in visited:
            return

        visiting.add(item_id)
        for predecessor_id in graph[item_id]:
            visit(predecessor_id)
        visiting.remove(item_id)
        visited.add(item_id)

    for item_id in graph:
        visit(item_id)
