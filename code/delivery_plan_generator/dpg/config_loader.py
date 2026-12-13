"""Load JSON configuration and construct the validated domain model."""
from __future__ import annotations

import json
from datetime import date
from pathlib import Path
from typing import Any

from .models import Milestone, Project, Swimlane, Task, Team, TimelineSettings
from .validation import (
    VALID_DIVISIONS,
    VALID_OUTPUTS,
    VALID_SHAPES,
    ConfigError,
    PlanValidationError,
    _check_bounds,
    _dependencies,
    _require_mapping,
    _require_text,
    normalize_color,
    parse_date,
    validate_dependencies,
)


def load_project(config_path: str | Path) -> Project:
    """Read JSON, validate it, and return a connected Project object graph."""
    path = Path(config_path)
    if not path.exists():
        raise ConfigError(f"ERROR: Configuration file '{path}' does not exist.")
    if not path.is_file():
        raise ConfigError(f"ERROR: Configuration path '{path}' is not a file.")
    if path.suffix.lower() != ".json":
        raise ConfigError(
            f"ERROR: Configuration file '{path}' must use the .json extension."
        )

    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ConfigError(
            f"ERROR: Invalid JSON at line {exc.lineno}, column {exc.colno}: {exc.msg}."
        )

    root = _require_mapping(raw, "Configuration")
    project_data = _require_mapping(root.get("project"), "project")
    name = _require_text(project_data.get("name"), "Project name")

    subtitle = project_data.get("subtitle")
    if subtitle is not None and not isinstance(subtitle, str):
        raise ConfigError("ERROR: Project subtitle must be a string or null.")

    start_date = parse_date(project_data.get("start_date"), "Project start_date")
    end_date = parse_date(project_data.get("end_date"), "Project end_date")
    if end_date < start_date:
        raise ConfigError(
            f"ERROR: Project end date {end_date} cannot precede start date {start_date}."
        )

    timeline_data = _require_mapping(project_data.get("timeline"), "project.timeline")
    division = timeline_data.get("division")
    if division not in VALID_DIVISIONS:
        raise ConfigError(
            f"ERROR: Timeline division '{division}' is invalid. Use daily, weekly, "
            "monthly, or quarterly."
        )

    show_task_dates = timeline_data.get("show_task_dates", False)
    if not isinstance(show_task_dates, bool):
        raise ConfigError("ERROR: timeline.show_task_dates must be true or false.")

    outputs = project_data.get("outputs")
    if not isinstance(outputs, list) or not outputs:
        raise ConfigError("ERROR: Project outputs must be a non-empty list.")
    if any(output not in VALID_OUTPUTS for output in outputs):
        supported = ", ".join(sorted(VALID_OUTPUTS))
        raise ConfigError(
            f"ERROR: Invalid output selection. Supported values: {supported}."
        )
    if len(outputs) != len(set(outputs)):
        raise ConfigError("ERROR: Project outputs contains duplicate values.")

    project_milestones = _parse_milestones(
        project_data.get("project_milestones", []),
        "Project milestone",
        start_date,
        end_date,
    )

    teams_data = project_data.get("teams")
    if not isinstance(teams_data, list) or not teams_data:
        raise ConfigError("ERROR: Project must contain at least one team.")

    teams = []
    for team_index, team_data in enumerate(teams_data, start=1):
        team_data = _require_mapping(team_data, f"Team {team_index}")
        team_name = _require_text(
            team_data.get("name"), f"Team {team_index} name"
        )
        swimlane_data = _require_mapping(
            team_data.get("swimlane"), f"Team '{team_name}' swimlane"
        )

        swimlane_name = _require_text(
            swimlane_data.get("name", team_name),
            f"Team '{team_name}' swimlane name",
        )
        swimlane_color = normalize_color(
            swimlane_data.get("color", "light_blue"),
            f"Team '{team_name}' swimlane color",
        )
        tasks = _parse_tasks(
            swimlane_data.get("tasks", []), team_name, start_date, end_date
        )
        milestones = _parse_milestones(
            swimlane_data.get("milestones", []),
            f"Team '{team_name}' milestone",
            start_date,
            end_date,
        )

        swimlane = Swimlane(swimlane_name, swimlane_color, tasks, milestones)
        teams.append(Team(team_name, swimlane))

    project = Project(
        name=name,
        subtitle=subtitle,
        start_date=start_date,
        end_date=end_date,
        timeline=TimelineSettings(division, show_task_dates),
        teams=teams,
        project_milestones=project_milestones,
        outputs=outputs,
        pptx_file=project_data.get("pptx_file", "project_swimlane.pptx"),
        xlsx_file=project_data.get("xlsx_file", "project_plan.xlsx"),
    )

    for field_name, filename in (
        ("pptx_file", project.pptx_file),
        ("xlsx_file", project.xlsx_file),
    ):
        if not isinstance(filename, str) or not filename.strip():
            raise ConfigError(
                f"ERROR: {field_name} must be a non-empty filename."
            )

    validate_dependencies(project)
    return project


def _parse_tasks(
    raw: Any, team_name: str, project_start: date, project_end: date
) -> list[Task]:
    if not isinstance(raw, list):
        raise ConfigError(f"ERROR: Tasks for team '{team_name}' must be a list.")

    tasks = []
    for index, task_data in enumerate(raw, start=1):
        task_data = _require_mapping(
            task_data, f"Task {index} for team '{team_name}'"
        )
        task_id = _require_text(task_data.get("id"), f"Task {index} ID")
        task_name = _require_text(task_data.get("name"), f"Task '{task_id}' name")
        start_date = parse_date(
            task_data.get("start_date"), f"Task '{task_id}' start_date"
        )
        end_date = parse_date(
            task_data.get("end_date"), f"Task '{task_id}' end_date"
        )

        if end_date < start_date:
            raise ConfigError(
                f"ERROR: Task '{task_id}' end date {end_date} cannot precede "
                f"start date {start_date}."
            )
        _check_bounds(task_id, start_date, project_start, project_end)
        _check_bounds(task_id, end_date, project_start, project_end)

        percent_complete = task_data.get("percent_complete", 0)
        if type(percent_complete) is not int or not 0 <= percent_complete <= 100:
            raise PlanValidationError(
                f"ERROR: Task '{task_id}' percent_complete must be an integer "
                "between 0 and 100 (inclusive)."
            )

        tasks.append(
            Task(
                id=task_id,
                name=task_name,
                color=normalize_color(
                    task_data.get("color", "blue"), f"Task '{task_id}' color"
                ),
                depends_on=_dependencies(
                    task_data.get("depends_on", []), f"Task '{task_id}'"
                ),
                start_date=start_date,
                end_date=end_date,
                percent_complete=percent_complete,
            )
        )
    return tasks


def _parse_milestones(
    raw: Any, label: str, project_start: date, project_end: date
) -> list[Milestone]:
    if not isinstance(raw, list):
        raise ConfigError(f"ERROR: {label}s must be a list.")

    milestones = []
    for index, milestone_data in enumerate(raw, start=1):
        milestone_data = _require_mapping(milestone_data, f"{label} {index}")
        milestone_id = _require_text(
            milestone_data.get("id"), f"{label} {index} ID"
        )
        milestone_name = _require_text(
            milestone_data.get("name"), f"Milestone '{milestone_id}' name"
        )
        milestone_date = parse_date(
            milestone_data.get("date"), f"Milestone '{milestone_id}' date"
        )
        _check_bounds(milestone_id, milestone_date, project_start, project_end)

        shape = milestone_data.get("shape", "diamond")
        if shape not in VALID_SHAPES:
            supported = ", ".join(sorted(VALID_SHAPES))
            raise ConfigError(
                f"ERROR: Milestone '{milestone_id}' shape '{shape}' is invalid. "
                f"Use {supported}."
            )

        milestones.append(
            Milestone(
                id=milestone_id,
                name=milestone_name,
                color=normalize_color(
                    milestone_data.get("color", "green"),
                    f"Milestone '{milestone_id}' color",
                ),
                depends_on=_dependencies(
                    milestone_data.get("depends_on", []),
                    f"Milestone '{milestone_id}'",
                ),
                date=milestone_date,
                shape=shape,
            )
        )
    return milestones
