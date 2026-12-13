"""Backward-compatible public entry point. Implementation lives in dpg/."""
from dpg import (Project, Team, Swimlane, Task, Milestone, TimelineItem, TimelineSettings,
                 ConfigError, PlanValidationError, validate_dependencies, load_project,
                 timeline_buckets, generate)
from dpg.renderers.powerpoint import render_powerpoint
from dpg.renderers.excel import render_excel
from dpg.cli import main

__all__ = [
    "Project", "Team", "Swimlane", "Task", "Milestone", "TimelineItem", "TimelineSettings",
    "ConfigError", "PlanValidationError", "validate_dependencies", "load_project",
    "timeline_buckets", "generate", "render_powerpoint", "render_excel", "main",
]

if __name__ == "__main__":
    raise SystemExit(main())
