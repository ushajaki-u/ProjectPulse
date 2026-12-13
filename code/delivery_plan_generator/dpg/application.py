"""Application orchestration: load once, then invoke selected renderers."""
from __future__ import annotations

from pathlib import Path

from .config_loader import load_project
from .models import Project
from .renderers.excel import render_excel
from .renderers.powerpoint import render_powerpoint


def generate(
    config_path: str | Path, output_dir: str | Path | None = None
) -> Project:
    """Generate only the output formats selected in the JSON configuration."""
    project = load_project(config_path)
    destination = (
        Path(output_dir)
        if output_dir
        else Path(config_path).resolve().parent
    )
    destination.mkdir(parents=True, exist_ok=True)

    if "swimlane" in project.outputs:
        render_powerpoint(project, destination / project.pptx_file)

    if "gantt" in project.outputs or "excel_grouped_plan" in project.outputs:
        render_excel(project, destination / project.xlsx_file)

    return project
