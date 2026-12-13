"""Core delivery-plan domain objects. No file-format dependencies."""
from __future__ import annotations
from dataclasses import dataclass, field
from datetime import date

@dataclass
class TimelineSettings:
    division: str
    show_task_dates: bool = False

@dataclass
class TimelineItem:
    id: str
    name: str
    color: str
    depends_on: list[str] = field(default_factory=list)

@dataclass
class Task(TimelineItem):
    start_date: date = field(default_factory=date.today)
    end_date: date = field(default_factory=date.today)
    percent_complete: int = 0

@dataclass
class Milestone(TimelineItem):
    date: date = field(default_factory=date.today)
    shape: str = "diamond"

@dataclass
class Swimlane:
    name: str
    color: str
    tasks: list[Task] = field(default_factory=list)
    milestones: list[Milestone] = field(default_factory=list)

@dataclass
class Team:
    name: str
    swimlane: Swimlane

@dataclass
class Project:
    name: str
    subtitle: str | None
    start_date: date
    end_date: date
    timeline: TimelineSettings
    teams: list[Team]
    project_milestones: list[Milestone] = field(default_factory=list)
    outputs: list[str] = field(default_factory=list)
    pptx_file: str = "project_swimlane.pptx"
    xlsx_file: str = "project_plan.xlsx"

    def all_items(self) -> list[TimelineItem]:
        items: list[TimelineItem] = []
        for team in self.teams:
            items.extend(team.swimlane.tasks)
            items.extend(team.swimlane.milestones)
        items.extend(self.project_milestones)
        return items

