# Delivery Plan Generator

A deterministic Python application that lets a Project Manager define a delivery plan once as structured JSON and generate multiple representations of that same validated plan.

**Product principle:** automate plan representation, not Project Manager judgment. The PM remains responsible for gathering information, validating commitments, resolving conflicting dates, confirming dependencies, and approving changes.

## Architecture

`JSON configuration → validated domain model → PowerPoint / Excel renderers`

The domain model is independent of PowerPoint and Excel. The same validated `Project` object feeds each selected renderer.

## Code organization

The public command remains `python delivery_plan_generator.py config.json`. The original entry-point module is retained as a small compatibility facade; implementation responsibilities now live in the `dpg/` package.

| Module | Responsibility |
|---|---|
| `dpg/models.py` | Domain objects: `Project`, `Team`, `Swimlane`, `Task`, `Milestone`, and `TimelineSettings` |
| `dpg/config_loader.py` | Reads JSON and constructs the validated object graph |
| `dpg/validation.py` | Validates dates, colors, IDs, dependencies, and supported values |
| `dpg/timeline.py` | Shared daily, weekly, monthly, and quarterly date buckets |
| `dpg/formatting.py` | Shared color conversion helpers |
| `dpg/application.py` | Coordinates loading and selected output generation |
| `dpg/renderers/powerpoint.py` | Creates the editable PowerPoint roadmap |
| `dpg/renderers/excel.py` | Creates the Excel Gantt and grouped-plan sheets |
| `dpg/cli.py` | Command-line argument handling and user-facing errors |

**Change ownership:** add or change domain properties in `dpg/models.py`; change JSON parsing in `dpg/config_loader.py`; change validation rules in `dpg/validation.py`; change PowerPoint or Excel presentation behavior in the corresponding renderer. Shared timeline and color logic belongs in `timeline.py` and `formatting.py`. `application.py` coordinates these pieces and should not contain rendering details.

The domain model does not import `python-pptx` or `openpyxl`. Both renderers consume the same `Project` object. Existing imports from `delivery_plan_generator` remain supported.

## V1 scope

- Project, teams, one swimlane per team, tasks, team milestones, and project-level milestones.
- Project start/end dates and daily, weekly, monthly, or quarterly timeline divisions.
- Task progress (`percent_complete`, integer 0–100), task and milestone colors, and milestone shapes: star, diamond, circle, triangle.
- Cross-team dependencies with missing-reference, duplicate, self-reference, and cycle validation.
- Editable PowerPoint swimlane roadmap.
- Excel Gantt and grouped-plan worksheets.
- JSON configuration and input/output validation.

## Explicit exclusions

Critical Path Method, slack/float, automatic scheduling, Jira, Microsoft Project/MPP, AI/LLM integration, resource or portfolio management, business-day/holiday calendars, lead/lag, advanced dependency types, databases, web UI, Streamlit, and enterprise connectors.

## Requirements

- Python 3.9+
- `python-pptx`
- `openpyxl`

Install dependencies:

```bash
python -m pip install python-pptx openpyxl
```

## Run

From this folder:

```bash
python delivery_plan_generator.py config.json
```

Optional output directory:

```bash
python delivery_plan_generator.py config.json --output-dir sample_outputs
```

Only selected outputs are generated. `swimlane` produces PPTX. `gantt` and/or `excel_grouped_plan` produce one XLSX containing the requested sheets.

## JSON configuration

See [`config.json`](config.json) for a complete sample with three teams and cross-team dependencies. The `timeline` object supports `division` and optional `show_task_dates` (default `false`). The PowerPoint renderer automatically adds a vertical Today marker when the machine’s current local date falls within the project period. The top-level shape is:

- `project`: name, optional subtitle, start/end dates, outputs, filenames, timeline division, project milestones, and teams.
- Each team contains a `swimlane` with color, tasks, and milestones.
- Tasks have `id`, `name`, `start_date`, `end_date`, optional `color`, `percent_complete` (default `0`), and `depends_on` IDs. `percent_complete` must be an integer from 0 through 100.
- Milestones have `id`, `name`, `date`, optional `color`, `shape`, and `depends_on` IDs.

Dates use `YYYY-MM-DD`. All work-item dates must fall within the project period. IDs are globally unique. Colors may be one of `red`, `amber`, `green`, `blue`, `navy`, `gray`, `purple`, `teal`, `orange`, `light_blue`, or `#RRGGBB`.

## Domain concepts

- `Project` owns timeline settings, teams, and project milestones.
- `Team` owns one `Swimlane`.
- `Swimlane` owns tasks and team milestones.
- `Task` has a start and end date.
- `Milestone` has one date, not a date range.
- Dependencies are references between work-item IDs and may cross teams.

Dependencies express relationships only. They do not trigger automatic date changes or scheduling. The selected timeline division changes the visual buckets, not the underlying dates.

## Architecture and design diagrams

The diagrams below document the implemented modular design. Editable Graphviz `.dot` sources and scalable SVG versions are included alongside the PNG previews in [`docs/diagrams/`](docs/diagrams/).

- **[UML class relationships](docs/diagrams/class_relationships.png)** — implemented domain classes, ownership, inheritance, and dependency references. The domain classes are defined in `dpg/models.py`.
- **[Modular system architecture](docs/diagrams/system_architecture.png)** — module boundaries and the JSON → validated model → selected renderers flow.
- **[Testing and traceability flow](docs/diagrams/testing_traceability.png)** — requirements, test cases, fixtures, automated suite, runner, execution record, generated artifact inspection, and manual review.

## Testing and requirements traceability

[`docs/TESTING_AND_TRACEABILITY.md`](docs/TESTING_AND_TRACEABILITY.md) explains the current test inventory, requirement-to-test mapping, fixture coverage, evidence collected from generated artifacts, and remaining manual verification. The `requirements.xlsx` workbook contains the `Requirements`, `Test Cases`, `Traceability`, and `Test Method Coverage` sheets.

## PM user journey

[`PM_USER_JOURNEY.md`](PM_USER_JOURNEY.md) documents the PM activity deep dive from establishing the plan through representing, maintaining, and republishing it. It distinguishes automation opportunities from human decision ownership.

## Generated files

- `project_swimlane.pptx`: 16:9 PowerPoint slide with native editable shapes, labels, timeline grid, two-tone task progress bars, milestones, dependency connectors, and an in-range system-date Today marker. Task date badges are optional through `timeline.show_task_dates` and default to off.
- `project_plan.xlsx`: `Grouped Plan` and/or `Gantt` sheets according to output selection. Both sheets include `% Complete` for tasks; grouped rows use Excel outline levels. Gantt buckets are daily, weekly, monthly, or quarterly.

## Validation and tests

Run the automated suite:

```bash
python acreatetestsuteo.py
```

The runner discovers `test_*.py`, captures timestamp, command, stdout, stderr, and return code, appends the record to `test/test_suite_record.txt`, and returns a nonzero code on failure.

Tests cover valid/invalid configuration (including invalid task progress), globally unique IDs, dependency validation and cycles, timeline labels, output selection, exact PowerPoint progress-overlay widths, system-date marker behavior, optional date badges, PPTX reopen/labels/connector count, Excel progress columns and values, XLSX sheets/grouping, and independently calculated Gantt bucket expectations.

## Known limitations and deferred work

- V1 uses a single-slide PowerPoint layout. Very large plans may need pagination or a different layout strategy.
- Long task labels and dense lanes can still require visual review; this generator does not guarantee collision-free typography for every possible plan. Date badges are omitted when there is insufficient space to the right of a task bar.
- Dependency connectors are native editable elbow connectors, but complex connector routing may overlap in dense diagrams.
- Weekly buckets are consecutive seven-day intervals beginning at the project start date; the first/last bucket may be partial.
- Gantt bars indicate every bucket intersecting a task's inclusive date range; this is a bucket-level visualization, not daily effort allocation.
- No automatic scheduling, critical path, resource leveling, holiday logic, or date propagation is implemented.
- The Today marker uses the machine local system date at generation time and appears only when that date falls within the project period. Historical as-of-date overrides are not supported.
- Color themes are not predefined; named colors and custom `#RRGGBB` values remain supported.
- PowerPoint rendering should be visually inspected for unusually large plans. Automated verification confirms structure and selected content, not every visual layout detail.

## Verification status

See `test/test_suite_record.txt` for the actual most recent test execution. Do not treat the existence of an output file as proof of correctness; generated artifacts are reopened and inspected by the tests.
