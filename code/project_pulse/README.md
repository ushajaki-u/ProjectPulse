# Project Pulse — Jira Delivery Forecaster

A deterministic, configuration-driven tool that reads a project's Jira backlog and produces a
delivery-risk **forecast** as an Excel workbook and an executive PowerPoint. No AI/ML and no hidden
magic — a transparent rules engine over bottom-up dates, schedule variance, Epic health, and
holiday-aware timelines, so every number is traceable to the data and the config.

## What it produces

- **Excel audit workbook** — every Epic and its descendants with computed dates, variance, and health flags.
- **Executive PowerPoint** — a Level-1 summary (status, coverage, top attention items) for leadership.

## How it works

The pipeline is modular — run the whole thing, or any stage on its own:

| Stage | Script | Output |
|-------|--------|--------|
| 1. Collect | `jira_data_collection.py` | `output/data/jira_scope_snapshot.json` |
| 2. Analyze | `project_analysis.py` | `output/data/project_analysis.json` |
| 3. Excel | `excel_reporting.py` | `output/data/project_forecast_report.xlsx` |
| 4. PowerPoint | `powerpoint_reporting.py` | `output/reports/project_forecast.pptx` |
| Orchestrate | `run_complete_flow.py` | runs stages 1–4 end to end |

The analysis computes bottom-up delivery dates, classifies each item's schedule **variance**
(green / orange / red by configurable day thresholds), runs an **Epic health check**
(blocked / backlog warnings), and applies **holiday warnings** based on each team's location.

## Setup

1. **Python 3.11+** and dependencies:
   ```
   pip install requests openpyxl python-pptx
   ```
2. **Credentials come from environment variables — never from a config file.** Set:
   - `JIRA_BASE_URL` — e.g. `https://your-site.atlassian.net`
   - `JIRA_EMAIL` — your Jira account email
   - `JIRA_API_TOKEN` — a Jira API token ([create one here](https://id.atlassian.com/manage-profile/security/api-tokens))

   Prefer your own variable names? Add an `env_vars` block to `config_query.json`:
   ```json
   "jira": { "env_vars": { "base_url": "MY_JIRA_URL", "email": "MY_JIRA_EMAIL", "api_token": "MY_JIRA_TOKEN" } }
   ```
3. **Create your configs** from the templates (the real ones are gitignored):
   ```
   copy config_query.example.json      config_query.json
   copy config_analysis.example.json   config_analysis.json
   copy config_reporting.example.json  config_reporting.json
   ```
   Then edit `config_query.json` (project key + labels), `config_analysis.json`
   (delivery date, thresholds, team locations/holidays), and `config_reporting.json` (reporting level).

## Run

```
python run_complete_flow.py
```

It prints the exact JQL and asks for confirmation before querying Jira. After it finishes, your
reports are under `output/`.

## No test data yet?

Use the companion [`synthetic_jira_generator`](../synthetic_jira_generator) to populate a Jira
project with realistic sample Epics and stories, then point Project Pulse at it.

## Safety

- Credentials are read **only** from environment variables; config files never contain a token.
- Your real `config_*.json` and everything under `output/` are gitignored, so project specifics and
  generated reports stay local.
