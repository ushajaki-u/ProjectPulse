"""Stage 1: Standalone Jira Data Ingestion Module ().

Responsibilities:
- Read query scope from config_query.json; Jira site and credentials come from environment variables.
- Display exact JQL preflight and require explicit Y/N confirmation.
- Recursively traverse Epic -> Child hierarchy down to configured max_depth.
- Save raw, immutable snapshot to output/data/jira_scope_snapshot.json.
"""

import json
import os
from datetime import datetime
import requests
from requests.auth import HTTPBasicAuth
from path_manager import ROOT, resolve, ensure

CONFIG_PATH = ROOT / "config_query.json"


def load_query_config():
    if not CONFIG_PATH.exists():
        raise FileNotFoundError(f"Missing query config: {CONFIG_PATH}")
    cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))

    # Jira site and credentials come ONLY from environment variables, so the
    # config file never contains a company URL, email, or API token and stays
    # safe to commit. Set these before running:
    # JIRA_BASE_URL e.g. https://your-site.atlassian.net
    # JIRA_EMAIL your Jira account email
    # JIRA_API_TOKEN a Jira API token
    # Env var NAMES are configurable via config "jira.env_vars" (names are not
    # secrets); defaults stay generic so the public repo works out of the box.
    cfg.setdefault("jira", {})
    env_vars = cfg["jira"].get("env_vars", {})
    base_var = env_vars.get("base_url", "JIRA_BASE_URL")
    email_var = env_vars.get("email", "JIRA_EMAIL")
    token_var = env_vars.get("api_token", "JIRA_API_TOKEN")

    cfg["jira"]["base_url"] = os.environ.get(base_var, "").strip()
    cfg["jira"]["email"] = os.environ.get(email_var, "").strip()
    cfg["jira"]["api_token"] = os.environ.get(token_var, "").strip()

    missing = [name for name in (base_var, email_var, token_var)
               if not os.environ.get(name, "").strip()]
    if missing:
        raise ValueError(
            "Missing required environment variable(s): " + ", ".join(missing)
            + ". Set them before running; do not put credentials in config_query.json."
        )

    for scope_key in ("labels", "teams", "components"):
        if cfg["scope"][scope_key]["enabled"] and not cfg["scope"][scope_key]["values"]:
            raise ValueError(f"Scope '{scope_key}' is enabled in config_query.json but has no values.")

    return cfg


def escape_jql(value):
    return str(value).replace("\\", "\\\\").replace('"', '\\"')


def quote_jql_list(values):
    return ", ".join(f'"{escape_jql(v)}"' for v in values)


def build_root_jql(cfg):
    scope = cfg["scope"]
    clauses = [
        f'project = "{escape_jql(scope["project_key"])}"',
        "issuetype = Epic",
    ]
    if scope["labels"]["enabled"]:
        clauses.append(f'labels IN ({quote_jql_list(scope["labels"]["values"])})')
    if scope["teams"]["enabled"]:
        clauses.append(f'"{escape_jql(scope["teams"]["field"])}" IN ({quote_jql_list(scope["teams"]["values"])})')
    if scope["components"]["enabled"]:
        clauses.append(f'component IN ({quote_jql_list(scope["components"]["values"])})')
    if scope.get("additional_jql", "").strip():
        clauses.append(f'({scope["additional_jql"].strip()})')

    return "\nAND ".join(clauses) + "\nORDER BY key ASC"


def confirm_preflight(cfg, jql):
    scope = cfg["scope"]
    print("=" * 72)
    print("PROJECT PULSE - QUERY PREFLIGHT")
    print("=" * 72)
    print("Project: ", scope["project_key"])
    print("Labels: ", scope["labels"]["values"] if scope["labels"]["enabled"] else "Disabled")
    print("Teams: ", scope["teams"]["values"] if scope["teams"]["enabled"] else "Disabled")
    print("Components:", scope["components"]["values"] if scope["components"]["enabled"] else "Disabled")
    print("\nExact JQL:\n" + jql)

    if not scope.get("confirm_before_query", True):
        return True

    while True:
        answer = input("\nProceed with this Jira query? [Y/N]: ").strip().lower()
        if answer in {"y", "yes"}:
            return True
        if answer in {"n", "no"}:
            return False


class JiraClient:
    def __init__(self, cfg):
        self.cfg = cfg
        self.base_url = cfg["jira"]["base_url"].rstrip("/")
        self.auth = HTTPBasicAuth(cfg["jira"]["email"], cfg["jira"]["api_token"])

    def search(self, jql):
        requested_fields = list(self.cfg["fields"])
        for mandatory in ("labels", "updated"):
            if not any(f.strip().lower() == mandatory for f in requested_fields):
                requested_fields.append(mandatory)

        issues = []
        next_page_token = None
        while True:
            params = {
                "jql": jql,
                "maxResults": self.cfg["query"].get("max_results", 100),
                "fields": ",".join(requested_fields),
            }
            if next_page_token:
                params["nextPageToken"] = next_page_token

            response = requests.get(
                f"{self.base_url}/rest/api/3/search/jql",
                auth=self.auth,
                headers={"Accept": "application/json"},
                params=params,
                timeout=60,
            )
            response.raise_for_status()
            payload = response.json()
            issues.extend(payload.get("issues", []))
            next_page_token = payload.get("nextPageToken")
            if not next_page_token:
                break
        return issues


def collect_hierarchy(cfg, jql):
    client = JiraClient(cfg)
    items = []
    seen_keys = set()
    timestamp = datetime.now().astimezone().isoformat(timespec="seconds")
    max_depth = cfg["query"].get("max_depth", 4)

    def add_item(issue, parent_key, epic_key, level):
        key = issue["key"]
        if key in seen_keys:
            return
        seen_keys.add(key)
        items.append({
            "key": key,
            "parent_key": parent_key,
            "epic_key": epic_key,
            "level": level,
            "fields": issue.get("fields", {}),
        })

    def walk_descendants(parent_key, epic_key, level):
        if level > max_depth:
            return
        children = client.search(f'parent = "{escape_jql(parent_key)}" ORDER BY key ASC')
        for child in children:
            add_item(child, parent_key, epic_key, level)
            issue_type = (child.get("fields", {}).get("issuetype") or {}).get("name", "").strip().lower()
            if issue_type not in {"subtask", "sub-task"} and level < max_depth:
                walk_descendants(child["key"], epic_key, level + 1)

    root_epics = client.search(jql)
    for epic in root_epics:
        add_item(epic, None, epic["key"], 0)
        walk_descendants(epic["key"], epic["key"], 1)

    return {
        "snapshot_version": "8.1",
        "query_timestamp": timestamp,
        "scope": cfg["scope"],
        "jql": jql,
        "root_epic_count": len(root_epics),
        "items": items,
    }


def main():
    ensure()
    cfg = load_query_config()
    jql = build_root_jql(cfg)
    if not confirm_preflight(cfg, jql):
        print("Query cancelled by user.")
        return

    snapshot = collect_hierarchy(cfg, jql)
    out_path = resolve(cfg["output"]["snapshot_file"])
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(snapshot, indent=2), encoding="utf-8")
    print(f"Collected {snapshot['root_epic_count']} Epics and {len(snapshot['items'])} total items.")
    print(f"Snapshot saved: {out_path}")


if __name__ == "__main__":
    main()
