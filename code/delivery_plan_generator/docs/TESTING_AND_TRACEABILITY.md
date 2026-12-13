# Testing and Requirements Traceability

This document describes the verification implemented in the current Delivery Plan Generator codebase. It distinguishes automated assertions from manual visual review; a generated file existing is not, by itself, proof that the output is correct.

## Verification flow

1. Requirements are recorded in `requirements.xlsx` (`Requirements` sheet).
2. Test cases are defined in the same workbook (`Test Cases` sheet).
3. The `Traceability` sheet maps each requirement ID to one or more test case IDs.
4. JSON fixtures in `test/fixtures/` provide valid and invalid input scenarios.
5. `test/test_suite.py` implements the automated checks using Python `unittest`.
6. `acreatetestsuteo.py` discovers and runs `test_*.py`, then appends the command, timestamp, output, and return code to `test/test_suite_record.txt`.
7. Integration tests reopen generated PowerPoint and Excel files with `python-pptx` and `openpyxl` and inspect selected structures, values, labels, and geometry.
8. Visual quality for arbitrary dense plans still requires manual review.

See [`diagrams/testing_traceability.png`](diagrams/testing_traceability.png) for the flow diagram.

## Test case inventory

The workbook currently defines 12 test cases. They are implemented by 11 `unittest` methods; some methods cover more than one test case, and the invalid-fixture test loops over multiple negative fixtures.

| Test case | Requirement(s) | Automated implementation | What is verified |
|---|---|---|---|
| TC-001 | REQ-001, REQ-002 | `test_valid_configuration_and_domain_relationships` | Loads the valid model; checks team count, task ownership, task progress, and a project-level milestone. |
| TC-002 | REQ-004, REQ-005, REQ-013 | `test_invalid_fixtures` | Rejects invalid project/task dates, duplicate IDs, unknown dependencies, self-dependencies, cycles, invalid milestone shape, invalid color, invalid output selection, and invalid percent complete. |
| TC-003 | REQ-003 | `test_timeline_divisions` | Checks daily, weekly, monthly, and quarterly bucket labels and representative bucket counts. |
| TC-004 | REQ-006, REQ-007 | `test_end_to_end_artifacts_and_independent_expectations` | Generates and reopens PPTX; checks 16:9 dimensions, key labels, dependency connector count, connector placement bounds, and that connectors are behind work-item shapes. |
| TC-005 | REQ-008, REQ-009, REQ-010, REQ-015 | `test_end_to_end_artifacts_and_independent_expectations` | Reopens XLSX; checks requested sheets, Grouped Plan outline levels, `% Complete` columns and representative values, Gantt headers, and independently expected occupied monthly buckets. |
| TC-006 | REQ-011 | `test_swimlane_only_does_not_create_excel` | Confirms a swimlane-only request creates PPTX and does not create XLSX. |
| TC-007 | REQ-003, REQ-008 | `test_all_four_division_labels` | Runs generation for each timeline division and confirms Gantt headers are produced. |
| TC-008 | REQ-003, REQ-010 | `test_quarterly_gantt_april_through_june_fills_q2_only` | Independently checks that an April 1–June 30 task fills Q2 and not Q1 in a quarterly Gantt. |
| TC-009 | REQ-013 | `test_percent_complete_validation_and_defaults` | Accepts 0, 25, 50, 75, 100; rejects -5, 101, 50.5, string `"50"`, and boolean `true`; confirms omitted progress defaults to 0. |
| TC-010 | REQ-014 | `test_progress_overlay_is_exact_percentage_of_full_bar` | Checks 50% overlay is half the background width, 25% is one quarter, 0% has no overlay, and 100% fills the background width. |
| TC-011 | REQ-016 | `test_today_marker_uses_system_date_when_within_project_period` | Confirms a Today marker is created when the system date falls within the project period. |
| TC-012 | REQ-017 | `test_task_date_badges_are_optional` | Confirms date badges default off and appear when `timeline.show_task_dates` is enabled. |

## Requirement-to-test traceability

The authoritative requirement mapping is maintained in `requirements.xlsx`, sheet `Traceability`. The current mapping is:

| Requirement | Summary | Mapped test case(s) | Current coverage status |
|---|---|---|---|
| REQ-001 | Project, Team, Swimlane, Task, Milestone domain model | TC-001 | Covered |
| REQ-002 | Project-level milestones without a synthetic team | TC-001 | Covered |
| REQ-003 | Daily, weekly, monthly, quarterly divisions | TC-003, TC-007, TC-008 | Covered |
| REQ-004 | Global IDs and dependency reference/self/cycle validation | TC-002 | Covered |
| REQ-005 | Date, bounds, color, shape, output validation | TC-002 | Covered |
| REQ-006 | Editable 16:9 PowerPoint swimlane | TC-004 | Covered |
| REQ-007 | Native dependency connectors, including cross-team links | TC-004 | Covered |
| REQ-008 | Requested Grouped Plan and Gantt sheets | TC-005, TC-007 | Covered |
| REQ-009 | Grouped Plan outline levels | TC-005 | Covered |
| REQ-010 | Inclusive task-date Gantt bucket occupancy | TC-005, TC-008 | Covered |
| REQ-011 | Do not generate unrequested output formats | TC-006 | Covered |
| REQ-012 | README, traceability, diagrams, project record utility | Manual inspection | Manual |
| REQ-013 | Integer `percent_complete`, default 0, range 0–100 | TC-002, TC-009 | Covered |
| REQ-014 | Proportional two-tone PowerPoint progress bar | TC-010 | Covered |
| REQ-015 | Synchronized Excel `% Complete` values | TC-005 | Covered |
| REQ-016 | System-date Today marker when in project range | TC-011 | Covered |
| REQ-017 | Optional task date badges, default off | TC-012 | Covered |

`REQ-012` remains marked **MANUAL** because the presence and usefulness of documentation/diagrams are reviewed by a person, not asserted by an automated functional test. The workbook is the source of truth for the status field.

## Fixture inventory

### Valid fixtures

- `valid_all_outputs.json`: integration scenario with multiple teams, tasks, milestones, dependencies, and all outputs.
- `valid_daily.json`, `valid_weekly.json`, `valid_monthly.json`, `valid_quarterly.json`: timeline division scenarios.
- `valid_swimlane_only.json`: output-selection scenario that must not create Excel.

### Invalid fixtures

- `invalid_project_dates.json`
- `invalid_task_dates.json`
- `invalid_duplicate_ids.json`
- `invalid_missing_dependency.json`
- `invalid_self_dependency.json`
- `invalid_circular_dependency.json`
- `invalid_shape.json`
- `invalid_color.json`
- `invalid_output.json`
- `invalid_percent_complete.json`

## What the automated tests do not prove

The current suite is useful, but it is not exhaustive. The following remain manual review items or potential future test enhancements:

- Visual inspection of PowerPoint layout for unusually dense plans, long labels, and all possible combinations of milestones and connectors.
- Connector collision/routing quality in complex dependency graphs.
- Date badge readability and collisions across a broad range of task positions; the current test checks the enabled example and default-off behavior.
- Today-marker absence when the system date is outside the project period; current automated coverage verifies the in-range case.
- All possible invalid JSON structures and malformed-file scenarios.
- Cross-version compatibility across different Microsoft Office versions.
- Human readability and presentation quality of every generated workbook/slide.

These are not claims that the implementation is broken; they define the boundary of what the current automated suite has demonstrated.

## Run the tests

From the project root:

```bash
python acreatetestsuteo.py
```

The runner exits nonzero when the test suite fails. Review the latest entry in `test/test_suite_record.txt` for the actual execution result. The test suite currently contains 11 test methods covering the 12 documented test cases.
