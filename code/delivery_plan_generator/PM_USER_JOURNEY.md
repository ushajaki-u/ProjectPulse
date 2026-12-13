# PM Activity Deep Dive: Delivery Planning & Plan Representation

This document covers delivery planning and plan representation, not the entire Project Manager role. Automation ratings describe the V1 problem space and do not imply measured time savings.

| Activity | What the PM does | Pain point | Can it be automated? | Can AI improve efficiency? | Human decision owner |
|---|---|---|---|---|---|
| Establish the plan: gather and clarify | Talks to teams; gathers scope, dates, ownership, and assumptions; clarifies gaps | Scattered or incomplete inputs | Partial — collection and consolidation can be supported, but conversations and clarification remain human-led | Partial — AI could summarize unstructured inputs and surface questions; accuracy and context need review | PM and accountable team owners |
| Validate commitments | Confirms deliverables, dates, and ownership with teams | Targets may be mistaken for commitments | Partial — consistency checks can be automated; commitment confirmation cannot | Partial — AI could flag ambiguous language or conflicting statements, not approve commitments | PM and delivery owners |
| Connect dependencies | Reconciles cross-team handoffs and predecessor relationships | Hidden links and conflicting dates | Partial — explicit dependency validation and cycle checks can be automated; discovering and confirming relationships needs judgment | Partial — AI could suggest candidate links from documents, subject to human confirmation | PM and delivery owners |
| Structure the plan | Organizes teams, tasks, milestones, dates, and dependencies | Manual re-entry and inconsistent formats | Yes for structured transformation and validation; source interpretation remains outside V1 | Partial — AI could assist extraction from unstructured sources in a future capability | PM |
| Choose views | Selects PPT, Gantt, or grouped Excel views for audiences | Different audiences need different views | Yes — V1 generates selected representations from one validated plan | Limited incremental value for the deterministic view-generation task | PM |
| Build and format | Positions bars, dates, labels, arrows, and visual elements | Repeated moving, resizing, and alignment | Yes — this is the primary V1 automation target | Not needed for the core rendering; deterministic layout is more predictable | PM approves the resulting representation |
| Verify accuracy | Compares each view with the underlying plan | Visuals can drift from source data | Yes for structural and data-level checks; visual review remains useful | Partial — AI could explain discrepancies, but deterministic comparisons are preferable for exact values | PM |
| Communicate | Shares the plan with stakeholders and manages versions/detail levels | Versions and detail levels multiply | Partial — generation is automated; audience selection and communication remain human-led | Partial — AI could help tailor explanatory summaries, but is outside V1 | PM |
| Assess changes | Confirms changes and downstream impact | Frequent updates and unclear approval | Partial — direct dependency relationships can be inspected; impact decisions and approval remain human-led | Partial — AI could summarize change context and highlight potential indirect implications | PM and accountable owners |
| Update the plan | Revises dates, tasks, and dependencies | Changes must stay consistent | Partial — deterministic edits and validation are possible; deciding the change is human-led | Not necessary for structured edits in V1 | PM |
| Update every view | Regenerates PPT, Gantt, and Excel artifacts | Same edits repeat across files | Yes — V1 generates all selected views from the same configuration | Not needed; deterministic regeneration is the intended solution | PM approves outputs |
| Review and republish | Checks and distributes revised plans | Repeated checks and outdated copies | Partial — artifact checks and regeneration can be automated; final review and distribution remain human-led | Partial — AI could draft a change summary in a future version | PM |

## V1 boundary

V1 starts after the PM has established and validated the plan. It automates the representation of structured plan data into consistent PowerPoint and Excel views. It does not automate commitment gathering, negotiation, dependency discovery, scheduling, approval, or stakeholder judgment.
