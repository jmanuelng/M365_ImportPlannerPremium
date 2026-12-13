# Changelog

All notable changes to this project are documented here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses [Semantic Versioning](https://semver.org/).

## [1.0.0] - 2026-12-11

First public version.

### Added
- `Import-PlannerPremiumFromExcel.ps1` with five modes: Validate (offline), CheckSetup (read-only), Import, Verify (read-only) and Undo.
- Excel template (`templates/PlannerImportTemplate.xlsx`) with Instructions, Tasks, Sample and Buckets sheets, data validation and a column-to-Dataverse mapping.
- Offline validation with sheet/cell-precise messages: headers ("Did you mean ...?"), dates, numbers, priorities, sign-in names, hierarchy (10 levels, loops), buckets, goals, finish-to-start dependencies (circular-link detection) and Microsoft's plan limits.
- Delegated sign-in only: your own public-client app (authorization code + PKCE in the system browser, or device code), or Azure PowerShell. Pre-sign-in check that the tenant and app exist; Entra error codes translated into setup steps.
- New plan via `msdyn_CreateProjectV1`; buckets, goals, tasks, assignments, goal links, dependencies and labels via operation sets (`msdyn_ExecuteOperationSetV3`) of at most 100 operations.
- Dates are repaired before dependencies are created; labels are a final, resumable phase.
- `-DryRun` (no network), `-WhatIf`, ConfirmImpact High, manifest-based resume, Verify report and Undo.
- `-NonInteractive`, `-Help`, quick-start banner, prompts with format checks and where-to-find hints.
- CSV fallback when the ImportExcel module is not available.
- Docs: README, SETUP (with generated diagrams), TROUBLESHOOTING. Pester tests and PSScriptAnalyzer settings.

- The import prints the direct Planner link of the new plan and asks the user to open it once so it appears in My plans.
- TROUBLESHOOTING: new entry "Plan not in My plans".
- Fixed from the live test: dates are sent in the plan's own working calendar; link tables without a project lookup are filtered through the plan's tasks; Undo clears renamed labels with an empty name.

### Documentation (2026-12-13, after publishing)
- Added docs/images/github-download-zip.png (GitHub Code menu open on Download ZIP) in PREREQUISITES and STEP-BY-STEP, replacing the S-02 placeholders.
- Removed the remaining screenshot placeholders (S-07 is not used).

### Documentation (2026-12-13, from the screenshot run)
- Real, redacted screenshots added (admin center licence pane, Developer resources, Planner Board, Grid, Timeline, plan details, delete menu, My plans Privacy column).
- LICENSES-AND-ACCESS: licence names checked against Microsoft Learn (Planner Plan 1, Planner and Project Plan 3; Plan 5 end of sale 2026-05-01); how a group-assigned licence looks; environment URL versus Web API endpoint (the endpoint now shows `.api` in the host).
- STEP-BY-STEP: dependency arrows are on the Timeline view; Privacy is in My plans > Recent, not in Plan details; passkey prompt tip.

### Changed (2026-12-13, before publishing)
- Repository name chosen: `M365_ImportPlannerPremium`.
- Default `-AuthMode` is now `AzPowerShell`, the only sign-in tested live. `-AuthMode App` (your own app registration) must be requested explicitly and is **not live-tested**. Help, banner and docs updated to match.

### Documentation (2026-12-13)
- New: docs/STEP-BY-STEP.md (zero-to-finished walkthrough for people new to PowerShell), docs/PREREQUISITES.md, docs/LICENSES-AND-ACCESS.md, docs/EXCEL-TEMPLATE-GUIDE.md, docs/HOW-IT-WORKS.md, docs/GLOSSARY.md, docs/FAQ.md.
- Rewritten: README.md, docs/SETUP.md (Azure PowerShell route first, with the live-tested sign-in command) and docs/TROUBLESHOOTING.md ("you see / it means / do" for every message the script can print).
- Script: exit codes documented (0 ok, 1 error, 2 missing or invalid parameter, 3 CheckSetup failed or Verify found differences); help text, examples and quick-start banner aligned with the docs.

### Testing status
- Offline: PSScriptAnalyzer clean with the repository settings; Pester tests pass (PowerShell 7.4); dry runs match the expected counts on the 12-task sample and on a 397-task, 336-link plan.
- Live (2026-12-12 and 13, `-AuthMode AzPowerShell`): a 12-task plan was imported, verified (100 checks, 0 differences), undone and then deleted in Planner. Dataverse then showed the plan and all its child rows gone (one orphan calendar row remained).
- Not yet live: `-AuthMode App` (own app registration, browser and device-code sign-in); large plans (hundreds of tasks) through this version; Windows and macOS.
- Known limits: Verify does not check goals, labels or their links; a new plan stays private ("Only you") and appears in My plans after its link is opened once.
