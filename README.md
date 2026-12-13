# Import an Excel task list into a new Planner premium plan

**Applies to:** Microsoft Planner premium plans (Planner Plan 1, Planner and Project Plan 3 or 5), Dataverse Project schedule API · **Script:** `Import-PlannerPremiumFromExcel.ps1` v1.0.0 · **Updated:** 2026-12-13 · **Needs:** PowerShell 7.4 or later · **Access:** reads **and writes** (creates one new plan, as you)

> **This tool writes to your Microsoft 365 tenant.** It creates a **new** plan and fills it. It never edits or deletes a plan that already exists. Every write asks you to confirm first. You can preview everything offline (`-DryRun`), and `-Mode Undo` removes what the script created. Read [what can and cannot be undone](docs/STEP-BY-STEP.md#part-11-undo-and-start-over) before your first real run.

You have a project plan in Excel: hundreds of tasks, subtasks, dates, owners, dependencies. Typing it into Planner by hand takes days. The Microsoft Graph Planner API cannot help, because it only reaches **basic** plans. This script uses the documented **Project schedule API** (Dataverse) to build a real premium plan from your spreadsheet: buckets, labels, goals, summary tasks and subtasks (up to 10 levels), dates, duration, effort, priority, progress, notes, assignments and finish-to-start dependencies.

It was tested live: a 12-task plan was imported, verified (100 checks, 0 differences) and undone. See [Testing status](#testing-status) for what was and was not covered.

## Start here

| You are... | Read this |
| --- | --- |
| **New to PowerShell.** You want to follow along, one command at a time. | **[docs/STEP-BY-STEP.md](docs/STEP-BY-STEP.md)**. It starts from an empty computer and ends with a finished plan. |
| Comfortable in a terminal | [Quick start](#quick-start) below, then [docs/SETUP.md](docs/SETUP.md) if you want your own app registration. |
| Filling in the spreadsheet | [docs/EXCEL-TEMPLATE-GUIDE.md](docs/EXCEL-TEMPLATE-GUIDE.md): every column, allowed values, examples, mistakes. |
| Seeing an error | [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md): every message the script can print, what it means and what to do. |
| Unsure about a word | [docs/GLOSSARY.md](docs/GLOSSARY.md) and [docs/FAQ.md](docs/FAQ.md). |

## What you need (summary)

| You need | Why | Details |
| --- | --- | --- |
| A **Planner premium licence** on your own account: Planner Plan 1, or Planner and Project Plan 3 or 5 | Microsoft documents that only licensed people can use the Project schedule API. The script always acts as **you**. | [docs/LICENSES-AND-ACCESS.md](docs/LICENSES-AND-ACCESS.md) |
| Access to the **Dataverse environment** that holds your plans, and its URL | Premium plans are stored in Dataverse. | [How to find the URL](docs/SETUP.md#step-6-find-the-environment-url) |
| **PowerShell 7.4+** (not the blue Windows PowerShell 5.1) | The script requires it. | [docs/PREREQUISITES.md](docs/PREREQUISITES.md) |
| Two PowerShell modules: **ImportExcel** (reads .xlsx) and **Az.Accounts** (sign-in with Azure PowerShell, the default) | Free, from the PowerShell Gallery. | [docs/PREREQUISITES.md](docs/PREREQUISITES.md#install-the-modules) |
| Excel (or any tool that saves .xlsx) | To fill the template. Excel itself is **not** needed on the computer that runs the script. | [docs/EXCEL-TEMPLATE-GUIDE.md](docs/EXCEL-TEMPLATE-GUIDE.md) |

You do **not** need to be a tenant administrator for the Azure PowerShell route. You **do** need an administrator once if you prefer your own app registration (admin consent). See [docs/SETUP.md](docs/SETUP.md).

## Quick start

Download the repository (green **Code** button > **Download ZIP**, or `git clone https://github.com/jmanuelng/M365_ImportPlannerPremium.git`), open **PowerShell 7** in that folder, then:

```powershell
# 0. One time: install the two modules (answer Y if asked about the PowerShell Gallery)
Install-Module ImportExcel -Scope CurrentUser
Install-Module Az.Accounts -Scope CurrentUser

# 1. Check the sample file. Offline: nothing leaves your computer.
./Import-PlannerPremiumFromExcel.ps1 -ExcelPath ./examples/SampleProject.xlsx

# 2. Preview what an import would send. Offline too.
./Import-PlannerPremiumFromExcel.ps1 -Mode Import -ExcelPath ./examples/SampleProject.xlsx -PlanName 'Website relaunch' -DryRun

# 3. Sign in once and check your setup. Read-only.
$org = 'https://<yourorg>.crm.dynamics.com'      # see docs/SETUP.md#step-6-find-the-environment-url
Connect-AzAccount
./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode AzPowerShell -OrgUrl $org -ExcelPath ./examples/SampleProject.xlsx -PlanName 'Website relaunch'

# 4. Import. WRITES a new plan. Asks before it writes.
./Import-PlannerPremiumFromExcel.ps1 -Mode Import -AuthMode AzPowerShell -OrgUrl $org -ExcelPath ./examples/SampleProject.xlsx -PlanName 'Website relaunch' -OutputFolder ./run1

# 5. Open the link the script prints (once), then compare the plan with your file. Read-only.
./Import-PlannerPremiumFromExcel.ps1 -Mode Verify -AuthMode AzPowerShell -OrgUrl $org -ExcelPath ./examples/SampleProject.xlsx -OutputFolder ./run1
```

Replace `./examples/SampleProject.xlsx` with your own file once the sample works. The sample uses made-up people (`adele.vance@contoso.com`); they are not in your tenant, so those tasks stay unassigned and the script warns you. That is expected.

> **The sample creates a real plan in your tenant.** Delete it afterwards with [Undo and the Planner delete steps](docs/STEP-BY-STEP.md#part-11-undo-and-start-over).

## The five modes

| Mode | Changes your tenant? | Needs sign-in? | What it does |
| --- | --- | --- | --- |
| `Validate` | No | No | Reads your Excel file and lists every problem with the exact sheet, row and column. **Default** when you give only `-ExcelPath`. |
| `CheckSetup` | No (reads only) | Yes | Checks the tenant, your sign-in, the Dataverse environment, the Project tables, your roles, whether the plan name is free, and whether each assignee can be found. |
| `Import` | **Yes** | Yes | Validates, creates a **new** plan and loads it in batches. Run the same command again to resume after an interruption. |
| `Verify` | No (reads only) | Yes | Compares the finished plan with your Excel file and the manifest. Writes `verify_report.csv`. |
| `Undo` | **Yes** | Yes | Deletes what the manifest says this tool created and restores renamed labels and the first bucket. Needs `-ConfirmPlanName`. The empty plan itself you delete in Planner. |

Two safety switches: `-DryRun` (Import only) builds every payload **without signing in or touching the network**; `-WhatIf` signs in and reads, but skips every write.

## Choose a sign-in

| | **Azure PowerShell** (`-AuthMode AzPowerShell`, **the default**) | **Your own app registration** (`-AuthMode App`) |
| --- | --- | --- |
| Setup | `Install-Module Az.Accounts` and `Connect-AzAccount`. About 5 minutes. No admin. | Register an app in Entra ID and an admin grants consent once. About 10 to 20 minutes. [Steps](docs/SETUP.md). |
| Who owns the sign-in app | Microsoft (the Azure PowerShell app). Your tenant cannot scope or review it. | **Your tenant**. You can scope it, review its sign-ins and delete it. |
| Tested live | **Yes** (import, verify, undo, 2026-12-12 and 13) | **Not live-tested.** Offline tests only. Not yet run against a live tenant. |
| Best for | A first run, a one-off migration | Regular use, locked-down tenants |

Both sign in **as a person**. There is no client-secret or certificate option on purpose: Microsoft documents that application users, system users and integration users cannot use the Project schedule API.

## What gets created

| Excel column | Becomes in Planner |
| --- | --- |
| `Title`, `Notes` | Task name, task notes |
| `ParentId` | Subtasks under summary tasks (up to 10 levels) |
| `Bucket` | Buckets, in the order of the `Buckets` sheet (or first appearance) |
| `Labels` | The plan's built-in label slots get your label names |
| `Goal` | Goals (up to 10), one per task |
| `Priority` | Urgent, Important, Medium, Low |
| `StartDate`, `FinishDate`, `DurationDays`, `EffortHours`, `PercentComplete` | Schedule, effort and progress |
| `Predecessors` | Finish-to-start dependencies |
| `AssigneeUPN` | Team members and task assignments |

Full detail, with allowed values and examples: [docs/EXCEL-TEMPLATE-GUIDE.md](docs/EXCEL-TEMPLATE-GUIDE.md).

## What you get back

Everything is written to the **output folder** (`-OutputFolder`, default `./planner_import_<date_time>`). Nothing is written anywhere else.

| File | What it is |
| --- | --- |
| `logs/<Mode>_<date_time>.log` | The same lines you saw on screen, with time stamps |
| `validation.json` | Every error and warning found in your file |
| `manifest.csv` | Every item the import created. **Resume and Undo depend on it. Keep it until you are happy with the plan.** |
| `dryrun/` | The payloads of a `-DryRun` |
| `setup_report.csv`, `verify_report.csv` | CheckSetup and Verify results (one row per check) |

These files contain your task names and sign-in names. They are listed in `.gitignore` so they are not committed by accident.

## Exit codes

| Code | Meaning |
| --- | --- |
| 0 | Finished without problems |
| 1 | The run stopped with an error; the message says what to do |
| 2 | A parameter or value is missing or invalid (for example with `-NonInteractive`) |
| 3 | CheckSetup found a failed check, or Verify found differences. Nothing was changed. |

## How it works

1. **Read and check the file offline**: headers, dates, numbers, hierarchy, loops, dependencies and Microsoft's plan limits.
2. **Sign in as you** and call Dataverse. The script reads the table definitions it needs, so it adapts to your environment.
3. **Create the plan** (`msdyn_CreateProjectV1`) and add the people (`msdyn_CreateTeamMemberV1`).
4. **Send operation sets** (`msdyn_ExecuteOperationSetV3`) of at most 100 operations each. Microsoft processes an operation set as one unit: it either completes or nothing in that batch is saved. Order: buckets, goals and plan start, tasks (parents first), assignments, effort and duration re-send, goal links, date repair, dependencies, labels, label links.
5. **Record every created item** in `manifest.csv` after every batch. That is what makes resume and Undo exact.

More detail: [docs/HOW-IT-WORKS.md](docs/HOW-IT-WORKS.md).

## Testing status

| Area | Status |
| --- | --- |
| File validation, payload building, dry run | Offline tests (70 Pester tests, PSScriptAnalyzer clean). Dry runs match the expected counts on a 12-task sample and on a 397-task, 336-dependency plan. |
| Import, Verify and Undo against a live tenant | **Tested** on 2026-12-12 and 13 with `-AuthMode AzPowerShell`, with a 12-task plan: Verify reported 100 checks and 0 differences; Undo removed everything and the plan was then deleted in Planner. |
| `-AuthMode App` (your own app registration, browser and device code sign-in) | **Not live-tested.** Offline tests only. Treat it as untested until you have run `CheckSetup` successfully. |
| Large plans (hundreds of tasks) through this tool | Not yet run live through this version. The batching logic is the same; allow more time ([how long it takes](docs/STEP-BY-STEP.md#how-long-it-takes)). |
| Mac and Linux | The script is cross-platform PowerShell. Live runs so far were on Linux. Windows and macOS are expected to work but were not part of the live test. |

## Troubleshooting (most common)

| You see | Do this |
| --- | --- |
| `The script ... cannot be loaded because running scripts is disabled` | [Execution policy](docs/PREREQUISITES.md#execution-policy-windows-only) |
| `requires a version of PowerShell 7.4` (or lots of red text right away) | You opened Windows PowerShell 5.1. [Open PowerShell 7](docs/PREREQUISITES.md#open-powershell-7) |
| `ImportExcel ... is not installed` | [Install the modules](docs/PREREQUISITES.md#install-the-modules) |
| The plan is not in Planner > My plans | [Open the link the script printed, once](docs/TROUBLESHOOTING.md#plan-not-in-my-plans) |
| Anything else | [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) lists every message |

## Repository layout

```text
M365_ImportPlannerPremium/
  Import-PlannerPremiumFromExcel.ps1   The script (Get-Help ./Import-PlannerPremiumFromExcel.ps1 -Full)
  templates/PlannerImportTemplate.xlsx Blank template with instructions, a sample sheet and drop-down lists
  examples/SampleProject.xlsx          A ready-to-run 12-task example (also .csv)
  docs/                                STEP-BY-STEP, PREREQUISITES, LICENSES-AND-ACCESS, SETUP, EXCEL-TEMPLATE-GUIDE,
                                       TROUBLESHOOTING, HOW-IT-WORKS, GLOSSARY, FAQ
  tests/                               Pester tests (offline)
  CHANGELOG.md, LICENSE (MIT)
```

## Sources

Every Microsoft fact used here comes from Microsoft Learn. The full list, with the date each page was checked, is in the `.NOTES` block of the script (`Get-Help ./Import-PlannerPremiumFromExcel.ps1 -Full`). Facts that were **observed in a live tenant** and are not on Learn are marked "observed" in the script and in [docs/HOW-IT-WORKS.md](docs/HOW-IT-WORKS.md#things-observed-in-a-live-tenant-not-documented-by-microsoft).

## Disclaimer

Provided as-is under the [MIT License](LICENSE). Try it first with the sample file and a plan you can delete, review the script before you run it, and keep `manifest.csv` until you are done. This project is not affiliated with Microsoft. Planner, Project and Dataverse are Microsoft trademarks.
