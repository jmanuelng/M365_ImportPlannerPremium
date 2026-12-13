# How it works

**For:** curious readers, reviewers and maintainers · **Updated:** 2026-12-13

You do not need to read this to use the tool. It explains what the script does under the hood, in what order, why, and which facts come from Microsoft and which were observed in a live tenant.

## The big picture

![How it works](images/how-it-works.png)

*Diagram, not a screenshot.*

1. **Read and check your file offline** (headers, types, hierarchy, loops, limits). Nothing leaves your computer.
2. **Sign in as you** (Azure PowerShell, or your own app registration) and get a Dataverse token that stays in memory.
3. **Read the environment's table definitions** so column names and option values are discovered, not assumed.
4. **Create the plan**, then add the people, then **send operation sets** in a fixed order.
5. **Write down every created item** in `manifest.csv` after every batch.

## Why Dataverse and not Microsoft Graph

Premium plans are stored in Dataverse as `msdyn_project` rows. The Microsoft Graph Planner API reaches only basic plans. Microsoft's documented way to create and change premium plans in code is the **Project schedule API**. These are the calls used:

| Call | Used for | Microsoft Learn |
| --- | --- | --- |
| `msdyn_CreateProjectV1` | Create the plan | [Project schedule API](https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/schedule-api-preview) |
| `msdyn_CreateTeamMemberV1` | Add the people who will be assigned | same |
| `msdyn_ExecuteOperationSetV3` | Create, update and delete tasks, buckets, goals, assignments, dependencies, labels and links, in batches | [Scheduling APIs, v3](https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/scheduling-apis-powerautomate-v3) |

Microsoft documents that only a user with a **Project licence** can use these APIs; application users, system users and integration users are refused. So the script always acts as a signed-in person.

## Operation sets

An **operation set** is a group of up to 200 operations that Microsoft processes as one transaction: all of it is saved, or none of it. The script uses at most **100** per set. Microsoft also limits each user to **10 open operation sets** ([performance guidance](https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/project-schedule-api-performance)); the script sends one at a time and waits for it to complete.

Order of the batches in an Import (and why):

| # | Batch | What | Why this position |
| --- | --- | --- | --- |
| 1 | containers | Buckets (the plan's first bucket is renamed), goals, plan start | Tasks need buckets to sit in |
| 2 | task | Tasks, parents first | A subtask needs its parent to exist |
| 3 | assignment | One assignment per person per task | Needs tasks and team members |
| 4 | taskfix | Effort and duration are sent again | Observed: assigning people changes effort and duration, so they are re-sent after assignment |
| 5 | taskgoal | Task-to-goal links | Needs tasks and goals |
| 6 | schedfix | Start and finish dates are repaired | Observed: dates must be set **before** dependencies exist, otherwise the scheduling engine drops links |
| 7 | dependency | Finish-to-start links | After the dates are right |
| 8 | labels, tasklabel | Label names, then task-label links | Last, and resumable on its own |

## The manifest

`manifest.csv` has one row per thing the script created or changed:

| Column | Meaning |
| --- | --- |
| `key` | Your TaskId, bucket, label or goal name, or the plan name |
| `kind` | `project`, `task`, `bucket`, `bucketrename`, `goal`, `label`, `assignment`, `taskgoal`, `tasklabel`, `dependency`, `taskfix`, `schedfix`, `planstart`, `team` |
| `guid` | The id Dataverse knows it by |
| `entity` | The Dataverse table |
| `operationSet`, `batch` | Which batch created it |
| `oldValue` | What a renamed item was called before (so Undo can rename it back) |
| `level` | Outline level for tasks (Undo deletes the deepest first) |
| `utc` | When it was recorded |

It is written **after every batch**, which is why a stopped run can resume, and why Undo can remove exactly what was created and nothing else.

## Resume, Verify and Undo

* **Resume:** when `OutputFolder` already has a manifest, Import reads it, skips every item already recorded and continues. Operation sets are never sent twice: if a request times out, the script looks for the set Microsoft already created instead of resending.
* **Verify:** reads the plan back and compares it with your file: plan name, task count, and for every task its title, bucket, start, finish, priority, parent, effort, duration, percent complete and notes; plus the number of dependencies and of assignments created by this tool. Date differences are reported separately as warnings, because Planner reschedules. **Verify does not check goals, labels or label and goal links**; look at those in Planner.
* **Undo:** deletes in reverse dependency order and renames back. It only deletes ids found in the manifest **and** still present in the plan.

## Throttling and timeouts

Dataverse limits how fast one user can send requests ([service protection limits](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/api-limits)). On HTTP 408, 429, 500, 502, 503 or 504 the script retries up to 6 times, waits for Microsoft's `Retry-After` when given, and otherwise waits with exponential back-off plus a little random jitter. Other errors (400, 401, 403, 404) stop at once with a hint.

## Security design

* **Delegated only.** No client secret, no certificate, no application user.
* **No password handling.** The script never sees your password; sign-in happens on Microsoft's page. With `-AuthMode App` it uses authorization code + PKCE on `http://localhost` (or device code); with Azure PowerShell it uses `Get-AzAccessToken`.
* **No tokens in files.** The script does not write tokens to disk or to the log. (Azure PowerShell manages its own sign-in session; `Disconnect-AzAccount` removes it.)
* **Writes need confirmation.** `ConfirmImpact = High`, so PowerShell asks before each write unless you answer **A** or pass `-Confirm:$false`.
* **Never touches existing plans.** Import refuses a plan name that already exists; Undo only deletes ids in its own manifest.
* **Local files may contain your data.** The output folder is ignored by `.gitignore`; keep it private.

## Things observed in a live tenant (not documented by Microsoft)

These facts came from running the script against a real tenant on 2026-12-12 and 13. They are not on Microsoft Learn. They may change; treat them as observations.

| Observation | Effect on the tool |
| --- | --- |
| The GUID you pass in `msdyn_CreateProjectV1` becomes the plan's id | The script chooses the id, so it can resume without searching |
| The creator becomes owner and project manager and is added to the team automatically | The script does not add you again |
| A new plan already has 25 blank labels | Label names are given to free slots; limit 25 names. (Learn says labels appear when a project is first opened; the script still handles that case.) |
| Priority values 1, 3, 5 and 9 are accepted (Urgent, Important, Medium, Low) | The script maps the words to these numbers |
| A new plan's working calendar is "Default Work Template": UTC, 09:00 to 17:00, Monday to Friday | Dates are sent in the plan's own calendar so a one-day task stays one day |
| Renaming a label to `null` is ignored; an empty string clears it | Undo sends an empty string |
| The label-link table has no project column | Links are found through the plan's tasks |
| A new plan was not listed in Planner > My plans until it was opened once through its direct link; it then showed Privacy "Only you" | The script prints the link and asks you to open it once |
| After the plan is deleted in Planner, the Dataverse plan record, its child rows and its operation-set history are gone. A small orphan calendar row may remain. | Nothing to do; harmless |
| The direct link format is `https://planner.cloud.microsoft/webui/premiumplan/<plan id>/org/<organization id>?tid=<tenant id>` | Printed after the import |

## Limits the script enforces before it sends anything

3,000 tasks, 10 levels, 2,000 links per plan, 20 links per task, 10 goals, 300 resources per plan, 20 per task, 1,250 days for a task without subtasks, 3,650 days for a plan, dates 2000-01-01 to 2149-12-31, 25 label names (observed). Source: [Project for the web limits and boundaries](https://learn.microsoft.com/en-us/project-for-the-web/project-for-the-web-limits-and-boundaries).

## Credits and sources

The batching, manifest, resume, metadata lookups and operation-set polling are adapted from earlier private load scripts by the author ("adapt and adopt"). Every Microsoft source used is listed in the `.NOTES` block of the script. Run `Get-Help ./Import-PlannerPremiumFromExcel.ps1 -Full` to read it.
