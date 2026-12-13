# Excel template guide: fill it in, column by column

**Applies to:** `templates/PlannerImportTemplate.xlsx` v1.0.0 · **Updated:** 2026-12-13

This page explains every column of the template: what to type, what is allowed, examples, and the mistakes people make. Read it once before you fill in your own file. You can check your file at any time, offline, with:

```powershell
./Import-PlannerPremiumFromExcel.ps1 -ExcelPath ./my-plan.xlsx
```

The check tells you the exact sheet, row and column of every problem, so you can fix and re-run as often as you like. **It never touches your tenant.**

## Contents

1. [The template at a glance](#1-the-template-at-a-glance)
2. [Golden rules](#2-golden-rules)
3. [Column by column](#3-column-by-column)
4. [How tasks, subtasks and summary tasks work](#4-tasks-subtasks-and-summary-tasks)
5. [How dates and time zones work](#5-dates-and-time-zones)
6. [Dependencies (Predecessors)](#6-dependencies-predecessors)
7. [Assignees](#7-assignees)
8. [Labels, goals and buckets](#8-labels-goals-and-buckets)
9. [A worked example](#9-a-worked-example)
10. [Limits](#10-limits)
11. [Common mistakes](#11-common-mistakes-and-how-to-fix-them)
12. [No Excel? Use a CSV file](#12-no-excel-use-a-csv-file)

## 1. The template at a glance

Open `templates/PlannerImportTemplate.xlsx`. Make a **copy** first (for example `my-plan.xlsx`) and keep the original untouched. It has four sheets:

| Sheet | What it is | Do you fill it in? |
| --- | --- | --- |
| **Instructions** | Short how-to and the column table | No. Read only. |
| **Tasks** | **Your data goes here.** Row 1 holds the column names; each row below is one task. | **Yes** |
| **Sample** | A filled example (12 tasks, 3 levels). Look at it, copy from it, do not rely on it. | No |
| **Buckets** | Optional list of bucket names, in the order you want them on the board | Optional |

The same 12 rows, ready to run, are in `examples/SampleProject.xlsx`.

> **Picture:** the Sample sheet of the template (rendered from the real file, made-up data).
>
> ![The Sample sheet of the template](images/template-sample-sheet.png)

The 15 columns, in order: `TaskId`, `ParentId`, `Title`, `Bucket`, `Labels`, `Goal`, `Priority`, `StartDate`, `FinishDate`, `DurationDays`, `EffortHours`, `Predecessors`, `AssigneeUPN`, `PercentComplete`, `Notes`. Only **TaskId** and **Title** are required (the template shows their headers in red).

## 2. Golden rules

1. **Do not rename, delete or re-order row 1.** The script finds columns by their header name. It is forgiving about capitals, spaces and underscores (`task id`, `TASK_ID` and `TaskId` all work), and it suggests the right name when it sees a typo ("Did you mean 'StartDate'?"). Extra columns of your own are ignored with a warning.
2. **One row = one task.** Blank rows are skipped.
3. **Every task needs a unique TaskId.** You choose the IDs. They only exist inside this file (to link parents and dependencies). They are **not** shown in Planner.
4. **Keep the sheet named `Tasks`** (and the optional one `Buckets`). If your sheet has another name, pass `-WorksheetName 'YourName'`.
5. **Save as `.xlsx`** (Excel Workbook). **Close the file in Excel** before you run the script, otherwise Windows may lock it ("Could not open ...").
6. **If you use formulas**, save the file in Excel first: the script reads the saved result of a formula, not the formula.
7. **Use a dot as the decimal separator in text** (`2.5`), even if your computer uses a comma. Real number cells are fine as they are.
8. **Straight quotes only.** Do not paste text from Word with curly quotes into the TaskId or Predecessors columns.

## 3. Column by column

Legend: **R** = required, **O** = optional.

### TaskId (R)

* **What:** the name you give the row so other rows can refer to it.
* **Allowed:** any text without `;` `,` `|` or `>`. Numbers, letters, dots and dashes are all fine: `1`, `1.1`, `T-001`, `design_03`. Must be **unique** in the sheet.
* **Examples:** `1` `1.1` `1.2` `2` `2.1` (an outline style, easy to read); or `A` `B` `C`.
* **Common mistake:** Excel turns `1.10` into the number `1.1` when the column is not formatted as Text, so "1.10" silently becomes a duplicate of "1.1". **Keep the column formatted as Text** (the template already does).
* **Errors you may see:** "TaskId is empty", "TaskId '1.1' is used twice", "TaskId contains one of ; , | >".

### ParentId (O)

* **What:** the TaskId of the task this row sits **under**. Leave blank for a top-level task.
* **Allowed:** an existing TaskId from the same sheet. Up to **10 levels**. A task that has children becomes a **summary task**.
* **Examples:** row `1.1` has ParentId `1`. Row `1.1.1` has ParentId `1.1`.
* **Common mistakes:** a parent that does not exist ("parent 'X' of task 'Y' does not exist in the TaskId column"), a task that is its own parent, a loop (A under B under A), or more than 10 levels.
* The parent row can be **anywhere** in the sheet, even below its children. The script sorts it out.

### Title (R)

* **What:** the task name you see in Planner.
* **Allowed:** any text. There is a length limit set by your environment; the script reads it and tells you if a title is too long ("Title of 'T7' has 270 characters; this environment allows ...").

### Bucket (O)

* **What:** the bucket (board column) the task appears in.
* **Allowed:** text. If the **Buckets** sheet lists names, every Bucket you use must be on that list, spelled the same (**capitals matter**: `Build` and `build` are different).
* **If blank:** the task uses its parent's bucket; a top-level task with no bucket goes into the **first** bucket.
* **Example:** `Plan`, `Build`, `Launch`.

### Labels (O)

* **What:** coloured tags on a task.
* **Allowed:** one or more names separated by semicolons: `Design; Milestone`. (A comma also separates names, so a label name **cannot contain a comma**.)
* **How it works:** every new plan comes with 25 built-in, unnamed label slots (observed in our tests; the colours are fixed by Planner). The script **gives your names to the first free slots**. You cannot choose colours from the file.
* **Limit:** at most **25 different label names** per plan. More gives "The plan has no unused label left for '...'".

### Goal (O)

* **What:** the goal a task contributes to (Planner's "Goals" view).
* **Allowed:** **one** goal name per task. At most **10 goals** per plan.
* **Not allowed:** goals on a task that has subtasks (a summary task). Put the goal on its subtasks instead.
* **Example:** `Launch on time`.

### Priority (O)

* **What:** task priority.
* **Allowed:** exactly one of **Urgent**, **Important**, **Medium**, **Low** (not case-sensitive). The drop-down list in the template offers them. **Do not type numbers.** (Behind the scenes Dataverse stores 1, 3, 5 and 9; the script converts for you.)
* **Blank:** leaves Planner's default.
* **Mistake:** "High", "1" or "P1" give "'High' is not a priority. Use Urgent, Important, Medium or Low."

### StartDate and FinishDate (O)

* **What:** when the task starts and ends.
* **Allowed:** a real **Excel date cell**, or text exactly in the form `yyyy-MM-dd` (for example `2027-01-31`). Dates between 2000-01-01 and 2149-12-31.
* **Rules:** FinishDate may not be before StartDate. No time of day: the script adds the working hours.
* **Mistakes:**
  * Typing `31/01/2027` **as text** (the cell is left-aligned and is not formatted as a date). Excel's own date cells are fine in any display format. If in doubt, retype it in the form `2027-01-31`.
  * Mixing a day-first and a month-first computer: if Excel shows `01/02/2027` be sure it really means the date you intend, or use the `yyyy-MM-dd` form.
* **Blank:** the task gets no dates from the file and Planner schedules it itself. A warning counts these.
* More in [Dates and time zones](#5-dates-and-time-zones).

### DurationDays (O)

* **What:** how many **working days** the task takes.
* **Allowed:** a number 0 or more (decimals such as `0.5` are accepted). **Only on tasks without subtasks.** Up to 1,250 days.
* **Example:** `5` for a one-week task.
* **Tip:** give **either** StartDate + FinishDate **or** StartDate + DurationDays; if you give all three they should agree. Planner calculates its own schedule and may move tasks to respect dependencies and the plan's working calendar ([see below](#5-dates-and-time-zones)).

### EffortHours (O)

* **What:** the work in **hours** (not days).
* **Allowed:** number 0 or more, on tasks without subtasks only.
* **Example:** `16` = two 8-hour days.

### Predecessors (O)

* **What:** the tasks that must **finish before this one can start** (finish-to-start).
* **Allowed:** TaskIds separated by semicolons: `1.1; 1.2`.
* **Not possible:** other dependency types (start-to-start, etc.), a task depending on itself, loops (A waits for B, B waits for A), links to or from a summary task (they are skipped with a warning; link the subtasks instead).
* **Limits:** 20 links per task, 2,000 per plan.
* More in [Dependencies](#6-dependencies-predecessors).

### AssigneeUPN (O)

* **What:** who the task is assigned to.
* **Allowed:** the person's **sign-in name (UPN)**, which usually looks like their email address: `adele.vance@contoso.com`. Several people: separate with semicolons. At most 20 per task and 300 different people per plan.
* **Not allowed:** display names ("Adele Vance"), groups, shared mailboxes.
* **If the person cannot be found** in the environment, the task stays unassigned and the script **warns** (it does not stop). Use [CheckSetup](STEP-BY-STEP.md#part-8-sign-in-and-check-your-setup) with `-ExcelPath` to find out in advance.
* More in [Assignees](#7-assignees).

### PercentComplete (O)

* **What:** progress.
* **Allowed:** a **whole number from 0 to 100**, tasks without subtasks only.
* **Mistake:** typing `0.5` for "half". The column is 0 to 100, so `0.5` means one half of one percent. The script warns ("looks like a fraction"). Type `50`. A cell formatted as percent in Excel (shows `50%`) holds `0.5`: either format the column as a plain number, or type the number `50`.

### Notes (O)

* **What:** the task's notes (description).
* **Allowed:** plain text. Line breaks inside the cell (Alt+Enter in Excel) are kept. Characters such as `<` are escaped for you, so notes such as "<Area> to confirm" survive.
* **Not supported:** bold, links that become clickable, pictures, checklists.

## 4. Tasks, subtasks and summary tasks

A task that has at least one child is a **summary task** (a heading). Planner calculates its dates, duration, effort and progress **from its subtasks**. So on a summary task:

* **DurationDays, EffortHours and PercentComplete are ignored** (a warning lists them).
* **Goal is an error** (put goals on the subtasks).
* **Predecessors to or from it are skipped** (link subtasks).
* StartDate and FinishDate on a summary task are accepted, but Planner will recalculate them from its children.

A task without children is a normal task and can use every column.

Example outline (ParentId in the second column):

```text
TaskId  ParentId  Title
1                 Plan the relaunch           <- summary task (has children)
1.1     1         Kick-off meeting            <- task
1.2     1         Gather requirements         <- task
2                 Build the site              <- summary task
2.1     2         Design mockups              <- task
```

## 5. Dates and time zones

Excel dates have **no time and no time zone**. Planner needs both. This is what the script does:

1. It reads the date as a **calendar day**, for example 2027-01-11.
2. It adds a **start-of-day time** to start dates and an **end-of-day time** to finish dates (defaults 08:00 and 17:00, change with `-WorkDayStart` and `-WorkDayEnd`).
3. It interprets that local time in your **time zone** (`-TimeZoneId`; default: the computer's time zone) and sends it to Dataverse as UTC.
4. **Then, in a live plan, the script reads the new plan's own working calendar** (in our tests every new plan had the "Default Work Template": UTC, 09:00 to 17:00, Monday to Friday) and uses **that calendar** instead, so a one-day task stays one day long. The script prints "Plan working calendar: ..." when it does.

What you may notice in Planner:

* Planner follows the plan calendar, so tasks starting or ending on a **weekend** may move to a working day.
* **Dependencies push tasks.** If task B must wait for task A, Planner may move B later than the date in your file. That is Planner doing its job. `Verify` reports these as "date differences" (a warning, not an error).
* Dates can display one day off for people in a time zone far from the plan's calendar. Check one or two tasks in Planner after the import before you trust all of them.

## 6. Dependencies (Predecessors)

* Only **finish-to-start** links are created: "B starts after A finishes".
* Write the **predecessor's TaskId** in the **dependent** task's row. In the sample, row `1.2` has `1.1` in Predecessors: "Gather requirements starts after Kick-off meeting finishes".
* Planner may reschedule the dependent task. Give it a StartDate that is after its predecessor's FinishDate to avoid surprises.
* The script checks for loops before it sends anything and names the TaskIds involved.

## 7. Assignees

For every sign-in name in the file the script looks up a user and a "bookable resource" in the environment. Exactly one of each must exist and the user must be enabled. Otherwise: warning, task stays unassigned, everything else is imported.

Typical reasons a person cannot be found:

* A typo in the sign-in name, or an email address that differs from the sign-in name (UPN). Look the UPN up in the Microsoft 365 admin center or Entra admin center > Users.
* The person is outside your organisation (guest accounts are not supported).
* The person has no record in that Dataverse environment yet.
* The account is disabled.

Fix: correct the name, or assign those tasks in Planner by hand after the import.

## 8. Labels, goals and buckets

| | Where it is defined | Limit |
| --- | --- | --- |
| **Buckets** | The **Buckets** sheet (optional), or the first appearance order of the Bucket column | No stated limit; keep it reasonable |
| **Labels** | The Labels column | 25 names per plan |
| **Goals** | The Goal column | 10 per plan, one per task, never on summary tasks |

Bucket order: if you fill the **Buckets** sheet, buckets appear on the board in the order of that list (one name per row, column `BucketName`). If you leave the sheet empty (or delete it), buckets are created in the order they first appear in the Tasks sheet.

Planner's new plan starts with one default bucket; the script renames it to your first bucket instead of leaving an empty extra one. (On `Undo` the script renames it back.)

## 9. A worked example

The first rows of `examples/SampleProject.xlsx` (the full file has 12 tasks):

| TaskId | ParentId | Title | Bucket | Labels | Goal | Priority | StartDate | FinishDate | DurationDays | EffortHours | Predecessors | AssigneeUPN | PercentComplete |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 1 |  | Plan the relaunch | Plan |  |  | Important | 2027-01-11 | 2027-01-15 |  |  |  |  |  |
| 1.1 | 1 | Kick-off meeting | Plan | Milestone |  | Important | 2027-01-11 | 2027-01-11 | 1 | 2 |  | adele.vance@contoso.com | 100 |
| 1.2 | 1 | Gather requirements | Plan |  |  | Medium | 2027-01-12 | 2027-01-15 | 4 | 12 | 1.1 | adele.vance@contoso.com | 0 |
| 2 |  | Build the site | Build |  |  |  | 2027-01-18 | 2027-02-05 |  |  |  |  |  |
| 2.1 | 2 | Design mockups | Build | Design | Launch on time | Important | 2027-01-18 | 2027-01-22 | 5 | 16 | 1.2 | alex.wilber@contoso.com | 0 |

Reading it: task **1** is a summary task with two subtasks (**1.1**, **1.2**). Task **1.2** cannot start until **1.1** finishes. Task **2.1** waits for **1.2**, carries the label "Design" and the goal "Launch on time", and is assigned to Alex.

## 10. Limits

From Microsoft Learn ([Project for the web limits and boundaries](https://learn.microsoft.com/en-us/project-for-the-web/project-for-the-web-limits-and-boundaries), checked 2026-12-11). The script checks them for you before it sends anything.

| Limit | Value |
| --- | --- |
| Tasks per plan | 3,000 |
| Hierarchy levels | 10 |
| Dependency links per plan | 2,000 |
| Links per task (predecessors plus successors) | 20 |
| Goals per plan | 10 |
| Resources (assignees) per plan | 300 |
| Resources per task | 20 |
| Longest task without subtasks | 1,250 days |
| Longest plan | 3,650 days |
| Date range | 2000-01-01 to 2149-12-31 |
| Label names per plan | 25 (observed: the number of built-in labels) |

## 11. Common mistakes (and how to fix them)

| What happened | What you see | Fix |
| --- | --- | --- |
| Excel converted `1.10` to `1.1` | "TaskId '1.1' is used twice" | Format the TaskId column as **Text**, retype the IDs |
| Header row deleted or moved down | "required column 'TaskId' is missing. Row 1 must hold the template column names" | Put the headers back in row 1 |
| Typo in a header | Warning "column 'Satrt Date' is not a template column and is ignored. Did you mean 'StartDate'?" | Fix the header text |
| Priority typed as High, 1, or P1 | "'High' is not a priority" | Urgent, Important, Medium or Low |
| Date typed as text like `31/01/27` | "'31/01/27' is not a date" | Use a real date cell or `2027-01-31` |
| FinishDate before StartDate | "FinishDate ... is before StartDate" | Swap or correct them |
| PercentComplete typed as `0.5` | Warning "looks like a fraction" | Type `50` |
| Bucket spelled differently from the Buckets sheet | "bucket 'build' is not listed on the Buckets sheet" | Match spelling and capitals, or add it to the sheet |
| Two goals in one cell | "a task can be linked to only one goal" | One goal per task; use labels for more tags |
| Goal on a summary task | "is a summary task ... refuses goal links" | Move the goal to the subtasks |
| Predecessor that does not exist | "predecessor 'X' ... does not exist in the TaskId column" | Fix the TaskId |
| Circular dependency | "Predecessors form a circular dependency: A -> B -> A" | Remove one link |
| Display name in AssigneeUPN | "'Adele Vance' is not a sign-in name (UPN)" | Use `adele.vance@contoso.com` |
| File open in Excel | "Could not open ... If it is open in Excel, close it" | Close it |

Every message is explained in [TROUBLESHOOTING.md](TROUBLESHOOTING.md#validation-errors).

## 12. No Excel? Use a CSV file

If the ImportExcel module cannot be installed, open the template in Excel, Google Sheets or LibreOffice, select the **Tasks** sheet and export it as **CSV UTF-8** (Excel: **File > Save As > CSV UTF-8 (Comma delimited)**). Then pass the `.csv` file to `-ExcelPath`. Rules for CSV:

* Row 1 must hold the column names; the same columns, the same rules.
* **Dates must be written as `yyyy-MM-dd`** (there are no date cells in a CSV).
* The file must be **UTF-8** so accents survive.
* There is no Buckets sheet in a CSV; buckets come from the Bucket column in order of first appearance.
* The list separator must be a comma. If your computer uses semicolons for CSV (common with a decimal comma), re-export or edit the file.
