# Step by step: from your Excel file to a Planner premium plan

**For:** people who have never used PowerShell · **Applies to:** Planner premium plans · **Updated:** 2026-12-13 · **Time:** about 60 to 90 minutes the first time (most of it is one-time setup); later imports take 5 to 20 minutes.

This guide takes you from "I have an Excel list of tasks" to "the plan is in Planner", one small step at a time. You do **not** need anyone's help, and you do not need to understand PowerShell. You only need to copy, paste and press Enter, and to read what comes back.

## How to use this guide

* **Do the parts in order.** Each part ends with "You are done with this part when...". If you are not done, stop and fix it before you go on.
* **Gray boxes are commands.** Copy the whole box, paste it into the PowerShell window, press **Enter**.
  * Each command is **one line**, even if your screen wraps it. Do not add line breaks.
  * Words in `<angle brackets>` are placeholders: replace them, **including the brackets**, with your own value.
* **"Expected output"** shows what you should see. Yours will differ in names and numbers; the shape should be the same. A line starting with **[OK]** is good, **[WARN]** is worth reading, **[ERROR]** means it stopped.
* **If you see anything else,** look it up in [TROUBLESHOOTING.md](TROUBLESHOOTING.md). Every message the script can print is there.
* **Nothing here changes your tenant until [Part 9](#part-9-the-real-import).** Parts 1 to 8 only read.
* **Words you do not know** are in the [glossary](GLOSSARY.md).

## What you will end up with

A **new** premium plan in Planner with your buckets, tasks, subtasks, dates, owners, labels, goals and dependencies. Your Excel file is not changed, and **no existing plan is touched**.

## Contents

* [Part 1: Check you can do this](#part-1-check-you-can-do-this)
* [Part 2: Install PowerShell 7 and open it](#part-2-install-powershell-7-and-open-it)
* [Part 3: Install the two modules](#part-3-install-the-two-modules)
* [Part 4: Download the tool](#part-4-download-the-tool)
* [Part 5: Find your environment URL](#part-5-find-your-environment-url)
* [Part 6: Prepare your Excel file and check it](#part-6-prepare-your-excel-file-and-check-it)
* [Part 7: Preview the import (dry run)](#part-7-preview-the-import-dry-run)
* [Part 8: Sign in and check your setup](#part-8-sign-in-and-check-your-setup)
* [Part 9: The real import](#part-9-the-real-import)
* [Part 10: Verify and look at the plan](#part-10-verify-and-look-at-the-plan)
* [Part 11: Undo and start over](#part-11-undo-and-start-over)
* [Part 12: Tidy up](#part-12-tidy-up)
* [Cheat sheet: all commands](#cheat-sheet-all-commands)

---

## Part 1: Check you can do this

Four quick checks. Details are in [LICENSES-AND-ACCESS.md](LICENSES-AND-ACCESS.md).

1. **Licence.** Your work account needs **Planner Plan 1**, **Planner and Project Plan 3** (or Plan 5). Basic Planner is not enough. If you can create **premium** plans in Planner today, you have it. If not, ask your IT administrator.
2. **Access.** Premium plans live in a Dataverse environment. For most organisations this is the **Default environment** and every user already has access.
3. **A computer where you may install software** (or ask IT to install PowerShell 7 for you).
4. **Your Excel list.** It does not have to be in the template format yet; [Part 6](#part-6-prepare-your-excel-file-and-check-it) shows how to move it.

**You are done with this part when** you believe you have a licence and a work account you can sign in with. If unsure, continue; Part 8 will tell you.

## Part 2: Install PowerShell 7 and open it

Why: the script needs **PowerShell 7.4 or later**. The blue "Windows PowerShell" that comes with Windows is version 5.1 and **will not work**. Full explanation: [PREREQUISITES.md](PREREQUISITES.md#powershell-7-and-why-not-windows-powershell-51).

**Windows:** open Start, type `cmd`, press Enter, and run:

```text
winget install --id Microsoft.PowerShell --source winget
```

**macOS (Homebrew):** `brew install --cask powershell`. **Linux:** see [Microsoft's page](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-linux).

Then **open PowerShell 7**: Start menu > type **PowerShell 7** > Enter (Windows), or type `pwsh` in Terminal (macOS/Linux).

> **Picture:** a PowerShell 7 window. `$PSVersionTable.PSVersion` shows Major 7 (here 7.6.7). Your version number may be different: any PowerShell 7.4 or later works. The window does not need to be opened as administrator.
>
> ![PowerShell 7 window showing PSVersion 7.6.7](images/powershell7-version.png)

Check the version:

```powershell
$PSVersionTable.PSVersion
```

Expected output (the numbers may be higher):

```text
Major  Minor  Patch  PreReleaseLabel BuildLabel
-----  -----  -----  --------------- ----------
7      4      6
```

**Windows only: allow scripts for your account** (one time, no administrator needed):

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

Type **Y** and Enter if asked. (What this does, and what to do if your company blocks it: [PREREQUISITES.md](PREREQUISITES.md#execution-policy-windows-only).)

**You are done with this part when** `$PSVersionTable.PSVersion` shows Major **7** and Minor **4 or higher**.

## Part 3: Install the two modules

A module is an add-on. You need two, both free from the PowerShell Gallery: **ImportExcel** (reads your .xlsx file) and **Az.Accounts** (signs you in).

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

If PowerShell asks about the **NuGet provider** or an **untrusted repository**, type **Y** and Enter. (Why it asks: [PREREQUISITES.md](PREREQUISITES.md#install-the-modules).)

```powershell
Install-Module Az.Accounts -Scope CurrentUser
```

Check both are there:

```powershell
Get-Module -ListAvailable ImportExcel, Az.Accounts | Select-Object Name, Version
```

Expected output:

```text
Name         Version
----         -------
Az.Accounts  5.5.5
ImportExcel  7.8.10
```

**You are done with this part when** both names appear with a version number.

## Part 4: Download the tool

1. In a browser open **https://github.com/jmanuelng/M365_ImportPlannerPremium**.
2. Select the green **Code** button > **Download ZIP**.
3. In **File Explorer** open **Downloads**, right-click the ZIP > **Extract All...** > extract to `C:\Tools`.

> **Picture:** the repository page on GitHub with the green **Code** menu open. Click the green **Code** button, then **Download ZIP**. Then unblock and extract the file, as described below.
>
> ![GitHub repository page with the Code menu open on Download ZIP](images/github-download-zip.png)

Now move PowerShell into that folder and remove the "downloaded from the internet" mark from the files. **Use the folder where you extracted it.**

```powershell
Set-Location 'C:\Tools\M365_ImportPlannerPremium-main'
```

```powershell
Get-ChildItem -Recurse | Unblock-File
```

(The second command prints nothing when it works.) Check you are in the right place:

```powershell
Get-ChildItem
```

You should see the files `Import-PlannerPremiumFromExcel.ps1`, `README.md` and the folders `docs`, `examples`, `templates`, `tests`. Run the script with no options to prove PowerShell can start it:

```powershell
./Import-PlannerPremiumFromExcel.ps1
```

Expected output: a banner beginning `Import-PlannerPremiumFromExcel - load an Excel task list into a NEW Planner premium plan, as you.` It does nothing else.

**You are done with this part when** you see that banner. If you get red text instead, see [PowerShell and Windows errors](TROUBLESHOOTING.md#powershell-and-windows).

> **Keep this window open and stay in this folder** for the rest of the guide. If you close it, repeat only the `Set-Location` command.

## Part 5: Find your environment URL

The script must know **which Dataverse environment** holds your plans. You need its URL. Follow [LICENSES-AND-ACCESS.md: find the environment URL](LICENSES-AND-ACCESS.md#find-the-environment-url-what-to-pass-as--orgurl). In short:

1. Go to **https://make.powerapps.com**, sign in with your work account.
2. Top right: check the environment (usually "<your organisation> (default)").
3. Gear icon (top right) > **Developer resources** > **Web API endpoint**.
4. Remove `/api/data/v9.2` **and** the `.api` in the host name. `https://contoso.api.crm2.dynamics.com/api/data/v9.2` becomes `https://contoso.crm2.dynamics.com` (see [which one the script wants](LICENSES-AND-ACCESS.md#environment-url-or-web-api-endpoint-which-one-does-the-script-want)).

Save your values in PowerShell **variables** so you do not retype them. A variable is a name that remembers a value until you close the window. Put **your own** values between the quotes:

```powershell
$org  = 'https://contoso.crm.dynamics.com'
```

Also set the name of the new plan, the Excel file you will use, and a folder for this run's logs and records. For now use the sample file:

```powershell
$plan = 'Website relaunch'
$file = './examples/SampleProject.xlsx'
$run  = './run1'
```

Check what you saved:

```powershell
$org; $plan; $file; $run
```

**You are done with this part when** the four values print back correctly and `$org` ends in `dynamics.com` with nothing after it.

## Part 6: Prepare your Excel file and check it

### 6a. First, try the **sample** file

This confirms everything works before your real data is involved. It does **not** touch your tenant (it never goes online):

```powershell
./Import-PlannerPremiumFromExcel.ps1 -ExcelPath $file
```

Expected output:

```text
[INFO] Import-PlannerPremiumFromExcel 1.0.0 Mode=Validate DryRun=False WhatIf=False Auth=AzPowerShell/Browser Output=./planner_import_20270111_093000
[OK]   File OK: 12 tasks (4 summary, 8 subtasks without children, 3 levels), 3 buckets, 3 labels (6 links), 2 goals (6 links), 2 assignees (8 assignments), 9 dependencies, 0 warning(s).
[INFO] Validation only: nothing was sent. Next: add -Mode Import -PlanName <name> -DryRun to preview the payloads.
```

(On Linux you may also see a yellow `ImportExcel Module Cannot Autosize` warning. Ignore it.) This created a folder named `planner_import_<date>` with a log; you can delete it.

> **Picture:** the real output of that command, rendered as an image.
>
> ![Output of the validate step](images/terminal-validate.png)

### 6b. Put **your** tasks into the template

1. Open `templates/PlannerImportTemplate.xlsx` in Excel. **Save a copy** as, for example, `my-plan.xlsx` in the same folder. Never edit the original template.
2. Read the **Instructions** sheet, then look at the **Sample** sheet.
3. Fill the **Tasks** sheet, one row per task. **Only TaskId and Title are required.**
4. Optional: list your bucket names on the **Buckets** sheet, in the order you want.
5. **Save. Close Excel.**

How to fill each column, with allowed values, examples and the mistakes people make: **[EXCEL-TEMPLATE-GUIDE.md](EXCEL-TEMPLATE-GUIDE.md)**. Read it before filling in dates, dependencies and assignees.

Start small: put **five to ten tasks** in first, run the check, and only then paste in the rest.

### 6c. Check your file

Point `$file` at your file and run the check again:

```powershell
$file = './my-plan.xlsx'
./Import-PlannerPremiumFromExcel.ps1 -ExcelPath $file
```

* **[OK] File OK: ...** and 0 errors: go on.
* **[ERROR]** lines: each says the sheet, row and column and how to fix it, for example `Tasks!G7: 'High' is not a priority. Use Urgent, Important, Medium or Low.` Fix them in Excel, save, close, run again. Repeat until it says OK. The meaning of every message: [Validation errors](TROUBLESHOOTING.md#validation-errors).
* **[WARN]** lines do not stop anything. Read them: they usually say a value will be ignored.

**You are done with this part when** the check says `File OK` and the counts match what you expect (number of tasks, assignees, dependencies).

## Part 7: Preview the import (dry run)

A **dry run** builds every request the import would send, saves them to disk, and prints a summary. It **does not sign in and does not use the internet**.

```powershell
./Import-PlannerPremiumFromExcel.ps1 -Mode Import -ExcelPath $file -PlanName $plan -DryRun -OutputFolder ./dry1
```

Expected output (sample file):

```text
[OK]   File OK: 12 tasks (4 summary, 8 subtasks without children, 3 levels), 3 buckets, 3 labels (6 links), 2 goals (6 links), 2 assignees (8 assignments), 9 dependencies, 0 warning(s).
[INFO] Dates are read as America/Chicago, work day 08:00-17:00.
[INFO] Batch 2: Containers (4 create, 2 update, 0 delete)
[INFO] Batch 3: Import-task-3 (12 create, 0 update, 0 delete)
[INFO] Batch 4: Import-assignment-4 (8 create, 0 update, 0 delete)
...
[OK]   DRY RUN finished. Nothing was sent. Would create: 1 plan, 2 team members, 2 buckets (+1 renamed), 2 goals, 12 tasks, 8 assignments, ...
```

How to read it: each **Batch** is one group of changes that Microsoft will process in one go (at most 100 changes each). More tasks means more batches. The folder `./dry1/dryrun/` now holds those requests as text files if you are curious. The time zone line shows the zone used for your dates; if it is wrong, add `-TimeZoneId 'America/Bogota'` (or your zone) to this and to the real command.

> **Picture:** the real output of the dry run.
>
> ![Output of the dry run](images/terminal-dryrun.png)

**You are done with this part when** the dry run finishes with `DRY RUN finished. Nothing was sent.` and the numbers match your file.

## Part 8: Sign in and check your setup

**First sign-in.** This opens your browser once. If you use more than one Microsoft account, use a **private/InPrivate window** (copy the address if needed) so the right account is picked.

Replace the tenant with your own tenant domain or ID (Microsoft Entra admin center > Overview > Tenant ID). If you only belong to one tenant you may leave `-Tenant ...` out:

```powershell
Connect-AzAccount -Tenant 'contoso.onmicrosoft.com' -SkipContextPopulation
```

A browser window opens: choose your work account, approve **MFA** on your phone if asked, and wait for the message that you have signed in. **Never share a sign-in code with anyone.**

**A passkey prompt may appear first.** If your account has a passkey, Microsoft can offer it before anything else (a security key, Windows Hello or a phone). Use it if it works for you. If it does not (for example you are on a phone and the prompt is on another computer), choose a link such as **Use my password** or **Other ways to sign in** (the wording varies) and pick your usual method, for example the Authenticator app number. Any method your organisation allows is fine; the script only needs the sign-in to finish. See also [Sign-in errors](TROUBLESHOOTING.md#sign-in-errors).

The Microsoft sign-in page may show an account picker: choose your work account, or enter it if it is not listed.

Check who you are:

```powershell
Get-AzContext | Select-Object -ExpandProperty Account
```

**Now check your setup. This is read-only.** The script signs in with **Azure PowerShell by default**, so `-AuthMode AzPowerShell` can be left out; the guide keeps it so every command is explicit. The other sign-in, your own app registration (`-AuthMode App`), is [described in SETUP.md](SETUP.md) and is not live-tested. It signs in with that session, calls Dataverse and checks that everything the import needs is there:

```powershell
./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode AzPowerShell -OrgUrl $org -ExcelPath $file -PlanName $plan -OutputFolder $run
```

Expected output (names replaced):

```text
[INFO] Using the existing Azure PowerShell sign-in: adele.vance@contoso.com
[OK]   Dataverse environment reached: https://contoso.crm.dynamics.com (user id 00000000-...).
[OK]   Sign-in and Dataverse: PASS - WhoAmI user 00000000-... in https://contoso.crm.dynamics.com
[OK]   Project tables: PASS - msdyn_project and msdyn_projecttask exist (Planner premium is deployed).
[WARN] Security roles: WARN - Not assigned directly: Project Common. Needed in a non-default environment ...
[WARN] Licence: INFO - Not readable from Dataverse. You need Planner Plan 1 or Planner and Project Plan 3 ...
[OK]   Plan name: PASS - No plan named 'Website relaunch' is visible to you.
[OK]   File OK: 12 tasks (...)
[OK]   Assignee adele.vance@contoso.com: PASS - user and bookable resource found
[WARN] Assignee alex.wilber@contoso.com: WARN - users 0, bookable resources 0: tasks for this person would stay unassigned
[OK]   CheckSetup finished: 7 checks, 0 failed. Report: ./run1/setup_report.csv. Nothing was changed.
```

> **Picture:** CheckSetup output (values replaced with examples).
>
> ![Output of CheckSetup](images/terminal-checksetup.png)

What to look at:

| Line | Good | If not |
| --- | --- | --- |
| `Sign-in and Dataverse: PASS` | You can reach Dataverse | [Sign-in errors](TROUBLESHOOTING.md#sign-in-errors), [Dataverse errors](TROUBLESHOOTING.md#dataverse-errors) |
| `Project tables: PASS` | This is the right environment | Wrong `$org`: [find it again](LICENSES-AND-ACCESS.md#find-the-environment-url-what-to-pass-as--orgurl) |
| `Security roles: WARN` | **Fine in the Default environment.** In another environment ask your admin for Project User and Project Common | [Dataverse errors](TROUBLESHOOTING.md#dataverse-errors) |
| `Licence: INFO` | Always shown. A reminder, not a result. | The licence problem only shows at the first write |
| `Plan name: PASS` | The name is free | Pick another `$plan` |
| `Assignee ...: PASS` | The person will get their tasks | WARN: [assignments](TROUBLESHOOTING.md#assignments) |
| `CheckSetup finished: ... 0 failed` | Ready | Fix every FAIL first |

(The sample file's made-up people, such as `alex.wilber@contoso.com`, will show WARN in your tenant. That is expected for the sample.)

**You are done with this part when** CheckSetup says **0 failed**.

## Part 9: The real import

> **This is the first part that changes your tenant.** It creates **one new plan**. It will not touch any other plan. You can remove what it creates (see [Part 11](#part-11-undo-and-start-over)).

If you have been using the sample file and want to import your own file, set `$file` and `$plan` again (and choose a **new** `$run` folder name such as `./run2`: **a folder that already has a manifest means "resume"**):

```powershell
$file = './my-plan.xlsx'
$plan = 'My first imported plan'
$run  = './run2'
```

Then run:

```powershell
./Import-PlannerPremiumFromExcel.ps1 -Mode Import -AuthMode AzPowerShell -OrgUrl $org -ExcelPath $file -PlanName $plan -OutputFolder $run
```

### The confirmation question

Before the first write, PowerShell asks:

```text
Confirm
Are you sure you want to perform this action?
Performing the operation "Create plan (msdyn_CreateProjectV1)" on target "new plan 'Website relaunch' in https://contoso.crm.dynamics.com".
[Y] Yes  [A] Yes to All  [N] No  [L] No to All  [S] Suspend  [?] Help (default is "N"):
```

* Check the plan name and the URL.
* Type **A** and press Enter ("Yes to All") to let this run do its steps without asking again. (**Y** asks again before every batch; the default **N** stops safely.)

### What you will see while it runs

```text
[INFO] Dates are read as America/Chicago, work day 08:00-17:00.
[INFO] Using the existing Azure PowerShell sign-in: adele.vance@contoso.com
[OK]   Dataverse environment reached: https://contoso.crm.dynamics.com (user id 00000000-...).
[INFO] Plan working calendar: UTC, work day 09:00-17:00. Dates are sent in this calendar.
[INFO] Batch 1: Import-containers-1 (4 create, 2 update, 0 delete)
[OK]   Operation set 00000000-... completed.
[INFO] Sending 43 operations in batches of up to 100.
[INFO] Batch 2: Import-task-2 (12 create, 0 update, 0 delete)
[OK]   Operation set 00000000-... completed.
 ... one block per batch ...
[OK]   Import finished: 49 operations sent to plan 'Website relaunch'. Next: run the same command with -Mode Verify.

Open the plan 'Website relaunch' once with this link so it appears in Planner > My plans:
  https://planner.cloud.microsoft/webui/premiumplan/<plan id>/org/<organization id>?tid=<tenant id>
A new plan is private to the person who created it (Privacy "Only you") until it is shared.
```

> **Picture:** the real output of a live import of the 12-task sample into a new plan, values replaced. At the end it shows the link to open the plan and the note that a new plan is private (Privacy "Only you").
>
> ![Output of the import](images/terminal-import.png)

* **Each "Batch" takes seconds to a few minutes.** That is normal: Microsoft processes each one in the background and the script checks every 5 seconds.
* **Yellow `Retry N after HTTP 429` lines** mean Microsoft asked the script to slow down. It waits and retries by itself. Do nothing.
* **Yellow `Assignee ... was not found` lines** mean those tasks stay unassigned. The rest continues.

### How long it takes

| Plan size | Time | Basis |
| --- | --- | --- |
| 12 tasks | About 3 to 4 minutes | **Measured** in the live test (about 3.5 minutes) |
| A few hundred tasks | About 10 to 20 minutes | **Estimate** (about 30 batches at 3 to 30 seconds each, plus Microsoft's processing time). Not yet measured end to end with this version. |

Do not close the window while it runs. **If the window is closed, your computer goes to sleep or your network drops, nothing is lost.** See [If the run stops halfway](#if-the-run-stops-halfway).

### Open the plan once

At the end the script prints a **link**. Copy it into your browser (signed in with the same work account) and open it **once**. Wait until the plan loads. This is what makes the plan show up in **Planner > My plans**. (Why: [Plan not in My plans](TROUBLESHOOTING.md#plan-not-in-my-plans).)

### If the run stops halfway

If you see a red **[ERROR]**, closed the window, pressed Ctrl+C, or the network dropped: **run the exact same command again** (same `$run` folder). The script reads `manifest.csv` in that folder, sees what already exists, prints `Resuming plan '...'` and carries on. It does not create the plan twice.

**You are done with this part when** the log says `Import finished` and you opened the link and saw the plan load.

## Part 10: Verify and look at the plan

### 10a. Let the script compare the plan with your file (read-only)

```powershell
./Import-PlannerPremiumFromExcel.ps1 -Mode Verify -AuthMode AzPowerShell -OrgUrl $org -ExcelPath $file -OutputFolder $run
```

Expected:

```text
[OK] Verify: 100 checks, 0 differences, 0 date differences. Report: ./run1/verify_report.csv. Nothing was changed.
```

(100 checks is for the 12-task sample; yours will differ.) Verify compares names, dates, effort, priority, parents, buckets, notes, the number of dependencies and assignments. It does **not** check goals or labels, so look at those yourself in the next step. "Date differences" are warnings, not errors: Planner reschedules tasks that must wait for others. See [Dates differ](TROUBLESHOOTING.md#dates-in-the-plan-differ-from-the-file). Open `verify_report.csv` in Excel to see every check.

> **Picture:** Verify output.
>
> ![Output of Verify](images/terminal-verify.png)

### 10b. Look at it in Planner

Open **Planner**, your plan, and check:

- [ ] The **buckets** are there, in the order you wanted.
- [ ] A **summary task** shows its subtasks.
- [ ] A few **dates** are right.
- [ ] **Dependencies** show as **arrows in the Timeline view** (the Grid view lists the tasks; the arrows are drawn on the Timeline).
- [ ] **Labels** and **goals** are on the right tasks.
- [ ] Your **assigned tasks** show the right person (people the script could not find show no owner).

**Board view.** The Board shows the tasks that have no subtasks as cards, in one column per bucket (Plan, Build, Launch). Summary tasks such as "Plan the relaunch" are not cards; you see them in the Grid. Finished tasks go to **Completed** under their bucket (here "Kick-off meeting", which the sample marks 100%). Labels show above a card. The sample's people (adele.vance and alex.wilber at contoso.com) do not exist in a real tenant, so the cards show no owner. Yours will show your own people.

> **Picture:** the sample plan in Planner, Board view (names replaced).
>
> ![Planner Board view of the imported sample plan](images/planner-board-view.png)

**Grid view.** Summary tasks are in bold with their subtasks indented (three levels here), with start, finish, duration, bucket and % complete.

> **Picture:** the same plan in the Grid view.
>
> ![Planner Grid view with subtasks](images/planner-grid-view.png)

**Timeline view.** The **dependency arrows** are drawn here, from the end of one task to the start of the next (finish-to-start). Scroll right to the plan dates if the chart looks empty: the sample starts in January 2027.

> **Picture:** the same plan in the Timeline view.
>
> ![Planner Timeline view with dependency arrows](images/planner-timeline-dependencies.png)

**Who can see the plan (Privacy).** The **Privacy** column is shown in **My plans > Recent** only. The **Plan details** pane (down arrow next to the plan name) has **no Privacy field** in our test; it shows the plan owner, dates, effort and calendar settings.

> **Picture:** My plans > **Recent** tab, with the **Privacy** column showing **Only you** for the new plan. (The other plans in the list were removed from the picture.)
>
> ![My plans list with the Privacy column](images/planner-my-plans-privacy-column.png)

> **Picture:** the Plan details pane. There is no Privacy field here.
>
> ![Plan details pane without a Privacy field](images/planner-plan-details-no-privacy.png)

### 10c. Share the plan

The plan is private (**Only you**). Share it from Planner when you are happy with it.

**You are done with this part when** Verify reports 0 differences and the plan looks right.

## Part 11: Undo and start over

Use this when the result is wrong and you want to **remove the import**, or when you imported the sample and want to clean up.

> **What Undo does, in plain words.** It deletes **only what this script created**, as recorded in `manifest.csv`: dependencies, label links, goal links, assignments, tasks, buckets, goals and team members. It renames labels and the first bucket back. It does **not** delete the plan itself (the Microsoft interface for this tool cannot), and it does not touch anything you added by hand or any other plan.
>
> **What cannot be undone.** Deleted tasks are **not** recoverable by this tool. To get them back you run the Import again from your Excel file. Deleting a plan in Planner is **permanent**. Check twice.

### Undo

You must type the plan name **exactly** (capitals count):

```powershell
./Import-PlannerPremiumFromExcel.ps1 -Mode Undo -AuthMode AzPowerShell -OrgUrl $org -OutputFolder $run -ConfirmPlanName $plan
```

It shows how many items it will delete and asks you to confirm (**Y**). At the end it prints `Undo finished. Tasks left in the plan: 0.`

### Delete the empty plan in Planner

Only the plan **owner** can do this, and it is permanent ([Microsoft Support](https://support.microsoft.com/en-us/planner/delete-a-task-or-plan)):

1. Open **Planner > My plans** and open the plan.
2. Select the **down arrow** next to the plan name > **Plan details**.
3. In the details pane select **More options > Delete plan**, and confirm.

> **Picture:** the Plan details pane with **More options** (the three dots) open, showing **Delete plan**. The menu is only opened here; nothing is deleted until you confirm.
>
> ![Plan details pane with More options open and Delete plan](images/planner-delete-plan-menu.png)

Then confirm no plan with that name is left (read-only): add `-PlanName $plan` to `-Mode CheckSetup` and look for `Plan name: PASS`.

In our live test, after Undo and a Planner delete, a read of Dataverse showed the plan record, its tasks, buckets, team, labels, goals, dependencies, assignments and operation-set history all gone.

### Start over with a corrected file

Fix your Excel file, set a **new** `$run` folder (for example `./run3`), and go back to [Part 9](#part-9-the-real-import). Use a new plan name, or the same one if you deleted the old plan.

## Part 12: Tidy up

* **Keep** the output folder (`$run`) until you are happy with the plan, in case you need Verify or Undo.
* The folder contains your task names and people's sign-in names. When you are done, **delete it**, and do not share it or put it in a public place.
* To sign out of Azure PowerShell: `Disconnect-AzAccount`.
* Close the PowerShell window. Variables disappear; that is fine.

---

## Cheat sheet: all commands

Replace the values in the first block with yours. Run the blocks in order.

```powershell
# Once per PowerShell window
Set-Location 'C:\Tools\M365_ImportPlannerPremium-main'
$org  = 'https://contoso.crm.dynamics.com'
$plan = 'My new plan'
$file = './my-plan.xlsx'
$run  = './run1'

# 1. Check the file (offline)
./Import-PlannerPremiumFromExcel.ps1 -ExcelPath $file

# 2. Preview (offline)
./Import-PlannerPremiumFromExcel.ps1 -Mode Import -ExcelPath $file -PlanName $plan -DryRun -OutputFolder ./dry1

# 3. Sign in, then check setup (read-only)
Connect-AzAccount -Tenant 'contoso.onmicrosoft.com' -SkipContextPopulation
./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode AzPowerShell -OrgUrl $org -ExcelPath $file -PlanName $plan -OutputFolder $run

# 4. Import (WRITES a new plan). Type A at the question. Open the link it prints.
./Import-PlannerPremiumFromExcel.ps1 -Mode Import -AuthMode AzPowerShell -OrgUrl $org -ExcelPath $file -PlanName $plan -OutputFolder $run

# 5. Verify (read-only)
./Import-PlannerPremiumFromExcel.ps1 -Mode Verify -AuthMode AzPowerShell -OrgUrl $org -ExcelPath $file -OutputFolder $run

# 6. Only if you want to remove it again (WRITES; deletes what the import created)
./Import-PlannerPremiumFromExcel.ps1 -Mode Undo -AuthMode AzPowerShell -OrgUrl $org -OutputFolder $run -ConfirmPlanName $plan
```

**If the run stops:** run the same command again with the same `-OutputFolder`.
**If you see an error:** [TROUBLESHOOTING.md](TROUBLESHOOTING.md).
**If a word is new:** [GLOSSARY.md](GLOSSARY.md) and [FAQ.md](FAQ.md).
