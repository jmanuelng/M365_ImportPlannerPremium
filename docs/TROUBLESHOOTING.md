# Troubleshooting: "you see X, it means Y, do Z"

**Updated:** 2026-12-13

Find your message below. Every message the script can print is here. If you cannot find yours, search this page for a few words of it (Ctrl+F). Each entry has three parts: **You see** (the message, or its important part), **It means** (plain words) and **Do** (what to type or click).

**Before anything else**

* Every line the script prints is also saved in `<output folder>/logs/`. To report a problem, send the **last 30 lines of the newest log**, after replacing names and addresses. Never send a sign-in code, a token or a password.
* Colours: **green [OK]** good, **yellow [WARN]** read it, the run continues; **red [ERROR]** the run stopped.
* **Nothing is lost when a run stops.** Import records every created item in `manifest.csv` after every batch. Run the **same command** again and it resumes.
* If you are not sure whether to continue, run `-Mode Verify` (read-only) first.

## Contents

[PowerShell and Windows](#powershell-and-windows) · [Module and file errors](#file-errors) · [Parameter errors](#parameter-errors) · [Validation errors (your Excel file)](#validation-errors) · [Sign-in errors](#sign-in-errors) · [Dataverse errors (permissions, licence, wrong environment)](#dataverse-errors) · [Slow, throttled or Microsoft outage](#slow-throttled-or-a-microsoft-outage) · [Operation set failed](#operation-set-failed) · [Plan name already exists](#plan-name-already-exists) · [Labels](#labels) · [Assignments](#assignments) · [Manifest errors](#manifest-errors) · [Undo](#undo) · [Plan not in My plans](#plan-not-in-my-plans) · [Dates differ](#dates-in-the-plan-differ-from-the-file) · [Verify and CheckSetup messages](#verify-and-checksetup-messages) · [Exit codes](#exit-codes)

## PowerShell and Windows

These happen **before** the script starts, so they come from PowerShell, not from the script.

### `...cannot be loaded because running scripts is disabled on this system`
**It means:** the Windows execution policy is `Restricted`. **Do:** [set it to RemoteSigned for your account](PREREQUISITES.md#execution-policy-windows-only).

### `...is not digitally signed. You cannot run this script on the current system` (or "...cannot be loaded. The file ... is not digitally signed")
**It means:** the policy is `RemoteSigned` and the files still carry the "downloaded from the internet" mark. **Do:** `Get-ChildItem -Recurse | Unblock-File` in the repository folder ([details](PREREQUISITES.md#unblock-the-downloaded-files)).

### `The term 'Import-PlannerPremiumFromExcel.ps1' is not recognized as the name of a cmdlet, function, script file, or operable program`
**It means:** PowerShell cannot find the file in the current folder, or you left out the `./`. **Do:** check you are in the folder that contains the script (`Get-ChildItem` should list it), and type `./Import-PlannerPremiumFromExcel.ps1` with the `./` at the start.

### `The script 'Import-PlannerPremiumFromExcel.ps1' cannot be run because it contained a "#requires" statement for Windows PowerShell 7.4...` (or similar "version" message)
**It means:** you are in Windows PowerShell 5.1 (blue window) or an older PowerShell 7. **Do:** [open PowerShell 7.4 or later](PREREQUISITES.md#open-powershell-7); check with `$PSVersionTable.PSVersion`.

### `Cannot find path ... because it does not exist`
**It means:** a path you typed (for example `-ExcelPath`) is wrong. **Do:** run `Get-ChildItem` to see the real file names; check spelling, and put the path in quotes if it has spaces. Drag the file into the PowerShell window to paste its full path.

### `Parameter cannot be processed... Cannot validate argument on parameter 'WorkDayStart'. The argument "8:00" does not match the "^\d{2}:\d{2}$" pattern` (also `BatchSize` range)
**It means:** a value is in the wrong form. `-WorkDayStart` and `-WorkDayEnd` need two digits, a colon and two digits (`08:00`). `-BatchSize` must be 1 to 100. **Do:** correct the value.

### `Confirm  Are you sure you want to perform this action?  Performing the operation "Create plan (msdyn_CreateProjectV1)" on target ...  [Y] Yes  [A] Yes to All  [N] No  [L] No to All  [S] Suspend`
**It means:** this is **not an error**. It is the safety question before every write. **Do:** read the target. Type **Y** and Enter to allow this one step, **A** to allow every step of this run (recommended once you have reviewed the plan), **N** or **L** to stop without writing. **S** suspends: type `exit` to come back.

### `WARNING: ImportExcel Module Cannot Autosize. Please run the following command to install dependencies: apt-get ...`
**It means:** the ImportExcel module wants graphics libraries it does not have (seen on Linux). It only matters when **writing** Excel files; the script only reads. **Do:** ignore it.

### Text in the window is garbled, or colours look odd
**Do:** use Windows Terminal or the PowerShell 7 window, not the old console. The files are UTF-8; log files open fine in Notepad or VS Code.

## Parameter errors

### `-<Name> is required with -NonInteractive. <hint>` (exit code 2)
**It means:** you asked the script never to ask questions (`-NonInteractive`) but left a required value out. **Do:** add the parameter named in the message, or remove `-NonInteractive` so the script asks you.

### `-OrgUrl '<value>' does not look like https://<name>.crm.dynamics.com` (exit code 2)
**It means:** the environment URL is not in the expected form. Common reasons: `/api/data/v9.2` left on the end, a `.crm.dynamics.com` typed as `.com`, the Power Apps address (`make.powerapps.com`) pasted instead, or the Power Platform address. **Do:** [find it again](LICENSES-AND-ACCESS.md#find-the-environment-url-what-to-pass-as--orgurl): it must start with `https://`, end with `dynamics.com`, and have **nothing after it**.

### `-TenantId '<value>' is neither a GUID nor a domain name` (exit code 2)
**It means:** a tenant ID looks like `11111111-2222-3333-4444-555555555555`; a domain looks like `contoso.onmicrosoft.com`. **Do:** copy it from Microsoft Entra admin center > Overview > Tenant ID.

### `-ClientId '<value>' is not a GUID` (exit code 2)
**It means:** the Application (client) ID of your app registration is a GUID. **Do:** copy it from the app's Overview page ([SETUP.md step 1](SETUP.md#step-1-register-the-app)). Using `-AuthMode AzPowerShell` needs no ClientId.

### `-DryRun applies to -Mode Import only (Validate is always offline). <Mode> needs the live plan.` (exit code 2)
**Do:** use `-DryRun` only with `-Mode Import`. `Validate` is always offline anyway.

### `Time zone '<value>' is not known on this computer. Use an IANA name such as America/Bogota or a Windows name such as 'SA Pacific Standard Time'.` (exit code 2)
**Do:** use a name PowerShell knows. List them with `[TimeZoneInfo]::GetSystemTimeZones() | Select-Object Id` (and note `America/Bogota` style names also work in PowerShell 7).

### `Excel file not found: '<path>'. Check -ExcelPath.` (exit code 2)
**Do:** see "Cannot find path" above.

## File errors

### `The PowerShell module ImportExcel is needed to read .xlsx files and is not installed.`
**It means:** the module that reads Excel files is missing. **Do:** `Install-Module ImportExcel -Scope CurrentUser` and answer Y to the questions ([details](PREREQUISITES.md#install-the-modules)). Or save the Tasks sheet as **CSV UTF-8** and pass that `.csv` instead ([how](EXCEL-TEMPLATE-GUIDE.md#12-no-excel-use-a-csv-file)).

### `Could not open '<path>' (...). If it is open in Excel, close it and try again.`
**It means:** the file is locked or damaged. **Do:** close it in Excel (and in any preview pane), try again. If it still fails, open it in Excel, **Save As** a new `.xlsx` and use the new file. If the file was a download, unblock it: `Unblock-File ./my-plan.xlsx`.

### `'<path>' is not an .xlsx file. Save the template as Excel Workbook (.xlsx), or export the Tasks sheet as CSV UTF-8.`
**It means:** the file is `.xls`, `.ods` or another type. **Do:** open it in Excel or LibreOffice and **Save As > Excel Workbook (.xlsx)**.

### `The workbook has no sheet named 'Tasks'. Sheets found: ... Use -WorksheetName.`
**Do:** rename your sheet to `Tasks`, or add `-WorksheetName 'YourSheet'`.

### `Sheet 'Tasks' is empty.` / `The CSV file '<path>' is empty.`
**Do:** you are pointing at a blank file or sheet. Check the name and that row 1 has the column names.

### `Sheet 'Buckets' has no 'BucketName' column in row 1. Add it, or delete the sheet to let buckets come from the Tasks sheet.`
**Do:** type `BucketName` in cell A1 of the Buckets sheet (names below it), or delete the sheet.

## Validation errors

These come from the **offline** check of your file. They list the **sheet, row and column**, for example `Tasks!G7` (sheet `Tasks`, column G, row 7). **Nothing was sent** when you see them. Fix the file, save, run again. All problems are also saved in `<output folder>/validation.json`. The final line reads `The file has N error(s), listed above ... Fix them and run again. Nothing was sent.`

Warnings (yellow) do not stop the run; read them, because they usually mean "this value will be ignored".

| You see (key words) | It means | Do |
| --- | --- | --- |
| `column '<x>' appears twice` | Two columns have the same header | Delete or rename one |
| `column '<x>' is not a template column and is ignored. Did you mean '<y>'?` (warning) | A header is misspelt or is an extra column | Fix the spelling, or ignore if the column is yours |
| `required column 'TaskId' (or 'Title') is missing. Row 1 must hold the template column names` | Headers missing or not in row 1 | Put the names back in row 1 |
| `has no task rows under the header row` | Only a header | Add tasks |
| `has N task rows; a premium plan holds at most 3000 tasks` | Too many tasks for one plan | Split into several files and plans |
| `TaskId is empty` | A row has a title but no ID | Give every row a TaskId |
| `TaskId '<x>' contains one of ; , \| >` | Those characters have a special meaning | Use letters, digits, dots, dashes, underscores |
| `TaskId '<x>' is used twice (rows A and B)` | Duplicate ID. Often Excel turned `1.10` into `1.1` | Make IDs unique; format the column as Text |
| `Title is empty for TaskId '<x>'` | Missing task name | Type a title |
| `'<x>' is not a priority. Use Urgent, Important, Medium or Low.` | Wrong priority word | Use one of the four words |
| `a task can be linked to only one goal; found N` | More than one goal in the cell | Keep one goal; use labels for extra tags |
| `'<x>' is not a number. Use digits with a dot as decimal separator (for example 2.5)` | Text in a number column | Type a number |
| `<n> is out of range (0 to 100)` (or other range) | Number too big or negative | Correct it (PercentComplete 0 to 100) |
| `looks like a fraction. The column is a whole number 0-100` (warning) | You typed 0.5 meaning half | Type 50 |
| `'<x>' is not a sign-in name (UPN) such as user@contoso.com` | Display name or typo in AssigneeUPN | Use the sign-in name |
| `N assignees; a task can have at most 20` | Too many people on one task | Reduce them |
| `'<x>' is not a valid Excel date` / `'<x>' is not a date. Use an Excel date cell or the text format yyyy-MM-dd` | Date typed as text in another format | Use a real date cell or `2027-01-31` |
| `<date> is outside the supported range 2000-01-01 to 2149-12-31` | Typo in the year (for example 0027 or 2207) | Fix the year |
| `FinishDate ... is before StartDate` | Dates reversed | Correct them |
| `task '<x>' is its own parent` / `parent '<x>' of task '<y>' does not exist in the TaskId column` | ParentId wrong | Fix ParentId |
| `ParentId forms a loop: A -> B -> A` | Parent chain goes round | Break the loop |
| `task '<x>' is at hierarchy level N; Planner supports at most 10 levels` | Outline too deep | Flatten it |
| `'<x>' is a summary task ..., and Planner refuses goal links` | Goal on a task that has subtasks | Move the goal to the subtasks |
| `'<x>' is a summary task; DurationDays, EffortHours ... ignored` (warning) | Planner calculates these for summary tasks | Nothing to do, or clear the cells |
| `spans more than 1250 days` / `DurationDays: N days is more than 1250` | Longest allowed task is 1250 days | Shorten or split |
| `bucket '<x>' is not listed on the Buckets sheet` | Spelling or capitals differ | Match the Buckets sheet or add the bucket there |
| `Predecessors: '<x>' is listed twice; one link is created` (warning) | Duplicate | None |
| `task '<x>' cannot depend on itself` | Own ID in Predecessors | Remove it |
| `predecessor '<x>' of task '<y>' does not exist in the TaskId column` | Typo in Predecessors | Fix it |
| `link A -> B involves a summary task and is skipped; link the subtasks instead` (warning) | Dependencies on summary tasks are not created | Link subtasks |
| `Predecessors form a circular dependency: A -> B -> A` | A waits for B and B waits for A | Remove one link |
| `task '<x>' has N links; a task can have at most 20 ...` | Too many links on one task | Reduce them |
| `The file has N dependencies; a plan can have at most 2000` | Too many links | Reduce or split |
| `The file uses N goals; a plan can have at most 10` | Too many goals | Merge goals |
| `The file has N different assignees; a plan can have at most 300` | Too many people | Split the plan |
| `The plan would span N days ...; the maximum is 3650` | Dates too far apart (often a typo year) | Check the earliest and latest dates |
| `N task(s) without subtasks have no StartDate; Planner schedules them itself` (warning) | Blank start dates | Fine, or add dates |
| `Row N: Title of '<x>' has N characters; this environment allows M` | Title too long (checked during Import, after sign-in) | Shorten it |
| `Row N: Notes of '<x>' are longer than the M characters this environment allows` | Notes too long | Shorten them |

More on how to fill each column: [EXCEL-TEMPLATE-GUIDE.md](EXCEL-TEMPLATE-GUIDE.md#3-column-by-column).

## Sign-in errors

Sign-in messages start with `Sign-in failed:` and an **AADSTS** code. AADSTS codes come from Microsoft Entra ID; the script translates the common ones. Microsoft's full list: [AADSTS error codes](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes).

**First check:** are you signed in with the right account? If you have a personal Microsoft account too, use a private browser window. **Never share a sign-in code or paste it anywhere except the Microsoft sign-in page.**

**A passkey prompt appears first and you cannot use it.** Microsoft may offer a passkey (security key, Windows Hello, phone) before other methods. Choose a link such as **Use my password** or **Other ways to sign in** (the wording varies) and use your usual method, for example the Authenticator app. If the passkey prompt is on a computer you are not sitting at (for example you only have your phone), use another method; you do not need the passkey for this tool.

### Messages from the script itself

| You see | It means | Do |
| --- | --- | --- |
| `Az.Accounts is not installed. Run: Install-Module Az.Accounts -Scope CurrentUser, or use -AuthMode App.` | Option B needs the module | `Install-Module Az.Accounts -Scope CurrentUser` |
| `Tenant '<x>' was not found (OpenID configuration not available). Check -TenantId` | Wrong tenant ID or domain, or no internet | Check -TenantId and your connection |
| `App check failed: AADSTS700016 ...` / `AADSTS90002 ...` | The app (-ClientId) does not exist in this tenant, or the tenant is wrong | [SETUP.md step 1](SETUP.md#step-1-register-the-app); check -ClientId and -TenantId |
| `App check inconclusive (...). Continuing to sign-in.` (warning) | The pre-check could not decide; harmless | Nothing; or add `-SkipAppProbe` to silence it |
| `App probe skipped (-SkipAppProbe).` (warning) | You asked to skip the check | None |
| `Sign-in timed out after 5 minutes. Run the command again.` | No one finished signing in in the browser window | Run again and complete the sign-in within 5 minutes |
| `Sign-in reply did not match this request (state mismatch). Run the command again.` | The browser answered an older sign-in attempt (for example from a second tab) | Close other sign-in tabs; run again |
| `The device code expired before sign-in finished. Run the command again.` | Device code sign-in took too long | Run again and finish quickly |
| `Using the existing Azure PowerShell sign-in: <account>` | Information: the script reuses your `Connect-AzAccount` | If that is the wrong account: `Disconnect-AzAccount`, then `Connect-AzAccount` |

### AADSTS codes the script explains

| Code | It means | Do |
| --- | --- | --- |
| **AADSTS700016** | The app registration was not found in this tenant | Check -ClientId and -TenantId, or create the app ([step 1](SETUP.md#step-1-register-the-app)) |
| **AADSTS90002** | The tenant was not found | Check -TenantId |
| **AADSTS50194** | The app is single-tenant, so -TenantId must be your tenant, not `common` | Use your tenant ID or domain |
| **AADSTS7000218** | "Allow public client flows" is off (device code) | [Step 3](SETUP.md#step-3-allow-public-client-flows) |
| **AADSTS700025** | A client secret is configured or sent for a public client | Remove secrets from the app |
| **AADSTS50011** | The redirect URI is not registered | [Step 2](SETUP.md#step-2-add-the-redirect-uri): add `http://localhost` under Mobile and desktop applications |
| **AADSTS65001** | Consent for the Dataverse permission is missing | An admin grants consent ([step 5](SETUP.md#step-5-grant-admin-consent)). With Option B: your tenant may restrict Azure PowerShell; ask your admin |
| **AADSTS90094 / AADSTS90095** | Administrator consent is required | Ask an admin ([step 5](SETUP.md#step-5-grant-admin-consent)) |
| **AADSTS65004** | Consent was declined | Sign in again and accept |
| **AADSTS500011** | The Dataverse resource was not found in this tenant | Check -OrgUrl |
| **AADSTS50105** | The app requires assignment and you are not assigned | An admin assigns you in Enterprise applications > Users and groups |
| **AADSTS7000112** | The app is disabled | An admin enables it (Enterprise applications > Properties) |
| **AADSTS53003** | A Conditional Access policy blocked the sign-in (device code is often blocked) | Use `-SignIn Browser` or ask your admin to check the sign-in logs |
| **AADSTS530035** | Security defaults blocked the request | Use the browser sign-in and complete MFA |
| **AADSTS50076** | MFA is required | Sign in again and complete MFA |
| **AADSTS50079** | You must register for MFA first | Go to https://aka.ms/mysecurityinfo |
| **AADSTS50034** | The account does not exist in this tenant | Use an account of the tenant in -TenantId |
| **AADSTS50020** | The account is from another tenant | Use an account of the tenant in -TenantId |
| **AADSTS50126** | Wrong user name or password | Try again |

Other codes: copy the code into the Microsoft page linked above; it explains the cause.

**The browser opened but I used the wrong account.** Close it, rerun with `-NoBrowserLaunch` (Option A), and paste the address the script prints into a private window.

**The browser says "localhost refused to connect" at the end.** The script stopped listening (it timed out or was cancelled). Run again and finish the sign-in faster.

## Dataverse errors

Messages start with `Dataverse GET|POST|PATCH|DELETE <path> failed with HTTP <code>`, and often end with `| What to do: ...`.

| HTTP code / message | It means | Do |
| --- | --- | --- |
| **401** `Dataverse did not accept the sign-in` | Wrong environment, or the token is for another resource | Check -OrgUrl; Option A: [steps 4 to 6](SETUP.md#step-4-add-the-dataverse-permission) |
| **403** `Dataverse refused access` | You have no security role in this environment, or it is restricted to a group you are not in | In a non-default environment ask an admin for **Project User** and **Project Common** ([step 8](SETUP.md#step-8-security-roles-non-default-environments-only)) |
| **404** `A Project table or action was not found` | Planner premium (Project) is not deployed in this environment | Use the environment that holds your plans ([how](LICENSES-AND-ACCESS.md#find-the-environment-url-what-to-pass-as--orgurl)) |
| A message containing the word **licen...** | You have no Planner premium licence | [Check your licence](LICENSES-AND-ACCESS.md#how-to-check-your-licence); ask your admin for Planner Plan 1 or Planner and Project Plan 3. Nothing was created. |
| `The table msdyn_project... does not exist in <OrgUrl>. Planner premium (Project) is not deployed in this environment` | As 404 | Check -OrgUrl |
| `Dataverse ... gave up after 6 tries (HTTP 429/5xx)` | Microsoft kept throttling or failing | See [Slow, throttled or a Microsoft outage](#slow-throttled-or-a-microsoft-outage) |
| `Table <x> not found; features that need it are skipped.` (warning) | An optional table (for example goals or labels) is missing in this environment | The feature is skipped. Check the result in Planner |
| `Task column <x> is missing or not creatable here; that value is skipped.` (warning) | An optional column is not available in your environment version | Check the result; set that value in Planner by hand |
| `The dependency table has no link type column` / `Could not find the FinishToStart option` | Your environment's Project version differs from the one the script knows | Update the Project solution ([Microsoft Learn: Deploying Project](https://learn.microsoft.com/en-us/project-for-the-web/deploying-project)) or open an issue with the message |
| `Table <x> has no lookup to the project or task table; cannot filter it by plan.` | Same | Same |
| `This environment has no goal table (msdyn_projectgoal); remove the Goal column values or update the Project solution.` | Goals are not available | Clear the Goal column and run again |
| `Internal error: ...` | A bug in the script, not your data | Open an issue with the message and the last lines of the log |

**Licence reminder.** The licence error appears only at the first **write**. `CheckSetup` cannot see licences (Dataverse does not expose them), so a green CheckSetup does not prove you are licensed.

## Slow, throttled, or a Microsoft outage

### You see `Retry N after HTTP 429 in S s` (or 500, 502, 503, 504, 408)
**It means:** Microsoft is asking the script to slow down (429, "throttling") or a service is briefly unavailable. The script waits (it obeys Microsoft's `Retry-After` when given, otherwise 4 to 120 seconds, growing each time) and retries up to 6 times. **Do:** nothing. Let it run. It is normal on large plans.

### The run seems stuck on one "Batch" for several minutes
**It means:** Microsoft processes each operation set in the background; a batch can take from seconds to a few minutes. The script checks every 5 seconds for up to 15 minutes. **Do:** wait. Do not close the window if you can avoid it. If it stops, just run the same command again.

### `Operation set ... did not finish in 15 minutes. Do not delete anything: run -Mode Verify, then run Import again to resume.`
**It means:** Microsoft's side is slow. **Do:** exactly what it says: run `-Mode Verify`, then run the same Import command again.

### `The call did not return in time; looking for its operation set instead of resending.` (warning)
**It means:** the request to start a batch timed out, but Microsoft may have accepted it. The script checks instead of sending it twice, so nothing is duplicated. **Do:** nothing.

### During a Microsoft Planner / Dataverse incident
Microsoft publishes incidents in the **Microsoft 365 admin center > Health > Service health** (administrators can read it; ask yours). On 2026-12-12 and 13, during our live test, Microsoft had an active Planner service advisory; no error in the test was traced to it. Typical outage symptoms: many `Retry` warnings in a row, batches taking much longer than usual, a plan that is slow to appear in Planner. **Do:** wait and run again later. The import is resumable and nothing is duplicated.

### `The batch was sent but no operation set for '<x>' appeared within 2 minutes. Run -Mode Verify before anything else.` / `More than one new operation set for '<x>'. Stop and run -Mode Verify.`
**It means:** the script cannot be sure what the last batch did. **Do:** run `-Mode Verify` with the same output folder. If it shows differences, run Import again (it resumes); if it still disagrees, send the log to the maintainers.

## Operation set failed

You see: `Operation set <id> (<description>) failed (status 192350002 or 192350004). Nothing in this batch was saved; earlier batches are kept and listed in the manifest.`

**It means:** Microsoft rejected one batch. A batch is all-or-nothing, so nothing from **that** batch is in the plan; earlier batches are. Usually one row of your Excel file has a value Planner does not accept.

**Do:**
1. Read Microsoft's reason: in Power Apps / Dynamics, in the environment, **Settings > Schedule Integration > Operation Sets and PSS Error Logs** ([Microsoft Learn: Project schedule APIs, error handling](https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/schedule-api-preview)). Open the failed operation set and read its error log. This needs access to that area; ask your admin if you cannot see it.
2. The batch content is saved in `<output folder>/payloads/` so you can see which rows were in it.
3. Fix the row in Excel and run the **same command** again. It resumes at the failed batch.
4. If you cannot find the cause, run `-Mode Verify` and send the log lines around "Batch N" to the maintainers.

## Plan name already exists

You see: `A plan named '<name>' already exists. Choose another -PlanName, or to resume an earlier run use -OutputFolder of that run. Nothing was changed.`

**It means:** the script never touches an existing plan, and this name is taken (CheckSetup shows `Plan name: FAIL`). **Do:**
* Choose another `-PlanName`; **or**
* You are **resuming** a run that stopped halfway: add `-OutputFolder <the folder of that run>` (the one that contains `manifest.csv`). The script then says `Resuming plan '<name>' ...`.

If a half-finished plan from an earlier try exists and you want to start from scratch: [Undo and start over](STEP-BY-STEP.md#part-11-undo-and-start-over).

## Labels

### `The plan has no unused label left for '<x>' (it has N labels; the file uses M names). Use fewer label names, then run Import again: it resumes.`
**It means:** a plan has 25 label slots and your file has more than 25 different label names. **Do:** merge or remove label names in the Labels column and run again.

### `The new plan has no labels yet (Microsoft: labels are created the first time a plan is opened). Open the plan once in Planner, then run the same command again...` (warning)
**It means:** the new plan had no label slots yet (in our live tests every new plan already had them, so you probably will not see this). **Do:** open the plan using the link printed below the message, wait for it to load, run the **same** Import command again. It adds the label names and the label links. Or add `-WaitForLabels` to be prompted to do it.

## Assignments

### `Assignee <upn> was not found as a user in this environment (0 matches); their tasks stay unassigned.` (warning)
**It means:** no user with that sign-in name exists in the Dataverse environment. **Do:** check the spelling (the **UPN**, not the display name); make sure it is a member of your organisation (not a guest); then see below. The import continues; you can assign these tasks in Planner afterwards.

### `Assignee <upn> is disabled in this environment; their tasks stay unassigned.` (warning)
**It means:** the account is disabled. **Do:** enable it, or assign in Planner by hand with another person.

### `Assignee <upn> has N bookable resources (need exactly 1); their tasks stay unassigned. See TROUBLESHOOTING.md#assignments.` (warning)
**It means:** Planner assigns tasks to a "bookable resource" record, and this person has none (0) or several (2 or more). **Do:** ask the Dataverse admin to check the person's Bookable Resource record in the environment (there should be exactly one). The person normally gets one automatically when they first use Planner premium. After fixing, run Import again: only the missing assignments are added (it resumes).

### In CheckSetup: `Assignee <upn>: WARN - users 0, bookable resources 0: tasks for this person would stay unassigned`
Same as above, found **before** writing. Fix it first, or accept it and assign by hand.

### I do not want assignments at all
Add `-NoAssignments`. The AssigneeUPN column is then ignored.

## Manifest errors

### `No plan in the manifest <path>. Use -OutputFolder of the Import run.`
**It means:** Verify or Undo cannot find `manifest.csv` with the plan in it. **Do:** point `-OutputFolder` at the folder of the Import run (the one that contains `manifest.csv`). The folder is named after your `-OutputFolder`, or `planner_import_<date>` if you did not choose one. Search for it: `Get-ChildItem -Recurse -Filter manifest.csv`.

**Tip:** always use `-OutputFolder ./run1` (or similar) for Import, Verify and Undo, so you never lose track.

## Undo

You see: `-ConfirmPlanName '<x>' does not equal the plan name '<y>'. Nothing was deleted.`
**It means:** Undo is a destructive step, so you must type the plan name exactly (capitals count). **Do:** copy the plan name from the message and retry.

You see: `Not confirmed; nothing was changed.` **It means:** you answered N to the confirmation. Nothing happened.

You see: `The last bucket cannot be deleted through the API; one is kept.` (warning) **It means:** a plan must keep one bucket. It is renamed back to its original name. **Do:** nothing.

You see (after Undo): `The plan '<name>' itself still exists: the Project schedule API cannot delete a plan.` **Do:** delete the empty plan in Planner (the script prints the steps; [also here](STEP-BY-STEP.md#delete-the-empty-plan-in-planner)). Deleting a plan in Planner is **permanent** and only plan owners can do it ([Microsoft Support](https://support.microsoft.com/en-us/planner/delete-a-task-or-plan)).

Undo deletes only items listed in the manifest (what this script created), in this order: dependencies, label links, goal links, assignments, tasks (deepest first), buckets, goals, then team members it added, then restores renamed labels and the first bucket. Anything you added to the plan by hand is not in the manifest, and the plan itself is not deleted by the script.

## Plan not in My plans

The import finished, but the new plan is not listed in Planner under **My plans**.

**Cause.** A plan created by this script is owned by the signed-in person and is private to them: in Planner its Privacy shows **"Only you"** (the Privacy column is in **My plans > Recent**; the Plan details pane has no Privacy field). In our live test the new plan did **not** appear in Planner's plan list until it had been opened once through its direct link; after that it was listed. It is not a failed import: the plan and its tasks exist in Dataverse, and `-Mode Verify` compares them with your file.

**Fix.**
1. Copy the direct link that the script prints at the end of the import. It looks like:
   `https://planner.cloud.microsoft/webui/premiumplan/<plan id>/org/<organization id>?tid=<tenant id>`
   (The plan id is also in `manifest.csv`, in the row whose kind is `project`.)
2. Open it in your browser, signed in with the **same account** that ran the import. Wait until the plan loads.
3. Go back to **My plans**: the plan should now be listed.
4. To share it, share it from Planner. Until then nobody else sees it.

If the link does not open the plan, check the account in the top-right corner of Planner. If it still fails, try a private browser window.

## Dates in the plan differ from the file

Verify reports **date differences** as warnings (`N date difference(s). Planner reschedules tasks to respect finish-to-start links and the plan calendar...`). **This is expected.** Planner moves tasks that start before their predecessors finish, and moves weekend dates to working days. The script sends dates **before** it creates dependencies, because re-sending dates on already-linked tasks made Planner drop links in an earlier test load. To avoid surprises, give each dependent task a start date after its predecessor's finish date.

## Verify and CheckSetup messages

### Verify
* `Verify: N checks, 0 differences, 0 date differences. Report: ... Nothing was changed.` **Good.** Everything in the plan matches your file.
* `DIFF <id> <check>: expected '<x>' actual '<y>'` (warning, up to 15 are shown; all are in `verify_report.csv`). The plan differs from the file. Typical causes: someone edited the plan in Planner after the import; an earlier batch failed; an assignee was not found. Run Import again (it only adds what is missing) or fix by hand.
* Exit code **3** means "differences found".

### CheckSetup
* `Sign-in and Dataverse: PASS`, `Project tables: PASS` are what you need.
* `Project tables: FAIL` means the wrong environment (check -OrgUrl).
* `Security roles: WARN - Not assigned directly: Project Common` is **normal in the Default environment** (nothing needed there). In another environment, ask your admin for the roles.
* `Security roles: WARN - Could not read your roles`: the script cannot read roles; continue and see if Import works.
* `Licence: INFO - Not readable from Dataverse` is always shown; it is a reminder, not a result.
* `Plan name: FAIL - A plan named ... already exists`: choose another name.
* `CheckSetup finished: N checks, M failed.` Exit code **3** if M is above 0.

### Other messages you may see
* `The plan's working calendar (Default Work Template, 09:00-17:00) is used instead of -TimeZoneId/-WorkDayStart/-WorkDayEnd, so task durations match the file.` Information. The script found the plan's calendar and uses it so one-day tasks stay one day.
* `Could not read the plan's working calendar (...); using -TimeZoneId and -WorkDayStart/-WorkDayEnd.` (warning) The script falls back to your settings. Durations may differ by a few hours; check a few tasks.
* `Containers not created (WhatIf or declined); stopping before tasks` / `Plan not created (WhatIf or declined). Nothing was changed.` You answered N or used `-WhatIf`.
* `What if: <action> on <target>` `-WhatIf`: the write was skipped on purpose.
* `Validation only: nothing was sent.` Information after `Validate`.
* `DRY RUN finished. Nothing was sent.` Information after `-DryRun`.

## Exit codes

| Code | Meaning |
| --- | --- |
| 0 | Finished without problems |
| 1 | The run stopped with an error: see the red line |
| 2 | A parameter or value is missing or invalid |
| 3 | CheckSetup failed a check, or Verify found differences. Nothing was changed. |

You can read the code of the last run in PowerShell with `$LASTEXITCODE`.

## Still stuck?

Send the maintainers:
1. The exact command you ran (**remove** anything private: tenant IDs, names, addresses).
2. The last 30 lines of the newest log in `<output folder>/logs/`.
3. Your PowerShell version (`$PSVersionTable.PSVersion`) and operating system.

Never send tokens, passwords, sign-in codes or the whole `manifest.csv` (it contains your task names).
