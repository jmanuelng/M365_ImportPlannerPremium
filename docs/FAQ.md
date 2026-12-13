# FAQ

## Before you start

**Do I need to be a tenant administrator?**
Not for the Azure PowerShell route. You need a Planner premium licence and access to the Dataverse environment. An administrator is needed once only if you use your own app registration (admin consent). See [SETUP.md](SETUP.md).

**Do I need Excel installed?**
No. The ImportExcel module reads the file. You need something to **fill in** the template (Excel, LibreOffice, Google Sheets > download as .xlsx), or you can use a CSV file.

**Does it work on Mac or Linux?**
The script is cross-platform PowerShell 7. Our live tests ran on Linux. Windows and macOS are expected to work but were not part of the live test. Execution policy applies to Windows only.

**Can I use Windows PowerShell 5.1?**
No. The script requires PowerShell 7.4 or later. Install it side by side; it does not replace the old one. See [PREREQUISITES](PREREQUISITES.md#powershell-7-and-why-not-windows-powershell-51).

**Is it safe to try?**
The first two steps (validate, dry run) never go online. CheckSetup and Verify only read. Import creates one new plan and asks before it writes; Undo removes what it created. Try the sample file first, with a plan name you can delete.

**Will it change or delete my existing plans?**
No. Import refuses a name that already exists and only ever creates a new plan. Undo deletes only items recorded in its own manifest.

## Using it

**Can I add tasks to an existing plan?**
No. It always creates a new plan. To add tasks later, add them in Planner, or import into a new plan.

**Can I import into a basic Planner plan (not premium)?**
No. This tool is only for premium plans. The Microsoft Graph Planner API handles basic plans and a different tool is needed.

**How many tasks can I import?**
Up to 3,000 per plan (Microsoft's limit), with up to 10 levels. See [limits](EXCEL-TEMPLATE-GUIDE.md#10-limits).

**How long does it take?**
About 3 to 4 minutes for 12 tasks (measured). A few hundred tasks: roughly 10 to 20 minutes (an estimate). See [how long it takes](STEP-BY-STEP.md#how-long-it-takes).

**Can I run it twice by mistake?**
If you use the same `-OutputFolder` it resumes and does not duplicate. If you use a new folder with the same plan name it stops with "A plan named ... already exists". If you use a new folder **and** a new plan name you get a second plan; delete it with Undo and Planner.

**Why is the new plan not in My plans?**
Open the link the script prints, once. See [Plan not in My plans](TROUBLESHOOTING.md#plan-not-in-my-plans).

**Why do some dates differ from my file?**
Planner reschedules tasks to respect dependencies and its working calendar. See [Dates differ](TROUBLESHOOTING.md#dates-in-the-plan-differ-from-the-file).

**Why are some tasks unassigned?**
The person was not found in the environment, is disabled, or has no (or more than one) bookable resource. See [Assignments](TROUBLESHOOTING.md#assignments).

**Can I set label colours, task descriptions with formatting, checklists or attachments?**
Not with this tool. Label names, plain-text notes, dates, effort, priority, progress, assignments, goals and finish-to-start dependencies are supported.

**Can I use other dependency types (start-to-start...)?**
No. Only finish-to-start.

**Can I import people who are guests or external?**
Not supported. Assignees must be users of your organisation found in the environment.

**Can I run it without anyone being at the keyboard?**
Yes for the offline steps. For Import use `-NonInteractive -Confirm:$false` and a `Connect-AzAccount` made earlier. Sign-in itself needs a person (MFA), because the API refuses application identities.

## Sign-in and security

**Why can't I use a client secret or a certificate?**
Microsoft documents that the Project schedule API refuses application, system and integration users, and only accepts a signed-in person with a Project licence.

**Is my password stored?**
No. The script never sees your password. Tokens are kept in memory and not written to disk or to the log by the script.

**Which is better, Azure PowerShell or my own app registration?**
Azure PowerShell is quicker, was the route tested live, and is the **default** (`-AuthMode AzPowerShell`). Your own app gives your tenant control (scope, sign-in review, removal); it is selected with `-AuthMode App` and is **not live-tested**. See [the comparison](SETUP.md).

**Is it safe to share the output folder?**
No. It holds your task names, notes and people's sign-in names. Keep it private and delete it when you are done.

## Problems

**The script says it cannot be loaded because running scripts is disabled.**
[Execution policy](PREREQUISITES.md#execution-policy-windows-only).

**It stopped halfway. Did I lose my work?**
No. Run the same command again with the same `-OutputFolder`. See [if the run stops halfway](STEP-BY-STEP.md#if-the-run-stops-halfway).

**I want to remove everything it created.**
[Undo and start over](STEP-BY-STEP.md#part-11-undo-and-start-over).

**I see an error that is not in the troubleshooting page.**
Please open an issue and include the last 30 lines of the log with names and addresses replaced.

## About this project

**Is this from Microsoft?**
No. It uses Microsoft's documented APIs. Planner, Project and Dataverse are Microsoft trademarks.

**What is the licence?**
MIT. See [LICENSE](../LICENSE).
