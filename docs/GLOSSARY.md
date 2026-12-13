# Glossary

Plain-English meanings of the words used in this project. If a word is missing, tell the maintainers.

| Word | Meaning |
| --- | --- |
| **Admin consent** | A one-time approval by an administrator that lets an app use a permission on behalf of users in the organisation. Needed once for your own app registration ([Option A](SETUP.md)). |
| **Application (client) ID** | The identity number (a GUID) of an app registration. Passed as `-ClientId`. |
| **Az.Accounts** | A PowerShell module from Microsoft that signs you in to Microsoft cloud services. Used for `-AuthMode AzPowerShell`. |
| **Azure PowerShell** | Microsoft's set of PowerShell modules for Azure and Microsoft Entra sign-in. You only need the small `Az.Accounts` part. |
| **Bookable resource** | A Dataverse record that represents a person who can be assigned work. A task can only be assigned to a person who has exactly one. |
| **Bucket** | A column on the Planner board that groups tasks (for example "Plan", "Build", "Launch"). |
| **CheckSetup** | A read-only mode of the script that tests your sign-in, environment and file before you change anything. |
| **Conditional Access** | Rules set by your administrator about when and how people may sign in (for example "MFA required"). They can block sign-in methods. |
| **CSV** | "Comma-separated values": a plain-text spreadsheet. Used as a fallback for the Tasks sheet. |
| **Dataverse** | The Microsoft database service where premium plans are stored. |
| **Delegated permission** | The app acts **as you**, and can do only what you can do. The opposite is an "application" permission (the app acts alone). Not used here. |
| **Dependency (finish-to-start)** | "Task B cannot start until task A has finished." The only type this tool creates. |
| **Device code** | A sign-in method where PowerShell shows a short code and a web address; you open the address on any device and type the code. Never share the code. |
| **Dry run** | `-DryRun`: the script builds everything it would send, but does not sign in or send anything. |
| **Entra ID (Microsoft Entra ID)** | Microsoft's identity service for work accounts (formerly Azure Active Directory). |
| **Environment** | A Dataverse container with its own data and settings. Premium plans live in one. The **Default environment** exists in every tenant. |
| **Environment URL / OrgUrl** | The web address of the environment, like `https://contoso.crm.dynamics.com`. |
| **Execution policy** | A Windows setting about which PowerShell scripts may run. See [PREREQUISITES](PREREQUISITES.md#execution-policy-windows-only). |
| **GUID** | A long identifier like `11111111-2222-3333-4444-555555555555`. |
| **IANA time zone** | A time-zone name like `America/Bogota`. Windows names look like `SA Pacific Standard Time`. Both work. |
| **ImportExcel** | A PowerShell module that reads .xlsx files without Excel. |
| **Label** | A coloured tag on a task. A plan has up to 25. |
| **Goal** | A Planner premium feature that groups tasks by objective. Up to 10 per plan. |
| **Manifest** | `manifest.csv`: the record of everything the import created. It enables resume and Undo. Keep it until you are done. |
| **MFA** | Multi-factor authentication: a second proof (phone prompt, code) when you sign in. |
| **Module** | An add-on package of PowerShell commands. |
| **Mark of the Web** | A hidden flag Windows puts on files that came from the internet. Remove it with `Unblock-File`. |
| **Operation set** | A batch of changes that Microsoft processes as one unit: all saved or none. |
| **Output folder** | The folder where the script writes logs, reports and the manifest (`-OutputFolder`). |
| **Parameter** | An option you give a command, written with a dash: `-Mode Import`. |
| **Planner premium plan** | A plan with scheduling features (dependencies, goals, summary tasks). Formerly Project for the web. |
| **PKCE** | A safe way for an app on your computer to sign you in without a secret. Used by `-AuthMode App`. |
| **PowerShell 7** | The modern, cross-platform PowerShell (command `pwsh`). Not the same as Windows PowerShell 5.1. |
| **Predecessor** | The task that must finish first. |
| **Project schedule API** | Microsoft's documented way to create and change premium plans in code. |
| **PSGallery** | The PowerShell Gallery, the public library of PowerShell modules. |
| **Resume** | Running the same Import command again after a stop. The script continues where it left off. |
| **Security role** | A set of permissions inside a Dataverse environment. Planner premium needs **Project User** and **Project Common** in non-default environments. |
| **Summary task** | A task that has subtasks. Planner calculates its dates and progress from them. |
| **Tenant** | Your organisation's Microsoft 365 / Entra ID instance. |
| **Tenant ID** | The GUID of your tenant. Passed as `-TenantId` (Option A). |
| **Throttling (HTTP 429)** | Microsoft asking a program to slow down. The script waits and retries. |
| **UPN (user principal name)** | A person's sign-in name. Usually looks like their email address. |
| **Undo** | The mode that deletes what the import created, using the manifest. |
| **Unblock-File** | A PowerShell command that removes the Mark of the Web. |
| **Validate** | The offline mode that checks your Excel file. |
| **Verify** | The read-only mode that compares the finished plan with your file. |
| **WhatIf** | `-WhatIf`: the script signs in and reads, but skips every write. |
