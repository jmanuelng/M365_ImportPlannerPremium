# Sign-in setup

**Applies to:** Microsoft Entra ID, Dataverse · **Updated:** 2026-12-13 · **Time:** Option B about 5 minutes (no admin); Option A about 10 to 20 minutes (an administrator grants consent once)

The script always signs in **as a person** (a licensed one). This page sets up that sign-in. Choose one option. You do this once per tenant (Option A) or once per computer (Option B).

| | **Option B: Azure PowerShell** (no app registration, **the default**) | **Option A: your own app registration** |
| --- | --- | --- |
| Do I need an admin? | **No** (unless your organisation blocks Azure PowerShell sign-in) | **Yes**, once, to grant consent |
| Time | About 5 minutes | About 10 to 20 minutes |
| Who owns the sign-in app? | Microsoft ("Azure PowerShell") | **Your tenant** |
| Can my admin scope, review and delete it? | No | **Yes** |
| Tested against a live tenant? | **Yes** (2026-12-12 and 13) | **No, not live-tested** (offline tests only) |
| Script switch | `-AuthMode AzPowerShell` (the default, so you can leave it out) | `-AuthMode App` **and** `-TenantId` and `-ClientId` |
| Pick it when | First run, one-off import, you just want it to work | Regular use, or your security team wants an app they control |

**If you are new to this, use [Option B](#option-b-azure-powershell-no-app-registration) first.** You can always switch to Option A later; nothing you imported depends on how you signed in.

> **About the pictures.** The settings diagrams in this guide are **diagrams**, not screenshots, and say so. The Power Apps picture is a real screenshot with names and IDs replaced by examples. Microsoft renames menus from time to time; where the portal looks different, follow the Microsoft Learn page linked in each step. Places marked **SCREENSHOT TODO** will get real screenshots later.

## Before you start (both options)

* Finish [the prerequisites](PREREQUISITES.md) (PowerShell 7.4+, ImportExcel, Az.Accounts if you use Option B).
* Check [your licence and access](LICENSES-AND-ACCESS.md).
* **Sign-in method and MFA.** You will sign in with your normal work account. If your organisation uses multi-factor authentication (MFA), approve the prompt on your phone as usual. **Never share a sign-in code** with anyone, and never type your password into anything except the Microsoft sign-in page.
* **Use a private (InPrivate / Incognito) browser window if you have more than one Microsoft account** (for example a personal and a work account), so the wrong account is not picked up. With Option A add `-NoBrowserLaunch` and the script prints the sign-in address for you to paste into the private window.

## Option B: Azure PowerShell (no app registration)

Source: [Dataverse Web API PowerShell quickstart](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/webapi/quick-start-ps) (the same approach: `Connect-AzAccount`, then `Get-AzAccessToken` for your environment URL) and [Connect-AzAccount](https://learn.microsoft.com/en-us/powershell/module/az.accounts/connect-azaccount).

**1. Make sure the module is installed** (once):

```powershell
Install-Module Az.Accounts -Scope CurrentUser
```

**2. Sign in** (once per PowerShell window; the sign-in is remembered while the window is open):

```powershell
Connect-AzAccount -Tenant 'contoso.onmicrosoft.com' -SkipContextPopulation
```

* Replace `contoso.onmicrosoft.com` with your tenant's domain or its Tenant ID (Microsoft Entra admin center > **Overview** > **Tenant ID**). If your account only belongs to one tenant you may leave `-Tenant ...` out.
* A browser window opens. Choose your work account, approve MFA if asked, and wait for "You have signed in to Microsoft Azure PowerShell. You can close this window".
* `-SkipContextPopulation` stops PowerShell from searching your Azure subscriptions. You do not need one for this script, and the sign-in also works in tenants that have none.
* **No browser on this computer** (for example over SSH)? Add `-UseDeviceAuthentication`. PowerShell prints a web address and a short code; open the address on any device, type the code, sign in. Your tenant may block device-code sign-in (Microsoft recommends blocking it where possible); if it does, use a computer with a browser.

Expected result: the command prints a short table with your account name and tenant, or nothing at all (when `-SkipContextPopulation` is used). Check who you are signed in as:

```powershell
Get-AzContext | Select-Object -ExpandProperty Account
```

**3. Run the script with `-AuthMode AzPowerShell`.** It notices the existing sign-in and prints `Using the existing Azure PowerShell sign-in: <your account>`. If you skip step 2, the script signs you in itself (a browser window opens).

**4. Switch account or tenant later:** `Disconnect-AzAccount`, then `Connect-AzAccount` again.

**What to know about Option B.** You sign in through Microsoft's own "Azure PowerShell" application, not an app your organisation created. Your tenant cannot scope or review that app the way it can its own registration; some organisations restrict who may use it; and your sign-ins appear together with all other Azure PowerShell use. If your administrator has blocked it, you get an error like `AADSTS65001` or `AADSTS50105` at sign-in: ask them to allow it or use Option A. See [Troubleshooting: sign-in errors](TROUBLESHOOTING.md#sign-in-errors).

Next: [Step 6: find the environment URL](#step-6-find-the-environment-url), [Step 7: licences](#step-7-licences) and [Step 8: security roles](#step-8-security-roles-non-default-environments-only) still apply, then [check everything](#check-everything).

## Option A: your own app registration (steps 1 to 5)

> **Not live-tested.** This route is covered by offline tests only. Use it with `-AuthMode App`; the default is Option B.

Option A is a single-tenant **public client** with **no secret** and one **delegated** permission (Dataverse `user_impersonation`). "Public client" means it runs on your computer and cannot keep a secret. "Delegated" means the app can only do what the signed-in person can already do.

> The steps below use the [Microsoft Entra admin center](https://entra.microsoft.com). It asks you to sign in with an account that may register applications. If **App registrations** is greyed out or "New registration" is disabled, your tenant restricts who may register apps; ask your administrator to do steps 1 to 5 for you and send you the **Application (client) ID** and **Tenant ID**.

![App registration settings](images/app-registration-settings.png)

### Before you start (Option A)

| You need | Why |
| --- | --- |
| An account allowed to register applications in your Microsoft Entra tenant | Step 1. |
| An admin who can grant consent: at least **Cloud Application Administrator** or **Application Administrator** (or Privileged Role Administrator) | Step 5. These roles can grant tenant-wide consent for delegated permissions ([Microsoft Learn](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-admin-consent)). |
| A Planner premium licence for each person who will run the import | Step 7. |
| PowerShell 7.4+ and the ImportExcel module | To run the script. |

### Step 1: Register the app

Source: [Register a Dataverse app (public client)](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/walkthrough-register-app-azure-active-directory).

1. Sign in to the [Microsoft Entra admin center](https://entra.microsoft.com).
2. Go to **Entra ID > App registrations** and select **+ New registration**.
3. **Name:** something people will recognise, for example `M365-ImportPlannerPremium` (use your own naming convention).
4. **Supported account types:** **Accounts in this organizational directory only** (single tenant).
5. Leave **Redirect URI** empty for now (step 2 adds it) and select **Register**.
6. On the **Overview** page, copy:
   * **Application (client) ID**: this is `-ClientId`.
   * **Directory (tenant) ID**: this is `-TenantId` (a verified domain such as `contoso.onmicrosoft.com` also works).

> *No portal screenshot for this step: the Entra menus change often and this sign-in is optional. Follow the steps above and Microsoft Learn.*

If you skip this step, the script stops before the browser opens with **AADSTS700016** (app not found) and a link back here.

### Step 2: Add the redirect URI

Source: [Desktop app registration](https://learn.microsoft.com/en-us/entra/identity-platform/scenario-desktop-app-registration), [Redirect URI restrictions](https://learn.microsoft.com/en-us/entra/identity-platform/reply-url).

1. In the app, under **Manage**, select **Authentication**.
2. Select **Add a platform > Mobile and desktop applications**.
3. Add the custom redirect URI **`http://localhost`** exactly (lower case, no port, no trailing slash), and select **Configure**.

The script listens on a free local port (for example `http://localhost:53122/`). Microsoft ignores the port when it matches a `localhost` redirect URI, so one entry covers every port. This script needs no other platform (no Web or Single-page application entry).

> *No portal screenshot for this step (see the settings diagram near the top of this page).*

Missing or wrong redirect URI = **AADSTS50011**.

### Step 3: Allow public client flows

Source: [Desktop app registration > Enable public client flow](https://learn.microsoft.com/en-us/entra/identity-platform/scenario-desktop-app-registration).

1. Still in **Authentication**, under **Advanced settings**, set **Allow public client flows** to **Yes**.
2. Select **Save**.

This is required for `-SignIn DeviceCode`. If it is off and you use device code, sign-in fails with **AADSTS7000218**. The default browser sign-in (authorization code with PKCE) uses the redirect URI from step 2.

**Do not add a client secret or certificate.** This is a public client: it runs on your computer and cannot keep a secret. If a secret is sent, Entra answers **AADSTS700025**.

### Step 4: Add the Dataverse permission

Source: [Register a Dataverse app, steps 7-11](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/walkthrough-register-app-azure-active-directory).

1. Open **API permissions > + Add a permission**.
2. Select the **APIs my organization uses** tab, search for **Dataverse** and select it.
3. Select **Delegated permissions**, check **user_impersonation**, and select **Add permissions**.

That is the only permission the script needs. The script asks for the scope `<environment-url>/user_impersonation`, as Microsoft documents for public clients ([Dataverse OAuth](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/authenticate-oauth)).

> *No portal screenshot for this step (see the settings diagram near the top of this page).*

### Step 5: Grant admin consent

Source: [Grant tenant-wide admin consent](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-admin-consent).

1. An admin (at least Cloud Application Administrator) opens the app's **API permissions** page.
2. Select **Grant admin consent for <your organization>**, review, and select **Yes**.
3. The **Status** column shows a green check: **Granted for <your organization>**.

If the button is greyed out, your account cannot grant consent; ask an admin. Without consent, sign-in fails with **AADSTS65001** (or **AADSTS90094** / **AADSTS90095** when the admin consent workflow is on).

> *No portal screenshot for this step: after consent the Status column shows Granted.*

**Optional hardening** (your choice, not required by the script): in **Enterprise applications > the app > Properties**, set **Assignment required?** to **Yes** and assign only the people who will import plans ([Microsoft Learn](https://learn.microsoft.com/en-us/entra/identity-platform/howto-restrict-your-app-to-a-set-of-users)). People who are not assigned then get **AADSTS50105**. Microsoft notes that user consent is not allowed for an app that requires assignment, so grant admin consent (step 5).

## Step 6: Find the environment URL

Source: [View developer resources](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/view-download-developer-resources), [Deploying Project](https://learn.microsoft.com/en-us/project-for-the-web/deploying-project).

Planner premium plans live in a Dataverse environment. Microsoft provisions the tenant's **Default** environment automatically the first time Project for the web (Planner premium) is used, and that is where most tenants have their plans.

1. Go to [Power Apps](https://make.powerapps.com) and pick the environment in the top-right corner (usually the Default one, named after your organization).
2. Select **Settings** (gear icon, top right) > **Developer resources**.
3. Copy the **Web API endpoint** and turn it into the environment URL: remove `/api/data/v9.2` and remove `.api` from the host name. For example `https://contoso.api.crm2.dynamics.com/api/data/v9.2` gives `-OrgUrl https://contoso.crm2.dynamics.com`. The region number (crm, crm2, crm4 ...) depends on where the environment is. [Why: environment URL or Web API endpoint](LICENSES-AND-ACCESS.md#environment-url-or-web-api-endpoint-which-one-does-the-script-want).

The full walk-through, including what to do if you cannot open Power Apps, is in [LICENSES-AND-ACCESS.md](LICENSES-AND-ACCESS.md#find-the-environment-url-what-to-pass-as--orgurl).

> ![Power Apps Developer resources pane](images/power-apps-developer-resources.png)

If `-OrgUrl` points to an environment without Planner premium, CheckSetup reports that the Project tables do not exist.

## Step 7: Licences

Source: [Planner licensing](https://learn.microsoft.com/en-us/planner/licensing), [Project schedule APIs](https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/schedule-api-preview).

The person who runs the import needs a Planner premium subscription: **Planner Plan 1** or **Planner and Project Plan 3** (Microsoft's own setup script also accepts **Planner and Project Plan 5**). Without one, the first write fails with a licence error. The script cannot read licences from Dataverse, so CheckSetup only reminds you. How to check yours: [LICENSES-AND-ACCESS.md](LICENSES-AND-ACCESS.md#how-to-check-your-licence).

People you assign tasks to must exist as users in the environment. See [TROUBLESHOOTING.md#assignments](TROUBLESHOOTING.md#assignments).

## Step 8: Security roles (non-default environments only)

Source: [Security roles for Project for the web](https://learn.microsoft.com/en-us/project-for-the-web/project-for-the-web-security-roles).

* **Default environment:** nothing to do. Microsoft documents that users there only need a Project licence.
* **Other (Sandbox or Production) environments:** a Power Platform admin assigns the **Project User** and **Project Common** roles to each person who will import, in addition to the roles needed to sign in to the environment.

CheckSetup shows a warning if these roles are not assigned directly to you (they can also come from a team, which the script does not read). **In the Default environment this warning can be ignored**: in our live test the warning appeared and the import still worked.

## Check everything

```powershell
# Option B
./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode AzPowerShell -OrgUrl https://<org>.crm.dynamics.com

# Option A
./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode App -TenantId <tenant-id-or-domain> -ClientId <app-id> -OrgUrl https://<org>.crm.dynamics.com
```

CheckSetup is read-only. It checks the tenant, that the app exists (Option A), signs you in, calls WhoAmI, checks the Project tables and your roles, and, with `-ExcelPath` and `-PlanName`, whether the plan name is free and whether each assignee can be resolved. Results go to `setup_report.csv`.

What a good result looks like (values replaced with examples):

```text
[INFO] Using the existing Azure PowerShell sign-in: adele.vance@contoso.com
[OK]   Dataverse environment reached: https://contoso.crm.dynamics.com (user id 00000000-0000-0000-0000-000000000000).
[OK]   Sign-in and Dataverse: PASS - WhoAmI user 00000000-... in https://contoso.crm.dynamics.com
[OK]   Project tables: PASS - msdyn_project and msdyn_projecttask exist (Planner premium is deployed).
[WARN] Security roles: WARN - Not assigned directly: Project Common. Needed in a non-default environment ...
[WARN] Licence: INFO - Not readable from Dataverse. You need Planner Plan 1 or Planner and Project Plan 3 ...
[OK]   CheckSetup finished: 7 checks, 0 failed. Report: ./planner_import_.../setup_report.csv. Nothing was changed.
```

"0 failed" is what you need. The `Licence` line is always an INFO reminder. Anything marked `FAIL` must be fixed; see [Troubleshooting](TROUBLESHOOTING.md).

## Removing the setup

* **Option B:** `Disconnect-AzAccount` signs you out. Nothing else was created.
* **Option A:** delete the app registration in **Entra ID > App registrations**. Microsoft documents that a deleted application can be restored within 30 days and is permanently deleted after that ([Microsoft Learn](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/restore-application)).
* Plans you already imported stay as they are in both cases.
