#Requires -Version 7.4

<#
.SYNOPSIS
    Imports tasks from an Excel template into a NEW Microsoft Planner premium plan, as the signed-in person.

.DESCRIPTION
    NEW TO POWERSHELL? Start with docs/STEP-BY-STEP.md: it walks you from an empty computer to a finished import,
    one copy-and-paste command at a time. Every error message of this script is explained in docs/TROUBLESHOOTING.md.

    Planner premium plans (formerly Project for the web) are stored in Microsoft Dataverse. The Microsoft Graph Planner
    API only reaches basic plans. The documented write path for premium plans is the
    Project schedule API (msdyn_CreateProjectV1, msdyn_CreateTeamMemberV1 and msdyn_ExecuteOperationSetV3) on the
    Dataverse Web API. Microsoft documents that only users with a Microsoft Project licence can use these APIs:
    application users, system users and integration users are refused. So this script always runs DELEGATED, as a
    licensed person, and never with a client secret or certificate.

    What it creates, in one new plan:
      buckets, labels (renames the plan's built-in labels), goals, summary tasks and subtasks (up to 10 levels),
      start/finish dates, duration, effort, priority, percent complete, notes, assignments (when the person can be
      resolved; otherwise a warning and the task stays unassigned) and finish-to-start dependencies.

    MODES
      Validate    Offline. Reads and checks the Excel file. No sign-in, no network. Default when only -ExcelPath is given.
      CheckSetup  Read-only. Checks the tenant, the app registration, sign-in, the Dataverse environment, the Project
                  tables and your security roles, and (with -ExcelPath) whether each assignee can be resolved.
      Import      Validates, then creates the new plan and loads it. WRITE. Resumable: run the same command again.
      Verify      Read-only. Compares the plan with the Excel file and the manifest; writes verify_report.csv.
      Undo        Deletes everything the manifest lists (dependencies, links, assignments, tasks, buckets, goals,
                  team members) and renames labels back. WRITE. The plan itself cannot be deleted through the
                  Project schedule API; the script prints the exact steps to delete it in Planner.

    SAFETY
      -DryRun          No sign-in and no network call. Builds every payload and writes it to <OutputFolder>/dryrun/.
      -WhatIf          Signs in and reads, but skips every write; payloads are saved for review.
      Writes ask for confirmation (ConfirmImpact High) unless -Confirm:$false is passed.
      -NonInteractive  Never prompts; fails with a clear message when a value is missing.
      Each batch is one operation set, which Microsoft documents as a unit of work processed in a single
      transaction. A manifest (CSV) records every created item after every batch, so Import can resume and Undo can
      remove exactly what was created.

    EXIT CODES
      0  Finished without problems.
      1  The run stopped with an error (the message says what to do).
      2  A parameter or value is missing or invalid (for example with -NonInteractive).
      3  CheckSetup found a failed check, or Verify found differences. Nothing was changed.

    FILES IT WRITES (all inside -OutputFolder; nothing is written anywhere else)
      logs/*.log, validation.json, manifest.csv (every item created: the resume and Undo list), payloads/ (what was sent),
      dryrun/ (the payloads of a -DryRun),
      setup_report.csv (CheckSetup), verify_report.csv (Verify).

    AUTHENTICATION (see docs/SETUP.md)
      -AuthMode AzPowerShell  (default) No app registration needed: Connect-AzAccount + Get-AzAccessToken (Az.Accounts),
                              as in Microsoft's Dataverse Web API PowerShell quickstart. This is the only sign-in
                              that was tested end to end against a live tenant.
                              Run  Connect-AzAccount  yourself first (add -Tenant <id> if you have several tenants);
                              the script then reuses that sign-in.
      -AuthMode App           Your own single-tenant, public-client app registration (no secret) with the
                              Dataverse delegated permission user_impersonation. Sign-in with the system browser
                              (authorization code + PKCE on http://localhost) or -SignIn DeviceCode.
                              NOT LIVE-TESTED: covered by offline tests only.
      Tokens stay in memory only. Nothing secret is written to disk or to the log.

.PARAMETER Mode
    Validate | CheckSetup | Import | Verify | Undo. Prompted when missing.

.PARAMETER ExcelPath
    Path to the filled template (.xlsx), or a .csv export of its Tasks sheet (fallback when ImportExcel is missing).

.PARAMETER WorksheetName
    Sheet that holds the tasks. Default: Tasks.

.PARAMETER BucketsWorksheetName
    Optional sheet listing allowed bucket names (column BucketName) in display order. Default: Buckets.
    When the sheet exists, any Bucket value in the Tasks sheet that is not listed is an error.

.PARAMETER PlanName
    Name of the new plan. Prompted when missing. A plan with the same name must not already exist (unless resuming).

.PARAMETER OrgUrl
    Dataverse environment URL, for example https://contoso.crm.dynamics.com (regional hosts such as crm4 also work).
    Where to find it: Power Apps (make.powerapps.com) > select the environment (top right) > Settings (gear) > Developer resources > Web API endpoint; use the part before /api/data and remove .api from the host name.
    Planner premium plans normally live in the tenant's Default environment.

.PARAMETER TenantId
    Directory (tenant) ID as a GUID, or a verified domain such as contoso.onmicrosoft.com.
    Where to find it: Microsoft Entra admin center > Overview > Tenant ID. Required for -AuthMode App.

.PARAMETER ClientId
    Application (client) ID of the app registration described in docs/SETUP.md.
    Where to find it: Microsoft Entra admin center > App registrations > your app > Overview.

.PARAMETER AuthMode
    AzPowerShell (default, live-tested) or App (your own app registration, not live-tested). See AUTHENTICATION above.

.PARAMETER SignIn
    Browser (default: system browser, authorization code with PKCE, http://localhost redirect) or DeviceCode.
    Microsoft recommends blocking device code flow where possible, so your tenant may refuse DeviceCode.

.PARAMETER NoBrowserLaunch
    Browser sign-in: print the sign-in URL instead of opening the default browser, so you can paste it into a
    private (InPrivate/Incognito) window on the same computer.

.PARAMETER OutputFolder
    Folder for logs, payloads, manifests and reports. Default: ./planner_import_<yyyyMMdd_HHmmss>.
    To resume an Import, Verify or Undo, point it at the folder of the earlier run.

.PARAMETER ManifestPath
    Manifest CSV to use (default: manifest.csv in OutputFolder).

.PARAMETER TimeZoneId
    Time zone of the dates in the Excel file, for example 'America/Bogota' or 'SA Pacific Standard Time'.
    Default: this computer's time zone. Note: when the script can read the new plan's own working calendar, it sends
    all dates in that calendar instead (it logs a line saying so), so the days in Planner match the days in your file.

.PARAMETER WorkDayStart
    Local time added to StartDate, default 08:00.

.PARAMETER WorkDayEnd
    Local time added to FinishDate, default 17:00.

.PARAMETER BatchSize
    Operations per operation set, 1-100 (default 100). Microsoft's limit is 200; this script stays at or below 100.

.PARAMETER NoAssignments
    Do not create team members or assignments (AssigneeUPN is ignored).

.PARAMETER WaitForLabels
    Import: only needed if the new plan has no labels yet. In the live test every new plan already had its 25 built-in
    labels, but Microsoft Learn says labels are created the first time a plan is opened, so this switch is kept as a
    safety net: the script pauses, asks you to open the plan in Planner, then continues. Without it, label steps are
    skipped and you run the same Import command again.

.PARAMETER ConfirmPlanName
    Undo: must equal the plan name exactly, or nothing is deleted.

.PARAMETER SkipAppProbe
    CheckSetup/Import with -AuthMode App: skip the pre-sign-in check that the app registration exists.

.PARAMETER DryRun
    Offline: build all payloads without signing in.

.PARAMETER NonInteractive
    Never prompt; fail with a clear message instead.

.PARAMETER Help
    Show this help and exit.

.EXAMPLE
    ./Import-PlannerPremiumFromExcel.ps1 -Help
    Shows this help. Running the script with no parameters shows a short quick-start instead.

.EXAMPLE
    ./Import-PlannerPremiumFromExcel.ps1 -ExcelPath ./templates/PlannerImportTemplate.xlsx
    Validates the file offline and prints a summary. Nothing is sent anywhere.

.EXAMPLE
    ./Import-PlannerPremiumFromExcel.ps1 -Mode Import -ExcelPath ./plan.xlsx -PlanName 'Website relaunch' -DryRun
    Builds every payload offline into ./planner_import_<stamp>/dryrun/ and prints the operation counts.

.EXAMPLE
    ./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode App -TenantId contoso.onmicrosoft.com -ClientId <app-id> -OrgUrl https://contoso.crm.dynamics.com -ExcelPath ./plan.xlsx
    The app-registration route (not live-tested). Read-only: checks the app registration, sign-in, environment, Project tables, roles and assignees.

.EXAMPLE
    Connect-AzAccount -Tenant contoso.onmicrosoft.com
    ./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode AzPowerShell -OrgUrl https://contoso.crm.dynamics.com -ExcelPath ./plan.xlsx
    The default sign-in (Azure PowerShell, no app registration): sign in once, then run a read-only setup check.

.EXAMPLE
    ./Import-PlannerPremiumFromExcel.ps1 -Mode Verify -OutputFolder ./run1 -AuthMode AzPowerShell -OrgUrl https://contoso.crm.dynamics.com -ExcelPath ./plan.xlsx
    Read-only: compares the plan with the Excel file after an import (100 checks for a 12-task plan).

.EXAMPLE
    ./Import-PlannerPremiumFromExcel.ps1 -Mode Import -AuthMode App -TenantId contoso.onmicrosoft.com -ClientId <app-id> -OrgUrl https://contoso.crm.dynamics.com -ExcelPath ./plan.xlsx -PlanName 'Website relaunch' -OutputFolder ./run1
    Creates the plan and loads it. Asks for confirmation before the first write. Re-run the same command to resume.

.EXAMPLE
    ./Import-PlannerPremiumFromExcel.ps1 -Mode Undo -OutputFolder ./run1 -ConfirmPlanName 'Website relaunch' -AuthMode App -TenantId contoso.onmicrosoft.com -ClientId <app-id> -OrgUrl https://contoso.crm.dynamics.com
    Removes everything run1 created, then prints how to delete the (now empty) plan in Planner.

.NOTES
    Name     : Import-PlannerPremiumFromExcel.ps1
    Version  : 1.0.0 - 2026-12-13 - first public version. Live-tested on 2026-12-12/13 with -AuthMode AzPowerShell (import, verify and undo of a 12-task plan);
               the -AuthMode App sign-in is covered by offline tests only. See CHANGELOG.md.
    Author   : jmanuelng
    License  : MIT
    Requires : PowerShell 7.4+; module ImportExcel (Install-Module ImportExcel -Scope CurrentUser) for .xlsx;
               module Az.Accounts for the default -AuthMode AzPowerShell.
    Licence and role prerequisites: a Planner premium subscription for the person who runs it (Planner Plan 1 or
    Planner and Project Plan 3), and the Project User and Project Common roles in a non-default environment.

    Credits (adapt and adopt): the batching, manifest, resume, metadata lookups, operation-set polling and the
    engine lessons (one goal per task, no goals on summary tasks, effort/duration re-send after assignment, '<' sent
    as &lt;, dates repaired BEFORE dependencies are created) are adapted from the author's earlier private load
    script (v1.4, 2026-12-06), which loaded a 397-task plan.

    Sources (Microsoft Learn, checked 2026-12-11):
      https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/schedule-api-preview
      https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/scheduling-apis-powerautomate-v3
      https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/project-schedule-api-performance
      https://learn.microsoft.com/en-us/project-for-the-web/project-for-the-web-limits-and-boundaries
      https://learn.microsoft.com/en-us/project-for-the-web/project-for-the-web-security-roles
      https://learn.microsoft.com/en-us/planner/licensing
      https://learn.microsoft.com/en-us/power-apps/developer/data-platform/authenticate-oauth
      https://learn.microsoft.com/en-us/power-apps/developer/data-platform/walkthrough-register-app-azure-active-directory
      https://learn.microsoft.com/en-us/power-apps/developer/data-platform/webapi/quick-start-ps
      https://learn.microsoft.com/en-us/power-apps/developer/data-platform/api-limits
      https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow
      https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-device-code
      https://learn.microsoft.com/en-us/entra/identity-platform/scenario-desktop-app-registration
      https://learn.microsoft.com/en-us/entra/identity-platform/reply-url
      https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes
      https://learn.microsoft.com/en-us/entra/identity/conditional-access/concept-authentication-flows
      https://learn.microsoft.com/en-us/power-apps/developer/data-platform/view-download-developer-resources
      https://learn.microsoft.com/en-us/project-for-the-web/deploying-project
      https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-admin-consent
      https://learn.microsoft.com/en-us/entra/identity-platform/v2-protocols-oidc
      https://learn.microsoft.com/en-us/entra/identity-platform/refresh-tokens
      https://support.microsoft.com/en-us/planner/delete-a-task-or-plan
    Docs: https://github.com/jmanuelng/M365_ImportPlannerPremium
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [ValidateSet('Validate', 'CheckSetup', 'Import', 'Verify', 'Undo')][string]$Mode,
    [string]$ExcelPath,
    [string]$WorksheetName = 'Tasks',
    [string]$BucketsWorksheetName = 'Buckets',
    [string]$PlanName,
    [string]$OrgUrl,
    [string]$TenantId,
    [string]$ClientId,
    [ValidateSet('App', 'AzPowerShell')][string]$AuthMode = 'AzPowerShell',
    [ValidateSet('Browser', 'DeviceCode')][string]$SignIn = 'Browser',
    [switch]$NoBrowserLaunch,
    [string]$OutputFolder,
    [string]$ManifestPath,
    [string]$TimeZoneId,
    [ValidatePattern('^\d{2}:\d{2}$')][string]$WorkDayStart = '08:00',
    [ValidatePattern('^\d{2}:\d{2}$')][string]$WorkDayEnd = '17:00',
    [ValidateRange(1, 100)][int]$BatchSize = 100,
    [switch]$NoAssignments,
    [switch]$WaitForLabels,
    [string]$ConfirmPlanName,
    [switch]$SkipAppProbe,
    [switch]$DryRun,
    [switch]$NonInteractive,
    [switch]$Help
)

Set-StrictMode -Version Latest
$script:ExitCode = 1      # 0 ok, 1 error, 2 missing/invalid parameter, 3 CheckSetup failed or Verify found differences
$script:LogFile = $null   # set once the output folder is known; Write-ImportLog only writes to the file after that
$ErrorActionPreference = 'Stop'
$script:ToolName = 'Import-PlannerPremiumFromExcel'
$script:ToolVersion = '1.0.0'
$script:DocsUrl = 'https://github.com/jmanuelng/M365_ImportPlannerPremium/blob/main/docs'

# =====================================================================================================================
# Constants (from Microsoft Learn unless marked "observed")
# =====================================================================================================================
$script:Limits = [ordered]@{
    MaxTasks           = 3000   # Project for the web limits and boundaries
    MaxLinksPerProject = 2000   # successor links per project
    MaxLinksPerTask    = 20     # successor + predecessor per task
    MaxLevels          = 10     # hierarchy levels
    MaxGoals           = 10     # goals per project
    MaxResources       = 300    # resources per project
    MaxResourcesTask   = 20     # resources per task
    MaxLeafDuration    = 1250   # days, leaf task
    MaxProjectDuration = 3650   # days
    MaxOpsPerSet       = 200    # Project schedule API: operations per operation set
    MinDate            = [datetime]'2000-01-01'
    MaxDate            = [datetime]'2149-12-31'
}
# Template columns. Required columns must exist; the rest are optional.
$script:Columns = [ordered]@{
    TaskId          = @{ Required = $true;  Help = 'Unique ID of the row, for example 1, 1.1 or T-001. Used by ParentId and Predecessors.' }
    ParentId        = @{ Required = $false; Help = 'TaskId of the parent (summary) task. Blank = top level.' }
    Title           = @{ Required = $true;  Help = 'Task name.' }
    Bucket          = @{ Required = $false; Help = 'Bucket name. Blank = parent bucket, or the first bucket for top-level tasks.' }
    Labels          = @{ Required = $false; Help = 'Label names separated by semicolons.' }
    Goal            = @{ Required = $false; Help = 'One goal name. Not allowed on summary tasks.' }
    Priority        = @{ Required = $false; Help = 'Urgent, Important, Medium or Low.' }
    StartDate       = @{ Required = $false; Help = 'Excel date or yyyy-MM-dd.' }
    FinishDate      = @{ Required = $false; Help = 'Excel date or yyyy-MM-dd. Not before StartDate.' }
    DurationDays    = @{ Required = $false; Help = 'Working days (number >= 0). Leaf tasks only.' }
    EffortHours     = @{ Required = $false; Help = 'Hours (number >= 0). Leaf tasks only.' }
    Predecessors    = @{ Required = $false; Help = 'TaskIds this task waits for (finish-to-start), separated by semicolons.' }
    AssigneeUPN     = @{ Required = $false; Help = 'Sign-in name (UPN) of each assignee, separated by semicolons.' }
    PercentComplete = @{ Required = $false; Help = 'Whole number 0-100.' }
    Notes           = @{ Required = $false; Help = 'Task notes (plain text).' }
}
$script:PriorityNames = 'Urgent', 'Important', 'Medium', 'Low'

# =====================================================================================================================
# Small helpers
# =====================================================================================================================
function Exit-WithError {
    # Stops the run with one clear, user-facing message. Every message says what is wrong and what to do.
    # -Code 2 marks a missing or invalid parameter (the exit code of the run is then 2, as documented).
    param([Parameter(Mandatory)][string]$Message, [string]$Doc, [int]$Code = 1)
    $script:ExitCode = $Code
    $m = $Message
    if ($Doc) { $m += " See $($script:DocsUrl)/$Doc" }
    throw [System.InvalidOperationException]::new($m)
}
function Test-IsGuid([string]$Value) { $g = [guid]::Empty; return [guid]::TryParse($Value, [ref]$g) }
function Write-ImportLog {
    param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'OK')][string]$Level = 'INFO')
    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    $color = @{ INFO = 'Gray'; WARN = 'Yellow'; ERROR = 'Red'; OK = 'Green' }[$Level]
    Write-Host $line -ForegroundColor $color
    if ($script:LogFile) { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding utf8 }
}
function Save-Json {
    param($InputObject, [string]$Path)
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Path) | Out-Null
    ConvertTo-Json -InputObject $InputObject -Depth 20 | Set-Content -LiteralPath $Path -Encoding utf8
}
function Split-Batch {
    param([object[]]$Items, [int]$Size)
    for ($i = 0; $i -lt $Items.Count; $i += $Size) { , @($Items[$i..([Math]::Min($i + $Size, $Items.Count) - 1)]) }
}
function Read-Value {
    # Prompts for a missing value with a format check and where-to-find guidance. Never used with -NonInteractive.
    param([string]$Name, [string]$Prompt, [string]$Regex, [string]$Hint, [bool]$Required = $true)
    if ($NonInteractive) {
        if ($Required) { Exit-WithError "-$Name is required with -NonInteractive. $Hint" 'TROUBLESHOOTING.md#parameter-errors' 2 }
        return $null
    }
    while ($true) {
        Write-Host "  $Hint" -ForegroundColor DarkGray
        $v = Read-Host $Prompt
        if ([string]::IsNullOrWhiteSpace($v)) { if ($Required) { Write-Host '  A value is required.' -ForegroundColor Yellow; continue } else { return $null } }
        $v = $v.Trim().Trim('"').Trim("'")
        if ($Regex -and $v -notmatch $Regex) { Write-Host "  That does not look right. $Hint" -ForegroundColor Yellow; continue }
        return $v
    }
}
function Get-ColumnLetter([int]$Index) {
    # 1 -> A, 27 -> AA
    $s = ''
    while ($Index -gt 0) { $m = ($Index - 1) % 26; $s = [char](65 + $m) + $s; $Index = [int](($Index - $m - 1) / 26) }
    return $s
}
function Get-EditDistance([string]$A, [string]$B) {
    $a1 = $A.ToLowerInvariant(); $b1 = $B.ToLowerInvariant()
    $d = New-Object 'int[,]' ($a1.Length + 1), ($b1.Length + 1)
    for ($i = 0; $i -le $a1.Length; $i++) { $d[$i, 0] = $i }
    for ($j = 0; $j -le $b1.Length; $j++) { $d[0, $j] = $j }
    for ($i = 1; $i -le $a1.Length; $i++) {
        for ($j = 1; $j -le $b1.Length; $j++) {
            $cost = if ($a1[$i - 1] -eq $b1[$j - 1]) { 0 } else { 1 }
            $d[$i, $j] = [Math]::Min([Math]::Min($d[($i - 1), $j] + 1, $d[$i, ($j - 1)] + 1), $d[($i - 1), ($j - 1)] + $cost)
        }
    }
    return $d[$a1.Length, $b1.Length]
}
function Get-ClosestColumn([string]$Name) {
    $best = $null; $bestD = 99
    foreach ($c in $script:Columns.Keys) { $dd = Get-EditDistance $Name $c; if ($dd -lt $bestD) { $bestD = $dd; $best = $c } }
    if ($bestD -le 3) { return $best } else { return $null }
}

# =====================================================================================================================
# Sign-in (delegated only). Tokens are kept in memory, never written to disk or to the log.
# =====================================================================================================================
$script:Auth = @{ AccessToken = $null; Expires = [datetime]::MinValue; RefreshToken = $null }
$script:AadHints = [ordered]@{
    # Microsoft Entra error codes (reference-error-codes) -> what to do.
    'AADSTS700016'  = 'The app registration (ClientId) was not found in this tenant. Check -ClientId and -TenantId, or create the app as described in SETUP.md step 1.'
    'AADSTS90002'   = 'The tenant was not found. Check -TenantId (Entra admin center > Overview > Tenant ID).'
    'AADSTS50194'   = 'The app is single-tenant, so -TenantId must be your tenant ID or domain (not common).'
    'AADSTS7000218' = 'The app is not set as a public client. In the app registration > Authentication > Advanced settings, set "Allow public client flows" to Yes (SETUP.md step 3).'
    'AADSTS700025'  = 'The app is a public client; no secret should be configured or sent. Remove client secrets from the app if you added any.'
    'AADSTS50011'   = 'The redirect URI is not registered. Add the platform "Mobile and desktop applications" with redirect URI http://localhost (SETUP.md step 2).'
    'AADSTS65001'   = 'Consent is missing for the Dataverse user_impersonation permission. An admin must grant consent (SETUP.md step 5).'
    'AADSTS90094'   = 'Administrator consent is required. Ask an admin to grant consent for the app (SETUP.md step 5).'
    'AADSTS90095'   = 'Administrator consent is required (admin consent workflow). Ask an admin to approve the request (SETUP.md step 5).'
    'AADSTS65004'   = 'Consent was declined. Sign in again and accept, or ask an admin to grant consent (SETUP.md step 5).'
    'AADSTS500011'  = 'The Dataverse resource was not found in this tenant. Check -OrgUrl and that the environment exists in this tenant (SETUP.md step 6).'
    'AADSTS50105'   = 'The app requires user assignment and you are not assigned. Ask an admin to assign you to the app in Enterprise applications > Users and groups.'
    'AADSTS7000112' = 'The app is disabled in this tenant. Ask an admin to enable sign-in for the app in Enterprise applications > Properties.'
    'AADSTS53003'   = 'A Conditional Access policy blocked the sign-in. If device code flow is blocked, use -SignIn Browser. Otherwise check the sign-in logs with your admin.'
    'AADSTS530035'  = 'Security defaults blocked the request. Use -SignIn Browser and complete MFA.'
    'AADSTS50076'   = 'Multifactor authentication is required. Sign in again and complete MFA.'
    'AADSTS50079'   = 'You must register for multifactor authentication first (https://aka.ms/mysecurityinfo).'
    'AADSTS50034'   = 'The account does not exist in this tenant. Sign in with an account of the tenant given in -TenantId.'
    'AADSTS50020'   = 'The account is from another tenant. Sign in with an account of the tenant given in -TenantId.'
    'AADSTS50126'   = 'Wrong user name or password.'
}
function Get-AadHint([string]$Text) {
    foreach ($k in $script:AadHints.Keys) { if ($Text -match "\b$k\b") { return "$k - $($script:AadHints[$k])" } }
    return $null
}
function Get-LoginHost { return 'https://login.microsoftonline.com' }
function Get-DataverseScope { return "$OrgUrl/user_impersonation offline_access openid profile" }   # Learn: public clients use <environment-url>/user_impersonation
function ConvertTo-Base64Url([byte[]]$Bytes) { return [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_') }
function Get-ErrorText($ErrorRecord) {
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { return $ErrorRecord.ErrorDetails.Message }
    return $ErrorRecord.Exception.Message
}
function Invoke-TokenRequest {
    # POST to the v2.0 token endpoint; turns Entra errors into one clear message.
    param([hashtable]$Body, [switch]$AllowPending)
    try {
        return Invoke-RestMethod -Method POST -Uri "$(Get-LoginHost)/$TenantId/oauth2/v2.0/token" -Body $Body -ContentType 'application/x-www-form-urlencoded'
    }
    catch {
        $raw = Get-ErrorText $_
        $err = $null; try { $err = $raw | ConvertFrom-Json } catch { Write-Verbose 'Token error body is not JSON.' }
        if ($AllowPending -and $err -and $err.error -in 'authorization_pending', 'slow_down') { return [pscustomobject]@{ pending = $err.error } }
        $desc = if ($err -and $err.PSObject.Properties['error_description']) { ($err.error_description -split '\r?\n')[0] } else { $raw }
        $hint = Get-AadHint $desc
        if ($hint) { Exit-WithError "Sign-in failed: $hint" 'TROUBLESHOOTING.md#sign-in-errors' }
        Exit-WithError "Sign-in failed: $desc" 'TROUBLESHOOTING.md#sign-in-errors'
    }
}
function Save-TokenResponse($Response) {
    $script:Auth.AccessToken = $Response.access_token
    $script:Auth.Expires = (Get-Date).AddSeconds([int]$Response.expires_in)
    if ($Response.PSObject.Properties['refresh_token'] -and $Response.refresh_token) { $script:Auth.RefreshToken = $Response.refresh_token }
}
function Test-AppRegistration {
    # Read-only probe BEFORE anyone signs in: asks the device-authorization endpoint for a code with this ClientId.
    # Entra answers AADSTS700016 when the app does not exist in the tenant and AADSTS90002 when the tenant does not exist.
    # No one signs in; the unused code simply expires. Skip with -SkipAppProbe.
    # Only 'app not found' and 'tenant not found' stop the run here. Any other answer (for example a tenant setting
    # about device code or public client flows) is only a warning: the real sign-in below reports it precisely.
    if ($SkipAppProbe) { Write-ImportLog 'App probe skipped (-SkipAppProbe).' 'WARN'; return }
    try {
        $probe = @{ Method = 'POST'; Uri = "$(Get-LoginHost)/$TenantId/oauth2/v2.0/devicecode"; ContentType = 'application/x-www-form-urlencoded'; Body = @{ client_id = $ClientId; scope = (Get-DataverseScope) } }
        $null = Invoke-RestMethod @probe
        Write-ImportLog "App registration $ClientId exists in tenant $TenantId." 'OK'
    }
    catch {
        $raw = Get-ErrorText $_
        $hint = Get-AadHint $raw
        if ($raw -match '\bAADSTS(700016|90002)\b') { Exit-WithError "App check failed: $hint" 'SETUP.md#step-1-register-the-app' }
        Write-ImportLog "App check inconclusive ($(if ($hint) { $hint } else { $raw.Substring(0, [Math]::Min(300, $raw.Length)) })). Continuing to sign-in." 'WARN'
    }
}
function Get-FreeTcpPort {
    $l = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
    $l.Start(); $port = ([System.Net.IPEndPoint]$l.LocalEndpoint).Port; $l.Stop()
    return $port
}
function Open-SystemBrowser([string]$Url) {
    if ($IsWindows) { Start-Process $Url; return $true }
    if ($IsMacOS) { & open $Url; return $true }
    if (Get-Command xdg-open -ErrorAction SilentlyContinue) { & xdg-open $Url *> $null; return $true }
    return $false
}
function Connect-WithBrowser {
    # OAuth 2.0 authorization code flow with PKCE (S256) and a loopback redirect, as Learn describes for public desktop clients.
    $verifierBytes = [byte[]]::new(32); [System.Security.Cryptography.RandomNumberGenerator]::Fill($verifierBytes)
    $verifier = ConvertTo-Base64Url $verifierBytes
    $challenge = ConvertTo-Base64Url ([System.Security.Cryptography.SHA256]::HashData([Text.Encoding]::ASCII.GetBytes($verifier)))
    $stateBytes = [byte[]]::new(16); [System.Security.Cryptography.RandomNumberGenerator]::Fill($stateBytes)
    $state = ConvertTo-Base64Url $stateBytes
    $port = Get-FreeTcpPort
    $redirect = "http://localhost:$port/"   # Learn: the port is ignored when matching a localhost redirect URI
    $q = [ordered]@{ client_id = $ClientId; response_type = 'code'; redirect_uri = $redirect; response_mode = 'query'; scope = (Get-DataverseScope)
        state = $state; code_challenge = $challenge; code_challenge_method = 'S256'; prompt = 'select_account' }
    $url = "$(Get-LoginHost)/$TenantId/oauth2/v2.0/authorize?" + (($q.GetEnumerator() | ForEach-Object { "$($_.Key)=$([uri]::EscapeDataString([string]$_.Value))" }) -join '&')
    $listener = [System.Net.HttpListener]::new(); $listener.Prefixes.Add($redirect); $listener.Start()
    try {
        if ($NoBrowserLaunch -or -not (Open-SystemBrowser $url)) {
            Write-Host ''
            Write-Host 'Open this URL in a browser ON THIS COMPUTER (a private/Incognito window is fine) and sign in:' -ForegroundColor Cyan
            Write-Host $url
            Write-Host ''
        }
        else { Write-ImportLog 'A browser window opened for sign-in. Complete sign-in and MFA there.' }
        $task = $listener.GetContextAsync()
        if (-not $task.Wait([TimeSpan]::FromMinutes(5))) { Exit-WithError 'Sign-in timed out after 5 minutes. Run the command again.' 'TROUBLESHOOTING.md#sign-in-errors' }
        $ctx = $task.Result
        $qs = [System.Web.HttpUtility]::ParseQueryString($ctx.Request.Url.Query)
        $html = '<html><body style="font-family:sans-serif"><h3>Sign-in finished. You can close this window and return to PowerShell.</h3></body></html>'
        $buf = [Text.Encoding]::UTF8.GetBytes($html); $ctx.Response.ContentType = 'text/html'; $ctx.Response.OutputStream.Write($buf, 0, $buf.Length); $ctx.Response.Close()
    }
    finally { $listener.Stop(); $listener.Close() }
    if ($qs['error']) {
        $desc = "$($qs['error']): $($qs['error_description'])"
        $hint = Get-AadHint $desc
        if ($hint) { Exit-WithError "Sign-in failed: $hint" 'TROUBLESHOOTING.md#sign-in-errors' }
        Exit-WithError "Sign-in failed: $desc" 'TROUBLESHOOTING.md#sign-in-errors'
    }
    if ($qs['state'] -ne $state) { Exit-WithError 'Sign-in reply did not match this request (state mismatch). Run the command again.' 'TROUBLESHOOTING.md#sign-in-errors' }
    $r = Invoke-TokenRequest @{ client_id = $ClientId; grant_type = 'authorization_code'; code = $qs['code']; redirect_uri = $redirect; code_verifier = $verifier; scope = (Get-DataverseScope) }
    Save-TokenResponse $r
}
function Connect-WithDeviceCode {
    $dc = $null
    try { $dc = Invoke-RestMethod -Method POST -Uri "$(Get-LoginHost)/$TenantId/oauth2/v2.0/devicecode" -ContentType 'application/x-www-form-urlencoded' -Body @{ client_id = $ClientId; scope = (Get-DataverseScope) } }
    catch {
        $raw = Get-ErrorText $_
        $hint = Get-AadHint $raw; if ($hint) { Exit-WithError "Sign-in failed: $hint" 'TROUBLESHOOTING.md#sign-in-errors' }
        throw
    }
    Write-Host ''
    Write-Host $dc.message -ForegroundColor Cyan   # Microsoft's own instruction text: URL + one-time code. Never share the code.
    Write-Host ''
    $interval = [Math]::Max(5, [int]$dc.interval); $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds $interval
        $r = Invoke-TokenRequest -AllowPending @{ client_id = $ClientId; grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; device_code = $dc.device_code }
        if ($r.PSObject.Properties['pending']) { if ($r.pending -eq 'slow_down') { $interval += 5 }; continue }
        Save-TokenResponse $r; return
    }
    Exit-WithError 'The device code expired before sign-in finished. Run the command again.' 'TROUBLESHOOTING.md#sign-in-errors'
}
function Connect-Person {
    if ($AuthMode -eq 'AzPowerShell') {
        if (-not (Get-Module -ListAvailable Az.Accounts)) { Exit-WithError 'Az.Accounts is not installed. Run: Install-Module Az.Accounts -Scope CurrentUser, or use -AuthMode App.' 'SETUP.md#option-b-azure-powershell-no-app-registration' }
        Import-Module Az.Accounts -ErrorAction Stop
        $ctx = Get-AzContext -ErrorAction SilentlyContinue
        if ($ctx -and $ctx.Account -and (-not $TenantId -or $ctx.Tenant.Id -eq $TenantId)) { Write-ImportLog "Using the existing Azure PowerShell sign-in: $($ctx.Account.Id)"; return }
        $a = @{ ErrorAction = 'Stop'; SkipContextPopulation = $true }
        if ($TenantId) { $a.Tenant = $TenantId }
        if ($SignIn -eq 'DeviceCode') { $a.UseDeviceAuthentication = $true }
        Connect-AzAccount @a | Out-Null
        return
    }
    Write-ImportLog "Signing in (app $ClientId, tenant $TenantId, method $SignIn). Approve MFA yourself; never share a code."
    if ($SignIn -eq 'DeviceCode') { Connect-WithDeviceCode } else { Connect-WithBrowser }
    Write-ImportLog 'Signed in.' 'OK'
}
function Get-AccessToken {
    if ($AuthMode -eq 'AzPowerShell') {
        $p = @{ ResourceUrl = $OrgUrl; AsSecureString = $true; ErrorAction = 'Stop' }
        if ($TenantId) { $p.TenantId = $TenantId }
        $t = Get-AzAccessToken @p
        return (ConvertFrom-SecureString -SecureString $t.Token -AsPlainText)
    }
    if ($script:Auth.AccessToken -and $script:Auth.Expires -gt (Get-Date).AddMinutes(5)) { return $script:Auth.AccessToken }
    if ($script:Auth.RefreshToken) {
        $r = Invoke-TokenRequest @{ client_id = $ClientId; grant_type = 'refresh_token'; refresh_token = $script:Auth.RefreshToken; scope = (Get-DataverseScope) }
        Save-TokenResponse $r; return $script:Auth.AccessToken
    }
    Connect-Person
    return $script:Auth.AccessToken
}


# =====================================================================================================================
# Reading the Excel template (all offline)
# =====================================================================================================================
function ConvertTo-CellText($Value) {
    # Normalises a cell value to trimmed text. Whole numbers lose ".0" so a TaskId typed as 12 stays "12".
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) { return $Value.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
    if ($Value -is [double] -or $Value -is [decimal] -or $Value -is [single]) {
        $d = [double]$Value
        if ($d -eq [Math]::Floor($d) -and [Math]::Abs($d) -lt 1e15) { return ([long]$d).ToString([Globalization.CultureInfo]::InvariantCulture) }
        return $d.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
    }
    return ([string]$Value).Trim()
}
function Read-TaskSheet {
    # Returns @{ Source; Sheet; Headers = @(@{Name; Index; Letter}); Rows = @(@{ Row; Values }); Buckets = $null | string[] }
    param([Parameter(Mandatory)][string]$Path, [string]$Sheet = 'Tasks', [string]$BucketsSheet = 'Buckets')
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { Exit-WithError "Excel file not found: '$Path'. Check -ExcelPath." 'TROUBLESHOOTING.md#file-errors' 2 }
    $ext = [IO.Path]::GetExtension($Path).ToLowerInvariant()
    $headers = [System.Collections.Generic.List[object]]::new()
    $rows = [System.Collections.Generic.List[object]]::new()
    $buckets = $null
    if ($ext -eq '.csv') {
        # Fallback without the ImportExcel module: a CSV export (UTF-8) of the Tasks sheet. Dates must be yyyy-MM-dd.
        $first = Get-Content -LiteralPath $Path -TotalCount 1 -Encoding utf8
        if (-not $first) { Exit-WithError "The CSV file '$Path' is empty." 'TROUBLESHOOTING.md#file-errors' }
        $data = @(Import-Csv -LiteralPath $Path -Encoding utf8)
        $names = @(($first | ConvertFrom-Csv -Header (1..200 | ForEach-Object { "c$_" })).PSObject.Properties | Where-Object { $_.Value } | ForEach-Object { [string]$_.Value })
        for ($i = 0; $i -lt $names.Count; $i++) { $headers.Add(@{ Name = $names[$i].Trim(); Index = $i + 1; Letter = Get-ColumnLetter ($i + 1) }) }
        for ($r = 0; $r -lt $data.Count; $r++) {
            $vals = @{}
            foreach ($h in $headers) { $p = $data[$r].PSObject.Properties[$h.Name]; $vals[$h.Name] = if ($p) { $p.Value } else { $null } }
            if (@($vals.Values | Where-Object { "$_".Trim() }).Count -eq 0) { continue }
            $rows.Add(@{ Row = $r + 2; Values = $vals })
        }
        return [pscustomobject]@{ Source = $Path; Sheet = 'csv'; Headers = $headers.ToArray(); Rows = $rows.ToArray(); Buckets = $buckets }
    }
    if ($ext -notin '.xlsx', '.xlsm') { Exit-WithError "'$Path' is not an .xlsx file. Save the template as Excel Workbook (.xlsx), or export the Tasks sheet as CSV UTF-8." 'TROUBLESHOOTING.md#file-errors' }
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Exit-WithError ("The PowerShell module ImportExcel is needed to read .xlsx files and is not installed. Install it with:  Install-Module ImportExcel -Scope CurrentUser   " +
            "(no Excel installation needed). Or save the Tasks sheet as 'CSV UTF-8' and pass that file to -ExcelPath.") 'TROUBLESHOOTING.md#file-errors'
    }
    Import-Module ImportExcel -ErrorAction Stop
    $pkg = $null
    try {
        try { $pkg = Open-ExcelPackage -Path (Resolve-Path -LiteralPath $Path).Path }
        catch { Exit-WithError "Could not open '$Path' ($($_.Exception.Message)). If it is open in Excel, close it and try again." 'TROUBLESHOOTING.md#file-errors' }
        $ws = $pkg.Workbook.Worksheets[$Sheet]
        if (-not $ws) { Exit-WithError ("The workbook has no sheet named '$Sheet'. Sheets found: " + (($pkg.Workbook.Worksheets | ForEach-Object { $_.Name }) -join ', ') + '. Use -WorksheetName.') 'TROUBLESHOOTING.md#file-errors' }
        if (-not $ws.Dimension) { Exit-WithError "Sheet '$Sheet' is empty." 'TROUBLESHOOTING.md#file-errors' }
        $lastCol = $ws.Dimension.End.Column; $lastRow = $ws.Dimension.End.Row
        for ($c = 1; $c -le $lastCol; $c++) {
            $n = ConvertTo-CellText $ws.Cells[1, $c].Value
            if ($n) { $headers.Add(@{ Name = $n; Index = $c; Letter = Get-ColumnLetter $c }) }
        }
        for ($r = 2; $r -le $lastRow; $r++) {
            $vals = @{}; $any = $false
            foreach ($h in $headers) { $v = $ws.Cells[$r, $h.Index].Value; $vals[$h.Name] = $v; if ($null -ne $v -and "$v".Trim()) { $any = $true } }
            if ($any) { $rows.Add(@{ Row = $r; Values = $vals }) }
        }
        $bws = if ($BucketsSheet) { $pkg.Workbook.Worksheets[$BucketsSheet] } else { $null }
        if ($bws -and $bws.Dimension) {
            $bcol = $null
            for ($c = 1; $c -le $bws.Dimension.End.Column; $c++) { if ((ConvertTo-CellText $bws.Cells[1, $c].Value) -ieq 'BucketName') { $bcol = $c } }
            if (-not $bcol) { Exit-WithError "Sheet '$BucketsSheet' has no 'BucketName' column in row 1. Add it, or delete the sheet to let buckets come from the Tasks sheet." 'TROUBLESHOOTING.md#validation-errors' }
            $buckets = @(for ($r = 2; $r -le $bws.Dimension.End.Row; $r++) { $t = ConvertTo-CellText $bws.Cells[$r, $bcol].Value; if ($t) { $t } })
            if ($buckets.Count -eq 0) { $buckets = $null }   # an empty Buckets sheet means: take the buckets from the Tasks sheet
        }
    }
    finally { if ($pkg) { Close-ExcelPackage -ExcelPackage $pkg -NoSave } }
    return [pscustomobject]@{ Source = $Path; Sheet = $Sheet; Headers = $headers.ToArray(); Rows = $rows.ToArray(); Buckets = $buckets }
}

# =====================================================================================================================
# Validation (offline). Every message names the sheet, cell and column, and says how to fix it.
# =====================================================================================================================
function ConvertTo-DateValue {
    param($Value, [string]$Where, [System.Collections.Generic.List[string]]$Errors)
    if ($null -eq $Value -or "$Value".Trim() -eq '') { return $null }
    $d = $null
    if ($Value -is [datetime]) { $d = $Value.Date }
    elseif ($Value -is [double] -or $Value -is [int] -or $Value -is [long] -or $Value -is [decimal]) {
        $n = [double]$Value
        if ($n -lt 1 -or $n -gt 2958465) { $Errors.Add("$($Where): '$Value' is not a valid Excel date."); return $null }
        $d = [datetime]::FromOADate($n).Date
    }
    else {
        $s = "$Value".Trim(); $parsed = [datetime]::MinValue
        $formats = [string[]]@('yyyy-MM-dd', 'yyyy/MM/dd', 'yyyy-MM-ddTHH:mm:ss', 'yyyy-MM-dd HH:mm:ss', 'yyyy-MM-dd HH:mm')
        if ([datetime]::TryParseExact($s, $formats, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) { $d = $parsed.Date }
        else { $Errors.Add("$($Where): '$s' is not a date. Use an Excel date cell or the text format yyyy-MM-dd (for example 2027-01-31)."); return $null }
    }
    if ($d -lt $script:Limits.MinDate -or $d -gt $script:Limits.MaxDate) { $Errors.Add("$($Where): $($d.ToString('yyyy-MM-dd')) is outside the supported range 2000-01-01 to 2149-12-31."); return $null }
    return $d
}
function ConvertTo-NumberValue {
    param($Value, [string]$Where, [System.Collections.Generic.List[string]]$Errors, [double]$Min = 0, [double]$Max = [double]::MaxValue)
    if ($null -eq $Value -or "$Value".Trim() -eq '') { return $null }
    $n = 0.0
    if ($Value -is [double] -or $Value -is [int] -or $Value -is [long] -or $Value -is [decimal] -or $Value -is [single]) { $n = [double]$Value }
    elseif (-not [double]::TryParse(("$Value".Trim() -replace '%$', ''), [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) {
        $Errors.Add("$($Where): '$Value' is not a number. Use digits with a dot as decimal separator (for example 2.5)."); return $null
    }
    if ($n -lt $Min -or $n -gt $Max) { $Errors.Add("$($Where): $n is out of range ($Min to $Max)."); return $null }
    return $n
}
function Split-List([string]$Text) { return @($Text -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
function Find-Cycle {
    # Returns one cycle (array of ids, first id repeated at the end) in a directed graph (hashtable id -> string[]), or $null.
    # Iterative depth-first search, so long dependency chains cannot overflow the call stack.
    param([hashtable]$Graph)
    $state = @{}   # 1 = on the current path, 2 = finished
    foreach ($root in @($Graph.Keys | Sort-Object)) {
        if ($state.ContainsKey($root)) { continue }
        $path = [System.Collections.Generic.List[string]]::new()
        $iters = [System.Collections.Generic.Stack[object]]::new()
        $state[$root] = 1; $path.Add($root); $iters.Push(@{ Node = $root; Next = @($Graph[$root] | Where-Object { $_ }); I = 0 })
        while ($iters.Count) {
            $top = $iters.Peek()
            if ($top.I -ge $top.Next.Count) { $state[$top.Node] = 2; $path.RemoveAt($path.Count - 1); [void]$iters.Pop(); continue }
            $m = $top.Next[$top.I]; $top.I++
            if (-not $state.ContainsKey($m)) { $state[$m] = 1; $path.Add($m); $iters.Push(@{ Node = $m; Next = @($Graph[$m] | Where-Object { $_ }); I = 0 }) }
            elseif ($state[$m] -eq 1) { $k = $path.IndexOf($m); return , ([string[]](@($path.GetRange($k, $path.Count - $k)) + $m)) }
        }
    }
    return $null
}

function Get-EmptyValidation($Errors, $Warnings) {
    return [pscustomobject]@{ Errors = @($Errors); Warnings = @($Warnings); Tasks = @(); ById = @{}; Links = @(); Buckets = @(); Labels = @(); Goals = @(); Assignees = @(); Stats = $null }
}
function Test-TaskData {
    # Validates the sheet and returns normalised tasks. Pure function: no network, no files written.
    param([Parameter(Mandatory)]$Sheet)
    $errors = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()
    $sn = $Sheet.Sheet
    # ---- headers
    $map = @{}   # template column -> header object in the file
    $seen = @{}
    foreach ($h in $Sheet.Headers) {
        $norm = ($h.Name -replace '[\s_]', '')
        $match = $script:Columns.Keys | Where-Object { $_ -ieq $norm } | Select-Object -First 1
        if ($seen.ContainsKey($norm.ToLowerInvariant())) { $errors.Add("$sn!$($h.Letter)1: column '$($h.Name)' appears twice. Keep one."); continue }
        $seen[$norm.ToLowerInvariant()] = $true
        if ($match) { $map[$match] = $h }
        else {
            $sug = Get-ClosestColumn $h.Name
            $warnings.Add("$sn!$($h.Letter)1: column '$($h.Name)' is not a template column and is ignored." + $(if ($sug) { " Did you mean '$sug'?" } else { '' }))
        }
    }
    foreach ($c in $script:Columns.Keys) {
        if ($script:Columns[$c].Required -and -not $map.ContainsKey($c)) {
            $errors.Add("$sn row 1: required column '$c' is missing. Row 1 must hold the template column names (required: TaskId, Title). $($script:Columns[$c].Help)")
        }
    }
    if ($errors.Count) { return Get-EmptyValidation $errors $warnings }
    if ($Sheet.Rows.Count -eq 0) { $errors.Add("$sn has no task rows under the header row."); return Get-EmptyValidation $errors $warnings }
    if ($Sheet.Rows.Count -gt $script:Limits.MaxTasks) { $errors.Add("$sn has $($Sheet.Rows.Count) task rows; a premium plan holds at most $($script:Limits.MaxTasks) tasks. Split the file into several plans.") }

    $getCell = { param($row, [string]$col) if ($map.ContainsKey($col)) { return $row.Values[$map[$col].Name] } else { return $null } }
    $getWhere = { param($row, [string]$col) if ($map.ContainsKey($col)) { return "$sn!$($map[$col].Letter)$($row.Row) ($col)" } else { return "$sn row $($row.Row) ($col)" } }

    # ---- rows
    $tasks = [System.Collections.Generic.List[object]]::new()
    $byId = @{}
    foreach ($row in $Sheet.Rows) {
        $id = ConvertTo-CellText (& $getCell $row 'TaskId')
        $title = ConvertTo-CellText (& $getCell $row 'Title')
        if (-not $id) { $errors.Add("$(& $getWhere $row 'TaskId'): TaskId is empty. Every task needs a unique TaskId."); continue }
        if ($id -match '[;,|>]') { $errors.Add("$(& $getWhere $row 'TaskId'): TaskId '$id' contains one of ; , | >. Use letters, digits, dots, dashes or underscores.") }
        if ($byId.ContainsKey($id)) { $errors.Add("$(& $getWhere $row 'TaskId'): TaskId '$id' is used twice (rows $($byId[$id].Row) and $($row.Row)). TaskIds must be unique."); continue }
        if (-not $title) { $errors.Add("$(& $getWhere $row 'Title'): Title is empty for TaskId '$id'.") }
        $prio = ConvertTo-CellText (& $getCell $row 'Priority')
        if ($prio) {
            $pm = $script:PriorityNames | Where-Object { $_ -ieq $prio } | Select-Object -First 1
            if (-not $pm) { $errors.Add("$(& $getWhere $row 'Priority'): '$prio' is not a priority. Use Urgent, Important, Medium or Low.") } else { $prio = $pm }
        }
        $goalList = @(Split-List (ConvertTo-CellText (& $getCell $row 'Goal')))
        if ($goalList.Count -gt 1) { $errors.Add("$(& $getWhere $row 'Goal'): a task can be linked to only one goal; found $($goalList.Count) ($($goalList -join '; ')).") }
        $pcRaw = & $getCell $row 'PercentComplete'
        $pc = ConvertTo-NumberValue $pcRaw (& $getWhere $row 'PercentComplete') $errors 0 100
        if ($null -ne $pc -and $pc -gt 0 -and $pc -lt 1 -and "$pcRaw" -notmatch '%') { $warnings.Add("$(& $getWhere $row 'PercentComplete'): $pc looks like a fraction. The column is a whole number 0-100, so it is read as $pc percent.") }
        $assignees = @(Split-List (ConvertTo-CellText (& $getCell $row 'AssigneeUPN')) | ForEach-Object { $_.ToLowerInvariant() } | Select-Object -Unique)
        foreach ($a in $assignees) { if ($a -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $errors.Add("$(& $getWhere $row 'AssigneeUPN'): '$a' is not a sign-in name (UPN) such as user@contoso.com.") } }
        if ($assignees.Count -gt $script:Limits.MaxResourcesTask) { $errors.Add("$(& $getWhere $row 'AssigneeUPN'): $($assignees.Count) assignees; a task can have at most $($script:Limits.MaxResourcesTask).") }
        $notes = ConvertTo-CellText (& $getCell $row 'Notes')
        $t = [pscustomobject]@{
            Id = $id; Row = $row.Row; ParentId = (ConvertTo-CellText (& $getCell $row 'ParentId')); Title = $title
            Bucket = (ConvertTo-CellText (& $getCell $row 'Bucket')); Labels = @(Split-List (ConvertTo-CellText (& $getCell $row 'Labels')) | Select-Object -Unique)
            Goal = $(if ($goalList.Count) { $goalList[0] } else { '' }); Priority = $prio
            Start = (ConvertTo-DateValue (& $getCell $row 'StartDate') (& $getWhere $row 'StartDate') $errors)
            Finish = (ConvertTo-DateValue (& $getCell $row 'FinishDate') (& $getWhere $row 'FinishDate') $errors)
            DurationDays = (ConvertTo-NumberValue (& $getCell $row 'DurationDays') (& $getWhere $row 'DurationDays') $errors 0 $script:Limits.MaxProjectDuration)
            EffortHours = (ConvertTo-NumberValue (& $getCell $row 'EffortHours') (& $getWhere $row 'EffortHours') $errors 0 1000000)
            Predecessors = @(Split-List (ConvertTo-CellText (& $getCell $row 'Predecessors')))
            Assignees = $assignees; PercentComplete = $pc; Notes = ($notes -replace '\r\n', "`n")
            Level = 0; IsSummary = $false; Children = [System.Collections.Generic.List[string]]::new(); EffectiveBucket = ''
        }
        if ($t.Start -and $t.Finish -and $t.Finish -lt $t.Start) { $errors.Add("$(& $getWhere $row 'FinishDate'): FinishDate $($t.Finish.ToString('yyyy-MM-dd')) is before StartDate $($t.Start.ToString('yyyy-MM-dd')) for TaskId '$id'.") }
        $tasks.Add($t); $byId[$id] = $t
    }
    # ---- hierarchy
    foreach ($t in $tasks) {
        if (-not $t.ParentId) { continue }
        if ($t.ParentId -eq $t.Id) { $errors.Add("$sn row $($t.Row) (ParentId): task '$($t.Id)' is its own parent."); $t.ParentId = ''; continue }
        if (-not $byId.ContainsKey($t.ParentId)) { $errors.Add("$sn row $($t.Row) (ParentId): parent '$($t.ParentId)' of task '$($t.Id)' does not exist in the TaskId column."); $t.ParentId = ''; continue }
        $byId[$t.ParentId].Children.Add($t.Id)
    }
    $pg = @{}; foreach ($t in $tasks) { $pg[$t.Id] = @(if ($t.ParentId) { $t.ParentId }) }
    $pcy = Find-Cycle $pg
    if ($pcy) { $errors.Add("ParentId forms a loop: $($pcy -join ' -> '). A task cannot be its own ancestor."); foreach ($t in $tasks) { $t.Level = 1 } }
    else {
        foreach ($t in $tasks) {
            $lvl = 1; $p = $t.ParentId
            while ($p) { $lvl++; $p = $byId[$p].ParentId }
            $t.Level = $lvl
            if ($lvl -gt $script:Limits.MaxLevels) { $errors.Add("$sn row $($t.Row): task '$($t.Id)' is at hierarchy level $lvl; Planner supports at most $($script:Limits.MaxLevels) levels.") }
        }
    }
    foreach ($t in $tasks) { $t.IsSummary = $t.Children.Count -gt 0 }
    # ---- summary-task rules (summary tasks roll up from their subtasks)
    foreach ($t in @($tasks | Where-Object IsSummary)) {
        if ($t.Goal) { $errors.Add("$sn row $($t.Row) (Goal): '$($t.Id)' is a summary task (it has subtasks), and Planner refuses goal links on summary tasks. Put the goal on its subtasks.") }
        $ign = @()
        if ($null -ne $t.DurationDays) { $ign += 'DurationDays'; $t.DurationDays = $null }
        if ($null -ne $t.EffortHours) { $ign += 'EffortHours'; $t.EffortHours = $null }
        if ($null -ne $t.PercentComplete) { $ign += 'PercentComplete'; $t.PercentComplete = $null }
        if ($t.Assignees.Count) { $ign += 'AssigneeUPN'; $t.Assignees = @() }
        if ($ign.Count) { $warnings.Add("$sn row $($t.Row): '$($t.Id)' is a summary task; $($ign -join ', ') ignored (Planner calculates them from the subtasks).") }
    }
    foreach ($t in @($tasks | Where-Object { -not $_.IsSummary })) {
        if ($t.Start -and $t.Finish -and (($t.Finish - $t.Start).TotalDays + 1) -gt $script:Limits.MaxLeafDuration) { $errors.Add("$sn row $($t.Row): '$($t.Id)' spans more than $($script:Limits.MaxLeafDuration) days, the maximum for a task without subtasks.") }
        if ($null -ne $t.DurationDays -and $t.DurationDays -gt $script:Limits.MaxLeafDuration) { $errors.Add("$sn row $($t.Row) (DurationDays): $($t.DurationDays) days is more than $($script:Limits.MaxLeafDuration), the maximum for a task without subtasks.") }
    }
    # ---- buckets
    $bucketList = [System.Collections.Generic.List[string]]::new()
    if ($null -ne $Sheet.Buckets) {
        foreach ($b in $Sheet.Buckets) { if (-not $bucketList.Contains($b)) { $bucketList.Add($b) } }
        foreach ($t in $tasks) { if ($t.Bucket -and -not $bucketList.Contains($t.Bucket)) { $errors.Add("$sn row $($t.Row) (Bucket): bucket '$($t.Bucket)' is not listed on the Buckets sheet. Add it there or fix the spelling (names are case-sensitive).") } }
    }
    else { foreach ($t in $tasks) { if ($t.Bucket -and -not $bucketList.Contains($t.Bucket)) { $bucketList.Add($t.Bucket) } } }
    foreach ($t in @($tasks | Sort-Object Level)) {
        if ($t.Bucket) { $t.EffectiveBucket = $t.Bucket }
        elseif ($t.ParentId -and $byId[$t.ParentId].EffectiveBucket) { $t.EffectiveBucket = $byId[$t.ParentId].EffectiveBucket }
        elseif ($bucketList.Count) { $t.EffectiveBucket = $bucketList[0] }
    }
    # ---- dependencies (finish-to-start)
    $dg = @{}; $linkCount = @{}; $links = [System.Collections.Generic.List[object]]::new()
    foreach ($t in $tasks) { $dg[$t.Id] = [System.Collections.Generic.List[string]]::new(); $linkCount[$t.Id] = 0 }
    foreach ($t in $tasks) {
        $seenP = @{}
        foreach ($p in $t.Predecessors) {
            if ($seenP.ContainsKey($p)) { $warnings.Add("$sn row $($t.Row) (Predecessors): '$p' is listed twice; one link is created."); continue }
            $seenP[$p] = $true
            if ($p -eq $t.Id) { $errors.Add("$sn row $($t.Row) (Predecessors): task '$($t.Id)' cannot depend on itself."); continue }
            if (-not $byId.ContainsKey($p)) { $errors.Add("$sn row $($t.Row) (Predecessors): predecessor '$p' of task '$($t.Id)' does not exist in the TaskId column."); continue }
            if ($t.IsSummary -or $byId[$p].IsSummary) { $warnings.Add("$sn row $($t.Row) (Predecessors): link $p -> $($t.Id) involves a summary task and is skipped; link the subtasks instead."); continue }
            $dg[$p].Add($t.Id); $linkCount[$p]++; $linkCount[$t.Id]++
            $links.Add([pscustomobject]@{ From = $p; To = $t.Id })
        }
    }
    $g2 = @{}; foreach ($k in $dg.Keys) { $g2[$k] = $dg[$k].ToArray() }
    $dcy = Find-Cycle $g2
    if ($dcy) { $errors.Add("Predecessors form a circular dependency: $($dcy -join ' -> '). Remove one of these links.") }
    foreach ($k in $linkCount.Keys) { if ($linkCount[$k] -gt $script:Limits.MaxLinksPerTask) { $errors.Add("$sn row $($byId[$k].Row): task '$k' has $($linkCount[$k]) links; a task can have at most $($script:Limits.MaxLinksPerTask) predecessors plus successors.") } }
    if ($links.Count -gt $script:Limits.MaxLinksPerProject) { $errors.Add("The file has $($links.Count) dependencies; a plan can have at most $($script:Limits.MaxLinksPerProject).") }
    # ---- plan-wide limits
    $goals = @($tasks | ForEach-Object { $_.Goal } | Where-Object { $_ } | Select-Object -Unique)
    if ($goals.Count -gt $script:Limits.MaxGoals) { $errors.Add("The file uses $($goals.Count) goals; a plan can have at most $($script:Limits.MaxGoals): $($goals -join '; ').") }
    $people = @($tasks | ForEach-Object { $_.Assignees } | Where-Object { $_ } | Select-Object -Unique)
    if ($people.Count -gt $script:Limits.MaxResources) { $errors.Add("The file has $($people.Count) different assignees; a plan can have at most $($script:Limits.MaxResources) resources.") }
    $starts = @($tasks | ForEach-Object { $_.Start } | Where-Object { $_ }); $ends = @($tasks | ForEach-Object { $_.Finish } | Where-Object { $_ })
    $minS = $null; $maxF = $null
    if ($starts.Count) { $minS = ($starts | Measure-Object -Minimum).Minimum }
    if ($ends.Count) { $maxF = ($ends | Measure-Object -Maximum).Maximum }
    if ($minS -and $maxF -and ($maxF - $minS).TotalDays -gt $script:Limits.MaxProjectDuration) { $errors.Add("The plan would span $([int]($maxF - $minS).TotalDays) days ($($minS.ToString('yyyy-MM-dd')) to $($maxF.ToString('yyyy-MM-dd'))); the maximum is $($script:Limits.MaxProjectDuration) days.") }
    $noStart = @($tasks | Where-Object { -not $_.IsSummary -and -not $_.Start }).Count
    if ($noStart) { $warnings.Add("$noStart task(s) without subtasks have no StartDate; Planner schedules them itself.") }
    $labels = @($tasks | ForEach-Object { $_.Labels } | Where-Object { $_ } | Select-Object -Unique)
    $ordered = @($tasks | Sort-Object Level, Row)
    $stats = [ordered]@{
        tasks = $tasks.Count; summaryTasks = @($tasks | Where-Object IsSummary).Count; leafTasks = @($tasks | Where-Object { -not $_.IsSummary }).Count
        maxLevel = $(if ($tasks.Count) { [int]($tasks | Measure-Object Level -Maximum).Maximum } else { 0 })
        buckets = $bucketList.Count; labels = $labels.Count; labelLinks = (@($tasks | ForEach-Object { $_.Labels } | Where-Object { $_ })).Count
        goals = $goals.Count; goalLinks = @($tasks | Where-Object Goal).Count
        assignees = $people.Count; assignments = (@($tasks | ForEach-Object { $_.Assignees } | Where-Object { $_ })).Count
        dependencies = $links.Count; firstStart = $(if ($minS) { $minS.ToString('yyyy-MM-dd') } else { '' }); lastFinish = $(if ($maxF) { $maxF.ToString('yyyy-MM-dd') } else { '' })
    }
    return [pscustomobject]@{ Errors = $errors.ToArray(); Warnings = $warnings.ToArray(); Tasks = $ordered; ById = $byId; Links = $links.ToArray(); Buckets = $bucketList.ToArray(); Labels = $labels; Goals = $goals; Assignees = $people; Stats = $stats }
}
function ConvertTo-UtcIso {
    # Local calendar date + work-day time in the plan's time zone -> UTC ISO 8601 (handles daylight saving time).
    param([datetime]$Date, [string]$LocalTime, [TimeZoneInfo]$Zone)
    $parts = $LocalTime.Split(':')
    $local = [datetime]::new($Date.Year, $Date.Month, $Date.Day, [int]$parts[0], [int]$parts[1], 0, [DateTimeKind]::Unspecified)
    return [TimeZoneInfo]::ConvertTimeToUtc($local, $Zone).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
}
function ConvertTo-PlannerNote([string]$Text) {
    # Observed in a live load: the notes field drops unknown tags such as <Area>, so '<' is sent as &lt;.
    if (-not $Text) { return '' }
    return ($Text -replace '<', '&lt;')
}


# =====================================================================================================================
# Dataverse Web API (delegated). Retries 429/5xx with Retry-After (Dataverse service protection limits).
# =====================================================================================================================
function Get-DataverseHint([int]$Code, [string]$Detail, [string]$Path) {
    if ($Code -eq 401) { return 'Dataverse did not accept the sign-in (401). Check that -OrgUrl is the environment that holds your plans and that the app has the Dataverse user_impersonation permission with consent (SETUP.md steps 4-6).' }
    if ($Code -eq 403) { return 'Dataverse refused access (403). Your account has no security role in this environment, or the environment is limited to a security group you are not in. In a non-default environment you need Project User and Project Common (SETUP.md step 8).' }
    if ($Code -eq 404 -and $Path -match 'msdyn_') { return 'A Project table or action was not found (404). Planner premium (Project) is not deployed in this environment; check -OrgUrl (SETUP.md step 6).' }
    if ($Detail -match '(?i)licen') { return 'The Project schedule API needs a Planner premium subscription (Planner Plan 1 or Planner and Project Plan 3) assigned to the person who runs the script (SETUP.md step 7).' }
    return $null
}
function Invoke-Dv {
    param([string]$Method = 'GET', [string]$Path, $Body, [hashtable]$ExtraHeaders, [int]$MaxTry = 6)
    if ($DryRun) { Exit-WithError "Internal error: a network call was attempted in -DryRun ($Method $Path). Please report it." }
    $uri = if ($Path -match '^https?://') { $Path } else { "$OrgUrl/api/data/v9.2/$Path" }
    for ($try = 1; $try -le $MaxTry; $try++) {
        $h = @{ Authorization = 'Bearer ' + (Get-AccessToken); Accept = 'application/json'; 'OData-MaxVersion' = '4.0'; 'OData-Version' = '4.0' }
        if ($ExtraHeaders) { foreach ($k in $ExtraHeaders.Keys) { $h[$k] = $ExtraHeaders[$k] } }
        try {
            $p = @{ Method = $Method; Uri = $uri; Headers = $h; ConnectionTimeoutSeconds = 60; OperationTimeoutSeconds = 300 }
            if ($null -ne $Body) { $p.Body = ($Body | ConvertTo-Json -Depth 20 -Compress); $p.ContentType = 'application/json; charset=utf-8' }
            return Invoke-RestMethod @p
        }
        catch {
            $code = $null; $retryAfter = $null
            if ($_.Exception.PSObject.Properties['Response'] -and $_.Exception.Response) {
                $code = [int]$_.Exception.Response.StatusCode
                try { $retryAfter = [int]$_.Exception.Response.Headers.RetryAfter.Delta.TotalSeconds } catch { Write-Verbose 'No Retry-After header.' }
            }
            $detail = Get-ErrorText $_
            if ($code -eq 401 -and $try -eq 1 -and $AuthMode -eq 'App') { $script:Auth.AccessToken = $null; continue }
            if ($code -and $code -notin 408, 429, 500, 502, 503, 504) {
                $hint = Get-DataverseHint $code $detail $Path
                $msg = "Dataverse $Method $($Path -replace '\?.*$', '') failed with HTTP $($code): $($detail.Substring(0, [Math]::Min(600, $detail.Length)))"
                if ($hint) { $msg += " | What to do: $hint" }
                Exit-WithError $msg 'TROUBLESHOOTING.md#dataverse-errors'
            }
            if ($try -eq $MaxTry) { Exit-WithError "Dataverse $Method $($Path -replace '\?.*$', '') gave up after $MaxTry tries (HTTP $code): $detail" 'TROUBLESHOOTING.md#dataverse-errors' }
            $wait = if ($retryAfter) { $retryAfter + 1 } else { [Math]::Min(120, [Math]::Pow(2, $try) * 2) + (Get-Random -Maximum 3) }
            Write-ImportLog "Retry $try after HTTP $code in $wait s" 'WARN'; Start-Sleep -Seconds $wait
        }
    }
}
function Get-DvAll([string]$Path) {
    $next = $Path
    while ($next) {
        $r = Invoke-Dv -Path $next -ExtraHeaders @{ Prefer = 'odata.maxpagesize=5000' }
        if ($r.PSObject.Properties['value']) { $r.value }
        $next = if ($r.PSObject.Properties['@odata.nextLink']) { $r.'@odata.nextLink' } else { $null }
    }
}

# =====================================================================================================================
# Table names, columns and lookups. Learn names the tables; columns Learn does not name are read from metadata.
# =====================================================================================================================
$script:EntLogical = [ordered]@{
    project = 'msdyn_project'; task = 'msdyn_projecttask'; bucket = 'msdyn_projectbucket'; team = 'msdyn_projectteam'; label = 'msdyn_projectlabel'
    tasktolabel = 'msdyn_projecttasktolabel'; goal = 'msdyn_projectgoal'; tasktogoal = 'msdyn_projecttasktogoal'
    dependency = 'msdyn_projecttaskdependency'; assignment = 'msdyn_resourceassignment'; operationset = 'msdyn_operationset'
}
$script:Ent = @{
    project = 'msdyn_projects'; task = 'msdyn_projecttasks'; bucket = 'msdyn_projectbuckets'; team = 'msdyn_projectteams'; label = 'msdyn_projectlabels'
    tasktolabel = 'msdyn_projecttasktolabels'; goal = 'msdyn_projectgoals'; tasktogoal = 'msdyn_projecttasktogoals'
    dependency = 'msdyn_projecttaskdependencies'; assignment = 'msdyn_resourceassignments'; operationset = 'msdyn_operationsets'
}
$script:Attr = @{}
$script:Fields = @{}
$script:PriorityMap = @{ Urgent = 1; Important = 3; Medium = 5; Low = 9 }   # observed live: msdyn_priority is an integer (Low = 9 not yet seen live)
$script:DepFS = 1
function Get-EntityMeta([string]$Logical) {
    if ($script:Attr.ContainsKey($Logical)) { return $script:Attr[$Logical] }
    $m = @{}
    foreach ($x in Get-DvAll "EntityDefinitions(LogicalName='$Logical')/Attributes?`$select=LogicalName,AttributeType,IsValidForCreate,IsValidForUpdate") {
        $m[$x.LogicalName] = @{ Type = $x.AttributeType; Create = [bool]$x.IsValidForCreate; Update = [bool]$x.IsValidForUpdate; Targets = @(); Nav = $null }
    }
    foreach ($x in Get-DvAll "EntityDefinitions(LogicalName='$Logical')/Attributes/Microsoft.Dynamics.CRM.LookupAttributeMetadata?`$select=LogicalName,Targets") { if ($m.ContainsKey($x.LogicalName)) { $m[$x.LogicalName].Targets = @($x.Targets) } }
    # @odata.bind needs the case-sensitive NAVIGATION property name, which is not always the column name (observed live).
    foreach ($x in Get-DvAll "EntityDefinitions(LogicalName='$Logical')/ManyToOneRelationships?`$select=ReferencingAttribute,ReferencingEntityNavigationPropertyName") {
        if ($m.ContainsKey($x.ReferencingAttribute) -and -not $m[$x.ReferencingAttribute].Nav) { $m[$x.ReferencingAttribute].Nav = $x.ReferencingEntityNavigationPropertyName }
    }
    $script:Attr[$Logical] = $m
    return $m
}
function Resolve-EntitySet {
    if ($DryRun) { return }
    foreach ($k in @($script:EntLogical.Keys)) {
        $lg = $script:EntLogical[$k]
        try { $x = Invoke-Dv -Path "EntityDefinitions(LogicalName='$lg')?`$select=LogicalName,EntitySetName"; if ($x.EntitySetName) { $script:Ent[$k] = $x.EntitySetName } }
        catch {
            if ($k -in 'project', 'task') { Exit-WithError "The table $lg does not exist in $OrgUrl. Planner premium (Project) is not deployed in this environment. Check -OrgUrl." 'SETUP.md#step-6-find-the-environment-url' }
            Write-ImportLog "Table $lg not found; features that need it are skipped." 'WARN'
            $script:Ent[$k] = $null
        }
    }
}
function Find-Lookup([string]$FromKey, [string]$ToKey) {
    $m = Get-EntityMeta $script:EntLogical[$FromKey]
    $hit = @($m.GetEnumerator() | Where-Object { $_.Value.Targets -contains $script:EntLogical[$ToKey] } | Sort-Object Name | Select-Object -First 1)
    if ($hit.Count) { return $hit[0].Key }
    return $null
}
function Get-NavName([string]$FromKey, [string]$ToKey, [string]$DryDefault) {
    # Navigation property for @odata.bind from table FromKey to table ToKey (DryRun: the documented or a placeholder name).
    if ($DryRun) { return $DryDefault }
    $col = Find-Lookup $FromKey $ToKey
    if (-not $col) { return $null }
    $n = (Get-EntityMeta $script:EntLogical[$FromKey])[$col].Nav
    if ($n) { return $n } else { return $col }
}
function Resolve-Field {
    $want = [ordered]@{ description = 'msdyn_description'; effort = 'msdyn_effort'; duration = 'msdyn_duration'; start = 'msdyn_start'
        schedStart = 'msdyn_scheduledstart'; schedEnd = 'msdyn_scheduledend'; progress = 'msdyn_progress'; priority = 'msdyn_priority' }
    if ($DryRun) {
        foreach ($k in $want.Keys) { $script:Fields[$k] = $want[$k] }
        $script:Fields.nameGoal = 'msdyn_name'; $script:Fields.nameLabel = 'msdyn_projectlabeltext'; $script:Fields.depLinkType = 'msdyn_projecttaskdependencylinktype'; $script:Fields.notesMax = $null; $script:Fields.titleMax = $null
        return
    }
    $t = Get-EntityMeta $script:EntLogical.task
    foreach ($k in $want.Keys) {
        $c = $want[$k]
        $script:Fields[$k] = if ($t.ContainsKey($c) -and $t[$c].Create) { $c } else { $null }
        if (-not $script:Fields[$k]) { Write-ImportLog "Task column $c is missing or not creatable here; that value is skipped." 'WARN' }
    }
    $g = if ($script:Ent.goal) { Get-EntityMeta $script:EntLogical.goal } else { @{} }
    $script:Fields.nameGoal = @('msdyn_name', 'msdyn_subject', 'msdyn_goalname') | Where-Object { $g.ContainsKey($_) } | Select-Object -First 1
    $lb = Get-EntityMeta $script:EntLogical.label
    $script:Fields.nameLabel = @('msdyn_projectlabeltext', 'msdyn_labelname', 'msdyn_name') | Where-Object { $lb.ContainsKey($_) } | Select-Object -First 1
    # Text limits come from metadata (Learn does not state them).
    $script:Fields.notesMax = $null; $script:Fields.titleMax = $null
    foreach ($cast in 'MemoAttributeMetadata', 'StringAttributeMetadata') {
        foreach ($x in @(Get-DvAll "EntityDefinitions(LogicalName='msdyn_projecttask')/Attributes/Microsoft.Dynamics.CRM.$($cast)?`$select=LogicalName,MaxLength")) {
            if ($x.LogicalName -eq 'msdyn_description') { $script:Fields.notesMax = [int]$x.MaxLength }
            if ($x.LogicalName -eq 'msdyn_subject') { $script:Fields.titleMax = [int]$x.MaxLength }
        }
    }
    # Priority: an integer in the environments seen so far; if it is an option set, the labels are read instead.
    if ($script:Fields.priority -and $t[$script:Fields.priority].Type -eq 'Picklist') {
        $o = Invoke-Dv -Path "EntityDefinitions(LogicalName='msdyn_projecttask')/Attributes(LogicalName='msdyn_priority')/Microsoft.Dynamics.CRM.PicklistAttributeMetadata?`$select=LogicalName&`$expand=OptionSet(`$select=Options)"
        $script:PriorityMap = @{}
        foreach ($opt in $o.OptionSet.Options) { foreach ($n in $script:PriorityNames) { if ($opt.Label.UserLocalizedLabel.Label -match "^\s*$n\s*$") { $script:PriorityMap[$n] = [int]$opt.Value } } }
    }
    # Dependency link type: Learn's sample uses msdyn_linktype = 192350000; environments seen live name it
    # msdyn_projecttaskdependencylinktype with FinishToStart = 1. The option value is always read from metadata.
    $dm = Get-EntityMeta $script:EntLogical.dependency
    $script:Fields.depLinkType = @('msdyn_projecttaskdependencylinktype', 'msdyn_linktype') | Where-Object { $dm.ContainsKey($_) } | Select-Object -First 1
    if (-not $script:Fields.depLinkType) { Exit-WithError 'The dependency table has no link type column; cannot create finish-to-start links.' 'TROUBLESHOOTING.md#dataverse-errors' }
    $lo = Invoke-Dv -Path "EntityDefinitions(LogicalName='msdyn_projecttaskdependency')/Attributes(LogicalName='$($script:Fields.depLinkType)')/Microsoft.Dynamics.CRM.PicklistAttributeMetadata?`$select=LogicalName&`$expand=OptionSet(`$select=Options)"
    $fs = @($lo.OptionSet.Options | Where-Object { ($_.Label.UserLocalizedLabel.Label -replace '[\s-]', '') -ieq 'FinishToStart' })
    if ($fs.Count -eq 1) { $script:DepFS = [int]$fs[0].Value } else { Exit-WithError "Could not find the FinishToStart option in $($script:Fields.depLinkType)." 'TROUBLESHOOTING.md#dataverse-errors' }
}
function Get-ByProject([string]$SetKey, [string]$ProjectId) {
    # Rows of one table that belong to one plan. Never falls back to unfiltered rows: an environment holds many plans.
    if (-not $script:Ent[$SetKey]) { return @() }
    $lk = Find-Lookup $SetKey 'project'
    if (-not $lk) {
        # Link tables such as msdyn_projecttasktolabel have no project lookup (live test 2026-12-12): filter them by the plan's tasks.
        $tk = if ($SetKey -ne 'task') { Find-Lookup $SetKey 'task' } else { $null }
        if (-not $tk) { Exit-WithError "Table $($script:Ent[$SetKey]) has no lookup to the project or task table; cannot filter it by plan." 'TROUBLESHOOTING.md#dataverse-errors' }
        $taskIds = @(Get-ByProject 'task' $ProjectId | ForEach-Object { $_.msdyn_projecttaskid })
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($chunk in Split-Batch $taskIds 20) {
            $f = (@($chunk) | ForEach-Object { "_$($tk)_value eq $_" }) -join ' or '
            foreach ($x in @(Get-DvAll "$($script:Ent[$SetKey])?`$filter=$f")) { $rows.Add($x) }
        }
        return $rows.ToArray()
    }
    return @(Get-DvAll "$($script:Ent[$SetKey])?`$filter=_$($lk)_value eq $ProjectId")
}
function Get-PlanCalendar([string]$ProjectId) {
    # Reads the plan's working calendar: its time zone and the work-day hours. Planner schedules in this calendar, so
    # start and finish times are sent at the calendar's work-day start/end (otherwise a 1-day task can become 0.5 days).
    # Live test 2026-12-11/12: a new plan got a calendar in time zone code 92 (UTC) with work time 09:00-17:00.
    try {
        $p = Invoke-Dv -Path "$($script:Ent.project)($ProjectId)?`$select=msdyn_calendarid"
        if (-not $p.msdyn_calendarid) { return $null }
        $c = Invoke-Dv -Path "calendars($($p.msdyn_calendarid))?`$expand=calendar_calendar_rules"
        $rule = @($c.calendar_calendar_rules | Where-Object { $_.pattern -match 'WEEKLY' -and $_._innercalendarid_value }) | Select-Object -First 1
        if (-not $rule) { return $null }
        $inner = Invoke-Dv -Path "calendars($($rule._innercalendarid_value))?`$expand=calendar_calendar_rules"
        $work = @($inner.calendar_calendar_rules | Where-Object { $null -ne $_.offset -and $_.duration -gt 0 -and $_.subcode -eq 1 })
        if (-not $work.Count) { return $null }
        $startMin = ($work | Measure-Object offset -Minimum).Minimum
        $endMin = ($work | ForEach-Object { [int]$_.offset + [int]$_.duration } | Measure-Object -Maximum).Maximum
        $tzd = @((Invoke-Dv -Path "timezonedefinitions?`$filter=timezonecode eq $([int]$rule.timezonecode)&`$select=standardname").value) | Select-Object -First 1
        if (-not $tzd) { return $null }
        $zone = [TimeZoneInfo]::FindSystemTimeZoneById($tzd.standardname)
        $fmt = { param($m) '{0:D2}:{1:D2}' -f [int][Math]::Floor($m / 60), [int]($m % 60) }
        return [pscustomobject]@{ Zone = $zone; Start = (& $fmt $startMin); End = (& $fmt $endMin); Code = [int]$rule.timezonecode; Name = $tzd.standardname }
    }
    catch { Write-ImportLog "Could not read the plan's working calendar ($($_.Exception.Message)); using -TimeZoneId and -WorkDayStart/-WorkDayEnd." 'WARN'; return $null }
}
function Use-PlanCalendar([string]$ProjectId, [TimeZoneInfo]$Fallback) {
    # Returns the time zone to send dates in, and sets the work-day times, from the plan calendar when it can be read.
    $cal = Get-PlanCalendar $ProjectId
    if (-not $cal) { return $Fallback }
    if (($script:Bound.ContainsKey('TimeZoneId') -and $cal.Zone.Id -ne $Fallback.Id) -or ($script:Bound.ContainsKey('WorkDayStart') -and $WorkDayStart -ne $cal.Start) -or ($script:Bound.ContainsKey('WorkDayEnd') -and $WorkDayEnd -ne $cal.End)) {
        Write-ImportLog "The plan's working calendar ($($cal.Name), $($cal.Start)-$($cal.End)) is used instead of -TimeZoneId/-WorkDayStart/-WorkDayEnd, so task durations match the file." 'WARN'
    }
    $script:WorkDayStart = $cal.Start; $script:WorkDayEnd = $cal.End
    Write-ImportLog "Plan working calendar: $($cal.Name), work day $($cal.Start)-$($cal.End). Dates are sent in this calendar."
    return $cal.Zone
}
function Get-PlanContext([string]$ProjectId) {
    if ($DryRun) {
        # Offline stand-in for a brand-new plan: one default bucket and unnamed built-in labels (placeholder IDs).
        return [pscustomobject]@{ Id = $ProjectId; Name = $PlanName; Buckets = @([pscustomobject]@{ msdyn_projectbucketid = '00000000-0000-0000-0000-0000000000b1'; msdyn_name = '(default bucket)' })
            Labels = @(1..25 | ForEach-Object { [pscustomobject]@{ msdyn_projectlabelid = ('00000000-0000-0000-0000-{0:D12}' -f $_); msdyn_projectlabeltext = $null } }); Goals = @(); Team = @() }
    }
    $proj = Invoke-Dv -Path "$($script:Ent.project)($ProjectId)?`$select=msdyn_subject,msdyn_projectid"
    return [pscustomobject]@{ Id = $proj.msdyn_projectid; Name = $proj.msdyn_subject
        Buckets = @(Get-ByProject 'bucket' $ProjectId); Labels = @(Get-ByProject 'label' $ProjectId)
        Goals = @(Get-ByProject 'goal' $ProjectId); Team = @(Get-ByProject 'team' $ProjectId) }
}
function Find-PlanByName([string]$Name) {
    $q = [uri]::EscapeDataString($Name.Replace("'", "''"))
    return @(Get-DvAll "$($script:Ent.project)?`$select=msdyn_subject,msdyn_projectid,createdon&`$filter=msdyn_subject eq '$q'")
}
function Resolve-Person([string]$Upn) {
    # Read-only: the Dataverse user and bookable resource for a UPN. Planner team members point at bookable resources.
    $q = [uri]::EscapeDataString($Upn.Replace("'", "''"))
    $u = @(Get-DvAll "systemusers?`$select=systemuserid,fullname,domainname,internalemailaddress,isdisabled&`$filter=domainname eq '$q' or internalemailaddress eq '$q'")
    $res = @(); if ($u.Count -eq 1) { $res = @(Get-DvAll "bookableresources?`$select=bookableresourceid,name&`$filter=_userid_value eq $($u[0].systemuserid)") }
    return [pscustomobject]@{ Upn = $Upn; Users = $u; Resources = $res }
}

# =====================================================================================================================
# Manifest: one CSV row per created or renamed item, written after every batch. Drives resume, Verify and Undo.
# =====================================================================================================================
function Get-ManifestFile { if ($ManifestPath) { return $ManifestPath } else { return (Join-Path $OutputFolder 'manifest.csv') } }
function Read-Manifest {
    $f = Get-ManifestFile
    if (-not (Test-Path -LiteralPath $f)) { return @() }
    return @(Import-Csv -LiteralPath $f -Encoding utf8)
}
function Add-Manifest([object[]]$Rows) {
    if (-not $Rows.Count) { return }
    $f = Get-ManifestFile
    $csv = $Rows | ConvertTo-Csv
    if (-not (Test-Path -LiteralPath $f)) { Set-Content -LiteralPath $f -Value $csv -Encoding utf8 } else { Add-Content -LiteralPath $f -Value ($csv | Select-Object -Skip 1) -Encoding utf8 }
}
function ConvertTo-ManifestRow($Key, $Kind, $Guid, $Entity, $OpSet = '', $Batch = 0, $Old = '', $Level = '') {
    [pscustomobject]@{ key = "$Key"; kind = $Kind; guid = "$Guid"; entity = $Entity; operationSet = "$OpSet"; batch = $Batch; oldValue = "$Old"; level = "$Level"; utc = (Get-Date).ToUniversalTime().ToString('o') }
}

# =====================================================================================================================
# Project schedule API: msdyn_ExecuteOperationSetV3 (one call: create the set, stage the operations, execute)
# =====================================================================================================================
$script:Batch = 0
$script:WhatIfOn = $false
function Test-Proceed {
    # Central confirmation gate for every tenant write. The script itself declares SupportsShouldProcess/ConfirmImpact High;
    # this helper forwards to the script's $PSCmdlet so -WhatIf and -Confirm behave as documented.
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSShouldProcess', '', Justification = 'Forwards to the script-level PSCmdlet.ShouldProcess.')]
    param([string]$Target, [string]$Action)
    if ($script:WhatIfOn) { Write-ImportLog "What if: $Action on $Target" 'WARN'; return $false }
    if ($script:ConfirmedAll) { return $true }
    return $script:Cmdlet.ShouldProcess($Target, $Action)
}
function Get-OperationSetId([string]$ProjectId, [string]$Description) {
    $d = [uri]::EscapeDataString($Description.Replace("'", "''"))
    $r = Invoke-Dv -Path "$($script:Ent.operationset)?`$select=msdyn_operationsetid&`$filter=_msdyn_project_value eq $ProjectId and msdyn_description eq '$d'&`$orderby=createdon desc&`$top=100"
    return @($r.value | ForEach-Object { $_.msdyn_operationsetid })
}
function Wait-OperationSet([string]$Id, [string]$Description) {
    # Observed status values: 192350000 Open, 192350001 Pending, 192350002 Abandoned, 192350003 Completed, 192350004 Failed.
    $deadline = (Get-Date).AddMinutes(15)
    while ((Get-Date) -lt $deadline) {
        $o = Invoke-Dv -Path "$($script:Ent.operationset)($Id)?`$select=msdyn_status"
        $st = [int64]$o.msdyn_status
        if ($st -eq 192350003) { Write-ImportLog "Operation set $Id completed." 'OK'; return }
        if ($st -in 192350002, 192350004) {
            Exit-WithError ("Operation set $Id ($Description) failed (status $st). Nothing in this batch was saved; earlier batches are kept and listed in the manifest. " +
                'Read the reason in the environment under Settings > Schedule Integration > Operation Sets and PSS Error Logs (Microsoft Learn: Project schedule APIs, Error handling); the batch payload is in the payloads folder. Fix the Excel row, then run the same command again to resume.') 'TROUBLESHOOTING.md#operation-set-failed'
        }
        Start-Sleep -Seconds 5
    }
    Exit-WithError "Operation set $Id ($Description) did not finish in 15 minutes. Do not delete anything: run -Mode Verify, then run Import again to resume." 'TROUBLESHOOTING.md#operation-set-failed'
}
function Invoke-ScheduleBatch {
    param([string]$ProjectId, [string]$Description, [object[]]$Create = @(), [object[]]$Update = @(), [object[]]$Delete = @())
    $script:Batch++
    $n = $Create.Count + $Update.Count + $Delete.Count
    if ($n -gt $script:Limits.MaxOpsPerSet) { Exit-WithError "Internal error: batch $($script:Batch) has $n operations (> $($script:Limits.MaxOpsPerSet))." }
    $body = [ordered]@{ ProjectId = $ProjectId; OperationSetDescription = $Description }
    if ($Create.Count) { $body.CreateEntityCollection = $Create }
    if ($Update.Count) { $body.UpdateEntityCollection = $Update }
    if ($Delete.Count) { $body.DeleteEntityCollection = $Delete }
    $dir = if ($DryRun) { 'dryrun' } else { 'payloads' }
    $file = '{0}/{1}/{2:000}_{3}.json' -f $OutputFolder, $dir, $script:Batch, ($Description -replace '[^A-Za-z0-9]+', '_')
    Save-Json $body $file
    Write-ImportLog ('Batch {0}: {1} ({2} create, {3} update, {4} delete)' -f $script:Batch, $Description, $Create.Count, $Update.Count, $Delete.Count)
    if ($DryRun) { return [pscustomobject]@{ OperationSetId = "dryrun-$($script:Batch)"; Sent = $false } }
    if (-not (Test-Proceed "plan $ProjectId, batch $($script:Batch) '$Description' ($n operations)" 'Execute operation set')) { return [pscustomobject]@{ OperationSetId = ''; Sent = $false } }
    $before = @(Get-OperationSetId $ProjectId $Description)
    # Sent ONCE. A client timeout does not mean failure: the engine may still finish it, and resending the same IDs fails.
    $r = $null
    try { $r = Invoke-Dv -Method POST -Path 'msdyn_ExecuteOperationSetV3' -Body $body -MaxTry 1 }
    catch { if ("$($_.Exception.Message)" -match 'gave up after|timed out|Timeout') { Write-ImportLog 'The call did not return in time; looking for its operation set instead of resending.' 'WARN' } else { throw } }
    $opId = $null
    if ($r -and $r.PSObject.Properties['OperationSetResponse']) {
        $mm = [regex]::Match([string]$r.OperationSetResponse, '"Key":"OperationSetId","Value":"([0-9a-fA-F-]{36})"')
        if ($mm.Success) { $opId = $mm.Groups[1].Value }
        else { $mm = [regex]::Match([string]$r.OperationSetResponse, '"operationSetId"\s*:\s*"([0-9a-fA-F-]{36})"'); if ($mm.Success) { $opId = $mm.Groups[1].Value } }
    }
    if (-not $opId) {
        for ($i = 1; $i -le 24 -and -not $opId; $i++) {
            Start-Sleep -Seconds 5
            $new = @(Get-OperationSetId $ProjectId $Description | Where-Object { $before -notcontains $_ })
            if ($new.Count -eq 1) { $opId = $new[0] } elseif ($new.Count -gt 1) { Exit-WithError "More than one new operation set for '$Description'. Stop and run -Mode Verify." 'TROUBLESHOOTING.md#operation-set-failed' }
        }
        if (-not $opId) { Exit-WithError "The batch was sent but no operation set for '$Description' appeared within 2 minutes. Run -Mode Verify before anything else." 'TROUBLESHOOTING.md#operation-set-failed' }
    }
    Wait-OperationSet $opId $Description
    return [pscustomobject]@{ OperationSetId = $opId; Sent = $true }
}


# =====================================================================================================================
# Building the operations (pure: used by -DryRun and by the live Import)
# =====================================================================================================================
function Get-TaskGuidMap($Validation) {
    # Existing GUIDs come from the manifest (resume); new tasks get new GUIDs (Learn: you may supply the ID).
    $done = @{}; foreach ($m in (Read-Manifest)) { if ($m.kind -eq 'task') { $done[$m.key] = $m.guid } }
    $g = @{}; foreach ($t in $Validation.Tasks) { $g[$t.Id] = if ($done.ContainsKey($t.Id)) { $done[$t.Id] } else { [guid]::NewGuid().ToString() } }
    return $g
}
function Get-ContainerOperation($Validation, $Ctx, [TimeZoneInfo]$Zone) {
    # Buckets: the new plan's default bucket is renamed to the first bucket; the others are created.
    # Goals are created. The plan start is set to the earliest StartDate.
    $done = @{}; foreach ($m in (Read-Manifest)) { $done["$($m.kind)|$($m.key)"] = $m.guid }
    $create = [System.Collections.Generic.List[object]]::new(); $update = [System.Collections.Generic.List[object]]::new(); $rows = [System.Collections.Generic.List[object]]::new()
    $bucketIds = @{}; $goalIds = @{}
    $projBind = "/$($script:Ent.project)($($Ctx.Id))"
    $bNav = Get-NavName 'bucket' 'project' 'msdyn_project'
    $first = $true
    foreach ($b in $Validation.Buckets) {
        $ex = @($Ctx.Buckets | Where-Object { $_.msdyn_name -ceq $b })
        if ($ex.Count) { $bucketIds[$b] = $ex[0].msdyn_projectbucketid; $first = $false; continue }
        if ($done.ContainsKey("bucket|$b")) { $bucketIds[$b] = $done["bucket|$b"]; $first = $false; continue }
        if ($done.ContainsKey("bucketrename|$b")) { $bucketIds[$b] = $done["bucketrename|$b"]; $first = $false; continue }
        $default = @($Ctx.Buckets | Where-Object { $Validation.Buckets -cnotcontains $_.msdyn_name })
        if ($first -and $Ctx.Buckets.Count -eq 1 -and $default.Count -eq 1 -and -not @(Read-Manifest | Where-Object kind -eq 'bucketrename').Count) {
            $id = $default[0].msdyn_projectbucketid; $bucketIds[$b] = $id
            $update.Add([ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projectbucket'; msdyn_projectbucketid = $id; msdyn_name = $b })
            $rows.Add((ConvertTo-ManifestRow $b 'bucketrename' $id $script:EntLogical.bucket '' 0 $default[0].msdyn_name))
        }
        else {
            $id = [guid]::NewGuid().ToString(); $bucketIds[$b] = $id
            $create.Add([ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projectbucket'; msdyn_projectbucketid = $id; "$bNav@odata.bind" = $projBind; msdyn_name = $b })
            $rows.Add((ConvertTo-ManifestRow $b 'bucket' $id $script:EntLogical.bucket))
        }
        $first = $false
    }
    if ($Validation.Goals.Count) {
        if (-not $script:Ent.goal) { Exit-WithError 'This environment has no goal table (msdyn_projectgoal); remove the Goal column values or update the Project solution.' 'TROUBLESHOOTING.md#dataverse-errors' }
        $gNav = Get-NavName 'goal' 'project' 'msdyn_projectid'
        foreach ($n in $Validation.Goals) {
            $ex = @($Ctx.Goals | Where-Object { $_.($script:Fields.nameGoal) -ceq $n })
            if ($ex.Count) { $goalIds[$n] = $ex[0].msdyn_projectgoalid; continue }
            if ($done.ContainsKey("goal|$n")) { $goalIds[$n] = $done["goal|$n"]; continue }
            $id = [guid]::NewGuid().ToString(); $goalIds[$n] = $id
            $create.Add([ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projectgoal'; msdyn_projectgoalid = $id; "$gNav@odata.bind" = $projBind; $script:Fields.nameGoal = $n })
            $rows.Add((ConvertTo-ManifestRow $n 'goal' $id $script:EntLogical.goal))
        }
    }
    if ($Validation.Stats.firstStart -and -not $done.ContainsKey('planstart|plan')) {
        $iso = ConvertTo-UtcIso ([datetime]$Validation.Stats.firstStart) $WorkDayStart $Zone
        $update.Add([ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_project'; msdyn_projectid = $Ctx.Id; msdyn_scheduledstart = $iso })
        $rows.Add((ConvertTo-ManifestRow 'plan' 'planstart' $Ctx.Id $script:EntLogical.project '' 0 ''))
    }
    return [pscustomobject]@{ Create = $create.ToArray(); Update = $update.ToArray(); Rows = $rows.ToArray(); Buckets = $bucketIds; Goals = $goalIds }
}
function ConvertTo-TaskEntity($Task, $Ctx, $Cont, $Guids, [TimeZoneInfo]$Zone) {
    $f = $script:Fields
    $e = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projecttask'; msdyn_projecttaskid = $Guids[$Task.Id]
        'msdyn_project@odata.bind' = "/$($script:Ent.project)($($Ctx.Id))"; msdyn_subject = $Task.Title }
    if ($Task.EffectiveBucket -and $Cont.Buckets.ContainsKey($Task.EffectiveBucket)) { $e['msdyn_projectbucket@odata.bind'] = "/$($script:Ent.bucket)($($Cont.Buckets[$Task.EffectiveBucket]))" }
    elseif ($Ctx.Buckets.Count) { $e['msdyn_projectbucket@odata.bind'] = "/$($script:Ent.bucket)($($Ctx.Buckets[0].msdyn_projectbucketid))" }
    if ($Task.ParentId) { $e['msdyn_parenttask@odata.bind'] = "/$($script:Ent.task)($($Guids[$Task.ParentId]))" } else { $e.msdyn_outlinelevel = 1 }
    foreach ($kv in (Get-TaskScheduleField $Task $Zone).GetEnumerator()) { $e[$kv.Key] = $kv.Value }
    if ($Task.Priority -and $f.priority -and $script:PriorityMap.ContainsKey($Task.Priority)) { $e[$f.priority] = $script:PriorityMap[$Task.Priority] }
    if ($Task.Notes -and $f.description) { $e[$f.description] = ConvertTo-PlannerNote $Task.Notes }
    return $e
}
function Get-TaskScheduleField($Task, [TimeZoneInfo]$Zone) {
    # Dates, effort, duration and progress. Effort, duration and progress only on tasks without subtasks.
    $f = $script:Fields; $h = [ordered]@{}
    if ($Task.Start) { $s = ConvertTo-UtcIso $Task.Start $WorkDayStart $Zone; if ($f.start) { $h[$f.start] = $s }; if ($f.schedStart) { $h[$f.schedStart] = $s } }
    if ($Task.Finish -and $f.schedEnd) { $h[$f.schedEnd] = ConvertTo-UtcIso $Task.Finish $WorkDayEnd $Zone }
    if (-not $Task.IsSummary) {
        if ($null -ne $Task.EffortHours -and $f.effort) { $h[$f.effort] = [double]$Task.EffortHours }
        if ($null -ne $Task.DurationDays -and $f.duration) { $h[$f.duration] = [double]$Task.DurationDays }
        if ($null -ne $Task.PercentComplete -and $f.progress) { $h[$f.progress] = [Math]::Round([double]$Task.PercentComplete / 100, 4) }
    }
    return $h
}
function Get-ImportOperation {
    # Returns the ordered operation list. ORDER MATTERS (lessons from a live load):
    #  1 task      parents first (sorted by level)
    #  2 assignment
    #  3 taskfix   re-send effort + duration: assigning a person makes the engine recompute duration from effort
    #  4 taskgoal  one goal per task, never on a summary task
    #  5 schedfix  re-send dates, effort, duration, progress BEFORE any dependency exists: re-sending dates of two
    #              linked tasks in one batch made the engine drop that link
    #  6 dependency finish-to-start, created last
    # Labels are a separate, final phase (Get-LabelOperation) because a new plan gets its labels only when first opened.
    param($Validation, $Ctx, $Cont, $Guids, [hashtable]$TeamMap, [TimeZoneInfo]$Zone)
    $ops = [System.Collections.Generic.List[object]]::new()
    $taskSet = "/$($script:Ent.task)"
    foreach ($t in $Validation.Tasks) { $ops.Add([pscustomobject]@{ kind = 'task'; key = $t.Id; level = $t.Level; entity = (ConvertTo-TaskEntity $t $Ctx $Cont $Guids $Zone) }) }
    $assigned = @{}
    foreach ($t in @($Validation.Tasks | Where-Object { -not $_.IsSummary -and $_.Assignees.Count })) {
        foreach ($u in $t.Assignees) {
            if (-not $TeamMap.ContainsKey($u)) { continue }
            $assigned[$t.Id] = $true
            $ops.Add([pscustomobject]@{ kind = 'assignment'; key = "$($t.Id)|$u"; level = $t.Level; entity = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_resourceassignment'; msdyn_resourceassignmentid = [guid]::NewGuid().ToString()
                        'msdyn_taskid@odata.bind' = "$taskSet($($Guids[$t.Id]))"; 'msdyn_projectteamid@odata.bind' = "/$($script:Ent.team)($($TeamMap[$u]))"
                        'msdyn_projectid@odata.bind' = "/$($script:Ent.project)($($Ctx.Id))"; msdyn_name = $t.Title.Substring(0, [Math]::Min(100, $t.Title.Length)) } })
        }
    }
    foreach ($t in @($Validation.Tasks | Where-Object { $assigned.ContainsKey($_.Id) })) {
        $e = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projecttask'; msdyn_projecttaskid = $Guids[$t.Id] }
        if ($null -ne $t.EffortHours -and $script:Fields.effort) { $e[$script:Fields.effort] = [double]$t.EffortHours }
        if ($null -ne $t.DurationDays -and $script:Fields.duration) { $e[$script:Fields.duration] = [double]$t.DurationDays }
        if ($e.Count -gt 2) { $ops.Add([pscustomobject]@{ kind = 'taskfix'; key = "$($t.Id)|fix"; level = $t.Level; entity = $e }) }
    }
    if ($Validation.Goals.Count) {
        $lt = Get-NavName 'tasktogoal' 'task' 'msdyn_projecttaskid'; $lg = Get-NavName 'tasktogoal' 'goal' 'msdyn_projectgoalid'; $lp = Get-NavName 'tasktogoal' 'project' $null
        foreach ($t in @($Validation.Tasks | Where-Object Goal)) {
            $e = [ordered]@{ '@odata.type' = "Microsoft.Dynamics.CRM.$($script:EntLogical.tasktogoal)"; "$($script:EntLogical.tasktogoal)id" = [guid]::NewGuid().ToString()
                "$lt@odata.bind" = "$taskSet($($Guids[$t.Id]))"; "$lg@odata.bind" = "/$($script:Ent.goal)($($Cont.Goals[$t.Goal]))" }
            if ($lp) { $e["$lp@odata.bind"] = "/$($script:Ent.project)($($Ctx.Id))" }
            $ops.Add([pscustomobject]@{ kind = 'taskgoal'; key = "$($t.Id)|$($t.Goal)"; level = $t.Level; entity = $e })
        }
    }
    foreach ($t in @($Validation.Tasks | Where-Object { -not $_.IsSummary })) {
        $sf = Get-TaskScheduleField $t $Zone
        if (-not $sf.Count) { continue }
        $e = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projecttask'; msdyn_projecttaskid = $Guids[$t.Id] }
        foreach ($kv in $sf.GetEnumerator()) { $e[$kv.Key] = $kv.Value }
        $ops.Add([pscustomobject]@{ kind = 'schedfix'; key = "$($t.Id)|sched"; level = $t.Level; entity = $e })
    }
    $dp = Get-NavName 'dependency' 'project' 'msdyn_Project'
    $dPred = if ($DryRun) { 'msdyn_PredecessorTask' } else { (Get-EntityMeta $script:EntLogical.dependency)['msdyn_predecessortask'].Nav }
    $dSucc = if ($DryRun) { 'msdyn_SuccessorTask' } else { (Get-EntityMeta $script:EntLogical.dependency)['msdyn_successortask'].Nav }
    if (-not $dPred) { $dPred = 'msdyn_predecessortask' }; if (-not $dSucc) { $dSucc = 'msdyn_successortask' }
    foreach ($l in $Validation.Links) {
        $ops.Add([pscustomobject]@{ kind = 'dependency'; key = "$($l.From)>$($l.To)"; level = 0; entity = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projecttaskdependency'; msdyn_projecttaskdependencyid = [guid]::NewGuid().ToString()
                    "$dp@odata.bind" = "/$($script:Ent.project)($($Ctx.Id))"; "$dPred@odata.bind" = "$taskSet($($Guids[$l.From]))"; "$dSucc@odata.bind" = "$taskSet($($Guids[$l.To]))"
                    "$($script:Fields.depLinkType)" = $script:DepFS } })
    }
    return $ops.ToArray()
}
function Get-LabelOperation($Validation, $Ctx, $Guids) {
    # Labels cannot be created through the API, only renamed (Learn). Unnamed built-in labels are renamed to the
    # names in the file, then tasks are linked to them.
    $done = @{}; foreach ($m in (Read-Manifest)) { $done["$($m.kind)|$($m.key)"] = $m.guid }
    $nameAttr = $script:Fields.nameLabel
    $update = [System.Collections.Generic.List[object]]::new(); $rows = [System.Collections.Generic.List[object]]::new(); $ids = @{}
    $taken = @{}; foreach ($l in $Ctx.Labels) { $n = $l.$nameAttr; if ($n) { $taken[$n] = $l.msdyn_projectlabelid } }
    $free = [System.Collections.Generic.Queue[object]]::new(); foreach ($l in @($Ctx.Labels | Where-Object { -not $_.$nameAttr })) { $free.Enqueue($l) }
    foreach ($n in $Validation.Labels) {
        if ($taken.ContainsKey($n)) { $ids[$n] = $taken[$n]; continue }
        if ($done.ContainsKey("label|$n")) { $ids[$n] = $done["label|$n"]; continue }
        if (-not $free.Count) { Exit-WithError "The plan has no unused label left for '$n' (it has $($Ctx.Labels.Count) labels; the file uses $($Validation.Labels.Count) names). Use fewer label names, then run Import again: it resumes." 'TROUBLESHOOTING.md#labels' }
        $v = $free.Dequeue(); $ids[$n] = $v.msdyn_projectlabelid
        $update.Add([ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projectlabel'; msdyn_projectlabelid = $v.msdyn_projectlabelid; $nameAttr = $n })
        $rows.Add((ConvertTo-ManifestRow $n 'label' $v.msdyn_projectlabelid $script:EntLogical.label '' 0 ''))
    }
    $lt = Get-NavName 'tasktolabel' 'task' 'msdyn_ProjectTaskId'; $ll = Get-NavName 'tasktolabel' 'label' 'msdyn_ProjectLabelId'; $lp = Get-NavName 'tasktolabel' 'project' $null
    $links = [System.Collections.Generic.List[object]]::new()
    foreach ($t in $Validation.Tasks) {
        foreach ($n in $t.Labels) {
            $e = [ordered]@{ '@odata.type' = "Microsoft.Dynamics.CRM.$($script:EntLogical.tasktolabel)"; "$($script:EntLogical.tasktolabel)id" = [guid]::NewGuid().ToString()
                "$lt@odata.bind" = "/$($script:Ent.task)($($Guids[$t.Id]))"; "$ll@odata.bind" = "/$($script:Ent.label)($($ids[$n]))" }
            if ($lp) { $e["$lp@odata.bind"] = "/$($script:Ent.project)($($Ctx.Id))" }
            $links.Add([pscustomobject]@{ kind = 'tasklabel'; key = "$($t.Id)|$n"; level = $t.Level; entity = $e })
        }
    }
    return [pscustomobject]@{ Update = $update.ToArray(); Rows = $rows.ToArray(); Links = $links.ToArray() }
}
function Get-EntityId($Op) {
    foreach ($k in $Op.entity.Keys) { if ($k -match '^msdyn_.*id$' -and $k -notmatch 'bind') { return $Op.entity[$k] } }
}
function Invoke-OperationList($Ctx, [object[]]$Ops, [string]$Label) {
    # Sends operations kind by kind, in chunks of -BatchSize, skipping what the manifest already holds (resume).
    $done = @{}; foreach ($m in (Read-Manifest)) { $done["$($m.kind)|$($m.key)"] = $true }
    $todo = @($Ops | Where-Object { -not $done.ContainsKey("$($_.kind)|$($_.key)") })
    if ($Ops.Count -ne $todo.Count) { Write-ImportLog "$($Ops.Count - $todo.Count) operation(s) already in the manifest are skipped (resume)." }
    $entityOf = @{ task = 'task'; assignment = 'assignment'; taskfix = 'task'; taskgoal = 'tasktogoal'; schedfix = 'task'; dependency = 'dependency'; tasklabel = 'tasktolabel' }
    $sent = 0
    foreach ($kind in 'task', 'assignment', 'taskfix', 'taskgoal', 'schedfix', 'dependency', 'tasklabel') {
        $set = @($todo | Where-Object kind -eq $kind)
        if ($kind -eq 'task') { $set = @($set | Sort-Object level) }
        foreach ($chunk in Split-Batch $set $BatchSize) {
            $ents = @($chunk | ForEach-Object { $_.entity })
            $r = if ($kind -in 'taskfix', 'schedfix') { Invoke-ScheduleBatch -ProjectId $Ctx.Id -Description "$Label-$kind-$($script:Batch + 1)" -Update $ents }
            else { Invoke-ScheduleBatch -ProjectId $Ctx.Id -Description "$Label-$kind-$($script:Batch + 1)" -Create $ents }
            if ($r.Sent) {
                Add-Manifest @($chunk | ForEach-Object { ConvertTo-ManifestRow $_.key $kind (Get-EntityId $_) $script:EntLogical[$entityOf[$kind]] $r.OperationSetId $script:Batch '' $_.level })
                $sent += $chunk.Count
            }
        }
    }
    return $sent
}


# =====================================================================================================================
# Modes
# =====================================================================================================================
function Get-PlanZone {
    if (-not $TimeZoneId) { return [TimeZoneInfo]::Local }
    try { return [TimeZoneInfo]::FindSystemTimeZoneById($TimeZoneId) }
    catch { Exit-WithError "Time zone '$TimeZoneId' is not known on this computer. Use an IANA name such as America/Bogota or a Windows name such as 'SA Pacific Standard Time'." 'TROUBLESHOOTING.md#parameter-errors' 2 }
}
function Invoke-Validation {
    $sheet = Read-TaskSheet -Path $ExcelPath -Sheet $WorksheetName -BucketsSheet $BucketsWorksheetName
    $v = Test-TaskData -Sheet $sheet
    foreach ($w in $v.Warnings) { Write-ImportLog $w 'WARN' }
    foreach ($e in $v.Errors) { Write-ImportLog $e 'ERROR' }
    Save-Json ([ordered]@{ file = (Resolve-Path -LiteralPath $ExcelPath).Path; errors = $v.Errors; warnings = $v.Warnings; stats = $v.Stats }) (Join-Path $OutputFolder 'validation.json')
    if ($v.Errors.Count) { Exit-WithError "The file has $($v.Errors.Count) error(s), listed above and in $(Join-Path $OutputFolder 'validation.json'). Fix them and run again. Nothing was sent." 'TROUBLESHOOTING.md#validation-errors' }
    $s = $v.Stats
    Write-ImportLog ("File OK: {0} tasks ({1} summary, {2} subtasks without children, {3} levels), {4} buckets, {5} labels ({6} links), {7} goals ({8} links), {9} assignees ({10} assignments), {11} dependencies, {12} warning(s)." -f
        $s.tasks, $s.summaryTasks, $s.leafTasks, $s.maxLevel, $s.buckets, $s.labels, $s.labelLinks, $s.goals, $s.goalLinks, $s.assignees, $s.assignments, $s.dependencies, $v.Warnings.Count) 'OK'
    return $v
}
function Test-Tenant {
    # Read-only, no sign-in: the OpenID Connect discovery document of the tenant.
    try { $null = Invoke-RestMethod -Uri "$(Get-LoginHost)/$TenantId/v2.0/.well-known/openid-configuration"; Write-ImportLog "Tenant $TenantId found." 'OK' }
    catch { Exit-WithError "Tenant '$TenantId' was not found (OpenID configuration not available). Check -TenantId: Entra admin center > Overview > Tenant ID." 'TROUBLESHOOTING.md#sign-in-errors' }
}
function Get-PlanLink([string]$ProjectId) {
    # Direct Planner link of a premium plan. Format confirmed from a real Planner link (live test 2026-12-13):
    # https://planner.cloud.microsoft/webui/premiumplan/<plan id>/org/<OrganizationId from WhoAmI>?tid=<tenant id>
    if (-not $script:OrgId -or -not $script:TenantGuid) { return $null }
    return "https://planner.cloud.microsoft/webui/premiumplan/$ProjectId/org/$($script:OrgId)?tid=$($script:TenantGuid)"
}
function Show-PlanLink([string]$ProjectId, [string]$Name) {
    $link = Get-PlanLink $ProjectId
    Write-Host ''
    if ($link) {
        Write-Host "Open the plan '$Name' once with this link so it appears in Planner > My plans:" -ForegroundColor Cyan
        Write-Host "  $link" -ForegroundColor Cyan
        Write-ImportLog "Plan link: $link (open it once so the plan appears in My plans)."
    }
    else {
        Write-Host "Open the plan '$Name' once in Planner so it appears in My plans (Planner > search for the plan name)." -ForegroundColor Cyan
    }
    Write-Host 'A new plan is private to the person who created it (Privacy "Only you") until it is shared.'
}
function Connect-AndPrepare {
    if ($AuthMode -eq 'App') { Test-Tenant; Test-AppRegistration }
    Connect-Person
    $who = Invoke-Dv -Path 'WhoAmI'
    Write-ImportLog "Dataverse environment reached: $OrgUrl (user id $($who.UserId))." 'OK'
    $script:OrgId = [string]$who.OrganizationId
    $script:TenantGuid = $null
    if ($TenantId -and (Test-IsGuid $TenantId)) { $script:TenantGuid = $TenantId }
    elseif ($AuthMode -eq 'AzPowerShell') { try { $c = Get-AzContext; if ($c -and $c.Tenant -and (Test-IsGuid $c.Tenant.Id)) { $script:TenantGuid = $c.Tenant.Id } } catch { Write-Verbose 'Tenant id not available from the Azure PowerShell context.' } }
    if (-not $script:TenantGuid) {
        # Resolve the tenant GUID from its OpenID configuration (issuer ends with the tenant GUID). Works for a domain given in -TenantId.
        try { $t = if ($TenantId) { $TenantId } else { 'organizations' }; $cfg = Invoke-RestMethod -Uri "$(Get-LoginHost)/$t/v2.0/.well-known/openid-configuration"; if ($cfg.issuer -match '([0-9a-fA-F-]{36})') { $script:TenantGuid = $Matches[1] } } catch { Write-Verbose 'Tenant id not resolved; the plan link will be printed without it only if unknown.' }
    }
    Resolve-EntitySet
    Resolve-Field
    return $who
}
function Get-TeamMap($Ctx, [string[]]$Upns, [switch]$CreateMissing, [switch]$Quiet) {
    # Maps each assignee UPN to a project team member of the plan. Missing team members are created with
    # msdyn_CreateTeamMemberV1 (Learn: it cannot be inside an operation set). People who cannot be resolved stay unassigned.
    $map = @{}
    if ($NoAssignments -or -not $Upns.Count) { return $map }
    $pNav = Get-NavName 'team' 'project' 'msdyn_project'
    foreach ($u in $Upns) {
        $pp = Resolve-Person $u
        if ($pp.Users.Count -ne 1) { if (-not $Quiet) { Write-ImportLog "Assignee $u was not found as a user in this environment ($($pp.Users.Count) matches); their tasks stay unassigned." 'WARN' }; continue }
        if ($pp.Users[0].isdisabled) { if (-not $Quiet) { Write-ImportLog "Assignee $u is disabled in this environment; their tasks stay unassigned." 'WARN' }; continue }
        if ($pp.Resources.Count -ne 1) { if (-not $Quiet) { Write-ImportLog "Assignee $u has $($pp.Resources.Count) bookable resources (need exactly 1); their tasks stay unassigned. See TROUBLESHOOTING.md#assignments." 'WARN' }; continue }
        $rid = $pp.Resources[0].bookableresourceid
        $hit = @($Ctx.Team | Where-Object { $_.PSObject.Properties['_msdyn_bookableresourceid_value'] -and $_._msdyn_bookableresourceid_value -eq $rid })
        if ($hit.Count -ge 1) { $map[$u] = $hit[0].msdyn_projectteamid; continue }
        if (-not $CreateMissing) { $map[$u] = '(to be added)'; continue }
        $g = [guid]::NewGuid().ToString()
        $rNav = (Get-EntityMeta $script:EntLogical.team)['msdyn_bookableresourceid'].Nav; if (-not $rNav) { $rNav = 'msdyn_bookableresourceid' }
        $tm = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projectteam'; msdyn_projectteamid = $g; "$pNav@odata.bind" = "/$($script:Ent.project)($($Ctx.Id))"; "$rNav@odata.bind" = "/bookableresources($rid)"; msdyn_name = $pp.Resources[0].name }
        if (-not (Test-Proceed "team member '$($pp.Resources[0].name)' in plan '$($Ctx.Name)'" 'Add project team member (msdyn_CreateTeamMemberV1)')) { continue }
        $script:Batch++
        Save-Json @{ TeamMember = $tm } ('{0}/payloads/{1:000}_AddTeamMember.json' -f $OutputFolder, $script:Batch)
        $null = Invoke-Dv -Method POST -Path 'msdyn_CreateTeamMemberV1' -Body @{ TeamMember = $tm }
        Add-Manifest @(ConvertTo-ManifestRow $u 'team' $g $script:EntLogical.team '' $script:Batch)
        Write-ImportLog "Added $u as a team member of the plan (task assignment only; plan sharing is not changed)." 'OK'
        $map[$u] = $g
    }
    return $map
}
function Invoke-CheckSetup {
    $report = [System.Collections.Generic.List[object]]::new()
    $add = { param($Check, $Status, $Detail) $report.Add([pscustomobject]@{ check = $Check; status = $Status; detail = $Detail }); Write-ImportLog "$($Check): $Status - $Detail" $(if ($Status -eq 'PASS') { 'OK' } elseif ($Status -eq 'FAIL') { 'ERROR' } else { 'WARN' }) }
    $who = Connect-AndPrepare
    & $add 'Sign-in and Dataverse' 'PASS' "WhoAmI user $($who.UserId) in $OrgUrl"
    & $add 'Project tables' 'PASS' 'msdyn_project and msdyn_projecttask exist (Planner premium is deployed).'
    try {
        $u = Invoke-Dv -Path "systemusers($($who.UserId))?`$select=fullname,domainname&`$expand=systemuserroles_association(`$select=name)"
        $roles = @($u.systemuserroles_association | ForEach-Object { $_.name })
        $need = @('Project User', 'Project Common' | Where-Object { $roles -notcontains $_ })
        if ($need.Count) { & $add 'Security roles' 'WARN' "Not assigned directly: $($need -join ', '). Needed in a non-default environment (roles can also come from a team)." }
        else { & $add 'Security roles' 'PASS' 'Project User and Project Common are assigned.' }
    }
    catch { & $add 'Security roles' 'WARN' "Could not read your roles: $($_.Exception.Message)" }
    & $add 'Licence' 'INFO' 'Not readable from Dataverse. You need Planner Plan 1 or Planner and Project Plan 3 (SETUP.md step 7); without it the first write fails.'
    if ($PlanName) {
        $same = @(Find-PlanByName $PlanName)
        if ($same.Count) { & $add 'Plan name' 'FAIL' "A plan named '$PlanName' already exists ($($same.Count)). Choose another -PlanName." } else { & $add 'Plan name' 'PASS' "No plan named '$PlanName' is visible to you." }
    }
    if ($ExcelPath) {
        $v = Invoke-Validation
        foreach ($upn in $v.Assignees) {
            $pp = Resolve-Person $upn
            if ($pp.Users.Count -eq 1 -and $pp.Resources.Count -eq 1) { & $add "Assignee $upn" 'PASS' 'user and bookable resource found' }
            else { & $add "Assignee $upn" 'WARN' "users $($pp.Users.Count), bookable resources $($pp.Resources.Count): tasks for this person would stay unassigned" }
        }
    }
    $report | Export-Csv -LiteralPath (Join-Path $OutputFolder 'setup_report.csv') -Encoding utf8
    $fails = @($report | Where-Object status -eq 'FAIL').Count
    Write-ImportLog "CheckSetup finished: $($report.Count) checks, $fails failed. Report: $(Join-Path $OutputFolder 'setup_report.csv'). Nothing was changed." $(if ($fails) { 'WARN' } else { 'OK' })
    if ($fails) { $script:ExitCode = 3; exit 3 }
}
function Invoke-Import {
    $v = Invoke-Validation
    $zone = Get-PlanZone
    Write-ImportLog "Dates are read as $($zone.Id), work day $WorkDayStart-$WorkDayEnd."
    if ($DryRun) {
        Resolve-Field
        $ctx = Get-PlanContext '00000000-0000-0000-0000-0000000000a1'
        $script:Batch++
        Save-Json @{ Project = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_project'; msdyn_projectid = $ctx.Id; msdyn_subject = $PlanName } } ('{0}/dryrun/{1:000}_CreateProject.json' -f $OutputFolder, $script:Batch)
        $team = @{}; if (-not $NoAssignments) { foreach ($u in $v.Assignees) { $team[$u] = [guid]::NewGuid().ToString() } }
        $cont = Get-ContainerOperation $v $ctx $zone
        $null = Invoke-ScheduleBatch -ProjectId $ctx.Id -Description 'Containers' -Create $cont.Create -Update $cont.Update
        $guids = Get-TaskGuidMap $v
        $ops = @(Get-ImportOperation $v $ctx $cont $guids $team $zone)
        $lab = Get-LabelOperation $v $ctx $guids
        # Same order as a live run: labels are the last phase (renames, then task-label links).
        $null = Invoke-OperationList $ctx $ops 'Import'
        if ($lab.Update.Count) { $null = Invoke-ScheduleBatch -ProjectId $ctx.Id -Description 'Labels-rename' -Update $lab.Update }
        $null = Invoke-OperationList $ctx $lab.Links 'Import'
        $counts = [ordered]@{ createProject = 1; teamMembers = $team.Count; bucketsCreated = @($cont.Create | Where-Object { $_.'@odata.type' -match 'bucket' }).Count; bucketsRenamed = @($cont.Update | Where-Object { $_.'@odata.type' -match 'bucket' }).Count
            goals = @($cont.Create | Where-Object { $_.'@odata.type' -match 'goal' }).Count; planStart = @($cont.Update | Where-Object { $_.'@odata.type' -match 'msdyn_project$' }).Count; labelsRenamed = $lab.Update.Count }
        foreach ($k in 'task', 'assignment', 'taskfix', 'taskgoal', 'schedfix', 'dependency') { $counts[$k] = @($ops | Where-Object kind -eq $k).Count }
        $counts['tasklabel'] = $lab.Links.Count
        $counts['operationSets'] = $script:Batch - 1
        $counts['scheduleOperations'] = $cont.Create.Count + $cont.Update.Count + $lab.Update.Count + $ops.Count + $lab.Links.Count
        Save-Json ([ordered]@{ planName = $PlanName; stats = $v.Stats; operations = $counts }) (Join-Path $OutputFolder 'dryrun/summary.json')
        Write-ImportLog ("DRY RUN finished. Nothing was sent. Would create: 1 plan, {0} team members, {1} buckets (+{2} renamed), {3} goals, {4} tasks, {5} assignments, {6} goal links, {7} label renames, {8} label links, {9} dependencies; plus {10} effort/duration and {11} schedule re-sends. {12} operation sets. Payloads: {13}" -f
            $counts.teamMembers, $counts.bucketsCreated, $counts.bucketsRenamed, $counts.goals, $counts.task, $counts.assignment, $counts.taskgoal, $counts.labelsRenamed, $counts.tasklabel, $counts.dependency, $counts.taskfix, $counts.schedfix, $counts.operationSets, (Join-Path $OutputFolder 'dryrun')) 'OK'
        return
    }
    $null = Connect-AndPrepare
    foreach ($t in $v.Tasks) {
        if ($script:Fields.titleMax -and $t.Title.Length -gt $script:Fields.titleMax) { Exit-WithError "Row $($t.Row): Title of '$($t.Id)' has $($t.Title.Length) characters; this environment allows $($script:Fields.titleMax). Nothing was sent." 'TROUBLESHOOTING.md#validation-errors' }
        if ($script:Fields.notesMax -and (ConvertTo-PlannerNote $t.Notes).Length -gt $script:Fields.notesMax) { Exit-WithError "Row $($t.Row): Notes of '$($t.Id)' are longer than the $($script:Fields.notesMax) characters this environment allows. Nothing was sent." 'TROUBLESHOOTING.md#validation-errors' }
    }
    # ---- plan: resume or create
    $m = @(Read-Manifest)
    $projRow = @($m | Where-Object kind -eq 'project') | Select-Object -First 1
    $projectId = $null
    if ($projRow) {
        $projectId = $projRow.guid
        $exists = $true
        try { $null = Invoke-Dv -Path "$($script:Ent.project)($projectId)?`$select=msdyn_subject" } catch { if ("$($_.Exception.Message)" -match 'HTTP 404') { $exists = $false } else { throw } }
        if ($exists) { Write-ImportLog "Resuming plan '$($projRow.key)' ($projectId) from $(Get-ManifestFile)." }
        elseif (-not (Invoke-PlanCreation $projectId $projRow.key)) { return }
    }
    else {
        if (-not $PlanName) { $PlanName = Read-Value 'PlanName' 'Name of the new plan' '.+' 'Any name; it must not match an existing plan.' }
        $same = @(Find-PlanByName $PlanName)
        if ($same.Count) { Exit-WithError "A plan named '$PlanName' already exists. Choose another -PlanName, or to resume an earlier run use -OutputFolder of that run. Nothing was changed." 'TROUBLESHOOTING.md#plan-name-already-exists' }
        $projectId = [guid]::NewGuid().ToString()
        if (-not (Invoke-PlanCreation $projectId $PlanName)) { return }
    }
    $ctx = Get-PlanContext $projectId
    $zone = Use-PlanCalendar $projectId $zone
    # ---- team members and assignments
    $team = Get-TeamMap $ctx $v.Assignees -CreateMissing
    if ($team.Count) { $ctx = Get-PlanContext $projectId; $team = Get-TeamMap $ctx $v.Assignees -Quiet }
    # ---- containers, tasks, links
    $cont = Get-ContainerOperation $v $ctx $zone
    if ($cont.Create.Count -or $cont.Update.Count) {
        $r = Invoke-ScheduleBatch -ProjectId $ctx.Id -Description "Import-containers-$($script:Batch + 1)" -Create $cont.Create -Update $cont.Update
        if ($r.Sent) { Add-Manifest @($cont.Rows | ForEach-Object { $_.operationSet = $r.OperationSetId; $_.batch = $script:Batch; $_ }) } else { Write-ImportLog 'Containers not created (WhatIf or declined); stopping before tasks.' 'WARN'; return }
    }
    $guids = Get-TaskGuidMap $v
    $ops = @(Get-ImportOperation $v $ctx $cont $guids $team $zone)
    $n = $ops.Count; Write-ImportLog "Sending $n operations in batches of up to $BatchSize."
    $sent = Invoke-OperationList $ctx $ops 'Import'
    # ---- labels (final phase)
    if ($v.Labels.Count) {
        $ctx = Get-PlanContext $projectId
        if (-not $ctx.Labels.Count) {
            if ($WaitForLabels -and -not $NonInteractive) {
                Write-Host "Open the plan '$($ctx.Name)' once in Planner (Planner > My plans), wait until it loads, then press Enter here." -ForegroundColor Cyan
                $null = Read-Host 'Press Enter when the plan has been opened'
                $ctx = Get-PlanContext $projectId
            }
            if (-not $ctx.Labels.Count) {
                Write-ImportLog "The new plan has no labels yet (Microsoft: labels are created the first time a plan is opened). Open the plan once in Planner, then run the same command again: it resumes and adds the $($v.Stats.labelLinks) label links." 'WARN'
                Show-PlanLink $projectId $ctx.Name
                return
            }
        }
        $lab = Get-LabelOperation $v $ctx $guids
        if ($lab.Update.Count) {
            $r = Invoke-ScheduleBatch -ProjectId $ctx.Id -Description "Import-labels-$($script:Batch + 1)" -Update $lab.Update
            if ($r.Sent) { Add-Manifest @($lab.Rows | ForEach-Object { $_.operationSet = $r.OperationSetId; $_.batch = $script:Batch; $_ }) } else { return }
        }
        $sent += Invoke-OperationList $ctx $lab.Links 'Import'
    }
    Write-ImportLog "Import finished: $sent operations sent to plan '$($ctx.Name)'. Next: run the same command with -Mode Verify." 'OK'
    Show-PlanLink $projectId $ctx.Name
}
function Invoke-PlanCreation([string]$ProjectId, [string]$Name) {
    # msdyn_CreateProjectV1 creates the project and its default bucket immediately (Learn). The GUID is supplied, so a
    # timeout can be checked instead of creating a second plan.
    $body = @{ Project = [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_project'; msdyn_projectid = $ProjectId; msdyn_subject = $Name } }
    Save-Json $body ('{0}/payloads/000_CreateProject.json' -f $OutputFolder)
    if (-not (Test-Proceed "new plan '$Name' in $OrgUrl" 'Create plan (msdyn_CreateProjectV1)')) { Write-ImportLog 'Plan not created (WhatIf or declined). Nothing was changed.' 'WARN'; return $false }
    Add-Manifest @(ConvertTo-ManifestRow $Name 'project' $ProjectId $script:EntLogical.project)
    $r = Invoke-Dv -Method POST -Path 'msdyn_CreateProjectV1' -Body $body -MaxTry 1
    $rid = if ($r -and $r.PSObject.Properties['ProjectId']) { $r.ProjectId } else { $ProjectId }
    Write-ImportLog "Plan '$Name' created ($rid)." 'OK'
    return $true
}
function Invoke-Verify {
    $v = Invoke-Validation
    $zone = Get-PlanZone
    $m = @(Read-Manifest)
    $projRow = @($m | Where-Object kind -eq 'project') | Select-Object -First 1
    if (-not $projRow) { Exit-WithError "No plan in the manifest $(Get-ManifestFile). Use -OutputFolder of the Import run." 'TROUBLESHOOTING.md#manifest-errors' }
    $null = Connect-AndPrepare
    $ctx = Get-PlanContext $projRow.guid
    $zone = Use-PlanCalendar $projRow.guid $zone
    $tm = @{}; foreach ($r in ($m | Where-Object kind -eq 'task')) { $tm[$r.key] = $r.guid }
    $tasks = @(Get-ByProject 'task' $ctx.Id); $byGuid = @{}; foreach ($t in $tasks) { $byGuid[$t.msdyn_projecttaskid] = $t }
    $deps = @(Get-ByProject 'dependency' $ctx.Id); $asg = @(Get-ByProject 'assignment' $ctx.Id)
    $rep = [System.Collections.Generic.List[object]]::new()
    $add = { param($id, $check, $exp, $act, $sev = 'DIFF') $ok = ("$exp" -eq "$act"); $rep.Add([pscustomobject]@{ id = $id; check = $check; expected = "$exp"; actual = "$act"; result = $(if ($ok) { 'OK' } else { $sev }) }) }
    & $add 'PLAN' 'name' $projRow.key $ctx.Name
    & $add 'PLAN' 'tasks' $v.Stats.tasks $tasks.Count
    & $add 'PLAN' 'dependencies' $v.Stats.dependencies $deps.Count
    $expAsg = @($m | Where-Object kind -eq 'assignment').Count
    & $add 'PLAN' 'assignments (created by this tool)' $expAsg $asg.Count
    $bucketName = @{}; foreach ($b in $ctx.Buckets) { $bucketName[$b.msdyn_projectbucketid] = $b.msdyn_name }
    $f = $script:Fields
    foreach ($t in $v.Tasks) {
        $live = if ($tm.ContainsKey($t.Id)) { $byGuid[$tm[$t.Id]] } else { $null }
        if (-not $live) { & $add $t.Id 'exists' 'yes' 'MISSING'; continue }
        & $add $t.Id 'title' $t.Title $live.msdyn_subject
        if ($t.ParentId) { & $add $t.Id 'parent' $tm[$t.ParentId] $live._msdyn_parenttask_value }
        if ($t.EffectiveBucket) { & $add $t.Id 'bucket' $t.EffectiveBucket $bucketName[$live._msdyn_projectbucket_value] }
        $toLocal = { param($iso) ([TimeZoneInfo]::ConvertTimeFromUtc(([datetime]$iso).ToUniversalTime(), $zone)).ToString('yyyy-MM-dd') }
        if ($t.Start -and $f.schedStart -and $live.($f.schedStart)) { & $add $t.Id 'start' $t.Start.ToString('yyyy-MM-dd') (& $toLocal $live.($f.schedStart)) 'DATE' }
        if ($t.Finish -and $f.schedEnd -and $live.($f.schedEnd)) { & $add $t.Id 'finish' $t.Finish.ToString('yyyy-MM-dd') (& $toLocal $live.($f.schedEnd)) 'DATE' }
        if (-not $t.IsSummary) {
            if ($null -ne $t.EffortHours -and $f.effort) { & $add $t.Id 'effort h' ([double]$t.EffortHours) ([double]$live.($f.effort)) }
            if ($null -ne $t.DurationDays -and $f.duration) { & $add $t.Id 'duration d' ([double]$t.DurationDays) ([double]$live.($f.duration)) }
            if ($null -ne $t.PercentComplete -and $f.progress) { & $add $t.Id 'percent' ([Math]::Round([double]$t.PercentComplete)) ([Math]::Round([double]$live.($f.progress) * 100)) }
        }
        if ($t.Priority -and $f.priority -and $script:PriorityMap.ContainsKey($t.Priority)) { & $add $t.Id 'priority' $script:PriorityMap[$t.Priority] $live.($f.priority) }
        if ($t.Notes -and $f.description) { & $add $t.Id 'notes' ($t.Notes.Trim()) (([System.Net.WebUtility]::HtmlDecode([string]$live.($f.description)) -replace '\r\n', "`n").Trim()) }
    }
    $rep | Export-Csv -LiteralPath (Join-Path $OutputFolder 'verify_report.csv') -Encoding utf8
    $bad = @($rep | Where-Object result -eq 'DIFF'); $dates = @($rep | Where-Object result -eq 'DATE')
    foreach ($b in ($bad | Select-Object -First 15)) { Write-ImportLog "DIFF $($b.id) $($b.check): expected '$($b.expected)' actual '$($b.actual)'" 'WARN' }
    if ($dates.Count) { Write-ImportLog "$($dates.Count) date difference(s). Planner reschedules tasks to respect finish-to-start links and the plan calendar, so some are expected; see verify_report.csv." 'WARN' }
    Write-ImportLog "Verify: $($rep.Count) checks, $($bad.Count) differences, $($dates.Count) date differences. Report: $(Join-Path $OutputFolder 'verify_report.csv'). Nothing was changed." $(if ($bad.Count) { 'WARN' } else { 'OK' })
    if ($bad.Count) { $script:ExitCode = 3; exit 3 }
}
function Invoke-Undo {
    $m = @(Read-Manifest)
    $projRow = @($m | Where-Object kind -eq 'project') | Select-Object -First 1
    if (-not $projRow) { Exit-WithError "No plan in the manifest $(Get-ManifestFile). Use -OutputFolder of the Import run." 'TROUBLESHOOTING.md#manifest-errors' }
    $null = Connect-AndPrepare
    $ctx = Get-PlanContext $projRow.guid
    if (-not $ConfirmPlanName) { $ConfirmPlanName = Read-Value 'ConfirmPlanName' 'Type the plan name exactly to confirm' '.+' "must equal '$($ctx.Name)'" }
    if ($ConfirmPlanName -cne $ctx.Name) { Exit-WithError "-ConfirmPlanName '$ConfirmPlanName' does not equal the plan name '$($ctx.Name)'. Nothing was deleted." 'TROUBLESHOOTING.md#undo' }
    # Delete only rows that still exist (a deleted or engine-dropped row would fail the whole batch).
    $live = @{}
    foreach ($k in 'dependency', 'tasktolabel', 'tasktogoal', 'assignment', 'task', 'bucket', 'goal', 'team') {
        $idCol = "$($script:EntLogical[$k])id"
        $live[$k] = @{}; foreach ($x in @(Get-ByProject $k $ctx.Id)) { $live[$k][[string]$x.$idCol] = $true }
    }
    $plan = [ordered]@{ dependency = 'dependency'; tasklabel = 'tasktolabel'; taskgoal = 'tasktogoal'; assignment = 'assignment'; task = 'task'; bucket = 'bucket'; goal = 'goal' }
    $total = 0; foreach ($k in $plan.Keys) { $total += @($m | Where-Object { $_.kind -eq $k -and $live[$plan[$k]].ContainsKey($_.guid) }).Count }
    Write-ImportLog "Undo will delete $total item(s) created in plan '$($ctx.Name)', remove team members added by this tool, and rename labels and the default bucket back."
    if (-not (Test-Proceed "plan '$($ctx.Name)': $total items from the manifest" 'DELETE (this cannot be undone by the script)')) { Write-ImportLog 'Not confirmed; nothing was changed.' 'WARN'; return }
    $script:ConfirmedAll = $true   # the single confirmation above covers the batches below
    foreach ($k in $plan.Keys) {
        $logical = $script:EntLogical[$plan[$k]]
        $rows = @($m | Where-Object { $_.kind -eq $k -and $live[$plan[$k]].ContainsKey($_.guid) })
        if ($k -eq 'task') { $rows = @($rows | Sort-Object { [int]("0$($_.level)") } -Descending) }
        if ($k -eq 'bucket' -and $rows.Count -and $rows.Count -ge $live.bucket.Count) { Write-ImportLog 'The last bucket cannot be deleted through the API; one is kept.' 'WARN'; $rows = @($rows | Select-Object -SkipLast 1) }
        foreach ($chunk in Split-Batch $rows $BatchSize) {
            $del = @($chunk | ForEach-Object { [ordered]@{ '@odata.type' = "Microsoft.Dynamics.CRM.$logical"; "$($logical)id" = $_.guid } })
            $null = Invoke-ScheduleBatch -ProjectId $ctx.Id -Description "Undo-$k-$($script:Batch + 1)" -Delete $del
        }
    }
    foreach ($t in @($m | Where-Object { $_.kind -eq 'team' -and $live.team.ContainsKey($_.guid) })) { $null = Invoke-Dv -Method DELETE -Path "$($script:Ent.team)($($t.guid))"; Write-ImportLog "Removed team member $($t.key)." }
    # Live test 2026-12-12: renaming a label back to a null name was ignored, so an empty string is sent instead.
    $ren = @($m | Where-Object kind -eq 'label' | ForEach-Object { [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projectlabel'; msdyn_projectlabelid = $_.guid; ($script:Fields.nameLabel) = $(if ($_.oldValue) { $_.oldValue } else { '' }) } })
    $ren += @($m | Where-Object { $_.kind -eq 'bucketrename' -and $live.bucket.ContainsKey($_.guid) } | ForEach-Object { [ordered]@{ '@odata.type' = 'Microsoft.Dynamics.CRM.msdyn_projectbucket'; msdyn_projectbucketid = $_.guid; msdyn_name = $_.oldValue } })
    if ($ren.Count) { $null = Invoke-ScheduleBatch -ProjectId $ctx.Id -Description "Undo-renames-$($script:Batch + 1)" -Update $ren }
    $left = @(Get-ByProject 'task' $ctx.Id).Count
    Write-ImportLog "Undo finished. Tasks left in the plan: $left." 'OK'
    Write-Host ''
    Write-Host "The plan '$($ctx.Name)' itself still exists: the Project schedule API cannot delete a plan. To delete it (permanent):" -ForegroundColor Cyan
    Write-Host '  1. Open Planner > My plans and open the plan.'
    Write-Host '  2. Select the down arrow next to the plan name > Plan details.'
    Write-Host '  3. In the details pane select More options > Delete plan, and confirm.'
    Write-Host '  Source: https://support.microsoft.com/en-us/planner/delete-a-task-or-plan'
    Write-Host "  Then run -Mode CheckSetup -PlanName '$($ctx.Name)' to confirm no plan with that name is left."
}

# =====================================================================================================================
# Main
# =====================================================================================================================
function Show-Banner {
    $banner = @'
Import-PlannerPremiumFromExcel - load an Excel task list into a NEW Planner premium plan, as you.
New to PowerShell? Read docs/STEP-BY-STEP.md first. It starts from zero and explains every command.

Quick start (run the steps in this order; steps 1 and 2 never touch your tenant)
  1) Check the file (offline):   ./Import-PlannerPremiumFromExcel.ps1 -ExcelPath ./plan.xlsx
  2) Preview (offline):          ./Import-PlannerPremiumFromExcel.ps1 -Mode Import -ExcelPath ./plan.xlsx -PlanName 'My plan' -DryRun
  3) Sign in once (no app registration):   Connect-AzAccount
     Check your setup (read-only):  ./Import-PlannerPremiumFromExcel.ps1 -Mode CheckSetup -AuthMode AzPowerShell -OrgUrl https://<org>.crm.dynamics.com -ExcelPath ./plan.xlsx
  4) Import (WRITES a new plan): ./Import-PlannerPremiumFromExcel.ps1 -Mode Import -AuthMode AzPowerShell -OrgUrl https://<org>.crm.dynamics.com -ExcelPath ./plan.xlsx -PlanName 'My plan' -OutputFolder ./run1
  5) Verify (read-only) / Undo:  same command with -Mode Verify, or -Mode Undo -ConfirmPlanName 'My plan'  (same -OutputFolder)

Using your own app registration instead (not live-tested)? Add -AuthMode App -TenantId <tenant> -ClientId <app-id>. See docs/SETUP.md.
Where do I find the -OrgUrl?  docs/SETUP.md#step-6-find-the-environment-url
Something went wrong?        docs/TROUBLESHOOTING.md has every message this script can show.
Full help: ./Import-PlannerPremiumFromExcel.ps1 -Help
'@
    Write-Host $banner
}

# ---------------------------------------------------------------------------------------------------------------------
# Entry point. When the file is dot-sourced (Pester tests), only the functions above are loaded.
# ---------------------------------------------------------------------------------------------------------------------
$script:Cmdlet = $PSCmdlet
$script:Bound = $PSBoundParameters
$script:ConfirmedAll = $false
$script:WhatIfOn = [bool]$WhatIfPreference
$WhatIfPreference = $false   # local files (logs, payloads, manifest) are always written; only tenant writes are skipped
if ($MyInvocation.InvocationName -eq '.') { return }
if ($Help) { Get-Help $PSCommandPath -Full; return }
if ($PSBoundParameters.Count -eq 0) { Show-Banner; return }
try {
    if (-not $Mode) {
        if ($ExcelPath -and -not $PlanName) { $Mode = 'Validate' }   # a file and no plan name: just check the file
        else { $Mode = Read-Value 'Mode' 'Mode' '^(?i)(Validate|CheckSetup|Import|Verify|Undo)$' 'One of: Validate (offline), CheckSetup (reads), Import (writes), Verify (reads), Undo (writes)' }
    }
    if ($DryRun -and $Mode -notin 'Import', 'Validate') { Exit-WithError "-DryRun applies to -Mode Import only (Validate is always offline). $Mode needs the live plan." 'TROUBLESHOOTING.md#parameter-errors' 2 }
    if (-not $OutputFolder) { $OutputFolder = Join-Path (Get-Location) ('planner_import_' + (Get-Date -Format 'yyyyMMdd_HHmmss')) }
    New-Item -ItemType Directory -Force -Path $OutputFolder, (Join-Path $OutputFolder 'logs') | Out-Null
    $script:LogFile = Join-Path $OutputFolder ("logs/{0}_{1}.log" -f $Mode, (Get-Date -Format 'yyyyMMdd_HHmmss'))
    if ($Mode -in 'Validate', 'Import', 'Verify' -and -not $ExcelPath) {
        $ExcelPath = Read-Value 'ExcelPath' 'Path to the Excel file' '\.(xlsx|xlsm|csv)$' 'The filled template, for example ./templates/PlannerImportTemplate.xlsx (.xlsx, or a CSV UTF-8 export of the Tasks sheet)'
    }
    if ($Mode -eq 'Import' -and -not $PlanName -and -not (Test-Path -LiteralPath (Get-ManifestFile))) {
        $PlanName = Read-Value 'PlanName' 'Name of the new plan' '^.{1,200}$' 'Any name that no existing plan uses, for example "Website relaunch 2027"'
    }
    $needTenant = $Mode -in 'CheckSetup', 'Import', 'Verify', 'Undo' -and -not ($Mode -eq 'Import' -and $DryRun)
    if ($needTenant) {
        $orgRegex = '^https://[a-z0-9-]+(\.api)?\.crm\d*\.dynamics\.com/?$'
        if (-not $OrgUrl) { $OrgUrl = Read-Value 'OrgUrl' 'Dataverse environment URL' $orgRegex 'Like https://contoso.crm.dynamics.com. Power Apps (make.powerapps.com) > select the environment (top right) > Settings (gear) > Developer resources > Web API endpoint; use the part before /api/data and remove .api from the host name.' }
        if ($OrgUrl -notmatch $orgRegex) { Exit-WithError "-OrgUrl '$OrgUrl' does not look like https://<name>.crm.dynamics.com (regional hosts crm2, crm4 ... are fine). Find it in Power Apps (make.powerapps.com) > select the environment (top right) > Settings (gear) > Developer resources > Web API endpoint; use the part before /api/data and remove .api from the host name." 'SETUP.md#step-6-find-the-environment-url' 2 }
        $OrgUrl = $OrgUrl.TrimEnd('/')
        if ($AuthMode -eq 'App') {
            if (-not $TenantId) { $TenantId = Read-Value 'TenantId' 'Tenant ID or domain' '^([0-9a-fA-F-]{36}|[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+)$' 'A GUID or a domain such as contoso.onmicrosoft.com. Microsoft Entra admin center > Overview > Tenant ID.' }
            if (-not (Test-IsGuid $TenantId) -and $TenantId -notmatch '^[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+$') { Exit-WithError "-TenantId '$TenantId' is neither a GUID nor a domain name." 'TROUBLESHOOTING.md#parameter-errors' 2 }
            if (-not $ClientId) {
                if (-not $NonInteractive) {
                    Write-Host ''
                    Write-Host 'This script signs in with an app registration in YOUR tenant (public client, no secret).' -ForegroundColor Cyan
                    Write-Host "  - If your admin created it, enter its Application (client) ID below (Entra admin center > App registrations > the app > Overview)."
                    Write-Host "  - If not, stop here (Ctrl+C) and follow $($script:DocsUrl)/SETUP.md (about 10 minutes, an admin grants consent once),"
                    Write-Host '    or run again with -AuthMode AzPowerShell to use Microsoft''s Azure PowerShell sign-in instead.'
                }
                $ClientId = Read-Value 'ClientId' 'Application (client) ID' '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$' 'A GUID. Missing app? See docs/SETUP.md, or use -AuthMode AzPowerShell.'
            }
            if (-not (Test-IsGuid $ClientId)) { Exit-WithError "-ClientId '$ClientId' is not a GUID. It is the Application (client) ID on the app's Overview page." 'SETUP.md#step-1-register-the-app' 2 }
        }
    }
    Write-ImportLog "$($script:ToolName) $($script:ToolVersion) Mode=$Mode DryRun=$([bool]$DryRun) WhatIf=$($script:WhatIfOn) Auth=$AuthMode/$SignIn Output=$OutputFolder"
    switch ($Mode) {
        'Validate' { $null = Invoke-Validation; Write-ImportLog 'Validation only: nothing was sent. Next: add -Mode Import -PlanName <name> -DryRun to preview the payloads.' }
        'CheckSetup' { Invoke-CheckSetup }
        'Import' { Invoke-Import }
        'Verify' { Invoke-Verify }
        'Undo' { Invoke-Undo }
    }
}
catch {
    Write-ImportLog $_.Exception.Message 'ERROR'
    if ($VerbosePreference -eq 'Continue') { Write-ImportLog $_.ScriptStackTrace 'ERROR' }
    exit $script:ExitCode
}
