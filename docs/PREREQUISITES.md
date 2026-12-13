# Prerequisites: what you need on your computer, and what each thing is

**Applies to:** Windows 10/11, macOS, Linux · **Updated:** 2026-12-13 · **Time:** 15 to 30 minutes the first time

This page explains every tool you need **before** you run the script, in plain words. If you already work with PowerShell 7, skip to the [checklist](#checklist).

Microsoft sources used on this page: [Install PowerShell on Windows](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-windows), [on macOS](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-macos), [on Linux](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-linux), [about_Execution_Policies](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.core/about/about_execution_policies), [Unblock-File](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.utility/unblock-file), [Install-Module](https://learn.microsoft.com/en-us/powershell/module/powershellget/install-module), [Connect-AzAccount](https://learn.microsoft.com/en-us/powershell/module/az.accounts/connect-azaccount). Menu names and installer steps change from time to time; if something looks different, the Microsoft page is the authority.

## Checklist

Tick these off in order. Each has a section below.

- [ ] A computer running Windows 10/11, macOS or Linux (your work laptop is fine)
- [ ] [PowerShell 7.4 or later](#powershell-7-and-why-not-windows-powershell-51) installed, and you know how to [open it](#open-powershell-7)
- [ ] You can [type a command and read the result](#a-two-minute-powershell-primer)
- [ ] [Execution policy](#execution-policy-windows-only) lets you run a script (Windows only)
- [ ] The modules [ImportExcel and Az.Accounts](#install-the-modules) are installed
- [ ] The repository is [downloaded, unzipped and unblocked](#download-the-repository)
- [ ] You have the [licence and access](LICENSES-AND-ACCESS.md) (the other page)

## PowerShell 7, and why not "Windows PowerShell" 5.1

**What it is.** PowerShell is a command-line tool and scripting language from Microsoft. You type commands, it prints results. A **script** is a text file (here `Import-PlannerPremiumFromExcel.ps1`) with many commands in it.

**There are two different products with almost the same name:**

| | Windows PowerShell **5.1** | **PowerShell 7** |
| --- | --- | --- |
| Comes with Windows | Yes (blue window) | No. You install it. |
| Program name | `powershell.exe` | `pwsh.exe` (type `pwsh`) |
| Start-menu name | "Windows PowerShell" | "PowerShell 7 (x64)" |
| Window | Blue background | Black background (in Windows Terminal) |
| Works with this script | **No** | **Yes** (7.4 or later) |

Both can be installed at the same time. Installing PowerShell 7 does not remove or change the blue one.

**Check which one you have.** Open a window (see [Open PowerShell 7](#open-powershell-7)), type this and press Enter:

```powershell
$PSVersionTable.PSVersion
```

You should see something like:

```text
Major  Minor  Patch  PreReleaseLabel BuildLabel
-----  -----  -----  --------------- ----------
7      4      6
```

* **Major 7, Minor 4 or higher**: good.
* **Major 5**: you opened Windows PowerShell 5.1. Close it and open PowerShell 7 instead (below).
* **Major 7, Minor lower than 4** (for example 7.2): update PowerShell 7.

### Install PowerShell 7

**Windows 10/11.** Open the Start menu, type `cmd`, press Enter, and run:

```text
winget install --id Microsoft.PowerShell --source winget
```

`winget` is Microsoft's package installer, included with current Windows 10/11. If `winget` is not found, download the installer (the `.msi` for Windows x64) from the [PowerShell releases page](https://github.com/PowerShell/PowerShell/releases) and run it, or follow [Microsoft's page](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-windows). On a company computer you may need your IT department to install it for you; ask for "PowerShell 7.4 or later".

**macOS.** If you use Homebrew: `brew install --cask powershell`. Otherwise follow [Microsoft's macOS page](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-macos).

**Linux.** Follow [Microsoft's Linux page](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-linux) for your distribution.

### Open PowerShell 7

* **Windows:** Start menu > type **PowerShell 7** > press Enter. Check the title bar says "PowerShell 7" (or the prompt starts with `PS` and `$PSVersionTable.PSVersion` shows Major 7). If you use Windows Terminal, open the drop-down arrow next to the tab "+" and choose **PowerShell** (not "Windows PowerShell").
* **macOS / Linux:** open Terminal and type `pwsh`, then Enter.

> **Picture:** Windows search for "PowerShell 7 (x64)". The best match is **PowerShell 7 (x64)** (black icon); **Windows PowerShell** (blue icon) is the older 5.1 and is a different program.
>
> ![Windows search showing PowerShell 7 (x64) and Windows PowerShell](images/windows-search-powershell7.png)

Choose **Open**, or just press Enter. You do **not** need **Run as Administrator**: the script runs with your normal account and needs no administrator rights.

## A two-minute PowerShell primer

You only need five ideas.

1. **The prompt.** A line starting with `PS C:\Users\you>` (Windows) or `PS /home/you>` means PowerShell is waiting for a command. You type after the `>` and press **Enter**.
2. **Copy and paste.** In Windows Terminal, copy with Ctrl+C in the page, and paste into the window with a **right-click** or Ctrl+V. (Inside PowerShell, **Ctrl+C means "stop what is running"**, not copy. If you press it by accident while the script runs, nothing is lost: see [resume](STEP-BY-STEP.md#if-the-run-stops-halfway).)
3. **Where am I?** `Get-Location` prints the current folder. `Set-Location "C:\path\to\folder"` (or `cd`) moves to another folder. `Get-ChildItem` (or `ls` / `dir`) lists the files in it. Put a path in quotes if it contains spaces.
4. **Running a script in the current folder needs `./`.** You type `./Import-PlannerPremiumFromExcel.ps1`, not `Import-PlannerPremiumFromExcel.ps1`. The `./` means "in this folder". On Windows `.\` also works.
5. **Parameters** start with a dash: `-Mode Import -PlanName 'My plan'`. Text with spaces goes in quotes. **Use straight quotes (`'` `"`).** Word and some web pages turn them into curly quotes, which PowerShell does not understand.
   **Variables** start with `$`: after `$org = 'https://contoso.crm.dynamics.com'` you can type `$org` instead of the long address. Variables vanish when you close the window.

**Tab completion** saves typing and mistakes: type `./Imp` and press **Tab**; PowerShell completes the file name.

**Long commands.** Each command in this guide is **one line**, even if it looks long and wraps on your screen. Paste it whole and press Enter. Do not add a line break.

## Execution policy (Windows only)

**What it is.** A Windows setting that decides whether PowerShell may run script files. It is a safety belt against running something by accident, not a security boundary against a determined attacker. macOS and Linux have no execution policy; skip this section there.

**Check it.** In PowerShell 7:

```powershell
Get-ExecutionPolicy -List
```

Look at the row **CurrentUser**. Typical output:

```text
        Scope ExecutionPolicy
        ----- ---------------
MachinePolicy       Undefined
   UserPolicy       Undefined
      Process       Undefined
  CurrentUser       Undefined
 LocalMachine       Undefined
```

Microsoft documents that the default on Windows client computers is **Restricted** (no scripts at all) and on Windows Server **RemoteSigned** (local scripts run; downloaded scripts must be unblocked or signed). If everything says `Undefined` or `Restricted`, scripts will not run.

**Allow scripts for your own account only** (no administrator needed, affects nobody else):

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

Answer **Y** if asked. `RemoteSigned` means: scripts you wrote or copied locally run; scripts downloaded from the internet run only after you [unblock them](#unblock-the-downloaded-files) or if they are digitally signed. This script is not signed, so unblocking is a required step.

**If you get an error "...overridden by a policy defined at a more specific scope" or `MachinePolicy` / `UserPolicy` show a value:** your organisation manages this through Group Policy and you cannot change it yourself. Ask your IT department either to allow `RemoteSigned` for you or to run the script for you. Do not look for tricks to get around the policy on a managed computer.

## Install the modules

**What a module is.** A module is an add-on package of PowerShell commands, downloaded from the **PowerShell Gallery** (powershellgallery.com), Microsoft's public library of PowerShell add-ons. You install each module once.

| Module | What the script uses it for | Needed when |
| --- | --- | --- |
| **ImportExcel** | Reading your `.xlsx` file **without Excel installed**. | Always (unless you export the Tasks sheet to CSV instead) |
| **Az.Accounts** | The sign-in and the access token (`Connect-AzAccount` and `Get-AzAccessToken`). Only this one small part of the Azure tools, not the whole "Az" bundle. | With `-AuthMode AzPowerShell`, the default sign-in |

Install them (in PowerShell 7):

```powershell
Install-Module ImportExcel -Scope CurrentUser
Install-Module Az.Accounts -Scope CurrentUser
```

`-Scope CurrentUser` installs for your account only and needs no administrator rights.

**Questions PowerShell may ask the first time:**

```text
NuGet provider is required to continue
PowerShellGet requires NuGet provider version '2.8.5.201' or newer ...
Do you want PowerShellGet to install and import the NuGet provider now?
[Y] Yes  [N] No  [?] Help (default is "Y"):
```

Type **Y** and Enter.

```text
Untrusted repository
You are installing the modules from an untrusted repository. If you trust this repository, change its
InstallationPolicy value by running the Set-PSRepository cmdlet. Are you sure you want to install the modules from 'PSGallery'?
[Y] Yes  [A] Yes to All  [N] No  [L] No to All  [S] Suspend  [?] Help (default is "N"):
```

Type **Y** and Enter. (The PowerShell Gallery is flagged "untrusted" only because you have not told your computer to trust it. Modules are published by their authors; the ones here are widely used.)

**Check the versions.**

```powershell
Get-Module -ListAvailable ImportExcel, Az.Accounts | Select-Object Name, Version
```

You should see both names with a version number. The script was tested with **ImportExcel 7.8.10** and **Az.Accounts 5.5.5** on PowerShell 7.4.6. Newer versions are expected to work, but only these were tested.

**If nothing is listed for a name**, that module is not installed. See [Troubleshooting: file and module errors](TROUBLESHOOTING.md#file-errors).

**Updating later:** `Update-Module ImportExcel` (and `Update-Module Az.Accounts`).

## Download the repository

Choose **one**.

**A. ZIP file (easiest).**

1. Open https://github.com/jmanuelng/M365_ImportPlannerPremium in your browser.
2. Select the green **Code** button > **Download ZIP**.
3. Open your **Downloads** folder, right-click the ZIP file > **Extract All...** > choose a simple location such as `C:\Tools` (avoid very long paths) > **Extract**. You get a folder named `M365_ImportPlannerPremium-main`.

> **Picture:** the repository page on GitHub with the green **Code** menu open. Click the green **Code** button, then **Download ZIP**. Then unblock and extract the file, as described below.
>
> ![GitHub repository page with the Code menu open on Download ZIP](images/github-download-zip.png)

**B. Git** (if you already use it):

```powershell
git clone https://github.com/jmanuelng/M365_ImportPlannerPremium.git
```

### Unblock the downloaded files

Windows marks files that come from the internet (inside a ZIP too) with a "Mark of the Web". With `RemoteSigned` that mark makes PowerShell refuse to run the script. Remove the mark from every file in the folder. Change into the folder first, then run the second command:

```powershell
Set-Location 'C:\Tools\M365_ImportPlannerPremium-main'
Get-ChildItem -Recurse | Unblock-File
```

Replace the path with where **you** extracted the folder. Nothing is printed when it works. (A `git clone` does not need this.)

### Check the folder layout

```powershell
Get-ChildItem
```

You should see:

```text
    Directory: C:\Tools\M365_ImportPlannerPremium-main

Mode   Name
----   ----
d----  docs
d----  examples
d----  templates
d----  tests
-a---  .gitignore
-a---  CHANGELOG.md
-a---  Import-PlannerPremiumFromExcel.ps1
-a---  LICENSE
-a---  PSScriptAnalyzerSettings.psd1
-a---  README.md
```

(Your listing also shows dates and sizes.) If you do not see `Import-PlannerPremiumFromExcel.ps1`, you are in the wrong folder: it is probably one level deeper. Run `Get-ChildItem` again and `Set-Location` into the inner folder.

### Smoke test: does PowerShell run the script?

```powershell
./Import-PlannerPremiumFromExcel.ps1
```

With no parameters the script prints a quick-start banner and does nothing else. If you see the banner starting with "Import-PlannerPremiumFromExcel - load an Excel task list...", your PowerShell version, execution policy and unblock step are all fine.

## What the script never does

* It never asks for, stores or prints your password. Sign-in happens in Microsoft's own sign-in page.
* The script itself never writes your sign-in token to disk or to the log. (Azure PowerShell manages its own sign-in session; `Disconnect-AzAccount` removes it.)
* It never edits or deletes an existing plan. It only creates a new one, and `-Mode Undo` only removes what its own manifest lists.
* Offline modes (`Validate`, `-DryRun`) make no network call at all.
