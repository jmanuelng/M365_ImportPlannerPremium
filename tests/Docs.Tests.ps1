#Requires -Version 7.4
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.5.0' }
# Offline tests for the documentation and the public tree: links and anchors resolve, every doc anchor used by the script
# exists, exit codes behave as documented, and nothing private slipped in. No sign-in, no network.
# Run:  Invoke-Pester ./tests -Output Detailed

BeforeAll {
    $script:Root = Resolve-Path (Join-Path $PSScriptRoot '..')
    $script:Script = Join-Path $script:Root 'Import-PlannerPremiumFromExcel.ps1'
    $script:Pwsh = (Get-Process -Id $PID).Path
    function Get-Slug([string]$Heading) {
        $t = $Heading -replace '`', '' -replace '\[([^\]]*)\]\([^)]*\)', '$1' -replace '\*', ''
        $t = ($t.Trim().ToLowerInvariant() -replace '[^\w\- ]', '') -replace ' ', '-'
        return $t
    }
    function Get-Anchor([string]$File) {
        $set = [System.Collections.Generic.HashSet[string]]::new()
        $seen = @{}
        foreach ($line in Get-Content -LiteralPath $File -Encoding utf8) {
            if ($line -match '^#{1,6}\s+(.*)$') {
                $s = Get-Slug $Matches[1]
                if ($seen.ContainsKey($s)) { $seen[$s]++; [void]$set.Add("$s-$($seen[$s])") } else { $seen[$s] = 0; [void]$set.Add($s) }
            }
        }
        return , $set
    }
    $script:MdFiles = @(Get-ChildItem -Path $script:Root -Filter *.md -File) + @(Get-ChildItem -Path (Join-Path $script:Root 'docs') -Filter *.md -File)
}

Describe 'Documentation links' {
    It 'every relative link and anchor in the Markdown files resolves' {
        $bad = [System.Collections.Generic.List[string]]::new()
        $anchors = @{}
        foreach ($f in $script:MdFiles) { $anchors[$f.FullName] = Get-Anchor $f.FullName }
        foreach ($f in $script:MdFiles) {
            $text = [regex]::Replace((Get-Content -LiteralPath $f.FullName -Raw -Encoding utf8), '(?s)```.*?```', '')
            foreach ($m in [regex]::Matches($text, '\]\(([^)\s]+)\)')) {
                $url = $m.Groups[1].Value
                if ($url -match '^(https?|mailto):') { continue }
                $path, $frag = $url -split '#', 2
                $target = if ($path) { [IO.Path]::GetFullPath((Join-Path $f.DirectoryName $path)) } else { $f.FullName }
                if (-not (Test-Path -LiteralPath $target)) { $bad.Add("$($f.Name): missing file $url"); continue }
                if ($frag -and $target -like '*.md') {
                    if (-not $anchors.ContainsKey($target)) { $anchors[$target] = Get-Anchor $target }
                    if (-not $anchors[$target].Contains($frag)) { $bad.Add("$($f.Name): missing anchor $url") }
                }
            }
        }
        $bad | Should -BeNullOrEmpty
    }
    It 'every documentation anchor the script prints in an error message exists' {
        $src = Get-Content -LiteralPath $script:Script -Raw -Encoding utf8
        $bad = [System.Collections.Generic.List[string]]::new()
        foreach ($m in [regex]::Matches($src, "'((?:TROUBLESHOOTING|SETUP)\.md)#([a-z0-9-]+)'")) {
            $file = Join-Path $script:Root 'docs' $m.Groups[1].Value
            if (-not (Get-Anchor $file).Contains($m.Groups[2].Value)) { $bad.Add($m.Value) }
        }
        $bad | Should -BeNullOrEmpty
    }
    It 'the script help and the docs name the same five modes and four exit codes' {
        $help = (Get-Help $script:Script -Full | Out-String)
        foreach ($w in 'Validate', 'CheckSetup', 'Import', 'Verify', 'Undo') { $help | Should -Match $w }
        $ts = Get-Content -LiteralPath (Join-Path $script:Root 'docs/TROUBLESHOOTING.md') -Raw -Encoding utf8
        foreach ($c in 0, 1, 2, 3) { $ts | Should -Match "\| $c \|" }
    }
}

Describe 'Exit codes' {
    It 'exits 2 when a required value is missing with -NonInteractive' {
        & $script:Pwsh -NoProfile -File $script:Script -Mode CheckSetup -NonInteractive -OutputFolder (Join-Path $TestDrive 'o1') *> $null
        $LASTEXITCODE | Should -Be 2
    }
    It 'exits 2 when the Excel file does not exist' {
        & $script:Pwsh -NoProfile -File $script:Script -ExcelPath (Join-Path $TestDrive 'nope.xlsx') -OutputFolder (Join-Path $TestDrive 'o2') *> $null
        $LASTEXITCODE | Should -Be 2
    }
    It 'exits 2 for a malformed -OrgUrl' {
        & $script:Pwsh -NoProfile -File $script:Script -Mode CheckSetup -AuthMode AzPowerShell -OrgUrl 'https://contoso.crm.dynamics.com/api/data/v9.2' -OutputFolder (Join-Path $TestDrive 'o3') *> $null
        $LASTEXITCODE | Should -Be 2
    }
    It 'exits 0 for the sample file (offline validate)' {
        & $script:Pwsh -NoProfile -File $script:Script -ExcelPath (Join-Path $script:Root 'examples/SampleProject.csv') -OutputFolder (Join-Path $TestDrive 'o4') *> $null
        $LASTEXITCODE | Should -Be 0
    }
}

Describe 'Privacy scrub of the public tree' {
    BeforeAll {
        $script:Files = Get-ChildItem -Path $script:Root -Recurse -File | Where-Object { $_.FullName -notmatch '[\\/]\.git[\\/]' -and $_.Extension -in '.md', '.ps1', '.psd1', '.csv', '.json', '.txt', '.yml', '.yaml', '' } | Where-Object { $_.Name -ne 'Docs.Tests.ps1' }
        $script:Text = foreach ($f in $script:Files) { [pscustomobject]@{ Name = $f.Name; Text = (Get-Content -LiteralPath $f.FullName -Raw -Encoding utf8) } }
    }
    It 'contains only placeholder e-mail addresses' {
        $ok = '(@contoso\.com|@contoso\.onmicrosoft\.com|@example\.(com|org)|@users\.noreply\.github\.com|@<|@odata\.)'
        $hits = foreach ($t in $script:Text) { foreach ($m in [regex]::Matches($t.Text, '[A-Za-z0-9._+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}')) { if ($m.Value -notmatch $ok) { "$($t.Name): $($m.Value)" } } }
        $hits | Should -BeNullOrEmpty
    }
    It 'contains only placeholder GUIDs' {
        # a placeholder GUID is made of groups of one repeated character (11111111-2222-...), or 00000000-0000-0000-0000-0... with a short tail
        $ok = '^(([0-9a-f])\2{7}-([0-9a-f])\3{3}-([0-9a-f])\4{3}-([0-9a-f])\5{3}-([0-9a-f])\6{11}|00000000-0000-0000-0000-0{9}[0-9a-f]{3}|11111111-2222-3333-4444-555555555555|66666666-7777-8888-9999-000000000000)$'
        $hits = foreach ($t in $script:Text) { foreach ($m in [regex]::Matches($t.Text, '\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b')) { if ($m.Value -notmatch $ok) { "$($t.Name): $($m.Value)" } } }
        $hits | Should -BeNullOrEmpty
    }
    It 'names only placeholder Dataverse hosts' {
        $hits = foreach ($t in $script:Text) { foreach ($m in [regex]::Matches($t.Text, 'https://([a-z0-9-]+)\.(api\.)?crm\d*\.dynamics\.com')) { if ($m.Groups[1].Value -notin 'contoso', 'globaldisco', 'yourorg', 'org', 'name') { "$($t.Name): $($m.Value)" } } }
        $hits | Should -BeNullOrEmpty
    }
}
