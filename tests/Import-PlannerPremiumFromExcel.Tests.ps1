#Requires -Version 7.4
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.5.0' }
# Offline tests for Import-PlannerPremiumFromExcel.ps1. No sign-in, no network: the script is dot-sourced,
# which loads its functions without running the entry point.
# Run:  Invoke-Pester ./tests -Output Detailed

BeforeAll {
    $script:ScriptPath = Join-Path $PSScriptRoot '..' 'Import-PlannerPremiumFromExcel.ps1'
    . $script:ScriptPath

    function ConvertTo-TestSheet {
        # Builds the object Read-TaskSheet returns, from an array of hashtables (one per row).
        param([hashtable[]]$Rows, [string[]]$Columns, $Buckets = $null)
        if (-not $Columns) { $Columns = @('TaskId', 'ParentId', 'Title', 'Bucket', 'Labels', 'Goal', 'Priority', 'StartDate', 'FinishDate', 'DurationDays', 'EffortHours', 'Predecessors', 'AssigneeUPN', 'PercentComplete', 'Notes') }
        $headers = for ($i = 0; $i -lt $Columns.Count; $i++) { @{ Name = $Columns[$i]; Index = $i + 1; Letter = Get-ColumnLetter ($i + 1) } }
        $r = 2
        $rowObjs = foreach ($row in $Rows) {
            $vals = @{}; foreach ($c in $Columns) { $vals[$c] = $row[$c] }
            @{ Row = $r; Values = $vals }; $r++
        }
        return [pscustomobject]@{ Source = 'test'; Sheet = 'Tasks'; Headers = @($headers); Rows = @($rowObjs); Buckets = $Buckets }
    }
    function Get-Result([hashtable[]]$Rows, $Buckets = $null) { return Test-TaskData -Sheet (ConvertTo-TestSheet -Rows $Rows -Buckets $Buckets) }

    $script:Ok = @(
        @{ TaskId = '1'; Title = 'Phase'; Bucket = 'Plan' }
        @{ TaskId = '1.1'; ParentId = '1'; Title = 'A'; StartDate = '2027-01-11'; FinishDate = '2027-01-12'; Goal = 'G1'; AssigneeUPN = 'a@contoso.com' }
        @{ TaskId = '1.2'; ParentId = '1'; Title = 'B'; StartDate = '2027-01-13'; FinishDate = '2027-01-14'; Predecessors = '1.1'; Labels = 'Risk;Design' }
    )
}

Describe 'Header checks' {
    It 'accepts the template columns' {
        $v = Get-Result $script:Ok
        $v.Errors | Should -BeNullOrEmpty
        $v.Stats.tasks | Should -Be 3
    }
    It 'reports a missing required column with its name' {
        $sheet = ConvertTo-TestSheet -Rows @(@{ TaskId = '1' }) -Columns @('TaskId', 'Bucket')
        $v = Test-TaskData -Sheet $sheet
        ($v.Errors -join ' | ') | Should -Match "required column 'Title' is missing"
    }
    It 'reports a duplicate column with its cell' {
        $sheet = ConvertTo-TestSheet -Rows @(@{ TaskId = '1'; Title = 'x' }) -Columns @('TaskId', 'Title', 'Title')
        (Test-TaskData -Sheet $sheet).Errors[0] | Should -Match "Tasks!C1: column 'Title' appears twice"
    }
    It 'warns about an unknown column and suggests the closest one' {
        $sheet = ConvertTo-TestSheet -Rows @(@{ TaskId = '1'; Title = 'x' }) -Columns @('TaskId', 'Title', 'Predecesors')
        $v = Test-TaskData -Sheet $sheet
        $v.Errors | Should -BeNullOrEmpty
        ($v.Warnings -join ' | ') | Should -Match "Did you mean 'Predecessors'"
    }
    It 'accepts header names with spaces or underscores' {
        $sheet = ConvertTo-TestSheet -Rows @(@{ 'Task Id' = '1'; 'Ti_tle' = 'x' }) -Columns @('Task Id', 'Ti_tle')
        (Test-TaskData -Sheet $sheet).Errors | Should -BeNullOrEmpty
    }
}

Describe 'Cell checks' {
    It 'rejects a text that is not a date, naming the cell' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; StartDate = '31/01/2027' })
        $v.Errors[0] | Should -Match '^Tasks!H2 \(StartDate\): .*is not a date'
    }
    It 'rejects a date outside 2000-2149' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; StartDate = '1999-12-31' })
        $v.Errors[0] | Should -Match 'outside the supported range'
    }
    It 'accepts an Excel serial date' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; StartDate = [double]46398 })
        $v.Errors | Should -BeNullOrEmpty
        $v.Tasks[0].Start | Should -Be ([datetime]::FromOADate(46398).Date)
    }
    It 'rejects FinishDate before StartDate' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; StartDate = '2027-01-10'; FinishDate = '2027-01-09' })
        $v.Errors[0] | Should -Match 'is before StartDate'
    }
    It 'rejects PercentComplete above 100' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; PercentComplete = '150' })
        $v.Errors[0] | Should -Match 'Tasks!N2 \(PercentComplete\): 150 is out of range \(0 to 100\)'
    }
    It 'warns when PercentComplete looks like a fraction' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; PercentComplete = [double]0.5 })
        ($v.Warnings -join ' | ') | Should -Match 'looks like a fraction'
    }
    It 'rejects an assignee that is not a UPN' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; AssigneeUPN = 'Adele Vance' })
        $v.Errors[0] | Should -Match "'adele vance' is not a sign-in name"
    }
    It 'rejects an unknown priority' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; Priority = 'High' })
        $v.Errors[0] | Should -Match 'Use Urgent, Important, Medium or Low'
    }
    It 'normalises priority case' {
        (Get-Result @(@{ TaskId = '1'; Title = 'x'; Priority = 'urgent' })).Tasks[0].Priority | Should -Be 'Urgent'
    }
    It 'rejects a duplicate TaskId with both rows' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x' }, @{ TaskId = '1'; Title = 'y' })
        $v.Errors[0] | Should -Match 'used twice \(rows 2 and 3\)'
    }
    It 'rejects more than one goal on a task' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; Goal = 'G1;G2' })
        $v.Errors[0] | Should -Match 'only one goal'
    }
}

Describe 'Hierarchy checks' {
    It 'rejects an unknown parent' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; ParentId = '9' })
        $v.Errors[0] | Should -Match "parent '9' of task '1' does not exist"
    }
    It 'rejects a parent loop' {
        $v = Get-Result @(@{ TaskId = 'A'; Title = 'x'; ParentId = 'B' }, @{ TaskId = 'B'; Title = 'y'; ParentId = 'A' })
        ($v.Errors -join ' | ') | Should -Match 'ParentId forms a loop'
    }
    It 'rejects more than 10 levels' {
        $rows = @(@{ TaskId = 'L1'; Title = 't' }) + @(2..11 | ForEach-Object { @{ TaskId = "L$_"; ParentId = "L$($_ - 1)"; Title = 't' } })
        ((Get-Result $rows).Errors -join ' | ') | Should -Match "'L11' is at hierarchy level 11"
    }
    It 'accepts exactly 10 levels' {
        $rows = @(@{ TaskId = 'L1'; Title = 't' }) + @(2..10 | ForEach-Object { @{ TaskId = "L$_"; ParentId = "L$($_ - 1)"; Title = 't' } })
        (Get-Result $rows).Errors | Should -BeNullOrEmpty
    }
    It 'rejects more than 3000 tasks' {
        $rows = @(1..3001 | ForEach-Object { @{ TaskId = "$_"; Title = 't' } })
        (Get-Result $rows).Errors[0] | Should -Match 'at most 3000 tasks'
    }
    It 'rejects a goal on a summary task' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; Goal = 'G' }, @{ TaskId = '1.1'; ParentId = '1'; Title = 'y' })
        $v.Errors[0] | Should -Match 'summary task .*refuses goal links'
    }
    It 'ignores effort and assignees on a summary task with a warning' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; EffortHours = '5'; AssigneeUPN = 'a@contoso.com' }, @{ TaskId = '1.1'; ParentId = '1'; Title = 'y' })
        $v.Errors | Should -BeNullOrEmpty
        ($v.Warnings -join ' | ') | Should -Match 'EffortHours, AssigneeUPN ignored'
        $v.Stats.assignments | Should -Be 0
    }
    It 'inherits the parent bucket' {
        (Get-Result $script:Ok).ById['1.2'].EffectiveBucket | Should -Be 'Plan'
    }
}

Describe 'Bucket checks' {
    It 'rejects a bucket that is not on the Buckets sheet' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; Bucket = 'Bild' }) -Buckets @('Plan', 'Build')
        $v.Errors[0] | Should -Match "bucket 'Bild' is not listed on the Buckets sheet"
    }
    It 'keeps the Buckets sheet order' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x'; Bucket = 'Build' }) -Buckets @('Plan', 'Build')
        $v.Buckets | Should -Be @('Plan', 'Build')
    }
}

Describe 'Dependency checks' {
    It 'rejects an unknown predecessor' {
        (Get-Result @(@{ TaskId = '1'; Title = 'x'; Predecessors = '7' })).Errors[0] | Should -Match "predecessor '7' of task '1' does not exist"
    }
    It 'rejects a self link' {
        (Get-Result @(@{ TaskId = '1'; Title = 'x'; Predecessors = '1' })).Errors[0] | Should -Match 'cannot depend on itself'
    }
    It 'rejects a circular dependency and shows the path' {
        $v = Get-Result @(
            @{ TaskId = 'A'; Title = 'a'; Predecessors = 'C' }
            @{ TaskId = 'B'; Title = 'b'; Predecessors = 'A' }
            @{ TaskId = 'C'; Title = 'c'; Predecessors = 'B' })
        ($v.Errors -join ' | ') | Should -Match 'circular dependency: [ABC] -> .* -> [ABC]'
    }
    It 'skips links that involve a summary task with a warning' {
        $v = Get-Result @(@{ TaskId = '1'; Title = 'x' }, @{ TaskId = '1.1'; ParentId = '1'; Title = 'y' }, @{ TaskId = '2'; Title = 'z'; Predecessors = '1' })
        $v.Errors | Should -BeNullOrEmpty
        $v.Stats.dependencies | Should -Be 0
        ($v.Warnings -join ' | ') | Should -Match 'involves a summary task'
    }
    It 'creates one link for a duplicated predecessor' {
        (Get-Result @(@{ TaskId = '1'; Title = 'x' }, @{ TaskId = '2'; Title = 'y'; Predecessors = '1;1' })).Stats.dependencies | Should -Be 1
    }
    It 'rejects more than 20 links on one task' {
        $rows = @(@{ TaskId = 'hub'; Title = 'h' }) + @(1..21 | ForEach-Object { @{ TaskId = "s$_"; Title = 's'; Predecessors = 'hub' } })
        ((Get-Result $rows).Errors -join ' | ') | Should -Match "'hub' has 21 links"
    }
}

Describe 'Find-Cycle' {
    It 'returns nothing for a graph without cycles' {
        Find-Cycle @{ a = @('b'); b = @('c'); c = @() } | Should -BeNullOrEmpty
    }
    It 'returns the cycle with the first node repeated' {
        $c = Find-Cycle @{ a = @('b'); b = @('a') }
        $c[0] | Should -Be $c[-1]
        $c.Count | Should -Be 3
    }
    It 'handles a 5000-node chain without stack overflow' {
        $g = @{}; for ($i = 0; $i -lt 5000; $i++) { $g["n$i"] = @("n$($i + 1)") }; $g['n5000'] = @()
        Find-Cycle $g | Should -BeNullOrEmpty
    }
}

Describe 'Conversions' {
    It 'converts a winter date with the standard offset' {
        $z = [TimeZoneInfo]::FindSystemTimeZoneById('America/New_York')
        ConvertTo-UtcIso -Date ([datetime]'2027-01-11') -LocalTime '08:00' -Zone $z | Should -Be '2027-01-11T13:00:00Z'
    }
    It 'converts a summer date with the daylight-saving offset' {
        $z = [TimeZoneInfo]::FindSystemTimeZoneById('America/New_York')
        ConvertTo-UtcIso -Date ([datetime]'2027-07-12') -LocalTime '08:00' -Zone $z | Should -Be '2027-07-12T12:00:00Z'
    }
    It 'converts a zone without daylight saving' {
        $z = [TimeZoneInfo]::FindSystemTimeZoneById('America/Bogota')
        ConvertTo-UtcIso -Date ([datetime]'2027-07-12') -LocalTime '17:00' -Zone $z | Should -Be '2027-07-12T22:00:00Z'
    }
    It 'encodes < in notes' {
        ConvertTo-PlannerNote 'a <b> c' | Should -Match '&lt;b>'
        ConvertTo-PlannerNote 'a <b> c' | Should -Not -Match '<'
    }
    It 'names columns like Excel' {
        Get-ColumnLetter 1 | Should -Be 'A'
        Get-ColumnLetter 27 | Should -Be 'AA'
    }
}

Describe 'Error hints' {
    It 'maps AADSTS700016 to the app registration step' {
        Get-AadHint 'AADSTS700016: Application with identifier x was not found' | Should -Match 'SETUP.md step 1'
    }
    It 'maps AADSTS65001 to admin consent' {
        Get-AadHint 'AADSTS65001: The user or administrator has not consented' | Should -Match 'step 5'
    }
    It 'returns nothing for an unknown code' {
        Get-AadHint 'AADSTS99999999: something' | Should -BeNullOrEmpty
    }
    It 'explains Dataverse 403 with the Project roles' {
        Get-DataverseHint 403 '' 'WhoAmI' | Should -Match 'Project User and Project Common'
    }
    It 'explains a licence error' {
        Get-DataverseHint 400 'User does not have a valid license' 'msdyn_ExecuteOperationSetV3' | Should -Match 'Planner Plan 1'
    }
}

Describe 'Command line (offline)' {
    BeforeAll { $script:Pwsh = (Get-Process -Id $PID).Path }
    It 'fails clearly, before any network call, when -NonInteractive misses -OrgUrl' {
        $out = & $script:Pwsh -NoProfile -NonInteractive -File $script:ScriptPath -Mode CheckSetup -NonInteractive -OutputFolder (Join-Path $TestDrive 'ni') 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 2
        $out | Should -Match '-OrgUrl is required with -NonInteractive'
    }
    It 'rejects -DryRun outside Import' {
        $out = & $script:Pwsh -NoProfile -NonInteractive -File $script:ScriptPath -Mode Verify -DryRun -NonInteractive -OutputFolder (Join-Path $TestDrive 'dv') 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 2
        $out | Should -Match 'DryRun applies to -Mode Import only'
    }
    It 'has comment-based help for every public parameter' {
        $h = Get-Help $script:ScriptPath -Full
        $h.Synopsis | Should -Match 'Planner premium'
        foreach ($p in 'Mode', 'ExcelPath', 'PlanName', 'OrgUrl', 'TenantId', 'ClientId', 'AuthMode', 'DryRun', 'NonInteractive') {
            (Get-Help $script:ScriptPath -Parameter $p).description | Should -Not -BeNullOrEmpty
        }
    }
    It 'shows the quick-start banner with no parameters' {
        $out = & $script:Pwsh -NoProfile -NonInteractive -File $script:ScriptPath 2>&1 | Out-String
        $out | Should -Match 'Quick start'
    }
    It 'exits 1 on a file with errors and writes validation.json' {
        $csv = Join-Path $TestDrive 'bad.csv'
        Set-Content -LiteralPath $csv -Value 'TaskId,Title,Predecessors', '1,A,2', '2,B,1' -Encoding utf8
        $o = Join-Path $TestDrive 'bad'
        & $script:Pwsh -NoProfile -NonInteractive -File $script:ScriptPath -Mode Validate -ExcelPath $csv -NonInteractive -OutputFolder $o *> $null
        $LASTEXITCODE | Should -Be 1
        (Get-Content (Join-Path $o 'validation.json') -Raw) | Should -Match 'circular dependency'
    }
}

Describe 'Plan link' {
    It 'builds the premium plan link from the plan id, the organization id and the tenant id' {
        $script:OrgId = '11111111-2222-3333-4444-555555555555'
        $script:TenantGuid = '66666666-7777-8888-9999-000000000000'
        Get-PlanLink 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' | Should -Be 'https://planner.cloud.microsoft/webui/premiumplan/aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee/org/11111111-2222-3333-4444-555555555555?tid=66666666-7777-8888-9999-000000000000'
    }
    It 'returns nothing when the organization id is unknown' {
        $script:OrgId = $null
        Get-PlanLink 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' | Should -BeNullOrEmpty
    }
}

Describe 'Reading files' {
    It 'reads the sample CSV with the same counts as the sample workbook' -Skip:(-not (Get-Module -ListAvailable ImportExcel)) {
        $root = Join-Path $PSScriptRoot '..' 'examples'
        $x = Test-TaskData -Sheet (Read-TaskSheet -Path (Join-Path $root 'SampleProject.xlsx'))
        $c = Test-TaskData -Sheet (Read-TaskSheet -Path (Join-Path $root 'SampleProject.csv'))
        $x.Errors | Should -BeNullOrEmpty
        $c.Errors | Should -BeNullOrEmpty
        $c.Stats.tasks | Should -Be $x.Stats.tasks
        $c.Stats.dependencies | Should -Be $x.Stats.dependencies
        $c.Stats.assignments | Should -Be $x.Stats.assignments
    }
    It 'reports a missing file clearly' {
        { Read-TaskSheet -Path (Join-Path $TestDrive 'nope.xlsx') } | Should -Throw '*Excel file not found*'
    }
    It 'rejects a non-Excel extension' {
        $p = Join-Path $TestDrive 'plan.txt'; Set-Content $p 'x'
        { Read-TaskSheet -Path $p } | Should -Throw '*is not an .xlsx file*'
    }
}

Describe 'Dry run (end to end, offline)' {
    BeforeAll {
        $script:Out = Join-Path $TestDrive 'dry'
        $sample = Join-Path $PSScriptRoot '..' 'examples' 'SampleProject.csv'
        $pwsh = (Get-Process -Id $PID).Path
        & $pwsh -NoProfile -NonInteractive -File $script:ScriptPath -Mode Import -ExcelPath $sample -PlanName 'Dry run test' -DryRun -TimeZoneId 'America/New_York' -OutputFolder $script:Out -NonInteractive *> $null
        $script:Exit = $LASTEXITCODE
        $script:Summary = Get-Content (Join-Path $script:Out 'dryrun' 'summary.json') -Raw | ConvertFrom-Json
        $script:Files = @(Get-ChildItem (Join-Path $script:Out 'dryrun') -Filter '*.json' | Where-Object Name -ne 'summary.json' | Sort-Object Name | ForEach-Object Name)
    }
    It 'exits 0' { $script:Exit | Should -Be 0 }
    It 'plans the expected number of operations for the sample' {
        $o = $script:Summary.operations
        $o.task | Should -Be 12
        $o.assignment | Should -Be 8
        $o.dependency | Should -Be 9
        $o.taskgoal | Should -Be 6
        $o.tasklabel | Should -Be 6
        $o.bucketsCreated | Should -Be 2
        $o.bucketsRenamed | Should -Be 1
        $o.goals | Should -Be 2
        $o.teamMembers | Should -Be 2
    }
    It 'repairs dates (schedfix) before it creates dependencies, and does labels last' {
        $idx = @{}
        for ($i = 0; $i -lt $script:Files.Count; $i++) {
            foreach ($k in 'task', 'assignment', 'taskfix', 'schedfix', 'dependency', 'Labels_rename', 'tasklabel') {
                if ($script:Files[$i] -match "_$($k)(_|\.)" -and -not $idx.ContainsKey($k)) { $idx[$k] = $i }
            }
        }
        $idx['task'] | Should -BeLessThan $idx['assignment']
        $idx['assignment'] | Should -BeLessThan $idx['taskfix']
        $idx['schedfix'] | Should -BeLessThan $idx['dependency']
        $idx['dependency'] | Should -BeLessThan $idx['Labels_rename']
        $idx['Labels_rename'] | Should -BeLessThan $idx['tasklabel']
    }
    It 'never puts more than 100 operations in one operation set' {
        foreach ($f in $script:Files) {
            $j = Get-Content (Join-Path $script:Out 'dryrun' $f) -Raw | ConvertFrom-Json
            foreach ($p in $j.PSObject.Properties) { if ($p.Value -is [array]) { @($p.Value).Count | Should -BeLessOrEqual 100 } }
        }
    }
    It 'writes no manifest in a dry run' {
        Test-Path (Join-Path $script:Out 'manifest.csv') | Should -BeFalse
    }
}
