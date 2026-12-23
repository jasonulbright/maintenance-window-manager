#Requires -Modules Pester
# Write actions: window create, update, remove, template apply, copy, bulk enable.
# Templates and CSV import. ConfigMgr cmdlets are stubs and mocks. Covers success,
# failure, partial failure, -WhatIf and hostile input.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Import-AppModule
    $script:Stubs = New-CmStub -Name New-CMMaintenanceWindow, Set-CMMaintenanceWindow, Remove-CMMaintenanceWindow, Get-CMMaintenanceWindow, Convert-CMSchedule, New-CMSchedule
    $global:TestLogs = [System.Collections.ArrayList]::new()
    Mock Write-Log { [void]$global:TestLogs.Add(@{ Message = $Message; Level = $Level }) } -ModuleName MaintWindowMgrCommon
    # Two windows on one collection can have the same name. Every write picks its window by ScheduleId.
    function New-FxWindow {
        param([string]$Id, [string]$Name = 'W', [bool]$Enabled = $true)
        [PSCustomObject]@{ Name = $Name; ServiceWindowID = $Id; ServiceWindowSchedules = 'abc'; ServiceWindowType = 4; IsEnabled = $Enabled; IsGMT = $false }
    }
}

AfterAll {
    Remove-CmStub -Name $script:Stubs
    Remove-Variable -Name Fx, TestLogs -Scope Global -ErrorAction SilentlyContinue
}

Describe 'New-ManagedMaintenanceWindow' {
    BeforeEach {
        $global:TestLogs.Clear()
        Mock New-CMMaintenanceWindow { [PSCustomObject]@{ Name = $Name } } -ModuleName MaintWindowMgrCommon
    }

    It 'creates the window and returns it' {
        $r = New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name 'Night' -Schedule 'sched' -ApplyTo SoftwareUpdatesOnly -IsEnabled $false -IsUtc $true
        $r.Name | Should -Be 'Night'
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter {
            $CollectionId -eq 'MCM00001' -and $Name -eq 'Night' -and $Schedule -eq 'sched' -and $ApplyTo -eq 'SoftwareUpdatesOnly' -and $IsEnabled -eq $false -and $IsUtc -eq $true
        }
    }

    It 'defaults to any deployment, enabled, local time' {
        $null = New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name 'N' -Schedule 's'
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -ParameterFilter { $ApplyTo -eq 'Any' -and $IsEnabled -eq $true -and $IsUtc -eq $false }
    }

    It 'returns null for the blank name "<Name>" and does not call the site' -ForEach @(@{ Name = ' ' }, @{ Name = "`t" }, @{ Name = '   ' }) {
        New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name $Name -Schedule 's' | Should -BeNullOrEmpty
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
        @($global:TestLogs | Where-Object Level -eq 'ERROR').Count | Should -Be 1
    }

    It 'returns null and logs the message when the site refuses' {
        Mock New-CMMaintenanceWindow { throw 'name already exists' } -ModuleName MaintWindowMgrCommon
        New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name 'N' -Schedule 's' | Should -BeNullOrEmpty
        @($global:TestLogs | Where-Object { $_.Level -eq 'ERROR' -and $_.Message -like '*name already exists*' }).Count | Should -Be 1
    }

    It 'passes the hostile name <Name> through unchanged' -ForEach @(
        @{ Name = "O'Brien ""Q"" <b>" }, @{ Name = ('n' * 400) }, @{ Name = ('' + [char]0x00DC + 'n' + [char]0x00EF + ' ' + [char]0x65E5 + [char]0x672C + [char]0x8A9E) }, @{ Name = '..\x' }
    ) {
        $global:Fx = $Name
        $null = New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name $Name -Schedule 's'
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -ParameterFilter { $Name -ceq $global:Fx }
    }

    It 'rejects an unknown ApplyTo value' {
        { New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name 'N' -Schedule 's' -ApplyTo Everything } | Should -Throw
    }

    It 'skips the create and sets Skipped when a window with the same name exists' {
        Mock Get-CMMaintenanceWindow { [PSCustomObject]@{ Name = 'night'; ServiceWindowID = 'X1' } } -ModuleName MaintWindowMgrCommon
        $skipped = $false
        New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name 'Night' -Schedule 's' -Skipped ([ref]$skipped) | Should -BeNullOrEmpty
        $skipped | Should -BeTrue
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
        @($global:TestLogs | Where-Object { $_.Level -eq 'WARN' -and $_.Message -like '*a window with this name exists*' }).Count | Should -Be 1
    }

    It 'creates nothing and does not set Skipped when the existing windows cannot be read' {
        Mock Get-CMMaintenanceWindow { throw 'provider down' } -ModuleName MaintWindowMgrCommon
        $skipped = $false
        New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name 'Night' -Schedule 's' -Skipped ([ref]$skipped) | Should -BeNullOrEmpty
        $skipped | Should -BeFalse
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'creates nothing under -WhatIf' {
        New-ManagedMaintenanceWindow -CollectionId 'MCM00001' -Name 'N' -Schedule 's' -WhatIf | Should -BeNullOrEmpty
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}

Describe 'Resolve-MwmWindow' {
    BeforeEach {
        $global:Fx = @((New-FxWindow -Id 'ID-1' -Name 'Night'), (New-FxWindow -Id 'ID-2' -Name 'Night'), (New-FxWindow -Id 'ID-3' -Name 'Day'))
        Mock Get-CMMaintenanceWindow { $global:Fx } -ModuleName MaintWindowMgrCommon
    }

    It 'selects the window with the ScheduleId when two windows have the same name' {
        $r = Resolve-MwmWindow -CollectionId 'MCM00001' -ScheduleId 'ID-2'
        $r.Window.ServiceWindowID | Should -Be 'ID-2'
        $r.SameNameCount | Should -Be 2
        Should -Invoke Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $CollectionId -eq 'MCM00001' -and -not $MaintenanceWindowName }
    }

    It 'refuses when no window has the ScheduleId' {
        $r = Resolve-MwmWindow -CollectionId 'MCM00001' -ScheduleId 'ID-9'
        $r.Window | Should -BeNullOrEmpty
        $r.Error | Should -BeLike '*No maintenance window with ScheduleId ID-9*'
    }

    It 'refuses when two windows have the same ScheduleId' {
        $global:Fx = @((New-FxWindow -Id 'ID-1' -Name 'A'), (New-FxWindow -Id 'ID-1' -Name 'B'))
        $r = Resolve-MwmWindow -CollectionId 'MCM00001' -ScheduleId 'ID-1'
        $r.Window | Should -BeNullOrEmpty
        $r.Error | Should -BeLike '*2 maintenance windows have ScheduleId ID-1*'
    }

    It 'refuses an empty ScheduleId without a read' {
        $r = Resolve-MwmWindow -CollectionId 'MCM00001' -ScheduleId ''
        $r.Window | Should -BeNullOrEmpty
        Should -Invoke Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}

Describe 'Set-ManagedMaintenanceWindow' {
    BeforeEach {
        $global:Fx = @((New-FxWindow -Id 'ID-1' -Name 'Night'), (New-FxWindow -Id 'ID-2' -Name 'Night'))
        Mock Get-CMMaintenanceWindow { $global:Fx } -ModuleName MaintWindowMgrCommon
        Mock Set-CMMaintenanceWindow { } -ModuleName MaintWindowMgrCommon
    }

    It 'sends only the properties that are given' {
        Set-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-1' | Should -BeTrue
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -ParameterFilter { $null -eq $Schedule -and $null -eq $ApplyTo -and $null -eq $IsEnabled -and $null -eq $IsUtc }
    }

    It 'sends a schedule, an apply-to value and both flags' {
        Set-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-1' -Schedule 's' -ApplyTo TaskSequencesOnly -IsEnabled $false -IsUtc 1 | Should -BeTrue
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -ParameterFilter { $Schedule -eq 's' -and $ApplyTo -eq 'TaskSequencesOnly' -and $IsEnabled -eq $false -and $IsUtc -eq $true }
    }

    It 'changes only the window with the ScheduleId and never passes a name, also when two windows have the same name' {
        Set-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-2' -IsEnabled $false | Should -BeTrue
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter {
            $CollectionId -eq 'MCM00001' -and $MaintenanceWindow.ServiceWindowID -eq 'ID-2' -and -not $MaintenanceWindowName
        }
    }

    It 'refuses and changes nothing when <Case>' -ForEach @(
        @{ Case = 'no window has the ScheduleId'; Id = 'ID-9'; Windows = @([PSCustomObject]@{ Name = 'W'; ServiceWindowID = 'ID-1' }, [PSCustomObject]@{ Name = 'W'; ServiceWindowID = 'ID-2' }) }
        @{ Case = 'two windows have the ScheduleId'; Id = 'ID-1'; Windows = @([PSCustomObject]@{ Name = 'W'; ServiceWindowID = 'ID-1' }, [PSCustomObject]@{ Name = 'W'; ServiceWindowID = 'ID-1' }) }
    ) {
        $global:Fx = $Windows
        $global:TestLogs.Clear()
        Set-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId $Id -IsEnabled $false | Should -BeFalse
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
        @($global:TestLogs | Where-Object { $_.Level -eq 'ERROR' -and $_.Message -like '*No change was made*' }).Count | Should -Be 1
    }

    It 'returns false and logs an error when the site refuses' {
        Mock Set-CMMaintenanceWindow { throw 'window not found' } -ModuleName MaintWindowMgrCommon
        $global:TestLogs.Clear()
        Set-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-1' -IsEnabled $true | Should -BeFalse
        @($global:TestLogs | Where-Object { $_.Level -eq 'ERROR' -and $_.Message -like '*window not found*' }).Count | Should -Be 1
    }

    It 'changes nothing under -WhatIf' {
        Set-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-1' -IsEnabled $true -WhatIf | Should -BeFalse
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}

Describe 'Remove-ManagedMaintenanceWindow' {
    BeforeEach {
        $global:Fx = @((New-FxWindow -Id 'ID-1' -Name 'Night'), (New-FxWindow -Id 'ID-3' -Name 'Day'))
        Mock Get-CMMaintenanceWindow { $global:Fx } -ModuleName MaintWindowMgrCommon
        Mock Remove-CMMaintenanceWindow { } -ModuleName MaintWindowMgrCommon
    }

    It 'removes the window that the ScheduleId selects, by its own name, with wildcards off' {
        Remove-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-3' | Should -BeTrue
        Should -Invoke Remove-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $CollectionId -eq 'MCM00001' -and $MaintenanceWindowName -ceq 'Day' -and $Force -and $DisableWildcardHandling }
    }

    It 'refuses and removes nothing when two windows have the same name, because the cmdlet removes by name' {
        $global:Fx = @((New-FxWindow -Id 'ID-1' -Name 'Night'), (New-FxWindow -Id 'ID-2' -Name 'Night'))
        $global:TestLogs.Clear()
        Remove-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-2' | Should -BeFalse
        Should -Invoke Remove-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
        @($global:TestLogs | Where-Object { $_.Level -eq 'ERROR' -and $_.Message -like "*have the name 'Night'*" }).Count | Should -Be 1
    }

    It 'refuses and removes nothing when <Case>' -ForEach @(
        @{ Case = 'no window has the ScheduleId'; Id = 'ID-9'; Windows = @([PSCustomObject]@{ Name = 'W'; ServiceWindowID = 'ID-1' }) }
        @{ Case = 'two windows have the ScheduleId'; Id = 'ID-1'; Windows = @([PSCustomObject]@{ Name = 'A'; ServiceWindowID = 'ID-1' }, [PSCustomObject]@{ Name = 'B'; ServiceWindowID = 'ID-1' }) }
    ) {
        $global:Fx = $Windows
        Remove-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId $Id | Should -BeFalse
        Should -Invoke Remove-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'returns false when the site refuses' {
        Mock Remove-CMMaintenanceWindow { throw 'no such window' } -ModuleName MaintWindowMgrCommon
        Remove-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-1' | Should -BeFalse
    }

    It 'removes nothing under -WhatIf' {
        Remove-ManagedMaintenanceWindow -CollectionId 'MCM00001' -ScheduleId 'ID-1' -WhatIf | Should -BeFalse
        Should -Invoke Remove-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'rejects an empty <Field>' -ForEach @(
        @{ Field = 'collection id'; P = @{ CollectionId = ''; ScheduleId = 'ID-1' } }
        @{ Field = 'ScheduleId'; P = @{ CollectionId = 'MCM00001'; ScheduleId = '' } }
    ) {
        { Remove-ManagedMaintenanceWindow @P } | Should -Throw
    }
}

Describe 'Window template files' {
    BeforeEach { $script:dir = Join-Path $TestDrive ('tpl-{0}' -f [guid]::NewGuid().ToString('N')) }

    It 'saves a template as JSON and reads it back' {
        $path = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Patch Tuesday + 7' -RecurrenceType MonthlyByWeekday -DurationHours 3 -DurationMinutes 30 -WindowType SoftwareUpdatesOnly -IsUtc $true -Description 'd' -StartHour 5 -StartMinute 15 -DayOfWeek Tuesday -WeekOrder Second -DayOfMonth 9 -RecurCount 2 -PatchTuesdayOffset 7
        $path | Should -Be (Join-Path $script:dir 'patch-tuesday---7.json')
        $t = @(Get-WindowTemplates -TemplatesPath $script:dir)
        $t.Count | Should -Be 1
        $t[0].Name | Should -Be 'Patch Tuesday + 7'
        $t[0].RecurrenceType | Should -Be 'MonthlyByWeekday'
        $t[0].DurationMinutes | Should -Be 30
        $t[0].DayOfWeek | Should -Be 'Tuesday'
        $t[0].IsUtc | Should -BeTrue
        $t[0].PatchTuesdayOffset | Should -Be 7
        $t[0].FileName | Should -Be 'patch-tuesday---7.json'
        $t[0].FilePath | Should -Be $path
    }

    It 'reads a template of an earlier version with the stored recurrence and window type unchanged' {
        # The editor shows the words Monthly by Weekday and Software Updates Only. The file keeps the stored values.
        $null = New-Item -ItemType Directory -Path $script:dir -Force
        $old = '{ "Name": "Patch Tuesday + 7 Days", "Description": "d", "RecurrenceType": "MonthlyByWeekday", "WindowType": "SoftwareUpdatesOnly", "DurationHours": 4, "DurationMinutes": 0, "StartHour": 2, "StartMinute": 0, "IsUtc": false, "DayOfWeek": "Tuesday", "WeekOrder": "Second", "DayOfMonth": 1, "RecurCount": 1, "PatchTuesdayOffset": 7 }'
        Set-Content -LiteralPath (Join-Path $script:dir 'old.json') -Value $old -Encoding UTF8
        $t = @(Get-WindowTemplates -TemplatesPath $script:dir)
        $t.Count | Should -Be 1
        $t[0].Name | Should -Be 'Patch Tuesday + 7 Days'
        $t[0].RecurrenceType | Should -Be 'MonthlyByWeekday'
        $t[0].WindowType | Should -Be 'SoftwareUpdatesOnly'
        $t[0].PatchTuesdayOffset | Should -Be 7
    }

    It 'reads the shipped templates with their names in Title Case and their stored values' {
        $t = @(Get-WindowTemplates -TemplatesPath (Join-Path $script:AppRoot 'Templates'))
        @($t | ForEach-Object { $_.Name } | Sort-Object) | Should -Be @('Daily After Hours', 'Monthly First Saturday', 'Patch Tuesday + 3 Days', 'Patch Tuesday + 7 Days', 'Weekly Sunday 2 AM')
        @($t | ForEach-Object { $_.RecurrenceType } | Sort-Object -Unique) | Should -Be @('Daily', 'MonthlyByDate', 'MonthlyByWeekday', 'Weekly')
        @($t | ForEach-Object { $_.WindowType } | Sort-Object -Unique) | Should -Be @('Any', 'SoftwareUpdatesOnly')
    }

    It 'creates the folder when it does not exist' {
        $null = Save-WindowTemplate -TemplatesPath (Join-Path $script:dir 'a\b') -Name 'X' -RecurrenceType Daily
        Test-Path -LiteralPath (Join-Path $script:dir 'a\b\x.json') | Should -BeTrue
    }

    It 'replaces the file when the same name is saved again' {
        $null = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Same' -RecurrenceType Daily -DurationHours 1
        $null = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Same' -RecurrenceType Daily -DurationHours 6
        $t = @(Get-WindowTemplates -TemplatesPath $script:dir)
        $t.Count | Should -Be 1
        $t[0].DurationHours | Should -Be 6
    }

    It 'keeps two names that give the same file name as two templates' {
        $null = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Patch + 7' -RecurrenceType Daily -DurationHours 1
        $null = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Patch - 7' -RecurrenceType Daily -DurationHours 2
        $null = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Patch . 7' -RecurrenceType Daily -DurationHours 3
        $t = @(Get-WindowTemplates -TemplatesPath $script:dir)
        $t.Count | Should -Be 3
        foreach ($n in 'Patch + 7', 'Patch - 7', 'Patch . 7') { $t.Name | Should -Contain $n }
    }

    It 'saves the device-like name <Name> under a safe file name' -ForEach @(@{ Name = 'CON' }, @{ Name = 'nul' }, @{ Name = 'COM1' }, @{ Name = 'Lpt9' }) {
        $path = Save-WindowTemplate -TemplatesPath $script:dir -Name $Name -RecurrenceType Daily
        (Split-Path $path -Leaf) | Should -Be ('_{0}.json' -f $Name.ToLower())
        @(Get-WindowTemplates -TemplatesPath $script:dir).Count | Should -Be 1
    }

    It 'keeps the name of a hostile template verbatim and makes a safe file name: <Name>' -ForEach @(
        @{ Name = '..\..\evil' }, @{ Name = 'a/b:c*d?e' }, @{ Name = ('' + [char]0x00DC + 'n' + [char]0x00EF + ' ' + [char]0x65E5 + [char]0x672C) }, @{ Name = ('x' * 100) }, @{ Name = '!!!' }
    ) {
        $path = Save-WindowTemplate -TemplatesPath $script:dir -Name $Name -RecurrenceType Daily
        (Split-Path $path -Parent) | Should -Be $script:dir
        (Split-Path $path -Leaf) | Should -Match '^[\w\-]+\.json$'
        (@(Get-WindowTemplates -TemplatesPath $script:dir))[0].Name | Should -Be $Name
    }

    It 'saves nothing under -WhatIf' {
        Save-WindowTemplate -TemplatesPath $script:dir -Name 'N' -RecurrenceType Daily -WhatIf | Should -BeNullOrEmpty
        Test-Path -LiteralPath $script:dir | Should -BeFalse
    }

    It 'returns no template for a folder that does not exist' {
        @(Get-WindowTemplates -TemplatesPath (Join-Path $script:dir 'nope')).Count | Should -Be 0
    }

    It 'skips a corrupt or empty file and logs a warning' {
        New-Item -ItemType Directory -Path $script:dir -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $script:dir 'bad.json') -Value '{ not json'
        Set-Content -LiteralPath (Join-Path $script:dir 'empty.json') -Value ''
        $null = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Good' -RecurrenceType Daily
        $global:TestLogs.Clear()
        @(Get-WindowTemplates -TemplatesPath $script:dir).Count | Should -Be 1
        @($global:TestLogs | Where-Object Level -eq 'WARN').Count | Should -Be 2
    }

    It 'reads unicode from a file without a byte order mark' {
        New-Item -ItemType Directory -Path $script:dir -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $script:dir 'u.json'), ('{"Name":"' + [char]0x00DC + 'n' + [char]0x00EF + ' ' + [char]0x65E5 + [char]0x672C + '","RecurrenceType":"Daily"}'), (New-Object Text.UTF8Encoding $false))
        (@(Get-WindowTemplates -TemplatesPath $script:dir))[0].Name | Should -Be ('' + [char]0x00DC + 'n' + [char]0x00EF + ' ' + [char]0x65E5 + [char]0x672C)
    }

    It 'ignores files that are not JSON' {
        New-Item -ItemType Directory -Path $script:dir -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $script:dir 'readme.txt') -Value 'x'
        @(Get-WindowTemplates -TemplatesPath $script:dir).Count | Should -Be 0
    }

    It 'removes a template file and returns true, then false for a missing file' {
        $path = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Gone' -RecurrenceType Daily
        Remove-WindowTemplate -FilePath $path | Should -BeTrue
        Test-Path -LiteralPath $path | Should -BeFalse
        Remove-WindowTemplate -FilePath $path | Should -BeFalse
    }

    It 'refuses to remove a file that is not a .json file: <Name>' -ForEach @(@{ Name = 'app.dll' }, @{ Name = 'notes.txt' }, @{ Name = 'noextension' }) {
        New-Item -ItemType Directory -Path $script:dir -Force | Out-Null
        $f = Join-Path $script:dir $Name
        Set-Content -LiteralPath $f -Value 'x'
        Remove-WindowTemplate -FilePath $f | Should -BeFalse
        Test-Path -LiteralPath $f | Should -BeTrue
    }

    It 'replaces the numbered file of a template when its base file is gone' {
        $null = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Patch + 7' -RecurrenceType Daily -DurationHours 1
        $second = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Patch - 7' -RecurrenceType Daily -DurationHours 2
        Remove-Item -LiteralPath (Join-Path $script:dir 'patch---7.json') -Force
        $again = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Patch - 7' -RecurrenceType Daily -DurationHours 9
        $again | Should -Be $second
        @(Get-ChildItem -LiteralPath $script:dir -Filter '*.json').Count | Should -Be 1
        (Get-Content -LiteralPath $again -Raw | ConvertFrom-Json).DurationHours | Should -Be 9
    }

    It 'removes nothing under -WhatIf' {
        $path = Save-WindowTemplate -TemplatesPath $script:dir -Name 'Keep' -RecurrenceType Daily
        Remove-WindowTemplate -FilePath $path -WhatIf | Should -BeFalse
        Test-Path -LiteralPath $path | Should -BeTrue
    }
}

Describe 'New-WindowFromTemplate' {
    BeforeEach {
        $global:TestLogs.Clear()
        $script:tpl = [PSCustomObject]@{ Name = 'Night'; RecurrenceType = 'Weekly'; StartHour = 2; StartMinute = 30; DurationHours = 3; DurationMinutes = 0; DayOfWeek = 'Friday'; WeekOrder = 'First'; DayOfMonth = 1; RecurCount = 1; WindowType = 'SoftwareUpdatesOnly'; IsUtc = $false }
        Mock New-CMSchedule { 'schedule' } -ModuleName MaintWindowMgrCommon
        Mock New-CMMaintenanceWindow { [PSCustomObject]@{ Name = $Name } } -ModuleName MaintWindowMgrCommon
    }

    It 'creates the window on each target and reports success per collection' {
        $r = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @([PSCustomObject]@{ CollectionID = 'A'; Name = 'Alpha' }, 'B'))
        ($r | ForEach-Object Success) -join ',' | Should -Be 'True,True'
        ($r | ForEach-Object CollectionName) -join ',' | Should -Be 'Alpha,B'
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 2 -Exactly -ParameterFilter { $Name -eq 'Night' -and $ApplyTo -eq 'SoftwareUpdatesOnly' -and $Schedule -eq 'schedule' }
    }

    It 'does not prompt a second time for each collection' {
        Mock New-ManagedMaintenanceWindow { [PSCustomObject]@{ Name = $Name } } -ModuleName MaintWindowMgrCommon
        $null = New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A', 'B')
        Should -Invoke New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 2 -Exactly -ParameterFilter { $PesterBoundParameters.ContainsKey('Confirm') -and -not $Confirm }
    }

    It 'uses the name override' {
        $null = New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A') -WindowNameOverride 'Special'
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -ParameterFilter { $Name -eq 'Special' }
    }

    It 'maps window type <Type> to apply-to <Expected>' -ForEach @(
        @{ Type = 'SoftwareUpdatesOnly'; Expected = 'SoftwareUpdatesOnly' }, @{ Type = 'TaskSequencesOnly'; Expected = 'TaskSequencesOnly' }, @{ Type = 'Any'; Expected = 'Any' }, @{ Type = 'Other'; Expected = 'Any' }, @{ Type = $null; Expected = 'Any' }
    ) {
        $script:tpl.WindowType = $Type
        $null = New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A')
        $global:ExpectedApplyTo = $Expected
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $ApplyTo -ceq $global:ExpectedApplyTo }
    }

    It 'reports a failure for the collection that the site refuses and continues (partial failure)' {
        Mock New-CMMaintenanceWindow { if ($CollectionId -eq 'B') { throw 'refused' } else { [PSCustomObject]@{ Name = $Name } } } -ModuleName MaintWindowMgrCommon
        $r = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A', 'B', 'C'))
        ($r | ForEach-Object Success) -join ',' | Should -Be 'True,False,True'
    }

    It 'returns no result when the schedule cannot be made' {
        $script:tpl.DurationHours = 0
        @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A')).Count | Should -Be 0
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'creates nothing under -WhatIf' {
        @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A', 'B') -WhatIf).Count | Should -Be 0
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'skips a collection that has a window with the same name and reports the skip' {
        $global:Fx = @{ A = @([PSCustomObject]@{ Name = 'night'; ServiceWindowID = 'X1' }); B = @() }
        Mock Get-CMMaintenanceWindow { $global:Fx[$CollectionId] } -ModuleName MaintWindowMgrCommon
        $r = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A', 'B'))
        $r.Count | Should -Be 2
        $r[0].CollectionID | Should -Be 'A'
        $r[0].Success | Should -BeFalse
        $r[0].Skipped | Should -BeTrue
        $r[0].Error | Should -Be 'Skipped, a window with this name exists'
        $r[1].Success | Should -BeTrue
        $r[1].Skipped | Should -BeFalse
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $CollectionId -eq 'B' }
    }

    It 'creates one window when the same template is applied twice' {
        $global:Fx = @{ A = @() }
        Mock Get-CMMaintenanceWindow { $global:Fx[$CollectionId] } -ModuleName MaintWindowMgrCommon
        Mock New-CMMaintenanceWindow { $global:Fx[$CollectionId] = @([PSCustomObject]@{ Name = $Name; ServiceWindowID = 'N1' }); [PSCustomObject]@{ Name = $Name } } -ModuleName MaintWindowMgrCommon
        $first = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A'))
        $second = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A'))
        $first[0].Success | Should -BeTrue
        $second[0].Skipped | Should -BeTrue
        $second[0].Error | Should -Be 'Skipped, a window with this name exists'
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly
    }

    It 'checks the name that the override gives' {
        $global:Fx = @{ A = @([PSCustomObject]@{ Name = 'Night'; ServiceWindowID = 'X1' }) }
        Mock Get-CMMaintenanceWindow { $global:Fx[$CollectionId] } -ModuleName MaintWindowMgrCommon
        $r = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A') -WindowNameOverride 'Special')
        $r[0].Success | Should -BeTrue
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $Name -eq 'Special' }
    }

    It 'creates nothing and reports a failure when the existing windows cannot be read' {
        Mock Get-CMMaintenanceWindow { throw 'provider down' } -ModuleName MaintWindowMgrCommon
        $r = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A'))
        $r[0].Success | Should -BeFalse
        $r[0].Skipped | Should -BeFalse
        $r[0].Error | Should -BeLike '*provider down*'
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}

Describe 'Import-MaintenanceWindowsCsv' {
    BeforeEach { $script:csv = Join-Path $TestDrive ('w-{0}.csv' -f [guid]::NewGuid().ToString('N')) }

    It 'returns nothing for a missing file' {
        @(Import-MaintenanceWindowsCsv -CsvPath (Join-Path $TestDrive 'missing.csv')).Count | Should -Be 0
    }

    It 'reads a complete valid row' {
        Set-Content -LiteralPath $script:csv -Value @(
            'CollectionID,CollectionName,WindowName,RecurrenceType,StartHour,StartMinute,DurationHours,DurationMinutes,WindowType,DayOfWeek,WeekOrder,DayOfMonth,RecurCount,IsUtc'
            'MCM00001,Servers,Night,MonthlyByWeekday,3,15,2,30,SoftwareUpdatesOnly,Tuesday,Second,9,2,true')
        $r = @(Import-MaintenanceWindowsCsv -CsvPath $script:csv)
        $r.Count | Should -Be 1
        $r[0].Valid | Should -BeTrue
        $r[0].Error | Should -Be ''
        $r[0].CollectionID | Should -Be 'MCM00001'
        $r[0].RecurrenceType | Should -Be 'MonthlyByWeekday'
        $r[0].StartHour | Should -Be 3
        $r[0].DurationMinutes | Should -Be 30
        $r[0].DayOfWeek | Should -Be 'Tuesday'
        $r[0].IsUtc | Should -BeTrue
    }

    It 'fills the defaults for a row with only a collection id' {
        Set-Content -LiteralPath $script:csv -Value @('CollectionID', 'MCM00001')
        $r = (@(Import-MaintenanceWindowsCsv -CsvPath $script:csv))[0]
        $r.Valid | Should -BeTrue
        $r.WindowName | Should -Be 'Maintenance Window'
        $r.RecurrenceType | Should -Be 'Weekly'
        $r.StartHour | Should -Be 2
        $r.DurationHours | Should -Be 4
        $r.DayOfWeek | Should -Be 'Sunday'
        $r.IsUtc | Should -BeFalse
    }

    It 'marks the row invalid for <Case>' -ForEach @(
        @{ Case = 'no collection';            Header = 'WindowName';                  Row = 'x';                       Fragment = 'CollectionID or CollectionName is required' }
        @{ Case = 'a text start hour';        Header = 'CollectionID,StartHour';      Row = 'C1,abc';                  Fragment = "StartHour 'abc' is not a number" }
        @{ Case = 'a start hour of 25';       Header = 'CollectionID,StartHour';      Row = 'C1,25';                   Fragment = 'StartHour 25 is not between 0 and 23' }
        @{ Case = 'a negative start minute';  Header = 'CollectionID,StartMinute';    Row = 'C1,-5';                   Fragment = 'StartMinute -5 is not between 0 and 59' }
        @{ Case = 'a start minute of 60';     Header = 'CollectionID,StartMinute';    Row = 'C1,60';                   Fragment = 'StartMinute 60 is not between 0 and 59' }
        @{ Case = 'a zero duration';          Header = 'CollectionID,DurationHours,DurationMinutes'; Row = 'C1,0,0';  Fragment = 'The duration must be at least 1 minute' }
        @{ Case = 'a duration of 24 hours';   Header = 'CollectionID,DurationHours';  Row = 'C1,24';                   Fragment = 'DurationHours 24 is not between 0 and 23' }
        @{ Case = 'an unknown recurrence';    Header = 'CollectionID,RecurrenceType'; Row = 'C1,Hourly';               Fragment = "RecurrenceType 'Hourly' is not one of" }
        @{ Case = 'an unknown day';           Header = 'CollectionID,DayOfWeek';      Row = 'C1,Funday';               Fragment = "DayOfWeek 'Funday' is not one of" }
        @{ Case = 'an unknown week order';    Header = 'CollectionID,WeekOrder';      Row = 'C1,Fifth';                Fragment = "WeekOrder 'Fifth' is not one of" }
        @{ Case = 'an unknown window type';   Header = 'CollectionID,WindowType';     Row = 'C1,Everything';           Fragment = "WindowType 'Everything' is not one of" }
        @{ Case = 'a day of month of 32';     Header = 'CollectionID,DayOfMonth';     Row = 'C1,32';                   Fragment = 'DayOfMonth 32 is not between 1 and 31' }
        @{ Case = 'a day of month of 0';      Header = 'CollectionID,DayOfMonth';     Row = 'C1,0';                    Fragment = 'DayOfMonth 0 is not between 1 and 31' }
    ) {
        Set-Content -LiteralPath $script:csv -Value @($Header, $Row)
        $r = (@(Import-MaintenanceWindowsCsv -CsvPath $script:csv))[0]
        $r.Valid | Should -BeFalse
        $r.Error | Should -BeLike "*$Fragment*"
    }

    It 'matches names without regard to case and returns the canonical spelling' {
        Set-Content -LiteralPath $script:csv -Value @('CollectionID,RecurrenceType,DayOfWeek,WeekOrder,WindowType', 'C1,weekly,sUnDaY,LAST,taskSEQUENCESonly')
        $r = (@(Import-MaintenanceWindowsCsv -CsvPath $script:csv))[0]
        $r.Valid | Should -BeTrue
        $r.RecurrenceType | Should -Be 'Weekly'
        $r.DayOfWeek | Should -Be 'Sunday'
        $r.WeekOrder | Should -Be 'Last'
        $r.WindowType | Should -Be 'TaskSequencesOnly'
    }

    It 'lists every problem of a row' {
        Set-Content -LiteralPath $script:csv -Value @('StartHour,DayOfWeek', '99,Nope')
        $e = (@(Import-MaintenanceWindowsCsv -CsvPath $script:csv))[0].Error
        $e | Should -BeLike '*required*'
        $e | Should -BeLike '*StartHour*'
        $e | Should -BeLike '*DayOfWeek*'
    }

    It 'checks every row separately and does not throw for a bad row' {
        Set-Content -LiteralPath $script:csv -Value @('CollectionID,StartHour', 'C1,3', 'C2,xx', 'C3,23')
        $r = @(Import-MaintenanceWindowsCsv -CsvPath $script:csv)
        ($r | ForEach-Object Valid) -join ',' | Should -Be 'True,False,True'
    }

    It 'reads IsUtc value <Raw> as <Expected>' -ForEach @(@{ Raw = 'true'; Expected = $true }, @{ Raw = '1'; Expected = $true }, @{ Raw = 'false'; Expected = $false }, @{ Raw = '0'; Expected = $false }, @{ Raw = 'yes'; Expected = $false }) {
        Set-Content -LiteralPath $script:csv -Value @('CollectionID,IsUtc', "C1,$Raw")
        (@(Import-MaintenanceWindowsCsv -CsvPath $script:csv))[0].IsUtc | Should -Be $Expected
    }

    It 'reads unicode and quoted values' {
        [IO.File]::WriteAllText($script:csv, "CollectionName,WindowName`r`n`"$([char]0x00DC)n$([char]0x00EF), `"`"q`"`"`",$([char]0x65E5)$([char]0x672C)`r`n", (New-Object Text.UTF8Encoding $false))
        $r = (@(Import-MaintenanceWindowsCsv -CsvPath $script:csv))[0]
        $r.CollectionName | Should -Be ('' + [char]0x00DC + 'n' + [char]0x00EF + ', "q"')
        $r.WindowName | Should -Be ('' + [char]0x65E5 + [char]0x672C)
    }

    It 'reads 2000 rows' {
        $lines = @('CollectionID,WindowName') + @(1..2000 | ForEach-Object { "C$_,W$_" })
        Set-Content -LiteralPath $script:csv -Value $lines
        @(Import-MaintenanceWindowsCsv -CsvPath $script:csv).Count | Should -Be 2000
    }
}

Describe 'Copy-MaintenanceWindowToCollections' {
    BeforeEach {
        # Two windows have the name Night. The ScheduleId picks the second one.
        $global:Fx = @(
            [PSCustomObject]@{ Name = 'Night'; ServiceWindowID = 'ID-1'; ServiceWindowSchedules = 'first'; ServiceWindowType = 1; IsEnabled = $false; IsGMT = $false }
            [PSCustomObject]@{ Name = 'Night'; ServiceWindowID = 'ID-2'; ServiceWindowSchedules = 'abc'; ServiceWindowType = 4; IsEnabled = $true; IsGMT = $true })
        Mock Get-CMMaintenanceWindow { $global:Fx } -ModuleName MaintWindowMgrCommon
        Mock Convert-CMSchedule { 'schedule' } -ModuleName MaintWindowMgrCommon
        Mock New-CMMaintenanceWindow { } -ModuleName MaintWindowMgrCommon
    }

    It 'copies the window that the ScheduleId selects, with its type, state and time zone, and reads no window by name' {
        $r = @(Copy-MaintenanceWindowToCollections -SourceCollectionId 'S' -SourceScheduleId 'ID-2' -TargetCollectionIds @('A', 'B'))
        ($r | ForEach-Object Success) -join ',' | Should -Be 'True,True'
        Should -Invoke Convert-CMSchedule -ModuleName MaintWindowMgrCommon -Times 2 -Exactly -ParameterFilter { $ScheduleString -eq 'abc' }
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 2 -Exactly -ParameterFilter { $Name -eq 'Night' -and $ApplyTo -eq 'SoftwareUpdatesOnly' -and $IsEnabled -eq $true -and $IsUtc -eq $true -and $Schedule -eq 'schedule' }
        Should -Invoke Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $CollectionId -eq 'S' -and -not $MaintenanceWindowName }
    }

    It 'maps window type <Type> to <Expected>' -ForEach @(@{ Type = 4; Expected = 'SoftwareUpdatesOnly' }, @{ Type = 5; Expected = 'TaskSequencesOnly' }, @{ Type = 1; Expected = 'Any' }) {
        $global:Fx = @([PSCustomObject]@{ Name = 'N'; ServiceWindowID = 'ID-1'; ServiceWindowSchedules = 'x'; ServiceWindowType = $Type; IsEnabled = $false; IsGMT = $false })
        $null = Copy-MaintenanceWindowToCollections -SourceCollectionId 'S' -SourceScheduleId 'ID-1' -TargetCollectionIds @('A')
        $global:ExpectedApplyTo = $Expected
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $ApplyTo -ceq $global:ExpectedApplyTo -and $IsEnabled -eq $false }
    }

    It 'returns nothing and copies nothing when <Case>' -ForEach @(
        @{ Case = 'the source window does not exist'; Windows = @() }
        @{ Case = 'no window has the ScheduleId'; Windows = @([PSCustomObject]@{ Name = 'Night'; ServiceWindowID = 'ID-1' }) }
        @{ Case = 'two windows have the ScheduleId'; Windows = @([PSCustomObject]@{ Name = 'A'; ServiceWindowID = 'ID-9' }, [PSCustomObject]@{ Name = 'B'; ServiceWindowID = 'ID-9' }) }
    ) {
        $global:Fx = $Windows
        @(Copy-MaintenanceWindowToCollections -SourceCollectionId 'S' -SourceScheduleId 'ID-9' -TargetCollectionIds @('A')).Count | Should -Be 0
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'continues after a refused target and reports it (partial failure)' {
        Mock New-CMMaintenanceWindow { if ($CollectionId -eq 'B') { throw 'refused' } } -ModuleName MaintWindowMgrCommon
        $r = @(Copy-MaintenanceWindowToCollections -SourceCollectionId 'S' -SourceScheduleId 'ID-2' -TargetCollectionIds @('A', 'B', 'C'))
        ($r | ForEach-Object Success) -join ',' | Should -Be 'True,False,True'
        $r[1].Error | Should -BeLike '*refused*'
    }

    It 'lets a source lookup failure reach the caller' {
        Mock Get-CMMaintenanceWindow { throw 'provider down' } -ModuleName MaintWindowMgrCommon
        { Copy-MaintenanceWindowToCollections -SourceCollectionId 'S' -SourceScheduleId 'ID-2' -TargetCollectionIds @('A') } | Should -Throw '*provider down*'
    }

    It 'copies nothing under -WhatIf' {
        @(Copy-MaintenanceWindowToCollections -SourceCollectionId 'S' -SourceScheduleId 'ID-2' -TargetCollectionIds @('A', 'B') -WhatIf).Count | Should -Be 0
        Should -Invoke New-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}

Describe 'Set-BulkWindowEnabled' {
    BeforeEach {
        $global:Fx = @{
            A = @([PSCustomObject]@{ Name = 'Night'; ServiceWindowID = 'A-1' }, [PSCustomObject]@{ Name = 'Night'; ServiceWindowID = 'A-2' })
            B = @([PSCustomObject]@{ Name = 'W2'; ServiceWindowID = 'B-1' })
            C = @([PSCustomObject]@{ Name = 'W3'; ServiceWindowID = 'C-1' })
        }
        Mock Get-CMMaintenanceWindow { $global:Fx[$CollectionId] } -ModuleName MaintWindowMgrCommon
        Mock Set-CMMaintenanceWindow { } -ModuleName MaintWindowMgrCommon
    }

    It 'sets the state of every window by its ScheduleId and reports each' {
        $recs = @([PSCustomObject]@{ CollectionID = 'A'; WindowName = 'Night'; ScheduleId = 'A-2' }, [PSCustomObject]@{ CollectionID = 'B'; WindowName = 'W2'; ScheduleId = 'B-1' })
        $r = @(Set-BulkWindowEnabled -WindowRecords $recs -Enabled $false)
        ($r | ForEach-Object Success) -join ',' | Should -Be 'True,True'
        ($r | ForEach-Object ScheduleId) -join ',' | Should -Be 'A-2,B-1'
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 2 -Exactly -ParameterFilter { $IsEnabled -eq $false -and -not $MaintenanceWindowName }
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $CollectionId -eq 'A' -and $MaintenanceWindow.ServiceWindowID -eq 'A-2' }
    }

    It 'changes only the selected window when two windows have the same name' {
        $recs = @([PSCustomObject]@{ CollectionID = 'A'; WindowName = 'Night'; ScheduleId = 'A-1' })
        $null = Set-BulkWindowEnabled -WindowRecords $recs -Enabled $true
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly -ParameterFilter { $MaintenanceWindow.ServiceWindowID -eq 'A-2' }
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $MaintenanceWindow.ServiceWindowID -eq 'A-1' }
    }

    It 'reads the windows of a collection once for several records' {
        $recs = @([PSCustomObject]@{ CollectionID = 'A'; ScheduleId = 'A-1' }, [PSCustomObject]@{ CollectionID = 'A'; ScheduleId = 'A-2' })
        $null = Set-BulkWindowEnabled -WindowRecords $recs -Enabled $true
        Should -Invoke Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 2 -Exactly
    }

    It 'refuses a record without a ScheduleId or with an unknown ScheduleId and goes on' {
        $recs = @(
            [PSCustomObject]@{ CollectionID = 'A'; WindowName = 'Night' }
            [PSCustomObject]@{ CollectionID = 'B'; WindowName = 'W2'; ScheduleId = 'B-9' }
            [PSCustomObject]@{ CollectionID = 'C'; WindowName = 'W3'; ScheduleId = 'C-1' })
        $r = @(Set-BulkWindowEnabled -WindowRecords $recs -Enabled $true)
        ($r | ForEach-Object Success) -join ',' | Should -Be 'False,False,True'
        $r[0].Error | Should -BeLike '*no ScheduleId*'
        $r[1].Error | Should -BeLike '*No maintenance window with ScheduleId B-9*'
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly
    }

    It 'refuses a record whose ScheduleId matches two windows' {
        $global:Fx['A'] = @([PSCustomObject]@{ Name = 'X'; ServiceWindowID = 'A-1' }, [PSCustomObject]@{ Name = 'Y'; ServiceWindowID = 'A-1' })
        $r = @(Set-BulkWindowEnabled -WindowRecords @([PSCustomObject]@{ CollectionID = 'A'; ScheduleId = 'A-1' }) -Enabled $true)
        $r[0].Success | Should -BeFalse
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'continues after a failure (partial failure)' {
        Mock Set-CMMaintenanceWindow { if ($CollectionId -eq 'B') { throw 'locked' } } -ModuleName MaintWindowMgrCommon
        $recs = @(
            [PSCustomObject]@{ CollectionID = 'A'; WindowName = 'Night'; ScheduleId = 'A-1' }
            [PSCustomObject]@{ CollectionID = 'B'; WindowName = 'W2'; ScheduleId = 'B-1' }
            [PSCustomObject]@{ CollectionID = 'C'; WindowName = 'W3'; ScheduleId = 'C-1' })
        $r = @(Set-BulkWindowEnabled -WindowRecords $recs -Enabled $true)
        ($r | ForEach-Object Success) -join ',' | Should -Be 'True,False,True'
        $r[1].Error | Should -BeLike '*locked*'
    }

    It 'accepts an empty list' {
        @(Set-BulkWindowEnabled -WindowRecords @() -Enabled $true).Count | Should -Be 0
    }

    It 'changes nothing under -WhatIf' {
        @(Set-BulkWindowEnabled -WindowRecords @([PSCustomObject]@{ CollectionID = 'A'; ScheduleId = 'A-1' }) -Enabled $true -WhatIf).Count | Should -Be 0
        Should -Invoke Set-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}

Describe 'Cancel of Apply Template and the one-change save (Q-143)' {
    BeforeEach {
        $global:TestLogs.Clear()
        $script:tpl = [PSCustomObject]@{ Name = 'Night'; RecurrenceType = 'Daily'; StartHour = 2; StartMinute = 30; DurationHours = 3; DurationMinutes = 0; DayOfWeek = 'Friday'; WeekOrder = 'First'; DayOfMonth = 1; RecurCount = 1; WindowType = 'Any'; IsUtc = $false }
        Mock New-WindowSchedule -ModuleName MaintWindowMgrCommon { 'schedule' }
        Mock New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $global:Fx.Cancel = $true; [PSCustomObject]@{ Name = $Name } }
        $global:Fx = @{ Cancel = $false; Progress = ''; Result = $null }
    }

    It 'creates no window on a further collection after Cancel and keeps the results so far' {
        $r = @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A', 'B', 'C') -State $global:Fx)
        $r.Count | Should -Be 1
        @($global:Fx.Result).Count | Should -Be 1
        $global:Fx.CancelStopped | Should -BeTrue
        Should -Invoke New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly
    }

    It 'does not report a cancel when no schedule can be made' {
        Mock New-WindowSchedule -ModuleName MaintWindowMgrCommon { $null }
        @(New-WindowFromTemplate -Template $script:tpl -TargetCollections @('A', 'B') -State $global:Fx).Count | Should -Be 0
        [bool]$global:Fx['CancelStopped'] | Should -BeFalse
    }

    It 'gives the schedule layer the name OneTime for the One-time choice of the editor' {
        Mock New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { [PSCustomObject]@{ Name = $Name } }
        $state = @{ Recurrence = 'One-time'; Hour = 2; Minute = 0; DurationHours = 1; DurationMinutes = 0; DayOfWeek = 'Monday'; WeekOrder = 'First'; DayOfMonth = 1; IsUtc = $false; PatchTuesdayOffset = 0 }
        $r = Save-MwmWindow -CollectionId 'MCM00001' -CollectionName 'C' -Name 'Once' -ScheduleState $state -StartTime (Get-Date)
        $r.Ok | Should -BeTrue
        Should -Invoke New-WindowSchedule -ModuleName MaintWindowMgrCommon -ParameterFilter { $RecurrenceType -eq 'OneTime' } -Times 1 -Exactly
    }

    It 'deletes and creates a renamed window as one change, and says that the old window is gone when the create fails' {
        Mock Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $true }
        Mock New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $null }
        $state = @{ Recurrence = 'Daily'; Hour = 2; Minute = 0; DurationHours = 1; DurationMinutes = 0; DayOfWeek = 'Monday'; WeekOrder = 'First'; DayOfMonth = 1; IsUtc = $false; PatchTuesdayOffset = 0 }
        $r = Save-MwmWindow -CollectionId 'MCM00001' -CollectionName 'C' -Name 'New' -OriginalName 'Old' -ScheduleId 'ID-1' -IsEdit -ScheduleState $state -StartTime (Get-Date)
        $r.Ok | Should -BeFalse
        $r.Message | Should -Match 'old window deleted but new one did not create'
        Should -Invoke Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $ScheduleId -eq 'ID-1' }
    }

    It 'updates an edited window by its ScheduleId, not by its name' {
        Mock Set-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $true }
        $state = @{ Recurrence = 'Daily'; Hour = 2; Minute = 0; DurationHours = 1; DurationMinutes = 0; DayOfWeek = 'Monday'; WeekOrder = 'First'; DayOfMonth = 1; IsUtc = $false; PatchTuesdayOffset = 0 }
        $r = Save-MwmWindow -CollectionId 'MCM00001' -CollectionName 'C' -Name 'Same' -OriginalName 'Same' -ScheduleId 'ID-2' -IsEdit -ScheduleState $state -StartTime (Get-Date)
        $r.Ok | Should -BeTrue
        Should -Invoke Set-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $CollectionId -eq 'MCM00001' -and $ScheduleId -eq 'ID-2' }
    }

    It 'keeps the old window when a rename goes to a name that is taken' {
        Mock Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon { [PSCustomObject]@{ Name = 'Taken'; ServiceWindowID = 'ID-5' } }
        Mock Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $true }
        Mock New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { [PSCustomObject]@{ Name = $Name } }
        $state = @{ Recurrence = 'Daily'; Hour = 2; Minute = 0; DurationHours = 1; DurationMinutes = 0; DayOfWeek = 'Monday'; WeekOrder = 'First'; DayOfMonth = 1; IsUtc = $false; PatchTuesdayOffset = 0 }
        $r = Save-MwmWindow -CollectionId 'MCM00001' -CollectionName 'C' -Name 'taken' -OriginalName 'Old' -ScheduleId 'ID-1' -IsEdit -ScheduleState $state -StartTime (Get-Date)
        $r.Ok | Should -BeFalse
        $r.Message | Should -Match 'Nothing changed'
        Should -Invoke Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
        Should -Invoke New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'keeps the old window when the windows cannot be read before a rename' {
        Mock Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon { throw 'provider down' }
        Mock Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $true }
        $state = @{ Recurrence = 'Daily'; Hour = 2; Minute = 0; DurationHours = 1; DurationMinutes = 0; DayOfWeek = 'Monday'; WeekOrder = 'First'; DayOfMonth = 1; IsUtc = $false; PatchTuesdayOffset = 0 }
        $r = Save-MwmWindow -CollectionId 'MCM00001' -CollectionName 'C' -Name 'New' -OriginalName 'Old' -ScheduleId 'ID-1' -IsEdit -ScheduleState $state -StartTime (Get-Date)
        $r.Ok | Should -BeFalse
        Should -Invoke Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'reports a skipped create of a new window and does not call it a failure' {
        Mock New-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $Skipped.Value = $true; $null }
        $state = @{ Recurrence = 'Daily'; Hour = 2; Minute = 0; DurationHours = 1; DurationMinutes = 0; DayOfWeek = 'Monday'; WeekOrder = 'First'; DayOfMonth = 1; IsUtc = $false; PatchTuesdayOffset = 0 }
        $r = Save-MwmWindow -CollectionId 'MCM00001' -CollectionName 'C' -Name 'Same' -ScheduleState $state -StartTime (Get-Date)
        $r.Ok | Should -BeFalse
        $r.Message | Should -Match '^Skipped, a window with this name exists'
    }

    It 'refuses an edit without a ScheduleId and changes nothing' {
        Mock Set-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $true }
        Mock Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon { $true }
        $state = @{ Recurrence = 'Daily'; Hour = 2; Minute = 0; DurationHours = 1; DurationMinutes = 0; DayOfWeek = 'Monday'; WeekOrder = 'First'; DayOfMonth = 1; IsUtc = $false; PatchTuesdayOffset = 0 }
        $r = Save-MwmWindow -CollectionId 'MCM00001' -CollectionName 'C' -Name 'New' -OriginalName 'Old' -IsEdit -ScheduleState $state -StartTime (Get-Date)
        $r.Ok | Should -BeFalse
        $r.Message | Should -Match 'no ScheduleId'
        Should -Invoke Set-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
        Should -Invoke Remove-ManagedMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}
