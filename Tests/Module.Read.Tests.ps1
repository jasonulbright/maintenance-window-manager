#Requires -Modules Pester
# Read side: folders, windows, summaries, human schedule text and next occurrences.
# ConfigMgr cmdlets are stubs and mocks. Fixture values reach the mock bodies through
# $global:Fx, because a mock body runs in the module scope.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Import-AppModule
    $script:Stubs = New-CmStub -Name Get-CMDeviceCollection, Invoke-CMWmiQuery, Get-CMMaintenanceWindow
    Mock Write-Log {} -ModuleName MaintWindowMgrCommon
}

AfterAll {
    Remove-CmStub -Name $script:Stubs
    Remove-Variable -Name Fx -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Folder tree and map' {
    It 'maps the container node columns to integers and a name' {
        Mock Get-CimInstance { [PSCustomObject]@{ ContainerNodeID = '7'; Name = 'Servers'; ParentContainerNodeID = '0' } } -ModuleName MaintWindowMgrCommon
        $r = @(Get-CMCollectionFolderTree -SMSProvider 'cm01' -SiteCode 'MCM')
        $r[0].FolderID | Should -Be 7
        $r[0].Name | Should -Be 'Servers'
        $r[0].ParentID | Should -Be 0
        Should -Invoke Get-CimInstance -ModuleName MaintWindowMgrCommon -ParameterFilter { $Namespace -eq 'root\sms\site_MCM' -and $ClassName -eq 'SMS_ObjectContainerNode' -and $Filter -eq 'ObjectType = 5000' }
    }

    It 'returns no folders for a site without folders' {
        Mock Get-CimInstance { } -ModuleName MaintWindowMgrCommon
        $r = Get-CMCollectionFolderTree -SMSProvider 'cm01' -SiteCode 'MCM'
        @($r).Count | Should -Be 0
    }

    It 'maps each collection id to its folder' {
        Mock Get-CimInstance { [PSCustomObject]@{ InstanceKey = 'MCM00001'; ContainerNodeID = 3 }; [PSCustomObject]@{ InstanceKey = 'MCM00002'; ContainerNodeID = '4' } } -ModuleName MaintWindowMgrCommon
        $m = Get-CMCollectionFolderMap -SMSProvider 'cm01' -SiteCode 'MCM'
        $m['MCM00001'] | Should -Be 3
        $m['MCM00002'] | Should -Be 4
    }

    It '<Fn> lets a provider failure reach the caller' -ForEach @(@{ Fn = 'Get-CMCollectionFolderTree' }, @{ Fn = 'Get-CMCollectionFolderMap' }) {
        Mock Get-CimInstance { throw 'RPC server unavailable' } -ModuleName MaintWindowMgrCommon
        { & $Fn -SMSProvider 'cm01' -SiteCode 'MCM' } | Should -Throw '*RPC server unavailable*'
    }
}

Describe 'Get-AllMaintenanceWindows' {
    BeforeEach {
        $global:Fx = @{
            Collections = @([PSCustomObject]@{ CollectionID = 'MCM00001'; Name = 'Servers' })
            Windows     = @{ MCM00001 = @([PSCustomObject]@{ Name = 'Sunday night'; ServiceWindowID = 'W1'; ServiceWindowType = 4; RecurrenceType = 3; StartTime = [datetime]'2026-01-04T02:00:00'; Duration = 270; IsEnabled = $true; IsGMT = $false; Description = 'd' }) }
        }
        Mock Invoke-CMWmiQuery { if ($Query -like '*SMS_CollectionSettings*') { if ($null -ne $global:Fx.Settings) { $global:Fx.Settings } else { $global:Fx.Collections | ForEach-Object { [PSCustomObject]@{ CollectionID = $_.CollectionID } } } } else { $global:Fx.Collections } } -ModuleName MaintWindowMgrCommon
        Mock Get-CMMaintenanceWindow { $global:Fx.Windows[$CollectionId] } -ModuleName MaintWindowMgrCommon
    }

    It 'flattens a window with the collection columns' {
        $r = @(Get-AllMaintenanceWindows)
        $r.Count | Should -Be 1
        $r[0].CollectionName | Should -Be 'Servers'
        $r[0].CollectionID | Should -Be 'MCM00001'
        $r[0].WindowName | Should -Be 'Sunday night'
        $r[0].WindowID | Should -Be 'W1'
        $r[0].ScheduleId | Should -Be 'W1'
        $r[0].Type | Should -Be 'Software Updates'
        $r[0].Recurrence | Should -Be 'Weekly'
        $r[0].Duration | Should -Be '4h 30m'
        $r[0].DurationMinutes | Should -Be 270
        $r[0].IsEnabled | Should -BeTrue
        $r[0].IsUTC | Should -BeFalse
        $r[0].Schedule | Should -Match '^Every Sunday at 2:00 AM \(4h 30m\)$'
    }

    It 'names window type <Type> as <Name>' -ForEach @(
        @{ Type = 1; Name = 'General' }, @{ Type = 4; Name = 'Software Updates' }, @{ Type = 5; Name = 'Task Sequences' }, @{ Type = 9; Name = 'Unknown (9)' }, @{ Type = 0; Name = 'Unknown (0)' }
    ) {
        $global:Fx.Windows.MCM00001[0].ServiceWindowType = $Type
        (@(Get-AllMaintenanceWindows))[0].Type | Should -Be $Name
    }

    It 'names recurrence <Type> as <Name>' -ForEach @(
        @{ Type = 1; Name = 'None (One-time)' }, @{ Type = 2; Name = 'Daily' }, @{ Type = 3; Name = 'Weekly' }, @{ Type = 4; Name = 'Monthly by Weekday' },
        @{ Type = 5; Name = 'Monthly by Date' }, @{ Type = 7; Name = 'Unknown (7)' }
    ) {
        $global:Fx.Windows.MCM00001[0].RecurrenceType = $Type
        (@(Get-AllMaintenanceWindows))[0].Recurrence | Should -Be $Name
    }

    It 'shows N/A as the next occurrence of a one-time window in the past' {
        $w = $global:Fx.Windows.MCM00001[0]; $w.RecurrenceType = 1; $w.StartTime = [datetime]'2001-01-01T02:00:00'
        (@(Get-AllMaintenanceWindows))[0].NextOccurrence | Should -Be 'N/A'
    }

    It 'shows a date as the next occurrence of a daily window' {
        $global:Fx.Windows.MCM00001[0].RecurrenceType = 2
        (@(Get-AllMaintenanceWindows))[0].NextOccurrence | Should -Match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$'
    }

    It 'skips a collection without windows' {
        $global:Fx.Collections = @([PSCustomObject]@{ CollectionID = 'MCM00001'; Name = 'A' }, [PSCustomObject]@{ CollectionID = 'MCM00002'; Name = 'B' })
        $global:Fx.Windows.MCM00002 = $null
        @(Get-AllMaintenanceWindows).Count | Should -Be 1
    }

    It 'returns nothing for a site without collections' {
        $global:Fx.Collections = @()
        @(Get-AllMaintenanceWindows).Count | Should -Be 0
    }

    It 'lists every window of a collection that has several' {
        $w = $global:Fx.Windows.MCM00001[0]
        $global:Fx.Windows.MCM00001 = @($w, $w, $w)
        @(Get-AllMaintenanceWindows).Count | Should -Be 3
    }

    It 'reads the windows only of the collections that have settings, however many collections the site has (<Count>)' -ForEach @(@{ Count = 2000 }, @{ Count = 20000 }) {
        Mock Get-CMDeviceCollection { throw 'the per-collection cmdlet must not be used' } -ModuleName MaintWindowMgrCommon
        $global:Fx.Collections = @(1..$Count | ForEach-Object { [PSCustomObject]@{ CollectionID = "MCM$_"; Name = "C$_" } })
        $global:Fx.Settings = @(1..40 | ForEach-Object { [PSCustomObject]@{ CollectionID = "MCM$_" } })
        @(Get-AllMaintenanceWindows).Count | Should -Be 0
        Should -Invoke Invoke-CMWmiQuery -ModuleName MaintWindowMgrCommon -Times 2 -Exactly
        Should -Invoke Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -Times 40 -Exactly
        Should -Invoke Get-CMDeviceCollection -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }

    It 'lets a collection query failure reach the caller' {
        Mock Invoke-CMWmiQuery { throw 'not connected' } -ModuleName MaintWindowMgrCommon
        { Get-AllMaintenanceWindows } | Should -Throw '*not connected*'
    }

    It 'reports a window with a null duration as 0h 0m' {
        $global:Fx.Windows.MCM00001[0].Duration = $null
        (@(Get-AllMaintenanceWindows))[0].Duration | Should -Be '0h 0m'
    }

    It 'gives a note for a collection that fails for good and still lists the windows of the others' {
        $w = $global:Fx.Windows.MCM00001[0]
        $global:Fx.Collections = @([PSCustomObject]@{ CollectionID = 'MCM00001'; Name = 'A' }, [PSCustomObject]@{ CollectionID = 'MCM00002'; Name = 'B' })
        $global:Fx.Windows.MCM00002 = @($w)
        Mock Get-CMMaintenanceWindow { if ($CollectionId -eq 'MCM00001') { throw 'Invalid query' }; $global:Fx.Windows[$CollectionId] } -ModuleName MaintWindowMgrCommon
        $state = [hashtable]::Synchronized(@{ Notes = (New-Object System.Collections.ArrayList); Step = ''; Cancel = $false })
        $r = @(Get-AllMaintenanceWindows -State $state)
        $r.Count | Should -Be 1
        $r[0].CollectionID | Should -Be 'MCM00002'
        $state['Notes'].Count | Should -Be 2
        $state['Notes'][0] | Should -Match 'Maintenance windows of A \(MCM00001\) failed after 1 attempt'
        $state['Notes'][1] | Should -Match '1 of 2 collections could not be read'
    }

    It 'retries a transient fault of one collection and gives no note' {
        $global:Fx.Hit = 0
        Mock Get-CMMaintenanceWindow { $global:Fx.Hit++; if ($global:Fx.Hit -eq 1) { throw 'The operation has timed out.' }; $global:Fx.Windows[$CollectionId] } -ModuleName MaintWindowMgrCommon
        $state = [hashtable]::Synchronized(@{ Notes = (New-Object System.Collections.ArrayList); Step = ''; Cancel = $false })
        @(Get-AllMaintenanceWindows -State $state).Count | Should -Be 1
        $state['Notes'].Count | Should -Be 0
        $global:Fx.Hit | Should -Be 2
    }

    It 'shows the progress per collection and stops when the cancel flag is set' {
        $global:Fx.Collections = @(1..3 | ForEach-Object { [PSCustomObject]@{ CollectionID = "MCM0000$_"; Name = "C$_" } })
        $state = [hashtable]::Synchronized(@{ Notes = (New-Object System.Collections.ArrayList); Step = ''; Cancel = $false })
        $global:Fx.State = $state
        Mock Get-CMMaintenanceWindow { if ($CollectionId -eq 'MCM00002') { $global:Fx.State['Cancel'] = $true }; $null } -ModuleName MaintWindowMgrCommon
        { Get-AllMaintenanceWindows -State $state } | Should -Throw '*cancelled*'
        $state['Step'] | Should -Be 'Loading maintenance windows: collection 3 of 3' -Because 'the flag is read at the start of the next collection'
    }
}

Describe 'Get-CollectionMaintenanceWindows' {
    It 'returns the windows of the collection' {
        Mock Get-CMMaintenanceWindow { [PSCustomObject]@{ Name = 'W' } } -ModuleName MaintWindowMgrCommon
        (@(Get-CollectionMaintenanceWindows -CollectionId 'MCM00001'))[0].Name | Should -Be 'W'
        Should -Invoke Get-CMMaintenanceWindow -ModuleName MaintWindowMgrCommon -ParameterFilter { $CollectionId -eq 'MCM00001' }
    }

    It 'returns null and logs an error when the query fails' {
        Mock Get-CMMaintenanceWindow { throw 'denied' } -ModuleName MaintWindowMgrCommon
        Get-CollectionMaintenanceWindows -CollectionId 'MCM00001' | Should -BeNullOrEmpty
        Should -Invoke Write-Log -ModuleName MaintWindowMgrCommon -ParameterFilter { $Level -eq 'ERROR' } -Times 1 -Exactly
    }
}

Describe 'Get-DeviceCollectionSummary' {
    It 'returns id, name, member count and the built-in flag' {
        Mock Invoke-CMWmiQuery {
            [PSCustomObject]@{ CollectionID = 'SMS00001'; Name = 'All Systems'; MemberCount = 9 }
            [PSCustomObject]@{ CollectionID = 'MCM00001'; Name = 'Mine'; MemberCount = $null }
        } -ModuleName MaintWindowMgrCommon
        $r = @(Get-DeviceCollectionSummary)
        $r[0].IsBuiltIn | Should -BeTrue
        $r[1].IsBuiltIn | Should -BeFalse
        $r[1].MemberCount | Should -Be 0
    }

    It 'returns nothing when there are no collections' {
        Mock Invoke-CMWmiQuery { } -ModuleName MaintWindowMgrCommon
        @(Get-DeviceCollectionSummary).Count | Should -Be 0
    }

    It 'reads the summary of <Count> collections with one SELECT and no per-collection cmdlet' -ForEach @(@{ Count = 2000 }, @{ Count = 20000 }) {
        Mock Get-CMDeviceCollection { throw 'the per-collection cmdlet must not be used' } -ModuleName MaintWindowMgrCommon
        $global:Fx = $Count
        Mock Invoke-CMWmiQuery { 1..$global:Fx | ForEach-Object { [PSCustomObject]@{ CollectionID = "MCM$_"; Name = "C$_"; MemberCount = $_ } } } -ModuleName MaintWindowMgrCommon
        @(Get-DeviceCollectionSummary).Count | Should -Be $Count
        Should -Invoke Invoke-CMWmiQuery -ModuleName MaintWindowMgrCommon -Times 1 -Exactly -ParameterFilter { $Option -eq 'Fast' -and $Query -match '^SELECT CollectionID, Name, MemberCount FROM SMS_Collection WHERE CollectionType = 2$' }
        Should -Invoke Get-CMDeviceCollection -ModuleName MaintWindowMgrCommon -Times 0 -Exactly
    }
}

Describe 'Get-CollectionsWithoutWindows' {
    BeforeAll {
        $script:colls = @([PSCustomObject]@{ CollectionID = 'A' }, [PSCustomObject]@{ CollectionID = 'B' }, [PSCustomObject]@{ CollectionID = 'C' })
    }

    It 'returns the collections that have no window' {
        $r = @(Get-CollectionsWithoutWindows -AllCollections $script:colls -AllWindows @([PSCustomObject]@{ CollectionID = 'B' }, [PSCustomObject]@{ CollectionID = 'B' }))
        ($r.CollectionID -join ',') | Should -Be 'A,C'
    }

    It 'returns every collection when there is no window' {
        @(Get-CollectionsWithoutWindows -AllCollections $script:colls -AllWindows @()).Count | Should -Be 3
    }

    It 'returns nothing when there is no collection' {
        @(Get-CollectionsWithoutWindows -AllCollections @() -AllWindows @([PSCustomObject]@{ CollectionID = 'A' })).Count | Should -Be 0
    }

    It 'ignores a null window and a window without a collection id' {
        @(Get-CollectionsWithoutWindows -AllCollections $script:colls -AllWindows @($null, [PSCustomObject]@{ CollectionID = '' })).Count | Should -Be 3
    }

    It 'returns nothing for a null collection list' {
        @(Get-CollectionsWithoutWindows -AllCollections $null -AllWindows @()).Count | Should -Be 0
    }

    It 'returns nothing when every collection has a window' {
        @(Get-CollectionsWithoutWindows -AllCollections $script:colls -AllWindows @($script:colls)).Count | Should -Be 0
    }
}

Describe 'ConvertTo-HumanSchedule' {
    It 'writes <Case>' -ForEach @(
        @{ Case = 'a one-time window';      Rec = 1; Start = '2026-03-04T14:30:00'; Dur = 90;  Expected = 'One-time: 2026-03-04 2:30 PM (1h 30m)' }
        @{ Case = 'a daily window';         Rec = 2; Start = '2026-03-04T02:00:00'; Dur = 240; Expected = 'Daily at 2:00 AM (4h)' }
        @{ Case = 'a weekly window';        Rec = 3; Start = '2026-03-04T23:15:00'; Dur = 45;  Expected = 'Every Wednesday at 11:15 PM (0h 45m)' }
        @{ Case = 'a monthly weekday one';  Rec = 4; Start = '2026-03-10T03:00:00'; Dur = 180; Expected = 'Monthly (Tuesday) at 3:00 AM (3h)' }
        @{ Case = 'a monthly date one';     Rec = 5; Start = '2026-03-15T01:05:00'; Dur = 61;  Expected = 'Monthly (day 15) at 1:05 AM (1h 1m)' }
        @{ Case = 'an unknown recurrence';  Rec = 9; Start = '2026-03-15T12:00:00'; Dur = 60;  Expected = 'Schedule at 12:00 PM (1h)' }
        @{ Case = 'midnight';               Rec = 2; Start = '2026-03-15T00:00:00'; Dur = 60;  Expected = 'Daily at 12:00 AM (1h)' }
    ) {
        ConvertTo-HumanSchedule -Window ([PSCustomObject]@{ StartTime = [datetime]$Start; Duration = $Dur; RecurrenceType = $Rec }) | Should -Be $Expected
    }

    It 'shows ? for a window without a start time' -ForEach @(
        @{ Rec = 1; Expected = 'One-time: ? (2h)' }, @{ Rec = 2; Expected = 'Daily at ? (2h)' }, @{ Rec = 3; Expected = 'Every ? at ? (2h)' },
        @{ Rec = 4; Expected = 'Monthly (?) at ? (2h)' }, @{ Rec = 5; Expected = 'Monthly (day ?) at ? (2h)' }
    ) {
        ConvertTo-HumanSchedule -Window ([PSCustomObject]@{ StartTime = $null; Duration = 120; RecurrenceType = $Rec }) | Should -Be $Expected
    }
}

Describe 'Get-NextOccurrences' {
    It 'returns nothing for a window without a start time' {
        @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = $null; RecurrenceType = 2 })).Count | Should -Be 0
    }

    It 'returns nothing for an unknown recurrence' {
        @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = (Get-Date).AddDays(1); RecurrenceType = 99 })).Count | Should -Be 0
    }

    It 'returns a future one-time window and not a past one' {
        @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = (Get-Date).AddDays(2); RecurrenceType = 1 })).Count | Should -Be 1
        @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = (Get-Date).AddDays(-2); RecurrenceType = 1 })).Count | Should -Be 0
    }

    It 'recurrence <Rec> gives <Count> future dates, in order' -ForEach @(
        @{ Rec = 2; Count = 1 }, @{ Rec = 2; Count = 5 }, @{ Rec = 3; Count = 5 }, @{ Rec = 4; Count = 5 }, @{ Rec = 5; Count = 5 }, @{ Rec = 5; Count = 13 }
    ) {
        $now = Get-Date
        $r = @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = $now.AddDays(-100); RecurrenceType = $Rec }) -Count $Count)
        $r.Count | Should -Be $Count
        $r[0] | Should -BeGreaterThan $now
        for ($i = 1; $i -lt $r.Count; $i++) { $r[$i] | Should -BeGreaterThan $r[$i - 1] }
    }

    It 'keeps the time of day for daily and weekly windows' -ForEach @(@{ Rec = 2 }, @{ Rec = 3 }) {
        $start = (Get-Date).Date.AddDays(-30).AddHours(3).AddMinutes(17)
        $r = @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = $start; RecurrenceType = $Rec }) -Count 3)
        foreach ($d in $r) { $d.TimeOfDay | Should -Be $start.TimeOfDay }
    }

    It 'steps a weekly window by seven days and keeps the weekday' {
        $start = (Get-Date).AddDays(-20)
        $r = @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = $start; RecurrenceType = 3 }) -Count 4)
        foreach ($d in $r) { $d.DayOfWeek | Should -Be $start.DayOfWeek }
        ($r[1] - $r[0]).TotalDays | Should -Be 7
    }

    It 'keeps the weekday of a monthly weekday window' {
        $start = (Get-Date).AddMonths(-3)
        $r = @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = $start; RecurrenceType = 4 }) -Count 4)
        foreach ($d in $r) { $d.DayOfWeek | Should -Be $start.DayOfWeek }
    }

    It 'keeps the day of the month on the 31st across a short month' {
        Mock Get-Date { [datetime]'2027-02-15T12:00:00' } -ModuleName MaintWindowMgrCommon
        $r = @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = [datetime]'2027-01-31T03:00:00'; RecurrenceType = 5 }) -Count 4)
        ($r | ForEach-Object { $_.ToString('yyyy-MM-dd') }) -join ',' | Should -Be '2027-02-28,2027-03-31,2027-04-30,2027-05-31'
    }

    It 'returns no date when Count is 0' {
        @(Get-NextOccurrences -Window ([PSCustomObject]@{ StartTime = (Get-Date).AddDays(-3); RecurrenceType = 2 }) -Count 0).Count | Should -Be 0
    }
}
