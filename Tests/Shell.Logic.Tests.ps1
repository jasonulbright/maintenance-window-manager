#Requires -Modules Pester
# Logic of start-maintenancewindowmgr.ps1. The script cannot be dot-sourced (it opens
# the window), so each function is cut out of its syntax tree and defined here,
# with plain objects in place of the window controls.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Import-AppModule
    $script:ShellPath = Join-Path $script:AppRoot 'start-maintenancewindowmgr.ps1'
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ShellPath, [ref]$null, [ref]$null)
    $wanted = 'Get-MwmPreferences', 'Save-MwmPreferences', 'Get-WindowStatusGlyph', 'Get-CoverageGlyph', 'Get-StatusFilterValue', 'Get-ComboItemId',
        'Update-Filter', 'Set-StatusText', 'Sync-FooterSite', 'Update-StatusBarSummary', 'Get-ScheduleRecurrenceTypeInt', 'Get-MonthlyPreviewDate', 'Get-PreviewStartDateTime', 'Get-MonthlyPreviewOccurrences'
    foreach ($n in $wanted) {
        $def = $script:Ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
        if (-not $def) { throw "function $n not found in the script" }
        . ([scriptblock]::Create($def.Extent.Text))
    }
}

Describe 'Glyphs' {
    It 'Get-WindowStatusGlyph gives a check for an enabled window, a dot row for a disabled one, and nothing for null' {
        [int](Get-WindowStatusGlyph -Window ([PSCustomObject]@{ IsEnabled = $true })) | Should -Be 0x2713
        [int](Get-WindowStatusGlyph -Window ([PSCustomObject]@{ IsEnabled = $false })) | Should -Be 0x22EF
        Get-WindowStatusGlyph -Window $null | Should -Be ''
    }

    It 'Get-CoverageGlyph gives a warning for no window, a check otherwise, and nothing for null' {
        [int](Get-CoverageGlyph -Row ([PSCustomObject]@{ WindowCount = 0 })) | Should -Be 0x26A0
        [int](Get-CoverageGlyph -Row ([PSCustomObject]@{ WindowCount = 3 })) | Should -Be 0x2713
        [int](Get-CoverageGlyph -Row ([PSCustomObject]@{ WindowCount = $null })) | Should -Be 0x26A0
        Get-CoverageGlyph -Row $null | Should -Be ''
    }
}

Describe 'Get-ScheduleRecurrenceTypeInt' {
    It 'maps <Name> to <Value>' -ForEach @(
        @{ Name = 'One-time'; Value = 1 }, @{ Name = 'Daily'; Value = 2 }, @{ Name = 'Weekly'; Value = 3 }, @{ Name = 'MonthlyByWeekday'; Value = 4 },
        @{ Name = 'MonthlyByDate'; Value = 5 }, @{ Name = 'PatchTuesday'; Value = 4 }, @{ Name = 'Unknown'; Value = 3 }, @{ Name = ''; Value = 3 }
    ) {
        Get-ScheduleRecurrenceTypeInt -Recurrence $Name | Should -Be $Value
    }
}

Describe 'Get-ComboItemId' {
    It 'gives the stored value in Tag, and the text when the entry has no Tag' {
        Add-Type -AssemblyName PresentationFramework
        $tagged = New-Object System.Windows.Controls.ComboBoxItem
        $tagged.Content = 'Software Updates Only'
        $tagged.Tag = 'SoftwareUpdatesOnly'
        Get-ComboItemId $tagged | Should -Be 'SoftwareUpdatesOnly'
        $plain = New-Object System.Windows.Controls.ComboBoxItem
        $plain.Content = 'Weekly'
        Get-ComboItemId $plain | Should -Be 'Weekly'
        Get-ComboItemId $null | Should -Be ''
    }

    It 'keeps every stored value of a drop-down entry a value that the module accepts' {
        $texts = @($script:Ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.StringConstantExpressionAst] -or $x -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true) |
                Where-Object { $_.Value -like '*<ComboBoxItem*' } | ForEach-Object { $_.Value })
        $texts.Count | Should -BeGreaterOrEqual 3
        $tags = @()
        foreach ($t in $texts) { foreach ($m in [regex]::Matches($t, '<ComboBoxItem Content="([^"]*)" Tag="([^"]*)"')) { $tags += $m.Groups[2].Value } }
        $windowTypes = @((Get-Command New-ManagedMaintenanceWindow).Parameters['ApplyTo'].Attributes | Where-Object { $_ -is [System.Management.Automation.ValidateSetAttribute] } | ForEach-Object { $_.ValidValues })
        $recurrences = @((Get-Command New-WindowSchedule).Parameters['RecurrenceType'].Attributes | Where-Object { $_ -is [System.Management.Automation.ValidateSetAttribute] } | ForEach-Object { $_.ValidValues }) + 'PatchTuesday'
        $windowTypes.Count | Should -Be 3
        @($tags | Where-Object { $_ -in 'SoftwareUpdatesOnly', 'TaskSequencesOnly' }).Count | Should -Be 4
        @($tags | Where-Object { $_ -notin $windowTypes -and $_ -notin $recurrences }) | Should -BeNullOrEmpty
        foreach ($tag in @($tags | Where-Object { $_ -in $recurrences })) { Get-ScheduleRecurrenceTypeInt -Recurrence $tag | Should -BeIn 4, 5 }
    }
}

Describe 'Get-StatusFilterValue' {
    It 'returns All when nothing is selected, the item content for a combo box item, and a string as it is' {
        Add-Type -AssemblyName PresentationFramework
        $cboStatusFilter = [PSCustomObject]@{ SelectedItem = $null }
        Get-StatusFilterValue | Should -Be 'All'
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = 'Enabled Only'
        $cboStatusFilter = [PSCustomObject]@{ SelectedItem = $item }
        Get-StatusFilterValue | Should -Be 'Enabled Only'
        $cboStatusFilter = [PSCustomObject]@{ SelectedItem = 'Disabled Only' }
        Get-StatusFilterValue | Should -Be 'Disabled Only'
    }
}

Describe 'Update-Filter' {
    BeforeEach {
        $script:ActiveView = 'Windows'
        $txtFilter = [PSCustomObject]@{ Text = '' }
        $cboStatusFilter = [PSCustomObject]@{ SelectedItem = 'All' }
        $gridWindows = [PSCustomObject]@{ ItemsSource = $null }
        $gridCoverage = [PSCustomObject]@{ ItemsSource = $null }
        $gridTemplates = [PSCustomObject]@{ ItemsSource = $null }
        $script:AllWindows = @(
            [PSCustomObject]@{ CollectionName = 'Servers'; WindowName = 'Night'; IsEnabled = $true;  Type = 'Software Updates' },
            [PSCustomObject]@{ CollectionName = 'Lab';     WindowName = 'Off';   IsEnabled = $false; Type = 'General' },
            [PSCustomObject]@{ CollectionName = 'Imaging'; WindowName = 'OSD';   IsEnabled = $true;  Type = 'Task Sequences' },
            [PSCustomObject]@{ CollectionName = $null;     WindowName = $null;   IsEnabled = $true;  Type = 'General' })
        $script:CoverageRows = @(
            [PSCustomObject]@{ Name = 'Servers'; CollectionID = 'MCM00001'; WindowCount = 2; IsBuiltIn = $false },
            [PSCustomObject]@{ Name = 'All Systems'; CollectionID = 'SMS00001'; WindowCount = 0; IsBuiltIn = $true },
            [PSCustomObject]@{ Name = 'Lab'; CollectionID = 'MCM00002'; WindowCount = 0; IsBuiltIn = $false })
        $script:Templates = @([PSCustomObject]@{ Name = 'Patch Tuesday' }, [PSCustomObject]@{ Name = 'Weekend' })
    }

    It 'Windows view: text "<Text>" and filter "<Filter>" show <Expected>' -ForEach @(
        @{ Text = '';        Filter = 'All';                 Expected = 'Night,Off,OSD,' }
        @{ Text = 'SERVERS'; Filter = 'All';                 Expected = 'Night' }
        @{ Text = ' osd ';   Filter = 'All';                 Expected = 'OSD' }
        @{ Text = 'zzz';     Filter = 'All';                 Expected = '' }
        @{ Text = '';        Filter = 'Enabled Only';        Expected = 'Night,OSD,' }
        @{ Text = '';        Filter = 'Disabled Only';       Expected = 'Off' }
        @{ Text = '';        Filter = 'Software Updates Only'; Expected = 'Night' }
        @{ Text = '';        Filter = 'Task Sequences Only';  Expected = 'OSD' }
        @{ Text = 'lab';     Filter = 'Disabled Only';       Expected = 'Off' }
        @{ Text = '';        Filter = 'Other';               Expected = 'Night,Off,OSD,' }
    ) {
        $txtFilter.Text = $Text
        $cboStatusFilter.SelectedItem = $Filter
        Update-Filter
        (@($gridWindows.ItemsSource) | ForEach-Object WindowName) -join ',' | Should -Be $Expected
    }

    It 'Coverage view: text "<Text>" and filter "<Filter>" show <Expected>' -ForEach @(
        @{ Text = '';         Filter = 'All';             Expected = 'MCM00001,SMS00001,MCM00002' }
        @{ Text = 'sms';      Filter = 'All';             Expected = 'SMS00001' }
        @{ Text = 'lab';      Filter = 'All';             Expected = 'MCM00002' }
        @{ Text = '';         Filter = 'Without Windows'; Expected = 'SMS00001,MCM00002' }
        @{ Text = '';         Filter = 'With Windows';    Expected = 'MCM00001' }
        @{ Text = '';         Filter = 'Custom Only';     Expected = 'MCM00001,MCM00002' }
        @{ Text = '';         Filter = 'Built-in Only';   Expected = 'SMS00001' }
        @{ Text = 'mcm';      Filter = 'Without Windows'; Expected = 'MCM00002' }
    ) {
        $script:ActiveView = 'Coverage'
        $txtFilter.Text = $Text
        $cboStatusFilter.SelectedItem = $Filter
        Update-Filter
        (@($gridCoverage.ItemsSource) | ForEach-Object CollectionID) -join ',' | Should -Be $Expected
    }

    It 'Templates view: text "<Text>" shows <Count> templates' -ForEach @(@{ Text = ''; Count = 2 }, @{ Text = 'patch'; Count = 1 }, @{ Text = 'END'; Count = 1 }, @{ Text = 'x'; Count = 0 }) {
        $script:ActiveView = 'Templates'
        $txtFilter.Text = $Text
        Update-Filter
        @($gridTemplates.ItemsSource).Count | Should -Be $Count
    }

    It 'treats the filter text <Text> as plain text' -ForEach @(@{ Text = '.*' }, @{ Text = '[' }, @{ Text = '(' }, @{ Text = '%' }, @{ Text = "'" }) {
        $txtFilter.Text = $Text
        { Update-Filter } | Should -Not -Throw
        @($gridWindows.ItemsSource).Count | Should -Be 0
    }
}

Describe 'Update-StatusBarSummary' {
    BeforeEach {
        function Set-StatusText { param([string]$Text) $script:StatusText = $Text }
        $global:Prefs = @{ SiteCode = 'MCM'; SMSProvider = 'cm01' }
        $script:IsConnectedFromBg = $false
        $script:Collections = @(); $script:RawWindows = @(); $script:Templates = @(); $script:LastRefreshTime = $null
        $script:StatusText = $null
    }

    AfterAll { Remove-Variable -Name Prefs -Scope Global -ErrorAction SilentlyContinue }

    It 'says what to do when <Case>' -ForEach @(
        @{ Case = 'the site code is missing'; Site = ''; Provider = 'cm01'; Expected = 'Open Options to configure site code and SMS Provider' }
        @{ Case = 'the provider is missing'; Site = 'MCM'; Provider = ''; Expected = 'Open Options to configure site code and SMS Provider' }
        @{ Case = 'both are set'; Site = 'MCM'; Provider = 'cm01'; Expected = 'Ready. Select Refresh.' }
    ) {
        $global:Prefs = @{ SiteCode = $Site; SMSProvider = $Provider }
        Update-StatusBarSummary
        $script:StatusText | Should -Be $Expected
    }

    It 'sends the saved site code and SMS Provider to the footer' {
        $script:FooterArgs = $null
        function Update-SuiteFooter { param($Window, [string]$SiteCode, [string]$SiteServer) $script:FooterArgs = @{ Window = $Window; SiteCode = $SiteCode; SiteServer = $SiteServer } }
        $window = [pscustomobject]@{ Name = 'w' }
        Sync-FooterSite
        $script:FooterArgs.Window.Name | Should -Be 'w'
        $script:FooterArgs.SiteCode | Should -Be 'MCM'
        $script:FooterArgs.SiteServer | Should -Be 'cm01'
    }

    It 'shows the counts and the refresh time when connected' {
        $script:IsConnectedFromBg = $true
        $script:Collections = @(1, 2); $script:RawWindows = @(1, 2, 3); $script:Templates = @(1)
        $script:LastRefreshTime = [datetime]'2026-11-06T07:06:05'
        Update-StatusBarSummary
        $script:StatusText | Should -Be 'Connected to MCM   |   2 collections   |   3 windows   |   1 templates   |   last refresh 07:06:05'
    }
}

Describe 'Preferences file' {
    BeforeEach { $global:PrefsPath = Join-Path $TestDrive ('prefs-{0}.json' -f [guid]::NewGuid().ToString('N')) }
    AfterAll { Remove-Variable -Name PrefsPath -Scope Global -ErrorAction SilentlyContinue }

    It 'gives the defaults on first run' {
        $p = Get-MwmPreferences
        $p.DarkMode | Should -BeTrue
        $p.SiteCode | Should -Be ''
        $p.SMSProvider | Should -Be ''
    }

    It 'gives the defaults for a <Case> file' -ForEach @(@{ Case = 'corrupt'; Content = '{ not json' }, @{ Case = 'empty'; Content = '' }, @{ Case = 'array'; Content = '[1,2,3]' }) {
        Set-Content -LiteralPath $global:PrefsPath -Value $Content
        (Get-MwmPreferences).SiteCode | Should -Be ''
    }

    It 'ignores a key it does not know' {
        Set-Content -LiteralPath $global:PrefsPath -Value '{ "SiteCode": "MCM", "Evil": "x" }'
        $p = Get-MwmPreferences
        $p.SiteCode | Should -Be 'MCM'
        $p.ContainsKey('Evil') | Should -BeFalse
    }

    It 'round-trips the value <Value>' -ForEach @(@{ Value = 'MCM' }, @{ Value = ('' + [char]0x00DC + 'n' + [char]0x00EF + '-' + [char]0x65E5 + [char]0x672C) }, @{ Value = 'a "q" \ b' }, @{ Value = ('x' * 5000) }) {
        Save-MwmPreferences -Prefs @{ DarkMode = $false; SiteCode = $Value; SMSProvider = 'cm01' }
        $p = Get-MwmPreferences
        $p.SiteCode | Should -Be $Value
        $p.DarkMode | Should -BeFalse
    }

    It 'does not throw when the file cannot be written' {
        $global:PrefsPath = Join-Path $TestDrive 'dir-in-the-way'
        New-Item -ItemType Directory -Path $global:PrefsPath | Out-Null
        { Save-MwmPreferences -Prefs @{ DarkMode = $true; SiteCode = 'X'; SMSProvider = '' } } | Should -Not -Throw
    }

    It 'writes a warning to the log when the settings are not saved' {
        Mock Write-Log { }
        $global:PrefsPath = Join-Path $TestDrive 'warn-save'
        New-Item -ItemType Directory -Path $global:PrefsPath | Out-Null
        Save-MwmPreferences -Prefs @{ DarkMode = $true; SiteCode = 'X'; SMSProvider = '' }
        Should -Invoke Write-Log -Times 1 -Exactly -ParameterFilter { $Level -eq 'WARN' }
    }

    It 'writes no warning when the settings are saved' {
        Mock Write-Log { }
        $global:PrefsPath = Join-Path $TestDrive 'warn-save-ok\prefs.json'
        Save-MwmPreferences -Prefs @{ DarkMode = $true; SiteCode = 'X'; SMSProvider = '' }
        Should -Invoke Write-Log -Times 0 -Exactly
    }
}

Describe 'Script contract' {
    It 'calls only commands that exist' {
        $own = @($script:Ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object Name)
        $called = @($script:Ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] }, $true) |
                ForEach-Object { $_.GetCommandName() } | Where-Object { $_ } | Sort-Object -Unique)
        Import-Module (Join-Path $script:AppRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking -ErrorAction SilentlyContinue
        $missing = @($called | Where-Object { $_ -notin $own -and -not (Get-Command $_ -ErrorAction SilentlyContinue) })
        $missing | Where-Object { $_ -notmatch '^(Get|Set|New|Remove|Start|Invoke|Add|Copy|Convert)-CM' } | Should -BeNullOrEmpty
    }
}

Describe 'Get-PreviewStartDateTime' {
    BeforeAll {
        function New-State { param($Recurrence, $Dow = 'Tuesday', $Wo = 'Second', $Dom = 1) @{ Recurrence = $Recurrence; StartDate = [datetime]'2026-11-07'; Hour = 2; Minute = 30; DayOfWeek = $Dow; WeekOrder = $Wo; DayOfMonth = $Dom } }
    }

    It 'moves a weekly schedule to the selected day of week, not the weekday of the start date' {
        # 2026-11-07 is a Saturday. The editor shows Tuesday.
        (Get-PreviewStartDateTime -State (New-State 'Weekly' 'Tuesday')).ToString('yyyy-MM-dd ddd HH:mm') | Should -Be '2026-11-10 Tue 02:30'
    }

    It 'keeps the start date when it already has the selected day of week' {
        (Get-PreviewStartDateTime -State (New-State 'Weekly' 'Saturday')).ToString('yyyy-MM-dd') | Should -Be '2026-11-07'
    }

    It 'uses the selected day of the month for a monthly by date schedule' {
        (Get-PreviewStartDateTime -State (New-State 'MonthlyByDate' -Dom 15)).ToString('yyyy-MM-dd') | Should -Be '2026-11-15'
    }

    It 'cuts the day of the month to the last day of a short month' {
        (Get-PreviewStartDateTime -State (New-State 'MonthlyByDate' -Dom 31)).ToString('yyyy-MM-dd') | Should -Be '2026-11-30'
    }

    It 'uses the selected week order and day of week for a monthly by weekday schedule' {
        (Get-PreviewStartDateTime -State (New-State 'MonthlyByWeekday' 'Tuesday' 'Second')).ToString('yyyy-MM-dd') | Should -Be '2026-11-10'
        (Get-PreviewStartDateTime -State (New-State 'MonthlyByWeekday' 'Friday' 'Last')).ToString('yyyy-MM-dd') | Should -Be '2026-11-27'
    }

    It 'leaves a daily schedule on the start date' {
        (Get-PreviewStartDateTime -State (New-State 'Daily')).ToString('yyyy-MM-dd HH:mm') | Should -Be '2026-11-07 02:30'
    }
}

Describe 'Monthly preview' {
    BeforeAll {
        function New-State { param($Recurrence, $Dow = 'Tuesday', $Wo = 'Second', $Dom = 1, $Start = '2026-11-07') @{ Recurrence = $Recurrence; StartDate = [datetime]$Start; Hour = 2; Minute = 30; DayOfWeek = $Dow; WeekOrder = $Wo; DayOfMonth = $Dom } }
    }

    It 'finds the fifth Sunday of November 2026 for the week order Last' {
        (Get-PreviewStartDateTime -State (New-State 'MonthlyByWeekday' 'Sunday' 'Last')).ToString('yyyy-MM-dd') | Should -Be '2026-11-29'
    }

    It 'keeps the week order Last in every month, not the week of the start date' {
        $dates = @(Get-MonthlyPreviewOccurrences -State (New-State 'MonthlyByWeekday' 'Friday' 'Last') -Count 3 -Now ([datetime]'2026-11-01')) | ForEach-Object { $_.ToString('yyyy-MM-dd') }
        $dates -join ',' | Should -Be '2026-11-27,2026-12-25,2027-01-29'
    }

    It 'keeps the selected day of the month in every month and cuts it only for a short month' {
        $dates = @(Get-MonthlyPreviewOccurrences -State (New-State 'MonthlyByDate' -Dom 31) -Count 4 -Now ([datetime]'2026-11-01')) | ForEach-Object { $_.ToString('yyyy-MM-dd') }
        $dates -join ',' | Should -Be '2026-11-30,2026-12-31,2027-01-31,2027-02-28'
    }

    It 'reads day 0 as the last day of the month' {
        (Get-PreviewStartDateTime -State (New-State 'MonthlyByDate' -Dom 0)).ToString('yyyy-MM-dd') | Should -Be '2026-11-30'
    }

    It 'skips dates at or before the current time, as the preview of the editor does' {
        # Today is 2026-11-10. The start is 2026-11-20 and the day is 5. The first date is 2026-12-05.
        $dates = @(Get-MonthlyPreviewOccurrences -State (New-State 'MonthlyByDate' -Dom 5 -Start '2026-11-20') -Count 1 -Now ([datetime]'2026-11-10')) | ForEach-Object { $_.ToString('yyyy-MM-dd') }
        $dates -join ',' | Should -Be '2026-12-05'
    }
}
