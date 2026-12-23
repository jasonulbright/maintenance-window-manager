#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Guard (Q-143): after Cancel, only the real result says what changed. The test runs the helper and the button handlers
# of the start script with stand-ins. It opens no window and needs no site.

BeforeAll {
    $script:SoRoot = Split-Path -Parent $PSScriptRoot
    $script:SoShell = (Get-ChildItem -LiteralPath $script:SoRoot -Filter 'start-*.ps1' | Select-Object -First 1).FullName
    $script:SoAst = [System.Management.Automation.Language.Parser]::ParseFile($script:SoShell, [ref]$null, [ref]$null)

    function Get-ShellFunction {
        param([string]$Name)
        $fn = $script:SoAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true)
        if (-not $fn) { throw "Function $Name not found" }
        return $fn
    }
    function Get-ClickHandler {
        param($Within, [string]$Button)
        $found = @($Within.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                    $n.Member.Extent.Text -eq 'Add_Click' -and $n.Expression.Extent.Text -eq ('$' + $Button) }, $true))
        if ($found.Count -ne 1) { throw "Expected one click handler of $Button, found $($found.Count)" }
        $body = $found[0].Arguments[0].ScriptBlock.Extent.Text
        return [scriptblock]::Create($body.Substring(1, $body.Length - 2))
    }
    function Add-LogLine { param($Message) $script:SoLog.Add([string]$Message) }
    Set-Item -Path 'function:Write-Log' -Value { param($Message, $Level, [switch]$Quiet) $null = $Message, $Level, $Quiet }
    function Invoke-Refresh { $script:SoRefreshed++ }
    function Show-ConfirmDialog { param($Title, $Message, $Owner) $null = $Title, $Message, $Owner; return $true }
    function Show-ThemedMessage { param($Owner, $Title, $Message, $Buttons, $Icon) $null = $Owner, $Message, $Buttons, $Icon; $script:SoMessages.Add([string]$Title) }
}

Describe 'The shared line after a late Cancel states no change' {
    BeforeEach { $script:SoLog = New-Object System.Collections.Generic.List[string] }

    It 'says only that the call was not stopped, for the result <Result>' -ForEach @(
        @{ Result = $false }, @{ Result = @{ Ok = $false; Message = 'Rename failed.' } }, @{ Result = $null }
    ) {
        . ([scriptblock]::Create((Get-ShellFunction -Name 'Invoke-SiteAction').Extent.Text))
        function Invoke-SuiteUiWork {
            param($Owner, $Runspace, $Title, $Message, $ScriptBlock, $ArgumentList, [switch]$ReadOnly, $SiteCode, $SMSProvider)
            $null = $Owner, $Runspace, $Title, $Message, $ScriptBlock, $ArgumentList, $ReadOnly, $SiteCode, $SMSProvider
            [pscustomobject]@{ Result = $script:SoResult; Error = $null; CancelRequested = $true; Abandoned = $false; State = @{} }
        }
        $script:SoResult = $Result
        $script:SiteActionRunspace = [pscustomobject]@{ RunspaceStateInfo = [pscustomobject]@{ State = 'Opened' } }
        $global:Prefs = @{ SiteCode = 'XYZ'; SMSProvider = 'provider.example' }
        $window = $null
        [void](Invoke-SiteAction -Title 'Change' -Message 'Working...' -ScriptBlock { })
        $script:SoLog.Count | Should -Be 1
        $script:SoLog[0] | Should -Be 'Change: Cancel was selected after the call to the site started. The call was not stopped.'
    }
}

Describe 'Remove and toggle of a window state the real result' {
    BeforeEach {
        $script:SoLog = New-Object System.Collections.Generic.List[string]
        $script:SoRefreshed = 0
        $script:IsConnectedFromBg = $true
    }

    It '<Button> says that nothing changed when the result is false' -ForEach @(
        @{ Button = 'btnRemoveWindow'; Failed = 'was not removed'; Done = 'Removed window' }
        @{ Button = 'btnToggleEnabled'; Failed = 'was not changed'; Done = 'Toggled' }
    ) {
        function Invoke-SiteAction { param($Title, $Message, $ArgumentList, $ScriptBlock) $null = $Title, $Message, $ArgumentList, $ScriptBlock; return $script:SoResult }
        $gridWindows = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ WindowName = 'Night'; CollectionName = 'Pilot'; CollectionID = 'XYZ00001'; ScheduleId = 'ID-7'; IsEnabled = $true } }
        $window = $null
        $handler = Get-ClickHandler -Within $script:SoAst -Button $Button
        $script:SoResult = $false
        & $handler
        $script:SoLog.Count | Should -Be 1
        $script:SoLog[0] | Should -Match $Failed
        $script:SoLog[0] | Should -Not -Match $Done
        $script:SoLog.Clear()
        $script:SoResult = $true
        & $handler
        $script:SoLog[0] | Should -Match $Done
    }

    It '<Button> sends the ScheduleId of the selected row to the site, not the name' -ForEach @(@{ Button = 'btnRemoveWindow' }, @{ Button = 'btnToggleEnabled' }) {
        function Invoke-SiteAction { param($Title, $Message, $ArgumentList, $ScriptBlock) $null = $Title, $Message, $ScriptBlock; $script:SoArgs = @($ArgumentList); return $true }
        $gridWindows = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ WindowName = 'Night'; CollectionName = 'Pilot'; CollectionID = 'XYZ00001'; ScheduleId = 'ID-7'; IsEnabled = $true } }
        $window = $null
        $script:SoArgs = @()
        & (Get-ClickHandler -Within $script:SoAst -Button $Button)
        $script:SoArgs[0] | Should -Be 'XYZ00001'
        $script:SoArgs[1] | Should -Be 'ID-7'
        $script:SoArgs | Should -Not -Contain 'Night'
    }

    It '<Button> refuses a row without a ScheduleId and does not call the site' -ForEach @(@{ Button = 'btnRemoveWindow' }, @{ Button = 'btnToggleEnabled' }) {
        function Invoke-SiteAction { param($Title, $Message, $ArgumentList, $ScriptBlock) $null = $Title, $Message, $ArgumentList, $ScriptBlock; $script:SoCalled = $true; return $true }
        $gridWindows = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ WindowName = 'Night'; CollectionName = 'Pilot'; CollectionID = 'XYZ00001'; IsEnabled = $true } }
        $window = $null
        $script:SoCalled = $false
        & (Get-ClickHandler -Within $script:SoAst -Button $Button)
        $script:SoCalled | Should -BeFalse
        $script:SoLog[0] | Should -Match 'has no ScheduleId'
    }

    It 'the Remove confirm dialog shows the count of windows that it removes' {
        function Show-ConfirmDialog { param($Title, $Message, $Owner) $null = $Title, $Owner; $script:SoConfirm = [string]$Message; return $false }
        function Invoke-SiteAction { param($Title, $Message, $ArgumentList, $ScriptBlock) $null = $Title, $Message, $ArgumentList, $ScriptBlock; $script:SoCalled = $true; return $true }
        $gridWindows = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ WindowName = 'Night'; CollectionName = 'Pilot'; CollectionID = 'XYZ00001'; ScheduleId = 'ID-7'; IsEnabled = $true } }
        $window = $null
        $script:SoCalled = $false
        & (Get-ClickHandler -Within $script:SoAst -Button 'btnRemoveWindow')
        $script:SoConfirm | Should -Match 'delete 1 maintenance window from Pilot'
        $script:SoConfirm | Should -Match 'ID-7'
        $script:SoCalled | Should -BeFalse
    }

    It 'the Remove confirm dialog counts the windows with the same name and warns when there are two' {
        function Show-ConfirmDialog { param($Title, $Message, $Owner) $null = $Title, $Owner; $script:SoConfirm = [string]$Message; return $false }
        function Invoke-SiteAction { param($Title, $Message, $ArgumentList, $ScriptBlock) $null = $Title, $Message, $ArgumentList, $ScriptBlock; return $true }
        $row = [pscustomobject]@{ WindowName = 'Night'; CollectionName = 'Pilot'; CollectionID = 'XYZ00001'; ScheduleId = 'ID-7'; IsEnabled = $true }
        $gridWindows = [pscustomobject]@{ SelectedItem = $row }
        $script:AllWindows = @($row,
            [pscustomobject]@{ WindowName = 'night'; CollectionName = 'Pilot'; CollectionID = 'XYZ00001'; ScheduleId = 'ID-8' },
            [pscustomobject]@{ WindowName = 'Night'; CollectionName = 'Other'; CollectionID = 'XYZ00002'; ScheduleId = 'ID-9' })
        $window = $null
        & (Get-ClickHandler -Within $script:SoAst -Button 'btnRemoveWindow')
        $script:SoConfirm | Should -Match 'Windows with this name on this collection: 2'
        $script:SoConfirm | Should -Match 'Warning: more than one window has this name'
        $script:AllWindows = @($row)
        & (Get-ClickHandler -Within $script:SoAst -Button 'btnRemoveWindow')
        $script:SoConfirm | Should -Match 'Windows with this name on this collection: 1'
        $script:SoConfirm | Should -Not -Match 'Warning'
        $script:AllWindows = @()
    }

    It 'the Toggle button asks for no confirmation' {
        function Show-ConfirmDialog { param($Title, $Message, $Owner) $null = $Title, $Message, $Owner; $script:SoAsked = $true; return $true }
        function Invoke-SiteAction { param($Title, $Message, $ArgumentList, $ScriptBlock) $null = $Title, $Message, $ArgumentList, $ScriptBlock; return $true }
        $gridWindows = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ WindowName = 'Night'; CollectionName = 'Pilot'; CollectionID = 'XYZ00001'; ScheduleId = 'ID-7'; IsEnabled = $true } }
        $window = $null
        $script:SoAsked = $false
        & (Get-ClickHandler -Within $script:SoAst -Button 'btnToggleEnabled')
        $script:SoAsked | Should -BeFalse
    }
}

Describe 'Apply Template says cancelled only when Cancel stopped the run' {
    BeforeAll {
        function Invoke-ApplyHandler {
            param($Rows, [bool]$CancelStopped)
            $script:SoLog = New-Object System.Collections.Generic.List[string]
            $script:SoMessages = New-Object System.Collections.Generic.List[string]
            $script:SoApplied = @{ Rows = $Rows; CancelStopped = $CancelStopped }
            function Invoke-SiteAction { param($Owner, $Title, $Message, $ArgumentList, $ScriptBlock) $null = $Owner, $Title, $Message, $ArgumentList, $ScriptBlock; return $script:SoApplied }
            $cboApplyTemplate = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ Name = 'Night' } }
            $script:ApplyTargets = @([pscustomobject]@{ Name = 'One'; CollectionID = 'XYZ00001' }, [pscustomobject]@{ Name = 'Two'; CollectionID = 'XYZ00002' })
            $txtApplyWindowName = [pscustomobject]@{ Text = '' }
            $dlg = [pscustomobject]@{ DialogResult = $null }
            $dlg | Add-Member -MemberType ScriptMethod -Name Close -Value { }
            $window = $null
            & (Get-ClickHandler -Within (Get-ShellFunction -Name 'Show-ApplyTemplateDialog') -Button 'btnOk')
        }
    }

    It 'reports a failure, not a cancel, when no schedule could be made' {
        Invoke-ApplyHandler -Rows @() -CancelStopped $false
        $script:SoMessages -join '|' | Should -Be 'Apply Template Failed'
        $script:SoLog -join '|' | Should -Not -Match 'cancel'
        $script:SoLog -join '|' | Should -Match 'no window was created on 2 collection\(s\): One, Two'
        $script:SoLog -join '|' | Should -Match '0 succeeded, 2 failed'
    }

    It 'reports a cancel with the collections that have no window' {
        Invoke-ApplyHandler -Rows @([pscustomobject]@{ CollectionID = 'XYZ00001'; CollectionName = 'One'; Success = $true; Error = '' }) -CancelStopped $true
        $script:SoMessages -join '|' | Should -Be 'Apply Template Cancelled'
        $script:SoLog -join '|' | Should -Match 'cancelled: no window was created on 1 collection\(s\): Two'
        $script:SoLog -join '|' | Should -Match '1 succeeded, 0 failed'
    }

    It 'reports a skipped collection as skipped and not as failed' {
        Invoke-ApplyHandler -Rows @(
            [pscustomobject]@{ CollectionID = 'XYZ00001'; CollectionName = 'One'; Success = $true; Skipped = $false; Error = '' }
            [pscustomobject]@{ CollectionID = 'XYZ00002'; CollectionName = 'Two'; Success = $false; Skipped = $true; Error = 'Skipped, a window with this name exists' }) -CancelStopped $false
        $script:SoMessages.Count | Should -Be 0
        $script:SoLog -join '|' | Should -Match '1 succeeded, 0 failed'
        $script:SoLog -join '|' | Should -Match '1 skipped, a window with this name exists'
        $script:SoLog -join '|' | Should -Match 'skipped on Two'
        $script:SoLog -join '|' | Should -Not -Match 'failed on'
    }

    It 'shows no message when every collection has its window' {
        Invoke-ApplyHandler -Rows @(
            [pscustomobject]@{ CollectionID = 'XYZ00001'; CollectionName = 'One'; Success = $true; Error = '' }
            [pscustomobject]@{ CollectionID = 'XYZ00002'; CollectionName = 'Two'; Success = $true; Error = '' }) -CancelStopped $false
        $script:SoMessages.Count | Should -Be 0
        $script:SoLog -join '|' | Should -Match '2 succeeded, 0 failed'
    }
}
