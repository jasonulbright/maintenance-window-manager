#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Guard tests for the theme rules. They parse the files and create no WPF control, so they run on
# Windows PowerShell 5.1 and PowerShell 7 and open no window.
#   (a) Every blue background in XAML and PowerShell has a white foreground.
#   (b) No font size, weight, style or text decoration depends on the theme.
#   (c) No banned word is in a tooltip, a UI string, the README or the user guide.
#   (d) The site code and SMS Provider titles are bold 14 pt, the values are not.
#   (e) Every button takes the shared themed style, and no style holds a color literal.
#   (f) No raw exception text reaches the UI.
#   (g) Titles, headers and labels are in Title Case (D-12).

BeforeDiscovery {
    . "$PSScriptRoot\ThemeGuardHelpers.ps1"
    $script:PsFilesD = @(
        'start-maintenancewindowmgr.ps1', 'Module\MaintWindowMgrCommon.psm1', 'Lib\SuiteCommon\SuiteCommon.psm1'
    ) | ForEach-Object { @{ Name = $_; Path = (Join-Path $script:RepoRoot $_) } }
    $script:XamlDocsD = @(Get-XamlDocument)
}

BeforeAll {
    . "$PSScriptRoot\ThemeGuardHelpers.ps1"
    $script:XamlDocs = @(Get-XamlDocument)
    $script:ShellName = 'start-maintenancewindowmgr.ps1'
}

Describe 'Blue backgrounds have white text (a)' {
    It 'finds the XAML of the main window, the four dialogs and the schedule editor' {
        $script:XamlDocs.Count | Should -BeGreaterOrEqual 6
        @($script:XamlDocs | Where-Object { $_.Source -eq 'MainWindow.xaml' }).Count | Should -Be 1
        @($script:XamlDocs | Where-Object { $_.Source -like "$($script:ShellName) here-string*" }).Count | Should -BeGreaterOrEqual 5
    }

    It 'sets a white foreground on every blue background in <_.Source>' -ForEach $script:XamlDocsD {
        $bad = @(Get-BlueWithoutWhite -Text $_.Text -Source $_.Source)
        $bad | Should -BeNullOrEmpty
    }

    It 'recognizes blue and white brushes' {
        Test-BlueBrush '{DynamicResource MahApps.Brushes.Accent}' | Should -BeTrue
        Test-BlueBrush '{DynamicResource MahApps.Colors.AccentBase}' | Should -BeTrue
        Test-BlueBrush '#0078D4' | Should -BeTrue
        Test-BlueBrush '#1E1E1E' | Should -BeFalse
        Test-BlueBrush '#3A3A3A' | Should -BeFalse
        Test-WhiteBrush '{DynamicResource MahApps.Brushes.IdealForeground}' | Should -BeTrue
        Test-WhiteBrush 'Black' | Should -BeFalse
    }

    It 'flags a blue background that has no white foreground' {
        $xaml = '<Style xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" TargetType="Button"><Setter Property="Background" Value="#0078D4"/></Style>'
        @(Get-BlueWithoutWhite -Text $xaml -Source 'sample').Count | Should -Be 1
        $ok = '<Style xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" TargetType="Button"><Setter Property="Background" Value="#0078D4"/><Setter Property="Foreground" Value="White"/></Style>'
        @(Get-BlueWithoutWhite -Text $ok -Source 'sample').Count | Should -Be 0
        $attr = '<Button xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Background="{DynamicResource MahApps.Brushes.Accent}"/>'
        @(Get-BlueWithoutWhite -Text $attr -Source 'sample').Count | Should -Be 1
    }

    It 'sets white text on the selected state of <Target> in the main window' -ForEach @(
        @{ Target = 'ViewDataGridRow'; Kind = 'key' }
        @{ Target = 'GridCellStyle'; Kind = 'key' }
        @{ Target = 'ComboBoxItem'; Kind = 'type' }
        @{ Target = 'ListBoxItem'; Kind = 'type' }
    ) {
        $doc = @($script:XamlDocs | Where-Object { $_.Source -eq 'MainWindow.xaml' })[0]
        [xml]$x = $doc.Text
        $styles = @($x.SelectNodes("//*[local-name()='Style']") | Where-Object {
                if ($Kind -eq 'key') { $_.GetAttribute('Key', 'http://schemas.microsoft.com/winfx/2006/xaml') -eq $Target }
                else { $_.GetAttribute('TargetType') -eq $Target -and -not $_.GetAttribute('Key', 'http://schemas.microsoft.com/winfx/2006/xaml') }
            })
        $styles.Count | Should -BeGreaterThan 0
        foreach ($st in $styles) {
            $trigger = @($st.SelectNodes("*[local-name()='Style.Triggers']/*[local-name()='Trigger']") | Where-Object { $_.GetAttribute('Property') -in 'IsSelected', 'IsHighlighted' })
            $trigger.Count | Should -BeGreaterThan 0
            if ($Target -eq 'ComboBoxItem') { @($trigger | ForEach-Object { $_.GetAttribute('Property') } | Sort-Object) | Should -Be @('IsHighlighted', 'IsSelected') }
            foreach ($tr in $trigger) {
                $fg = @($tr.SelectNodes("*[local-name()='Setter']") | Where-Object { $_.GetAttribute('Property') -eq 'Foreground' })
                $fg.Count | Should -Be 1
                Test-WhiteBrush (Get-SetterValue $fg[0]) | Should -BeTrue
            }
        }
    }

    It 'sets white text on the selected state of the target list and on the highlighted combo items in each dialog' {
        $dialogs = @($script:XamlDocs | Where-Object { $_.Source -like "$($script:ShellName) here-string*" -and $_.Text -match 'MetroWindow' })
        $dialogs.Count | Should -BeGreaterOrEqual 4
        $listStyles = 0
        foreach ($d in $dialogs) {
            [xml]$x = $d.Text
            foreach ($type in 'ComboBoxItem', 'ListBoxItem') {
                $uses = ($type -eq 'ComboBoxItem' -and $x.SelectNodes("//*[local-name()='ComboBox']").Count -gt 0) -or ($type -eq 'ListBoxItem' -and $x.SelectNodes("//*[local-name()='ListBox']").Count -gt 0)
                if (-not $uses) { continue }
                $st = @($x.SelectNodes("//*[local-name()='Style']") | Where-Object { $_.GetAttribute('TargetType') -eq $type -and -not $_.GetAttribute('Key', 'http://schemas.microsoft.com/winfx/2006/xaml') })
                $st.Count | Should -Be 1 -Because ('{0} needs a {1} style' -f $d.Source, $type)
                if ($type -eq 'ListBoxItem') { $listStyles++ }
                $setters = @($st[0].SelectNodes('.//*[local-name()="Trigger"]/*[local-name()="Setter"]') | Where-Object { $_.GetAttribute('Property') -eq 'Foreground' })
                $setters.Count | Should -BeGreaterThan 0
                foreach ($se in $setters) { Test-WhiteBrush (Get-SetterValue $se) | Should -BeTrue }
            }
        }
        $listStyles | Should -BeGreaterOrEqual 1
    }

    It 'has no blue brush literal in <Name>, and each CSS rule with a blue background has white text' -ForEach @(
        @{ Name = 'start-maintenancewindowmgr.ps1'; Path = (Join-Path $script:RepoRoot 'start-maintenancewindowmgr.ps1') }
        @{ Name = 'MaintWindowMgrCommon.psm1'; Path = (Join-Path $script:RepoRoot 'Module\MaintWindowMgrCommon.psm1') }
    ) {
        $bad = foreach ($s in @(Get-ScriptString -Path $Path)) {
            if ($s -notmatch '<' -and (Test-BlueBrush $s)) { 'literal ' + $s }
            foreach ($m in [regex]::Matches($s, '\{([^}]*)\}')) {
                $rule = $m.Groups[1].Value
                $bg = [regex]::Match($rule, '(?i)(?<![-\w])background(?:-color)?\s*:\s*(#[0-9A-F]{6,8})\b')
                if ($bg.Success -and (Test-BlueBrush $bg.Groups[1].Value) -and $rule -notmatch '(?i)(?<![-\w])color\s*:\s*(#fff(fff)?|white)\b') { 'css ' + $rule }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'paints the light theme buttons of SuiteCommon with white text' {
        $path = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $text = Get-Content -LiteralPath $path -Raw
        $text | Should -Match "OnBlue\s*=\s*\`$bc\.ConvertFrom\('#FFFFFF'\)"
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        foreach ($name in 'Update-SidebarButtonTheme', 'Set-ButtonTheme') {
            $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
            $fn | Should -Not -BeNullOrEmpty -Because $name
            $fn.Extent.Text | Should -Match 'Set-ThemeForeground' -Because ('{0} sets the foreground with each background' -f $name)
        }
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Set-ThemeForeground' }, $true)
        $fn.Extent.Text | Should -Match '\.Foreground\s*=\s*\$OnBlue'
    }
}

Describe 'Fonts do not depend on the theme (b)' {
    It 'has no font property in a theme branch of <Name>' -ForEach $script:PsFilesD {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        $assigns = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] }, $true)
        $bad = foreach ($a in $assigns) {
            $member = [string]$a.Left.Member.Value
            if ($script:ThemeProperty -notcontains $member) { continue }
            $p = $a.Parent
            while ($p) {
                $condText = ''
                if ($p -is [System.Management.Automation.Language.IfStatementAst]) { $condText = (@($p.Clauses | ForEach-Object { $_.Item1.Extent.Text }) -join ' ') }
                elseif ($p -is [System.Management.Automation.Language.SwitchStatementAst]) { $condText = $p.Condition.Extent.Text }
                if ($condText -match '(?i)IsDark|DarkMode|Light|Theme|IsOn') { '{0}:{1} sets {2} in a theme branch' -f $Name, $a.Extent.StartLineNumber, $member; break }
                $p = $p.Parent
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'detects a font property in a theme branch (the check itself)' {
        $ast = [System.Management.Automation.Language.Parser]::ParseInput('if ($isDark) { $b.Background = 1; $b.FontWeight = 2 } else { $b.Background = 3 }', [ref]$null, [ref]$null)
        $assigns = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and $script:ThemeProperty -contains [string]$n.Left.Member.Value }, $true))
        $assigns.Count | Should -Be 1
        $assigns[0].Parent.Parent | Should -BeOfType [System.Management.Automation.Language.IfStatementAst]
    }

    It 'sets no font property in the theme functions of SuiteCommon except the connection boxes' {
        $path = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        foreach ($name in 'Set-ThemeForeground', 'Update-SidebarButtonTheme', 'Set-ButtonTheme', 'Set-DialogTheme', 'Update-TitleBarBrushes', 'Initialize-SuiteTheme') {
            $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
            $fn | Should -Not -BeNullOrEmpty -Because $name
            $fn.Extent.Text | Should -Not -Match '\.(FontSize|FontWeight|FontStyle|TextDecorations)\s*=' -Because $name
        }
    }

    It 'makes the field titles bold and 14 pt or larger the same way in both themes' {
        $path = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $text = Get-Content -LiteralPath $path -Raw
        $text | Should -Match 'FieldTitleFontSize\s*=\s*14'
        $text | Should -Match '\.FontWeight\s*=\s*\[System\.Windows\.FontWeights\]::Bold'
    }

    It 'uses no theme trigger on a font property in <_.Source>' -ForEach $script:XamlDocsD {
        @(Get-ThemeFontTrigger -Text $_.Text) | Should -BeNullOrEmpty
    }

    It 'flags a trigger that sets a font for a theme, and not one that sets it for the selected state (the check itself)' {
        $ns = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"'
        $theme = "<Style $ns TargetType=`"TextBlock`"><Style.Triggers><DataTrigger Binding=`"{Binding IsDark}`" Value=`"True`"><Setter Property=`"FontWeight`" Value=`"Bold`"/></DataTrigger></Style.Triggers></Style>"
        $state = "<Style $ns TargetType=`"TextBlock`"><Style.Triggers><DataTrigger Binding=`"{Binding IsSelected, RelativeSource={RelativeSource AncestorType=TabItem}}`" Value=`"True`"><Setter Property=`"FontWeight`" Value=`"Bold`"/></DataTrigger></Style.Triggers></Style>"
        @(Get-ThemeFontTrigger -Text $theme).Count | Should -Be 1
        @(Get-ThemeFontTrigger -Text $state).Count | Should -Be 0
    }
}

Describe 'No banned word in the UI text and the documents (c)' {
    It 'finds the banned word <Word>' -ForEach @(@{ Word = 'simply' }, @{ Word = 'Helps you' }, @{ Word = 'streamlines' }) {
        $Word | Should -Match $script:BannedPattern
    }

    It 'has no banned word in the XAML text of <_.Source>' -ForEach $script:XamlDocsD {
        $bad = @(Get-XamlUiText -Text $_.Text | Where-Object { $_ -match $script:BannedPattern })
        $bad | Should -BeNullOrEmpty
    }

    It 'has no banned word in the strings of <Name>' -ForEach $script:PsFilesD {
        $bad = @(Get-ScriptString -Path $Path | Where-Object { $_ -match $script:BannedPattern })
        $bad | Should -BeNullOrEmpty
    }

    It 'has no banned word in the template files' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $script:RepoRoot 'Templates') -Filter '*.json' -File)
        $files.Count | Should -BeGreaterThan 0
        $bad = foreach ($f in $files) { if ((Get-Content -LiteralPath $f.FullName -Raw) -match $script:BannedPattern) { '{0}: {1}' -f $f.Name, $Matches[0] } }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'has no banned word in the README or the user guide' {
        $files = @(Get-Item -LiteralPath (Join-Path $script:RepoRoot 'README.md')) + @(Get-ChildItem -LiteralPath (Join-Path $script:RepoRoot 'docs') -Filter '*.md' -File -Recurse)
        $files.Count | Should -BeGreaterThan 5
        $bad = foreach ($f in $files) {
            $n = 0
            foreach ($line in (Get-Content -LiteralPath $f.FullName)) {
                $n++
                if ($line -match $script:BannedPattern) { '{0}:{1}: {2}' -f $f.Name, $n, $Matches[0] }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }
}

Describe 'Theme helpers of SuiteCommon behave and are used (a, b, d)' {
    BeforeAll {
        $script:SuitePath = Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psm1'
        $script:SuiteAst = [System.Management.Automation.Language.Parser]::ParseFile($script:SuitePath, [ref]$null, [ref]$null)
        function Get-SuiteFunction {
            param([string]$Name)
            $script:SuiteAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true)
        }
        function Get-CommandCount {
            param($Ast, [string]$Name)
            @($Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq $Name }, $true)).Count
        }
        Add-Type -AssemblyName PresentationFramework, WindowsBase
        . ([scriptblock]::Create((Get-SuiteFunction 'Set-ThemeForeground').Extent.Text))
    }

    It 'Set-ThemeForeground sets the on-blue brush in light mode and clears it in dark mode' {
        $c = [pscustomobject]@{ Foreground = $null }
        Set-ThemeForeground -Control $c -IsDark $false -OnBlue 'White'
        $c.Foreground | Should -Be 'White'
        Set-ThemeForeground -Control $c -IsDark $true -OnBlue 'White'
        $c.Foreground | Should -BeNullOrEmpty
    }

    It '<Name> calls Set-ThemeForeground' -ForEach @(@{ Name = 'Set-ButtonTheme' }, @{ Name = 'Update-SidebarButtonTheme' }) {
        (Get-CommandCount (Get-SuiteFunction $Name) 'Set-ThemeForeground') | Should -BeGreaterThan 0
    }

    It '<Name> calls Set-ConnectionTextTheme' -ForEach @(@{ Name = 'Set-ButtonTheme' }, @{ Name = 'Update-SidebarButtonTheme' }) {
        (Get-CommandCount (Get-SuiteFunction $Name) 'Set-ConnectionTextTheme') | Should -BeGreaterThan 0
    }

    It 'the script starts the theme and every dialog calls Set-DialogTheme' {
        $shell = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $script:ShellName), [ref]$null, [ref]$null)
        (Get-CommandCount $shell 'Initialize-SuiteTheme') | Should -BeGreaterThan 0
        (Get-CommandCount $shell 'Update-SidebarButtonTheme') | Should -BeGreaterThan 0
        $dialogs = @($script:XamlDocs | Where-Object { $_.Source -like "$($script:ShellName) here-string*" -and $_.Text -match 'MetroWindow' }).Count
        $dialogs | Should -BeGreaterOrEqual 4
        (Get-CommandCount $shell 'Set-DialogTheme') | Should -BeGreaterOrEqual $dialogs
        (Get-SuiteFunction 'Set-DialogTheme') | Should -Not -BeNullOrEmpty
    }

    It 'sets a white foreground in every style based on an accent style, in <_.Source>' -ForEach $script:XamlDocsD {
        [xml]$x = $_.Text
        $bad = foreach ($st in @($x.SelectNodes("//*[local-name()='Style']"))) {
            if ($st.GetAttribute('BasedOn') -match 'Accent') {
                $fg = $st.ChildNodes | Where-Object { $_.LocalName -eq 'Setter' -and $_.GetAttribute('Property') -eq 'Foreground' } | Select-Object -First 1
                if (-not $fg -or -not (Test-WhiteBrush (Get-SetterValue $fg))) { 'Style {0} has no white Foreground' -f $st.GetAttribute('Key') }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'has the site code and SMS Provider boxes with a bold 14 pt title and a normal value' {
        foreach ($name in 'txtSiteCode', 'txtSmsProvider') {
            $hits = @()
            foreach ($d in $script:XamlDocs) {
                [xml]$x = $d.Text
                $el = $x.SelectSingleNode(("//*[@*[local-name()='Name']='{0}']" -f $name))
                if ($el) { $hits += [pscustomobject]@{ Value = $el; Title = (Get-FieldTitleElement $el); Source = $d.Source } }
            }
            $hits.Count | Should -BeGreaterOrEqual 1 -Because ('{0} must exist in the Options dialog' -f $name)
            foreach ($h in $hits) {
                $h.Title | Should -Not -BeNullOrEmpty -Because ('{0} needs a title TextBlock before it' -f $name)
                [double]$h.Title.GetAttribute('FontSize') | Should -BeGreaterOrEqual 14 -Because ('title of {0} in {1}' -f $name, $h.Source)
                $h.Title.GetAttribute('FontWeight') | Should -Be 'Bold' -Because ('title of {0} in {1}' -f $name, $h.Source)
                $h.Value.GetAttribute('FontWeight') | Should -BeIn @('', 'Normal') -Because ('value {0}' -f $name)
                if ($h.Value.GetAttribute('FontSize')) { [double]$h.Value.GetAttribute('FontSize') | Should -BeLessThan 14 -Because ('value {0}' -f $name) }
            }
        }
    }

    It 'SuiteCommon bolds the titles with 14 pt and not the values' {
        $text = Get-Content -LiteralPath $script:SuitePath -Raw
        $text | Should -Match 'FieldTitleFontSize\s*=\s*14'
        $text | Should -Match 'Find-FieldTitle'
        $text | Should -Not -Match '\$box\.FontWeight'
    }

    It 'keeps the section titles of the main window and the dialogs at SemiBold, not bold' {
        $titles = 'Schedule', 'Next 5 Occurrences', 'Target Collections', 'Log Output', 'Configuration Manager Connection', 'About'
        $found = 0
        $bad = foreach ($d in $script:XamlDocs) {
            [xml]$x = $d.Text
            foreach ($t in @($x.SelectNodes("//*[local-name()='TextBlock'][@Text]"))) {
                if ($titles -notcontains $t.GetAttribute('Text')) { continue }
                # A tab header takes its weight from the style: bold when the tab is selected.
                if ($t.GetAttribute('Style')) { continue }
                # The 11 pt Schedule label of the template page titles a value field. It is a field title and stays bold.
                if ($t.GetAttribute('Text') -eq 'Schedule' -and $t.GetAttribute('FontSize') -eq '11') { continue }
                $found++
                if ($t.GetAttribute('FontWeight') -ne 'SemiBold') { '{0}: {1} is not SemiBold' -f $d.Source, $t.GetAttribute('Text') }
            }
        }
        $found | Should -BeGreaterOrEqual 7
        @($bad) | Should -BeNullOrEmpty
    }

    It 'bolds the field titles of the dialogs and the main window' {
        # A field title is a TextBlock with FontSize 11 and the gray brush that sits above or before a box. It is bold.
        $bad = foreach ($d in $script:XamlDocs) {
            [xml]$x = $d.Text
            foreach ($t in @($x.SelectNodes("//*[local-name()='TextBlock'][@FontSize='11'][contains(@Foreground,'Gray1')][@Text]"))) {
                if ($t.GetAttribute('TextWrapping')) { continue }
                if ($t.GetAttribute('FontWeight') -ne 'Bold' -and $t.GetAttribute('Text') -notmatch '^(Author:|\()') { '{0}: {1}' -f $d.Source, $t.GetAttribute('Text') }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }
}

Describe 'Every button takes the shared themed style (e)' {
    BeforeAll {
        $script:ShellText = Get-Content -LiteralPath (Join-Path $script:RepoRoot $script:ShellName) -Raw
    }

    It 'gives each Button in <_.Source> a style that is based on a MahApps button style' -ForEach $script:XamlDocsD {
        @(Get-ButtonWithoutSharedStyle -Text $_.Text) | Should -BeNullOrEmpty
    }

    It 'detects a button without the shared style (the check itself)' {
        $head = '<Grid xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">'
        $bare = $head + '<Button x:Name="bare" Content="x"/></Grid>'
        $own = $head + '<Grid.Resources><Style x:Key="Own" TargetType="Button"/></Grid.Resources><Button x:Name="own" Style="{StaticResource Own}"/></Grid>'
        $good = $head + '<Grid.Resources><Style x:Key="Base" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}"/><Style x:Key="Inline" TargetType="Button" BasedOn="{StaticResource Base}"/></Grid.Resources><Button x:Name="good" Style="{StaticResource Inline}"/></Grid>'
        @(Get-ButtonWithoutSharedStyle -Text $bare).Count | Should -Be 1
        @(Get-ButtonWithoutSharedStyle -Text $own).Count | Should -Be 1
        @(Get-ButtonWithoutSharedStyle -Text $good).Count | Should -Be 0
    }

    It 'creates no button in code' {
        foreach ($f in $script:ShellName, 'Module\MaintWindowMgrCommon.psm1') {
            (Get-Content -LiteralPath (Join-Path $script:RepoRoot $f) -Raw) | Should -Not -Match 'Controls\.Button\]|New-Object\s+(-TypeName\s+)?System\.Windows\.Controls\.Button' -Because $f
        }
    }

    It 'themes every button of the main window through SuiteCommon' {
        [xml]$x = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'MainWindow.xaml') -Raw
        $names = @($x.SelectNodes("//*[local-name()='Button']") | ForEach-Object { $_.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml') })
        $names.Count | Should -BeGreaterThan 10
        $wf = [regex]::Match($script:ShellText, '\$script:WorkflowButtons\s*=\s*@\(([^)]*)\)').Groups[1].Value
        $views = ([regex]::Matches($script:ShellText, 'Button\s*=\s*\$(\w+)') | ForEach-Object { $_.Groups[1].Value }) -join ' '
        $opt = [regex]::Match($script:ShellText, '-OptionsButton\s+\$(\w+)').Groups[1].Value
        $themed = ($wf + ' ' + $views + ' ' + $opt)
        $unthemed = $names | Where-Object { $themed -notmatch ('\b{0}\b' -f $_) }
        @($unthemed) | Should -BeNullOrEmpty
        $script:ShellText | Should -Match '-WorkflowButtons\s+\$script:WorkflowButtons'
        $script:ShellText | Should -Match '(?m)^Set-ButtonTheme'
        $script:ShellText | Should -Match '(?m)^\s+Set-ButtonTheme'
    }

    It 'gives every dialog button the primary or the one secondary style' {
        $docs = @($script:XamlDocs | Where-Object { $_.Source -like "$($script:ShellName) here-string*" -and $_.Text -match 'MetroWindow' })
        $docs.Count | Should -BeGreaterOrEqual 4
        $bad = foreach ($d in $docs) {
            [xml]$x = $d.Text
            $buttons = @($x.SelectNodes("//*[local-name()='Button']"))
            $buttons.Count | Should -BeGreaterThan 1
            foreach ($b in $buttons) {
                $name = $b.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
                $key = if ($b.GetAttribute('Style') -match 'StaticResource\s+([^\}\s]+)') { $Matches[1] } else { '' }
                $ok = $false
                $guard = 0
                while ($key -and $guard -lt 5 -and -not $ok) {
                    $guard++
                    if ($key -in 'DialogButton', 'DialogAccentButton') { $ok = $true; break }
                    $st = $x.SelectSingleNode(("//*[local-name()='Style'][@*[local-name()='Key']='{0}']" -f $key))
                    $key = if ($st -and $st.GetAttribute('BasedOn') -match 'StaticResource\s+([^\}\s]+)') { $Matches[1] } else { '' }
                }
                if (-not $ok) { '{0}: {1} has neither the primary nor the secondary dialog style' -f $d.Source, $name }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }

    It 'defines the dialog styles once, in MainWindow.xaml, and in no dialog' {
        $shell = Get-Content -LiteralPath (Join-Path $script:RepoRoot $script:ShellName) -Raw
        $shell | Should -Not -Match 'x:Key="(DialogButton|DialogAccentButton|ThemedButtonStyle)"'
        ([regex]::Matches($shell, [regex]::Escape($script:SharedStyleMarker))).Count | Should -BeGreaterOrEqual 4
        ([regex]::Matches($shell, 'Replace\(\$script:SharedStyleMarker')).Count | Should -BeGreaterOrEqual 4
        $shell | Should -Not -Match 'Set-DialogButtonTheme'
        $shell | Should -Match 'function Get-SharedStyleXaml'
        foreach ($k in $script:SharedStyleKey) { $shell | Should -Match ([regex]::Escape($k)) }
    }

    It 'gives the secondary style a gray fill, readable theme text, a visible border and the size of the primary style' {
        [xml]$x = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'MainWindow.xaml') -Raw
        function Get-StyleSetter($key) {
            $st = $x.SelectSingleNode(("//*[local-name()='Style'][@*[local-name()='Key']='{0}']" -f $key))
            $st | Should -Not -BeNullOrEmpty -Because $key
            $h = @{}
            foreach ($se in @($st.SelectNodes("*[local-name()='Setter']"))) { $h[$se.GetAttribute('Property')] = Get-SetterValue $se }
            $h
        }
        $sec = Get-StyleSetter 'DialogButton'
        $pri = Get-StyleSetter 'DialogAccentButton'
        $sec['Background'] | Should -Match 'MahApps\.Brushes\.Gray'
        $sec['Foreground'] | Should -Match 'MahApps\.Brushes\.ThemeForeground'
        $sec['BorderBrush'] | Should -Match 'MahApps\.Brushes\.Gray2'
        $sec['Height'] | Should -Be $pri['Height']
        $sec['MinWidth'] | Should -Be $pri['MinWidth']
        Test-WhiteBrush $pri['Foreground'] | Should -BeTrue
    }

    It 'sets no color literal in any Style or ControlTemplate of <_.Source>' -ForEach $script:XamlDocsD {
        [xml]$x = $_.Text
        $nodes = @($x.SelectNodes('//*[local-name()="Style" or local-name()="ControlTemplate"]'))
        @(Get-HardColor -Nodes $nodes -Label $_.Source) | Should -BeNullOrEmpty
    }

    It 'scans the styles and templates of the main window (the scan is not empty)' {
        $doc = @($script:XamlDocs | Where-Object { $_.Source -eq 'MainWindow.xaml' })[0]
        [xml]$x = $doc.Text
        @($x.SelectNodes('//*[local-name()="Style"]')).Count | Should -BeGreaterThan 3
        @($x.SelectNodes('//*[local-name()="ControlTemplate"]')).Count | Should -BeGreaterThan 0
    }

    It 'detects a color literal in a style, a template and an attribute (the check itself)' {
        [xml]$x = '<ResourceDictionary xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"><Style x:Key="S" TargetType="Button"><Setter Property="Foreground" Value="White"/><Setter Property="Background"><Setter.Value><SolidColorBrush Color="#1E1E1E"/></Setter.Value></Setter><Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Accent}"/></Style><ControlTemplate x:Key="T" TargetType="Button"><Border BorderBrush="#555555" Background="{TemplateBinding Background}"><Border.Background><SolidColorBrush Color="#123456"/></Border.Background></Border></ControlTemplate></ResourceDictionary>'
        $nodes = @($x.SelectNodes('//*[local-name()="Style" or local-name()="ControlTemplate"]'))
        $found = @(Get-HardColor -Nodes $nodes -Label 'sample')
        $found.Count | Should -Be 4
        ($found -join ' ') | Should -Match '#123456'
        $ok = '<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" TargetType="Button"><Border><Border.Background><SolidColorBrush Color="{DynamicResource MahApps.Colors.AccentBase}"/></Border.Background></Border></ControlTemplate>'
        [xml]$y = $ok
        @(Get-HardColor -Nodes @($y.DocumentElement) -Label 'ok').Count | Should -Be 0
        ($found -join ' ') | Should -Match 'White'
        ($found -join ' ') | Should -Match '#1E1E1E'
        ($found -join ' ') | Should -Match '#555555'
    }
}

Describe 'No raw exception text in the UI (f)' {
    It 'flags raw exception text in a UI sink' {
        @(Get-RawExceptionToUi -ScriptText 'try { 1 } catch { Add-LogLine ("x {0}" -f $_.Exception.Message) }').Count | Should -Be 1
        @(Get-RawExceptionToUi -ScriptText 'try { 1 } catch { $row.Detail = $_.Exception.Message }').Count | Should -Be 1
        @(Get-RawExceptionToUi -ScriptText 'try { 1 } catch { $State.ErrorMsg = $_.Exception.Message }').Count | Should -Be 1
        @(Get-RawExceptionToUi -ScriptText 'try { 1 } catch { Write-Log ("x {0}" -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine "Failed. See the log file." }').Count | Should -Be 0
    }

    It 'sends no raw exception text to a UI sink in <Name>' -ForEach $script:PsFilesD {
        @(Get-RawExceptionToUi -Path $Path) | Should -BeNullOrEmpty
    }
}

Describe 'Titles are in Title Case (g)' {
    It 'recognizes Title Case' {
        Test-TitleCase 'Maintenance Window Manager' | Should -BeTrue
        Test-TitleCase 'Day of Week' | Should -BeTrue
        Test-TitleCase 'Days After Patch Tuesday (0-30)' | Should -BeTrue
        Test-TitleCase 'Add Target...' | Should -BeTrue
        Test-TitleCase 'Export CSV' | Should -BeTrue
        Test-TitleCase 'Maintenance Window Manager v1.2.1' | Should -BeTrue
        Test-TitleCase 'Next 5 Occurrences' | Should -BeTrue
        Test-TitleCase 'Remove selected' | Should -BeFalse
        Test-TitleCase 'Target collection' | Should -BeFalse
        Test-TitleCase 'new Window' | Should -BeFalse
        Test-TitleCase 'Day Of Week' | Should -BeTrue
    }

    It 'has Title Case for every button, header, tab, field title and window title in <_.Source>' -ForEach $script:XamlDocsD {
        $bad = @(Get-XamlTitle -Text $_.Text | Where-Object { -not (Test-TitleCase $_) })
        $bad | Should -BeNullOrEmpty
    }

    It 'finds titles to check in the main window and in the dialogs' {
        $main = @($script:XamlDocs | Where-Object { $_.Source -eq 'MainWindow.xaml' })[0]
        @(Get-XamlTitle -Text $main.Text).Count | Should -BeGreaterThan 30
        $dialogs = @($script:XamlDocs | Where-Object { $_.Source -like "$($script:ShellName) here-string*" })
        @($dialogs | ForEach-Object { Get-XamlTitle -Text $_.Text }).Count | Should -BeGreaterThan 30
    }

    It 'has Title Case in the title of every confirmation and collection picker, and in the dialog titles and button texts of the script' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $script:ShellName), [ref]$null, [ref]$null)
        $calls = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in 'Show-ThemedMessage', 'Show-ConfirmDialog', 'Show-CollectionPickerDialog' }, $true))
        $calls.Count | Should -BeGreaterOrEqual 4
        $bad = @()
        foreach ($call in $calls) {
            $el = @($call.CommandElements)
            for ($i = 0; $i -lt $el.Count - 1; $i++) {
                if ($el[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $el[$i].ParameterName -eq 'Title' -and $el[$i + 1] -is [System.Management.Automation.Language.StringConstantExpressionAst]) {
                    if (-not (Test-TitleCase ([string]$el[$i + 1].Value))) { $bad += [string]$el[$i + 1].Value }
                }
            }
        }
        # The window title and the button text that the script builds in variables (Edit or New, Save or Create).
        $assigned = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -in '$titleText', '$okText' }, $true))
        $assigned.Count | Should -BeGreaterOrEqual 4
        foreach ($a in $assigned) {
            foreach ($s in @($a.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $true))) {
                if (-not (Test-TitleCase ([string]$s.Value))) { $bad += [string]$s.Value }
            }
        }
        $bad | Should -BeNullOrEmpty
    }

    It 'shows no identifier as a title, a label or a drop-down entry in <_.Source>' -ForEach $script:XamlDocsD {
        # A value that the app stores or sends (MonthlyByDate, SoftwareUpdatesOnly) is in the Tag of the entry. The text is words.
        $bad = @(Get-XamlTitle -Text $_.Text | Where-Object { -not $_.Contains('$') -and $_ -cmatch '[a-z][A-Z]' })
        $bad | Should -BeNullOrEmpty
    }

    It 'finds the drop-down entries of the schedule editor and the dialogs, with their stored values in Tag' {
        $entries = @()
        foreach ($doc in $script:XamlDocs) {
            [xml]$x = $doc.Text
            foreach ($n in @($x.SelectNodes("//*[local-name()='ComboBoxItem']"))) { $entries += [pscustomobject]@{ Content = $n.GetAttribute('Content'); Tag = $n.GetAttribute('Tag') } }
        }
        $entries.Count | Should -BeGreaterThan 20
        $tagged = @($entries | Where-Object { $_.Tag })
        @($tagged | ForEach-Object { $_.Tag } | Sort-Object -Unique) | Should -Be @('MonthlyByDate', 'MonthlyByWeekday', 'PatchTuesday', 'SoftwareUpdatesOnly', 'TaskSequencesOnly')
        @($tagged | ForEach-Object { $_.Content } | Sort-Object -Unique) | Should -Be @('Monthly by Date', 'Monthly by Weekday', 'Patch Tuesday', 'Software Updates Only', 'Task Sequences Only')
        @($entries | Where-Object { -not (Test-TitleCase $_.Content) }) | Should -BeNullOrEmpty
    }

    It 'has Title Case for every entry of the filter lists, and a case for each entry in Update-Filter' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $script:ShellName), [ref]$null, [ref]$null)
        $lists = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -in '$script:WindowsFilterItems', '$script:CoverageFilterItems' }, $true))
        $lists.Count | Should -Be 2
        $filter = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Update-Filter' }, $true)
        $filter | Should -Not -BeNullOrEmpty
        $bad = @()
        $entries = @()
        foreach ($l in $lists) {
            foreach ($s in @($l.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $true))) {
                $entries += [string]$s.Value
                if (-not (Test-TitleCase ([string]$s.Value)) -or ([string]$s.Value) -cmatch '[a-z][A-Z]') { $bad += [string]$s.Value }
                if ([string]$s.Value -ne 'All' -and $filter.Extent.Text -notlike "*'$($s.Value)'*") { $bad += ('{0} has no case in Update-Filter' -f $s.Value) }
            }
        }
        $entries.Count | Should -Be 10
        $bad | Should -BeNullOrEmpty
    }

    It 'has Title Case for the file type of every save dialog' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $script:ShellName), [ref]$null, [ref]$null)
        $assigned = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -like '*.Filter' }, $true))
        $assigned.Count | Should -BeGreaterOrEqual 2
        $bad = @()
        foreach ($a in $assigned) {
            foreach ($s in @($a.Right.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $true))) {
                $parts = @(([string]$s.Value) -split '\|')
                for ($i = 0; $i -lt $parts.Count; $i += 2) {
                    $label = ($parts[$i] -replace '\s*\([^)]*\)\s*$', '')
                    if (-not (Test-TitleCase $label)) { $bad += $parts[$i] }
                }
            }
        }
        $bad | Should -BeNullOrEmpty
    }

    It 'has Title Case for the field labels of the detail panes' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $script:ShellName), [ref]$null, [ref]$null)
        $handlers = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Value -eq 'Add_SelectionChanged' -and $n.Expression.Extent.Text -in '$gridWindows', '$gridTemplates' }, $true))
        $handlers.Count | Should -Be 2
        $labels = @()
        foreach ($h in $handlers) {
            foreach ($s in @($h.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $true))) {
                if ([string]$s.Value -match '^([A-Z][A-Za-z ]*):(\s{2,}\{|\s*$)') { $labels += $Matches[1] }
            }
        }
        $labels.Count | Should -BeGreaterOrEqual 15
        @($labels | Where-Object { -not (Test-TitleCase $_) }) | Should -BeNullOrEmpty
    }
}


Describe 'Vendored SuiteCommon dialogs take ThemedButtonStyle (e)' {
    # The dialogs of SuiteCommon are vendored code. The suite repository (app-packager-suite) fixes them. This check keeps them fixed.
    It 'has no unthemed button in the vendored SuiteCommon XAML in <_.Source>' -ForEach @(Get-SuiteCommonXamlDocument | Where-Object { $_.Text -match '<Button\b' }) {
        $bad = @(Get-SuiteDialogButtonViolation -Text $_.Text -Source $_.Source)
        $bad | Should -BeNullOrEmpty
    }

    It 'finds the dialogs of SuiteCommon' {
        @(Get-SuiteCommonXamlDocument | Where-Object { $_.Text -match '<Button\b' }).Count | Should -BeGreaterOrEqual 3
    }

    It 'flags a button that has no style, a style based on MahApps and a literal color' {
        $ns = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"'
        $themed = '<Style x:Key="ThemedButtonStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}"/>'
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Button x:Name=`"a`"/></Grid>" -Source 's').Count | Should -Be 1
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Grid.Resources>$themed<Style x:Key=`"S`" TargetType=`"Button`" BasedOn=`"{StaticResource MahApps.Styles.Button.Square}`"/></Grid.Resources><Button x:Name=`"a`" Style=`"{StaticResource S}`"/></Grid>" -Source 's').Count | Should -Be 2
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Grid.Resources>$themed</Grid.Resources><Button x:Name=`"a`" Style=`"{StaticResource ThemedButtonStyle}`" Background=`"Red`"/></Grid>" -Source 's').Count | Should -Be 1
        @(Get-SuiteDialogButtonViolation -Text "<Grid $ns><Grid.Resources>$themed<Style x:Key=`"S`" TargetType=`"Button`" BasedOn=`"{StaticResource ThemedButtonStyle}`"/></Grid.Resources><Button x:Name=`"a`" Style=`"{StaticResource S}`"/></Grid>" -Source 's').Count | Should -Be 0
    }
}
