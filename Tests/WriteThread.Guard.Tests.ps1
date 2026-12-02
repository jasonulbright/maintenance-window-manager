#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Guard (Q-143): no change to the site runs on the window thread. It parses the module and the start script; it runs
# nothing and needs no site. A module function that reaches a ConfigMgr write cmdlet may be called only from a script
# block that runs in a background runspace.

BeforeAll {
    $script:WgRoot = Split-Path -Parent $PSScriptRoot
    $writeRx = '^(New|Set|Add|Remove|Start|Stop|Invoke|Update|Move|Import|Copy|Rename|Enable|Disable|Publish|Approve|Deny|Clear|Suspend|Resume)-CM(?!WmiQuery$|Schedule$)\w*$|^(Set-CimInstance|Invoke-CimMethod|Invoke-WmiMethod|Set-WmiInstance)$'
    $calls = @{}
    foreach ($f in Get-ChildItem -LiteralPath (Join-Path $script:WgRoot 'Module') -Filter '*.psm1') {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
        foreach ($fd in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            $calls[$fd.Name] = @($fd.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
        }
    }
    $write = @{}
    do {
        $changed = $false
        foreach ($k in @($calls.Keys)) {
            if (-not $write.ContainsKey($k) -and @($calls[$k] | Where-Object { $_ -match $writeRx -or $write.ContainsKey($_) }).Count) { $write[$k] = $true; $changed = $true }
        }
    } while ($changed)
    $script:WgWrites = $write

    # A script block runs in the background when it is an argument of one of these commands, the argument of AddScript,
    # or part of one of these functions, which pass it to a runspace.
    $backgroundCommands = @('Invoke-SiteAction')
    $backgroundFunctions = @()
    $shell = Get-ChildItem -LiteralPath $script:WgRoot -Filter 'start-*.ps1' | Select-Object -First 1
    $shellAst = [System.Management.Automation.Language.Parser]::ParseFile($shell.FullName, [ref]$null, [ref]$null)
    $script:WgSeen = 0
    $script:WgOnWindowThread = @(foreach ($c in $shellAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $name = $c.GetCommandName()
            if (-not $name -or -not ($write.ContainsKey($name) -or $name -match $writeRx)) { continue }
            $script:WgSeen++
            $background = $false
            $inBlock = $false
            for ($p = $c.Parent; $p; $p = $p.Parent) {
                if ($p -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) {
                    $inBlock = $true
                    $q = $p.Parent
                    if ($q -is [System.Management.Automation.Language.CommandAst] -and $q.GetCommandName() -in $backgroundCommands) { $background = $true }
                    if ($q -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $q.Member.Extent.Text -eq 'AddScript') { $background = $true }
                }
                if ($inBlock -and $p -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $p.Name -in $backgroundFunctions) { $background = $true }
            }
            if (-not $background) { '{0} (line {1})' -f $name, $c.Extent.StartLineNumber }
        })
}

Describe 'No change to the site runs on the window thread' {
    It 'finds the write functions of the module and their calls in the start script' {
        $script:WgWrites.Count | Should -BeGreaterThan 0
        $script:WgSeen | Should -BeGreaterThan 0
    }

    It 'calls every write from a background script block' {
        $script:WgOnWindowThread | Should -BeNullOrEmpty
    }

    It 'keeps the window open while a change runs' {
        $text = Get-Content -LiteralPath (Get-ChildItem -LiteralPath $script:WgRoot -Filter 'start-*.ps1' | Select-Object -First 1).FullName -Raw
        $closing = [regex]::Match($text, '(?s)\$window\.Add_Closing\(\{.*?\r?\n\}\)').Value
        $closing | Should -Match 'Test-SuiteUiWorkActive'
        $closing | Should -Match '\$e\.Cancel = \$true'
    }
}
