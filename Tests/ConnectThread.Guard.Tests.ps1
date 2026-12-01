#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Guard (Q-143): the window thread makes no connection to the site. Connect-CMSite loads the console module and makes
# the site drive, and an SMS Provider that does not answer holds the thread. Every site call runs in a background
# session, which connects itself. This test parses the start script; it runs nothing.

BeforeAll {
    $script:CtRoot = Split-Path -Parent $PSScriptRoot
    $shell = (Get-ChildItem -LiteralPath $script:CtRoot -Filter 'start-*.ps1' | Select-Object -First 1).FullName
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($shell, [ref]$null, [ref]$null)
    $script:CtCalls = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Connect-CMSite' }, $true))
    $script:CtOnWindowThread = @(foreach ($call in $script:CtCalls) {
            $background = $false
            $handler = $false
            for ($p = $call.Parent; $p -and -not $background -and -not $handler; $p = $p.Parent) {
                if ($p -is [System.Management.Automation.Language.AssignmentStatementAst] -and $p.Left.Extent.Text -in '$worker', '$work') { $background = $true }
                if ($p -isnot [System.Management.Automation.Language.ScriptBlockExpressionAst]) { continue }
                $q = $p.Parent
                if ($q -is [System.Management.Automation.Language.CommandAst] -and $q.GetCommandName() -in 'Start-SuiteBgWork', 'Invoke-SuiteUiWork', 'Invoke-SiteAction') { $background = $true }
                if ($q -is [System.Management.Automation.Language.InvokeMemberExpressionAst]) {
                    if ($q.Member.Extent.Text -eq 'AddScript') { $background = $true }
                    elseif ($q.Member.Extent.Text -like 'Add_*') { $handler = $true }
                }
            }
            if (-not $background) { 'line {0}' -f $call.Extent.StartLineNumber }
        })
}

Describe 'The window thread makes no connection to the site' {
    It 'finds the connections of the background sessions' {
        $script:CtCalls.Count | Should -BeGreaterThan 0
    }

    It 'calls Connect-CMSite only in a background script block' {
        $script:CtOnWindowThread | Should -BeNullOrEmpty
    }
}
