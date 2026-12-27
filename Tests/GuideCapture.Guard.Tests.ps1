#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Parse-only tests of the capture tool: the lab lock (D-16). Nothing runs and no window opens.
# One capture runs at a time on a lab computer. C:\guide\capture.lock is the shared lock.

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    $script:CapturePath = Join-Path $script:Root 'tools\guide-capture\Invoke-GuideCapture.ps1'
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:CapturePath, [ref]$null, [ref]$null)
    $script:Code = [regex]::Replace((Get-Content -LiteralPath $script:CapturePath -Raw), '(?s)<#.*?#>', '')
    $script:Try = $script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] -and $null -ne $n.Finally }, $false) | Select-Object -First 1
}

Describe 'The capture tool takes the lab lock' {
    It 'parses without an error' {
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($script:CapturePath, [ref]$null, [ref]$errors)
        @($errors) | Should -BeNullOrEmpty
    }

    It 'uses C:\guide\capture.lock and the text owner|pid|start' {
        $script:Code | Should -Match "\`$lockPath = 'C:\\guide\\capture\.lock'"
        $script:Code | Should -Match "\`$lockText = '\{0\}\|\{1\}\|\{2\}' -f \`$app, \`$PID"
    }

    It 'creates the lock with New-Item and treats an IOException as busy' {
        $script:Code | Should -Match 'New-Item -ItemType File -Path \$path -Value \$text -ErrorAction Stop'
        $script:Code | Should -Match 'catch \[System\.IO\.IOException\]'
        $script:Code | Should -Match "'held: \{0\}\|\{1\}'"
    }

    It 'never removes the lock of another owner, whatever its age' {
        $script:Code | Should -Not -Match 'The stale lab lock|\$age -gt'
        $script:Code | Should -Match 'Waiting; the lock is not changed\.'
        $script:Code | Should -Not -Match 'TotalMinutes\)? -gt 60'
        $script:Code | Should -Match '\(Get-Date\)\.AddMinutes\(\$LockWaitMinutes\)'
    }

    It 'refreshes the lock in the poll loop' {
        $script:Code | Should -Match 'LastWriteTime = Get-Date'
    }

    It 'takes the lock before it registers the scheduled task' {
        $body = $script:Try.Body.Extent.Text
        $lock = $body.IndexOf('$haveLock = $true')
        $register = $body.IndexOf('Register-ScheduledTask')
        $lock | Should -BeGreaterThan -1
        $register | Should -BeGreaterThan $lock
    }

    It 'releases the lock in the finally, only when this capture took it and the text is still its own' {
        $finally = $script:Try.Finally.Extent.Text
        $finally | Should -Match 'if \(\$haveLock\)'
        $finally | Should -Match '-eq \$text\)'
        $finally.IndexOf('Remove-Item -LiteralPath $path -Force') | Should -BeGreaterThan $finally.IndexOf('Unregister-ScheduledTask')
    }

    It 'never deletes the C:\guide folder' {
        $script:Code | Should -Not -Match 'Remove-Item\s+[''"]?C:\\guide[''"]?(\s|$)'
    }
}

Describe 'The capture tool never touches the lock of another owner' {
    BeforeAll {
        $path = Join-Path (Split-Path -Parent $PSScriptRoot) 'tools\guide-capture\Invoke-GuideCapture.ps1'
        $script:LockAst = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $script:LockCode = [regex]::Replace((Get-Content -LiteralPath $path -Raw), '(?s)<#.*?#>', '')
        $script:LockTry = $script:LockAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] -and $null -ne $n.Finally }, $false) | Select-Object -First 1
        # The remote blocks of the tool, run here against a lock file in TestDrive.
        $script:PollBlock = $script:LockTry.Body.Find({ param($n) $n -is [System.Management.Automation.Language.ScriptBlockExpressionAst] -and $n.Extent.Text -match 'LastWriteTime = Get-Date' }, $true).ScriptBlock.GetScriptBlock()
        $script:ReleaseBlock = $script:LockTry.Finally.Find({ param($n) $n -is [System.Management.Automation.Language.ScriptBlockExpressionAst] -and $n.Extent.Text -match 'Remove-Item -LiteralPath \$path' }, $true).ScriptBlock.GetScriptBlock()
        # The poll block reads the scheduled task. These tests need no task of the machine.
        Mock Get-ScheduledTask { }
        Mock Get-ScheduledTaskInfo { }
        $script:Own = 'this-app|1|2026-01-01T00:00:00'
        $script:Foreign = 'another-app|2|2026-01-01T00:00:00'
        $script:Old = [datetime]'2026-01-01T12:00:00'
        function Set-TestLock([string]$Text) {
            $file = Join-Path $TestDrive 'capture.lock'
            Set-Content -LiteralPath $file -Value $Text
            (Get-Item -LiteralPath $file).LastWriteTime = $script:Old
            $file
        }
    }

    It 'never renames, removes or rewrites a held lock in the wait loop, whatever its age' {
        $loop = $script:LockAst.Find({ param($n) $n -is [System.Management.Automation.Language.WhileStatementAst] }, $true)
        $loop.Extent.Text | Should -Not -Match '(Move|Rename|Remove|Set|Clear)-(Item|Content)'
        $loop.Extent.Text | Should -Not -Match 'LastWriteTime = '
        ([regex]::Matches($script:LockCode, 'Remove-Item -LiteralPath \$path')).Count | Should -Be 1
    }

    It 'leaves the content and the write time of a foreign lock in the poll, and reports the lock as lost' {
        $file = Set-TestLock $script:Foreign
        $before = [IO.File]::ReadAllText($file)
        { & $script:PollBlock $TestDrive $file 'GuideShots-test-none' $script:Own } | Should -Throw 'The capture lock is lost.'
        [IO.File]::ReadAllText($file) | Should -BeExactly $before
        (Get-Item -LiteralPath $file).LastWriteTime | Should -Be $script:Old
    }

    It 'refreshes its own lock in the poll and keeps its content' {
        $file = Set-TestLock $script:Own
        $before = [IO.File]::ReadAllText($file)
        $null = & $script:PollBlock $TestDrive $file 'GuideShots-test-none' $script:Own
        [IO.File]::ReadAllText($file) | Should -BeExactly $before
        (Get-Item -LiteralPath $file).LastWriteTime | Should -BeGreaterThan $script:Old
    }

    It 'does not count one failed lock read as a lost lock' {
        $file = Set-TestLock $script:Own
        $handle = [IO.File]::Open($file, 'Open', 'ReadWrite', 'None')
        try { { & $script:PollBlock $TestDrive $file 'GuideShots-test-none' $script:Own } | Should -Not -Throw }
        finally { $handle.Close() }
    }

    It 'leaves a foreign lock in the release, content and write time unchanged' {
        $file = Set-TestLock $script:Foreign
        $before = [IO.File]::ReadAllText($file)
        & $script:ReleaseBlock $file $script:Own
        [IO.File]::ReadAllText($file) | Should -BeExactly $before
        (Get-Item -LiteralPath $file).LastWriteTime | Should -Be $script:Old
    }

    It 'removes its own lock in the release' {
        $file = Set-TestLock $script:Own
        & $script:ReleaseBlock $file $script:Own
        Test-Path -LiteralPath $file | Should -BeFalse
    }

    It 'runs the release whatever the lock flag says' {
        $node = $script:LockTry.Finally.Find({ param($n) $n -is [System.Management.Automation.Language.ScriptBlockExpressionAst] -and $n.Extent.Text -match 'Remove-Item -LiteralPath \$path' }, $true)
        for ($parent = $node.Parent; $parent; $parent = $parent.Parent) {
            if ($parent -is [System.Management.Automation.Language.IfStatementAst]) { ($parent.Clauses | ForEach-Object { $_.Item1.Extent.Text }) -join ' ' | Should -Not -Match 'haveLock' }
        }
    }

    It 'compares the token before it copies the files' {
        $script:LockCode | Should -Match 'throw ''The capture lock is lost\.'' \} \} -ArgumentList \$lockPath, \$lock(Token|Text)\s+(#[^\r\n]*\s+)*foreach \(\$item in Get-ChildItem'
    }

    It 'compares the token before it writes into the run folder or removes the old output' {
        $writes = 'Set-Content|Remove-Item[^\r\n]*ui\\out'
        $blocks = @($script:LockTry.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true) | Where-Object { $_.Extent.Text -match $writes })
        $blocks.Count | Should -BeGreaterThan 0
        foreach ($b in $blocks) {
            $check = $b.Extent.Text.IndexOf('throw ''The capture lock is lost.''')
            $check | Should -BeGreaterThan -1
            $check | Should -BeLessThan ([regex]::Match($b.Extent.Text, $writes).Index)
        }
    }

    It 'compares the token before it registers the scheduled task' {
        $script:LockCode | Should -Match '\.Trim\(\) -ne \$token\) \{ throw ''The capture lock is lost\.'' \}\s+Register-ScheduledTask'
    }

    It 'stops the run when the lock is lost' {
        $script:LockCode | Should -Match '-match ''The capture lock is lost''\) \{ \$haveLock = \$false; \$lockLost = \$true \}'
        ([regex]::Matches($script:LockCode, 'LastWriteTime = Get-Date')).Count | Should -Be 1
        ([regex]::Matches($script:LockCode, "throw 'The capture lock is lost\.'")).Count | Should -Be 6
    }

    It 'stops no task, stops no process and deletes no folder without its lock' {
        $guards = @($script:LockTry.Finally.FindAll({ param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -in '$haveLock', '$session -and $haveLock' }, $true))
        $outside = $script:LockTry.Finally.Extent.Text
        $outside | Should -Match 'Unregister-ScheduledTask'
        foreach ($g in $guards) { $outside = $outside.Replace($g.Extent.Text, '') }
        $outside | Should -Not -Match 'Stop-ScheduledTask|stopRecorded|Stop-Process|Unregister-ScheduledTask|Remove-Item \$(r|d)\b'
    }

    It 'checks the lock again before the cleanup' {
        $finally = $script:LockTry.Finally.Extent.Text
        $finally | Should -Match 'if \(\$null -ne \$held -and \$held -ne \$lock(Text|Token)\) \{ \$haveLock = \$false; \$lockLost = \$true \}'
        $finally | Should -Match 'Invoke-Command \$session \$stopOwnRun'
        $script:LockCode | Should -Match '\[void\]\$ownIds\.Add\('
    }

    It 'runs the stop step without an error when the lock file is removed' {
        $ast = $script:LockAst.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$stopOwnRun' }, $true)
        $block = $ast.Right.Expression.ScriptBlock.GetScriptBlock()
        { & { $ErrorActionPreference = 'Stop'; & $block @() (Join-Path $TestDrive 'none.pids') 'GuideTest-no-such-task' (Join-Path $TestDrive 'removed.lock') 'this-app' } } | Should -Not -Throw
    }

    It 'stops only its own processes after a lost lock, and no task when the new holder is this app' {
        $ast = $script:LockAst.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$stopOwnRun' }, $true)
        $stop = $ast.Right.Expression.ScriptBlock.GetScriptBlock()
        Mock Stop-ScheduledTask { }
        $own = Start-Process powershell.exe -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 60' -WindowStyle Hidden -PassThru
        $other = Start-Process powershell.exe -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 60' -WindowStyle Hidden -PassThru
        try {
            $lock = Join-Path $TestDrive 'capture.lock'
            $ledger = Join-Path $TestDrive 'run.pids'
            # The ledger holds the process of the new holder. The run knows its own id.
            Set-Content -LiteralPath $ledger -Value ('{0}|{1}' -f $other.Id, $other.StartTime.Ticks)
            Set-Content -LiteralPath $lock -Value 'this-app|1|2026-01-01T00:00:00'
            & $stop @(('{0}|{1}' -f $own.Id, $own.StartTime.Ticks)) $ledger 'GuideShots-this-app' $lock 'this-app'
            $own.WaitForExit(10000) | Should -BeTrue
            $other.HasExited | Should -BeFalse
            Should -Invoke Stop-ScheduledTask -Times 0 -Exactly
            Set-Content -LiteralPath $lock -Value 'another-app|1|2026-01-01T00:00:00'
            & $stop @() (Join-Path $TestDrive 'none.pids') 'GuideShots-this-app' $lock 'this-app'
            Should -Invoke Stop-ScheduledTask -Times 1 -Exactly
            $other.HasExited | Should -BeFalse
        }
        finally { foreach ($p in $own, $other) { if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force } } }
    }
}
