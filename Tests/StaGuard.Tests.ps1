#Requires -Modules Pester
# The STA guard at the top of the start script relaunches the script in an STA process. The command line
# goes through Get-SuiteStaRelaunchArgument, so a path or a value with a space, an apostrophe or a quote
# reaches the new process unchanged. The tests take the guard from the script text and run it with a
# stand-in for Start-Process: no process starts and no window opens.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Import-AppModule
    Import-Module (Join-Path $script:AppRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking -ErrorAction SilentlyContinue

    if (-not ('StaGuardTest.Shell32' -as [type])) {
        Add-Type -Namespace StaGuardTest -Name Shell32 -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("shell32.dll", SetLastError = true)]
public static extern System.IntPtr CommandLineToArgvW([System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPWStr)] string lpCmdLine, out int pNumArgs);
[System.Runtime.InteropServices.DllImport("kernel32.dll")]
public static extern System.IntPtr LocalFree(System.IntPtr hMem);
'@
    }

    function Split-CommandLine {
        param([string]$CommandLine)
        $count = 0
        $ptr = [StaGuardTest.Shell32]::CommandLineToArgvW($CommandLine, [ref]$count)
        try {
            $result = @()
            for ($i = 0; $i -lt $count; $i++) {
                $result += [Runtime.InteropServices.Marshal]::PtrToStringUni([Runtime.InteropServices.Marshal]::ReadIntPtr($ptr, $i * [IntPtr]::Size))
            }
            return , $result
        }
        finally { [void][StaGuardTest.Shell32]::LocalFree($ptr) }
    }

    $script:StartScript = Join-Path $script:AppRoot 'start-maintenancewindowmgr.ps1'
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:StartScript, [ref]$null, [ref]$null)
    $script:Guard = $ast.Find({
            param($n)
            $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -like '*GetApartmentState*'
        }, $true)
    # The guard body without its exit statement, written for a script block that the test runs.
    $statements = @($script:Guard.Clauses[0].Item2.Statements | Where-Object { $_ -isnot [System.Management.Automation.Language.ExitStatementAst] })
    $script:GuardBody = ($statements | ForEach-Object { $_.Extent.Text }) -join "`r`n"
    $script:TrickyPath = "C:\Jason's Tools\Q 1\start-maintenancewindowmgr.ps1"
}

Describe 'STA guard of the start script' {
    It 'finds the guard and its exit' {
        $script:Guard | Should -Not -BeNullOrEmpty
        $script:Guard.Clauses[0].Item2.Statements[-1] | Should -BeOfType ([System.Management.Automation.Language.ExitStatementAst])
    }

    It 'builds the command line with Get-SuiteStaRelaunchArgument' {
        $script:GuardBody | Should -Match 'Get-SuiteStaRelaunchArgument\s+-ScriptPath\s+\$PSCommandPath\s+-BoundParameter\s+\$PSBoundParameters'
        $script:GuardBody | Should -Match 'Start-Process\s+-FilePath\s+\$psExe\s+-ArgumentList\s+\$fwd'
    }

    It 'imports SuiteCommon from the Lib folder before it builds the command line' {
        $script:GuardBody.IndexOf('Lib\SuiteCommon\SuiteCommon.psd1') | Should -BeGreaterThan -1
        $script:GuardBody.IndexOf('Lib\SuiteCommon\SuiteCommon.psd1') | Should -BeLessThan ([regex]::Match($script:GuardBody, '\$fwd\s*=\s*Get-SuiteStaRelaunchArgument').Index)
    }

    It 'passes the script path as one argument when the path has a space and an apostrophe' {
        $script:captured = $null
        Mock Start-Process { $script:captured = $ArgumentList }
        Mock Stop-Transcript {}
        $PSCommandPathTest = $script:TrickyPath
        $PSBoundParametersTest = @{}
        $body = $script:GuardBody.Replace('$PSCommandPath', '$PSCommandPathTest').Replace('$PSBoundParameters', '$PSBoundParametersTest')
        & ([scriptblock]::Create($body))
        $captured = $script:captured
        $captured | Should -BeOfType ([string])
        $argv = Split-CommandLine -CommandLine ('powershell.exe ' + $captured)
        $argv | Should -Contain '-STA'
        $argv[([array]::IndexOf($argv, '-File') + 1)] | Should -Be $script:TrickyPath
    }

    It 'imports SuiteCommon in a new process that has not loaded it' {
        $out = Join-Path $TestDrive 'captured.txt'
        $child = Join-Path $TestDrive 'guard-child.ps1'
        $body = $script:GuardBody.Replace('$PSCommandPath', '$PSCommandPathTest').Replace('$PSBoundParameters', '$PSBoundParametersTest').Replace('$PSScriptRoot', '$AppRootTest')
        $lines = @(
            ('$AppRootTest = ''{0}''' -f $script:AppRoot.Replace("'", "''"))
            ('$PSCommandPathTest = "{0}"' -f $script:TrickyPath.Replace('`', '``').Replace('"', '`"').Replace('$', '`$'))
            '$PSBoundParametersTest = @{}'
            ('function Start-Process { param($FilePath, $ArgumentList) [System.IO.File]::WriteAllText(''OUT'', $ArgumentList) }; function Stop-Transcript { }').Replace('OUT', $out.Replace("'", "''"))
            $body
        )
        [System.IO.File]::WriteAllText($child, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
        $hostPath = (Get-Process -Id $PID).Path
        $null = & $hostPath -NoProfile -ExecutionPolicy Bypass -File $child 2>&1
        Test-Path -LiteralPath $out | Should -BeTrue
        $argv = Split-CommandLine -CommandLine ('powershell.exe ' + [System.IO.File]::ReadAllText($out))
        $argv[([array]::IndexOf($argv, '-File') + 1)] | Should -Be $script:TrickyPath
    }
}
