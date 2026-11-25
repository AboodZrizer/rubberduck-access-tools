<# Runs Rubberduck's inspections and unit tests of an Access database without clicks, e.g. in a build:
     Run-Rubberduck.ps1 -Database C:\app.accdb -Out C:\results
   Works on a copy in an Access of its own. Writes inspections.csv and tests.xml (JUnit).
   -Trust lets the code of the copy run although it is not in a trusted location; use it for your own databases only.
   Exit code: 0 ok, 1 failed tests, 2 the run itself failed. The start form and AutoExec of the copy run as usual. #>
param([Parameter(Mandatory)][string]$Database, [Parameter(Mandatory)][string]$Out, [switch]$Trust, [int]$TimeoutSeconds = 300)
$ErrorActionPreference = 'Stop'
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class RdPid { [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out int p); public static int Of(int h) { int p; GetWindowThreadProcessId(new IntPtr(h), out p); return p; } }
'@
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = (Resolve-Path -LiteralPath $Out).Path
'done.txt', 'inspections.csv', 'tests.xml' | ForEach-Object { $f = Join-Path $Out $_; if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f } }
$work = Join-Path $Out ('run-' + [Guid]::NewGuid().ToString('N') + [IO.Path]::GetExtension($Database))
Copy-Item -LiteralPath $Database $work
$until = (Get-Date).AddSeconds($TimeoutSeconds)
$app = New-Object -ComObject Access.Application
$signal = $null; $code = 2; $accessPid = 0
try {
    $accessPid = [RdPid]::Of($app.hWndAccessApp())
    if ($Trust) { $app.AutomationSecurity = 1 }   # this Access only
    $app.OpenCurrentDatabase($work, $false)
    if (-not $app.CurrentProject.IsTrusted) { throw 'Code is disabled because the folder is not a trusted location. Choose a trusted -Out folder, or pass -Trust.' }
    if (-not $app.IsCompiled) { $app.RunCommand(126) }   # acCmdCompileAndSaveAllModules: the tests need compiled code
    if (-not $app.IsCompiled) { throw "The code does not compile." }
    $signal = Join-Path $env:TEMP "rubberduck-run-$accessPid.txt"
    [IO.File]::WriteAllText($signal, $Out)   # tells Rubberduck in that process what to do
    $app.VBE.MainWindow.Visible = $true      # loads the add-ins
    $done = Join-Path $Out 'done.txt'
    while (-not (Test-Path -LiteralPath $done) -and (Get-Date) -lt $until) { Start-Sleep 1 }
    if (-not (Test-Path -LiteralPath $done)) { throw 'Rubberduck did not finish in time (is it installed for this user?).' }
    $problem = "$(Get-Content -LiteralPath $done -Raw)".Trim()
    if ($problem) { throw $problem }
    $code = 0
    $issues = @(Import-Csv -LiteralPath (Join-Path $Out 'inspections.csv')).Count
    $tests = Join-Path $Out 'tests.xml'; $summary = 'no tests'
    if (Test-Path -LiteralPath $tests) {
        $suites = @(([xml](Get-Content -LiteralPath $tests -Raw -Encoding UTF8)).testsuites.testsuite)
        $count = ($suites | ForEach-Object { [int]$_.tests } | Measure-Object -Sum).Sum
        $bad = ($suites | ForEach-Object { [int]$_.failures + [int]$_.errors } | Measure-Object -Sum).Sum
        $summary = "$count tests, $bad failed"; if ($bad) { $code = 1 }
    }
    "$issues inspection results; $summary"
}
catch { "Failed: $_"; $code = 2 }
finally {
    if ($signal) { Remove-Item -LiteralPath $signal -ErrorAction SilentlyContinue }
    try { $app.Quit(2) } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    # Only the Access started here, and only when it does not close by itself.
    $process = if ($accessPid) { Get-Process -Id $accessPid -ErrorAction SilentlyContinue }
    if ($process -and -not $process.WaitForExit(30000)) { Stop-Process -Id $accessPid -Force }
    Remove-Item -LiteralPath $work -ErrorAction SilentlyContinue
}
exit $code
