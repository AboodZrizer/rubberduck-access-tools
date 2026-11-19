<#
.SYNOPSIS
  Repeatable Rubberduck performance/memory benchmark in real Microsoft Access (64-bit).

.DESCRIPTION
  1. Opens <Database> in a new Access instance and shows the VBE (Rubberduck loads and parses).
  2. Waits for the initial parse and inspection run (read from the Rubberduck log, which records durations,
     managed heap and GC counts. No VBA code is ever logged).
  3. Runs <Cycles> edit/refresh cycles. Each cycle appends one comment line to <EditPercent>% of the modules
     (a different set each cycle) and clicks Rubberduck > Refresh, then waits for parse and inspections.
  4. Takes live-heap snapshots (HeapSnapshot.exe, marking from GC roots) after the initial load, after cycle 1,
     after the last cycle and after closing the database.
  5. Closes the database, waits for Rubberduck to release the project, then quits Access and measures exit time.

  While running, two background samplers record every 250 ms: Private Bytes, Working Set, handles, threads and
  CPU time of MSACCESS.EXE, plus VBE UI-thread latency (SendMessageTimeout WM_NULL round trip to the VBE main window).
  Results: <OutDir>\<Label>.json (summary) and <OutDir>\<Label>.samples.csv.
#>
param(
    [Parameter(Mandatory)][string]$Database,
    [string]$Label = [IO.Path]::GetFileNameWithoutExtension($Database),
    [int]$Cycles = 5,
    [int]$EditPercent = 10,
    [string]$OutDir = 'F:\bench\results',
    [int]$PhaseTimeoutSec = 900,
    [switch]$NoHeapSnapshots,
    # Investigation aid: do not quit Access at the end (e.g. to inspect what is retained after closing the database).
    [switch]$LeaveOpen
)
$ErrorActionPreference = 'Stop'
$heapTool = Join-Path $PSScriptRoot 'HeapSnapshot\bin\Release\net48\HeapSnapshot.exe'
$logPath = Join-Path $env:LOCALAPPDATA 'Rubberduck\Logs\Rubberduck.log'
New-Item -ItemType Directory -Force $OutDir | Out-Null
if (Get-Process MSACCESS -ErrorAction SilentlyContinue) { throw 'Close all Access instances before benchmarking.' }

Add-Type @'
using System; using System.Runtime.InteropServices;
public static class BenchNative {
  [DllImport("user32.dll", SetLastError=true)] public static extern IntPtr SendMessageTimeout(IntPtr h, uint msg, IntPtr w, IntPtr l, uint flags, uint timeout, out IntPtr result);
}
'@

# ---------- log helpers ----------
$script:logOffset = if (Test-Path $logPath) { (Get-Item $logPath).Length } else { 0 }
function Read-NewLog {
    if (-not (Test-Path $logPath)) { return @() }
    $fs = [IO.File]::Open($logPath, 'Open', 'Read', 'ReadWrite')
    try {
        if ($fs.Length -lt $script:logOffset) { $script:logOffset = 0 }   # rotated
        [void]$fs.Seek($script:logOffset, 'Begin')
        $text = (New-Object IO.StreamReader($fs)).ReadToEnd()
        $script:logOffset = $fs.Length
    } finally { $fs.Close() }
    return $text -split "`r?`n" | Where-Object { $_ }
}
$script:allLog = New-Object System.Collections.ArrayList
$script:pendingLines = New-Object System.Collections.Queue
function Wait-Log([string]$pattern, [int]$timeoutSec) {
    $deadline = (Get-Date).AddSeconds($timeoutSec)
    while ($true) {
        foreach ($line in Read-NewLog) {
            # Other Office processes (e.g. Excel) may log to the same file: only consider the benchmarked process.
            if ($line -notmatch "\|pid $($script:accessPid)\|") { continue }
            [void]$script:allLog.Add($line)
            $script:pendingLines.Enqueue($line)
        }
        # Lines read but not yet consumed stay queued for the next wait (one read can return several events).
        while ($script:pendingLines.Count -gt 0) {
            $line = $script:pendingLines.Dequeue()
            if ($line -match $pattern) { return $line }
        }
        if ((Get-Date) -ge $deadline) { return $null }
        Start-Sleep -Milliseconds 200
    }
}
function Parse-ParseLine([string]$line) {
    if ($line -match 'completed in (\d+)ms\. Modules parsed: (\d+); managed heap: (\d+) MB; GC gen0/1/2: (\d+)/(\d+)/(\d+)') {
        return [pscustomobject]@{ ParseMs = [int]$matches[1]; ModulesParsed = [int]$matches[2]; ManagedHeapMB = [int]$matches[3]; Gen0 = [int]$matches[4]; Gen1 = [int]$matches[5]; Gen2 = [int]$matches[6] }
    }
    return $null
}
function Wait-ParseAndInspections([int]$timeoutSec) {
    $parse = Wait-Log 'Parsing run on thread \d+ completed in' $timeoutSec
    $inspect = Wait-Log 'Inspections returned (\d+) results in (\d+)ms' $timeoutSec
    $render = Wait-Log 'Inspection results rendered on the UI thread in (\d+)ms' $timeoutSec
    $r = Parse-ParseLine $parse
    if ($inspect -match 'Inspections returned (\d+) results in (\d+)ms') { $r | Add-Member InspectionResults ([int]$matches[1]); $r | Add-Member InspectionMs ([int]$matches[2]) }
    if ($render -match 'rendered on the UI thread in (\d+)ms') { $r | Add-Member RenderMs ([int]$matches[1]) }
    return $r
}

# ---------- samplers ----------
$samples = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
$latency = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
$phase = [hashtable]::Synchronized(@{ Name = 'startup'; Stop = $false })
function Start-Sampler([scriptblock]$body, $arguments) {
    $ps = [powershell]::Create()
    [void]$ps.AddScript($body)
    foreach ($a in $arguments) { [void]$ps.AddArgument($a) }
    return @{ PS = $ps; Handle = $ps.BeginInvoke() }
}
$processSampler = {
    param($targetPid, $samples, $phase)
    $p = [Diagnostics.Process]::GetProcessById($targetPid)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while (-not $phase.Stop -and -not $p.HasExited) {
        try {
            $p.Refresh()
            [void]$samples.Add([pscustomobject]@{ T = [int]$sw.Elapsed.TotalMilliseconds; Phase = $phase.Name;
                PrivateMB = [math]::Round($p.PrivateMemorySize64 / 1MB, 1); WorkingSetMB = [math]::Round($p.WorkingSet64 / 1MB, 1);
                Handles = $p.HandleCount; Threads = $p.Threads.Count; CpuMs = [int]$p.TotalProcessorTime.TotalMilliseconds })
        } catch { }
        Start-Sleep -Milliseconds 250
    }
}
$latencySampler = {
    param($hwnd, $latency, $phase)
    Add-Type @'
using System; using System.Runtime.InteropServices;
public static class LatNative {
  [DllImport("user32.dll", SetLastError=true)] public static extern IntPtr SendMessageTimeout(IntPtr h, uint msg, IntPtr w, IntPtr l, uint flags, uint timeout, out IntPtr result);
}
'@
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while (-not $phase.Stop) {
        $t0 = $sw.Elapsed.TotalMilliseconds
        $r = [IntPtr]::Zero
        $ok = [LatNative]::SendMessageTimeout([IntPtr]$hwnd, 0, [IntPtr]::Zero, [IntPtr]::Zero, 0, 60000, [ref]$r)
        [void]$latency.Add([pscustomobject]@{ T = [int]$t0; Phase = $phase.Name; Ms = [math]::Round($sw.Elapsed.TotalMilliseconds - $t0, 1); Ok = ($ok -ne [IntPtr]::Zero) })
        Start-Sleep -Milliseconds 100
    }
}

function Snapshot([string]$name) {
    if ($NoHeapSnapshots -or -not (Test-Path $heapTool)) { return $null }
    $file = Join-Path $OutDir "$Label.heap.$name.json"
    $json = & $heapTool $script:accessPid $file 25 2>$null
    if ($LASTEXITCODE -ne 0) { return $null }
    return ($json | ConvertFrom-Json)
}

function Find-Control($controls, [string]$pattern) {
    foreach ($c in $controls) {
        if (($c.Caption -replace '&', '') -like $pattern) { return $c }
        if ($c.Type -eq 10) { $f = Find-Control $c.Controls $pattern; if ($f) { return $f } }
    }
    return $null
}

# ---------- run ----------
$result = [ordered]@{ Label = $Label; Database = (Split-Path $Database -Leaf); Cycles = $Cycles; EditPercent = $EditPercent; Started = (Get-Date).ToString('s') }
$clock = [Diagnostics.Stopwatch]::StartNew()
$app = New-Object -ComObject Access.Application
$script:accessPid = (Get-Process MSACCESS | Sort-Object StartTime -Descending | Select-Object -First 1).Id
$procSampler = Start-Sampler $processSampler @($script:accessPid, $samples, $phase)
try {
    $app.OpenCurrentDatabase($Database)
    $app.VBE.MainWindow.Visible = $true
    $hwnd = $app.VBE.MainWindow.HWnd
    $latSampler = Start-Sampler $latencySampler @($hwnd, $latency, $phase)

    # Rubberduck does not parse on its own in an automation-started host; the initial parse is requested like a user would.
    $phase.Name = 'initial-load'
    $deadline = (Get-Date).AddSeconds(120)
    do {
        $refresh = Find-Control $app.VBE.CommandBars.Item('Menu Bar').Controls '*Refresh*'
        if (-not $refresh) { Start-Sleep -Milliseconds 500 }
    } while (-not $refresh -and (Get-Date) -lt $deadline)
    if (-not $refresh) { throw 'Rubberduck Refresh menu item not found (is the add-in loaded?).' }
    $result.AddinReadySeconds = [math]::Round($clock.Elapsed.TotalSeconds, 1)
    $refresh.Execute()
    $initial = Wait-ParseAndInspections $PhaseTimeoutSec
    if (-not $initial) { throw 'Initial parse did not complete within the timeout.' }
    $result.InitialLoadSeconds = [math]::Round($clock.Elapsed.TotalSeconds, 1)
    $result.Initial = $initial
    $result.HeapAfterLoad = Snapshot 'after-load'

    $project = $app.VBE.ActiveVBProject
    $components = @(foreach ($c in $project.VBComponents) { $c })

    $cycleResults = @()
    $perCycle = [Math]::Max(1, [int]($components.Count * $EditPercent / 100))
    for ($cycle = 1; $cycle -le $Cycles; $cycle++) {
        $phase.Name = "cycle-$cycle"
        $start = (($cycle - 1) * $perCycle) % $components.Count
        for ($k = 0; $k -lt $perCycle; $k++) {
            $module = $components[($start + $k) % $components.Count].CodeModule
            $module.InsertLines($module.CountOfLines + 1, "' benchmark edit $cycle")
        }
        $t = [Diagnostics.Stopwatch]::StartNew()
        $refresh.Execute()
        $r = Wait-ParseAndInspections $PhaseTimeoutSec
        $r | Add-Member CycleSeconds ([math]::Round($t.Elapsed.TotalSeconds, 1))
        $r | Add-Member Cycle $cycle
        $cycleResults += $r
        if ($cycle -eq 1) { $result.HeapAfterCycle1 = Snapshot 'after-cycle1' }
    }
    $result.Cycles = $cycleResults
    $result.HeapAfterCycles = Snapshot 'after-cycles'

    $phase.Name = 'close-project'
    $t = [Diagnostics.Stopwatch]::StartNew()
    $app.CloseCurrentDatabase()
    $closeParse = Parse-ParseLine (Wait-Log 'Parsing run on thread \d+ completed in' 120)
    Start-Sleep -Seconds 5
    $result.CloseProject = [pscustomobject]@{ Seconds = [math]::Round($t.Elapsed.TotalSeconds, 1); Parse = $closeParse }
    $result.HeapAfterClose = Snapshot 'after-close'
}
finally {
    $phase.Name = 'quit'
    if ($LeaveOpen) {
        try { $app.UserControl = $true } catch {}   # keeps Access alive after this script releases it
    }
    else {
        $t = [Diagnostics.Stopwatch]::StartNew()
        try { $app.Quit(2) } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $exited = $false
        try { $exited = (Get-Process -Id $script:accessPid -ErrorAction Stop).WaitForExit(120000) } catch { $exited = $true }
        $result.QuitSeconds = [math]::Round($t.Elapsed.TotalSeconds, 1)
        $result.ProcessExited = $exited
    }
    $result.AccessPid = $script:accessPid
    $phase.Stop = $true
    Start-Sleep -Milliseconds 500
    foreach ($s in @($procSampler, $latSampler)) { if ($s) { try { $s.PS.EndInvoke($s.Handle) } catch {}; $s.PS.Dispose() } }
    foreach ($line in Read-NewLog) { [void]$script:allLog.Add($line) }
}

# ---------- summary ----------
$byPhase = $samples | Group-Object Phase | ForEach-Object {
    $g = $_.Group | Sort-Object T
    $cpu = if ($g.Count -gt 1) { [math]::Round(100 * ($g[-1].CpuMs - $g[0].CpuMs) / [math]::Max(1, ($g[-1].T - $g[0].T)) / [Environment]::ProcessorCount, 1) } else { 0 }
    $lat = @($latency | Where-Object Phase -eq $_.Name | Sort-Object Ms)
    [pscustomobject]@{
        Phase = $_.Name; Seconds = [math]::Round(($g[-1].T - $g[0].T) / 1000, 1)
        PeakPrivateMB = ($g | Measure-Object PrivateMB -Maximum).Maximum; EndPrivateMB = $g[-1].PrivateMB
        PeakWorkingSetMB = ($g | Measure-Object WorkingSetMB -Maximum).Maximum; EndWorkingSetMB = $g[-1].WorkingSetMB
        PeakHandles = ($g | Measure-Object Handles -Maximum).Maximum; EndHandles = $g[-1].Handles
        PeakThreads = ($g | Measure-Object Threads -Maximum).Maximum; EndThreads = $g[-1].Threads
        AvgCpuPercent = $cpu
        UiLatencyMaxMs = if ($lat) { $lat[-1].Ms } else { $null }
        UiLatencyP95Ms = if ($lat) { $lat[[int][math]::Floor(0.95 * ($lat.Count - 1))].Ms } else { $null }
        UiStallsOver250ms = @($lat | Where-Object Ms -gt 250).Count
    }
}
$result.Phases = $byPhase
$result.Errors = @($script:allLog | Where-Object { $_ -match '\|(ERROR|CRITICAL)\|' } | ForEach-Object { $_.Substring(0, [Math]::Min(400, $_.Length)) })
$samples | Export-Csv (Join-Path $OutDir "$Label.samples.csv") -NoTypeInformation
$latency | Export-Csv (Join-Path $OutDir "$Label.latency.csv") -NoTypeInformation
$json = [pscustomobject]$result | ConvertTo-Json -Depth 6
Set-Content (Join-Path $OutDir "$Label.json") $json -Encoding utf8
$json
