<#
.SYNOPSIS
  Builds markdown before/after tables from Invoke-RubberduckBenchmark.ps1 results (<label>-before.json / <label>-after.json).
#>
param([string]$ResultsDir = 'F:\bench\results', [string[]]$Sizes = @('small', 'medium', 'large', 'xlarge'))

function Load([string]$name) {
    $file = Join-Path $ResultsDir "$name.json"
    if (Test-Path $file) { Get-Content $file -Raw | ConvertFrom-Json } else { $null }
}
function Heap([string]$name, [string]$phase) {
    $file = Join-Path $ResultsDir "$name.heap.$phase.json"
    if (Test-Path $file) { [int]((Get-Content $file -Raw | ConvertFrom-Json).liveObjectBytes / 1MB) } else { $null }
}
function Phase($r, [string]$name) { if ($r) { $r.Phases | Where-Object Phase -eq $name | Select-Object -First 1 } }
function Fmt($v, [string]$unit = '') { if ($null -eq $v -or ($v -is [string] -and $v -eq '')) { 'n/a' } else { "$v$unit" } }
function CyclesAvg($r, [string]$prop) {
    if (-not $r -or -not $r.Cycles) { return $null }
    $values = @($r.Cycles | ForEach-Object { $_.$prop } | Where-Object { $_ -ne $null })
    if ($values.Count -eq 0) { return $null }
    [int](($values | Measure-Object -Average).Average)
}
function MaxOver($r, [string]$prop, [string[]]$phases) {
    if (-not $r) { return $null }
    $values = @($r.Phases | Where-Object { $phases -contains $_.Phase -or ($phases -contains 'cycle-*' -and $_.Phase -like 'cycle-*') } | ForEach-Object { $_.$prop } | Where-Object { $_ -ne $null })
    if ($values.Count -eq 0) { return $null }
    ($values | Measure-Object -Maximum).Maximum
}

$rows = @(
    @{ Name = 'Initial load (open to parsed + inspected), s'; Get = { param($r, $n) $r.InitialLoadSeconds } },
    @{ Name = 'Initial parse, ms'; Get = { param($r, $n) $r.Initial.ParseMs } },
    @{ Name = 'Initial inspections, ms'; Get = { param($r, $n) $r.Initial.InspectionMs } },
    @{ Name = 'Inspection results rendered on UI thread, ms'; Get = { param($r, $n) $r.Initial.RenderMs } },
    @{ Name = 'Inspection results'; Get = { param($r, $n) $r.Initial.InspectionResults } },
    @{ Name = 'Edit/refresh cycle (10% modules), avg s'; Get = { param($r, $n) CyclesAvg $r 'CycleSeconds' } },
    @{ Name = 'Re-parse per cycle, avg ms'; Get = { param($r, $n) CyclesAvg $r 'ParseMs' } },
    @{ Name = 'Peak Private Bytes, MB'; Get = { param($r, $n) MaxOver $r 'PeakPrivateMB' @('initial-load', 'cycle-*', 'close-project') } },
    @{ Name = 'Peak Working Set, MB'; Get = { param($r, $n) MaxOver $r 'PeakWorkingSetMB' @('initial-load', 'cycle-*', 'close-project') } },
    @{ Name = 'Live managed heap after load, MB'; Get = { param($r, $n) Heap $n 'after-load' } },
    @{ Name = 'Live managed heap after cycles, MB'; Get = { param($r, $n) Heap $n 'after-cycles' } },
    @{ Name = 'Live managed heap after closing the database, MB'; Get = { param($r, $n) Heap $n 'after-close' } },
    @{ Name = 'Private Bytes after closing the database, MB'; Get = { param($r, $n) (Phase $r 'close-project').EndPrivateMB } },
    @{ Name = 'Peak handles'; Get = { param($r, $n) MaxOver $r 'PeakHandles' @('initial-load', 'cycle-*', 'close-project') } },
    @{ Name = 'Peak threads'; Get = { param($r, $n) MaxOver $r 'PeakThreads' @('initial-load', 'cycle-*', 'close-project') } },
    @{ Name = 'Avg CPU during cycles, % of machine'; Get = { param($r, $n) $v = @($r.Phases | Where-Object Phase -like 'cycle-*' | ForEach-Object AvgCpuPercent); if ($v) { [math]::Round(($v | Measure-Object -Average).Average, 1) } } },
    @{ Name = 'Max VBE UI-thread latency, ms (probe timeout 60000)'; Get = { param($r, $n) MaxOver $r 'UiLatencyMaxMs' @('initial-load', 'cycle-*', 'close-project') } },
    @{ Name = 'UI stalls > 250 ms (count)'; Get = { param($r, $n) if ($r) { ($r.Phases | Where-Object { $_.Phase -ne 'startup' -and $_.Phase -ne 'quit' } | Measure-Object UiStallsOver250ms -Sum).Sum } } },
    @{ Name = 'Access exit after Quit, s'; Get = { param($r, $n) $r.QuitSeconds } },
    @{ Name = 'Errors in log'; Get = { param($r, $n) if ($r) { @($r.Errors).Count } } }
)

foreach ($size in $Sizes) {
    $before = Load "$size-before"; $after = Load "$size-after"
    if (-not $before -and -not $after) { continue }
    "### $size"
    ''
    '| Metric | Before | After |'
    '|---|---:|---:|'
    foreach ($row in $rows) {
        $b = if ($before) { & $row.Get $before "$size-before" } else { $null }
        $a = if ($after) { & $row.Get $after "$size-after" } else { $null }
        "| $($row.Name) | $(Fmt $b) | $(Fmt $a) |"
    }
    ''
}
