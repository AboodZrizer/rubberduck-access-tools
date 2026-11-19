<#
.SYNOPSIS
  Runs Invoke-RubberduckBenchmark.ps1 for each synthetic database (small/medium/large: 5 cycles, xlarge: 3 cycles).
#>
param([string]$Suffix = 'after', [string]$BenchDir = 'F:\bench', [string[]]$Sizes = @('small', 'medium', 'large', 'xlarge'))
$benchmark = Join-Path $PSScriptRoot 'Invoke-RubberduckBenchmark.ps1'
foreach ($size in $Sizes) {
    $cycles = if ($size -eq 'xlarge') { 3 } else { 5 }
    $out = Join-Path $BenchDir 'results'
    & powershell -NoProfile -ExecutionPolicy Bypass -File $benchmark -Database (Join-Path $BenchDir "$size.accdb") -Label "$size-$Suffix" -Cycles $cycles -OutDir $out -PhaseTimeoutSec 1800 *> (Join-Path $out "$size-$Suffix.stdout.txt")
    if (Test-Path (Join-Path $out "$size-$Suffix.json")) { "$size ok" } else { "$size FAIL"; break }
    Start-Sleep -Seconds 5
}
