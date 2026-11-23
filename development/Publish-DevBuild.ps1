<#
.SYNOPSIS
  Copies the latest build into a dev deployment folder and (re)registers it, without touching DLLs that a running
  Office process has loaded.

.DESCRIPTION
  Rubberduck.Deployment\bin cannot be rebuilt while any Office application has Rubberduck loaded (the DLLs are locked).
  This script stages a loadable add-in folder instead:
    1. Copies Rubberduck.Deployment\bin (type libraries, native helpers, third-party assemblies) to <Target>.
    2. Overlays the fresh assemblies from Rubberduck.Main\bin\<Configuration>\net462.
    3. Registers <Target> with Register-RubberduckDev.ps1 (-Scope User by default; -Scope Machine on an
       always-elevated dev account).
  New Office processes then load the staged build; already-running ones keep the version they loaded.
  COM GUIDs are unchanged by normal code edits, so the existing generated registry data (Rubberduck.reg.iss) and
  type libraries stay valid. Do a full Rubberduck.Deployment build when COM-visible types change.
#>
param(
    [string]$Target = (Join-Path $PSScriptRoot '..\Rubberduck.Deployment\bin-dev'),
    [string]$Configuration = 'Release',
    [ValidateSet('User', 'Machine')][string]$Scope = 'User'
)
$ErrorActionPreference = 'Stop'
$root = Resolve-Path (Join-Path $PSScriptRoot '..')
$deployBin = Join-Path $root 'Rubberduck.Deployment\bin'
$mainBin = Join-Path $root "Rubberduck.Main\bin\$Configuration\net462"
foreach ($p in $deployBin, $mainBin) { if (-not (Test-Path $p)) { throw "Missing $p - build the solution first." } }

New-Item -ItemType Directory -Force $Target | Out-Null
robocopy $deployBin $Target /E /NFL /NDL /NJH /NJS /NP /R:1 /W:1 | Out-Null
if ($LASTEXITCODE -ge 8) { throw "Copy from $deployBin failed ($LASTEXITCODE)." }
robocopy $mainBin $Target *.dll *.exe *.pdb *.config /NFL /NDL /NJH /NJS /NP /R:1 /W:1 | Out-Null
if ($LASTEXITCODE -ge 8) { throw "Copy from $mainBin failed ($LASTEXITCODE). Is an Office process using $Target?" }

& (Join-Path $PSScriptRoot 'Register-RubberduckDev.ps1') -BinDir $Target -Scope $Scope
Get-ChildItem $Target -Filter 'Rubberduck*.dll' | Sort-Object LastWriteTime -Descending | Select-Object -First 3 Name, LastWriteTime
