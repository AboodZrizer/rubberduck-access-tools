<#
.SYNOPSIS
  Smoke test: starts Microsoft Access via COM, opens the VBE and reports which VBE add-ins are registered/connected.
  Used to verify Rubberduck loads and coexists with other add-ins (e.g. MZ-Tools). Uses a throwaway database.
#>
param([string]$WorkDir = (Join-Path $env:TEMP 'rd-vbe-smoke'), [int]$SettleSeconds = 25, [string]$OutFile)
# NOTE: elevated processes ignore HKCU\Software\Classes COM registrations. On an always-elevated account
# (built-in Administrator) run this de-elevated, e.g.:
#   runas /trustlevel:0x20000 "powershell -ExecutionPolicy Bypass -File Test-VbeAddins.ps1 -OutFile C:\path\result.json"
if ($OutFile) { Start-Transcript -Path $OutFile -Force | Out-Null }
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
Write-Output ("Elevated: " + $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator))
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $WorkDir | Out-Null
$db = Join-Path $WorkDir 'smoke.accdb'
if (Test-Path $db) { Remove-Item $db -Force }

$app = New-Object -ComObject Access.Application
try {
    $app.NewCurrentDatabase($db)
    $mod = $app.VBE.ActiveVBProject.VBComponents.Add(1)   # standard module so add-ins have code to work with
    $mod.CodeModule.AddFromString("Option Explicit`r`nPublic Sub Hello()`r`n    Debug.Print ""hi""`r`nEnd Sub")
    $app.VBE.MainWindow.Visible = $true
    Start-Sleep -Seconds $SettleSeconds                    # let add-ins finish startup (Rubberduck parses on load)
    $result = foreach ($a in $app.VBE.Addins) {
        [pscustomobject]@{ ProgId = $a.ProgId; Description = $a.Description; Connected = $a.Connect }
    }
    $menuBar = $app.VBE.CommandBars.Item('Menu Bar')
    $menus = @(foreach ($c in $menuBar.Controls) { $c.Caption }) | Where-Object { $_ -match 'Rubberduck|MZ-Tools' }
    $bars = @(foreach ($b in $app.VBE.CommandBars) { $b.Name }) | Where-Object { $_ -match 'Rubberduck|MZ-Tools' } | Sort-Object -Unique
    $menus = @($menus) + @($bars | ForEach-Object { "[CommandBar] $_" })
    [pscustomobject]@{ AccessVersion = $app.Version; AddIns = $result; MenuCaptions = $menus } | ConvertTo-Json -Depth 4
}
finally {
    # Quit with acQuitSaveNone directly: CloseCurrentDatabase() would raise a modal "Save As" prompt for the new module.
    try { $app.Quit(2) } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($OutFile) { Stop-Transcript | Out-Null }
}
