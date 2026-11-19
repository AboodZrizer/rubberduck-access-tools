<#
.SYNOPSIS
  Smoke test: starts Microsoft Access via COM, opens the VBE and reports which VBE add-ins are registered/connected.
  Used to verify Rubberduck loads and coexists with other add-ins (e.g. MZ-Tools). Uses a throwaway database.
#>
param([string]$WorkDir = (Join-Path $env:TEMP 'rd-vbe-smoke'), [int]$SettleSeconds = 25, [string]$OutFile,
      # Also clicks Rubberduck > "Export Diagnostic Report..." and reports the produced .zip (its confirmation box is closed automatically).
      [switch]$ExportDiagnosticReport)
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

function Find-Control($controls, [string]$pattern) {
    foreach ($c in $controls) {
        if ($c.Caption -replace '&', '' -like $pattern) { return $c }
        if ($c.Type -eq 10) {   # msoControlPopup
            $found = Find-Control $c.Controls $pattern
            if ($found) { return $found }
        }
    }
    return $null
}

function Invoke-DiagnosticExport($app) {
    $control = Find-Control $app.VBE.CommandBars.Item('Menu Bar').Controls '*Diagnostic Report*'
    if (-not $control) { return 'menu item not found' }
    $hostPid = (Get-Process MSACCESS | Sort-Object StartTime -Descending | Select-Object -First 1).Id
    # The command shows a modal confirmation; a helper process closes it so Execute() can return.
    $closer = Start-Job -ArgumentList $hostPid -ScriptBlock {
        param($targetPid)
        Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public static class DlgCloser {
  delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc p, IntPtr l);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public static int CloseDialogs(uint target) { int n = 0; EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
    var c = new StringBuilder(64); GetClassName(h, c, 64);
    if (p == target && IsWindowVisible(h) && c.ToString() == "#32770") { PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero); n++; } return true; }, IntPtr.Zero); return n; }
}
'@
        for ($i = 0; $i -lt 120; $i++) { if ([DlgCloser]::CloseDialogs([uint32]$targetPid) -gt 0) { return 'closed' }; Start-Sleep -Milliseconds 500 }
        'timeout'
    }
    $before = Get-Date
    $control.Execute()
    $closed = Receive-Job $closer -Wait -AutoRemoveJob
    $folder = Join-Path $env:LOCALAPPDATA 'Rubberduck\Diagnostics'
    $zip = Get-ChildItem $folder -Filter *.zip -ErrorAction SilentlyContinue | Where-Object LastWriteTime -ge $before.AddSeconds(-2) |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
    # Close the Explorer window the command opened.
    try { (New-Object -ComObject Shell.Application).Windows() | Where-Object { $_.LocationURL -like '*Rubberduck/Diagnostics*' } | ForEach-Object { $_.Quit() } } catch {}
    [pscustomobject]@{ MenuCaption = $control.Caption; ConfirmationDialog = $closed; Zip = $zip.FullName; SizeBytes = $zip.Length }
}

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

    $report = $null
    if ($ExportDiagnosticReport) {
        $report = Invoke-DiagnosticExport $app
    }
    [pscustomobject]@{ AccessVersion = $app.Version; AddIns = $result; MenuCaptions = $menus; DiagnosticReport = $report } | ConvertTo-Json -Depth 4
}
finally {
    # Quit with acQuitSaveNone directly: CloseCurrentDatabase() would raise a modal "Save As" prompt for the new module.
    try { $app.Quit(2) } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($OutFile) { Stop-Transcript | Out-Null }
}
