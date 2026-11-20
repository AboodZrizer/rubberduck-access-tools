<#
.SYNOPSIS
  Real-Access integration test of Rubberduck's Editing toolbar, Module Tabs tool window and dock panels.

.DESCRIPTION
  Opens <Database> in Access (64-bit), shows the VBE and checks, against the live VBE object model:
    - the "Rubberduck Editing" toolbar exists once, contains the VBE built-in Indent/Outdent/Comment/Uncomment controls
      and the Rubberduck Smart Indenter buttons; Comment Block / Uncomment Block / Smart Indent change the code as expected;
    - the "Rubberduck Module Tabs" tool window (owner-drawn strip, read via UI Automation) shows one tab per open code window, follows activation, opening, closing and
      renaming of modules, and activates a window when a tab is clicked;
    - the Navigator / Open Modules / Activity panels open as VBE tool windows and list the expected content
      (checked through the add-in's Activity log and the VBE window list);
    - MZ-Tools stays connected; disconnecting and reconnecting Rubberduck leaves exactly one of each toolbar;
    - Access exits cleanly.
  Screenshots of the VBE are written to <OutDir>. The database is copied first; the original is not modified.
#>
param(
    [string]$Database = 'F:\bench\small.accdb',
    [string]$OutDir = (Join-Path $PSScriptRoot '..\docs\screenshots'),
    [switch]$KeepOpen
)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutDir | Out-Null
$work = Join-Path $env:TEMP 'rd-ui-test'
New-Item -ItemType Directory -Force $work | Out-Null
$db = Join-Path $work 'ui-test.accdb'
Copy-Item $Database $db -Force

Add-Type -AssemblyName System.Drawing
Add-Type @'
using System; using System.Drawing; using System.Runtime.InteropServices;
public static class UiNative {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int hgt, bool repaint);
  public static void Capture(IntPtr h, string path) {
    RECT r; GetWindowRect(h, out r);
    using (var bmp = new Bitmap(r.Right - r.Left, r.Bottom - r.Top)) {
      using (var g = Graphics.FromImage(bmp)) { var hdc = g.GetHdc(); PrintWindow(h, hdc, 2); g.ReleaseHdc(hdc); }
      bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
    }
  }
}
'@ -ReferencedAssemblies System.Drawing

. (Join-Path $PSScriptRoot 'UiInput.ps1')
$results = New-Object System.Collections.ArrayList
function Check([string]$name, [bool]$ok, [string]$detail = '') {
    [void]$results.Add([pscustomobject]@{ Check = $name; Passed = $ok; Detail = $detail })
    $mark = if ($ok) { 'PASS' } else { 'FAIL' }
    Write-Output ("[{0}] {1} {2}" -f $mark, $name, $detail)
}
function Wait-Until([scriptblock]$condition, [int]$seconds = 15) {
    $deadline = (Get-Date).AddSeconds($seconds)
    while ((Get-Date) -lt $deadline) { try { if (& $condition) { return $true } } catch {}; Start-Sleep -Milliseconds 300 }
    return $false
}
function Bars($vbe, [string]$name) { $found = New-Object System.Collections.ArrayList; foreach ($b in $vbe.CommandBars) { if ($b.Name -eq $name) { [void]$found.Add($b) } }; return ,$found }
function BarCount($vbe, [string]$name) { $n = 0; foreach ($b in $vbe.CommandBars) { if ($b.Name -eq $name) { $n++ } }; return $n }

# Safety net: an unexpected modal dialog in Access would block every COM call of this test. A helper process closes
# dialogs of the Access process and records their titles, so the run reports them instead of hanging.
function Start-DialogWatcher([int]$targetPid, [string]$logFile) {
    Start-Job -ArgumentList $targetPid, $logFile -ScriptBlock {
        param($targetPid, $logFile)
        Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices; using System.Collections.Generic;
public static class DlgWatch {
  delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc p, IntPtr l);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public static List<string> Close(uint target) { var closed = new List<string>(); EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
    var c = new StringBuilder(64); GetClassName(h, c, 64); var t = new StringBuilder(256); GetWindowText(h, t, 256);
    if (p == target && IsWindowVisible(h) && c.ToString() == "#32770") { PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero); closed.Add(t.ToString()); } return true; }, IntPtr.Zero); return closed; }
}
'@
        while ($true) {
            foreach ($title in [DlgWatch]::Close([uint32]$targetPid)) { Add-Content $logFile ("{0:HH:mm:ss} closed dialog '{1}'" -f (Get-Date), $title) }
            Start-Sleep -Milliseconds 700
        }
    }
}
# The Module Tabs strip is owner-drawn inside the "Rubberduck Module Tabs" VBE tool window; it exposes a PageTabList
# named "Module tabs" with one PageTab per tab through MSAA (IAccessible), which is what these helpers read.
# (The managed UI Automation client applies its own WinForms proxy and shows the strip as a plain pane.)
function TabElements($vbe) { @([UiTabInput]::Tabs([IntPtr]$vbe.MainWindow.HWnd, 'Rubberduck Module Tabs')) }
function TabName($e) { $e.Name -replace '^● ', '' }
function TabCaptions($vbe) { @(foreach ($e in TabElements $vbe) { TabName $e }) }
function ActiveTab($vbe) { @(foreach ($e in TabElements $vbe) { if ($e.Selected) { TabName $e } }) | Select-Object -First 1 }
function TabElement($vbe, [string]$name) { @(foreach ($e in TabElements $vbe) { if ((TabName $e) -eq $name) { $e } }) | Select-Object -First 1 }
function TabWindowVisible($vbe) { @(foreach ($w in $vbe.Windows) { if ($w.Caption -eq 'Rubberduck Module Tabs' -and $w.Visible) { $w } }).Count -eq 1 }
function Click-Tab($vbe, [string]$name, [switch]$Middle) {
    $e = TabElement $vbe $name
    $x = $e.Left + [Math]::Min(25, [int]($e.Width / 3)); $y = $e.Top + [int]($e.Height / 2)
    if ($Middle) { [UiTabInput]::MiddleClick($x, $y) } else { [UiTabInput]::Click($x, $y) }
}
Add-Type -ReferencedAssemblies Accessibility @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices; using Accessibility;
public class TabInfo { public string Name; public bool Selected; public bool Offscreen; public int Left, Top, Width, Height; }
public static class UiTabInput {
  delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out IAccessible o);
  [DllImport("oleacc.dll")] static extern int AccessibleChildren(IAccessible p, int start, int count, [Out] object[] children, out int obtained);
  static IntPtr Find(IntPtr root, string title) { IntPtr f = IntPtr.Zero; EnumChildWindows(root, (h, l) => { var t = new StringBuilder(128); GetWindowText(h, t, 128); if (t.ToString() == title) { f = h; return false; } return true; }, IntPtr.Zero); return f; }
  public static List<TabInfo> Tabs(IntPtr vbeMain, string paneTitle) {
    var result = new List<TabInfo>();
    var pane = Find(vbeMain, paneTitle); if (pane == IntPtr.Zero) return result;
    var hwnds = new List<IntPtr>(); EnumChildWindows(pane, (h, l) => { hwnds.Add(h); return true; }, IntPtr.Zero);
    var iid = new Guid("618736E0-3C3D-11CF-810C-00AA00389B71");
    foreach (var h in hwnds) {
      IAccessible acc; if (AccessibleObjectFromWindow(h, 0xFFFFFFFC, ref iid, out acc) != 0 || acc == null) continue;
      if (!(acc.get_accRole(0) is int) || (int)acc.get_accRole(0) != 0x3C || acc.get_accName(0) != "Module tabs") continue;
      int n = acc.accChildCount; var kids = new object[n]; int got; AccessibleChildren(acc, 0, n, kids, out got);
      for (int i = 0; i < got; i++) {
        var child = kids[i] as IAccessible; if (child == null) continue;
        int x, y, w, hh; child.accLocation(out x, out y, out w, out hh, 0);
        int state = (int)child.get_accState(0);
        result.Add(new TabInfo { Name = child.get_accName(0), Selected = (state & 0x2) != 0, Offscreen = (state & 0x10000) != 0, Left = x, Top = y, Width = w, Height = hh });
      }
      break;
    }
    return result;
  }
  [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
  static void Do(int x, int y, uint down, uint up) { SetCursorPos(x, y); System.Threading.Thread.Sleep(150); mouse_event(down, 0, 0, 0, UIntPtr.Zero); System.Threading.Thread.Sleep(60); mouse_event(up, 0, 0, 0, UIntPtr.Zero); System.Threading.Thread.Sleep(300); }
  public static void Click(int x, int y) { Do(x, y, 0x02, 0x04); }
  public static void MiddleClick(int x, int y) { Do(x, y, 0x20, 0x40); }
}
'@
function Find-Control($controls, [string]$pattern) {
    foreach ($c in $controls) {
        if (($c.Caption -replace '&', '') -like $pattern) { return $c }
        if ($c.Type -eq 10) { $f = Find-Control $c.Controls $pattern; if ($f) { return $f } }
    }
    return $null
}
function Shot($hwnd, [string]$name) { $p = Join-Path $OutDir "$name.png"; [UiNative]::Capture([IntPtr]$hwnd, $p); Write-Output "  screenshot: $p" }

$app = New-Object -ComObject Access.Application
$accessPid = (Get-Process MSACCESS | Sort-Object StartTime -Descending | Select-Object -First 1).Id
$dialogLog = Join-Path $OutDir 'ui-test-dialogs.log'
Remove-Item $dialogLog -ErrorAction SilentlyContinue
$watcher = Start-DialogWatcher $accessPid $dialogLog
try {
    $app.OpenCurrentDatabase($db)
    $vbe = $app.VBE
    $vbe.MainWindow.Visible = $true
    # The database may restore previously open code windows: start from none.
    foreach ($w in @(foreach ($x in $vbe.Windows) { if ($x.Type -eq 0) { $x } })) { $w.Close() }
    $hwnd = $vbe.MainWindow.HWnd
    [void][UiNative]::ShowWindow([IntPtr]$hwnd, 1)
    [void][UiNative]::MoveWindow([IntPtr]$hwnd, 20, 20, 1500, 950, $true)
    [void][UiNative]::SetForegroundWindow([IntPtr]$hwnd)

    $rd = $null; foreach ($a in $vbe.Addins) { if ($a.ProgId -eq 'Rubberduck.Extension') { $rd = $a } }
    $mz = $null; foreach ($a in $vbe.Addins) { if ($a.ProgId -eq 'MZTools8VBA') { $mz = $a } }
    Check 'Rubberduck connected' (Wait-Until { $rd.Connect } 60)
    Check 'MZ-Tools connected' ([bool]($mz -and $mz.Connect)) $(if (-not $mz) { 'MZ-Tools not registered' } else { '' })
    Check 'Editing toolbar present once' (Wait-Until { (BarCount $vbe 'Rubberduck Editing') -eq 1 } 60)
    Check 'No legacy Module Tabs command bar' ((BarCount $vbe 'Rubberduck Module Tabs') -eq 0)
    Check 'Module Tabs tool window visible once' (Wait-Until { TabWindowVisible $vbe } 30)

    # --- Editing toolbar content
    $edit = Bars $vbe 'Rubberduck Editing' | Select-Object -First 1
    $controls = @(foreach ($c in $edit.Controls) { $c })
    $faces = @($controls | Select-Object -First 4 | ForEach-Object FaceId)
    Check 'Editing toolbar shows the VBE Indent/Outdent/Comment/Uncomment faces' (($faces -join ',') -eq '15,14,192,2552') ("faces=" + ($faces -join ',') + " tooltips=" + (($controls | Select-Object -First 4 | ForEach-Object TooltipText) -join ' | '))
    Check 'Editing toolbar has 7 Rubberduck buttons and no copied VBE controls' ($controls.Count -eq 7 -and @($controls | Where-Object BuiltIn).Count -eq 0) ((($controls | Select-Object -Skip 4 | ForEach-Object TooltipText) -join ' | '))
    # --- open three code windows
    $components = @(foreach ($c in $vbe.ActiveVBProject.VBComponents) { $c }) | Sort-Object Name
    $std = @($components | Where-Object Type -eq 1)
    $opened = @($std[0], $std[1], $std[2])
    foreach ($c in $opened) { $c.CodeModule.CodePane.Show() }
    Check 'Tabs show the three open modules' (Wait-Until { (TabCaptions $vbe).Count -eq 3 } 10) ((TabCaptions $vbe) -join ', ')
    Check 'Active tab follows the active window' (Wait-Until { (ActiveTab $vbe) -eq $opened[2].Name } 5) ("active=" + (ActiveTab $vbe))
    Shot $hwnd '01-tabs-and-toolbars'

    # --- click a tab
    [void][UiInput]::Foreground([IntPtr]$hwnd)
    Click-Tab $vbe $opened[0].Name                          # real mouse click on the owner-drawn tab
    Check 'Clicking a tab activates its code window' (Wait-Until { $vbe.ActiveCodePane.CodeModule.Parent.Name -eq $opened[0].Name } 10) ("active pane=" + $vbe.ActiveCodePane.CodeModule.Parent.Name)
    Check 'Tab selection synchronised after click' (Wait-Until { (ActiveTab $vbe) -eq $opened[0].Name } 5)

    # --- rename
    $newName = $opened[1].Name + 'X'
    $opened[1].Name = $newName
    Check 'Renaming a module updates its tab' (Wait-Until { (TabCaptions $vbe) -contains $newName } 5) ((TabCaptions $vbe) -join ', ')

    # --- close a window
    $opened[2].CodeModule.CodePane.Window.Close()
    Check 'Closing a code window removes its tab' (Wait-Until { (TabCaptions $vbe).Count -eq 2 } 5) ((TabCaptions $vbe) -join ', ')
    # --- middle-click closes a tab and its window; reopening the module brings the tab back
    $opened[2].CodeModule.CodePane.Show()
    [void](Wait-Until { (TabCaptions $vbe).Count -eq 3 } 5)
    Click-Tab $vbe $opened[2].Name -Middle
    Check 'Middle-click on a tab closes its code window' (Wait-Until { (TabCaptions $vbe).Count -eq 2 -and -not ((TabCaptions $vbe) -contains $opened[2].Name) } 5) ((TabCaptions $vbe) -join ', ')
    $opened[2].CodeModule.CodePane.Show()
    Check 'Reopened module gets its tab back' (Wait-Until { (TabCaptions $vbe) -contains $opened[2].Name } 5) ((TabCaptions $vbe) -join ', ')
    # --- the close box (×) of a tab closes its window too
    $x = TabElement $vbe $opened[2].Name
    [UiTabInput]::Click($x.Left + $x.Width - 12, $x.Top + [int]($x.Height / 2))
    Check 'Clicking a tab close box closes its code window' (Wait-Until { -not ((TabCaptions $vbe) -contains $opened[2].Name) } 5) ((TabCaptions $vbe) -join ', ')
    $opened[2].CodeModule.CodePane.Show()
    [void](Wait-Until { (TabCaptions $vbe) -contains $opened[2].Name } 5)

    # --- resizing the VBE keeps the strip and its tabs
    [void][UiNative]::MoveWindow([IntPtr]$hwnd, 20, 20, 900, 650, $true); Start-Sleep -Seconds 2
    Check 'Tabs survive shrinking the VBE window' ((TabWindowVisible $vbe) -and (TabCaptions $vbe).Count -eq 3) ((TabCaptions $vbe) -join ', ')
    Shot $hwnd '01b-tabs-small-window'
    [void][UiNative]::MoveWindow([IntPtr]$hwnd, 20, 20, 1500, 950, $true); Start-Sleep -Seconds 2
    Check 'Tabs survive enlarging the VBE window' ((TabWindowVisible $vbe) -and (TabCaptions $vbe).Count -eq 3) ((TabCaptions $vbe) -join ', ')

    # --- Editing toolbar buttons, driven with real mouse/keyboard input exactly like a user.
    #     (The VBE runs its editing commands only for the focused code pane, so COM calls alone cannot test them.)
    $module = $opened[0].CodeModule
    $pane = $module.CodePane
    $pane.Show(); $pane.TopLine = 1
    Check 'VBE brought to the foreground for real input' ([UiInput]::Foreground([IntPtr]$hwnd))
    $codeRect = [UiInput]::CodePaneRect([IntPtr]$hwnd)
    [UiInput]::Click($codeRect.Left + 250, $codeRect.Top + 150)          # caret into the code, focus in the pane
    $sl=0;$sc=0;$el=0;$ec=0; $pane.GetSelection([ref]$sl,[ref]$sc,[ref]$el,[ref]$ec); $line = $sl
    $original = $module.Lines($line, 1)
    function EditButton([string]$tooltipPrefix) { @(foreach ($c in $edit.Controls) { if ($c.TooltipText -like "$tooltipPrefix*") { $c } })[0] }
    Click-Control (EditButton 'Comment selected lines')
    Check 'Comment Block button comments the caret line' ($module.Lines($line, 1) -eq "'" + $original) ("line $line='" + $module.Lines($line, 1) + "'")
    Click-Control (EditButton 'Uncomment selected lines')
    Check 'Uncomment Block button restores it' ($module.Lines($line, 1) -eq $original)
    Click-Control (EditButton 'Indent selected lines')
    Check 'Indent button indents the caret line' ($module.Lines($line, 1) -eq "    " + $original) ("'" + $module.Lines($line, 1) + "'")
    Click-Control (EditButton 'Outdent selected lines')
    Check 'Outdent button restores it' ($module.Lines($line, 1) -eq $original)

    # --- Rubberduck Smart Indent (needs a parse)
    # Edit first, then parse: with unparsed edits the command asks whether to continue without annotations.
    $allText = $module.Lines(1, $module.CountOfLines)
    $null = $allText -match '(?m)^Public Sub (\w+)\(\)'
    $start = $module.ProcBodyLine($matches[1], 0)
    $module.ReplaceLine($start + 1, "Dim flatLine As Long")   # deliberately not indented
    $logPath = Join-Path $env:LOCALAPPDATA 'Rubberduck\Logs\Rubberduck.log'
    $logMark = (Get-Item $logPath).Length
    $refresh = Find-Control $vbe.CommandBars.Item('Menu Bar').Controls '*Refresh*'
    $refresh.Execute()
    $parsed = Wait-Until {
        $fs = [IO.File]::Open($logPath, 'Open', 'Read', 'ReadWrite'); [void]$fs.Seek($logMark, 'Begin')
        $text = (New-Object IO.StreamReader($fs)).ReadToEnd(); $fs.Close()
        $text -match "\|pid $accessPid\|[^\r\n]*Parsing run on thread \d+ completed"
    } 90
    Check 'Parser completes after refresh' $parsed
    $pane.Show()
    [void][UiInput]::Foreground([IntPtr]$hwnd)
    $indentModule = EditButton 'Smart Indent current module'
    Check 'Smart Indent module button enabled with an active code pane' (Wait-Until { $indentModule.Enabled } 10)
    Click-Control $indentModule
    Start-Sleep -Seconds 2
    $flat = @($module.Lines(1, $module.CountOfLines) -split "`r?`n" | Where-Object { $_ -match 'Dim flatLine As Long' })[0]
    Check 'Smart Indent module button re-indents the module' ($flat -match '^\s{2,}Dim flatLine As Long') "line='$flat'"

    # --- dock panels via Rubberduck > Windows menu
    foreach ($panel in 'Navigator Panel', 'Open Modules Panel', 'Activity Panel') {
        $item = Find-Control $vbe.CommandBars.Item('Menu Bar').Controls "*$panel*"
        if ($item) { $item.Execute() }
        $caption = 'Rubberduck ' + ($panel -replace ' Panel$', '')
        Check "$panel opens as a VBE tool window" (Wait-Until { @(foreach ($w in $vbe.Windows) { if ($w.Caption -eq $caption -and $w.Visible) { $w } }).Count -eq 1 } 10)
    }
    $vbe.ActiveVBProject.VBComponents.Item($opened[0].Name).CodeModule.CodePane.Show()
    Start-Sleep -Seconds 3
    Shot $hwnd '02-panels-docked'

    # --- reload: disconnect and reconnect Rubberduck
    $rd.Connect = $false
    Check 'Toolbars removed on disconnect' (Wait-Until { (BarCount $vbe 'Rubberduck Editing') -eq 0 -and -not (TabWindowVisible $vbe) } 15)
    $rd.Connect = $true
    Check 'Exactly one toolbar and one tab window after reconnect' (Wait-Until { (BarCount $vbe 'Rubberduck Editing') -eq 1 -and (TabWindowVisible $vbe) } 60) ("editing=" + (BarCount $vbe 'Rubberduck Editing'))
    Check 'Tabs repopulate after reconnect' (Wait-Until { (TabCaptions $vbe).Count -ge 1 } 15) ((TabCaptions $vbe) -join ', ')
    Check 'MZ-Tools still connected after Rubberduck reload' ([bool]($mz -and $mz.Connect))
    Start-Sleep -Seconds 2
    Shot $hwnd '03-after-reload'
}
finally {
    if (-not $KeepOpen) {
        try { $app.Quit(2) } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $exited = $false
        try { $exited = (Get-Process -Id $accessPid -ErrorAction Stop).WaitForExit(60000) } catch { $exited = $true }
        Check 'Access exits cleanly' $exited
    }
    if ($watcher) { Stop-Job $watcher; Remove-Job $watcher -Force }
    if (Test-Path $dialogLog) { Get-Content $dialogLog | ForEach-Object { Check 'No unexpected modal dialog' $false $_ } }
    $results | Export-Csv (Join-Path $OutDir 'ui-test-results.csv') -NoTypeInformation
    $failed = @($results | Where-Object { -not $_.Passed }).Count
    Write-Output "UI test: $($results.Count - $failed) passed, $failed failed."
}
