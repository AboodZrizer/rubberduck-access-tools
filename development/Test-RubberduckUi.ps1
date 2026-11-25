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

Add-Type -AssemblyName System.Drawing, System.Windows.Forms
$workArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea  # keep every window of the test on screen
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
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public static class UiIcon {
  [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
  public static long Get(IntPtr h) { return SendMessage(h, 0x7F, new IntPtr(1), IntPtr.Zero).ToInt64(); }
  delegate bool P(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(P p, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public static IntPtr Find(string title) { var f = IntPtr.Zero; EnumWindows((h, l) => { var t = new StringBuilder(128); GetWindowText(h, t, 128); if (t.ToString() == title && IsWindowVisible(h)) f = h; return true; }, IntPtr.Zero); return f; }
}
'@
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
function TabElements($vbe) { $t = [UiTabInput]::Tabs([IntPtr]$vbe.MainWindow.HWnd); if ($t) { @($t) } else { @() } }
function TabName($e) { $e.Name -replace '^● ', '' }
function TabCaptions($vbe) { @(foreach ($e in TabElements $vbe) { TabName $e }) }
function ActiveTab($vbe) { @(foreach ($e in TabElements $vbe) { if ($e.Selected) { TabName $e } }) | Select-Object -First 1 }
function TabElement($vbe, [string]$name) { @(foreach ($e in TabElements $vbe) { if ((TabName $e) -eq $name) { $e } }) | Select-Object -First 1 }
# The tab strip is a child window of the VBE above the code area (no VBE tool window, no caption bar).
function TabWindowVisible($vbe) { $null -ne [UiTabInput]::Tabs([IntPtr]$vbe.MainWindow.HWnd) }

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
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  // The strip is a child window of the VBE main window (above the code area); null when it is not shown.
  public static List<TabInfo> Tabs(IntPtr vbeMain) {
    var result = new List<TabInfo>(); var found = false;
    var hwnds = new List<IntPtr>(); EnumChildWindows(vbeMain, (h, l) => { if (IsWindowVisible(h)) hwnds.Add(h); return true; }, IntPtr.Zero);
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
      found = true; break;
    }
    return found ? result : null;
  }
  [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
  static void Do(int x, int y, uint down, uint up) { SetCursorPos(x, y); System.Threading.Thread.Sleep(150); mouse_event(down, 0, 0, 0, UIntPtr.Zero); System.Threading.Thread.Sleep(60); mouse_event(up, 0, 0, 0, UIntPtr.Zero); System.Threading.Thread.Sleep(300); }
  public static void Click(int x, int y) { Do(x, y, 0x02, 0x04); }
  public static void MiddleClick(int x, int y) { Do(x, y, 0x20, 0x40); }
}
'@
# Auto-hide edge bars: child windows of the VBE main window exposing an MSAA PageTabList "Auto-hidden windows (<side>)".
Add-Type -ReferencedAssemblies Accessibility, System.Drawing @'
using System; using System.Text; using System.Collections.Generic; using System.Drawing; using System.Runtime.InteropServices; using Accessibility;
public class EdgeTab { public string Bar; public string Name; public bool Open; public int Left, Top, Width, Height; }
public static class Edge {
  delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc f, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string c, string w);
  [StructLayout(LayoutKind.Sequential)] struct R { public int L, T, Rt, B; }
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out R r);
  [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out IAccessible o);
  [DllImport("oleacc.dll")] static extern int AccessibleChildren(IAccessible p, int start, int count, [Out] object[] children, out int obtained);
  static string Text(IntPtr h) { var t = new StringBuilder(256); GetWindowText(h, t, 256); return t.ToString(); }
  static Rectangle Rect(IntPtr h) { R r; GetWindowRect(h, out r); return Rectangle.FromLTRB(r.L, r.T, r.Rt, r.B); }
  [DllImport("dwmapi.dll")] static extern int DwmGetWindowAttribute(IntPtr h, int a, out R r, int s);
  // Visible frame of a top-level window (without the invisible resize borders of Windows 10/11).
  static Rectangle Frame(IntPtr h) { R r; if (DwmGetWindowAttribute(h, 9, out r, 16) == 0) return Rectangle.FromLTRB(r.L, r.T, r.Rt, r.B); return Rect(h); }
  public static List<EdgeTab> Tabs(IntPtr main) {
    var result = new List<EdgeTab>(); var hwnds = new List<IntPtr>();
    EnumChildWindows(main, (h, l) => { if (IsWindowVisible(h)) hwnds.Add(h); return true; }, IntPtr.Zero);
    var iid = new Guid("618736E0-3C3D-11CF-810C-00AA00389B71");
    foreach (var h in hwnds) {
      IAccessible acc; if (AccessibleObjectFromWindow(h, 0xFFFFFFFC, ref iid, out acc) != 0 || acc == null) continue;
      string name = null; try { name = acc.get_accName(0); } catch { }
      if (name == null || !name.StartsWith("Auto-hidden windows")) continue;
      int n = acc.accChildCount; var kids = new object[n]; int got; AccessibleChildren(acc, 0, n, kids, out got);
      for (int i = 0; i < got; i++) { var c = kids[i] as IAccessible; if (c == null) continue; int x, y, w, hh; c.accLocation(out x, out y, out w, out hh, 0);
        result.Add(new EdgeTab { Bar = name, Name = c.get_accName(0), Open = ((int)c.get_accState(0) & 2) != 0, Left = x, Top = y, Width = w, Height = hh }); }
    }
    return result;
  }
  public static Rectangle CodeArea(IntPtr main) { return Rect(FindWindowEx(main, IntPtr.Zero, "MDIClient", null)); }
  /// <summary>Screen rectangle of a visible window titled rootCaption in process pid (floating or docked), or of its child titled childText.</summary>
  public static Rectangle Find(uint pid, string rootCaption, string childText) {
    var found = Rectangle.Empty;
    EnumWindows((top, l) => { uint p; GetWindowThreadProcessId(top, out p); if (p != pid || !IsWindowVisible(top)) return true;
      var roots = new List<IntPtr>(); if (Text(top) == rootCaption) roots.Add(top);
      EnumChildWindows(top, (c, l2) => { if (IsWindowVisible(c) && Text(c) == rootCaption) roots.Add(c); return true; }, IntPtr.Zero);
      foreach (var root in roots) {
        if (childText == null) { found = root == top ? Frame(root) : Rect(root); return false; }
        IntPtr hit = IntPtr.Zero; EnumChildWindows(root, (c, l3) => { if (IsWindowVisible(c) && Text(c) == childText) { hit = c; return false; } return true; }, IntPtr.Zero);
        if (hit != IntPtr.Zero) { found = Rect(hit); return false; }
      }
      return true; }, IntPtr.Zero);
    return found;
  }
}
'@
function EdgeTabs($vbe) { @([Edge]::Tabs([IntPtr]$vbe.MainWindow.HWnd)) }
function Click-Edge($vbe, [string]$name) { $t = EdgeTabs $vbe | Where-Object Name -eq $name | Select-Object -First 1; if ($t) { [UiTabInput]::Click($t.Left + [int]($t.Width/2), $t.Top + [int]($t.Height/2)) } }
function Click-Rect($r) { if (-not $r -or $r.Width -le 0 -or $r.Height -le 0) { Write-Output "  (nothing to click: window not found)"; return }; [UiTabInput]::Click($r.Left + [int]($r.Width/2), $r.Top + [int]($r.Height/2)) }
function Click-Code($vbe) { $r = [Edge]::CodeArea([IntPtr]$vbe.MainWindow.HWnd); [UiTabInput]::Click($r.Left + 120, $r.Top + [int]($r.Height/2)) }
function WindowVisible($vbe, [string]$caption) { @(foreach ($w in $vbe.Windows) { if ($w.Caption -eq $caption -and $w.Visible) { $w } }).Count -eq 1 }
# Screen capture of the VBE area (PrintWindow would miss floating windows such as a flown-out panel).
function ScreenShot($hwnd, [string]$name) {
    $p = Join-Path $OutDir "$name.png"; $r = New-Object UiNative+RECT; [void][UiNative]::GetWindowRect([IntPtr]$hwnd, [ref]$r)
    $bmp = New-Object System.Drawing.Bitmap ($r.Right - $r.Left), ($r.Bottom - $r.Top); $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($r.Left, $r.Top, 0, 0, $bmp.Size); $bmp.Save($p, [System.Drawing.Imaging.ImageFormat]::Png); $g.Dispose(); $bmp.Dispose(); Write-Output "  screenshot: $p"
}
# Long-operation checks: a helper process samples, while the (blocking) COM call runs, whether the VBE main window is
# disabled and whether the progress window is up.
$busySource = @'
using System; using System.Runtime.InteropServices;
public static class Busy {
  [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern IntPtr FindWindow(string c, string t);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  public static bool IsEnabled(IntPtr h) { return IsWindowEnabled(h); }
  public static bool HasWindow(string title) { var h = FindWindow(null, title); return h != IntPtr.Zero && IsWindowVisible(h); }
}
'@
Add-Type $busySource
function Watch-Busy($hwnd, [string]$title) {
    $ready = Join-Path $env:TEMP ("rd-busy-ready-" + [guid]::NewGuid().ToString('N'))
    $stop = "$ready.stop"
    $job = Start-Job -ArgumentList ([int64]$hwnd), $title, $ready, $stop, $busySource -ScriptBlock {
        param($h, $title, $ready, $stop, $source)
        Add-Type $source
        New-Item -ItemType File $ready | Out-Null
        $sawDisabled = $false; $sawProgress = $false; $deadline = (Get-Date).AddMinutes(5)
        while (-not (Test-Path $stop) -and (Get-Date) -lt $deadline) {
            if (-not [Busy]::IsEnabled([IntPtr]$h)) { $sawDisabled = $true }
            if ([Busy]::HasWindow($title)) { $sawProgress = $true }
            Start-Sleep -Milliseconds 10
        }
        [pscustomobject]@{ SawDisabled = $sawDisabled; SawProgress = $sawProgress }
    }
    $until = (Get-Date).AddSeconds(30)
    while (-not (Test-Path $ready) -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 100 }
    [pscustomobject]@{ Job = $job; Ready = $ready; Stop = $stop }
}
function Stop-Watch-Busy($watch) {
    New-Item -ItemType File $watch.Stop -Force | Out-Null
    $result = Receive-Job $watch.Job -Wait -AutoRemoveJob
    Remove-Item $watch.Ready, $watch.Stop -ErrorAction SilentlyContinue
    $result
}
function Find-Control($controls, [string]$pattern) {
    foreach ($c in $controls) {
        if (($c.Caption -replace '&', '') -like $pattern) { return $c }
        if ($c.Type -eq 10) { $f = Find-Control $c.Controls $pattern; if ($f) { return $f } }
    }
    return $null
}
function Find-Popup($controls, [string]$caption) {
    foreach ($c in $controls) { if ($c.Type -eq 10) { if (($c.Caption -replace '&', '') -eq $caption) { return $c }; $f = Find-Popup $c.Controls $caption; if ($f) { return $f } } }
    return $null
}
function Shot($hwnd, [string]$name) { $p = Join-Path $OutDir "$name.png"; [UiNative]::Capture([IntPtr]$hwnd, $p); Write-Output "  screenshot: $p" }

$app = New-Object -ComObject Access.Application
$accessPid = (Get-Process MSACCESS | Sort-Object StartTime -Descending | Select-Object -First 1).Id
$dialogLog = Join-Path $OutDir 'ui-test-dialogs.log'
Remove-Item $dialogLog -ErrorAction SilentlyContinue
# The edge-bar checks expect the default auto-hide choices: set the user's file aside for the run.
$autoHideFile = Join-Path $env:APPDATA 'Rubberduck\AutoHide.xml'
$autoHideBackup = "$autoHideFile.uitest-backup"
if (Test-Path $autoHideFile) { Move-Item $autoHideFile $autoHideBackup -Force }
$barsFile = Join-Path $env:APPDATA 'Rubberduck\CommandBars.xml'
$barsBackup = "$barsFile.uitest-backup"
if (Test-Path $barsFile) { Move-Item $barsFile $barsBackup -Force }
$watcher = Start-DialogWatcher $accessPid $dialogLog
try {
    $app.OpenCurrentDatabase($db)
    $vbe = $app.VBE
    $vbe.MainWindow.Visible = $true
    # The database may restore previously open code windows: start from none.
    foreach ($w in @(foreach ($x in $vbe.Windows) { if ($x.Type -eq 0) { $x } })) { $w.Close() }
    $hwnd = $vbe.MainWindow.HWnd
    [void][UiNative]::ShowWindow([IntPtr]$hwnd, 1)
    [void][UiNative]::MoveWindow([IntPtr]$hwnd, $workArea.Left, $workArea.Top, $workArea.Width, $workArea.Height, $true)
    [void][UiNative]::SetForegroundWindow([IntPtr]$hwnd)

    $rd = $null; foreach ($a in $vbe.Addins) { if ($a.ProgId -eq 'Rubberduck.Extension') { $rd = $a } }
    $mz = $null; foreach ($a in $vbe.Addins) { if ($a.ProgId -eq 'MZTools8VBA') { $mz = $a } }
    Check 'Rubberduck connected' (Wait-Until { $rd.Connect } 60)
    if ($mz) { Check 'MZ-Tools connected' ([bool]($mz -and $mz.Connect)) $(if (-not $mz) { 'MZ-Tools not registered' } else { '' }) }
    Check 'Editing toolbar present once' (Wait-Until { (BarCount $vbe 'Rubberduck Editing') -eq 1 } 60)
    Check 'No legacy Module Tabs command bar' ((BarCount $vbe 'Rubberduck Module Tabs') -eq 0)
    Check 'Module tab strip shown' (Wait-Until { TabWindowVisible $vbe } 30)
    Check 'Module tabs are not a VBE tool window (no caption bar)' (@(foreach ($w in $vbe.Windows) { if ($w.Caption -eq 'Rubberduck Module Tabs' -and $w.Visible) { $w } }).Count -eq 0)

    # --- Editing toolbar content
    $edit = Bars $vbe 'Rubberduck Editing' | Select-Object -First 1
    $controls = @(foreach ($c in $edit.Controls) { $c })
    $faces = @($controls | Select-Object -First 4 | ForEach-Object FaceId)
    Check 'Editing toolbar shows the VBE Indent/Outdent/Comment/Uncomment faces' (($faces -join ',') -eq '15,14,192,2552') ("faces=" + ($faces -join ',') + " tooltips=" + (($controls | Select-Object -First 4 | ForEach-Object TooltipText) -join ' | '))
    Check 'Editing toolbar has 10 Rubberduck buttons and no copied VBE controls' ($controls.Count -eq 10 -and @($controls | Where-Object BuiltIn).Count -eq 0) ((($controls | Select-Object -Skip 4 | ForEach-Object TooltipText) -join ' | '))
    # --- open three code windows
    $components = @(foreach ($c in $vbe.ActiveVBProject.VBComponents) { $c }) | Sort-Object Name
    $std = @($components | Where-Object Type -eq 1)
    $opened = @($std[0], $std[1], $std[2])
    foreach ($c in $opened) { $c.CodeModule.CodePane.Show() }
    Check 'Tabs show the three open modules' (Wait-Until { (TabCaptions $vbe).Count -eq 3 } 10) ((TabCaptions $vbe) -join ', ')
    $firstTab = TabElements $vbe | Select-Object -First 1
    $codeArea = [Edge]::CodeArea([IntPtr]$hwnd)
    Check 'Tab strip sits directly above the code area' ($firstTab -and ($firstTab.Top + $firstTab.Height) -le $codeArea.Top + 1 -and ($codeArea.Top - ($firstTab.Top + $firstTab.Height)) -le 8) ("tab bottom=$($firstTab.Top + $firstTab.Height) code top=$($codeArea.Top)")
    # --- tools menu, symbol search, Back/Forward
    $opened[0].CodeModule.CodePane.Show(); Start-Sleep -Seconds 2
    $opened[2].CodeModule.CodePane.Show(); Start-Sleep -Seconds 2
    $controls[8].Execute()
    Check 'Back returns to the previous module' (Wait-Until { $vbe.ActiveCodePane.CodeModule.Parent.Name -eq $opened[0].Name } 5) ($vbe.ActiveCodePane.CodeModule.Parent.Name)
    $controls[9].Execute()
    Check 'Forward goes there again' (Wait-Until { $vbe.ActiveCodePane.CodeModule.Parent.Name -eq $opened[2].Name } 5) ($vbe.ActiveCodePane.CodeModule.Parent.Name)
    $opened[1].CodeModule.CodePane.Show()
    $state = (Bars $vbe 'Rubberduck')[0]
    (Find-Control $state.Controls '*').Execute()
    Check 'Parsing finishes' (Wait-Until { @(foreach ($c in $state.Controls) { $c.Caption }) -match 'Ready' } 180) ((@(foreach ($c in $state.Controls) { $c.Caption })) -join '|')
    [void][UiNative]::SetForegroundWindow([IntPtr]$hwnd)
    $target = $null
    for ($i = 1; $i -le $opened[0].CodeModule.CountOfLines -and -not $target; $i++) { if ($opened[0].CodeModule.Lines($i, 1) -match '^(?:Public |Private )?(?:Sub|Function) (\w+)') { $target = $Matches[1] } }
    Click-Control $controls[7]
    $found = Wait-Until { [Busy]::HasWindow('Rubberduck - Search Symbols') } 15
    Check 'Symbol search opens' $found
    if ($found) {
        [System.Windows.Forms.SendKeys]::SendWait("$($opened[0].Name).$target"); Start-Sleep -Milliseconds 700
        ScreenShot $hwnd '20-symbol-search'
        [System.Windows.Forms.SendKeys]::SendWait('{ENTER}')
        Check 'Symbol search goes to the chosen procedure' (Wait-Until { $vbe.ActiveCodePane.CodeModule.Parent.Name -eq $opened[0].Name } 8) ("$target in " + $vbe.ActiveCodePane.CodeModule.Parent.Name)
    }
    $app.CurrentDb().Execute('CREATE TABLE Customers (ID COUNTER PRIMARY KEY, Title TEXT(50))'); $app.CurrentDb().Execute('CREATE TABLE Orders (ID COUNTER PRIMARY KEY)')
    $toolsBar = (Bars $vbe 'Rubberduck Code Tools')[0]
    Check 'Code Tools toolbar present once with its drop-downs' ((BarCount $vbe 'Rubberduck Code Tools') -eq 1 -and $toolsBar.Visible -and @(foreach ($c in $toolsBar.Controls) { $c.Caption }) -join ',' -eq 'Code,Quality,Access,AI')
    [void][UiNative]::SetForegroundWindow([IntPtr]$hwnd)
    Click-Control (Find-Popup $toolsBar.Controls 'Access'); Start-Sleep -Milliseconds 600
    ScreenShot $hwnd '21-code-tools-toolbar'
    [System.Windows.Forms.SendKeys]::SendWait('{ESC}{ESC}'); Start-Sleep -Milliseconds 400
    foreach ($dialog in @('SQL', 'SQL to VBA Converter...', 'Rubberduck - SQL / VBA Converter', '23-sql-converter'), @('Error Handler', 'Edit Template...', 'Rubberduck - Error Handler Template', '24-template-editor'), @('Database', 'Generate Class and CRUD for Table...', 'Rubberduck - Generate Class and CRUD', '25-table-choice')) {
        (Find-Control (Find-Popup $toolsBar.Controls $dialog[0]).Controls $dialog[1]).Execute()
        $shown = Wait-Until { [Busy]::HasWindow($dialog[2]) } 10
        Check "Dialog opens: $($dialog[1])" $shown
        if ($shown) {
            Start-Sleep -Milliseconds 500
            if ($dialog[0] -eq 'SQL') { [System.Windows.Forms.SendKeys]::SendWait('SELECT * FROM T WHERE ID = 1'); Start-Sleep -Milliseconds 300 }
            ScreenShot $hwnd $dialog[3]; [System.Windows.Forms.SendKeys]::SendWait('%{F4}'); Start-Sleep -Milliseconds 700
            Check "Dialog closes: $($dialog[1])" (-not [Busy]::HasWindow($dialog[2]))
        }
    }
    $duck = Find-Popup $vbe.CommandBars.Item('Menu Bar').Controls 'Rubberduck'
    $codeTools = Find-Popup $duck.Controls 'Code'
    $unit = Find-Popup $vbe.CommandBars.Item('Menu Bar').Controls 'Unit Tests'
    Check 'Test reports are in the Unit Tests menu' ([bool](Find-Control $unit.Controls 'Save Report of Last Run (JUnit)...') -and [bool](Find-Control $unit.Controls 'Show Execution Log'))
    $groups = @(foreach ($c in $codeTools.Controls) { $c })
    $top = @(foreach ($c in $duck.Controls) { $c.Caption -replace '&', '' })
    Check 'The Rubberduck menu is ordered by topic' (($top -join '|') -eq 'Parse|Code|Refactor|Navigate|Unit Tests|Quality|Access and Data|AI|Project|Windows|Settings|Export Diagnostic Report...|About...') ($top -join '|')
    $parse = @(foreach ($c in (Find-Popup $duck.Controls 'Parse').Controls) { $c.Caption -replace '&', '' }) -join '|'
    Check 'Parsing is in one menu' ($parse -eq 'All Open Projects|Active Project|Current Module|Cancel Parsing') $parse
    $all = New-Object System.Collections.ArrayList; function Leaves($controls) { foreach ($c in $controls) { if ($c.Type -eq 10) { if ($c.Controls.Count -eq 0) { [void]$all.Add('EMPTY ' + $c.Caption) }; Leaves $c.Controls } else { [void]$all.Add(($c.Caption -replace '&', '')) } } }
    Leaves $duck.Controls; $twice = @($all | Group-Object | Where-Object { $_.Count -gt 1 -and $_.Name -notmatch '^(Edit Template|Settings|Current |Remove from |Add to |Insert )' } | ForEach-Object Name); $empty = @($all | Where-Object { $_ -like 'EMPTY*' })
    Check 'No command appears twice and no menu is empty' ($twice.Count -eq 0 -and $empty.Count -eq 0) (($twice + $empty) -join ', ')
    $lines = $vbe.ActiveCodePane.CodeModule.CountOfLines
    $tool = Find-Control (Find-Popup $codeTools.Controls 'Line Numbers').Controls 'Add to Procedure'
    $before = $vbe.ActiveCodePane.CodeModule.Lines(1, $lines)
    $tool.Execute(); Start-Sleep -Seconds 2
    Check 'A tool runs from the submenu' ($vbe.ActiveCodePane.CodeModule.Lines(1, $lines) -ne $before)
    (Find-Control (Find-Popup $codeTools.Controls 'Line Numbers').Controls 'Remove from Procedure').Execute(); Start-Sleep -Seconds 2
    Check 'Removing line numbers restores the code' ($vbe.ActiveCodePane.CodeModule.Lines(1, $lines) -eq $before)
    [void][UiNative]::SetForegroundWindow([IntPtr]$hwnd)
    $menu = Find-Popup $vbe.CommandBars.Item('Menu Bar').Controls 'Rubberduck'
    Click-Control $menu; Start-Sleep -Milliseconds 500
    Click-Control $codeTools; Click-Control $groups[3]; Start-Sleep -Milliseconds 500
    ScreenShot $hwnd '22-code-tools-submenu'
    [System.Windows.Forms.SendKeys]::SendWait('{ESC}{ESC}{ESC}{ESC}'); Start-Sleep -Milliseconds 500
    Check 'VBE usable after the tools menu' ([Busy]::IsEnabled([IntPtr]$hwnd))
    $opened[2].CodeModule.CodePane.Show()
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
    [void][UiNative]::MoveWindow([IntPtr]$hwnd, $workArea.Left, $workArea.Top, [Math]::Min(900, $workArea.Width), [Math]::Min(650, $workArea.Height), $true); Start-Sleep -Seconds 2
    Check 'Tabs survive shrinking the VBE window' ((TabWindowVisible $vbe) -and (TabCaptions $vbe).Count -eq 3) ((TabCaptions $vbe) -join ', ')
    Shot $hwnd '01b-tabs-small-window'
    [void][UiNative]::MoveWindow([IntPtr]$hwnd, $workArea.Left, $workArea.Top, $workArea.Width, $workArea.Height, $true); Start-Sleep -Seconds 2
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
    $refresh = Find-Control $vbe.CommandBars.Item('Menu Bar').Controls 'All Open Projects'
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

    # --- auto-hide edge bars (defaults: Navigator and Open Modules on the right edge, Activity on the bottom edge)
    $edge = EdgeTabs $vbe
    $edgeText = ($edge | ForEach-Object { "$($_.Bar -replace 'Auto-hidden windows ', ''):$($_.Name)" }) -join ', '
    Check 'Edge bars list the auto-hidden panels' (
        @($edge | Where-Object { $_.Bar -like '*(Right)' -and $_.Name -in 'Navigator', 'Open Modules' }).Count -eq 2 -and
        @($edge | Where-Object { $_.Bar -like '*(Bottom)' -and $_.Name -eq 'Activity' }).Count -eq 1) $edgeText
    $code = [Edge]::CodeArea([IntPtr]$hwnd)
    $rightBar = $edge | Where-Object { $_.Bar -like '*(Right)' } | Select-Object -First 1
    Check 'Edge bars sit beside the code area, not over it' ($rightBar -and $rightBar.Left -ge $code.Right) ("code right=$($code.Right) bar left=$($rightBar.Left)")
    [void][UiInput]::Foreground([IntPtr]$hwnd)
    Click-Edge $vbe 'Navigator'
    Check 'Clicking an edge tab flies the panel out' (Wait-Until { WindowVisible $vbe 'Rubberduck Navigator' } 5)
    $fly = [Edge]::Find([uint32]$accessPid, 'Rubberduck Navigator', $null)
    Check 'The flown-out panel lies against its bar, over the code' ([Math]::Abs($fly.Right - $rightBar.Left) -le 2 -and $fly.Left -gt $code.Left -and ($fly.Top - $code.Top) -ge -2 -and ($fly.Top - $code.Top) -le 40) ("panel=$fly bar left=$($rightBar.Left)")
    ScreenShot $hwnd '02-edge-flyout-right'
    Click-Code $vbe
    Check 'Clicking into the code collapses the panel' (Wait-Until { -not (WindowVisible $vbe 'Rubberduck Navigator') } 5)
    Click-Edge $vbe 'Activity'
    Check 'Bottom edge tab flies the Activity panel out' (Wait-Until { WindowVisible $vbe 'Rubberduck Activity' } 5)
    ScreenShot $hwnd '02b-edge-flyout-bottom'
    Click-Edge $vbe 'Activity'
    Check 'Clicking its tab again collapses it' (Wait-Until { -not (WindowVisible $vbe 'Rubberduck Activity') } 5)

    # --- Open Modules panel (from Rubberduck > Windows, flies out because it is auto-hidden): Close and Close others buttons
    foreach ($c in $opened) { $c.CodeModule.CodePane.Show() }
    [void](Wait-Until { (TabCaptions $vbe).Count -eq 3 } 5)
    (Find-Control $vbe.CommandBars.Item('Menu Bar').Controls '*Open Modules Panel*').Execute()
    Check 'Open Modules panel opens from the Windows menu' (Wait-Until { WindowVisible $vbe 'Rubberduck Open Modules' } 10)
    Start-Sleep -Seconds 1
    $activeBefore = ActiveTab $vbe
    Click-Rect ([Edge]::Find([uint32]$accessPid, 'Rubberduck Open Modules', 'Close'))
    Check 'Open Modules "Close" closes the selected (active) window' (Wait-Until { (TabCaptions $vbe).Count -eq 2 -and -not ((TabCaptions $vbe) -contains $activeBefore) } 5) ("closed '$activeBefore'; tabs=" + ((TabCaptions $vbe) -join ', '))
    $keep = @(TabCaptions $vbe)[0]
    $vbe.ActiveVBProject.VBComponents.Item($keep).CodeModule.CodePane.Show()   # selects it in the panel
    [void](Wait-Until { (ActiveTab $vbe) -eq $keep } 5)
    if (-not (WindowVisible $vbe 'Rubberduck Open Modules')) { (Find-Control $vbe.CommandBars.Item('Menu Bar').Controls '*Open Modules Panel*').Execute() }
    [void](Wait-Until { WindowVisible $vbe 'Rubberduck Open Modules' } 5); Start-Sleep -Seconds 1
    Click-Rect ([Edge]::Find([uint32]$accessPid, 'Rubberduck Open Modules', 'Close others'))
    Check 'Open Modules "Close others" leaves only the selected window' (Wait-Until { (TabCaptions $vbe).Count -eq 1 -and @(TabCaptions $vbe)[0] -eq $keep } 5) ("selected '$keep'; left: " + ((TabCaptions $vbe) -join ', '))
    Click-Code $vbe
    foreach ($c in $opened) { try { $c.CodeModule.CodePane.Show() } catch {} }
    Start-Sleep -Seconds 2
    Shot $hwnd '02-panels-docked'

    # --- long operation: Smart Indenter > Current Project locks the VBE and shows progress
    $indent = Find-Control $vbe.CommandBars.Item('Menu Bar').Controls '*Current Project*'
    # Parse first, so the command does not ask whether to continue without annotations.
    $logMark = (Get-Item $logPath).Length
    $refresh.Execute()
    [void](Wait-Until {
        $fs = [IO.File]::Open($logPath, 'Open', 'Read', 'ReadWrite'); [void]$fs.Seek($logMark, 'Begin')
        $text = (New-Object IO.StreamReader($fs)).ReadToEnd(); $fs.Close()
        $text -match "\|pid $accessPid\|[^\r\n]*Parsing run on thread \d+ completed"
    } 90)
    Start-Sleep -Seconds 1
    if ($indent) {
        $watch = Watch-Busy $hwnd 'Rubberduck - Indent Project'
        $started = Get-Date
        $indent.Execute()
        $busy = Stop-Watch-Busy $watch
        $took = [int]((Get-Date) - $started).TotalMilliseconds
        Check 'Indent Project locks the VBE against input while it runs' ($busy.SawDisabled) ("took ${took} ms; progress window seen: $($busy.SawProgress)")
        Check 'VBE usable again after Indent Project' (Wait-Until { [Busy]::IsEnabled([IntPtr]$hwnd) } 5)
    } else { Check 'Indent Project menu item found' $false }

    # --- toolbar placement is remembered across a reload (moved to the bottom edge, then restored at the end)
    $editBar = (Bars $vbe 'Rubberduck Editing')[0]
    $originalPosition = $editBar.Position; $originalRow = $editBar.RowIndex; $originalLeft = $editBar.Left; $originalTop = $editBar.Top
    $editBar.Position = 3   # msoBarBottom
    Start-Sleep -Milliseconds 500
    $stateBar = (Bars $vbe 'Rubberduck')[0]
    $stateBefore = "$($stateBar.Position)/$($stateBar.Top)/$($stateBar.Left)"


    # --- VBE icon and AI window
    $iconFile = Join-Path $env:APPDATA 'Rubberduck\CodeTools\VbeIcon.txt'
    $branded = -not (Test-Path $iconFile) -or -not (Select-String -Path $iconFile -Pattern 'Kind=Office' -Quiet)
    if ($branded) {
        Start-Sleep 3; $ourIcon = [UiIcon]::Get($hwnd)
        Check 'VBE window has its own icon' ($ourIcon -ne 0) $ourIcon
    }
    $aiMenu = $null; foreach ($c in (Bars $vbe 'Rubberduck Code Tools')[0].Controls) { if ($c.Caption -eq 'AI') { $aiMenu = $c } }
    Check 'AI menu on the Code Tools toolbar' ($null -ne $aiMenu)
    if ($aiMenu) {
        $aiMenu.Controls.Item(1).Execute()
        Check 'AI window opens from the menu' (Wait-Until { [UiIcon]::Find('Rubberduck - AI Assistant') -ne [IntPtr]::Zero } 10)
        Start-Sleep 1; $ai = [UiIcon]::Find('Rubberduck - AI Assistant')
        if ($ai -ne [IntPtr]::Zero) { [UiNative]::Capture($ai, (Join-Path $OutDir '27-ai-assistant.png')); [void][UiIcon]::PostMessage($ai, 0x10, [IntPtr]::Zero, [IntPtr]::Zero) }
    }

    # --- tools that open a window
    function Tool([string]$group, [string]$title) { $where = if ($group -in 'Windows', 'AI') { Find-Popup $vbe.CommandBars.Item('Menu Bar').Controls 'Rubberduck' } else { (Bars $vbe 'Rubberduck Code Tools')[0] }; foreach ($t in (Find-Popup $where.Controls $group).Controls) { if ($t.Caption -eq $title) { return $t } } }
    foreach ($item in @(@('SQL', 'Run SQL...', 'Rubberduck - Run SQL (read only)'), @('SQL', 'Check Saved Queries and Links', 'Rubberduck - Saved Queries and Links'), @('Application', 'Find Unused Objects and Fields', 'Rubberduck - Names that Occur Nowhere'),
            @('Git', 'Project Guide for AI Tools (AGENTS.md)', 'Rubberduck - AGENTS'), @('Application', 'Where Used...', 'Rubberduck - Where Used'), @('Application', 'Rename in Application...', 'Rubberduck - Rename in Application'), @('Application', 'Build...', 'Rubberduck - Build'), @('Editing', 'Edit Selected Lines...', 'Rubberduck - Edit Line'),
            @('History', 'Versions of Module...', ("Rubberduck - Versions of " + $vbe.ActiveCodePane.CodeModule.Parent.Name)), @('Checks', 'Error Handling of Module', ("Rubberduck - Error Handling - " + $vbe.ActiveCodePane.CodeModule.Parent.Name)), @('Windows', 'VBE Icon...', 'Rubberduck - VBE Icon'), @('AI', 'Settings...', 'Rubberduck - AI Settings'))) {
        $button = Tool $item[0] $item[1]
        if ($button) { $button.Execute() }
        Check "$($item[0]) > $($item[1]) opens" (Wait-Until { [UiIcon]::Find($item[2]) -ne [IntPtr]::Zero } 25)
        $window = [UiIcon]::Find($item[2])
        if ($window -ne [IntPtr]::Zero) { [void][UiIcon]::PostMessage($window, 0x10, [IntPtr]::Zero, [IntPtr]::Zero) }
        [void](Wait-Until { [UiIcon]::Find($item[2]) -eq [IntPtr]::Zero } 8)
    }
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
    # Keys in a window next to the VBE: F5 runs the SQL (not VBA), Esc closes
    (Tool 'SQL' 'Run SQL...').Execute(); [void](Wait-Until { [UiIcon]::Find('Rubberduck - Run SQL (read only)') -ne [IntPtr]::Zero } 10); Start-Sleep 1
    [System.Windows.Forms.SendKeys]::SendWait('SELECT 1 AS One, 2 AS Two'); Start-Sleep -Milliseconds 500; [System.Windows.Forms.SendKeys]::SendWait('{F5}'); Start-Sleep 2
    $sqlWindow = [UiIcon]::Find('Rubberduck - Run SQL (read only)')
    $found = [System.Windows.Automation.AutomationElement]::FromHandle($sqlWindow).FindFirst('Descendants', (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, '1 records')))
    Check 'F5 runs the SQL in its window' ($null -ne $found)
    [System.Windows.Forms.SendKeys]::SendWait('{TAB}{TAB}'); Start-Sleep -Milliseconds 300; [System.Windows.Forms.SendKeys]::SendWait('{ESC}'); Start-Sleep 1
    Check 'Tab and Esc work in a window next to the VBE' ([UiIcon]::Find('Rubberduck - Run SQL (read only)') -eq [IntPtr]::Zero)

    # Alt+Enter: waits for the parser, then shows the results of the caret's line
    [void][UiInput]::Foreground($hwnd); Start-Sleep 1
    $vbe.ActiveCodePane.SetSelection(1, 1, 1, 1); $vbe.ActiveCodePane.Window.SetFocus(); Start-Sleep 1
    [System.Windows.Forms.SendKeys]::SendWait('%{ENTER}'); Start-Sleep 20; [System.Windows.Forms.SendKeys]::SendWait("{ESC}{ESC}"); Start-Sleep 1
    $vbe.ActiveCodePane.Window.SetFocus(); [System.Windows.Forms.SendKeys]::SendWait("%{ENTER}"); Start-Sleep 15
    $shot = New-Object System.Drawing.Bitmap 1000, 700; $g = [System.Drawing.Graphics]::FromImage($shot); $g.CopyFromScreen(0, 0, 0, 0, $shot.Size); $shot.Save((Join-Path $OutDir "28-quick-fixes.png")); $g.Dispose(); $shot.Dispose()
    [System.Windows.Forms.SendKeys]::SendWait('{ESC}{ESC}'); Start-Sleep 1

    # --- reload: disconnect and reconnect Rubberduck
    $rd.Connect = $false
    Check 'Toolbars removed on disconnect' (Wait-Until { (BarCount $vbe 'Rubberduck Editing') -eq 0 -and -not (TabWindowVisible $vbe) } 15)
    if ($branded) { Check 'Original VBE icon is back after disconnect' ([UiIcon]::Get($hwnd) -ne $ourIcon) }
    Check 'Edge bars removed and code area restored on disconnect' ((EdgeTabs $vbe).Count -eq 0) ("edge tabs left: " + (EdgeTabs $vbe).Count)
    $rd.Connect = $true
    Check 'Exactly one toolbar and one tab window after reconnect' (Wait-Until { (BarCount $vbe 'Rubberduck Editing') -eq 1 -and (TabWindowVisible $vbe) } 60) ("editing=" + (BarCount $vbe 'Rubberduck Editing'))
    Check 'Edge bars back once after reconnect' (Wait-Until { (EdgeTabs $vbe).Count -eq 3 } 15) ("edge tabs: " + (EdgeTabs $vbe).Count)
    Check 'Tabs repopulate after reconnect' (Wait-Until { (TabCaptions $vbe).Count -ge 1 } 15) ((TabCaptions $vbe) -join ', ')
    $editBar = (Bars $vbe 'Rubberduck Editing')[0]
    Check 'Editing toolbar comes back where the user left it' ($editBar.Position -eq 3) ("position after reload=$($editBar.Position)")
    $stateBar = (Bars $vbe 'Rubberduck')[0]
    $stateAfter = "$($stateBar.Position)/$($stateBar.Top)/$($stateBar.Left)"
    Check 'The other Rubberduck toolbar keeps its exact place across the reload' ($stateAfter -eq $stateBefore) ("before=$stateBefore after=$stateAfter")
    # Put it back exactly (edge, row, offset): the placement saved on exit is the user's original one again.
    $editBar.Position = $originalPosition
    if ($originalPosition -eq 4) { $editBar.Left = $originalLeft; $editBar.Top = $originalTop } else { $editBar.RowIndex = $originalRow; $editBar.Left = $originalLeft }
    if ($mz) { Check 'MZ-Tools still connected after Rubberduck reload' ([bool]($mz -and $mz.Connect)) }
    Start-Sleep -Seconds 2
    Shot $hwnd '03-after-reload'
}
finally {
    if (Test-Path $autoHideBackup) { Move-Item $autoHideBackup $autoHideFile -Force }
    if (-not $KeepOpen) {
        try { $app.Quit(2) } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $exited = $false
        try { $exited = (Get-Process -Id $accessPid -ErrorAction Stop).WaitForExit(60000) } catch { $exited = $true }
        Check 'Access exits cleanly' $exited
        # Access saved the test's toolbar layout on exit: put the user's file back.
        if (Test-Path $barsBackup) { Move-Item $barsBackup $barsFile -Force } elseif (Test-Path $barsFile) { Remove-Item $barsFile }
    }
    if ($watcher) { Stop-Job $watcher; Remove-Job $watcher -Force }
    if (Test-Path $dialogLog) { Get-Content $dialogLog | ForEach-Object { Check 'No unexpected modal dialog' $false $_ } }
    $results | Export-Csv (Join-Path $OutDir 'ui-test-results.csv') -NoTypeInformation
    $failed = @($results | Where-Object { -not $_.Passed }).Count
    Write-Output "UI test: $($results.Count - $failed) passed, $failed failed."
}
