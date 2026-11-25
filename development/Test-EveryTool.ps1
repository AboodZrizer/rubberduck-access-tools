<# Runs every button of the "Rubberduck Code Tools" toolbar on a throw-away database, the way a user would:
   photographs each window that opens, closes it, and lists what happened. A warning box is a message for the user;
   look at them all. Nothing is answered with OK, so nothing outside of the throw-away database changes.
   -Filter: only tools whose "Topic > Group > Title" matches. Screenshots and tools.csv go to -Out. #>
param([string]$Out = (Join-Path $env:TEMP 'rd-every-tool'), [string]$Filter = '.', [int]$Wait = 6)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
Add-Type -ReferencedAssemblies System.Drawing @'
using System; using System.Collections.Generic; using System.Drawing; using System.Runtime.InteropServices; using System.Text;
public static class W {
  delegate bool E(IntPtr h, IntPtr p);
  [DllImport("user32.dll")] static extern bool EnumWindows(E e, IntPtr p);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, E e, IntPtr p);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out int p);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr h);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern IntPtr GetWindow(IntPtr h, int c);
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out R r);
  [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, int f);
  struct R { public int L, T, R2, B; }
  public static string Text(IntPtr h) { var s = new StringBuilder(2000); GetWindowText(h, s, 2000); return s.ToString(); }
  public static string Class(IntPtr h) { var s = new StringBuilder(200); GetClassName(h, s, 200); return s.ToString(); }
  public static IntPtr[] Of(int pid) { var l = new List<IntPtr>(); EnumWindows((h, p) => { int q; GetWindowThreadProcessId(h, out q); R r; if (q == pid && IsWindowVisible(h) && IsWindowEnabled(h) && GetWindowRect(h, out r) && r.R2 - r.L > 60 && r.B - r.T > 40) l.Add(h); return true; }, IntPtr.Zero); return l.ToArray(); }
  public static string Box(IntPtr h) { var t = new List<string>(); EnumChildWindows(h, (c, p) => { if (Class(c) == "Static" && Text(c) != "") t.Add(Text(c)); return true; }, IntPtr.Zero); return string.Join(" ", t.ToArray()); }
  public static void Shot(IntPtr h, string path) { R r; GetWindowRect(h, out r); using (var b = new Bitmap(r.R2 - r.L, r.B - r.T)) { using (var g = Graphics.FromImage(b)) { var dc = g.GetHdc(); PrintWindow(h, dc, 2); g.ReleaseHdc(dc); } b.Save(path); } }
}
public static class P { [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out int p); public static int Of(int h) { int p; GetWindowThreadProcessId(new IntPtr(h), out p); return p; } }
'@
if (Test-Path $Out) { Remove-Item (Join-Path $Out '*') -Force -Include *.png, *.csv, *.accdb -ErrorAction SilentlyContinue }
New-Item -ItemType Directory -Force $Out | Out-Null
$db = Join-Path $Out ('t' + [Guid]::NewGuid().ToString('N') + '.accdb')
$app = New-Object -ComObject Access.Application
$accessPid = 0; $rows = @()
try {
    $app.NewCurrentDatabase($db); $accessPid = [P]::Of($app.hWndAccessApp())
    $d = $app.CurrentDb()
    $d.Execute('CREATE TABLE Customers (ID COUNTER PRIMARY KEY, Title TEXT(50) NOT NULL, Born DATETIME)'); $d.Execute("INSERT INTO Customers (Title) VALUES ('a')")
    [void]$d.CreateQueryDef('qryCustomers', 'SELECT ID, Title FROM Customers'); [void]$d.CreateQueryDef('qryBroken', 'SELECT Nope FROM Customers')
    $f = $app.CreateForm(); $n = $f.Name; $f.RecordSource = 'Customers'; $b = $app.CreateControl($n, 109, 0); $b.Name = 'txtTitle'; $b.ControlSource = 'Title'; $app.DoCmd.Close(2, $n, 1); $f = $null; $b = $null
    $vbe = $app.VBE
    $c = $vbe.ActiveVBProject.VBComponents.Add(1); $c.Name = 'modDemo'; $m = $c.CodeModule; $m.DeleteLines(1, $m.CountOfLines)
    $m.InsertLines(1, "Option Compare Database`r`nOption Explicit`r`nPrivate Declare PtrSafe Function GetTickCount Lib `"kernel32`" () As Long`r`n`r`nPublic Function Twice(ByVal n As Long) As Long`r`n    Dim r As Long`r`n    r = n * 2`r`n    Twice = r`r`nEnd Function`r`n`r`nPublic Sub Demo()`r`n    Dim s As String`r`n    s = `"SELECT Title, Nope FROM Customers`"`r`n    Debug.Print Twice(2), s`r`nEnd Sub`r`n")
    $app.DoCmd.Save(5, 'modDemo')
    $vbe.MainWindow.Visible = $true; $vbe.MainWindow.WindowState = 2
    $bar = $null
    for ($i = 0; $i -lt 90 -and -not $bar; $i++) { Start-Sleep 1; foreach ($x in $vbe.CommandBars) { if ($x.Name -eq 'Rubberduck Code Tools') { $bar = $x } } }
    $c.CodeModule.CodePane.Show(); $c.CodeModule.CodePane.SetSelection(7, 5, 7, 5); Start-Sleep 3
    foreach ($x in $vbe.CommandBars) { if ($x.Name -eq 'Rubberduck') { foreach ($k in $x.Controls) { $k.Execute(); break } } }
    Start-Sleep 25
    $all = New-Object System.Collections.ArrayList
    function Walk($controls, $path) { foreach ($k in $controls) { if ($k.Type -eq 10) { Walk $k.Controls (@($path) + $k.Caption) } else { [void]$all.Add([pscustomobject]@{ Path = ((@($path) + $k.Caption) -join ' > '); Tag = $k.Tag }) } } }
    Walk $bar.Controls @()
    $extra = @(foreach ($k in $vbe.CommandBars.Item('Menu Bar').Controls) { if ($k.Caption -match 'bberduck') { $menu = $k } })
    $main = [IntPtr]$vbe.MainWindow.HWnd
    $number = 0
    foreach ($item in $all) {
        $number++
        if ($item.Path -notmatch $Filter) { continue }
        $c.CodeModule.CodePane.Show(); $c.CodeModule.CodePane.SetSelection(7, 5, 7, 5)
        $before = [W]::Of($accessPid)
        $text = $c.CodeModule.Lines(1, $c.CodeModule.CountOfLines)
        $button = $vbe.CommandBars.FindControl([Type]::Missing, [Type]::Missing, $item.Tag)
        if (-not $button) { $rows += [pscustomobject]@{ N = $number; Tool = $item.Path; Result = 'BUTTON NOT FOUND'; Detail = '' }; continue }
        $enabled = $button.Enabled; $button.Execute()
        $seen = @(); $until = (Get-Date).AddSeconds($Wait); $details = @()
        while ((Get-Date) -lt $until) {
            Start-Sleep -Milliseconds 500
            $new = @([W]::Of($accessPid) | Where-Object { $_ -notin $before -and [W]::Class($_) -notmatch 'MsoCommandBar|tooltips|Shadow|^IME|SysShadow|VbaWindow|F3 |SplitterBar' })
            if ($new.Count -eq 0) { if ($seen.Count) { break }; continue }
            Start-Sleep -Milliseconds 700
            foreach ($w in $new) {
                $class = [W]::Class($w); $title = [W]::Text($w)
                if ("$w" -notin $seen) {
                    $file = ('{0:00}-{1}.png' -f $number, ($seen.Count + 1))
                    try { [W]::Shot($w, (Join-Path $Out $file)) } catch {}
                    $owner = [W]::GetWindow($w, 4)
                    $details += "$title$(if ($class -eq '#32770') { ': ' + [W]::Box($w) }) [$class$(if ($owner -eq [IntPtr]::Zero) { ', NO OWNER' })]"
                    $seen += "$w"; $until = (Get-Date).AddSeconds($Wait)
                }
                [void][W]::PostMessage($w, 0x10, [IntPtr]::Zero, [IntPtr]::Zero)
                if ($class -eq '#32770') { [void][W]::PostMessage($w, 0x111, [IntPtr]2, [IntPtr]::Zero) }
            }
        }
        $left = @([W]::Of($accessPid) | Where-Object { "$_" -in $seen })
        $changed = try { $c.CodeModule.Lines(1, $c.CodeModule.CountOfLines) -ne $text } catch { 'no module' }
        $rows += [pscustomobject]@{ N = $number; Tool = $item.Path; Result = "$(if (-not $enabled) { 'disabled ' })$(if ($seen.Count) { "$($seen.Count) window" } elseif ($changed) { 'code changed' } else { 'NOTHING SEEN' })$(if ($left.Count) { ' STILL OPEN' })"; Detail = ($details -join ' || ') }
        if ($changed) { $m = $c.CodeModule; $m.DeleteLines(1, $m.CountOfLines); $m.InsertLines(1, $text) }
    }
}
finally {
    try { $app.DoCmd.SetWarnings($false); $app.Quit(2) } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $process = if ($accessPid) { Get-Process -Id $accessPid -ErrorAction SilentlyContinue }
    if ($process -and -not $process.WaitForExit(20000)) { Stop-Process -Id $accessPid -Force }   # only the Access started here
    $rows | Export-Csv (Join-Path $Out 'tools.csv') -NoTypeInformation -Encoding UTF8
}
$rows | ForEach-Object { '{0,2} {1} => {2} {3}' -f $_.N, $_.Tool, $_.Result, $_.Detail }
