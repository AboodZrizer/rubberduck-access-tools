<# Uses the right-click menu and ribbon designers in a real VBE (UI automation, no mouse): makes a menu and a ribbon with a
   linked and a new procedure, opens the throw-away database again and presses the button of the ribbon. #>
param([string]$Out = (Join-Path $env:TEMP 'rd-menu-designers'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing
Add-Type -ReferencedAssemblies System.Drawing @'
using System; using System.Drawing; using System.Runtime.InteropServices;
public static class M { [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out int p); public static int Pid(int h) { int p; GetWindowThreadProcessId(new IntPtr(h), out p); return p; }
struct R { public int L, T, R2, B; } [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out R r); [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, int f);
public static void Shot(IntPtr h, string path) { R r; GetWindowRect(h, out r); using (var b = new Bitmap(r.R2 - r.L, r.B - r.T)) { using (var g = Graphics.FromImage(b)) { var dc = g.GetHdc(); PrintWindow(h, dc, 2); g.ReleaseHdc(dc); } b.Save(path); } } }
'@
Add-Type -ReferencedAssemblies UIAutomationClient, UIAutomationTypes, WindowsBase @'
public static class Press { public static void Later(System.Windows.Automation.AutomationElement e) { new System.Threading.Thread(() => { try { ((System.Windows.Automation.InvokePattern)e.GetCurrentPattern(System.Windows.Automation.InvokePattern.Pattern)).Invoke(); } catch {} }) { IsBackground = true }.Start(); } }
'@
Add-Type -ReferencedAssemblies Accessibility @'
using System; using System.Text; using System.Runtime.InteropServices;
public static class H { delegate bool E(IntPtr h, IntPtr p);
[DllImport("user32.dll")] static extern bool EnumWindows(E e, IntPtr p);
[DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, E e, IntPtr p);
[DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out int p);
[DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll")] public static extern bool IsWindowEnabled(IntPtr h);
[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, StringBuilder s);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, string s);
[DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string c, string t);
[DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid g, [MarshalAs(UnmanagedType.Interface)] out object o);
public static string Text(IntPtr h) { var s = new StringBuilder(4000); SendMessage(h, 13, (IntPtr)4000, s); return s.ToString(); }
static string Class(IntPtr h) { var s = new StringBuilder(200); GetClassName(h, s, 200); return s.ToString().ToUpperInvariant(); }
static string Name(IntPtr h) { var g = new Guid("618736E0-3C3D-11CF-810C-00AA00389B71"); object o; try { if (AccessibleObjectFromWindow(h, 0xFFFFFFFC, ref g, out o) == 0) return ((Accessibility.IAccessible)o).get_accName(0) ?? ""; } catch {} return ""; }
public static IntPtr Find(int pid, string title) { var r = IntPtr.Zero; EnumWindows((h, p) => { int q; GetWindowThreadProcessId(h, out q); if (q == pid && IsWindowVisible(h) && Text(h) == title) { r = h; return false; } return true; }, IntPtr.Zero); return r; }
public static IntPtr Child(IntPtr w, string name, string type) { var r = IntPtr.Zero; EnumChildWindows(w, (h, p) => { var c = Class(h); if (type != "" ? c.Contains(type) && Text(h).Replace("&", "") == name : !c.Contains("STATIC") && !c.Contains("BUTTON") && Name(h) == name) { r = h; return false; } return true; }, IntPtr.Zero); return r; }
public static void Set(IntPtr h, string text) { if (Class(h).Contains("COMBOBOX")) { var e = FindWindowEx(h, IntPtr.Zero, "Edit", null); if (e != IntPtr.Zero) { SendMessage(e, 0xB1, IntPtr.Zero, (IntPtr)(-1)); SendMessage(e, 0x100, (IntPtr)0x2E, (IntPtr)1); SendMessage(e, 0x303, IntPtr.Zero, IntPtr.Zero); foreach (var ch in text) PostMessage(e, 0x102, (IntPtr)ch, (IntPtr)1); System.Threading.Thread.Sleep(500); return; } } SendMessage(h, 12, IntPtr.Zero, text); }
public static string Titles(int pid) { var t = ""; EnumWindows((h, p) => { int q; GetWindowThreadProcessId(h, out q); if (q == pid && IsWindowVisible(h) && Text(h) != "") t += "[" + Text(h) + ": " + Statics(h) + "] "; return true; }, IntPtr.Zero); return t; }
public static string Statics(IntPtr w) { var t = ""; EnumChildWindows(w, (h, p) => { if (Class(h) == "STATIC") t += Text(h) + " "; return true; }, IntPtr.Zero); return t; }
public static IntPtr Tree(IntPtr w) { var r = IntPtr.Zero; EnumChildWindows(w, (h, p) => { if (Class(h).Contains("TREEVIEW")) { r = h; return false; } return true; }, IntPtr.Zero); return r; } }
'@
$AE = [System.Windows.Automation.AutomationElement]
function Prop($property, $value) { New-Object System.Windows.Automation.PropertyCondition($property, $value) }
function Window([string]$title, [int]$seconds = 20) {
    for ($i = 0; $i -lt $seconds * 4; $i++) { $w = [H]::Find($script:accessPid, $title); if ($w -ne [IntPtr]::Zero) { Start-Sleep -Milliseconds 700; return $w }; Start-Sleep -Milliseconds 250 }
    throw "No window '$title'; open: $([H]::Titles($script:accessPid))"
}
function Part($window, [string]$name, [string]$type = '') { $e = [H]::Child($window, $name, $type); if ($e -eq [IntPtr]::Zero) { throw "No '$name'" }; $e }
function Push($window, [string]$name) { [void][H]::PostMessage((Part $window $name 'BUTTON'), 0xF5, [IntPtr]::Zero, [IntPtr]::Zero); Start-Sleep -Milliseconds 1200 }
function Enter($window, [string]$name, [string]$text) { [H]::Set((Part $window $name), $text); Start-Sleep -Milliseconds 600 }
function Text($window, [string]$name) { [H]::Text((Part $window $name)) }
$failed = 0
function Check([string]$name, [bool]$ok, $detail = '') { if (-not $ok) { $script:failed++ }; '[{0}] {1} {2}' -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $name, $detail }
function Message { $w = Window 'Rubberduck - Menus and Ribbon'; $t = [H]::Statics($w); Push $w 'OK'; $t }
function Tool([string]$title, [string]$group = 'Menus and Ribbon') {
    foreach ($b in $script:app.VBE.CommandBars) { if ($b.Name -eq 'Rubberduck Code Tools') { foreach ($t in $b.Controls) { if ($t.Caption -eq 'Access') { foreach ($g in $t.Controls) { if ($g.Caption -eq $group) { foreach ($k in $g.Controls) { if ($k.Caption -eq $title) { $k.Execute(); return } } } } } } } }
    throw "No tool $title"
}
function Stop-App { try { $script:app.Quit(2) } catch {}; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:app); [GC]::Collect(); [GC]::WaitForPendingFinalizers(); $p = Get-Process -Id $script:accessPid -ErrorAction SilentlyContinue; if ($p -and -not $p.WaitForExit(20000)) { Stop-Process -Id $script:accessPid -Force } }

New-Item -ItemType Directory -Force $Out | Out-Null
$db = Join-Path $Out ('m' + [Guid]::NewGuid().ToString('N') + '.accdb')
$app = New-Object -ComObject Access.Application; $app.AutomationSecurity = 1; $accessPid = [M]::Pid($app.hWndAccessApp())
try {
    $app.NewCurrentDatabase($db)
    $c = $app.VBE.ActiveVBProject.VBComponents.Add(1); $c.Name = 'modA'; $c.CodeModule.DeleteLines(1, $c.CodeModule.CountOfLines)
    $c.CodeModule.InsertLines(1, "Option Compare Database`r`nPublic Hits As Long`r`nPublic Sub Hit()`r`n    Hits = Hits + 1`r`nEnd Sub`r`nPublic Function HitCount() As Long`r`n    HitCount = Hits`r`nEnd Function"); $app.DoCmd.Save(5, 'modA')
    $f = $app.CreateForm(); $formName = $f.Name; $app.DoCmd.Close(2, $formName, 1); $f = $null
    $app.CurrentDb().Execute('CREATE TABLE People (ID COUNTER PRIMARY KEY, FullName TEXT(50), City TEXT(30))', 128); $app.CurrentDb().Execute("INSERT INTO People (FullName, City) VALUES ('Lina Haddad', 'Amman')", 128); $app.CurrentDb().Execute("INSERT INTO People (FullName, City) VALUES ('Omar Saleh', 'Irbid')", 128)
    $f = $app.CreateForm(); $styleName = $f.Name; $f.RecordSource = 'People'; $f.DefaultView = 1; $f.Caption = 'People'; $app.RunCommand(36); $f.Section(1).Height = 600; $f.Section(0).Height = 500
    $k = $app.CreateControl($styleName, 100, 1, '', '', 120, 120, 3000, 400); $k.Caption = 'People'; $k.FontSize = 14; $k.ForeColor = 8421504
    foreach ($x in @(@('FullName', 120, 2400), @('City', 2640, 1800))) { $k = $app.CreateControl($styleName, 109, 0, '', $x[0], $x[1], 80, $x[2], 340); $k.Name = 'txt' + $x[0]; $k.FontName = 'Times New Roman'; $k.ForeColor = 255 }
    $k = $app.CreateControl($styleName, 104, 1, '', '', 5000, 120, 1300, 380); $k.Name = 'cmdNew'; $k.Caption = 'New person'; $k.FontName = 'Courier New'
    $k = $null; $f = $null; $app.DoCmd.Close(2, $styleName, 1)
    $app.VBE.MainWindow.Visible = $true
    for ($i = 0; $i -lt 90 -and @(foreach ($b in $app.VBE.CommandBars) { $b.Name }) -notcontains 'Rubberduck Code Tools'; $i++) { Start-Sleep 1 }
    Start-Sleep 5

    Tool 'Right-Click Menus...'; $w = Window 'Rubberduck - Right-Click Menus'
    Push $w 'New...'; $p = Window 'Rubberduck - New Menu'; Enter $p 'Name' 'mnuDemo'; Push $p 'OK'
    Push $w 'Add Button'; Check 'An item without a procedure cannot be saved' ((Text $w 'Problems') -match 'choose a procedure' -and -not [H]::IsWindowEnabled((Part $w 'Save' 'BUTTON'))) (Text $w 'Problems')
    Enter $w 'Caption' 'Hit it'; Enter $w 'Procedure' 'modA.Hit'
    Push $w 'Add Button'; Enter $w 'Caption' 'Fresh'; Enter $w 'Procedure' 'DoFresh'
    Check 'A new procedure is announced' ((Text $w 'Problems') -match 'Will be created: DoFresh') (Text $w 'Problems')
    [M]::Shot($w, (Join-Path $Out 'menus.png'))
    Push $w 'Help (F1)'; $p = Window 'Rubberduck - Help: Right-Click Menus'; Check 'Menu help opens' ((Text $p 'Help text') -match 'First steps'); Push $p 'Close'
    Push $w 'Save'; $m = Message; Check 'Menus saved' ($m -match '1 menus are saved' -and $m -notmatch 'could not') $m
    $bar = $app.CommandBars.Item('mnuDemo'); $bar.Controls.Item(1).Execute(); Start-Sleep 1; Check 'The menu runs the procedure' ($app.Run('HitCount') -eq 1); $bar = $null
    $code = $app.VBE.ActiveVBProject.VBComponents.Item('mod_MenuActions').CodeModule; Check 'The new procedure is there' ($code.Lines(1, $code.CountOfLines) -match 'Public Sub DoFresh\(\)'); $code = $null
    Tool 'Attach Right-Click Menu...'; $p = Window 'Rubberduck - Attach Right-Click Menu'; Push $p 'OK'; $p = Window "Rubberduck - Attach to $formName"; Push $p 'OK'; $m = Message; Check 'Menu attached' ($m -match 'opens with a right click') $m

    Tool 'Ribbon Designer...'; $w = Window 'Rubberduck - Ribbon Designer'
    Push $w 'New...'; $p = Window 'Rubberduck - New Ribbon'; Enter $p 'Label of its first tab' 'RDDemo'; Push $p 'OK'
    Check 'Ribbon without a procedure cannot be saved; its icon is known' ((Text $w 'Problems') -match '^Button .*choose a procedure\.$') (Text $w 'Problems')
    foreach ($down in 1, 2) { [void][H]::PostMessage([H]::Tree($w), 0x100, [IntPtr]0x28, [IntPtr]1); Start-Sleep -Milliseconds 600 }
    Enter $w 'label' 'RDPress'; Enter $w 'imageMso' 'NoSuchIcon'; Check 'A wrong icon is reported' ((Text $w 'Problems') -match "no icon 'NoSuchIcon'") (Text $w 'Problems')
    Enter $w 'imageMso' 'FileSave'; Enter $w 'onAction' 'modA.Hit'
    Check 'The fields explain themselves' ((Text $w 'Help for the field').Length -gt 20) (Text $w 'Help for the field')
    Push $w 'Help (F1)'; $p = Window 'Rubberduck - Help: Ribbon Designer'; Enter $p 'Search help' 'selectedIndex'; Check 'Help finds the parameters' ((Text $p 'Example') -match 'selectedId As String, selectedIndex As Integer'); [M]::Shot($p, (Join-Path $Out 'help.png')); Push $p 'Close'
    Check 'Ribbon can be saved' ([H]::IsWindowEnabled((Part $w 'Save' 'BUTTON'))) (Text $w 'Problems')
    [M]::Shot($w, (Join-Path $Out 'ribbon.png'))
    Push $w 'Save'; $m = Message; Check 'Ribbon saved' ($m -match '1 ribbons are saved') $m
    Tool 'Use Ribbon for Application, Form or Report...'; $p = Window 'Rubberduck - Use Ribbon'; Push $p 'OK'; $m = Message; Check 'Startup ribbon chosen' ($m -match 'Close and open') $m
    $code = $app.VBE.ActiveVBProject.VBComponents.Item('mod_Ribbon').CodeModule; Check 'The wrapper calls the procedure' ($code.Lines(1, $code.CountOfLines) -match 'Public Sub Ribbon_button1\(control As Object\)\r\n.*\r\n    modA\.Hit')

    Tool 'Check Design of Forms and Reports' 'Design'; $p = Window 'Rubberduck - Design of Forms and Reports' 60; Check 'Design check opens' ($true); [M]::Shot($p, (Join-Path $Out 'design-check.png')); [void][H]::PostMessage($p, 0x10, [IntPtr]::Zero, [IntPtr]::Zero)
    Tool 'Style Forms and Reports...' 'Design'; $p = Window 'Rubberduck - Style Forms and Reports' 60; [M]::Shot($p, (Join-Path $Out 'style.png')); Push $p 'Style Ticked'
    $s = Window 'Rubberduck - Style' 60; $m = [H]::Statics($s); Push $s 'OK'; Check 'Forms styled' ($m -match '1 forms and reports have the new style' -and $m -notmatch 'refused') $m
    Tool 'Theme Designer...' 'Design'; $p = Window 'Rubberduck - Theme Designer' 60; [M]::Shot($p, (Join-Path $Out 'theme.png'))
    Enter $p 'Accent 1' '#FFEE00'; Start-Sleep 1; [M]::Shot($p, (Join-Path $Out 'theme-bad.png')); Check 'Theme designer opens and takes a colour' ([H]::Text((Part $p 'Accent 1')) -eq '#FFEE00')
    Push $p 'Close'; Start-Sleep 1; Check 'Theme designer closes' ([H]::Find($script:accessPid, 'Rubberduck - Theme Designer') -eq [IntPtr]::Zero)

    # Describe (AI), answered by a fake service on this computer: no key, nothing leaves the computer.
    $aiFile = Join-Path $env:APPDATA 'Rubberduck\CodeTools\Ai.txt'; $aiBackup = "$aiFile.designer-test"
    if (Test-Path $aiFile) { Copy-Item $aiFile $aiBackup -Force }
    New-Item -ItemType Directory -Force (Split-Path $aiFile) | Out-Null
    [IO.File]::WriteAllText($aiFile, "Enabled=True`r`nService=Local (Ollama, LM Studio)`r`nEndpoint=http://localhost:18765/v1/chat/completions`r`nModel=fake`r`nProtectedKey=`r`nAgreedHost=localhost`r`n")
    $request = Join-Path $Out 'ai-request.json'; Remove-Item $request -ErrorAction SilentlyContinue
    $server = Start-Job -ArgumentList $request -ScriptBlock { param($log)
        $l = New-Object Net.HttpListener; $l.Prefixes.Add('http://localhost:18765/'); $l.Start()
        $c = $l.GetContext(); $body = (New-Object IO.StreamReader($c.Request.InputStream)).ReadToEnd(); [IO.File]::WriteAllText($log, $body)
        $theme = '{"name":"Clinic Teal","colors":["1F2933","FFFFFF","0B4F55","F1F6F6","7FD1D8","2F855A","B7791F","C05621","2B6CB0","6B46C1","0E7C86","6B46C1"],"headingFont":"Segoe UI Semibold","bodyFont":"Segoe UI","arabicHeadingFont":"Tahoma","arabicBodyFont":"Tahoma","reasons":"Teal from the logo, calm neutrals, large contrast for older users."}'
        $reply = [Text.Encoding]::UTF8.GetBytes((@{ choices = @(@{ message = @{ role = 'assistant'; content = $theme }; finish_reason = 'stop' }) } | ConvertTo-Json -Depth 6))
        $c.Response.ContentType = 'application/json'; $c.Response.OutputStream.Write($reply, 0, $reply.Length); $c.Response.Close(); $l.Stop() }
    try {
        Start-Sleep 2
        Tool 'Theme Designer...' 'Design'; $p = Window 'Rubberduck - Theme Designer' 60
        Push $p 'Describe (AI)...'; $d = Window 'Rubberduck - Describe a Theme' 30
        Enter $d 'Description' 'A calm theme for a medical clinic, logo colour #0E7C86, Arabic users, many older people.'; Push $d 'Ask AI'
        for ($i = 0; $i -lt 40 -and [H]::Find($script:accessPid, 'Rubberduck - Describe a Theme') -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 500 }
        $why = Text $p 'Why these colours'
        Check 'The AI theme is shown with its reasons' ($why -match '^AI: Teal from the logo' -and $why -match 'Accent 1 made darker') $why
        Check 'Accent 1 was made readable' ((Text $p 'Accent 1') -ne '#7FD1D8') (Text $p 'Accent 1')
        $sent = if (Test-Path $request) { [IO.File]::ReadAllText($request) } else { '' }
        Check 'Only the description and the colours were sent' ($sent -match 'medical clinic' -and $sent -match '242424' -and $sent -notmatch 'modA|FullName|Lina Haddad|Form1') $sent.Length
        [M]::Shot($p, (Join-Path $Out 'theme-ai.png')); Push $p 'Close'
    }
    finally {
        Stop-Job $server -ErrorAction SilentlyContinue; Remove-Job $server -Force -ErrorAction SilentlyContinue
        if (Test-Path $aiBackup) { Move-Item $aiBackup $aiFile -Force } else { Remove-Item $aiFile -ErrorAction SilentlyContinue }
    }


    $code = $null; $c = $null; $app.DoCmd.RunCommand(126)
}
catch { Check 'Designers' $false "$_ $($_.ScriptStackTrace)" }
finally { Stop-App }
Start-Sleep 3
$app = New-Object -ComObject Access.Application; $app.AutomationSecurity = 1
try {
    $accessPid = [M]::Pid($app.hWndAccessApp()); $app.Visible = $true; $app.OpenCurrentDatabase($db); Start-Sleep 6
    Check 'The menu is still there' (@(foreach ($x in $app.CommandBars) { $x.Name }) -contains 'mnuDemo')
    $main = $AE::FromHandle([IntPtr]$app.hWndAccessApp())
    $tab = $main.FindFirst('Descendants', (Prop $AE::NameProperty 'RDDemo')); Check 'The ribbon tab is shown' ($null -ne $tab)
    $tab.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select(); Start-Sleep 2
    $button = $main.FindFirst('Descendants', (Prop $AE::NameProperty 'RDPress')); [M]::Shot([IntPtr]$app.hWndAccessApp(), (Join-Path $Out 'access.png'))
    [Press]::Later($button); Start-Sleep 3
    Check 'The ribbon button runs the procedure' ($app.Run('HitCount') -eq 1) "$($app.Run('HitCount'))"
    $app.DoCmd.OpenForm($styleName); Start-Sleep 2; [M]::Shot([IntPtr]$app.Screen.ActiveForm.Hwnd, (Join-Path $Out 'styled-form.png')); $app.DoCmd.Close(2, $styleName, 2)
    $app.VBE.MainWindow.Visible = $true; for ($i = 0; $i -lt 90 -and @(foreach ($b in $app.VBE.CommandBars) { $b.Name }) -notcontains 'Rubberduck Code Tools'; $i++) { Start-Sleep 1 }; Start-Sleep 3
    Tool 'Undo Last Styling' 'Design'; $s = Window 'Rubberduck - Undo Styling' 60; Push $s 'Yes'; $s = Window 'Rubberduck - Undo Styling' 60; $m = [H]::Statics($s); Push $s 'OK'; Check 'Styling undone' ($m -match '1 forms and reports are back') $m
    $app.DoCmd.OpenForm($styleName); Start-Sleep 2; [M]::Shot([IntPtr]$app.Screen.ActiveForm.Hwnd, (Join-Path $Out 'unstyled-form.png')); $app.DoCmd.Close(2, $styleName, 2)
}
catch { Check 'Ribbon in Access' $false "$_" }
finally { Stop-App }
"Menu designers: $failed failed. Pictures: $Out"
