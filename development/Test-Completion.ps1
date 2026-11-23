<# Real-Access test of code completion: types into a throw-away database's VBE with Rubberduck loaded. Do not touch the keyboard while it runs. #>
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
. (Join-Path $PSScriptRoot 'UiInput.ps1')
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public static class Cw {
  delegate bool P(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(P p, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  public static bool Popup() { var f = false; EnumWindows((h, l) => { var t = new StringBuilder(64); GetWindowText(h, t, 64); if (t.ToString() == "Rubberduck completion" && IsWindowVisible(h)) f = true; return true; }, IntPtr.Zero); return f; }
}
'@
$work = Join-Path $env:TEMP 'rd-completion'; if (Test-Path $work) { Remove-Item $work -Recurse -Force }; New-Item -ItemType Directory $work | Out-Null
$shots = Join-Path $PSScriptRoot '..\docs\screenshots'
$failed = 0; $count = 0; $done = $false
function Check([string]$name, [bool]$ok, $detail = "") { $script:count++; if (-not $ok) { $script:failed++; Shot ("fail-" + $script:count) }; '[{0}] {1} {2}' -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $name, $(if (-not $ok) { $detail } else { '' }) }
$bars = Join-Path $env:APPDATA 'Rubberduck\CommandBars.xml'; $barsBackup = Join-Path $work 'CommandBars.xml'; if (Test-Path $bars) { Copy-Item $bars $barsBackup }
$app = New-Object -ComObject Access.Application
$accessPid = (Get-Process MSACCESS | Sort-Object StartTime -Descending | Select-Object -First 1).Id
try {
    $app.NewCurrentDatabase((Join-Path $work 'test.accdb'))
    $db = $app.CurrentDb()
    $db.Execute('CREATE TABLE tblCustomers (CustomerID COUNTER PRIMARY KEY, CustomerName TEXT(50), [Post Code] TEXT(10))', 128)
    $db.Execute('CREATE TABLE tblOrders (OrderID COUNTER PRIMARY KEY, CustomerID LONG)', 128)
    $app.RefreshDatabaseWindow()
    $form = $app.CreateForm(); $formName = $form.Name; $form.RecordSource = 'tblCustomers'
    $box = $app.CreateControl($formName, 109, 0); $box.Name = 'txtCustomer'
    $form.HasModule = $true; $app.DoCmd.Close(2, $formName, 1)
    $vbe = $app.VBE; $vbe.MainWindow.Visible = $true
    $component = $vbe.ActiveVBProject.VBComponents.Add(1); $component.Name = 'modTest'
    $module = $component.CodeModule
    $rd = $null; foreach ($a in $vbe.Addins) { if ($a.ProgId -eq 'Rubberduck.Extension') { $rd = $a } }
    for ($i = 0; $i -lt 60 -and -not ($rd.Connect -and @(foreach ($b in $vbe.CommandBars) { $b.Name }) -contains 'Rubberduck Code Tools'); $i++) { Start-Sleep 1 }
    Start-Sleep 8
    $hwnd = [IntPtr]$vbe.MainWindow.HWnd

    # Sets the procedure's body to one line, puts the caret at its end, types, and returns the body.
    function Put([string[]]$body, $target = $script:module) {
        if ($target.CountOfLines -gt 0) { $target.DeleteLines(1, $target.CountOfLines) }
        $target.InsertLines(1, "Sub Test()`r`n" + ($body -join "`r`n") + "`r`nEnd Sub")
        $target.CodePane.Show(); $target.CodePane.Window.SetFocus()
        if ([UiInput]::Front() -ne $script:hwnd) { [void][UiInput]::Foreground($script:hwnd); Start-Sleep -Milliseconds 300; [System.Windows.Forms.SendKeys]::SendWait("{ESC}"); $target.CodePane.Window.SetFocus() }
        $line = 1 + $body.Count; $column = $target.Lines($line, 1).Length + 1
        $target.CodePane.SetSelection($line, $column, $line, $column)
        Start-Sleep -Milliseconds 400
    }
    # SendKeys does not wait for another process: poll until its input queue has been worked off.
    function Send-Keys([string]$keys, [int]$wait = 700) {
        [System.Windows.Forms.SendKeys]::SendWait($keys)
        $p = Get-Process -Id $script:accessPid; $quiet = 0; $until = (Get-Date).AddSeconds(8)
        while ($quiet -lt 3 -and (Get-Date) -lt $until) { $p.Refresh(); $c = $p.TotalProcessorTime; Start-Sleep -Milliseconds 150; $p.Refresh(); if (($p.TotalProcessorTime - $c).TotalMilliseconds -lt 60) { $quiet++ } else { $quiet = 0 } }
        Start-Sleep -Milliseconds $wait
        $ms = [int]((Get-Date) - $until.AddSeconds(-8)).TotalMilliseconds - $wait; if ($ms -gt 1500) { "  (busy $ms ms after $keys)" }
    }
    function Body($target = $script:module) { ($target.Lines(1, $target.CountOfLines) -replace "`r`n", '|') -replace '^.*?Sub Test\(\)\|', '' -replace '\|End Sub.*$', '' }
    function Shot([string]$name) { $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds; $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height; $g = [System.Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen(0, 0, 0, 0, $bmp.Size); $bmp.Save($(if ($name -like "fail*") { "$script:work\.png" } else { Join-Path $(if ($name -like 'fail*') { $script:work } else { $script:shots }) "$name.png" })); $g.Dispose(); $bmp.Dispose() }

    Put '    If 1 = 2 Then'; Send-Keys '{ENTER}'; Send-Keys 'Beep'
    Check 'Enter closes a block, caret indented inside' ((Body) -match '^    If 1 = 2 Then\|        Beep\|    End If$') (Body)
    Put @('    If 1 = 2 Then', '        Beep', '    End If'); $module.CodePane.SetSelection(2, 18, 2, 18); Send-Keys '{ENTER}'
    Check 'A closed block is left alone' (([regex]::Matches((Body), 'End If')).Count -eq 1) (Body)
    Put "    ' first words here"; $module.CodePane.SetSelection(2, 13, 2, 13); Send-Keys '{ENTER}'
    Check 'Enter splits a comment' ((Body) -eq "    ' first| ' words here".Replace('| ', '|    ')) (Body)
    Put '    Beep'; Send-Keys '{TAB}x' ; Check 'Tab works normally without a shortcut' ((Body) -match 'Beep +x') (Body)
    Put '    rsloop'; Send-Keys '{TAB}' 1200
    Check 'Tab expands a snippet' ((Body) -match 'Set rs = CurrentDb\.OpenRecordset\("TableName", dbOpenSnapshot\)') (Body)
    Send-Keys 'tblOrders'; Send-Keys '{ESC}' 300; Check 'The first value is selected' ((Body) -match 'OpenRecordset\("tblOrders"') (Body)
    Put '    fori'; Send-Keys '{TAB}' 1200; Send-Keys 'row{TAB}'; Send-Keys '2{TAB}'; Send-Keys '5{TAB}'; Send-Keys 'Beep'
    Check 'Tab moves through the values, repeated names follow' ((Body) -match '^    For row = 2 To 5\| +Beep\|    Next row$') (Body)

    Put '    x = '; Send-Keys 'DLookup{(}'; Send-Keys '"Cust' ; Send-Keys '{ESC}' 200
    Put '    Set rs = CurrentDb.OpenRecordset'; Send-Keys '{(}"tblC' 1500
    Check 'The list shows tables in OpenRecordset' ([Cw]::Popup()) (Body)
    Shot '26-completion'
    Send-Keys '{TAB}' 900
    Check 'Tab takes the table' ((Body) -match 'OpenRecordset\("tblCustomers"?') (Body)
    Check 'The list is closed' (-not [Cw]::Popup())
    Put @('    Set rs = CurrentDb.OpenRecordset("tblCustomers")', '    x = rs'); Send-Keys '!post' 1500
    Check 'Fields after rs!' ([Cw]::Popup()) (Body)
    Send-Keys '{ENTER}' 900; Check 'Enter takes the field with brackets' ((Body) -match 'rs!\[Post Code\]') (Body)
    Put '    s = '; Send-Keys '"SELECT OrderID FROM tblOrders WHERE cust' 1500
    Check 'Fields in SQL' ([Cw]::Popup()) (Body)
    Send-Keys '{DOWN}{UP}{TAB}' 900; Check 'SQL field inserted' ((Body) -match 'WHERE CustomerID') (Body)
    Put '    s = '; Send-Keys '"SELECT OrderID FROM tblO' 1500; Send-Keys '{ESC}' 300
    Check 'Esc closes the list and keeps the text' ((-not [Cw]::Popup()) -and (Body) -match 'FROM tblO"?$') (Body)
    $app.DoCmd.OpenForm($formName, 1); $app.Forms.Item($formName).Caption = 'unsaved'; $vbe.MainWindow.Visible = $true
    $formModule = $vbe.ActiveVBProject.VBComponents.Item("Form_$formName").CodeModule
    Put '    x = Me' $formModule; Send-Keys '!txt' 1800; Check 'Controls after Me!' ([Cw]::Popup()) (Body $formModule)
    Send-Keys '{TAB}' 900; Check 'Control inserted' ((Body $formModule) -match 'Me!txtCustomer') (Body $formModule)
    Put '    x = 1'; Send-Keys ' {+} 2' 600; Check 'Ordinary typing shows no list' ((-not [Cw]::Popup()) -and (Body) -match '1 \+ 2') (Body)
    $done = $true
}
finally {
    try { $app.Quit(2) } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    try { [void](Get-Process -Id $accessPid -ErrorAction Stop).WaitForExit(30000) } catch {}
    if (Test-Path $barsBackup) { Copy-Item $barsBackup $bars -Force }
    if (-not $done) { $failed++ }
    "Completion: $($count) checks, $failed failed."
}
