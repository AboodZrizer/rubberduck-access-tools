<# Real-Access test of the Access tools' back end on a throw-away database: export, stale files, import, schema,
   lookup rows and control rename. Add-ins are not needed; the classes run out of process. #>
param([string]$Bin = (Join-Path $PSScriptRoot '..\Rubberduck.Core\bin\Release\net462'))
$ErrorActionPreference = 'Stop'
$work = [IO.Path]::Combine((Get-Item -LiteralPath $env:LOCALAPPDATA).FullName, "Temp", "rd-access-tools")
if (Test-Path $work) { Remove-Item $work -Recurse -Force }
New-Item -ItemType Directory $work | Out-Null
$failed = 0; $done = $false
function Check([string]$name, [bool]$ok, $detail = '') { if (-not $ok) { $script:failed++ }; '[{0}] {1} {2}' -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $name, $detail }

Get-ChildItem $Bin -Filter *.dll | ForEach-Object { try { [void][Reflection.Assembly]::LoadFrom($_.FullName) } catch {} }
$loaded = { param($s, $e) $n = ($e.Name -split ',')[0]; [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq $n } | Select-Object -First 1 }
[AppDomain]::CurrentDomain.add_AssemblyResolve([ResolveEventHandler]$loaded)
$core = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'Rubberduck.Core' }
Add-Type -ReferencedAssemblies ((Get-ChildItem $Bin -Filter '*.dll' | Where-Object Name -match '^(Rubberduck\.Core|System\.IO\.Abstractions)').FullName + @('System.Data', 'System.Xml')) -TypeDefinition @'
public static class RdProgress {
  public static object Create(System.Type type) { return new Proxy(type).GetTransparentProxy(); }
  class Proxy : System.Runtime.Remoting.Proxies.RealProxy {
    public Proxy(System.Type t) : base(t) { }
    public override System.Runtime.Remoting.Messaging.IMessage Invoke(System.Runtime.Remoting.Messaging.IMessage m) {
      var call = (System.Runtime.Remoting.Messaging.IMethodCallMessage)m;
      var type = ((System.Reflection.MethodInfo)call.MethodBase).ReturnType;
      return new System.Runtime.Remoting.Messaging.ReturnMessage(type == typeof(bool) ? (object)false : null, null, 0, call.LogicalCallContext, call);
    }
  }
}
public static class RdSearch {
  // By reflection: the compiler of Windows PowerShell has no System.ValueTuple.
  public static string Code(System.Type gen, object table, string spec) {
    var search = gen.GetMethod("Search");
    var pair = search.GetParameters()[1].ParameterType.GetGenericArguments()[0];
    var list = (System.Collections.IList)System.Activator.CreateInstance(typeof(System.Collections.Generic.List<>).MakeGenericType(pair));
    var fields = (System.Collections.IEnumerable)table.GetType().GetProperty("Fields").GetValue(table, null);
    foreach (var s in spec.Split(';')) { var n = s.Split('=');
      foreach (var f in fields) if ((string)f.GetType().GetProperty("Name").GetValue(f, null) == n[0])
        list.Add(System.Activator.CreateInstance(pair, f, System.Enum.Parse(pair.GetGenericArguments()[1], n[1]))); }
    return (string)search.Invoke(null, new object[] { table, list }); } }
public static class RdRename {
  static object I(object o, string m, params object[] a) { try { return o.GetType().GetMethod(m).Invoke(o, a); } catch (System.Reflection.TargetInvocationException e) { throw new System.Exception(e.InnerException.ToString()); } }
  static void P(object o, string p, object v) { o.GetType().GetProperty(p).SetValue(o, v, null); }
  // "" when done, otherwise the problem
  public static string Run(System.Type accessType, object access, object files, string kind, string owner, string name, string newName, bool breakIt) {
    var asm = accessType.Assembly; var renamer = System.Activator.CreateInstance(asm.GetType("Rubberduck.CodeTools.AppRenamer"), new[] { access, files });
    var target = System.Activator.CreateInstance(asm.GetType("Rubberduck.CodeTools.AppTarget"));
    P(target, "Kind", System.Enum.Parse(asm.GetType("Rubberduck.CodeTools.AppKind"), kind)); P(target, "Owner", owner); P(target, "Name", name);
    var schema = I(access, "Schema");
    var texts = I(renamer, "Texts", schema, null, new System.Collections.Generic.List<string>());
    var hits = (System.Collections.IEnumerable)asm.GetType("Rubberduck.CodeTools.AppReferences").GetMethod("Find").Invoke(null, new[] { target, schema, texts });
    var hitType = asm.GetType("Rubberduck.CodeTools.AppHit");
    var list = (System.Collections.IList)System.Activator.CreateInstance(typeof(System.Collections.Generic.List<>).MakeGenericType(hitType));
    foreach (var h in hits) if ((bool)hitType.GetProperty("Certain").GetValue(h, null)) list.Add(h);
    var problem = (string)I(renamer, "Problem", target, newName, schema, list);
    if (problem != null) return problem;
    if (breakIt) { foreach (var h in list) { var part = hitType.GetProperty("Part").GetValue(h, null); var text = part.GetType().GetProperty("Owner").GetValue(part, null); if (text.GetType().GetProperty("Kind").GetValue(text, null).ToString() == "Form") { P(text, "Name", "NoSuchForm"); ((string[])text.GetType().GetProperty("Lines").GetValue(text, null))[0] = "garbage"; } } }
    I(renamer, "Rename", target, newName, list); return ""; } }
public static class RdMore {
  static object S(System.Reflection.Assembly asm, string type, string m, params object[] a) { try { return asm.GetType("Rubberduck.CodeTools." + type).GetMethod(m, (System.Reflection.BindingFlags)(-1)).Invoke(null, a); } catch (System.Reflection.TargetInvocationException e) { throw new System.Exception(e.InnerException.Message); } }
  static object I(object o, string m, params object[] a) { try { return o.GetType().GetMethod(m).Invoke(o, a); } catch (System.Reflection.TargetInvocationException e) { throw new System.Exception(e.InnerException.Message); } }
  public static string Sql(System.Reflection.Assembly asm, object access, string sql) { System.Func<string, string> ask = n => "1"; var t = (System.Data.DataTable)S(asm, "SqlRunForm", "Read", access, sql, ask); var r = t.Columns.Count + " columns"; foreach (System.Data.DataRow row in t.Rows) r += "|" + string.Join(",", System.Array.ConvertAll(row.ItemArray, x => System.Convert.ToString(x))); return r; }
  public static string Build(System.Reflection.Assembly asm, object access, object files, string folder, string version, bool accde, string back) { return (string)I(System.Activator.CreateInstance(asm.GetType("Rubberduck.CodeTools.AppBuilder"), new[] { access, files }), "Build", folder, version, accde, back); }
  public static string Unused(System.Reflection.Assembly asm, object access, object files) {
    var renamer = System.Activator.CreateInstance(asm.GetType("Rubberduck.CodeTools.AppRenamer"), new[] { access, files }); var schema = I(access, "Schema");
    var texts = I(renamer, "Texts", schema, null, new System.Collections.Generic.List<string>());
    var m = asm.GetType("Rubberduck.CodeTools.AccessCheckToolSet").GetMethod("Unused", (System.Reflection.BindingFlags)(-1));
    var pair = m.GetParameters()[2].ParameterType.GetGenericArguments()[0];
    var objects = System.Activator.CreateInstance(typeof(System.Collections.Generic.List<>).MakeGenericType(pair));
    foreach (var o in (System.Collections.IEnumerable)I(access, "Objects")) { var t = (int)o.GetType().GetField("Item1").GetValue(o); if (t != 5) ((System.Collections.IList)objects).Add(System.Activator.CreateInstance(pair, t, o.GetType().GetField("Item4").GetValue(o))); }
    var s = ""; foreach (var r in (System.Collections.IEnumerable)m.Invoke(null, new[] { schema, texts, objects, I(renamer, "StartObjects") })) s += r + ";"; return s; } }
public static class RdApp {
  public static object Call(object target, string name, object[] a) {
    var m = target.GetType().GetMethod(name); var p = m.GetParameters(); var b = new object[p.Length];
    for (int i = 0; i < p.Length; i++) { var t = p[i].ParameterType; var o = i < a.Length ? a[i] : null; var ps = o as System.Management.Automation.PSObject; if (ps != null) o = ps.BaseObject;
      b[i] = t.IsInterface && t.Name == "IProgressReporter" ? RdProgress.Create(t) : t == typeof(int) ? System.Convert.ToInt32(o) : t == typeof(string) ? System.Convert.ToString(o) : o; }
    try { return m.Invoke(target, b); } catch (System.Reflection.TargetInvocationException e) { throw new System.Exception(e.InnerException.ToString()); } }
  public static System.Func<object> Get(object app) { return () => app; } }
'@
$progress = $null
$type = $core.GetType('Rubberduck.CodeTools.AccessApplication')

$app = New-Object -ComObject Access.Application
$accessPid = (Get-Process MSACCESS | Sort-Object StartTime -Descending | Select-Object -First 1).Id
try {
    $app.NewCurrentDatabase((Join-Path $work 'test.accdb'))
    $db = $app.CurrentDb()
    $db.Execute('CREATE TABLE Status (ID COUNTER PRIMARY KEY, Title TEXT(50) NOT NULL)', 128)
    $db.Execute("INSERT INTO Status (Title) VALUES ('In progress')", 128)
    [void]$db.CreateQueryDef('qryStatus', 'SELECT ID, Title FROM Status WHERE MyCheck(ID);')
    $form = $app.CreateForm(); $formName = $form.Name
    $box = $app.CreateControl($formName, 109, 0); $box.Name = 'txtOld'
    $calc = $app.CreateControl($formName, 109, 0); $calc.Name = 'txtCalc'; $calc.ControlSource = '=[txtOld] & "x"'
    $form.HasModule = $true
    $form.Module.InsertLines($form.Module.CountOfLines + 1, "Private Sub txtOld_AfterUpdate()`r`n    Me.txtOld = 1`r`nEnd Sub")
    $app.DoCmd.Close(2, $formName, 1)
    $component = $app.VBE.ActiveVBProject.VBComponents.Add(2); $component.Name = 'clsArabic'
    $component.CodeModule.InsertLines($component.CodeModule.CountOfLines + 1, "' caf" + [char]0xE9 + "`r`nPublic Function Answer() As Long`r`n    Answer = 42`r`nEnd Function")
    $app.DoCmd.Save(5, 'clsArabic')

    $files = [Activator]::CreateInstance(([AppDomain]::CurrentDomain.GetAssemblies() | ForEach-Object { try { $_.GetType('System.IO.Abstractions.FileSystem') } catch {} } | Where-Object { $_ } | Select-Object -First 1))
    $ctor = $type.GetConstructors() | Where-Object { $_.GetParameters()[0].ParameterType.Name -like 'Func*' }
    $raw = $app.PSObject.BaseObject
    $access = $ctor.Invoke(@([RdApp]::Get($raw), $files))
    function Call([string]$name, [object[]]$a) { [RdApp]::Call($access, $name, $a) }

    $out = Join-Path $work 'export'
    $result = Call 'Export' @($out, $progress)
    Check 'Export reports no failures' ($result.Item2.Count -eq 0) ($result.Item2 -join '; ')
    $names = @(Get-ChildItem $out -Recurse -File | ForEach-Object Name) | Sort-Object
    Check 'Every object is exported' (($names -join ',') -eq "clsArabic.bas.txt,$formName.form.txt,qryStatus.sql,Status.table.txt") ($names -join ',')
    New-Item (Join-Path $out 'forms\Gone.form.txt') -Value x | Out-Null
    $hashes = Get-ChildItem $out -Recurse -File -Exclude Gone* | Get-FileHash | ForEach-Object Hash
    [void](Call 'Export' @($out, $progress))
    Check 'A second export removes stale files and changes nothing else' ((-not (Test-Path (Join-Path $out 'forms\Gone.form.txt'))) -and -not (Compare-Object $hashes (Get-ChildItem $out -Recurse -File | Get-FileHash | ForEach-Object Hash)))

    $schema = Call 'Schema' @()
    $table = $schema.Tables | Where-Object Name -eq 'Status'
    Check 'Schema: key, autonumber, required' ($table.Fields[0].PrimaryKey -and $table.Fields[0].AutoNumber -and $table.Fields[1].Required)
    $rows = Call 'LookupRows' @($table)
    Check 'Lookup rows' ($rows.Count -eq 1 -and $rows[0].Item2 -eq 'In progress')

    function Rename($kind, $owner, $name, $new, $break = $false) { [RdRename]::Run($type, $access, $files.PSObject.BaseObject, $kind, $owner, $name, $new, $break) }
    $why = Rename 'Control' $formName 'txtOld' 'txtNew'
    $text = Call 'ObjectText' @(2, $formName)
    Check 'Control and its expressions renamed' ($why -eq '' -and $text -match 'Name ="txtNew"' -and $text -match '=\[txtNew\]' -and $text -notmatch 'Name ="txtOld"' -and $text -match 'txtNew_AfterUpdate') $why

    $app.DoCmd.DeleteObject(2, $formName); $app.DoCmd.DeleteObject(5, 'clsArabic'); $app.DoCmd.DeleteObject(1, 'qryStatus')
    foreach ($f in (Call 'ImportFiles' @($out))) { Call 'Import' @($f.Item1, $f.Item2, $f.Item3) }
    $again = Join-Path $work 'again'
    [void](Call 'Export' @($again, $progress))
    foreach ($f in Get-ChildItem $out -Recurse -File) {
        $other = Join-Path $again $f.FullName.Substring($out.Length + 1)
        Check "Round trip $($f.Name)" ((Test-Path $other) -and (Get-FileHash $f.FullName).Hash -eq (Get-FileHash $other).Hash)
    }
    Check 'Imported class module is a class' ($app.VBE.ActiveVBProject.VBComponents.Item('clsArabic').Type -eq 2)

    # Incremental export, options, data and pass-through queries
    $git = Join-Path $work 'git'; New-Item -ItemType Directory $git | Out-Null
    $indexOf = $type.GetMethods([Reflection.BindingFlags]'Instance,NonPublic') | Where-Object { $_.Name -eq 'Index' -and $_.GetParameters().Count -eq 2 }
    function GitExport { $ix = $indexOf.Invoke($access, @([string]$git, [string](Join-Path $work 'index'))); Call "ExportChanged" @($git, $progress, $ix) }
    function Unchanged { $type.GetProperty('Unchanged').GetValue($access, $null) }
    [IO.File]::WriteAllText((Join-Path $git 'rubberduck-export.txt'), "skip = clsArab*`r`ndata = Status`r`n")
    $db = $app.CurrentDb(); $q = $db.CreateQueryDef('qPass'); $q.Connect = 'ODBC;DSN=Shop;UID=u;PWD=secret1'; $q.SQL = 'SELECT GETDATE() AS d'; $q.ReturnsRecords = $true; $q.ODBCTimeout = 33; $q = $null
    $r = GitExport; $first = Unchanged
    $forms = @(Get-ChildItem (Join-Path $git 'forms')).Count
    Check 'Git export without failures' ($r.Item2.Count -eq 0 -and $first -eq 0) ($r.Item2 -join '; ')
    Check 'Skipped object, data and connection variables' (-not (Test-Path "$git\modules\clsArabic.bas.txt") -and [IO.File]::ReadAllText("$git\data\Status.data.tsv") -eq "ID`tTitle`r`n1`tIn progress`r`n" -and
        [IO.File]::ReadAllText("$git\queries\qPass.query.txt") -match 'Connect=\$\{CONNECT_SHOP\}\r\nReturnsRecords=True\r\nODBCTimeout=33' -and [IO.File]::ReadAllText("$git\.gitignore") -eq ".env`r`n")
    Check 'No password in the folder' (-not (Get-ChildItem $git -Recurse -File -Force | Select-String -SimpleMatch 'secret1') -and [IO.File]::ReadAllText("$git\.env") -match 'CONNECT_SHOP=ODBC;DSN=Shop;UID=u;PWD=\*\*\*')
    [void](GitExport); Check 'Unchanged forms are not exported again' ((Unchanged) -eq $forms -and $forms -gt 0) "$(Unchanged) of $forms"
    $formFile = "$git\forms\$formName.form.txt"; [IO.File]::AppendAllText($formFile, "' edited`r`n"); [void](GitExport)
    Check 'An edited file is written again' ((Unchanged) -eq $forms - 1 -and [IO.File]::ReadAllText($formFile) -notmatch "' edited")
    Start-Sleep -Milliseconds 1100
    $app.DoCmd.OpenForm($formName, 1); $app.Forms.Item($formName).Caption = 'Changed caption'; $app.DoCmd.Close(2, $formName, 1); [void](GitExport)
    Check 'A changed design is exported' ((Unchanged) -eq $forms - 1 -and [IO.File]::ReadAllText($formFile) -match 'Changed caption')
    Start-Sleep -Milliseconds 1100
    $app.DoCmd.OpenForm($formName, 1); $m = $app.Forms.Item($formName).Module; $m.InsertLines($m.CountOfLines + 1, "' new code line"); $m = $null; $app.DoCmd.Close(2, $formName, 1); [void](GitExport)
    Check 'Changed code is exported' ((Unchanged) -eq $forms - 1 -and [IO.File]::ReadAllText($formFile) -match 'new code line')
    $changed = { $list = $type.GetMethod('ImportFiles').Invoke($access, @([string]$git)); @($type.GetMethod('Changed').Invoke($access, [object[]]($list.PSObject.BaseObject, [string]$again))) }
    [void](Call 'Export' @($again, $progress))
    Check 'Nothing differs after the export' ((& $changed).Count -eq 0) ((& $changed | ForEach-Object Item2) -join ', ')
    [IO.File]::WriteAllText("$git\queries\qryStatus.sql", "SELECT ID FROM Status;`r`n")
    Check 'Only the changed object is imported' (((& $changed | ForEach-Object Item2) -join ',') -eq 'qryStatus')
    $db.QueryDefs.Refresh(); Call 'Import' @(1, 'qPass', "$git\queries\qPass.sql")
    Check 'Import keeps the password of a pass-through query' ($app.CurrentDb().QueryDefs.Item('qPass').Connect -eq 'ODBC;DSN=Shop;UID=u;PWD=secret1')
    $app.DoCmd.DeleteObject(1, 'qPass'); Call 'Import' @(1, 'qPass', "$git\queries\qPass.sql")
    $q = $app.CurrentDb().QueryDefs.Item('qPass')
    Check 'A deleted pass-through query comes back' ($q.Connect -match 'DSN=Shop' -and $q.Connect -notmatch '\*' -and $q.ODBCTimeout -eq 33 -and $q.SQL -match 'GETDATE') $q.Connect
    $q = $null; $app.DoCmd.DeleteObject(1, 'qPass')

    # All messages of DAO
    $errorCode = $core.GetType('Rubberduck.CodeTools.ErrorTextModule').GetField('Code').GetValue($null)
    $c = $app.VBE.ActiveVBProject.VBComponents.Add(1); $c.Name = 'mod_ErrorText'; $m = $c.CodeModule; if ($m.CountOfLines) { $m.DeleteLines(1, $m.CountOfLines) }; $m.InsertLines(1, $errorCode)
    $m.InsertLines($m.CountOfLines + 1, "Public Function TryErrorText() As String`r`n    On Error GoTo H`r`n    CurrentDb.Execute `"SELECT * FROM NoSuchTable`", 128`r`n    Exit Function`r`nH:`r`n    TryErrorText = Err.Number & `"|`" & ErrorText(Err.Number, Err.Description)`r`nEnd Function"); $app.DoCmd.Save(5, 'mod_ErrorText'); $m = $null; $c = $null
    $told = $app.Run('TryErrorText'); Check 'ErrorText keeps the error' ($told -match '^\d+\|.*\w') $told
    $app.DoCmd.DeleteObject(5, 'mod_ErrorText')


    # Design checks and styling
    $f = $app.CreateForm(); $styled = $f.Name; $f.DefaultView = 1; $app.RunCommand(36)  # acCmdFormHdrFtr: header and footer
    $f.Section(1).Height = 700; $f.Section(0).BackColor = 16777215
    $l = $app.CreateControl($styled, 100, 1, '', '', 100, 100, 1200, 400); $l.Name = 'lblTitle'; $l.Caption = 'Customers'
    $t1 = $app.CreateControl($styled, 109, 0, '', '', 100, 100, 1500, 315); $t1.Name = 'txtA'; $t1.ForeColor = 255
    $t2 = $app.CreateControl($styled, 109, 0, '', '', 900, 200, 1500, 315); $t2.Name = 'txtB'
    $l2 = $app.CreateControl($styled, 100, 0, '', '', 100, 900, 500, 300); $l2.Name = 'lblLong'; $l2.Caption = 'A caption that is much too long'
    $l3 = $app.CreateControl($styled, 100, 0, '', '', 100, 1400, 1500, 300); $l3.Name = 'lblPale'; $l3.Caption = 'Pale'; $l3.ForeColor = 14540253
    $b = $app.CreateControl($styled, 104, 0, '', '', 3000, 900, 1400, 400); $b.Name = 'cmdSave'; $b.Caption = 'Save'
    $f = $null; $l = $null; $t1 = $null; $t2 = $null; $l2 = $null; $l3 = $null; $b = $null; $app.DoCmd.Close(2, $styled, 1)
    $design = Call 'Design' @(2, $styled)
    $measure = [Func[string, string, double, bool, int]]{ param($text, $font, $size, $bold) $core.GetType('Rubberduck.CodeTools.DesignToolSet').GetMethod('Measure', [Reflection.BindingFlags]'Static,NonPublic').Invoke($null, @($text, $font, $size, $bold)) }
    $checks = $core.GetType('Rubberduck.CodeTools.DesignChecks')
    $found = @($checks.GetMethod('Find').Invoke($null, @($design, $measure)) | ForEach-Object { $_.ToString() })
    Check 'Design read' ($design.Controls.Count -eq 6 -and $design.Sections.Count -ge 3 -and ($design.Controls | Where-Object Name -eq 'cmdSave').Type -eq 104) "$($design.Controls.Count) controls"
    foreach ($expect in 'txtA: overlaps txtB', "lblLong: the caption", 'lblPale: is hard to read') { Check "Design check: $expect" (@($found | Where-Object { $_.StartsWith($expect) }).Count -eq 1) ($found -join ' | ') }
    $options = [Activator]::CreateInstance($core.GetType('Rubberduck.CodeTools.StyleOptions')); $options.FontSize = 10
    $plan = $core.GetType('Rubberduck.CodeTools.DesignStyle').GetMethod('Plan').Invoke($null, @($design, $options))
    $before = Call 'ObjectText' @(2, $styled); $backup = Join-Path $work 'styled.txt'; [IO.File]::WriteAllText($backup, $before)
    $refused = @(Call 'ApplyDesign' @(2, $styled, $plan)); Check 'Access accepts every style change' ($refused.Count -eq 0) ($refused -join ' | ')
    $after = Call 'Design' @(2, $styled); $b = $after.Controls | Where-Object Name -eq 'cmdSave'; $t1 = $after.Controls | Where-Object Name -eq 'txtA'
    Check 'Styled: theme colours, font, modern button' ($t1.ForeThemeColorIndex -eq 0 -and $t1.FontName -eq 'Segoe UI' -and $t1.FontSize -eq 10 -and $b.More['UseTheme'] -and $b.More['Shape'] -eq 1 -and $after.Section(1).BackThemeColorIndex -eq 4) "fore $($t1.ForeThemeColorIndex) $($t1.FontName) shape $($b.More['Shape'])"
    $found = @($checks.GetMethod('Find').Invoke($null, @($after, $measure)) | ForEach-Object { $_.ToString() })
    Check 'Styled: readable, no fixed colours' (-not ($found | Where-Object { $_ -match 'hard to read|fixed colours' })) ($found -join ' | ')
    $replan = $core.GetType('Rubberduck.CodeTools.DesignStyle').GetMethod('Plan').Invoke($null, @($after, $options))
    Check 'Styling again changes nothing' ($replan.Count -eq 0) (($replan | ForEach-Object { $_.ToString() }) -join ' | ')
    Call 'Import' @(2, $styled, $backup); $again = Call 'ObjectText' @(2, $styled)
    Check 'Undo puts the form back' (-not (Compare-Object (@($core.GetType('Rubberduck.CodeTools.AccessObjectText')::Normalize($again) -split "`r`n") -ne '') (@($core.GetType('Rubberduck.CodeTools.AccessObjectText')::Normalize($before) -split "`r`n") -ne ''))) ((Compare-Object ($before -split "`r`n") ($again -split "`r`n") | Select-Object -First 6 | ForEach-Object { "$($_.SideIndicator)$($_.InputObject)" }) -join ' ## ')
    $app.DoCmd.DeleteObject(2, $styled)

    # Right-click menus and ribbons
    function AddCode($name, $kind, $code) { $c = $app.VBE.ActiveVBProject.VBComponents.Add($kind); $c.Name = $name; $m = $c.CodeModule; if ($m.CountOfLines) { $m.DeleteLines(1, $m.CountOfLines) }; $m.InsertLines(1, $code); $app.DoCmd.Save(5, $name) }
    $menuCode = $core.GetType('Rubberduck.CodeTools.ContextMenuCode'); $itemType = $core.GetType('Rubberduck.CodeTools.ContextItem'); $menuType = $core.GetType('Rubberduck.CodeTools.ContextMenuModel')
    function NewItem($caption, $kind, $number, $procedure) { $i = [Activator]::CreateInstance($itemType); $i.Caption = $caption; $i.Kind = $kind; $i.Number = $number; $i.Procedure = $procedure; $i }
    $menu = [Activator]::CreateInstance($menuType); $menu.Name = 'mnuTest'
    $menu.Items.Add((NewItem ([string][char]0x0645 + 'a') 'Button' 3 'modMenu.Hit')); $sub = NewItem 'More' 'Menu' 0 ''; $sub.BeginGroup = $true; $sub.Items.Add((NewItem 'Inner' 'Button' 0 'Hit')); $menu.Items.Add($sub); $menu.Items.Add((NewItem 'Copy' 'Standard' 19 ''))
    $menuList = [Array]::CreateInstance($menuType, 1); $menuList[0] = $menu.PSObject.BaseObject
    AddCode 'modMenu' 1 "Option Compare Database`r`nPublic Hits As Long`r`nPublic Sub Hit()`r`n    Hits = Hits + 1`r`nEnd Sub`r`nPublic Function HitCount() As Long`r`n    HitCount = Hits`r`nEnd Function"
    AddCode 'mod_ContextMenus' 1 ($menuCode.GetMethod('Generate').Invoke($null, @(, $menuList)))
    Call 'RunProcedure' @('CreateContextMenus'); Call 'RunProcedure' @('CreateContextMenus')
    $bar = $app.CommandBars.Item('mnuTest'); $bar.Controls.Item(1).Execute(); $bar.Controls.Item(2).Controls.Item(1).Execute(); Start-Sleep -Milliseconds 500
    Check 'Menu items run their procedures' ($app.Run('HitCount') -eq 2) "$($app.Run('HitCount')) hits"
    Check 'Menu has its items' ($bar.Controls.Count -eq 3 -and $bar.Controls.Item(1).Caption -eq ([string][char]0x0645 + 'a') -and $bar.Controls.Item(2).BeginGroup -and $bar.Controls.Item(3).Id -eq 19 -and $bar.Controls.Item(1).FaceId -eq 3)
    $bar = $null
    Call 'SetDesignProperty' @(2, $formName, $null, 'ShortcutMenuBar', 'mnuTest'); Check 'Menu attached to the form' ((Call 'ObjectText' @(2, $formName)) -match 'ShortcutMenuBar ="mnuTest"')
    $controlName = (Call 'ControlNames' @(2, $formName))[0]
    Call 'SetDesignProperty' @(2, $formName, $controlName, 'ShortcutMenuBar', 'mnuTest'); Check 'Menu attached to a control' (([regex]::Matches((Call 'ObjectText' @(2, $formName)), 'ShortcutMenuBar ="mnuTest"')).Count -eq 2) $controlName
    Call 'SetDesignProperty' @(2, $formName, $controlName, 'ShortcutMenuBar', ''); Call 'SetDesignProperty' @(2, $formName, $null, 'ShortcutMenuBar', ''); Check 'Menu detached' ((Call 'ObjectText' @(2, $formName)) -notmatch 'ShortcutMenuBar ="m')
    Call 'DeleteCommandBar' @('mnuTest'); Check 'Menu deleted' (-not (@(foreach ($x in $app.CommandBars) { $x.Name }) -contains 'mnuTest'))
    $app.DoCmd.DeleteObject(5, 'mod_ContextMenus')

    Check 'No ribbons at first' ((Call 'Ribbons' @()).Count -eq 0)
    $xml = $core.GetType('Rubberduck.CodeTools.RibbonXml').GetMethod('New').Invoke($null, @('Home'))
    Call 'SaveRibbon' @("it's", $xml); Call 'SaveRibbon' @('rbnB', $xml); Call 'SaveRibbon' @("it's", ($xml -replace 'HappyFace', 'Copy'))
    $ribbons = Call 'Ribbons' @(); Check 'Ribbons saved and replaced' ($ribbons.Count -eq 2 -and $ribbons["it's"] -match 'imageMso="Copy"' -and $ribbons['rbnB'] -match 'HappyFace')
    Check 'The ribbon table is not a table of the application' (-not ((Call 'Schema' @()).Tables | Where-Object Name -eq 'USysRibbons'))
    $startRibbon = $type.GetProperty('StartRibbon'); $startRibbon.SetValue($access, 'rbnB', $null); $startRibbon.SetValue($access, "it's", $null)
    $on = $startRibbon.GetValue($access, $null); $startRibbon.SetValue($access, '', $null); Check 'Startup ribbon set and reset' ($on -eq "it's" -and $startRibbon.GetValue($access, $null) -eq '') $on
    Call 'SetDesignProperty' @(2, $formName, $null, 'RibbonName', 'rbnB'); Check 'Ribbon of a form' ((Call 'ObjectText' @(2, $formName)) -match 'RibbonName ="rbnB"'); Call 'SetDesignProperty' @(2, $formName, $null, 'RibbonName', '')
    $rib = Join-Path $work 'ribbons'; [void](Call 'Export' @($rib, $progress)); Check 'Ribbons are exported' ((Get-ChildItem (Join-Path $rib 'ribbons') -Name | Sort-Object) -join ',' -eq "it's.ribbon.xml,rbnB.ribbon.xml")
    Call 'SaveRibbon' @('rbnB', ''); Check 'Ribbon deleted' ((Call 'Ribbons' @()).Count -eq 1)
    Call 'Import' @(100, 'rbnB', (Join-Path $rib 'ribbons\rbnB.ribbon.xml')); Check 'Ribbon imported' ((Call 'Ribbons' @())['rbnB'] -match 'HappyFace')
    $app.DoCmd.DeleteObject(5, 'modMenu'); $app.CurrentDb().Execute('DROP TABLE USysRibbons', 128); $app.RefreshDatabaseWindow()

    # Generated class, CRUD and search
    $app.CurrentProject.Connection.Execute('CREATE TABLE Parent (PID INTEGER PRIMARY KEY)') | Out-Null
    $db.Execute('INSERT INTO Parent (PID) VALUES (7)', 128)
    $app.CurrentProject.Connection.Execute('CREATE TABLE Customers (CustomerID COUNTER PRIMARY KEY, [Full Name] TEXT(50) NOT NULL, Phone TEXT(20), Notes LONGTEXT, [Date] DATETIME, Qty SMALLINT, Price CURRENCY, Rate DOUBLE, Amount DECIMAL(18,4), ParentID INTEGER REFERENCES Parent (PID), Active YESNO, City TEXT(20) DEFAULT "Amman", Uid GUID)') | Out-Null
    $db = $app.CurrentDb(); $db.TableDefs.Refresh(); $td = $db.TableDefs.Item('Customers')
    $td.Fields.Item('Phone').AllowZeroLength = $false
    $field = $td.CreateField('Total', 5); $field.Expression = '[Qty]*[Price]'; $td.Fields.Append($field)
    $td.Fields.Append($td.CreateField('Files', 101)); $td.Fields.Append($td.CreateField('Big', 16)); $app.RefreshDatabaseWindow()
    $table = (Call 'Schema' @()).Tables | Where-Object Name -eq 'Customers'
    $f = @{}; $table.Fields | ForEach-Object { $f[$_.Name] = $_ }
    Check 'Schema: calculated and zero length' ($f.Total.Calculated -and -not $f.Qty.Calculated -and -not $f.Phone.AllowZeroLength)
    $gen = $core.GetType('Rubberduck.CodeTools.SchemaCode')
    AddCode 'clsCustomers' 2 ($gen::Class($table)); AddCode 'modCustomers' 1 ($gen::Crud($table))
    AddCode 'modCustomersSearch' 1 ([RdSearch]::Code($gen, $table.PSObject.BaseObject, 'Full Name=Contains;Phone=StartsWith;City=Equal;Notes=Contains;Date=Range;Qty=Range;Price=Equal;Rate=Range;Amount=Equal;ParentID=Equal;Active=Equal;Big=Equal'))
    AddCode 'modSearchDay' 1 (([RdSearch]::Code($gen, $table.PSObject.BaseObject, 'Date=Equal')) -replace 'SearchCustomers', 'SearchDay')
    AddCode 'modRun' 1 @'
Option Compare Database
Option Explicit
Private out As String
Private Sub T(ByVal n As String, ByVal ok As Boolean)
    If Not ok Then out = out & n & "; "
End Sub
Public Function RunCrud() As String
    Dim c As clsCustomers, d As clsCustomers, db As DAO.Database
    Dim s As String
    On Error GoTo Failed
    out = ""
    Set db = CurrentDb
    s = "insert"
    Set c = New clsCustomers
    c.Full_Name = "Ali 50% [x]*": c.ParentID = Null: c.Phone = "": c.Amount = "": c.Date_ = Null
    InsertCustomers db, c
    T "key", c.CustomerID = 1
    T "null kept", IsNull(c.ParentID) And IsNull(c.Phone) And IsNull(c.Amount) And IsNull(c.Date_) And IsNull(c.Qty)
    T "default", c.City = "Amman"
    s = "insert2"
    Set d = New clsCustomers
    d.Full_Name = "Sara": d.ParentID = 7: d.Phone = "0791": d.Amount = 12.5: d.Date_ = #3/10/2026 3:30:00 PM#: d.Qty = 3: d.Price = 2: d.Rate = 1.5: d.Active = True: d.Notes = "long note": d.Big = 5
    InsertCustomers db, d
    T "calc", d.Total = 6
    s = "update"
    Set c = FindCustomers(db, 1)
    c.Full_Name = "Ali 50% [y]*"
    UpdateCustomers db, c
    Set c = FindCustomers(db, 1)
    T "update keeps null", c.Full_Name = "Ali 50% [y]*" And IsNull(c.ParentID) And IsNull(c.Date_) And IsNull(c.Phone)
    d.ParentID = Null: UpdateCustomers db, d
    T "clear", IsNull(FindCustomers(db, 2).ParentID)
    d.ParentID = 7: UpdateCustomers db, d
    s = "list"
    T "list", ListCustomers(db).Count = 2
    T "order", ListCustomers(db, "[CustomerID] DESC")(1).CustomerID = 2
    s = "search"
    T "no criteria", SearchCustomers(db).Count = 2
    T "empty ignored", SearchCustomers(db, "", Null).Count = 2
    T "contains wild", SearchCustomers(db, "[y]*").Count = 1 And SearchCustomers(db, "*").Count = 1 And SearchCustomers(db, "?").Count = 0
    T "starts", SearchCustomers(db, byPhone:="079").Count = 1 And SearchCustomers(db, byPhone:="91").Count = 0
    T "quote", SearchCustomers(db, "O'Neil ""x""").Count = 0
    T "equal", SearchCustomers(db, byCity:="Amman").Count = 2
    T "memo", SearchCustomers(db, byNotes:="note").Count = 1
    T "dates", SearchCustomers(db, fromDate_:=#3/10/2026#, toDate_:=#3/10/2026#).Count = 1 And SearchCustomers(db, toDate_:=#3/9/2026#).Count = 0
    T "qty", SearchCustomers(db, fromQty:=3, toQty:="5").Count = 1 And SearchCustomers(db, fromQty:=4).Count = 0
    T "price", SearchCustomers(db, byPrice:=2).Count = 1
    T "rate", SearchCustomers(db, fromRate:=1.4, toRate:=1.5).Count = 1
    s = "decimal": T "decimal", SearchCustomers(db, byAmount:=12.5).Count = 1
    s = "fk": T "fk", SearchCustomers(db, byParentID:=7).Count = 1
    s = "bool": T "bool", SearchCustomers(db, byActive:=True).Count = 1 And SearchCustomers(db, byActive:=False).Count = 1
    s = "big": T "big", SearchCustomers(db, byBig:=5).Count = 1
    T "combined", SearchCustomers(db, "sara", byCity:="Amman", fromQty:=1, orderBy:="[Full Name]").Count = 1
    T "day", SearchDay(db, #3/10/2026#).Count = 1 And SearchDay(db, #3/11/2026#).Count = 0
    s = "delete": DeleteCustomers db, 2
    T "deleted", FindCustomers(db, 2) Is Nothing
    On Error Resume Next
    DeleteCustomers db, 2: T "delete missing", Err.Number = vbObjectError + 513: Err.Clear
    UpdateCustomers db, d: T "update missing", Err.Number = vbObjectError + 513
    RunCrud = "done:" & out
    Exit Function
Failed:
    RunCrud = "error at " & s & ": " & Err.Description & " " & out
End Function
'@
    $app.RunCommand(126)
    Check 'Generated code compiles' $app.IsCompiled
    $run = $app.Run('RunCrud')
    Check 'Generated CRUD and search work' ($run -eq 'done:') $run

    # Rename in the whole application
    $db.Execute('CREATE TABLE Cities (ID COUNTER PRIMARY KEY, Title TEXT(50))', 128); $db.Execute("INSERT INTO Cities (Title) VALUES ('Amman')", 128)
    $db.Execute('CREATE TABLE People (ID COUNTER PRIMARY KEY, CityID LONG CONSTRAINT fkCity REFERENCES Cities (ID))', 128)
    [void]$db.CreateQueryDef('qCities', 'SELECT c.ID, c.Title FROM Cities AS c;'); [void]$db.CreateQueryDef('qNames', 'SELECT Title FROM qCities ORDER BY Title;')
    $form = $app.CreateForm(); $n = $form.Name; $form.RecordSource = 'qCities'
    $b = $app.CreateControl($n, 109, 0); $b.Name = 'txtTitle'; $b.ControlSource = 'Title'
    $b = $app.CreateControl($n, 109, 0); $b.Name = 'calc'; $b.ControlSource = '=[Title] & DLookUp("Title","Cities","ID=1")'
    $b = $app.CreateControl($n, 111, 0); $b.Name = 'cbo'; $b.RowSource = 'SELECT Cities.ID, Cities.Title FROM Cities WHERE Title<>"x\y"'
    $form.HasModule = $true
    $form.Module.InsertLines($form.Module.CountOfLines + 1, "Public Function Shown() As String`r`n    Shown = Me!Title & `"|`" & Me.txtTitle & `"|`" & Me!calc`r`nEnd Function")
    $app.DoCmd.Close(2, $n, 1); $app.DoCmd.Rename('frmCity', 2, $n)
    AddCode 'modCity' 1 "Option Compare Database`r`nPublic Function CityText() As String`r`n    Dim rs As DAO.Recordset`r`n    Set rs = CurrentDb.OpenRecordset(`"SELECT Title FROM `" & _`r`n        `"Cities`")`r`n    DoCmd.OpenForm `"frmCity`", , , , , acHidden`r`n    CityText = rs!Title & `"|`" & DLookup(`"Title`", `"qNames`") & `"|`" & Form_frmCity.Shown()`r`n    DoCmd.Close acForm, `"frmCity`"`r`nEnd Function"
    $app.RunCommand(126)
    Check 'City code works' ($app.Run('CityText') -eq 'Amman|Amman|Amman|Amman|AmmanAmman') $app.Run('CityText')
    $before = (Call 'ObjectText' @(2, 'frmCity')); $threw = ''
    try { [void](Rename 'Field' 'Cities' 'Title' 'Broken' $true) } catch { $threw = $_.ToString() }
    $db = $app.CurrentDb(); $db.TableDefs.Refresh()
    Check 'A failed rename is undone' ($threw -match 'Nothing was renamed' -and $db.TableDefs.Item('Cities').Fields.Item(1).Name -eq 'Title' -and $db.QueryDefs.Item('qCities').SQL -match 'c\.Title' -and $app.Run('CityText') -match '^Amman') $threw
    try { $app.DoCmd.DeleteObject(2, 'NoSuchForm') } catch {}
    $why = @((Rename 'Field' 'Cities' 'Title' 'City Name'), (Rename 'Table' '' 'Cities' 'tblTown'), (Rename 'Query' '' 'qCities' 'qTowns'), (Rename 'Form' '' 'frmCity' 'frmTown'), (Rename 'Control' 'frmTown' 'txtTitle' 'txtTown')) -join '/'
    Check 'Renames are done' ($why -eq '////') $why
    $got = $app.Run('CityText')
    Check 'Everything still works after renaming field, table, query, form and control' ($got -eq 'Amman|Amman|Amman|Amman|AmmanAmman') $got
    $app.DoCmd.OpenForm('frmTown', 0, [Type]::Missing, [Type]::Missing, [Type]::Missing, 1)
    Check 'Combo box has its rows' ($app.Eval("Forms!frmTown!cbo.ListCount") -eq 1)
    Check 'An open form stops a rename' ((Rename 'Table' '' 'tblTown' 'x') -match 'Close these forms')
    $app.DoCmd.Close(2, 'frmTown', 2)


    # SQL runner, unused objects, probes, build
    function TrySql($sql) { try { [RdMore]::Sql($core, $access, $sql) } catch { if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.ToString() } } }
    Check 'SQL runner shows records' ((TrySql 'SELECT ID, [City Name] FROM tblTown WHERE ID=[which]') -eq '2 columns|1,Amman') (TrySql 'SELECT ID, [City Name] FROM tblTown WHERE ID=[which]')
    $refused = (TrySql 'DELETE FROM tblTown') + '|' + (TrySql 'SELECT * INTO x FROM tblTown')
    Check 'SQL runner only reads' (([regex]::Matches($refused, 'Only SELECT')).Count -eq 2) $refused
    $db = $app.CurrentDb(); $db.Execute('CREATE TABLE NeverUsed (ID LONG, Orphan LONG)', 128); $db.TableDefs.Refresh()
    $unused = [RdMore]::Unused($core, $access, $files.PSObject.BaseObject)
    Check 'Unused objects' ($unused -match '\(Tables, NeverUsed\)' -and $unused -match 'NeverUsed\.Orphan' -and $unused -notmatch 'tblTown\)' -and $unused -notmatch 'qTowns') $unused
    $probe = $core.GetType('Rubberduck.CodeTools.Probes')
    AddCode 'RubberduckProbe' 2 $probe::ClassCode; AddCode 'RubberduckProbes' 1 ($probe::ModuleCode($true))
    $lines = "Option Explicit`r`nPublic Function Twice(ByVal a As Long) As Long`r`n    Twice = a * 2`r`nEnd Function`r`nPublic Sub Boom()`r`n    Err.Raise 5000, `"Boom`", `"bang`"`r`nEnd Sub`r`nPublic Sub Idle()`r`nEnd Sub`r`nPublic Function TryAll() As String`r`n    On Error Resume Next`r`n    TryAll = Twice(21)`r`n    Boom`r`n    TryAll = TryAll & Err.Number & Err.Description`r`nEnd Function" -split "`r`n"
    AddCode 'modProbed' 1 ($probe::Insert([string[]]$lines, 'modProbed', $true) -join "`r`n")
    $app.RunCommand(126); $log = $app.Run('RubberduckProbeLog'); if (Test-Path $log) { Remove-Item $log }
    $got = $app.Run('TryAll')
    Check 'Probes keep results and errors' ($got -eq '425000bang') $got
    $report = $probe::Report($app.Run('RubberduckProbeReport'), [string[]]@($probe::Names([string[]]$app.VBE.ActiveVBProject.VBComponents.Item('modProbed').CodeModule.Lines(1, 30).Split("`n"))))
    Check 'Times and coverage' ($report -match '3 of 4 procedures' -and $report -match 'Never ran:\s+modProbed\.Idle') $report
    Check 'Call log' ((Get-Content $log -Raw) -match "modProbed\.Twice`t21")
    $build = Join-Path $work 'build'; [void](New-Item -ItemType Directory $build)
    Check 'Probes can be built in' ($app.IsCompiled)
    $db = $td = $field = $form = $b = $component = $box = $calc = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $path = Join-Path $work 'test.accdb'; $app.CloseCurrentDatabase(); $app.OpenCurrentDatabase($path, $false)
    $message = try { [RdMore]::Build($core, $access, $files.PSObject.BaseObject, $build, '1.2', $true, '') } catch { if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.ToString() } }
    Check 'Build makes accdb and accde' ((Test-Path (Join-Path $build 'test-1.2.accdb')) -and (Test-Path (Join-Path $build 'test-1.2.accde'))) $message
    $message = try { [RdMore]::Build($core, $access, $files.PSObject.BaseObject, $build, '1.2', $false, '') } catch { if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.ToString() } }
    Check 'Build does not overwrite' ($message -match 'already exists') $message

    $done = $true
}
finally {
    try { $app.Quit(2) } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    try { [void](Get-Process -Id $accessPid -ErrorAction Stop).WaitForExit(20000) } catch {}
    if ($Error.Count -and -not $done) { $failed++ }
    "Access tools: $failed failed."
}
