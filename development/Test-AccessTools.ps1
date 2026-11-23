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
Add-Type -ReferencedAssemblies (Get-ChildItem $Bin -Filter '*.dll' | Where-Object Name -match '^(Rubberduck\.Core|System\.IO\.Abstractions)').FullName -TypeDefinition @'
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
public static class RdApp {
  public static object Call(object target, string name, object[] a) {
    var m = target.GetType().GetMethod(name); var p = m.GetParameters(); var b = new object[p.Length];
    for (int i = 0; i < p.Length; i++) { var t = p[i].ParameterType; var o = i < a.Length ? a[i] : null; var ps = o as System.Management.Automation.PSObject; if (ps != null) o = ps.BaseObject;
      b[i] = t.IsInterface ? RdProgress.Create(t) : t == typeof(int) ? System.Convert.ToInt32(o) : t == typeof(string) ? System.Convert.ToString(o) : o; }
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

    $changed = Call 'RenameControl' @(2, $formName, 'txtOld', 'txtNew')
    $text = Call 'ObjectText' @(2, $formName)
    Check 'Control and its expressions renamed' ($changed -eq 1 -and $text -match 'Name ="txtNew"' -and $text -match '=\[txtNew\]' -and $text -notmatch 'Name ="txtOld"')

    $app.DoCmd.DeleteObject(2, $formName); $app.DoCmd.DeleteObject(5, 'clsArabic'); $app.DoCmd.DeleteObject(1, 'qryStatus')
    foreach ($f in (Call 'ImportFiles' @($out))) { Call 'Import' @($f.Item1, $f.Item2, $f.Item3) }
    $again = Join-Path $work 'again'
    [void](Call 'Export' @($again, $progress))
    foreach ($f in Get-ChildItem $out -Recurse -File) {
        $other = Join-Path $again $f.FullName.Substring($out.Length + 1)
        Check "Round trip $($f.Name)" ((Test-Path $other) -and (Get-FileHash $f.FullName).Hash -eq (Get-FileHash $other).Hash)
    }
    Check 'Imported class module is a class' ($app.VBE.ActiveVBProject.VBComponents.Item('clsArabic').Type -eq 2)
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
