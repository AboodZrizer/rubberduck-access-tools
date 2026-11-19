<#
.SYNOPSIS
  Creates a deterministic synthetic Access database with a large VBA project, for Rubberduck benchmarks.

.DESCRIPTION
  Generates <Modules> modules (about 80% standard modules, 20% class modules) with <Procedures> procedures each.
  The code is synthetic and contains no real project content. It deliberately includes cross-module calls, class
  usage, loops, Select Case, With blocks, error handling and patterns that common Rubberduck inspections report
  (implicit Variant, unused variables, obsolete Call statements, and similar), so parsing, resolution and inspections
  all do real work.
  While generating, the Rubberduck VBE add-in key is set to LoadBehavior=0 so the add-in does not parse a
  half-built project. It is restored afterwards. No other add-in is touched.

.EXAMPLE
  .\New-SyntheticAccessDb.ps1 -Modules 250 -Procedures 40 -Path F:\bench\large.accdb
#>
param(
    [Parameter(Mandatory)][int]$Modules,
    [Parameter(Mandatory)][int]$Procedures,
    [Parameter(Mandatory)][string]$Path,
    [int]$Seed = 1729
)
$ErrorActionPreference = 'Stop'
$rng = New-Object System.Random $Seed

function New-ProcedureCode([string]$moduleName, [int]$index, [string[]]$allStdModules, [string[]]$classNames) {
    $sb = New-Object System.Text.StringBuilder
    $kind = $index % 4
    $name = "Proc${index}_$moduleName"
    $other = $allStdModules[$rng.Next($allStdModules.Count)]
    $otherProc = "Proc$($rng.Next($Procedures))_$other"
    if ($kind -eq 0) {
        [void]$sb.AppendLine("Public Function $name(ByVal value As Long, Optional ByVal factor As Double = 1.5) As Double")
        [void]$sb.AppendLine("    Dim i As Long, total As Double")
        [void]$sb.AppendLine("    Dim unusedLocal As String")
        [void]$sb.AppendLine("    For i = 1 To value")
        [void]$sb.AppendLine("        If i Mod 3 = 0 Then")
        [void]$sb.AppendLine("            total = total + i * factor")
        [void]$sb.AppendLine("        ElseIf i Mod 5 = 0 Then")
        [void]$sb.AppendLine("            total = total - i")
        [void]$sb.AppendLine("        Else")
        [void]$sb.AppendLine("            total = total + $other.$otherProc(i Mod 7)")
        [void]$sb.AppendLine("        End If")
        [void]$sb.AppendLine("    Next i")
        [void]$sb.AppendLine("    $name = total")
        [void]$sb.AppendLine("End Function")
    } elseif ($kind -eq 1) {
        $cls = $classNames[$rng.Next($classNames.Count)]
        [void]$sb.AppendLine("Public Sub $name(ByRef items As Collection)")
        [void]$sb.AppendLine("    On Error GoTo ErrHandler")
        [void]$sb.AppendLine("    Dim item")
        [void]$sb.AppendLine("    Dim worker As $cls")
        [void]$sb.AppendLine("    Set worker = New $cls")
        [void]$sb.AppendLine("    For Each item In items")
        [void]$sb.AppendLine("        worker.Counter = worker.Counter + 1")
        [void]$sb.AppendLine("        Call worker.Process(CStr(item))")
        [void]$sb.AppendLine("    Next")
        [void]$sb.AppendLine("    Exit Sub")
        [void]$sb.AppendLine("ErrHandler:")
        [void]$sb.AppendLine("    Debug.Print Err.Number, Err.Description")
        [void]$sb.AppendLine("End Sub")
    } elseif ($kind -eq 2) {
        [void]$sb.AppendLine("Private Function $name(code)")
        [void]$sb.AppendLine("    Select Case code")
        [void]$sb.AppendLine("        Case 1: $name = ""one""")
        [void]$sb.AppendLine("        Case 2, 3: $name = ""few""")
        [void]$sb.AppendLine("        Case 4 To 10: $name = ""several""")
        [void]$sb.AppendLine("        Case Else")
        [void]$sb.AppendLine("            $name = ""many"" & CStr(code)")
        [void]$sb.AppendLine("    End Select")
        [void]$sb.AppendLine("End Function")
    } else {
        [void]$sb.AppendLine("Public Sub $name()")
        [void]$sb.AppendLine("    Dim buffer As String")
        [void]$sb.AppendLine("    Dim counter As Integer")
        [void]$sb.AppendLine("    Dim arr(1 To 10) As Long")
        [void]$sb.AppendLine("    buffer = ""start""")
        [void]$sb.AppendLine("    Do While counter < 10")
        [void]$sb.AppendLine("        counter = counter + 1")
        [void]$sb.AppendLine("        arr(counter) = counter * 2")
        [void]$sb.AppendLine("        buffer = buffer & Chr`$(65 + counter)")
        [void]$sb.AppendLine("    Loop")
        [void]$sb.AppendLine("    If Len(buffer) > 5 Then Debug.Print buffer")
        [void]$sb.AppendLine("End Sub")
    }
    return $sb.ToString()
}

function New-ClassCode([string]$className, [int]$procedures) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("Option Explicit")
    [void]$sb.AppendLine("Private mCounter As Long")
    [void]$sb.AppendLine("Private mName As String")
    [void]$sb.AppendLine("Public Event Changed(ByVal newValue As Long)")
    [void]$sb.AppendLine("Public Property Get Counter() As Long")
    [void]$sb.AppendLine("    Counter = mCounter")
    [void]$sb.AppendLine("End Property")
    [void]$sb.AppendLine("Public Property Let Counter(ByVal value As Long)")
    [void]$sb.AppendLine("    mCounter = value")
    [void]$sb.AppendLine("    RaiseEvent Changed(value)")
    [void]$sb.AppendLine("End Property")
    [void]$sb.AppendLine("Public Sub Process(ByVal text As String)")
    [void]$sb.AppendLine("    mName = UCase`$(text)")
    [void]$sb.AppendLine("End Sub")
    for ($p = 0; $p -lt [Math]::Max(1, [int]($procedures / 2)); $p++) {
        [void]$sb.AppendLine("Public Function Method$p(ByVal a As Long, ByVal b As Long) As Long")
        [void]$sb.AppendLine("    Dim temp As Long")
        [void]$sb.AppendLine("    temp = a * b + mCounter")
        [void]$sb.AppendLine("    With Me")
        [void]$sb.AppendLine("        .Counter = temp Mod 100")
        [void]$sb.AppendLine("    End With")
        [void]$sb.AppendLine("    Method$p = temp")
        [void]$sb.AppendLine("End Function")
    }
    return $sb.ToString()
}

$classCount = [Math]::Max(1, [int]($Modules / 5))
$stdCount = $Modules - $classCount
$stdNames = 0..($stdCount - 1) | ForEach-Object { 'modSynthetic{0:D4}' -f $_ }
$classNames = 0..($classCount - 1) | ForEach-Object { 'clsSynthetic{0:D4}' -f $_ }

$addinKey = 'HKCU:\Software\Microsoft\VBA\VBE\6.0\Addins64\Rubberduck.Extension'
$previousLoad = (Get-ItemProperty $addinKey -ErrorAction SilentlyContinue).LoadBehavior
if ($null -ne $previousLoad) { Set-ItemProperty $addinKey LoadBehavior 0 }

New-Item -ItemType Directory -Force (Split-Path $Path) | Out-Null
if (Test-Path $Path) { Remove-Item $Path -Force }
$sw = [Diagnostics.Stopwatch]::StartNew()
$app = New-Object -ComObject Access.Application
try {
    $app.NewCurrentDatabase($Path)
    $project = $app.VBE.ActiveVBProject
    $lines = 0
    foreach ($cls in $classNames) {
        $component = $project.VBComponents.Add(2)
        $component.Name = $cls
        $code = New-ClassCode $cls $Procedures
        $component.CodeModule.AddFromString($code)
        $app.DoCmd.Save(5, $cls)   # acModule: modules added through the VBE must be saved explicitly
        $lines += ($code -split "`n").Count
    }
    foreach ($mod in $stdNames) {
        $component = $project.VBComponents.Add(1)
        $component.Name = $mod
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine("Option Explicit")
        [void]$sb.AppendLine("Private moduleState As Long")
        [void]$sb.AppendLine("Public SharedSetting As String")
        for ($p = 0; $p -lt $Procedures; $p++) { [void]$sb.Append((New-ProcedureCode $mod $p $stdNames $classNames)) }
        $code = $sb.ToString()
        $component.CodeModule.AddFromString($code)
        $app.DoCmd.Save(5, $mod)
        $lines += ($code -split "`n").Count
    }
    $saved = $app.CurrentProject.AllModules.Count
    if ($saved -ne $Modules) { throw "Only $saved of $Modules modules were saved." }
    [pscustomobject]@{ Path = $Path; Modules = $Modules; StandardModules = $stdCount; ClassModules = $classCount; ProceduresPerModule = $Procedures; ApproxLines = $lines; Seconds = [int]$sw.Elapsed.TotalSeconds }
}
finally {
    try { $app.Quit(2) } catch {}     # everything is saved explicitly above; acQuitSaveNone avoids prompts
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($null -ne $previousLoad) { Set-ItemProperty $addinKey LoadBehavior $previousLoad }
}
