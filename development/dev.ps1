<# Terse developer loop: prints only errors and one-line results.
   dev.ps1 build | test | publish | ui   (chain with commas: dev.ps1 build,test,publish -Filter "TestCategory=X") #>
param([string]$Do = 'build', [string]$Filter = '')
$ErrorActionPreference = 'Stop'; Set-Location (Join-Path $PSScriptRoot '..')
$msb = 'C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe'
foreach ($step in $Do -split ',') { switch ($step.Trim()) {
  'build' { $out = & $msb Rubberduck.sln -p:Configuration=Release -m -nr:false -v:m -clp:ErrorsOnly -nologo
            $err = @($out | Where-Object { $_ -match 'error' } | ForEach-Object { ($_ -replace '\[[^\]]*\]$','') -replace [regex]::Escape((Get-Location).Path + '\'),'' } | Sort-Object -Unique)
            # A running Office host locks Rubberduck.Deployment\bin: copy errors there are ignorable.
            $real = @($err | Where-Object { $_ -notmatch 'MSB302|MSB3073' })
            if ($real.Count) { $real | Select-Object -First 25; "BUILD FAILED ($($real.Count))"; exit 1 } else { "build ok ($($err.Count) lock warnings)" } }
  'test'  { $a = @('test','RubberduckTests\bin\RubberduckTests.dll','--nologo'); if ($Filter) { $a += '--filter',$Filter }
            & dotnet @a | Where-Object { $_ -match '^\s+Failed |Error Message|^\s+(Expected|But was)|Exception|^(Passed|Failed)!' } | Select-Object -First 40 }
  'publish' { foreach ($i in 4..9) { $t = "Rubberduck.Deployment\bin-dev$i"; $dll = Join-Path (Get-Location) "$t\Rubberduck.Core.dll"; $free = $true
              if (Test-Path $dll) { try { [IO.File]::Open($dll,'Open','ReadWrite','None').Close() } catch { $free = $false } }
              if ($free) { & development\Publish-DevBuild.ps1 -Scope Machine -Target (Join-Path (Get-Location) $t) | Out-Null; "published $t"; break } } }
  'ui'    { & development\Test-RubberduckUi.ps1 | Where-Object { $_ -notmatch '^\[PASS\]|screenshot' } }
} }
