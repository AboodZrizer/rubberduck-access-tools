<#
.SYNOPSIS
  Non-admin deployment check. Run as a STANDARD (non-administrator) Windows user.

.DESCRIPTION
  1. Refuses to run elevated, because elevated processes ignore HKCU COM registrations and the result would be meaningless.
  2. Registers Rubberduck per-user (HKCU only) from this build via Register-RubberduckDev.ps1.
  3. Unless -NoMZTools: if MZ-Tools' COM class is installed but this user has no MZ-Tools VBE add-in keys, adds the
     same add-in keys MZ-Tools uses (HKCU, LoadBehavior=3) so both add-ins load together. Existing keys are left alone.
  4. Starts Access via COM, opens the VBE and records which add-ins connected (Test-VbeAddins.ps1).
  5. Unregisters Rubberduck again unless -KeepRegistered.
  Results go to C:\Users\Public\rd-nonadmin-check\result.txt (readable by the admin account).

  Before the first run, open Microsoft Access once as this user and dismiss any first-run/privacy prompts:
  automation cannot click through them.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File F:\rubber_duck\development\Run-NonAdminCheck.ps1
#>
param([switch]$KeepRegistered, [switch]$NoMZTools,
      [string]$BinDir = (Join-Path $PSScriptRoot '..\Rubberduck.Deployment\bin-dev'),
      [string]$Database = 'F:\bench\small.accdb')
$ErrorActionPreference = 'Stop'
$outDir = 'C:\Users\Public\rd-nonadmin-check'
New-Item -ItemType Directory -Force $outDir | Out-Null
$log = Join-Path $outDir 'result.txt'
Start-Transcript -Path $log -Force | Out-Null
try {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $isAdminMember = $id.Groups | Where-Object { $_.Value -eq 'S-1-5-32-544' }
    $elevated = (New-Object Security.Principal.WindowsPrincipal $id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    Write-Output "User: $($id.Name)  Elevated: $elevated  MemberOfAdministrators: $([bool]$isAdminMember)"
    Write-Output ("Integrity: " + ((whoami /groups | Select-String 'Mandatory Label') -replace '\s{2,}.*', ''))
    if ($elevated) { throw 'Run this as a standard (non-elevated) user; elevated processes ignore HKCU COM registrations.' }

    # A machine-wide (HKLM) registration would mask a broken per-user one, so the check requires that none exists.
    $hklm = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', 'Registry64').OpenSubKey('Software\Classes\CLSID\{69E0F697-43F0-3B33-B105-9B8188A6F040}')
    if ($hklm) {
        $hklm.Close()
        throw 'Rubberduck is also registered machine-wide (HKLM). Remove it first from an elevated prompt (Register-RubberduckDev.ps1 -Unregister), otherwise this check cannot prove the HKCU-only registration.'
    }
    Write-Output 'No machine-wide (HKLM) Rubberduck registration present: only the per-user registration can be used.'

    & (Join-Path $PSScriptRoot 'Register-RubberduckDev.ps1') -Scope User -BinDir $BinDir

    if (-not $NoMZTools -and (Test-Path 'Registry::HKEY_CLASSES_ROOT\MZTools8VBA')) {
        foreach ($k in 'HKCU:\Software\Microsoft\VBA\VBE\6.0\Addins64\MZTools8VBA', 'HKCU:\Software\Microsoft\VBA\VBE\6.0\Addins\MZTools8VBA') {
            if (-not (Test-Path $k)) {
                New-Item $k -Force | Out-Null
                New-ItemProperty $k -Name LoadBehavior -PropertyType DWord -Value 3 | Out-Null
                New-ItemProperty $k -Name FriendlyName -PropertyType String -Value 'MZ-Tools 8.0 - VBA' | Out-Null
                New-ItemProperty $k -Name Description -PropertyType String -Value 'MZ-Tools 8.0 - VBA' | Out-Null
                Write-Output "Added MZ-Tools VBE add-in key for this user: $k"
            }
        }
    }

    & (Join-Path $PSScriptRoot 'Test-VbeAddins.ps1') -WorkDir (Join-Path $env:TEMP 'rd-vbe-smoke') -SettleSeconds 40

    # Editing toolbar, module tabs and dock panels with real input (needs this user's interactive desktop).
    if ($Database -and (Test-Path $Database)) {
        & (Join-Path $PSScriptRoot 'Test-RubberduckUi.ps1') -Database $Database -OutDir (Join-Path $outDir 'ui')
    }
    else {
        Write-Output "UI test skipped: database '$Database' not found."
    }
}
finally {
    if (-not $KeepRegistered) { try { & (Join-Path $PSScriptRoot 'Register-RubberduckDev.ps1') -Unregister -BinDir $BinDir } catch { Write-Output "Unregister failed: $_" } }
    Stop-Transcript | Out-Null
}
