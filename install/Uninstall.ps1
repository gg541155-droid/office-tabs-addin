# Uninstall.ps1 - Removes the Office Tabs add-in registration for the current user.
# Usage:
#   .\Uninstall.ps1
#   .\Uninstall.ps1 -DllPath "C:\Path\OfficeTabsAddin.dll"   (also unregisters COM via RegAsm /unregister)

param(
    [string]$DllPath = ""
)

$ErrorActionPreference = "Continue"

# Remove the per-host Office add-in keys first, so Office stops loading it
# even if the RegAsm step below cannot find the DLL any more.
$hosts = @("Excel", "Word", "PowerPoint")
foreach ($hostApp in $hosts) {
    $keyPath = "HKCU:\Software\Microsoft\Office\$hostApp\Addins\OfficeTabsAddin.Connect"
    if (Test-Path $keyPath) {
        Remove-Item -Path $keyPath -Recurse -Force
        Write-Host "Removed add-in key for $hostApp"
    }
}

# Remove the add-in's own settings.
$settingsPath = "HKCU:\Software\OfficeTabsAddin"
if (Test-Path $settingsPath) {
    Remove-Item -Path $settingsPath -Recurse -Force
    Write-Host "Removed settings key"
}

# Unregister the COM assembly when the DLL is available.
if ([string]::IsNullOrEmpty($DllPath)) {
    $candidates = @(
        (Join-Path $PSScriptRoot "..\src\OfficeTabsAddin\bin\Release\OfficeTabsAddin.dll"),
        (Join-Path $PSScriptRoot "..\src\OfficeTabsAddin\bin\Debug\OfficeTabsAddin.dll"),
        (Join-Path $PSScriptRoot "OfficeTabsAddin.dll")
    )
    foreach ($candidate in $candidates) {
        if (Test-Path $candidate) { $DllPath = (Resolve-Path $candidate).Path; break }
    }
}

if (-not [string]::IsNullOrEmpty($DllPath) -and (Test-Path $DllPath)) {
    $regAsmCandidates = @(
        "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe",
        "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
    )
    foreach ($regAsm in $regAsmCandidates) {
        if (Test-Path $regAsm) {
            Write-Host "Unregistering with $regAsm ..."
            & $regAsm $DllPath /unregister
        }
    }
} else {
    Write-Host "DLL not found; registry keys were removed, which is enough to stop Office loading the add-in."
}

Write-Host "Done. The add-in is uninstalled for the current user."
