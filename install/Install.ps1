# Install.ps1 - Registers the Office Tabs add-in for the current user.
# Original clean-room project. Run from an ELEVATED PowerShell if RegAsm
# needs to write the 64-bit registry view; the per-user Office Addins keys
# themselves live under HKCU and need no elevation.
#
# Usage:
#   .\Install.ps1                       (looks for the DLL next to ..\src build output)
#   .\Install.ps1 -DllPath "C:\Path\OfficeTabsAddin.dll"

param(
    [string]$DllPath = ""
)

$ErrorActionPreference = "Stop"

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

if ([string]::IsNullOrEmpty($DllPath) -or -not (Test-Path $DllPath)) {
    Write-Error "OfficeTabsAddin.dll not found. Build the solution first (Release), or pass -DllPath."
    exit 1
}

Write-Host "Add-in DLL: $DllPath"

# Unblock the DLL (files copied from archives/the internet get a Zone.Identifier
# mark that makes Office refuse to load COM add-ins).
Unblock-File -Path $DllPath -ErrorAction SilentlyContinue

# Register the assembly for COM with RegAsm. Office can be 32-bit or 64-bit,
# so try both framework flavours; AnyCPU assemblies work in either host once
# registered in the matching registry view.
$regAsmCandidates = @(
    "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe",
    "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
)

# Remove stale per-version COM registrations (other versions / other install
# folders, e.g. a separate installer under Program Files). For a weak-named
# assembly the CLR does not use the version RegAsm wrote last: leftover higher
# versions registered by another installer kept loading an OLD DLL (6 Dec:
# registry held 2.5.6-2.5.8 -> Program Files while 2.5.5 was freshly built).
try {
    $ver = [System.Reflection.AssemblyName]::GetAssemblyName($DllPath).Version.ToString()
    $clsid = "{540D1B64-046E-41C5-84C0-A5F1D0A3DAFF}"
    foreach ($base in @("HKLM:\SOFTWARE\Classes\CLSID", "HKLM:\SOFTWARE\Classes\WOW6432Node\CLSID")) {
        $k = "$base\$clsid\InprocServer32"
        if (Test-Path $k) {
            @(Get-ChildItem $k | Where-Object { $_.PSChildName -ne $ver }) | ForEach-Object {
                $n = $_.PSChildName
                Remove-Item -LiteralPath $_.PSPath -Recurse -Force
                Write-Host "Removed stale COM registration $n"
            }
        }
    }
} catch {
    Write-Warning "Could not clean old COM registrations: $($_.Exception.Message)"
}

$registered = $false
foreach ($regAsm in $regAsmCandidates) {
    if (Test-Path $regAsm) {
        Write-Host "Registering with $regAsm ..."
        & $regAsm $DllPath /codebase
        if ($LASTEXITCODE -eq 0) { $registered = $true }
    }
}

if (-not $registered) {
    Write-Warning "RegAsm did not report success. If Office is 64-bit, re-run this script from an elevated 64-bit PowerShell."
}

# Per-host Office add-in keys (current user). LoadBehavior 3 = load at startup.
$hosts = @("Excel", "Word", "PowerPoint")
foreach ($hostApp in $hosts) {
    $keyPath = "HKCU:\Software\Microsoft\Office\$hostApp\Addins\OfficeTabsAddin.Connect"
    New-Item -Path $keyPath -Force | Out-Null
    New-ItemProperty -Path $keyPath -Name "FriendlyName" -Value "Office Tabs" -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $keyPath -Name "Description" -Value "Browser-style tabs for Office documents (original clean-room add-in)." -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $keyPath -Name "LoadBehavior" -Value 3 -PropertyType DWord -Force | Out-Null
    New-ItemProperty -Path $keyPath -Name "CommandLineSafe" -Value 0 -PropertyType DWord -Force | Out-Null
    Write-Host "Registered for $hostApp"
}

Write-Host ""
Write-Host "Done. Open Word, Excel or PowerPoint: the tab bar should appear at the top of the window."
Write-Host "If it does not, check File > Options > Add-ins > Manage: COM Add-ins, and tick 'Office Tabs'."
