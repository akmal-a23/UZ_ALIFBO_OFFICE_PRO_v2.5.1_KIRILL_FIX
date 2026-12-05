#requires -Version 3.0
$ErrorActionPreference = "Continue"
$progId = "UzAlifboOfficePro.Connect"
$views = @([Microsoft.Win32.RegistryView]::Registry32, [Microsoft.Win32.RegistryView]::Registry64)
foreach ($view in $views) {
    try {
        $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try {
            foreach ($app in @("Word","Excel","PowerPoint")) {
                foreach ($version in @("","14.0","15.0","16.0")) {
                    $path = if ([string]::IsNullOrEmpty($version)) {
                        "Software\Microsoft\Office\$app\Addins\$progId"
                    } else {
                        "Software\Microsoft\Office\$version\$app\Addins\$progId"
                    }
                    $hkcu.DeleteSubKeyTree($path, $false)
                }
            }
        } finally { $hkcu.Close() }
    } catch {}
}
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dll = Join-Path $root "bin\UzAlifboOfficePro.dll"
foreach ($regasmPath in @(
    "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe",
    "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
)) {
    if ((Test-Path $dll) -and (Test-Path $regasmPath)) {
        & $regasmPath $dll /unregister 2>$null | Out-Null
    }
}
Write-Host "UZ ALIFBO OFFICE PRO ro'yxatdan chiqarildi."
