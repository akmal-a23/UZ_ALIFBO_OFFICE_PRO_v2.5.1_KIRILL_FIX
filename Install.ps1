#requires -Version 3.0
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$progId = "UzAlifboOfficePro.Connect"
$clsid = "{7D0C4B20-1A54-4E21-AF72-2E2E2F41C921}"

function Write-Step($message) {
    Write-Host $message -ForegroundColor Cyan
}
function Get-OfficeBitness {
    if (-not [Environment]::Is64BitOperatingSystem) { return "x86" }

    $views = @(
        [Microsoft.Win32.RegistryView]::Registry64,
        [Microsoft.Win32.RegistryView]::Registry32
    )
    foreach ($view in $views) {
        $baseKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
            [Microsoft.Win32.RegistryHive]::LocalMachine, $view)
        try {
            $key = $baseKey.OpenSubKey("SOFTWARE\Microsoft\Office\ClickToRun\Configuration")
            if ($key) {
                $platform = [string]$key.GetValue("Platform", "")
                $key.Close()
                if ($platform -match "x64") { return "x64" }
                if ($platform -match "x86") { return "x86" }
            }
        } finally { $baseKey.Close() }
    }

    # MSI / older Office fallback: inspect Office Bitness values in both registry views.
    foreach ($view in $views) {
        $baseKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
            [Microsoft.Win32.RegistryHive]::LocalMachine, $view)
        try {
            foreach ($ver in @("16.0","15.0","14.0")) {
                foreach ($app in @("Excel","Word","PowerPoint")) {
                    $key = $baseKey.OpenSubKey("SOFTWARE\Microsoft\Office\$ver\$app")
                    if ($key) {
                        $bitness = [string]$key.GetValue("Bitness", "")
                        $key.Close()
                        if ($bitness -match "64") { return "x64" }
                        if ($bitness -match "32") { return "x86" }
                    }
                }
            }
        } finally { $baseKey.Close() }
    }

    # Last fallback: ask the user rather than guessing the Office architecture.
    Write-Host ""
    Write-Host "Office arxitekturasi avtomatik aniqlanmadi." -ForegroundColor Yellow
    Write-Host "1 - Office 32-bit (x86)"
    Write-Host "2 - Office 64-bit (x64)"
    $choice = Read-Host "Office turini tanlang (1 yoki 2)"
    if ($choice -eq "1") { return "x86" }
    if ($choice -eq "2") { return "x64" }
    throw "Office arxitekturasi tanlanmadi."
}

function Test-DotNet4 {
    $release = 0
    $install = 0
    foreach ($view in @(
        [Microsoft.Win32.RegistryView]::Registry32,
        [Microsoft.Win32.RegistryView]::Registry64
    )) {
        try {
            $baseKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
                [Microsoft.Win32.RegistryHive]::LocalMachine, $view)
            try {
                $key = $baseKey.OpenSubKey("SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full")
                if ($key) {
                    if ($key.GetValue("Release") -ne $null) {
                        $release = [Math]::Max($release, [int]$key.GetValue("Release"))
                    }
                    if ($key.GetValue("Install") -ne $null) {
                        $install = [Math]::Max($install, [int]$key.GetValue("Install"))
                    }
                    $key.Close()
                }
            } finally { $baseKey.Close() }
        } catch {}
    }

    # .NET 4.5+ uses Release; .NET 4.0 can be identified by Full\Install=1.
    if ($release -ge 378389 -or $install -eq 1) { return $true }
    return $false
}

# Administrator check
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = New-Object Security.Principal.WindowsPrincipal($identity)
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Install.bat faylini ishga tushiring va UAC oynasida YES bosing."
}

Write-Step "[1/5] Windows va .NET muhitini tekshirish..."
if (-not (Test-DotNet4)) {
    throw ".NET Framework 4.0 yoki undan yuqori versiya topilmadi. Ushbu dastur .NET Framework 4.0+ talab qiladi."
}
if (-not [Environment]::Is64BitOperatingSystem) {
    $officeBitness = "x86"
} else {
    $officeBitness = Get-OfficeBitness
}
Write-Host "Aniqlangan Office arxitekturasi: $officeBitness" -ForegroundColor Green

$frameworkDir = if ($officeBitness -eq "x64") {
    Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319"
} else {
    Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319"
}
$csc = Join-Path $frameworkDir "csc.exe"
$regasm = Join-Path $frameworkDir "RegAsm.exe"
if (-not (Test-Path $csc)) {
    throw ".NET C# kompilyatori topilmadi: $csc. .NET Framework 4.0+ Developer/Full komponentlari kerak bo'lishi mumkin."
}
if (-not (Test-Path $regasm)) {
    throw "Mos arxitekturadagi RegAsm topilmadi: $regasm"
}

$cs = Join-Path $root "src\UzAlifboOfficePro.cs"
if (-not (Test-Path $cs)) { throw "Manba kodi topilmadi: $cs" }
$outDir = Join-Path $root "bin"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$dll = Join-Path $outDir "UzAlifboOfficePro.dll"

Write-Step "[2/5] AnyCPU DLL kompilyatsiya qilinmoqda (.NET Framework 4.0+)..."
& $csc /nologo /target:library /platform:anycpu /optimize+ /debug- /out:$dll `
  /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll `
  /reference:System.Windows.Forms.dll /reference:Microsoft.CSharp.dll $cs
if ($LASTEXITCODE -ne 0 -or -not (Test-Path $dll)) {
    throw "Kompilyatsiya muvaffaqiyatsiz. DLL yaratilmadi."
}

Write-Step "[3/5] $officeBitness COM ro'yxatdan o'tkazilmoqda..."
& $regasm $dll /unregister 2>$null | Out-Null
& $regasm $dll /codebase /tlb
if ($LASTEXITCODE -ne 0) { throw "RegAsm COM ro'yxatdan o'tkazishda xato qaytardi." }

Write-Step "[4/5] Office Add-in kalitlari mos registry ko'rinishiga yozilmoqda..."
$registryView = if ($officeBitness -eq "x64") {
    [Microsoft.Win32.RegistryView]::Registry64
} else {
    [Microsoft.Win32.RegistryView]::Registry32
}
$hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
    [Microsoft.Win32.RegistryHive]::CurrentUser, $registryView)
try {
    foreach ($app in @("Word","Excel","PowerPoint")) {
        foreach ($officeVersion in @("","14.0","15.0","16.0")) {
            if ([string]::IsNullOrEmpty($officeVersion)) {
                $subPath = "Software\Microsoft\Office\$app\Addins\$progId"
            } else {
                $subPath = "Software\Microsoft\Office\$officeVersion\$app\Addins\$progId"
            }
            $key = $hkcu.CreateSubKey($subPath)
            $key.SetValue("FriendlyName", "UZ ALIFBO OFFICE PRO", [Microsoft.Win32.RegistryValueKind]::String)
            $key.SetValue("Description", "O'zbek alifbosi konvertori. Muallif: Akmal Abdullayev", [Microsoft.Win32.RegistryValueKind]::String)
            $key.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord)
            $key.SetValue("CommandLineSafe", 0, [Microsoft.Win32.RegistryValueKind]::DWord)
            $key.Close()
        }
    }
} finally { $hkcu.Close() }

Write-Step "[5/5] COM va Add-in ro'yxati tekshirilmoqda..."
$comType = [Type]::GetTypeFromProgID($progId, $false)
if ($null -eq $comType) {
    throw "ProgID COM ro'yxatidan topilmadi: $progId"
}

Write-Host ""
Write-Host "UZ ALIFBO OFFICE PRO v2.5.1 o'rnatildi." -ForegroundColor Green
Write-Host "Office arxitekturasi: $officeBitness"
Write-Host ".NET Framework: 4.0 yoki undan yuqori"
Write-Host "Excel, Word va PowerPoint dasturlarini to'liq yoping va qayta oching."
Write-Host "Diagnostika logi: $env:LOCALAPPDATA\UZ_ALIFBO_OFFICE_PRO\addin.log"
Write-Host "Muallif: Akmal Abdullayev"
