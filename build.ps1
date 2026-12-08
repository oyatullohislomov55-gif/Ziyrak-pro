# ============================================================================
#  Ziyrak-Pro — yig'iş skripti (Windows PowerShell, .NET Framework 4.x)
#
#  Işlatilişi:
#     powershell -ExecutionPolicy Bypass -File .\build.ps1
#
#  Skript Ziyrak.cs ni csc.exe bilan yig'adi: 0 xato, 0 ogohlantiriş.
# ============================================================================

$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot

$source = "Ziyrak.cs"
$output = "Ziyrak-Pro.exe"

if (-not (Test-Path $source)) {
    throw "$source topilmadi. build.ps1 ni Ziyrak.cs bilan bir jildga qo'ying."
}

$csc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    $csc = Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe"
}
if (-not (Test-Path $csc)) {
    throw "csc.exe topilmadi. Windows 10/11 da .NET Framework 4.x örnatilgan böladi."
}

Write-Host "Yig'ilyapti: $source -> $output" -ForegroundColor Cyan

$arguments = @(
    "/nologo",
    "/target:winexe",
    "/platform:anycpu",
    "/optimize+",
    "/warn:4",
    "/warnaserror+",
    "/out:$output",
    "/r:System.dll",
    "/r:System.Drawing.dll",
    "/r:System.Windows.Forms.dll",
    $source
)

& $csc @arguments

if ($LASTEXITCODE -ne 0) {
    throw "csc.exe xato bilan tugadi (kod: $LASTEXITCODE)."
}

Write-Host "TAYYOR: $output  (0 xato, 0 ogohlantiriş)" -ForegroundColor Green
Write-Host "Işga tuşiriş: Start-Process .\$output" -ForegroundColor Yellow
