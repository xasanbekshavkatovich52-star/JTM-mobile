# Flutter PATH tuzatish — PowerShell da ishga tushiring:
#   Set-ExecutionPolicy -Scope Process Bypass
#   cd C:\Users\user\Desktop\JTM_mobile
#   .\FLUTTER_PATH_TUZAT.ps1

$ErrorActionPreference = "Continue"
$flutterBin = "C:\flutter\bin"
$flutterBat = "$flutterBin\flutter.bat"

Write-Host "`n=== FLUTTER TEKSHIRUV ===" -ForegroundColor Cyan

if (-not (Test-Path $flutterBat)) {
    Write-Host "[XATO] Topilmadi: $flutterBat" -ForegroundColor Red
    Write-Host "`nQILING:" -ForegroundColor Yellow
    Write-Host "  1. Downloads dan flutter papkani C:\flutter ga ko'chiring"
    Write-Host "  2. Bo'lishi kerak: C:\flutter\bin\flutter.bat"
    Write-Host "`nQidiruv Downloads ichida..."
    $found = Get-ChildItem -Path "$env:USERPROFILE\Downloads" -Filter "flutter.bat" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) {
        $realFlutter = Split-Path (Split-Path $found.FullName -Parent) -Parent
        if (Test-Path "$realFlutter\bin\flutter.bat") {
            Write-Host "[Topildi] $realFlutter" -ForegroundColor Green
            Write-Host "Ko'chirish: Copy-Item -Recurse '$realFlutter' 'C:\flutter' -Force"
            $ok = Read-Host "Hozir C:\flutter ga ko'chirilsinmi? (y/n)"
            if ($ok -eq "y") {
                if (Test-Path "C:\flutter") { Remove-Item "C:\flutter" -Recurse -Force }
                Copy-Item -Path $realFlutter -Destination "C:\flutter" -Recurse -Force
                Write-Host "[OK] Ko'chirildi" -ForegroundColor Green
            }
        }
    }
    if (-not (Test-Path $flutterBat)) {
        Read-Host "`nAvval C:\flutter ni tayyorlang, keyin skriptni qayta ishga tushiring"
        exit 1
    }
}

Write-Host "[OK] Flutter fayl: $flutterBat" -ForegroundColor Green

# PATH ga qo'shish (User)
$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
if ($userPath -notlike "*$flutterBin*") {
    $newPath = ($userPath.TrimEnd(";") + ";$flutterBin")
    [Environment]::SetEnvironmentVariable("Path", $newPath, "User")
    Write-Host "[OK] PATH ga qo'shildi: $flutterBin" -ForegroundColor Green
} else {
    Write-Host "[OK] PATH da allaqachon bor" -ForegroundColor Green
}

# Joriy sessiya uchun
$env:Path = "$flutterBin;" + $env:Path

Write-Host "`n--- flutter --version ---" -ForegroundColor Cyan
& $flutterBat --version

Write-Host "`n--- flutter doctor ---" -ForegroundColor Cyan
& $flutterBat doctor

Write-Host "`n========================================" -ForegroundColor Green
Write-Host "TAYYOR! Yangi PowerShell oching yoki yozing:" -ForegroundColor Green
Write-Host "  flutter --version" -ForegroundColor White
Write-Host "  flutter doctor --android-licenses" -ForegroundColor White
Write-Host "========================================`n" -ForegroundColor Green
