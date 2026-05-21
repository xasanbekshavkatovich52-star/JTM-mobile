# Flutter to'liq tuzatish — Administrator SHART EMAS
# Ishga tushirish:
#   cd C:\Users\user\Desktop\JTM_mobile
#   powershell -ExecutionPolicy Bypass -File .\FLUTTER_TUZAT.ps1

$ErrorActionPreference = "Stop"
$Host.UI.RawUI.WindowTitle = "FLUTTER TUZATISH"

function Write-Step($n, $msg) { Write-Host "`n[$n] $msg" -ForegroundColor Cyan }
function Write-Ok($msg) { Write-Host "  OK: $msg" -ForegroundColor Green }
function Write-Err($msg) { Write-Host "  XATO: $msg" -ForegroundColor Red }

$FlutterRoot = "C:\flutter"
$FlutterBin  = "$FlutterRoot\bin"
$FlutterBat  = "$FlutterBin\flutter.bat"

Write-Host "`n========================================" -ForegroundColor Yellow
Write-Host "   JTM — FLUTTER TUZATISH" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow

# --- 1. C:\flutter bormi? ---
Write-Step 1 "Flutter faylini qidirish"

if (-not (Test-Path $FlutterBat)) {
    $candidates = @(
        "$env:USERPROFILE\Downloads\flutter_windows_3.4.0-stable\flutter",
        "$env:USERPROFILE\Downloads\flutter_windows_3.24.5-stable\flutter",
        "$env:USERPROFILE\Downloads\flutter_windows_3.22.3-stable\flutter",
        "$env:USERPROFILE\Downloads\flutter",
        "$env:USERPROFILE\Desktop\flutter"
    )
    $src = $null
    foreach ($c in $candidates) {
        if (Test-Path "$c\bin\flutter.bat") { $src = $c; break }
    }
    if (-not $src) {
        Write-Host "  Downloads ichida qidirilmoqda..." -ForegroundColor Gray
        $bat = Get-ChildItem -Path "$env:USERPROFILE\Downloads" -Filter "flutter.bat" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($bat) {
            $src = (Split-Path (Split-Path $bat.FullName -Parent) -Parent)
        }
    }
    if ($src) {
        Write-Ok "Topildi: $src"
        Write-Host "  C:\flutter ga ko'chirilmoqda (2-5 daqiqa)..." -ForegroundColor Gray
        if (Test-Path $FlutterRoot) { Remove-Item $FlutterRoot -Recurse -Force }
        Copy-Item -Path $src -Destination $FlutterRoot -Recurse -Force
    } else {
        Write-Err "Flutter topilmadi!"
        Write-Host @"

  QILING:
  1) https://docs.flutter.dev/get-started/install/windows
  2) flutter_windows....zip yuklab, ZIP ni oching
  3) 'flutter' papkani C:\flutter ga ko'chiring
  4) Bu skriptni qayta ishga tushiring

"@ -ForegroundColor Yellow
        Read-Host "Enter"
        exit 1
    }
}

if (-not (Test-Path $FlutterBat)) {
    Write-Err "C:\flutter\bin\flutter.bat yo'q"
    exit 1
}
Write-Ok $FlutterBat

# --- 2. PATH (User) ---
Write-Step 2 "PATH ga qo'shish"
$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
if (-not $userPath) { $userPath = "" }
if ($userPath -notlike "*$FlutterBin*") {
    $newPath = if ($userPath.Trim()) { ($userPath.TrimEnd(';') + ";$FlutterBin") } else { $FlutterBin }
    [Environment]::SetEnvironmentVariable("Path", $newPath, "User")
    Write-Ok "User PATH yangilandi"
} else {
    Write-Ok "PATH da allaqachon bor"
}

# Joriy PowerShell sessiyasi
$env:Path = "$FlutterBin;" + [Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [Environment]::GetEnvironmentVariable("Path", "User")

# --- 3. Tekshiruv ---
Write-Step 3 "flutter --version"
& $FlutterBat --version
if ($LASTEXITCODE -ne 0) { Write-Err "flutter ishlamadi"; exit 1 }

Write-Step 4 "flutter doctor"
& $FlutterBat doctor

Write-Host "`n========================================" -ForegroundColor Green
Write-Host "  FLUTTER TAYYOR" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host @"

  YANGI PowerShell oching va yozing:
    flutter --version
    flutter doctor --android-licenses

  APK yig'ish:
    cd C:\Users\user\Desktop\JTM_mobile
    .\BUILD_APK.ps1

"@ -ForegroundColor White

# Litsenziya taklifi
$ans = Read-Host "Hozir android litsenziyalarni o'rnatishni sinaysizmi? (y/n)"
if ($ans -eq "y") {
    & $FlutterBat doctor --android-licenses
}

Read-Host "`nTugadi. Enter"
