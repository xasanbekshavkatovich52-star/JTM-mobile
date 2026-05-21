# JTM Mobile — APK yig'ish (python -m pip / python -m flet)
# PowerShell: Set-ExecutionPolicy -Scope Process Bypass; .\BUILD_APK.ps1

$ErrorActionPreference = "Continue"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$Log = Join-Path $Root "build_log.txt"
Set-Location $Root

function Log($msg) {
    $line = "$(Get-Date -Format 'HH:mm:ss') $msg"
    Write-Host $line
    Add-Content -Path $Log -Value $line -Encoding UTF8
}

function Run-Py($args) {
    $out = & python @args 2>&1
    $out | ForEach-Object { Log $_ }
    return $LASTEXITCODE
}

"" | Set-Content $Log -Encoding UTF8
Log "=== JTM APK BUILD ==="

if (-not (Test-Path "JTM.py")) {
    $src = Join-Path (Split-Path $Root -Parent) "JTM.py"
    if (Test-Path $src) { Copy-Item $src "JTM.py" -Force; Log "JTM.py nusxalandi" }
    else { Log "XATO: JTM.py topilmadi!"; Read-Host "Enter"; exit 1 }
}

$pyv = python --version 2>&1
if ($LASTEXITCODE -ne 0) { Log "XATO: python topilmadi"; Read-Host "Enter"; exit 1 }
Log "Python: $pyv"

Log "pip (python -m pip)..."
Run-Py @("-m", "pip", "install", "--upgrade", "pip") | Out-Null
Run-Py @("-m", "pip", "install", "flet", "python-docx", "openpyxl") | Out-Null

$fletCheck = python -m flet --version 2>&1
Log "Flet: $fletCheck"

if (Test-Path "C:\flutter\bin\flutter.bat") {
    $env:Path = "C:\flutter\bin;" + $env:Path
}

$flutter = Get-Command flutter -ErrorAction SilentlyContinue
if (-not $flutter) {
    if (Test-Path "C:\flutter\bin\flutter.bat") {
        Log "flutter PATH da yo'q, lekin C:\flutter\bin mavjud"
    }
    Log "=========================================="
    Log "XATO: Flutter SDK topilmadi!"
    Log "APK yig'ish uchun Flutter SHART:"
    Log "  1) https://docs.flutter.dev/get-started/install/windows"
    Log "  2) Android Studio -> SDK Manager -> Android SDK"
    Log "  3) flutter doctor"
    Log "  4) flutter doctor --android-licenses"
    Log "=========================================="
    Log "Avval FLUTTER_TUZAT.bat ni ishga tushiring!"
    Read-Host "Enter"
    exit 1
}

$flutterExe = if (Get-Command flutter -ErrorAction SilentlyContinue) { "flutter" } else { "C:\flutter\bin\flutter.bat" }
& $flutterExe --version 2>&1 | ForEach-Object { Log "Flutter: $_" }
& $flutterExe doctor 2>&1 | ForEach-Object { Log $_ }

Log "setup_assets.py (rasmlar)..."
Run-Py @("setup_assets.py") | Out-Null
Log "build_assets.py..."
Run-Py @("build_assets.py") | Out-Null

Log "flet build apk (5-20 daqiqa)..."
$env:FLET_BUILD_VERBOSE = "1"
if (Test-Path "C:\flutter\bin\flutter.bat") { $env:Path = "C:\flutter\bin;" + $env:Path }
Run-Py @("-m", "flet", "build", "apk") | Out-Null

$apks = Get-ChildItem -Path $Root -Filter "*.apk" -Recurse -ErrorAction SilentlyContinue
if ($apks) {
    Log "=== MUVAFFAQIYAT ==="
    foreach ($a in $apks) {
        Log "APK: $($a.FullName)"
        Copy-Item $a.FullName (Join-Path $Root "JTM_Mobile.apk") -Force
    }
    Write-Host "`nTAYYOR: $Root\JTM_Mobile.apk" -ForegroundColor Green
} else {
    Log "=== APK TOPILMADI ==="
    Write-Host "`nXATO: build_log.txt ni oching" -ForegroundColor Red
}

Read-Host "`nTugadi. Enter"
