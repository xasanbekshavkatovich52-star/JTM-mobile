@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul
title FLUTTER O'RNATISH
color 0B
cls

echo.
echo  ============================================
echo     FLUTTER O'RNATISH (avtomatik)
echo  ============================================
echo.

set "DEST=C:\flutter"
set "SRC="

:: --- Ko'p joylarni tekshirish ---
call :find "C:\flutter"
call :find "%USERPROFILE%\Downloads\flutter_windows_3.4.0-stable\flutter"
call :find "%USERPROFILE%\Downloads\flutter_windows_3.24.5-stable\flutter"
call :find "%USERPROFILE%\Downloads\flutter_windows_3.22.3-stable\flutter"
call :find "%USERPROFILE%\Downloads\flutter"
call :find "%USERPROFILE%\Desktop\flutter"
call :find "%USERPROFILE%\Documents\flutter"
call :find "D:\flutter"
call :find "E:\flutter"

:: Downloads ichida flutter.bat qidirish
if not defined SRC (
    echo [Qidiruv] Downloads ichida qidirilmoqda...
    for /f "delims=" %%i in ('dir /s /b "%USERPROFILE%\Downloads\flutter.bat" 2^>nul') do (
        set "FBAT=%%i"
        goto :found_in_downloads
    )
)
goto :after_search

:found_in_downloads
for %%i in ("%FBAT%") do set "SRC=%%~dpi"
set "SRC=!SRC:~0,-4!"
if "!SRC:~-1!"=="\" set "SRC=!SRC:~0,-1!"
echo [Qidiruv] Topildi: !SRC!
goto :after_search

:find
if defined SRC goto :eof
if exist "%~1\bin\flutter.bat" (
    set "SRC=%~1"
)
goto :eof

:after_search
if not defined SRC (
    echo.
    echo [XATO] Flutter papkasi avtomatik topilmadi!
    echo.
    echo ============================================
    echo   QO'LDA QILING (3 qadam):
    echo ============================================
    echo.
    echo  1) Explorer oching - Downloads ^(Zagruzki^)
    echo     flutter_windows....zip ni TOPING
    echo.
    echo  2) ZIP ustiga o'ng tugma - IZVLECH ^(Extract^)
    echo     Paydo bo'ladi: flutter papka
    echo     ICHIDA "bin" papka bo'lishi kerak
    echo.
    echo  3) "flutter" papkani KESIB ^(Ctrl+X^)
    echo     C:\ ga QO'YING ^(Ctrl+V^)
    echo     Natija: C:\flutter\bin\flutter.bat
    echo.
    echo  Keyin PATH:
    echo    Win+R - sysdm.cpl - Path - C:\flutter\bin qo'shing
    echo.
    echo  YOKI: flutter papka yo'lini quyida yozing
    echo  Masalan: C:\Users\user\Downloads\flutter_windows_3.4.0-stable\flutter
    echo.
    set /p "SRC=Flutter papka yo'li (bin ichida): "
    if "!SRC:~-1!"=="\" set "SRC=!SRC:~0,-1!"
    if not exist "!SRC!\bin\flutter.bat" (
        echo.
        echo [XATO] Bu yo'lda flutter.bat yo'q: !SRC!\bin\flutter.bat
        pause
        exit /b 1
    )
)

echo.
echo [OK] Manba: %SRC%
echo.

if /i "%SRC%"=="C:\flutter" (
    echo [OK] Allaqachon C:\flutter
    goto :path
)

if exist "%DEST%\bin\flutter.bat" (
    echo [2] C:\flutter mavjud. Yangilash uchun o'chirilsinmi? (E/H)
    choice /c EH /n /m "Tanlang E=Ha H=Yo'q: "
    if errorlevel 2 goto :path
    rmdir /s /q "%DEST%" 2>nul
)

echo [2] C:\flutter ga ko'chirilmoqda...
xcopy /E /I /Y "%SRC%\*" "%DEST%\"
if not exist "%DEST%\bin\flutter.bat" (
    echo [XATO] Ko'chirish muvaffaqiyatsiz!
    pause
    exit /b 1
)
echo [2] Tayyor: C:\flutter

:path
echo.
echo [3] PATH ga qo'shilmoqda...
powershell -NoProfile -Command "$p=[Environment]::GetEnvironmentVariable('Path','User'); if($p -notlike '*C:\flutter\bin*'){ [Environment]::SetEnvironmentVariable('Path', ($p.TrimEnd(';')+';C:\flutter\bin'), 'User'); 'OK' } else { 'Bor' }"

set "PATH=C:\flutter\bin;%PATH%"
echo.
echo [4] Tekshiruv:
"%DEST%\bin\flutter.bat" --version
if errorlevel 1 (
    echo [XATO] Ishlamadi
    pause
    exit /b 1
)

echo.
echo  ============================================
echo   FLUTTER O'RNATILDI!
echo  ============================================
echo.
echo  YANGI PowerShell oching:
echo    flutter doctor
echo    flutter doctor --android-licenses
echo.
echo  APK:  cd Desktop\JTM_mobile  ^&  BUILD_APK.ps1
echo.
pause
exit /b 0
