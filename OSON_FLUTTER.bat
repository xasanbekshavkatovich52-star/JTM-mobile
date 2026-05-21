@echo off
chcp 65001 >nul
title Flutter - oson o'rnatish
echo.
echo ============================================
echo   FLUTTER OSON O'RNATISH
echo ============================================
echo.

set "DEST=C:\flutter"
set "SRC1=%USERPROFILE%\Downloads\flutter_windows_3.4.0-stable\flutter"
set "SRC2=%USERPROFILE%\Downloads\flutter"
set "SRC3=%USERPROFILE%\Desktop\flutter"

if exist "%DEST%\bin\flutter.bat" (
    echo [OK] Flutter allaqachon C:\flutter da
    goto :path
)

if exist "%SRC1%\bin\flutter.bat" (
    set "SRC=%SRC1%"
    goto :copy
)
if exist "%SRC2%\bin\flutter.bat" (
    set "SRC=%SRC2%"
    goto :copy
)
if exist "%SRC3%\bin\flutter.bat" (
    set "SRC=%SRC3%"
    goto :copy
)

echo [XATO] Flutter papkasi topilmadi!
echo.
echo ZIP ni oching va quyidagilardan biriga tenglashtiring:
echo   %SRC1%
echo.
echo Yoki qo'lda: flutter papkasini C:\flutter ga ko'chiring
echo   ichida bin\flutter.bat bo'lishi kerak.
pause
exit /b 1

:copy
echo Topildi: %SRC%
echo Ko'chirilmoqda: %DEST% ...
echo (Bir necha daqiqa davom etishi mumkin)
if exist "%DEST%" rmdir /s /q "%DEST%" 2>nul
xcopy /E /I /Y /Q "%SRC%" "%DEST%" >nul
if not exist "%DEST%\bin\flutter.bat" (
    echo [XATO] Ko'chirish muvaffaqiyatsiz!
    pause
    exit /b 1
)
echo [OK] Flutter C:\flutter ga o'rnatildi

:path
echo.
echo PATH ga qo'shilmoqda...
for /f "tokens=2*" %%a in ('reg query "HKCU\Environment" /v Path 2^>nul') do set "OLDPATH=%%b"
echo %OLDPATH% | find /i "C:\flutter\bin" >nul
if %errorlevel%==0 (
    echo [OK] PATH da allaqachon bor
) else (
    setx PATH "%OLDPATH%;C:\flutter\bin" >nul
    echo [OK] PATH yangilandi
)

echo.
echo ============================================
echo   MUHIM: Yangi PowerShell/CMD oching!
echo ============================================
echo.
set "PATH=C:\flutter\bin;%PATH%"
echo Tekshiruv:
flutter --version
if errorlevel 1 (
    echo.
    echo Yangi terminal ochgach:  flutter --version
    pause
    exit /b 1
)

echo.
echo --- flutter doctor ---
flutter doctor
echo.
echo Keyingi qadamlar:
echo   1) Android Studio o'rnating
echo   2) flutter doctor --android-licenses
echo   3) cd Desktop\JTM_mobile
echo   4) BUILD_APK.ps1
echo.
pause
