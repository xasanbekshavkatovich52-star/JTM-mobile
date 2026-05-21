@echo off
chcp 65001 >nul
echo ========================================
echo   FLUTTER TEKSHIRUV
echo ========================================
echo.

if exist "C:\flutter\bin\flutter.bat" (
    set "PATH=C:\flutter\bin;%PATH%"
    echo [OK] C:\flutter\bin qo'shildi (vaqtinchalik)
) else (
    echo [OGOH] C:\flutter\bin topilmadi.
    echo ZIP ni C:\flutter ga ochganingizni tekshiring.
    echo.
)

where flutter 2>nul
if errorlevel 1 (
    echo [XATO] flutter buyrug'i topilmadi!
    echo PATH ga C:\flutter\bin qo'shing va yangi CMD oching.
    pause
    exit /b 1
)

echo.
flutter --version
echo.
echo --- flutter doctor ---
flutter doctor
echo.
echo Litsenziya kerak bo'lsa:
echo   flutter doctor --android-licenses
echo.
pause
