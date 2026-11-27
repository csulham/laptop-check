@echo off
setlocal
cd /d "%~dp0"
title Used Laptop Check

rem Re-launch elevated (needed for disk SMART, TPM and BitLocker details).
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Requesting administrator rights...
    powershell -NoProfile -Command "try { Start-Process -FilePath '%~f0' -Verb RunAs -ErrorAction Stop; exit 0 } catch { exit 1 }"
    if not errorlevel 1 exit /b
    echo Administrator rights declined - running with limited checks.
    echo.
)

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0LaptopCheck.ps1" %*
echo.
pause
