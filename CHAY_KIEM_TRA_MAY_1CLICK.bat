@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
set "RINPC_BAT=%~f0"
pushd "%~dp0"

title RinPC-Audit - Kiem tra Nghiem thu, Ban quyen va Bao mat May tinh

if exist "RinPC-Audit.ps1" goto :CHECK_ADMIN
echo [LOI] Khong tim thay tep RinPC-Audit.ps1 trong cung thu muc!
pause
popd
exit /b 1

:CHECK_ADMIN
net session >nul 2>&1
if "%errorLevel%"=="0" goto :RUN_TOOL

echo [*] Dang yeu cau nang quyen Administrator cao nhat de doc day du phan cung, S.M.A.R.T va quet bao mat...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath 'cmd.exe' -ArgumentList ('/c \"\"' + $env:RINPC_BAT + '\"\"') -Verb RunAs"
if "%errorLevel%"=="0" (
    popd
    exit /b 0
)
echo [!] Khong nang quyen duoc, chuyen sang chay o che do User thuong...

:RUN_TOOL
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\RinPC-Audit.ps1"
set "EXIT_CODE=%ERRORLEVEL%"

if not "%EXIT_CODE%"=="0" (
    echo.
    echo [!] Chuong trinh ket thuc voi ma: %EXIT_CODE%
    pause
)

popd
exit /b %EXIT_CODE%
