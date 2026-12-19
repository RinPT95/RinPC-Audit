@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
pushd "%~dp0"

title Push RinPC-Audit len GitHub (RinPT95/RinPC-Audit)

where git >nul 2>&1
if not "%ERRORLEVEL%"=="0" goto :NO_GIT

if not exist ".git" (
    git init
    git branch -M main
)

git remote get-url origin >nul 2>&1
if not "%ERRORLEVEL%"=="0" (
    git remote add origin https://github.com/RinPT95/RinPC-Audit.git
)

echo [*] Dang kiem tra trang thai tep...
git status -s

set /p "COMMIT_MSG=Nhap ghi chu cap nhat (Nhan Enter de dung mac dinh): "
if "%COMMIT_MSG%"=="" set "COMMIT_MSG=Update RinPC-Audit PowerShell Tool"

git add CLAUDE.md README.md RinPC-Audit.ps1 CHAY_KIEM_TRA_MAY_1CLICK.bat PUSH_TO_GITHUB_1CLICK.bat scripts/verify_locks.py
git commit -m "%COMMIT_MSG%"
git push -u origin main

if "%ERRORLEVEL%"=="0" goto :PUSH_OK
echo.
echo [!] Push that bai. Hay kiem tra quyen dang nhap GitHub hoac ket noi mang.
pause
popd
exit /b 1

:NO_GIT
echo [LOI] May chua cai dat Git CLI!
pause
popd
exit /b 1

:PUSH_OK
echo.
echo [OK] Da cap nhat thanh cong len https://github.com/RinPT95/RinPC-Audit
echo      Lenh PowerShell chay truc tiep:
echo      irm https://raw.githubusercontent.com/RinPT95/RinPC-Audit/main/RinPC-Audit.ps1 ^| iex
pause
popd
exit /b 0
