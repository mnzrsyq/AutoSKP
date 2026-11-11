@echo off
cd /d "%~dp0"
title Build SKP Otomatis
echo ========================================
echo   Build SKP Otomatis + Installer
echo ========================================
echo.

set "PY="
where python >nul 2>&1
if not errorlevel 1 set "PY=python"
if "%PY%"=="" (
  where py >nul 2>&1
  if not errorlevel 1 set "PY=py -3"
)
if "%PY%"=="" goto no_python

echo [1] Membuat aplikasi...
%PY% -m PyInstaller --noconfirm --clean SKP-Otomatis.spec
if errorlevel 1 goto gagal

set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LocalAppData%\Programs\Inno Setup 6\ISCC.exe"
if "%ISCC%"=="" goto no_inno

echo.
echo [2] Membuat installer Inno Setup...
"%ISCC%" installer.iss
if errorlevel 1 goto gagal

echo.
echo Selesai: dist\installer\SKP-Otomatis-Setup.exe
pause
exit /b 0

:no_python
echo Python tidak ditemukan. Python hanya diperlukan untuk membuat build.
pause
exit /b 1

:no_inno
echo Inno Setup 6 tidak ditemukan. Pasang Inno Setup 6 lalu jalankan ulang.
pause
exit /b 1

:gagal
echo Build gagal. Periksa pesan error di atas.
pause
exit /b 1
