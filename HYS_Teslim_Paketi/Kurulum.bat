@echo off
setlocal
cd /d "%~dp0"

if not exist "HYS.xlsm" (
  echo HYS.xlsm bulunamadi.
  pause
  exit /b 1
)

cscript //Nologo VBA\HYS_Kurulum.vbs "%~dp0HYS.xlsm"
if errorlevel 1 (
  echo Kurulum tamamlanmadi.
  pause
  exit /b 1
)

echo HYS Excel kurulum islemi tamamlandi.
pause
