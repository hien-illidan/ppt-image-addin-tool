@echo off
setlocal
rem Removes the "Replace Images" add-in installed by install.cmd (current user only).

set "ADDIN_ID=e0f63ea3-bc89-4446-bda1-b349d639451a"
set "DEST=%LOCALAPPDATA%\ImgToolAddin"

tasklist /FI "IMAGENAME eq POWERPNT.EXE" 2>nul | find /I "POWERPNT.EXE" >nul
if not errorlevel 1 (
  echo [!] Please close PowerPoint first, then run uninstall.cmd again.
  goto :end
)

reg delete "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v "%ADDIN_ID%" /f >nul 2>&1
if exist "%DEST%" rd /s /q "%DEST%"
echo [OK] Removed. The button disappears the next time PowerPoint starts.
:end
echo.
pause
