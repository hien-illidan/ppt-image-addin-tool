@echo off
setlocal
rem Installs the "Replace Images" add-in for the current Windows user only.
rem No admin rights, no shared folder, no npm: copies the manifest to %LOCALAPPDATA%
rem and registers it the same way "npm start" does (HKCU ...\Wef\Developer).
rem The add-in itself loads from GitHub Pages, so the PC only needs internet.

set "ADDIN_ID=e0f63ea3-bc89-4446-bda1-b349d639451a"
set "DEST=%LOCALAPPDATA%\ImgToolAddin"
set "SRC=%~dp0manifest.prod.xml"
if not exist "%SRC%" set "SRC=%~dp0..\manifest.prod.xml"
if not exist "%SRC%" (
  echo [X] manifest.prod.xml not found next to install.cmd.
  goto :end
)

tasklist /FI "IMAGENAME eq POWERPNT.EXE" 2>nul | find /I "POWERPNT.EXE" >nul
if not errorlevel 1 (
  echo [!] Please close PowerPoint first, then run install.cmd again.
  goto :end
)

if not exist "%DEST%" mkdir "%DEST%"
copy /Y "%SRC%" "%DEST%\manifest.xml" >nul || (echo [X] Could not copy the manifest. & goto :end)
reg add "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v "%ADDIN_ID%" /t REG_SZ /d "%DEST%\manifest.xml" /f >nul || (echo [X] Could not register the add-in. & goto :end)

rem Clear the Office add-in cache so PowerPoint reads the new manifest and icons
if exist "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\" (
  for /d %%D in ("%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\*") do rd /s /q "%%D" 2>nul
  del /q "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\*" 2>nul
)

echo [OK] Installed. Open PowerPoint: the "Replace Images" button is on the Home tab (group "Img Tool").
:end
echo.
pause
