@echo off
rem O'zbek Alifbo {VERSION} - uninstaller. Removes UzAlifbo.dotm from Word's STARTUP folder.
rem This file must stay ASCII: cmd.exe reads it in the console code page.
setlocal EnableExtensions
title O'zbek Alifbo {VERSION}

set "DEST=%APPDATA%\Microsoft\Word\STARTUP"
for /f "tokens=2,*" %%A in ('%SystemRoot%\System32\reg.exe query "HKCU\Software\Microsoft\Office\16.0\Word\Options" /v STARTUP-PATH 2^>nul ^| %SystemRoot%\System32\find.exe /i "STARTUP-PATH"') do set "DEST=%%B"

echo.
if not exist "%DEST%\UzAlifbo.dotm" goto :none

del /f /q "%DEST%\UzAlifbo.dotm" >nul 2>&1
if exist "%DEST%\UzAlifbo.dotm" goto :failed
%SystemRoot%\System32\reg.exe delete "HKCU\Software\VB and VBA Program Settings\UzAlifbo" /f >nul 2>&1

echo   [OK] O'zbek Alifbo o'chirildi. / O'zbek Alifbo has been removed.
echo.
pause
exit /b 0

:none
echo   O'zbek Alifbo o'rnatilmagan. / O'zbek Alifbo is not installed.
echo.
pause
exit /b 0

:failed
echo   [!] O'chirib bo'lmadi. Word'ni yoping va qayta urinib ko'ring.
echo   [!] Could not remove it. Close Word and run Uninstall.cmd again.
echo.
pause
exit /b 1
