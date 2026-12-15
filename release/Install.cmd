@echo off
rem O'zbek Alifbo {VERSION} - installer. Copies UzAlifbo.dotm into Word's STARTUP folder.
rem This file must stay ASCII: cmd.exe reads it in the console code page.
setlocal EnableExtensions
title O'zbek Alifbo {VERSION}
set "SRC=%~dp0UzAlifbo.dotm"

echo.
echo   O'zbek Alifbo {VERSION}  -  Lotin / Kirill / Yangi alifbo, Microsoft Word uchun
echo   ==============================================================================
echo.

if not exist "%SRC%" goto :nofile

rem Word's startup folder; a custom one set in Word Options wins
set "DEST=%APPDATA%\Microsoft\Word\STARTUP"
for /f "tokens=2,*" %%A in ('%SystemRoot%\System32\reg.exe query "HKCU\Software\Microsoft\Office\16.0\Word\Options" /v STARTUP-PATH 2^>nul ^| %SystemRoot%\System32\find.exe /i "STARTUP-PATH"') do set "DEST=%%B"

%SystemRoot%\System32\tasklist.exe /fi "imagename eq WINWORD.EXE" /nh 2>nul | %SystemRoot%\System32\find.exe /i "WINWORD.EXE" >nul
if errorlevel 1 goto :copy
echo   Microsoft Word ochiq. Ishingizni saqlang, Word'ni yoping va istalgan tugmani bosing.
echo   Microsoft Word is open. Save your work, close Word, then press any key.
echo.
pause >nul

:copy
if not exist "%DEST%" mkdir "%DEST%"
copy /y "%SRC%" "%DEST%\UzAlifbo.dotm" >nul 2>&1
if errorlevel 1 goto :failed

rem a file downloaded from the internet is blocked by Windows: unblock the installed copy
set "UZ_FILE=%DEST%\UzAlifbo.dotm"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath $env:UZ_FILE" >nul 2>&1

echo   [OK] O'rnatildi:  %DEST%\UzAlifbo.dotm
echo.
echo   Word'ni oching: lentada "O'zbek Alifbo" yorlig'i paydo bo'ladi.
echo   Open Word: an "O'zbek Alifbo" tab appears on the ribbon.
echo.
pause
exit /b 0

:nofile
echo   [!] UzAlifbo.dotm topilmadi. Avval ZIP faylni to'liq oching:
echo       ZIP ustida o'ng tugma - "Extract All" / "Izvlech vse", so'ng Install.cmd ni shu papkadan ishga tushiring.
echo   [!] UzAlifbo.dotm not found. Right-click the ZIP, choose "Extract All",
echo       then run Install.cmd from the extracted folder.
echo.
pause
exit /b 1

:failed
echo   [!] Faylni nusxalab bo'lmadi. Word'ni to'liq yoping va Install.cmd ni qayta ishga tushiring.
echo   [!] Could not copy the file. Close Word completely and run Install.cmd again.
echo       %DEST%
echo.
pause
exit /b 1
