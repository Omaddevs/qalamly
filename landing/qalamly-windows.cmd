@echo off
rem qalamly: adds the Word and Excel add-in to desktop Office on Windows (Microsoft 365, Office 2021+).
rem What it does, and nothing else:
rem   0. checks the Office on this PC: Office 2016 and 2019 open add-ins in Internet Explorer, where
rem      qalamly opens its lite version (chat, translation, Cyrillic-Latin, formulas); it says so
rem   1. downloads the two add-in manifests from https://qalamly.uz into %LOCALAPPDATA%\qalamly
rem   2. registers them for the current user only, under HKCU\Software\Microsoft\Office\16.0\WEF\Developer
rem      (the same key Microsoft's office-addin-dev-settings tool uses). No admin rights, no network share.
rem To undo it, run qalamly-windows-remove.cmd from https://qalamly.uz/support.html
chcp 65001 >nul
setlocal
set "DIR=%LOCALAPPDATA%\qalamly"
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "WORD_ID=0a94bbd7-03f7-418d-a6d5-9b798b3ff639"
set "EXCEL_ID=f55c6985-3c60-40cd-b2a1-5e302e5739bc"

echo.
echo  qalamly — Word va Excel uchun plagin qo'shilmoqda...
echo  qalamly — добавляем надстройку для Word и Excel...
echo  qalamly — adding the add-in to Word and Excel...
echo.

call :office

if not exist "%DIR%" mkdir "%DIR%" || goto :fail
call :get "https://qalamly.uz/manifest.xml" "%DIR%\qalamly-word.xml" || goto :fail
call :get "https://qalamly.uz/manifest-excel.xml" "%DIR%\qalamly-excel.xml" || goto :fail
reg add "%KEY%" /v "%WORD_ID%" /t REG_SZ /d "%DIR%\qalamly-word.xml" /f >nul || goto :fail
reg add "%KEY%" /v "%EXCEL_ID%" /t REG_SZ /d "%DIR%\qalamly-excel.xml" /f >nul || goto :fail

echo  Tayyor! Word va Excel'ni to'liq yoping va qayta oching: Bosh sahifa (Home) ^> qalamly.
echo  Готово! Полностью закройте Word и Excel и откройте снова: Главная (Home) ^> qalamly.
echo  Done! Close Word and Excel completely and open them again: Home ^> qalamly.
echo.
if not "%OFFICE%"=="ok" call :lite
pause
exit /b 0

:lite
echo  Office 2016 yoki 2019: qalamly yengil versiyada ochiladi (AI chat, tarjima, Kirill-Lotin, formula).
echo  Barcha imkoniyatlar Microsoft 365, Office 2021+ yoki brauzerdagi Word/Excel'da (word.new, excel.new).
echo  Office 2016 или 2019: qalamly откроется в облегчённой версии (AI-чат, перевод, кириллица-латиница, формулы).
echo  Все возможности — в Microsoft 365, Office 2021+ или Word/Excel в браузере (word.new, excel.new).
echo  Office 2016 or 2019: qalamly opens in its lite version (AI chat, translation, Cyrillic-Latin, formulas).
echo  Everything else is in Microsoft 365, Office 2021+ or Word/Excel on the web (word.new, excel.new).
if defined IDS echo  [Office: %IDS% %VER%]
echo.
exit /b 0

rem Sets OFFICE to "ok", "old" or "none" from what Click-to-Run Office records about itself.
rem Microsoft 365, Office 2019, 2021 and 2024 are all Click-to-Run; no such record means Office 2016
rem or 2013 installed from an MSI, or no Office at all. Of those with a record:
rem   - Microsoft 365 (product ids O365...) runs add-ins in WebView2 from build 16.0.13530 (version 2101);
rem   - Office 2021 and 2024 always do;
rem   - Office 2019 and the Click-to-Run Office 2016 (ids like ProPlusRetail, Excel2019Retail) use Internet Explorer.
:office
set "OFFICE=none"
set "IDS="
set "VER="
set "C2R=HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
for /f "tokens=2,*" %%a in ('reg query "%C2R%" /v ProductReleaseIds 2^>nul ^| find /i "ProductReleaseIds"') do set "IDS=%%b"
if not defined IDS for /f "tokens=2,*" %%a in ('reg query "%C2R%" /v ProductReleaseIds /reg:64 2^>nul ^| find /i "ProductReleaseIds"') do set "IDS=%%b"
if not defined IDS exit /b 0
for /f "tokens=2,*" %%a in ('reg query "%C2R%" /v VersionToReport 2^>nul ^| find /i "VersionToReport"') do set "VER=%%b"
if not defined VER for /f "tokens=2,*" %%a in ('reg query "%C2R%" /v VersionToReport /reg:64 2^>nul ^| find /i "VersionToReport"') do set "VER=%%b"
set "OFFICE=old"
echo %IDS%| findstr /i "O365 M365 Microsoft365 2021 2024" >nul && set "OFFICE=ok"
rem No version recorded: don't judge by the build.
set "BUILD=99999"
if defined VER for /f "tokens=3 delims=." %%v in ("%VER%") do set "BUILD=%%v"
if "%OFFICE%"=="ok" if %BUILD% LSS 13530 set "OFFICE=old"
exit /b 0

:get
where curl.exe >nul 2>nul && (curl.exe -fsSL -o "%~2" "%~1" && exit /b 0)
powershell -NoProfile -Command "try { [Net.ServicePointManager]::SecurityProtocol = 'Tls12'; Invoke-WebRequest -UseBasicParsing -Uri '%~1' -OutFile '%~2'; exit 0 } catch { exit 1 }"
exit /b %errorlevel%

:fail
echo.
echo  Xatolik: internet aloqasini tekshirib, qayta urinib ko'ring. Yordam: https://qalamly.uz/support.html
echo  Ошибка: проверьте подключение к интернету и попробуйте снова. Помощь: https://qalamly.uz/support.html
echo  Something went wrong: check your internet connection and try again. Help: https://qalamly.uz/support.html
echo.
pause
exit /b 1
