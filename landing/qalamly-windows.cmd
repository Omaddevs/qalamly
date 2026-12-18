@echo off
rem qalamly: adds the Word and Excel add-in to desktop Office on Windows (2016, 2019, 2021, 2024, Microsoft 365).
rem What it does, and nothing else:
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

if not exist "%DIR%" mkdir "%DIR%" || goto :fail
call :get "https://qalamly.uz/manifest.xml" "%DIR%\qalamly-word.xml" || goto :fail
call :get "https://qalamly.uz/manifest-excel.xml" "%DIR%\qalamly-excel.xml" || goto :fail
reg add "%KEY%" /v "%WORD_ID%" /t REG_SZ /d "%DIR%\qalamly-word.xml" /f >nul || goto :fail
reg add "%KEY%" /v "%EXCEL_ID%" /t REG_SZ /d "%DIR%\qalamly-excel.xml" /f >nul || goto :fail

echo  Tayyor! Word va Excel'ni to'liq yoping va qayta oching: Bosh sahifa (Home) ^> qalamly.
echo  Готово! Полностью закройте Word и Excel и откройте снова: Главная (Home) ^> qalamly.
echo  Done! Close Word and Excel completely and open them again: Home ^> qalamly.
echo.
pause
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
