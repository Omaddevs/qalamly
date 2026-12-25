@echo off
rem qalamly: adds the Word, Excel and PowerPoint add-in to desktop Office on Windows (2016, 2019, 2021, 2024, Microsoft 365).
rem What it does, and nothing else:
rem   1. waits until Word, Excel and PowerPoint are closed (Office reads its add-ins only when it starts),
rem      or closes them the normal way if asked, so they offer to save your work
rem   2. downloads the three add-in manifests from https://qalamly.uz into %LOCALAPPDATA%\qalamly
rem   3. registers them for the current user only, under HKCU\Software\Microsoft\Office\16.0\WEF\Developer
rem      (the same key Microsoft's office-addin-dev-settings tool uses). No admin rights, no network share.
rem   4. opens Word, where qalamly is on the Home tab
rem To undo it, run qalamly-windows-remove.cmd from https://qalamly.uz/support.html
chcp 65001 >nul
setlocal
set "DIR=%LOCALAPPDATA%\qalamly"
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "WORD_ID=0a94bbd7-03f7-418d-a6d5-9b798b3ff639"
set "EXCEL_ID=f55c6985-3c60-40cd-b2a1-5e302e5739bc"
set "PPT_ID=72a4e8fe-4f7d-4290-9186-8cd381925880"

echo.
echo  qalamly — Word, Excel va PowerPoint uchun plagin qo'shilmoqda...
echo  qalamly — добавляем надстройку для Word, Excel и PowerPoint...
echo  qalamly — adding the add-in to Word, Excel and PowerPoint...
echo.

:closed
set "OPEN="
tasklist /NH /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul && set "OPEN=1"
tasklist /NH /FI "IMAGENAME eq EXCEL.EXE" 2>nul | find /I "EXCEL.EXE" >nul && set "OPEN=1"
tasklist /NH /FI "IMAGENAME eq POWERPNT.EXE" 2>nul | find /I "POWERPNT.EXE" >nul && set "OPEN=1"
if not defined OPEN goto :install
echo  Word, Excel yoki PowerPoint ochiq. Plagin ular yopilib, qayta ochilganda ko'rinadi.
echo  Word, Excel или PowerPoint открыт. Надстройка появится, когда их закроют и откроют снова.
echo  Word, Excel or PowerPoint is open. The add-in appears once they are closed and opened again.
echo.
echo    1 — Men yopdim / Я закрыл(а) / I closed them
echo    2 — Yopib qo'y (saqlashni so'raydi) / Закрыть за меня (спросит о сохранении) / Close them for me (asks to save)
echo    3 — Baribir davom et / Всё равно продолжить / Continue anyway
choice /C 123 /N
if errorlevel 3 goto :install
if errorlevel 2 goto :closeoffice
goto :closed

:closeoffice
rem The normal close: Word, Excel and PowerPoint ask about unsaved documents. Never forced.
taskkill /IM WINWORD.EXE >nul 2>nul
taskkill /IM EXCEL.EXE >nul 2>nul
taskkill /IM POWERPNT.EXE >nul 2>nul
echo.
echo  Word, Excel va PowerPoint yopilmoqda: saqlash so'ralsa, javob bering...
echo  Закрываем Word, Excel и PowerPoint: если спросят о сохранении, ответьте...
echo  Closing Word, Excel and PowerPoint: answer if they ask to save...
echo.
timeout /t 5 /nobreak >nul
goto :closed

:install
if not exist "%DIR%" mkdir "%DIR%" || goto :fail
call :get "https://qalamly.uz/manifest.xml" "%DIR%\qalamly-word.xml" || goto :fail
call :get "https://qalamly.uz/manifest-excel.xml" "%DIR%\qalamly-excel.xml" || goto :fail
call :get "https://qalamly.uz/manifest-powerpoint.xml" "%DIR%\qalamly-powerpoint.xml" || goto :fail
reg add "%KEY%" /v "%WORD_ID%" /t REG_SZ /d "%DIR%\qalamly-word.xml" /f >nul || goto :fail
reg add "%KEY%" /v "%EXCEL_ID%" /t REG_SZ /d "%DIR%\qalamly-excel.xml" /f >nul || goto :fail
reg add "%KEY%" /v "%PPT_ID%" /t REG_SZ /d "%DIR%\qalamly-powerpoint.xml" /f >nul || goto :fail

echo.
echo  Tayyor! Word'da yuqoridagi "Bosh sahifa" (Home) varag'ining o'ng chetida qalamly tugmasini bosing.
echo  Готово! В Word на вкладке "Главная" (Home) справа нажмите кнопку qalamly.
echo  Done! In Word, press the qalamly button at the right end of the Home tab.
echo.
echo  Excel va PowerPoint'da ham xuddi shu joyda. / В Excel и PowerPoint — там же. / Same place in Excel and PowerPoint.
echo.
if defined OPEN (
  echo  Word, Excel va PowerPoint'ni to'liq yopib, qayta oching.
  echo  Полностью закройте Word, Excel и PowerPoint и откройте снова.
  echo  Close Word, Excel and PowerPoint completely and open them again.
  echo.
) else (
  reg query "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe" >nul 2>nul && start "" winword.exe
)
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
