@echo off
rem qalamly: removes what qalamly-windows.cmd added (the registry values and the downloaded manifests).
chcp 65001 >nul
setlocal
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
reg delete "%KEY%" /v "0a94bbd7-03f7-418d-a6d5-9b798b3ff639" /f >nul 2>nul
reg delete "%KEY%" /v "f55c6985-3c60-40cd-b2a1-5e302e5739bc" /f >nul 2>nul
if exist "%LOCALAPPDATA%\qalamly" rmdir /s /q "%LOCALAPPDATA%\qalamly"
echo.
echo  qalamly olib tashlandi. Word va Excel'ni qayta oching.
echo  qalamly удалён. Откройте Word и Excel заново.
echo  qalamly has been removed. Open Word and Excel again.
echo.
pause
