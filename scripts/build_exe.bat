@echo off
chcp 65001 > nul
pushd "%~dp0.."
echo [>] Генерация эталонных шаблонов титульных листов...
python -m sto.templates_generator
if errorlevel 1 goto failed

python scripts/build_exe.py %*
if errorlevel 1 goto failed

if "%~1"=="" (
    copy /Y "dist\sto.exe" "%LOCALAPPDATA%\Microsoft\WindowsApps\sto.exe" > nul 2>&1
    copy /Y "dist\sto.exe" "%LOCALAPPDATA%\Microsoft\WindowsApps\cto.exe" > nul 2>&1
)
popd
pause
exit /b 0

:failed
echo [!] Ошибка при сборке.
popd
pause
exit /b 1
