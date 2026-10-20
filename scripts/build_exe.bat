@echo off
chcp 65001 > nul
pushd "%~dp0.."
echo [>] Сборка автономного sto.exe через PyInstaller...
python -m PyInstaller --noconfirm --onefile --name sto --collect-data docx --add-data "templates;templates" --add-data ".version;." main.py
if %ERRORLEVEL% equ 0 (
    echo.
    echo =================================================================
    echo УСПЕШНО! Файл sto.exe собран в папке dist\sto.exe
    echo =================================================================
    copy /Y "dist\sto.exe" "%LOCALAPPDATA%\Microsoft\WindowsApps\sto.exe" > nul 2>&1
    copy /Y "dist\sto.exe" "%LOCALAPPDATA%\Microsoft\WindowsApps\cto.exe" > nul 2>&1
    echo Обновлены глобальные команды sto и cto в системе.
) else (
    echo [!] Ошибка при сборке.
)
popd
pause
