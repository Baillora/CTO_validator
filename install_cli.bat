@echo off
chcp 65001 > nul
echo Установка глобальной команды 'sto' в систему...
python "%~dp0setup_cli.py"
pause
