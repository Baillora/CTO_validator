@echo off
chcp 65001 > nul
echo [>] Установка глобальных команд 'sto' / 'cto' / 'сто' в систему...
python "%~dp0setup_cli.py"
pause
