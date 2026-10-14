"""
Установщик глобальной команды 'sto' в систему Windows.
Позволяет вызывать 'sto' из любой папки в терминале (как curl, git, python).
"""
import os
import sys

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
MAIN_PY = os.path.join(PROJECT_DIR, "main.py")

TARGET_DIRS = [
    os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WindowsApps"),
    os.path.expanduser(r"~\bin"),
    os.path.expanduser(r"~/.local/bin"),
]


def install():
    print(f"[>] Настройка глобальной команды 'sto' для СТО 7.5.04–2019...")
    print(f"[>] Путь к проекту: {PROJECT_DIR}")

    # Содержимое для batch-файла (Windows-1251)
    # CMD на русскоязычной Windows читает batch-скрипты в кодировке Windows-1251
    cmd_content = f'@echo off\npython "{MAIN_PY}" %*\n'

    # Содержимое для PowerShell (sto.ps1)
    ps1_content = f'& python "{MAIN_PY}" @args\n'

    installed_paths = []

    for target_dir in TARGET_DIRS:
        if os.path.exists(target_dir):
            try:
                # 1. Запись sto.cmd (в cp1251)
                cmd_path = os.path.join(target_dir, "sto.cmd")
                with open(cmd_path, "w", encoding="cp1251", errors="replace") as f:
                    f.write(cmd_content)

                # 2. Запись sto.ps1 (в utf-8)
                ps1_path = os.path.join(target_dir, "sto.ps1")
                with open(ps1_path, "w", encoding="utf-8") as f:
                    f.write(ps1_content)

                installed_paths.append(cmd_path)
                print(f"[+] Успешно установлен в: {cmd_path}")
            except Exception as e:
                print(f"[-] Не удалось записать в {target_dir}: {e}")

    # Создаем локальный sto.cmd в папке проекта
    local_cmd = os.path.join(PROJECT_DIR, "sto.cmd")
    with open(local_cmd, "w", encoding="cp1251", errors="replace") as f:
        f.write(cmd_content)

    if installed_paths:
        print("\n" + "=" * 70)
        print("✓ УСПЕШНО! Теперь команда 'sto' доступна отовсюду в вашей системе!")
        print("=" * 70)
        print("Примеры использования из любой папки:")
        print("  sto                           # Запуск интерактивного режима")
        print("  sto document.docx             # Быстрое оформление одного файла")
        print("  sto document.docx --type kp   # Оформление с проверкой курсового проекта")
        print("  sto . --type bachelor         # Пакетное оформление всей текущей папки")
        print("=" * 70)
    else:
        print("\n[!] Не удалось автоматически найти системную директорию в PATH.")


if __name__ == "__main__":
    install()
