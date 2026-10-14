"""
Установщик глобальных команд 'sto' / 'cto' / 'сто' в систему Windows.
Позволяет вызывать утилиту из любой папки в терминале (как curl, git, python).
"""
import os
import sys

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.dirname(SCRIPTS_DIR)
MAIN_PY = os.path.join(PROJECT_DIR, "main.py")

TARGET_DIRS = [
    os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WindowsApps"),
    os.path.expanduser(r"~\bin"),
    os.path.expanduser(r"~/.local/bin"),
]


def install():
    print(f"[>] Настройка глобальных команд 'sto' / 'cto' для СТО 7.5.04–2019...")
    print(f"[>] Путь к проекту: {PROJECT_DIR}")

    # Содержимое для batch-файла (Windows-1251)
    # CMD на русскоязычной Windows читает batch-скрипты в кодировке Windows-1251
    cmd_content = f'@echo off\npython "{MAIN_PY}" %*\n'

    # Содержимое для PowerShell (sto.ps1)
    ps1_content = f'& python "{MAIN_PY}" @args\n'

    dist_exe = os.path.join(PROJECT_DIR, "dist", "sto.exe")
    installed_paths = []

    for target_dir in TARGET_DIRS:
        if os.path.exists(target_dir):
            try:
                # 1. Если скомпилирован sto.exe — копируем его и cto.exe напрямую
                if os.path.exists(dist_exe):
                    import shutil
                    shutil.copy2(dist_exe, os.path.join(target_dir, "sto.exe"))
                    shutil.copy2(dist_exe, os.path.join(target_dir, "cto.exe"))
                    print(f"[+] Установлен бинарный EXE (sto.exe / cto.exe) в: {target_dir}")

                # 2. Запись скриптов sto.cmd, cto.cmd (в cp1251)
                for alias in ["sto.cmd", "cto.cmd", "сто.cmd", "СТО.cmd"]:
                    with open(os.path.join(target_dir, alias), "w", encoding="cp1251", errors="replace") as f:
                        if os.path.exists(dist_exe):
                            f.write("@echo off\nsto.exe %*\n")
                        else:
                            f.write(cmd_content)

                # 3. Запись sto.ps1 и cto.ps1 (в utf-8)
                for alias_ps1 in ["sto.ps1", "cto.ps1"]:
                    with open(os.path.join(target_dir, alias_ps1), "w", encoding="utf-8") as f:
                        if os.path.exists(dist_exe):
                            f.write("& sto.exe @args\n")
                        else:
                            f.write(ps1_content)

                installed_paths.append(target_dir)
                print(f"[+] Все алиасы (sto, cto, сто) успешно прописаны в: {target_dir}")
            except Exception as e:
                print(f"[-] Не удалось записать в {target_dir}: {e}")

    # Создаем локальный sto.cmd в папке проекта
    local_cmd = os.path.join(PROJECT_DIR, "sto.cmd")
    with open(local_cmd, "w", encoding="cp1251", errors="replace") as f:
        f.write(cmd_content)

    if installed_paths:
        print("\n" + "=" * 70)
        print("✓ УСПЕШНО! Теперь команды 'sto', 'cto', 'сто' доступны отовсюду в вашей системе!")
        print("=" * 70)
        print("Примеры использования из любой папки:")
        print("  sto                           # Запуск интерактивного режима")
        print("  cto document.docx             # Быстрое оформление одного файла")
        print("  сто document.docx --type kp   # На русской раскладке с проверкой курсового")
        print("  cto . --type bachelor         # Пакетное оформление всей текущей папки")
        print("=" * 70)
    else:
        print("\n[!] Не удалось автоматически найти системную директорию в PATH.")


if __name__ == "__main__":
    install()
