"""
Модуль цветовой индикации для терминала и CLI (СТО 7.5.04–2019 / СибГУ).
Обеспечивает нативную поддержку ANSI-последовательностей в консоли Windows
через ctypes.windll.kernel32.SetConsoleMode без внешних зависимостей.
"""
import sys
import re
import ctypes
import traceback

# ANSI Escape Sequences
CLR_RESET = "\033[0m"
CLR_RED = "\033[91m"
CLR_GREEN = "\033[92m"
CLR_YELLOW = "\033[93m"
CLR_CYAN = "\033[96m"
CLR_BOLD = "\033[1m"
CLR_DIM = "\033[2m"

_ANSI_INITIALIZED = False


def debug(msg: str):
    """Диагностика включается одним флагом для CLI и всех модулей."""
    from . import config as cfg
    if cfg.DEBUG_MODE:
        print(f'{CLR_DIM}[DEBUG] {msg}{CLR_RESET}')


def debug_exception():
    """Вызывается внутри except; без debug не вычисляет стектрейс."""
    from . import config as cfg
    if cfg.DEBUG_MODE:
        debug(traceback.format_exc())


def enable_ansi_support() -> bool:
    """
    Включает нативную поддержку ANSI escape-кодов в консоли Windows
    через ctypes.windll.kernel32.SetConsoleMode (без внешних зависимостей).
    """
    global _ANSI_INITIALIZED
    if _ANSI_INITIALIZED:
        return True

    # Переконфигурируем stdout на UTF-8 при необходимости
    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            debug_exception()
            pass

    if sys.platform != 'win32':
        _ANSI_INITIALIZED = True
        return True

    try:
        kernel32 = ctypes.windll.kernel32
        STD_OUTPUT_HANDLE = -11
        handle = kernel32.GetStdHandle(STD_OUTPUT_HANDLE)
        if handle == 0 or handle == -1:
            return False

        mode = ctypes.c_ulong()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return False

        ENABLE_VIRTUAL_TERMINAL_PROCESSING = 0x0004
        if kernel32.SetConsoleMode(handle, mode.value | ENABLE_VIRTUAL_TERMINAL_PROCESSING):
            _ANSI_INITIALIZED = True
            return True
    except Exception:
        debug_exception()
        pass
    return False


def strip_ansi(text: str) -> str:
    """Удаляет управляющие ANSI escape-коды из строки."""
    if not text:
        return ""
    return re.sub(r'\033\[[0-9;]*m', '', text)


def colorize(text: str, color_code: str) -> str:
    """Оборачивает текст в указанный цвет ANSI."""
    return f"{color_code}{text}{CLR_RESET}"


def red(text: str) -> str:
    return colorize(text, CLR_RED)


def green(text: str) -> str:
    return colorize(text, CLR_GREEN)


def yellow(text: str) -> str:
    return colorize(text, CLR_YELLOW)


def cyan(text: str) -> str:
    return colorize(text, CLR_CYAN)


def bold(text: str) -> str:
    return colorize(text, CLR_BOLD)


def colorize_report_text(report_text: str) -> str:
    """
    Применяет цветовую схему СТО к тексту отчета нормоконтроля:
    - Красный: критические ошибки [!]
    - Желтый: предупреждения и замечания [*]
    - Зеленый: автоматически исправлено [✓], статус [OK]
    - Голубой / Полужирный: заголовки разделов, статистика
    """
    lines = []
    for line in report_text.split('\n'):
        stripped = line.strip()
        if stripped.startswith('[!]') or 'Критические несоответствия' in line or line.startswith('[ОШИБКА]'):
            lines.append(red(line))
        elif stripped.startswith('[*]') or 'Есть рекомендации' in line:
            lines.append(yellow(line))
        elif stripped.startswith('[✓]') or '[OK]' in line or 'Идеально (OK)' in line:
            lines.append(green(line))
        elif line.startswith('===') or line.startswith('---') or line.startswith('ОТЧЕТ') or line.startswith('СВОДНЫЙ'):
            lines.append(cyan(bold(line)))
        elif line.startswith('Статистика') or line.startswith('Тип работы:') or line.startswith('Автоматически исправлено') or line.startswith('Критические ошибки') or line.startswith('Рекомендации'):
            lines.append(cyan(bold(line)))
        elif stripped.startswith('* ') and ':' in line:
            parts = line.split(':', 1)
            lines.append(f"{cyan(parts[0])}:{bold(parts[1])}")
        else:
            lines.append(line)
    return '\n'.join(lines)
