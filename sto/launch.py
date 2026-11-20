"""Выбор оболочки Windows с учётом консоли загрузчика PyInstaller."""
import os
from pathlib import Path
import subprocess
import sys


def _process_image(kernel, pid):
    from ctypes import byref, create_unicode_buffer, POINTER
    from ctypes.wintypes import BOOL, DWORD, HANDLE, LPWSTR

    kernel.OpenProcess.argtypes = (DWORD, BOOL, DWORD)
    kernel.OpenProcess.restype = HANDLE
    kernel.QueryFullProcessImageNameW.argtypes = (HANDLE, DWORD, LPWSTR, POINTER(DWORD))
    kernel.CloseHandle.argtypes = (HANDLE,)
    handle = kernel.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return ''
    try:
        name = create_unicode_buffer(32768)
        size = DWORD(len(name))
        return name.value if kernel.QueryFullProcessImageNameW(handle, 0, name, byref(size)) else ''
    finally:
        kernel.CloseHandle(handle)


def has_private_console():
    """True для новой консоли приложения, False для терминала или перенаправления."""
    if sys.platform != 'win32':
        return False
    from ctypes import windll
    from ctypes.wintypes import DWORD

    streams = (sys.stdin, sys.stdout, sys.stderr)
    if any(stream is not None and not stream.isatty() for stream in streams):
        return False
    attached = (DWORD * 3)()
    kernel = windll.kernel32
    count = kernel.GetConsoleProcessList(attached, len(attached))
    if count <= 1:
        return count == 1
    if count != 2:
        return False
    other_pid = next((pid for pid in attached[:count] if pid != os.getpid()), None)
    image = _process_image(kernel, other_pid) if other_pid is not None else ''
    if getattr(sys, 'frozen', False):
        # У onefile два клиента консоли: загрузчик и дочерний процесс с Python.
        return bool(image and os.path.normcase(image) == os.path.normcase(sys.executable))
    return os.path.basename(image).casefold() in ('py.exe', 'pyw.exe')


def start_desktop_gui():
    """Отпускает консоль Проводника, не меняя состояние окна Windows Terminal."""
    command = [sys.executable]
    if not getattr(sys, 'frozen', False):
        command.append(str(Path(__file__).resolve().parent.parent / 'main.py'))
    # Новый onefile должен распаковать свои библиотеки независимо от родителя,
    # который выйдет сразу после запуска графического процесса.
    environment = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT='1')
    subprocess.Popen(
        command + ['--gui'], env=environment, creationflags=subprocess.DETACHED_PROCESS,
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
