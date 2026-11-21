"""Проверка запуска собранного Windows EXE как из Проводника."""
import os
from pathlib import Path
import subprocess
import sys
import time
from uuid import uuid4

import pywintypes
import win32api
import win32con
import win32event
import win32gui
import win32job
import win32process

from sto import __version__


def find_windows(job):
    windows = []

    def collect(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetWindowText(hwnd) == f'СТО-валидатор {__version__}':
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            try:
                process = win32api.OpenProcess(win32con.PROCESS_QUERY_INFORMATION, False, pid)
            except pywintypes.error:
                return True
            try:
                if win32job.IsProcessInJob(process, job):
                    windows.append(hwnd)
            finally:
                process.Close()
        return True

    win32gui.EnumWindows(collect, None)
    return windows


def process_counts(job):
    statistics = win32job.QueryInformationJobObject(job, win32job.JobObjectBasicAccountingInformation)
    return statistics['ActiveProcesses'], statistics['TotalProcesses']


def check_desktop_launch(path):
    executable = Path(path).resolve(strict=True)
    # Обёртка pywin32 ожидает строку в аргументе имени.
    job = win32job.CreateJobObject(None, f'sto-gui-smoke-{uuid4().hex}')
    launcher = thread = None
    assigned = False
    try:
        limits = win32job.QueryInformationJobObject(job, win32job.JobObjectExtendedLimitInformation)
        basic = limits['BasicLimitInformation']
        basic['LimitFlags'] |= win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE | win32job.JOB_OBJECT_LIMIT_ACTIVE_PROCESS
        basic['ActiveProcessLimit'] = 4  # Загрузчик и Python для каждого из двух запусков onefile.
        win32job.SetInformationJobObject(job, win32job.JobObjectExtendedLimitInformation, limits)

        startup = win32process.STARTUPINFO()
        startup.dwFlags = win32con.STARTF_USESHOWWINDOW
        startup.wShowWindow = win32con.SW_HIDE
        launcher, thread, _, _ = win32process.CreateProcess(
            str(executable), subprocess.list2cmdline([str(executable)]), None, None, False,
            win32con.CREATE_NEW_CONSOLE | win32con.CREATE_SUSPENDED,
            dict(os.environ, QT_QPA_PLATFORM='windows'), str(executable.parent), startup,
        )
        win32job.AssignProcessToJobObject(job, launcher)
        assigned = True
        win32process.ResumeThread(thread)

        deadline = time.monotonic() + 45
        while time.monotonic() < deadline:
            active, total = process_counts(job)
            if total > 4:
                raise RuntimeError('Обнаружен повторный перезапуск sto.exe')
            if win32event.WaitForSingleObject(launcher, 0) == win32event.WAIT_OBJECT_0:
                code = win32process.GetExitCodeProcess(launcher)
                if code:
                    raise RuntimeError(f'Начальный процесс sto.exe завершился с кодом {code}')
                windows = find_windows(job)
                if len(windows) > 1:
                    raise RuntimeError('Открыто несколько окон СТО-валидатора')
                if windows:
                    win32gui.PostMessage(windows[0], win32con.WM_CLOSE, 0, 0)
                    break
                if not active:
                    raise RuntimeError('Все процессы sto.exe завершились до появления окна')
            time.sleep(0.2)
        else:
            raise TimeoutError('sto.exe без аргументов не открыл окно после выхода начального процесса')

        deadline = time.monotonic() + 10
        while process_counts(job)[0]:
            if time.monotonic() >= deadline:
                raise TimeoutError('GUI не завершился после закрытия окна')
            time.sleep(0.2)
    finally:
        if launcher is not None and not assigned:
            win32process.TerminateProcess(launcher, 1)
        job.Close()
        if thread is not None:
            thread.Close()
        if launcher is not None:
            launcher.Close()


if __name__ == '__main__':
    check_desktop_launch(sys.argv[1])
    print('sto.exe без аргументов открыл одно окно и освободил исходную консоль.')
