"""Проверка запуска собранного Windows EXE как из Проводника."""
from ctypes import windll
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
from sto.launch import _process_image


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
                    windows.append((hwnd, pid))
            finally:
                process.Close()
        return True

    win32gui.EnumWindows(collect, None)
    return windows


def active_processes(job):
    statistics = win32job.QueryInformationJobObject(job, win32job.JobObjectBasicAccountingInformation)
    return statistics['ActiveProcesses']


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
        # Job учитывает и вспомогательные процессы. Лимит ограничивает
        # разрастание дерева при сбое и оставляет запас для Windows.
        basic['ActiveProcessLimit'] = 16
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
            if win32event.WaitForSingleObject(launcher, 0) == win32event.WAIT_OBJECT_0:
                code = win32process.GetExitCodeProcess(launcher)
                if code:
                    raise RuntimeError(f'Начальный процесс sto.exe завершился с кодом {code}')
                windows = find_windows(job)
                if len(windows) > 1:
                    raise RuntimeError('Открыто несколько окон СТО-валидатора')
                if windows:
                    hwnd, pid = windows[0]
                    break
                if not active_processes(job):
                    raise RuntimeError('Все процессы sto.exe завершились до появления окна')
            time.sleep(0.2)
        else:
            raise TimeoutError('sto.exe без аргументов не открыл окно после выхода начального процесса')

        gui_process = win32api.OpenProcess(win32con.SYNCHRONIZE | win32con.PROCESS_QUERY_INFORMATION, False, pid)
        try:
            win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            if win32event.WaitForSingleObject(gui_process, 10_000) != win32event.WAIT_OBJECT_0:
                raise TimeoutError('GUI не завершился после закрытия окна')
            code = win32process.GetExitCodeProcess(gui_process)
            if code:
                raise RuntimeError(f'GUI завершился с кодом {code}')
        finally:
            gui_process.Close()

        # После выхода Python загрузчик onefile ещё удаляет временные файлы.
        image = os.path.normcase(str(executable))
        deadline = time.monotonic() + 10
        while any(os.path.normcase(_process_image(windll.kernel32, pid)) == image
                  for pid in win32job.QueryInformationJobObject(job, win32job.JobObjectBasicProcessIdList)):
            if time.monotonic() >= deadline:
                raise TimeoutError('Загрузчик sto.exe не завершился после закрытия окна')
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
