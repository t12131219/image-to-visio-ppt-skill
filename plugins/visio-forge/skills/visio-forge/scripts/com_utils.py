#!/usr/bin/env python3
"""PID-bound, leak-proof Windows Office COM session helpers.

Never calls global taskkill by image name. Always tracks and cleans up only the
exact process PID spawned by each COM DispatchEx call.
"""

from __future__ import annotations

import contextlib
import ctypes
from ctypes import wintypes
import gc
import subprocess
import threading
import time
from typing import Iterator

import pythoncom
import win32com.client
import win32process


_COM_STATE = threading.local()


def _com_enter() -> None:
    depth = getattr(_COM_STATE, "depth", 0)
    if depth == 0:
        pythoncom.CoInitialize()
    _COM_STATE.depth = depth + 1


def _com_exit() -> None:
    depth = getattr(_COM_STATE, "depth", 1) - 1
    _COM_STATE.depth = max(0, depth)
    if depth == 0:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


PROCESS_TERMINATE = 0x0001
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
STILL_ACTIVE = 259


def list_office_pids(image_name: str) -> set[int]:
    """Return currently running PIDs matching an exact Windows image name."""
    proc = subprocess.run(
        ["tasklist", "/FI", f"IMAGENAME eq {image_name}", "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
        check=False,
    )
    pids: set[int] = set()
    for line in proc.stdout.splitlines():
        line = line.strip()
        if not line or line.startswith("INFO:"):
            continue
        parts = [item.strip().strip('"') for item in line.split('","')]
        if len(parts) >= 2 and parts[0].lower() == image_name.lower():
            try:
                pids.add(int(parts[1]))
            except ValueError:
                continue
    return pids


def is_pid_alive(pid: int | None) -> bool:
    if not pid or pid <= 0:
        return False
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
    if not handle:
        return False
    try:
        exit_code = wintypes.DWORD()
        if not kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
            return False
        return exit_code.value == STILL_ACTIVE
    finally:
        kernel32.CloseHandle(handle)


def terminate_pid(pid: int | None, timeout_sec: float = 3.0) -> None:
    """Wait briefly for a specific PID to exit, then terminate only that PID."""
    if not pid or pid <= 0:
        return
    deadline = time.monotonic() + timeout_sec
    while time.monotonic() < deadline:
        if not is_pid_alive(pid):
            return
        time.sleep(0.1)
    if not is_pid_alive(pid):
        return
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.OpenProcess(PROCESS_TERMINATE, False, int(pid))
    if handle:
        try:
            kernel32.TerminateProcess(handle, 1)
        finally:
            kernel32.CloseHandle(handle)
    time.sleep(0.2)


def _hwnd_pid(hwnd: int | None) -> int | None:
    if not hwnd:
        return None
    try:
        _, pid = win32process.GetWindowThreadProcessId(int(hwnd))
        return int(pid) if pid else None
    except Exception:
        return None


def _detect_new_pid(image_name: str, before_pids: set[int], hwnd: int | None = None) -> int | None:
    pid = _hwnd_pid(hwnd)
    if pid and pid not in before_pids:
        return pid
    if pid:
        return pid
    after_pids = list_office_pids(image_name)
    diff = sorted(after_pids - before_pids)
    if len(diff) == 1:
        return diff[0]
    if diff:
        return diff[-1]
    return None


def _close_all_docs(app, *, kind: str) -> None:
    try:
        if kind == "visio":
            docs = app.Documents
            for i in range(docs.Count, 0, -1):
                try:
                    doc = docs.Item(i)
                    doc.Saved = True
                    doc.Close()
                except Exception:
                    pass
        elif kind == "word":
            docs = app.Documents
            for i in range(docs.Count, 0, -1):
                try:
                    docs.Item(i).Close(SaveChanges=0)
                except Exception:
                    pass
        elif kind == "powerpoint":
            pres = app.Presentations
            for i in range(pres.Count, 0, -1):
                try:
                    pres.Item(i).Close()
                except Exception:
                    pass
    except Exception:
        pass


@contextlib.contextmanager
def visio_app_session(
    *,
    visible: bool = False,
    timeout_quit: float = 3.0,
) -> Iterator[tuple[object, int | None]]:
    """Launch an isolated PID-bound Visio COM instance and guarantee cleanup."""
    _com_enter()
    before_pids = list_office_pids("VISIO.EXE")
    app = None
    pid: int | None = None
    try:
        try:
            app = win32com.client.DispatchEx("Visio.InvisibleApp")
        except Exception:
            app = win32com.client.DispatchEx("Visio.Application")
        try:
            app.Visible = bool(visible)
        except Exception:
            pass
        for attr, val in (
            ("AlertResponse", 7),
            ("AutoRecoverInterval", 0),
            ("ScreenUpdating", 0),
        ):
            try:
                setattr(app, attr, val)
            except Exception:
                pass
        try:
            hwnd = int(app.WindowHandle32)
        except Exception:
            hwnd = None
        pid = _detect_new_pid("VISIO.EXE", before_pids, hwnd)
        yield app, pid
    finally:
        if app is not None:
            _close_all_docs(app, kind="visio")
            try:
                app.Quit()
            except Exception:
                pass
            app = None
        gc.collect()
        if pid is not None and pid not in before_pids:
            terminate_pid(pid, timeout_sec=timeout_quit)
        _com_exit()


@contextlib.contextmanager
def word_app_session(*, timeout_quit: float = 3.0) -> Iterator[tuple[object, int | None]]:
    """Launch an isolated PID-bound Word COM instance and guarantee cleanup."""
    _com_enter()
    before_pids = list_office_pids("WINWORD.EXE")
    app = None
    pid: int | None = None
    try:
        app = win32com.client.DispatchEx("Word.Application")
        for attr, val in (
            ("Visible", False),
            ("DisplayAlerts", 0),
            ("ScreenUpdating", False),
        ):
            try:
                setattr(app, attr, val)
            except Exception:
                pass
        pid = _detect_new_pid("WINWORD.EXE", before_pids, None)
        yield app, pid
    finally:
        if app is not None:
            _close_all_docs(app, kind="word")
            try:
                app.Quit(SaveChanges=0)
            except Exception:
                pass
            app = None
        gc.collect()
        if pid is not None and pid not in before_pids:
            terminate_pid(pid, timeout_sec=timeout_quit)
        _com_exit()


@contextlib.contextmanager
def powerpoint_app_session(*, timeout_quit: float = 3.0) -> Iterator[tuple[object, int | None]]:
    """Launch an isolated PID-bound PowerPoint COM instance and guarantee cleanup."""
    _com_enter()
    before_pids = list_office_pids("POWERPNT.EXE")
    app = None
    pid: int | None = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            app.DisplayAlerts = 1  # ppAlertsNone
        except Exception:
            pass
        try:
            hwnd = int(app.HWND)
        except Exception:
            hwnd = None
        pid = _detect_new_pid("POWERPNT.EXE", before_pids, hwnd)
        yield app, pid
    finally:
        if app is not None:
            _close_all_docs(app, kind="powerpoint")
            try:
                app.Quit()
            except Exception:
                pass
            app = None
        gc.collect()
        if pid is not None and pid not in before_pids:
            terminate_pid(pid, timeout_sec=timeout_quit)
        _com_exit()
