"""Isolated non-input Windows Desktop + Job Object runner for safe background CorelDRAW COM."""
from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from typing import Any

import win32api
import win32con
import win32event
import win32job
import win32process
import win32service

_WNDENUMPROC = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)


def _desktop_pids(desk) -> set[int]:
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    pids: set[int] = set()

    @_WNDENUMPROC
    def _cb(hwnd, _lparam):
        pid = wt.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value:
            pids.add(int(pid.value))
        return True

    user32.EnumDesktopWindows(ctypes.c_void_p(int(desk)), _cb, 0)
    return pids


def _attach_desktop_processes(desk, job, tracked: set[int]) -> set[int]:
    attached: set[int] = set()
    for pid in _desktop_pids(desk):
        if pid in tracked:
            continue
        try:
            hproc = win32api.OpenProcess(
                win32con.PROCESS_SET_QUOTA | win32con.PROCESS_TERMINATE, False, pid
            )
        except Exception:
            continue
        try:
            win32job.AssignProcessToJobObject(job, hproc)
            tracked.add(pid)
            attached.add(pid)
        except Exception:
            pass
        finally:
            hproc.Close()
    return attached


def cleanup_corel_temp(pids: set[int]) -> list[str]:
    """Delete %LOCALAPPDATA%\\Temp\\<pid>-crl-* folders unpacked by our isolated CorelDRAW jobs."""
    local_app = os.environ.get("LOCALAPPDATA")
    if not local_app or not pids:
        return []
    temp_dir = Path(local_app) / "Temp"
    if not temp_dir.is_dir():
        return []
    removed: list[str] = []
    for pid in pids:
        for folder in temp_dir.glob(f"{pid}-crl-*"):
            try:
                shutil.rmtree(folder, ignore_errors=True)
                if not folder.exists():
                    removed.append(folder.name)
            except Exception:
                pass
    return removed


def run_isolated_worker(
    worker_module: str,
    payload: dict[str, Any],
    timeout: int = 300,
) -> dict[str, Any]:
    """Run a Python COM worker module on a private non-input Windows Desktop with automatic cleanup."""
    desk_name = "GeoPlot_" + uuid.uuid4().hex
    rights = (
        win32con.DESKTOP_CREATEMENU
        | win32con.DESKTOP_CREATEWINDOW
        | win32con.DESKTOP_ENUMERATE
        | win32con.DESKTOP_READOBJECTS
        | win32con.DESKTOP_WRITEOBJECTS
    )
    desk = win32service.CreateDesktop(desk_name, 0, rights, None)
    job = win32job.CreateJobObject(None, desk_name + "_job")
    proc = None
    thread = None
    tracked_pids: set[int] = set()
    reported_corel_pids: set[int] = set()

    try:
        lim = win32job.QueryInformationJobObject(job, win32job.JobObjectExtendedLimitInformation)
        lim["BasicLimitInformation"]["LimitFlags"] |= win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        win32job.SetInformationJobObject(job, win32job.JobObjectExtendedLimitInformation, lim)

        with tempfile.TemporaryDirectory(prefix="gp-job-") as folder:
            work_dir = Path(folder)
            in_json = work_dir / "in.json"
            out_json = work_dir / "out.json"
            in_json.write_text(json.dumps(payload, ensure_ascii=False, allow_nan=False), encoding="utf-8")

            si = win32process.STARTUPINFO()
            si.lpDesktop = desk_name
            si.dwFlags |= win32con.STARTF_USESHOWWINDOW
            si.wShowWindow = win32con.SW_HIDE

            cmd = subprocess.list2cmdline(
                [sys.executable, "-X", "utf8", "-m", worker_module, str(in_json), str(out_json)]
            )
            env = os.environ.copy()
            src_root = str(Path(__file__).resolve().parent.parent)
            env["PYTHONPATH"] = src_root + (os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")

            proc, thread, worker_pid, _ = win32process.CreateProcess(
                sys.executable,
                cmd,
                None,
                None,
                False,
                win32con.CREATE_NO_WINDOW | win32con.CREATE_SUSPENDED,
                env,
                src_root,
                si,
            )
            tracked_pids.add(int(worker_pid))
            try:
                win32job.AssignProcessToJobObject(job, proc)
                win32process.ResumeThread(thread)
            except Exception:
                win32process.TerminateProcess(proc, 1)
                raise

            deadline = time.monotonic() + timeout
            finished = False
            while True:
                remaining_ms = max(0, int((deadline - time.monotonic()) * 1000))
                slice_ms = min(200, remaining_ms) if remaining_ms > 0 else 0
                rc = win32event.WaitForSingleObject(proc, slice_ms)
                _attach_desktop_processes(desk, job, tracked_pids)
                if rc == win32event.WAIT_OBJECT_0:
                    finished = True
                    break
                if time.monotonic() >= deadline:
                    break

            if not finished:
                _attach_desktop_processes(desk, job, tracked_pids)
                win32job.TerminateJobObject(job, 1)
                win32event.WaitForSingleObject(proc, 3000)
                raise TimeoutError(f"后台 CorelDRAW COM 任务超时（>{timeout}s），已安全清理隔离进程。")

            if not out_json.is_file():
                raise RuntimeError("后台隔离进程异常退出，未写出结果文件。")

            reply = json.loads(out_json.read_text(encoding="utf-8"))
            if isinstance(reply.get("corel_pid"), int):
                reported_corel_pids.add(reply["corel_pid"])
            if reply.get("error"):
                raise RuntimeError(reply["error"])
            data = reply.get("data", {})
            return data
    finally:
        if thread is not None:
            win32api.CloseHandle(thread)
        if proc is not None:
            win32api.CloseHandle(proc)
        try:
            _attach_desktop_processes(desk, job, tracked_pids)
            win32job.TerminateJobObject(job, 1)
        except Exception:
            pass
        job.Close()
        desk.CloseDesktop()
        time.sleep(0.25)
        cleanup_corel_temp(tracked_pids | reported_corel_pids)
