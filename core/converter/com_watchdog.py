# -*- coding: utf-8 -*-
"""
core.converter.com_watchdog — Win32 COM Process Isolation & Timeout Watchdog.

Conforms to Antigravity v5.0 Enterprise Architecture:
- Thread-isolated execution with strict timeout (default 15s).
- Automatic COM threading model initialization (CoInitialize / CoUninitialize).
- PID-scoped hung COM reaper (terminates only registered worker PIDs or DCOM /automation -Embedding
  processes spawned during the hung call, never touching user-opened interactive Office windows).
- Graceful exception translation for fallback to LibreOffice Headless.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import threading
import time
from typing import Any, Callable, Dict, Iterable, List, Optional, Set, Tuple


class ComProcessWatchdog:
    """Manages thread-isolated COM automation calls with watchdog timeout protection."""

    PROCESS_MAP: Dict[str, str] = {
        "word": "WINWORD.EXE",
        "powerpoint": "POWERPNT.EXE",
        "excel": "EXCEL.EXE",
        "outlook": "OUTLOOK.EXE",
    }
    AUTOMATION_FLAGS: Tuple[str, ...] = ("-embedding", "/automation")

    _TRACKING_LOCK = threading.Lock()
    _ACTIVE_WORKER_PIDS: Dict[int, Set[int]] = {}
    _TIMED_OUT_TIDS: Dict[int, float] = {}
    _TIMED_OUT_TTL_SEC: float = 300.0

    @classmethod
    def _prune_stale_timed_out_tids_locked(cls, now: float) -> None:
        """Evict old timed-out thread IDs under _TRACKING_LOCK to bound memory."""
        cutoff = now - cls._TIMED_OUT_TTL_SEC
        stale = [k for k, ts in cls._TIMED_OUT_TIDS.items() if ts < cutoff]
        for k in stale:
            cls._TIMED_OUT_TIDS.pop(k, None)

    @classmethod
    def register_current_pid(cls, pid: int) -> None:
        """Associate a spawned COM server PID with the current watchdog worker thread."""
        if pid <= 0:
            return
        tid = threading.get_ident()
        late_timeout = False
        with cls._TRACKING_LOCK:
            cls._prune_stale_timed_out_tids_locked(time.monotonic())
            if tid in cls._ACTIVE_WORKER_PIDS:
                cls._ACTIVE_WORKER_PIDS[tid].add(int(pid))
            elif tid in cls._TIMED_OUT_TIDS:
                late_timeout = True
        if late_timeout:
            cls._kill_pid(int(pid))

    @classmethod
    def register_pid_from_hwnd(cls, hwnd: Any) -> Optional[int]:
        """Resolve PID from a COM Application window handle (HWND) and register it for cleanup."""
        if sys.platform != "win32" or not hwnd:
            return None
        try:
            import ctypes
            pid_c = ctypes.c_ulong(0)
            ctypes.windll.user32.GetWindowThreadProcessId(int(hwnd), ctypes.byref(pid_c))
            pid = int(pid_c.value)
            if pid > 0:
                cls.register_current_pid(pid)
                return pid
        except Exception:
            pass
        return None

    @classmethod
    def _resolve_target_process_names(cls, app_type: str = "all") -> List[str]:
        app_lower = (app_type or "all").lower()
        if "word" in app_lower:
            return ["WINWORD.EXE"]
        if "powerpoint" in app_lower or "pptx" in app_lower:
            return ["POWERPNT.EXE"]
        if "excel" in app_lower or "xlsx" in app_lower or "xls" in app_lower:
            return ["EXCEL.EXE"]
        if "outlook" in app_lower or "msg" in app_lower:
            return ["OUTLOOK.EXE"]
        return ["WINWORD.EXE", "POWERPNT.EXE", "EXCEL.EXE"]

    @classmethod
    def _is_automation_cmdline(cls, cmdline: str) -> bool:
        low = (cmdline or "").lower()
        return any(flag in low for flag in cls.AUTOMATION_FLAGS)

    @classmethod
    def _query_process_cmdline_win32(cls, pid: int) -> Optional[str]:
        """Read another process's command line via ntdll NtQueryInformationProcess (zero subprocess)."""
        if sys.platform != "win32":
            return None
        try:
            import ctypes
            import ctypes.wintypes as wt

            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            ProcessCommandLineInformation = 60

            class UNICODE_STRING(ctypes.Structure):
                _fields_ = [
                    ("Length", wt.USHORT),
                    ("MaximumLength", wt.USHORT),
                    ("Buffer", ctypes.c_wchar_p),
                ]

            kernel32 = ctypes.windll.kernel32
            ntdll = ctypes.windll.ntdll
            handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
            if not handle:
                return None
            try:
                ret_len = wt.ULONG(0)
                buf_size = 4096
                buf = (ctypes.c_ubyte * buf_size)()
                status = ntdll.NtQueryInformationProcess(
                    handle,
                    ProcessCommandLineInformation,
                    ctypes.byref(buf),
                    buf_size,
                    ctypes.byref(ret_len),
                )
                if status != 0 and ret_len.value > buf_size and ret_len.value <= 65536:
                    buf_size = int(ret_len.value)
                    buf = (ctypes.c_ubyte * buf_size)()
                    status = ntdll.NtQueryInformationProcess(
                        handle,
                        ProcessCommandLineInformation,
                        ctypes.byref(buf),
                        buf_size,
                        ctypes.byref(ret_len),
                    )
                if status != 0:
                    return None
                u_str = UNICODE_STRING.from_buffer(buf)
                if not u_str.Length or not u_str.Buffer:
                    return ""
                return ctypes.wstring_at(u_str.Buffer, u_str.Length // 2)
            finally:
                kernel32.CloseHandle(handle)
        except Exception:
            return None

    @classmethod
    def _snapshot_pids_toolhelp32(
        cls, targets: Set[str]
    ) -> Optional[List[Tuple[int, str]]]:
        """Enumerate matching process PIDs and exe names in <2ms via Win32 Toolhelp32."""
        if sys.platform != "win32":
            return []
        try:
            import ctypes
            import ctypes.wintypes as wt

            TH32CS_SNAPPROCESS = 0x00000002
            INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value

            class PROCESSENTRY32W(ctypes.Structure):
                _fields_ = [
                    ("dwSize", wt.DWORD),
                    ("cntUsage", wt.DWORD),
                    ("th32ProcessID", wt.DWORD),
                    ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
                    ("th32ModuleID", wt.DWORD),
                    ("cntThreads", wt.DWORD),
                    ("th32ParentProcessID", wt.DWORD),
                    ("pcPriClassBase", ctypes.c_long),
                    ("dwFlags", wt.DWORD),
                    ("szExeFile", ctypes.c_wchar * 260),
                ]

            kernel32 = ctypes.windll.kernel32
            snap = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
            if snap == INVALID_HANDLE_VALUE or not snap:
                return None
            try:
                entry = PROCESSENTRY32W()
                entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
                found: List[Tuple[int, str]] = []
                if kernel32.Process32FirstW(snap, ctypes.byref(entry)):
                    while True:
                        exe_name = str(entry.szExeFile or "")
                        if exe_name.lower() in targets and int(entry.th32ProcessID) > 0:
                            found.append((int(entry.th32ProcessID), exe_name))
                        if not kernel32.Process32NextW(snap, ctypes.byref(entry)):
                            break
                return found
            finally:
                kernel32.CloseHandle(snap)
        except Exception:
            return None

    @classmethod
    def _list_office_processes(
        cls, process_names: Optional[List[str]] = None
    ) -> List[Tuple[int, str, str]]:
        """Query Windows processes filtered to Office executables with their command lines."""
        if sys.platform != "win32":
            return []
        targets = {p.lower() for p in (process_names or cls.PROCESS_MAP.values())}

        # Fast path: Win32 Toolhelp32 snapshot (<2ms, zero subprocess overhead)
        matched = cls._snapshot_pids_toolhelp32(targets)
        if matched is not None:
            if not matched:
                return []
            parsed: List[Tuple[int, str, str]] = []
            missing_cmdline_pids: Set[int] = set()
            for pid, name in matched:
                cmd = cls._query_process_cmdline_win32(pid)
                if cmd is None:
                    missing_cmdline_pids.add(pid)
                else:
                    parsed.append((pid, name, cmd))
            if not missing_cmdline_pids:
                return parsed
            # Fallback to CIM only for any PID whose cmdline could not be read directly
            ps_filter = " -or ".join(f"$_.ProcessId -eq {p}" for p in sorted(missing_cmdline_pids))
            ps_cmd = (
                f"Get-CimInstance Win32_Process | Where-Object {{ {ps_filter} }} | "
                "Select-Object ProcessId,Name,CommandLine | ConvertTo-Json -Compress"
            )
            try:
                res = subprocess.run(
                    ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
                    capture_output=True,
                    text=True,
                    timeout=8,
                    errors="replace",
                )
                if res.returncode == 0 and res.stdout.strip():
                    raw = json.loads(res.stdout)
                    items = raw if isinstance(raw, list) else [raw]
                    for item in items:
                        p_id = int(item.get("ProcessId") or 0)
                        if p_id > 0:
                            parsed.append((p_id, str(item.get("Name") or ""), str(item.get("CommandLine") or "")))
            except Exception:
                for pid, name in matched:
                    if pid in missing_cmdline_pids:
                        parsed.append((pid, name, ""))
            return parsed

        # Full PowerShell CIM fallback if Toolhelp32 is unavailable
        ps_cmd = (
            "Get-CimInstance Win32_Process | "
            "Where-Object { $_.Name -match '^(WINWORD|EXCEL|POWERPNT)\\.EXE$' } | "
            "Select-Object ProcessId,Name,CommandLine | ConvertTo-Json -Compress"
        )
        try:
            res = subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
                capture_output=True,
                text=True,
                timeout=8,
                errors="replace",
            )
            if res.returncode != 0 or not res.stdout.strip():
                return []
            raw = json.loads(res.stdout)
            items = raw if isinstance(raw, list) else [raw]
            parsed_fb: List[Tuple[int, str, str]] = []
            for item in items:
                name = str(item.get("Name") or "")
                if name.lower() not in targets:
                    continue
                pid = int(item.get("ProcessId") or 0)
                cmdline = str(item.get("CommandLine") or "")
                if pid > 0:
                    parsed_fb.append((pid, name, cmdline))
            return parsed_fb
        except Exception:
            return []

    @classmethod
    def _kill_pid(cls, pid: int) -> bool:
        """Terminate a single Windows process by numeric PID."""
        try:
            proc = subprocess.run(
                ["taskkill", "/F", "/PID", str(int(pid))],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=5,
                check=False,
            )
            return proc.returncode == 0
        except Exception:
            return False

    @classmethod
    def terminate_hung_com_processes(
        cls,
        app_type: str = "all",
        pids: Optional[Iterable[int]] = None,
        automation_only: bool = True,
    ) -> int:
        """
        Safely terminates hung Microsoft Office COM automation processes on Windows.
        - If explicit `pids` are supplied, terminates only those exact PIDs.
        - Otherwise when `automation_only=True` (default), terminates only COM-launched instances
          carrying `-Embedding` or `/automation`, leaving interactive user documents untouched.
        Returns the number of terminated processes/targets.
        """
        if sys.platform != "win32":
            return 0

        if pids is not None:
            killed = 0
            for pid in sorted({int(p) for p in pids if int(p) > 0}):
                if cls._kill_pid(pid):
                    killed += 1
            return killed

        targets = cls._resolve_target_process_names(app_type)
        if automation_only:
            killed = 0
            for pid, _name, cmdline in cls._list_office_processes(targets):
                if cls._is_automation_cmdline(cmdline):
                    if cls._kill_pid(pid):
                        killed += 1
            return killed

        killed = 0
        for proc in targets:
            try:
                subprocess.run(
                    ["taskkill", "/F", "/IM", proc],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=5,
                    check=False,
                )
                killed += 1
            except Exception:
                pass
        return killed

    @classmethod
    def run_with_timeout(
        cls,
        func: Callable[..., Any],
        args: Tuple[Any, ...] = (),
        kwargs: Optional[Dict[str, Any]] = None,
        timeout_sec: float = 15.0,
        app_type: str = "word",
    ) -> Any:
        """
        Executes a COM automation callable in an isolated thread with CoInitialize
        and force-kills only its tracked/spawned COM PID(s) if it hangs beyond timeout_sec.
        """
        if kwargs is None:
            kwargs = {}

        target_names = cls._resolve_target_process_names(app_type)
        pre_pids = {pid for pid, _, _ in cls._list_office_processes(target_names)}

        result_container: Dict[str, Any] = {}
        exception_container: Dict[str, Exception] = {}
        ready_gate = threading.Event()
        cancelled = threading.Event()

        def _worker() -> None:
            ready_gate.wait()
            if cancelled.is_set():
                return
            tid = threading.get_ident()

            if sys.platform == "win32":
                try:
                    import pythoncom  # type: ignore
                    pythoncom.CoInitialize()
                except Exception:
                    pass

            try:
                result_container["result"] = func(*args, **kwargs)
            except Exception as e:
                exception_container["error"] = e
            finally:
                with cls._TRACKING_LOCK:
                    cls._ACTIVE_WORKER_PIDS.pop(tid, None)
                    cls._TIMED_OUT_TIDS.pop(tid, None)
                if sys.platform == "win32":
                    try:
                        import pythoncom  # type: ignore
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass

        thread = threading.Thread(target=_worker, daemon=True)
        thread.start()
        tid = thread.ident
        if tid is not None:
            with cls._TRACKING_LOCK:
                cls._prune_stale_timed_out_tids_locked(time.monotonic())
                cls._ACTIVE_WORKER_PIDS[tid] = set()
        ready_gate.set()
        thread.join(timeout=timeout_sec)

        if thread.is_alive():
            cancelled.set()
            tracked: Set[int] = set()
            if tid is not None:
                with cls._TRACKING_LOCK:
                    tracked = set(cls._ACTIVE_WORKER_PIDS.pop(tid, set()))
                    cls._TIMED_OUT_TIDS[tid] = time.monotonic()
            post_auto = {
                pid
                for pid, _, cmdline in cls._list_office_processes(target_names)
                if pid not in pre_pids and cls._is_automation_cmdline(cmdline)
            }
            kill_targets = tracked | post_auto
            if kill_targets:
                cls.terminate_hung_com_processes(app_type, pids=kill_targets)
            raise TimeoutError(
                f"COM automation for '{app_type}' hung and timed out after {timeout_sec}s. "
                f"Orphaned COM processes terminated to prevent system unresponsiveness."
            )

        if tid is not None:
            with cls._TRACKING_LOCK:
                cls._ACTIVE_WORKER_PIDS.pop(tid, None)
                cls._TIMED_OUT_TIDS.pop(tid, None)

        if "error" in exception_container:
            raise exception_container["error"]

        return result_container.get("result")

