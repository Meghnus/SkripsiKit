"""Temporarily allow programmatic access to the VBA project (dev build machine only)."""
import contextlib
import os
import subprocess
import sys
import winreg
from pathlib import Path

BACKUP = Path(__file__).resolve().parents[1] / "build" / ".vbom-backup"


def _key(office_version):
    path = rf"Software\Microsoft\Office\{office_version}\Word\Security"
    return winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ | winreg.KEY_WRITE)


def _restore(key, old):
    if old is None:
        try:
            winreg.DeleteValue(key, "AccessVBOM")
        except FileNotFoundError:
            pass
    else:
        winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, old)


def recover(office_version: str = "16.0") -> None:
    """Restore a value left behind by a build that was killed mid-way."""
    if BACKUP.exists():
        raw = BACKUP.read_text().strip()
        key = _key(office_version)
        _restore(key, None if raw == "absent" else int(raw))
        winreg.CloseKey(key)
        BACKUP.unlink()


@contextlib.contextmanager
def vbom_enabled(office_version: str = "16.0"):
    if os.environ.get("SK_PARALLEL"):   # parallel worker: tools/run_tests.py owns the value
        yield []
        return
    recover(office_version)
    key = _key(office_version)
    try:
        old = winreg.QueryValueEx(key, "AccessVBOM")[0]
    except FileNotFoundError:
        old = None
    BACKUP.parent.mkdir(parents=True, exist_ok=True)
    BACKUP.write_text("absent" if old is None else str(old))
    winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, 1)
    pids: list[int] = []  # caller appends the Word pids it started
    try:
        yield pids
    finally:
        exited = ensure_exited(pids) if pids else True
        _restore(key, old)
        winreg.CloseKey(key)
        if exited:
            BACKUP.unlink(missing_ok=True)
        else:
            print("WARNING: Word did not exit; AccessVBOM backup kept in "
                  f"{BACKUP} and will be repaired on the next build.", file=sys.stderr)


def word_pids() -> set[int]:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True).stdout
    return {int(line.split(",")[1].strip('"')) for line in out.splitlines()
            if line.startswith('"WINWORD.EXE"')}


def _pid_by_caption(app) -> int | None:
    """Pid via a unique caption on the (possibly hidden) Word window; no snapshot diff."""
    import uuid
    import win32gui
    import win32process
    mark = "SKPID-" + uuid.uuid4().hex
    try:
        app.Caption = mark
    except Exception:
        return None
    found: list[int] = []

    def visit(hwnd, _):
        try:
            if mark in win32gui.GetWindowText(hwnd):
                found.append(win32process.GetWindowThreadProcessId(hwnd)[1])
        except Exception:
            pass
        return True
    import time
    deadline = time.monotonic() + 5
    while not found and time.monotonic() < deadline:
        try:
            win32gui.EnumWindows(visit, None)
        except Exception:
            pass
        if not found:
            time.sleep(0.1)
    try:
        app.Caption = ""
    except Exception:
        pass
    return found[0] if found else None


def app_pid(app) -> int | None:
    """PID of the Word process behind a COM Application: the window handle, else a unique caption
    marker. Race-free, unlike a before/after diff."""
    try:
        import win32process
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
        if pid:
            return pid
    except Exception:
        pass
    return _pid_by_caption(app)


def started_pids(app, before) -> set[int]:
    """Word pids this caller started: the COM app's own pid. A snapshot diff would also catch a
    sibling worker's Word, so it is used only in serial mode and refused in parallel mode."""
    pid = app_pid(app)
    if pid:
        return {pid}
    if os.environ.get("SK_PARALLEL"):
        raise RuntimeError("cannot determine the pid of the Word this process started")
    return word_pids() - set(before)


def wait_exit(pids, timeout_ms: int = 60000) -> bool:
    """Word rewrites AccessVBOM while shutting down after Quit() returns; wait for the exit first.

    Returns True when every pid has exited."""
    import win32api
    import win32con
    import win32event
    all_gone = True
    for pid in pids:
        try:
            h = win32api.OpenProcess(win32con.SYNCHRONIZE, False, pid)
        except Exception:
            continue  # already gone
        try:
            if win32event.WaitForSingleObject(h, timeout_ms) == win32con.WAIT_TIMEOUT:
                all_gone = False
        finally:
            win32api.CloseHandle(h)
    return all_gone


def _is_automation(pid: int) -> bool:
    ps = (f"(Get-CimInstance Win32_Process -Filter \"ProcessId={int(pid)}\").CommandLine")
    out = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                         capture_output=True, text=True, timeout=30).stdout
    return "/Automation" in out


def ensure_exited(pids, timeout_ms: int = 60000) -> bool:
    """wait_exit; on timeout terminate only the given pids that are automation Word, then re-wait."""
    if wait_exit(pids, timeout_ms):
        return True
    import win32api
    import win32con
    for pid in pids:
        if wait_exit([pid], 0):
            continue
        try:
            auto = _is_automation(pid)
        except Exception:
            auto = False  # unknown -> never terminate
        if auto:
            try:
                h = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, pid)
                win32api.TerminateProcess(h, 1)
                win32api.CloseHandle(h)
            except Exception:
                pass
    return wait_exit(pids, 10000)
