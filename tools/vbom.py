"""Temporarily allow programmatic access to the VBA project (dev build machine only)."""
import contextlib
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


def app_pid(app) -> int | None:
    """PID of the Word process behind a COM Application (race-free, unlike a before/after diff)."""
    try:
        import win32process
        return win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    except Exception:
        return None


def started_pids(app, before) -> set[int]:
    """Word pids this caller started: the COM app's own pid, else the snapshot diff."""
    pid = app_pid(app)
    return {pid} if pid else word_pids() - set(before)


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
