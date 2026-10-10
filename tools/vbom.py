"""Temporarily allow programmatic access to the VBA project (dev build machine only)."""
import contextlib
import subprocess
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
    try:
        yield
    finally:
        _restore(key, old)
        winreg.CloseKey(key)
        BACKUP.unlink(missing_ok=True)


def word_pids() -> set[int]:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True).stdout
    return {int(line.split(",")[1].strip('"')) for line in out.splitlines()
            if line.startswith('"WINWORD.EXE"')}


def wait_exit(pids, timeout_ms: int = 60000) -> None:
    """Word rewrites AccessVBOM while shutting down after Quit() returns; wait for the exit first."""
    import win32api
    import win32con
    import win32event
    for pid in pids:
        try:
            h = win32api.OpenProcess(win32con.SYNCHRONIZE, False, pid)
        except Exception:
            continue
        try:
            win32event.WaitForSingleObject(h, timeout_ms)
        finally:
            win32api.CloseHandle(h)
