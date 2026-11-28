"""Start hidden automation Word safely and leave nothing behind (build and test harness).

* `start_word()`  DispatchEx + PID from the window handle + crash guard (tools/crashguard.py) +
  remote UnregisterApplicationRestart/UnregisterApplicationRecoveryCallback, so a crash of this
  automation Word can never be turned into a visible `WINWORD.EXE /restore` by Windows.
* `LeftoverGuard` records what exists when a build/test session starts and, when it ends (also
  from atexit, and on the next start if the process was killed: marker file build/.word-session),
  removes ONLY what the session created:
    - recovery files in %APPDATA%\\Microsoft\\Word (*.asd, ~WRA*, ~WRL*, "LiveRecovery save of",
      "AutoRecovery save of") that were absent at start and are newer than the start time;
    - HKCU Word Resiliency\\DocumentRecovery subkeys that were absent at start (written by a
      crashed automation Word, they make the next interactive Word show "Recovered" documents);
    - automation Word processes this Python started (start_word) that are still alive, and a
      `WINWORD.EXE /restore` created after the start when one of our Words crashed (WER restart).
  Nothing older than the session start and nothing that existed before it is ever touched.
"""
from __future__ import annotations

import atexit
import ctypes
import json
import os
import subprocess
import sys
import time
import winreg
from ctypes import wintypes
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from crashguard import CrashGuard  # noqa: E402
from killauto import OWN, register  # noqa: E402
from vbom import started_pids, word_pids  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
MARKER = ROOT / "build" / ".word-session"
WORD_DIR = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Word"
RECOVERY_KEY = r"Software\Microsoft\Office\16.0\Word\Resiliency\DocumentRecovery"
RECOVERY_PREFIXES = ("~wra", "~wrl", "liverecovery save of", "autorecovery save of")


HARNESS_LOG = ROOT / "build" / "word-harness.log"


def _log(msg: str) -> None:
    """stderr + build/word-harness.log (crash repairs, cleanups; read it after a flaky run)."""
    print(msg, file=sys.stderr, flush=True)
    try:
        HARNESS_LOG.parent.mkdir(parents=True, exist_ok=True)
        with HARNESS_LOG.open("a", encoding="utf-8") as f:
            f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} pid={os.getpid()} {msg}\n")
    except OSError:
        pass


# ---------------------------------------------------------------- restart registration
k32 = ctypes.WinDLL("kernel32", use_last_error=True)
k32.OpenProcess.restype = wintypes.HANDLE
k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
k32.GetModuleHandleW.restype = ctypes.c_void_p
k32.GetProcAddress.restype = ctypes.c_void_p
k32.GetProcAddress.argtypes = [ctypes.c_void_p, ctypes.c_char_p]
k32.CreateRemoteThread.restype = wintypes.HANDLE
k32.CreateRemoteThread.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_void_p,
                                   ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p]
k32.GetApplicationRestartSettings.argtypes = [wintypes.HANDLE, wintypes.LPWSTR,
                                              ctypes.POINTER(wintypes.DWORD), ctypes.POINTER(wintypes.DWORD)]
k32.CloseHandle.argtypes = [wintypes.HANDLE]
k32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]


def restart_command(pid: int) -> str | None:
    """The command line WER would restart this process with, or None when not registered."""
    h = k32.OpenProcess(0x0400 | 0x0010, False, pid)
    if not h:
        return None
    try:
        buf = ctypes.create_unicode_buffer(1024)
        n = wintypes.DWORD(1024)
        flags = wintypes.DWORD()
        hr = k32.GetApplicationRestartSettings(h, buf, ctypes.byref(n), ctypes.byref(flags))
        return buf.value if hr == 0 else None
    finally:
        k32.CloseHandle(h)


def unregister_restart(pid: int) -> bool:
    """Run kernel32!UnregisterApplicationRestart and UnregisterApplicationRecoveryCallback inside
    `pid` (both take no arguments; kernel32 has the same base in every process of this boot)."""
    k32base = k32.GetModuleHandleW("kernel32.dll")
    h = k32.OpenProcess(0x0002 | 0x0008 | 0x0010 | 0x0020 | 0x0400 | 0x00100000, False, pid)
    if not h:
        return False
    try:
        for fn in (b"UnregisterApplicationRestart", b"UnregisterApplicationRecoveryCallback"):
            addr = k32.GetProcAddress(k32base, fn)
            th = k32.CreateRemoteThread(h, None, 0, addr, None, 0, None)
            if not th:
                return False
            k32.WaitForSingleObject(th, 10000)
            k32.CloseHandle(th)
    finally:
        k32.CloseHandle(h)
    return restart_command(pid) is None


STARTED: set[int] = OWN     # automation Word pids started by this Python process (shared with killauto)
CRASHED: list[str] = []     # crash descriptions of those pids
REPAIRS: list[str] = []     # DEP faults repaired by their crash guards (shared list)
GUARD_NOTES: list[str] = []  # Words that ran unguarded, or whose guard was no longer running before Quit


def note_guard_before_quit(guard, pids, log=None) -> bool:
    """Just before Quit: is the crash guard still running (bex review I3)? Logged with its debug event
    counts; an unguarded Word or a guard that died silently goes to GUARD_NOTES (the pytest summary prints
    them). True when guarded and alive."""
    log = log or _log
    if guard is None:
        GUARD_NOTES.append(f"Word {sorted(pids)} ran without a crash guard")
        log(f"crashguard: Word {sorted(pids)} before quit: NO guard")
        return False
    alive = guard.alive()
    log(f"crashguard: pid {guard.pid} before quit: alive={alive} events={sorted(guard.events.items())}")
    if not alive:
        GUARD_NOTES.append(f"crash guard of Word {guard.pid} was not running before Quit")
    return alive


def note_crash(desc: str) -> None:
    CRASHED.append(desc)


def lower_priority(pid: int) -> bool:
    """Below-normal CPU priority for a Word this run started (run_tests.py --light): the laptop stays
    usable for other work while the suite runs. False when Windows refused it."""
    import ctypes
    k32 = ctypes.windll.kernel32
    h = k32.OpenProcess(0x0200, False, pid)          # PROCESS_SET_INFORMATION
    if not h:
        return False
    try:
        return bool(k32.SetPriorityClass(h, 0x4000))  # BELOW_NORMAL_PRIORITY_CLASS
    finally:
        k32.CloseHandle(h)


def start_word(log=_log):
    """DispatchEx a hidden Word; returns (app, pids, guard). guard is None only if attaching failed
    (then restart registration is still removed)."""
    import win32com.client
    before = word_pids()
    app = win32com.client.DispatchEx("Word.Application")
    pids = started_pids(app, before)
    for pid in pids:
        register(pid)
        if os.environ.get("SK_LOW_PRIORITY"):
            lower_priority(pid)
    guard = None
    for pid in pids:
        if not unregister_restart(pid):
            log(f"wordsession: WARNING could not unregister WER restart of Word {pid}")
        if os.environ.get("SK_NO_CRASHGUARD"):
            continue  # diagnostics only: run unguarded
        try:
            guard = CrashGuard(pid, log=log)
            guard.repairs = REPAIRS
            guard.start()
        except Exception as exc:  # noqa: BLE001 - harness must still run, just less protected
            log(f"wordsession: WARNING crash guard not attached: {exc}")
            GUARD_NOTES.append(f"Word {pid}: crash guard not attached: {exc}")
    return app, pids, guard


# ---------------------------------------------------------------- leftovers
def _recovery_files() -> dict[str, float]:
    out = {}
    try:
        for p in WORD_DIR.iterdir():
            n = p.name.lower()
            if p.is_file() and (n.endswith(".asd") or n.startswith(RECOVERY_PREFIXES)):
                out[p.name] = p.stat().st_mtime
    except OSError:
        pass
    return out


def _recovery_keys() -> list[str]:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RECOVERY_KEY) as k:
            return [winreg.EnumKey(k, i) for i in range(winreg.QueryInfoKey(k)[0])]
    except OSError:
        return []


def _key_paths(sub: str) -> list[str]:
    """Recovery file paths referenced by a DocumentRecovery subkey (UTF-16 inside REG_BINARY)."""
    import re
    paths = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RECOVERY_KEY + "\\" + sub) as k:
            for i in range(winreg.QueryInfoKey(k)[1]):
                v = winreg.EnumValue(k, i)[1]
                if isinstance(v, bytes):
                    paths += re.findall(r"[A-Za-z]:\\[^\x00\n]+?\.(?:asd|tmp|wbk)",
                                        v.decode("utf-16-le", "ignore"))
    except OSError:
        pass
    return paths


def _word_processes() -> list[dict]:
    ps = ("Get-CimInstance Win32_Process -Filter \"Name='WINWORD.EXE'\" | ForEach-Object { "
          "[pscustomobject]@{pid=$_.ProcessId; cmd=$_.CommandLine; "
          "start=([DateTimeOffset]$_.CreationDate).ToUnixTimeSeconds()} } | ConvertTo-Json -Compress")
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True,
                             text=True, timeout=60).stdout.strip()
    except Exception:  # noqa: BLE001
        return []
    if not out:
        return []
    data = json.loads(out)
    return data if isinstance(data, list) else [data]


def _user_word_running(start_pids=()) -> str:
    """True when a Word that the harness did not start (the owner's own Word) is running, or one
    that was running when the session started is still alive. Its AutoRecover saves look exactly
    like a crashed harness Word's leftovers (final review M18)."""
    procs = _word_processes()
    live = {p["pid"] for p in procs}          # a recorded pid may have been reused by another program
    for pid in start_pids:
        if pid in live and pid not in STARTED:
            return f"Word {pid} (running since the session started)"
    for p in procs:
        cmd = (p.get("cmd") or "").lower()
        if p["pid"] not in STARTED and "/automation" not in cmd and "/restore" not in cmd:
            return f"Word {p['pid']} ({cmd.strip()})"
    return ""


class LeftoverGuard:
    def __init__(self, label: str, log=_log):
        self.label = label
        self.log = log
        self.start = time.time() - 2
        self.files = _recovery_files()
        self.keys = _recovery_keys()
        self.pids = sorted(word_pids())
        self.done = False

    # marker lets the next session clean up after a killed one
    def __enter__(self):
        self.nested = _marker_owner_alive()   # e.g. the build run by tests/test_build.py
        if not self.nested:
            recover_previous(self.log)
            MARKER.parent.mkdir(parents=True, exist_ok=True)
            MARKER.write_text(json.dumps({"label": self.label, "start": self.start, "files": self.files,
                                          "keys": self.keys, "pids": self.pids, "owner": os.getpid()}))
        atexit.register(self.cleanup)
        return self

    def __exit__(self, *exc):
        self.cleanup()
        return False

    def cleanup(self) -> list[str]:
        if self.done:
            return []
        self.done = True
        actions = cleanup_since(self.start, self.files, self.keys, self.pids, self.log)
        if not getattr(self, "nested", False):
            try:
                MARKER.unlink()
            except OSError:
                pass
        return actions


def cleanup_since(start: float, files: dict, keys: list, pids: list, log=_log) -> list[str]:
    """In a parallel worker (SK_PARALLEL) only its own processes are cleaned; recovery files/keys
    may belong to a sibling worker, so the runner (its own LeftoverGuard) cleans those once."""
    actions: list[str] = []
    # 1. processes: our own leftover automation Word, or the WER restart of one that crashed
    for p in _word_processes():
        cmd = (p.get("cmd") or "").lower()
        if p["pid"] in pids or (p.get("start") or 0) < start:
            continue
        ours = p["pid"] in STARTED and "/automation" in cmd
        restart = "/restore" in cmd and bool(CRASHED)
        if ours or restart:
            try:
                subprocess.run(["taskkill", "/F", "/PID", str(p["pid"])], capture_output=True, timeout=30)
                actions.append(f"terminated Word {p['pid']} ({cmd.strip()})")
            except Exception:  # noqa: BLE001
                pass
    # 2./3. recovery entries and files: left alone while the owner's own Word is running (or was
    # running when the session started), because its AutoRecover saves cannot be told apart
    if os.environ.get("SK_PARALLEL"):
        for a in actions:
            log("wordsession cleanup: " + a)
        return actions
    user = _user_word_running(pids)
    if user:
        log(f"wordsession cleanup: a user Word is running ({user}); recovery files/keys left untouched")
        for a in actions:
            log("wordsession cleanup: " + a)
        return actions
    # 2. DocumentRecovery registry entries created during the session
    for sub in _recovery_keys():
        if sub in keys:
            continue
        referenced = _key_paths(sub)
        if any(str(Path(x).parent).lower() != str(WORD_DIR).lower() for x in referenced):
            continue  # not a Word AutoRecover/LiveRecovery file: leave it
        if any(Path(x).exists() and Path(x).stat().st_mtime < start for x in referenced):
            continue  # points at an older file: not ours
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, RECOVERY_KEY + "\\" + sub)
            actions.append(f"removed DocumentRecovery\\{sub} -> {referenced}")
        except OSError:
            pass
    # 3. recovery files created during the session
    for name, mtime in _recovery_files().items():
        if name in files or mtime < start:
            continue
        p = WORD_DIR / name
        try:
            if p.stat().st_ctime < start:
                continue
            p.unlink()
            actions.append(f"deleted {p}")
        except OSError:
            pass
    for a in actions:
        log("wordsession cleanup: " + a)
    return actions


def _marker_owner_alive() -> bool:
    try:
        owner = int(json.loads(MARKER.read_text()).get("owner") or 0)
    except Exception:  # noqa: BLE001 - no or unreadable marker
        return False
    return owner != os.getpid() and _alive(owner)


def recover_previous(log=_log) -> list[str]:
    """Clean up after a build/test process that was killed before its own cleanup ran."""
    if not MARKER.exists():
        return []
    try:
        m = json.loads(MARKER.read_text())
    except Exception:  # noqa: BLE001
        MARKER.unlink(missing_ok=True)
        return []
    if _marker_owner_alive():
        return []  # that session is still running (never run two sessions at once)
    log(f"wordsession: cleaning up after an interrupted '{m.get('label')}' session")
    actions = cleanup_since(float(m["start"]), m.get("files", {}), m.get("keys", []), m.get("pids", []), log)
    MARKER.unlink(missing_ok=True)
    return actions


def _alive(pid: int) -> bool:
    h = k32.OpenProcess(0x00100000, False, pid)
    if not h:
        return False
    try:
        return k32.WaitForSingleObject(h, 0) == 0x102  # WAIT_TIMEOUT
    finally:
        k32.CloseHandle(h)
