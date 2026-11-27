"""Visible-Word session for the video QA: preflight, start, safe shutdown, post-run checks.

Everything the owner could care about is snapshotted before and compared after:
Word data dir + STARTUP listing, HKCU AccessVBOM / ShowFieldValues, %APPDATA%\\SkripsiKit
(settings.json and log.txt are backed up and restored), Normal.dotm timestamp, running Word.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import threading
import time
import winreg
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from wordsession import LeftoverGuard, start_word, word_pids  # noqa: E402
from vq import AbortRun, Input, modal_windows, shot, u32, word_windows  # noqa: E402

APPDATA = Path(os.environ["APPDATA"])
WORD_DIR = APPDATA / "Microsoft" / "Word"
STARTUP = WORD_DIR / "STARTUP"
SK_HOME = APPDATA / "SkripsiKit"
SEC_KEY = r"Software\Microsoft\Office\16.0\Word\Security"
OPT_KEY = r"Software\Microsoft\Office\16.0\Word\Options"
TEMPLATES = APPDATA / "Microsoft" / "Templates"


def listing(d: Path) -> dict:
    out = {}
    if d.exists():
        for p in sorted(d.iterdir()):
            try:
                st = p.stat()
                out[p.name] = [0 if p.is_dir() else st.st_size, 0 if p.is_dir() else int(st.st_mtime)]
            except OSError:
                pass
    return out


def reg_get(key, name):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
            return winreg.QueryValueEx(k, name)[0]
    except OSError:
        return None


def snapshot() -> dict:
    return {"word_dir": listing(WORD_DIR), "startup": listing(STARTUP),
            "templates": listing(TEMPLATES),
            "AccessVBOM": reg_get(SEC_KEY, "AccessVBOM"),
            "ShowFieldValues": reg_get(OPT_KEY, "ShowFieldValues"),
            "winword": sorted(word_pids())}


def diff(before: dict, after: dict) -> list[str]:
    out = []
    for k in ("word_dir", "startup", "templates"):
        a, b = before[k], after[k]
        for n in sorted(set(a) | set(b)):
            if a.get(n) != b.get(n):
                out.append(f"{k}: {n}: {a.get(n)} -> {b.get(n)}")
    for k in ("AccessVBOM", "ShowFieldValues", "winword"):
        if before[k] != after[k]:
            out.append(f"{k}: {before[k]} -> {after[k]}")
    return out


class VisibleWord:
    def __init__(self, work: Path, log=print):
        self.work, self.log = work, log
        self.app = None
        self.pids: set[int] = set()
        self.guard = None
        self.inp: Input | None = None
        self.leftover: LeftoverGuard | None = None
        self.before = None
        self.view_saved = None
        self.sk_backup = work / "skhome-backup"
        self.addin_error = None
        self.load_thread = None

    # -------------------------------------------------------------- preflight
    def preflight(self):
        # SK_VQ_FOREIGN_WORD: pids of Word processes the owner keeps running and allows the run next to
        # (never touched: start_word makes its own process, kill_ours kills only that)
        allowed = {int(p) for p in os.environ.get("SK_VQ_FOREIGN_WORD", "").split(",") if p.strip()}
        pids = set(word_pids()) - allowed
        if pids:
            raise SystemExit(f"STOP: WINWORD.EXE is running {sorted(pids)} (the owner's); not touching it")
        self.before = snapshot()
        (self.work / "before.json").write_text(json.dumps(self.before, indent=1), encoding="utf-8")
        self.leftover = LeftoverGuard("videoqa").__enter__()
        # back up product state (restored at the end); tutorial starts like a first run
        self.sk_backup.mkdir(parents=True, exist_ok=True)
        for n in ("settings.json", "log.txt"):
            if (SK_HOME / n).exists():
                shutil.copy2(SK_HOME / n, self.sk_backup / n)
            else:
                (self.sk_backup / n).unlink(missing_ok=True)
        self.pre_ok = True

    def reset_first_run(self):
        """Fresh settings (no settings.json) so the Welcome dialog shows like on a student's first run."""
        (SK_HOME / "settings.json").unlink(missing_ok=True)

    # -------------------------------------------------------------- start
    def start(self, addin: Path):
        self.app, pids, self.guard = start_word(self.log)
        self.pids = set(pids)
        a = self.app
        a.DisplayAlerts = 0   # wdAlertsNone: owner-side prompts must not block COM; our add-in uses MsgBox
        a.Visible = True
        a.WindowState = 1     # maximized
        a.Documents.Add()    # like the blank document a student sees on start
        time.sleep(1.5)
        self.hwnd = next(h for (h, c, t) in word_windows(next(iter(self.pids))) if c == "OpusApp")
        self.inp = Input(self.hwnd, next(iter(self.pids)), self.log)
        self.addin = addin

    def load_addin_async(self):
        """AddIns.Add of the installed STARTUP template (an /Automation Word does not load STARTUP by
        itself). AutoExec may show the Welcome form modally, which blocks this COM call, so it runs in
        a thread with its own apartment."""
        import pythoncom
        import win32com.client
        app_stream = pythoncom.CoMarshalInterThreadInterfaceInStream(pythoncom.IID_IDispatch, self.app._oleobj_)

        def work():
            pythoncom.CoInitialize()
            try:
                disp = pythoncom.CoGetInterfaceAndReleaseStream(app_stream, pythoncom.IID_IDispatch)
                app = win32com.client.Dispatch(disp)
                app.AddIns.Add(str(self.addin), True)
            except Exception as exc:  # noqa: BLE001
                self.addin_error = repr(exc)
            finally:
                pythoncom.CoUninitialize()
        self.load_thread = threading.Thread(target=work, daemon=True)
        self.load_thread.start()

    def run_macro_async(self, *macro_args):
        """Application.Run in a worker thread (a macro that shows a modal form blocks its caller)."""
        import pythoncom
        import win32com.client
        stream = pythoncom.CoMarshalInterThreadInterfaceInStream(pythoncom.IID_IDispatch, self.app._oleobj_)
        self.macro_error = None

        def work():
            pythoncom.CoInitialize()
            try:
                disp = pythoncom.CoGetInterfaceAndReleaseStream(stream, pythoncom.IID_IDispatch)
                win32com.client.Dispatch(disp).Run(*macro_args)
            except Exception as exc:  # noqa: BLE001
                self.macro_error = repr(exc)
            finally:
                pythoncom.CoUninitialize()
        t = threading.Thread(target=work, daemon=True)
        t.start()
        return t

    # -------------------------------------------------------------- shutdown
    def hide_codes_restore(self):
        pass

    def quit(self):
        """Quit Word without saving anything, never saving Normal.dotm."""
        import pythoncom
        a = self.app
        if a is None:
            return
        try:
            try:
                if self.view_saved is not None:
                    d = a.Documents.Add()
                    d.ActiveWindow.View.ShowFieldCodes = self.view_saved
                    d.Close(0)
            except Exception as exc:  # noqa: BLE001
                self.log(f"restore ShowFieldCodes failed: {exc!r}")
            for name, val in getattr(self, "opt_saved", {}).items():
                try:
                    setattr(a.Options, name, val)
                except Exception:  # noqa: BLE001
                    pass
            for d in list(a.Documents):
                try:
                    d.Saved = True
                    d.Close(0)
                except Exception:  # noqa: BLE001
                    pass
            try:
                a.NormalTemplate.Saved = True
            except Exception:  # noqa: BLE001
                pass
            a.Quit(0)
        except Exception as exc:  # noqa: BLE001
            self.log(f"quit error: {exc!r}")
        self.app = None
        deadline = time.time() + 40
        while time.time() < deadline and any(_alive(p) for p in self.pids):
            time.sleep(0.5)

    def kill_ours(self):
        killed = False
        for p in self.pids:
            if _alive(p):
                subprocess.run(["taskkill", "/F", "/PID", str(p)], capture_output=True)
                self.log(f"killed our Word {p}")
                killed = True
        if True:
            time.sleep(1.5)
            # lock files ("~$Name") that our killed Word left next to templates/documents it had open
            now = snapshot()
            for d, k in ((STARTUP, "startup"), (WORD_DIR, "word_dir"), (self.work, None)):
                if not d.exists():
                    continue
                for p in d.iterdir():
                    was = (self.before or {}).get(k, {}) if k else {}
                    if p.name.startswith("~$") and p.name not in was:
                        try:
                            p.unlink()
                            self.log(f"removed leftover lock file {p}")
                        except OSError:
                            pass

    def finish(self):
        if not getattr(self, "pre_ok", False):
            return          # preflight refused (another Word / run active): touch nothing
        if self.guard is not None:
            self.guard.stop()
        for n in ("settings.json", "log.txt"):
            if (SK_HOME / n).exists():
                shutil.copy2(SK_HOME / n, self.work / f"skrun-{n}")
        for n in ("settings.json", "log.txt"):
            src = self.sk_backup / n
            if src.exists():
                shutil.copy2(src, SK_HOME / n)
            else:
                (SK_HOME / n).unlink(missing_ok=True)
        if self.leftover:
            self.leftover.cleanup()


def _alive(pid: int) -> bool:
    from wordsession import _alive as a
    return a(pid)
