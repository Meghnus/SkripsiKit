"""User-like smoke test: start Word the way a person does (shell launch, no COM automation, so the
STARTUP add-in, third-party typing add-ins and AutoExec behave as on the owner's PC), press real keys, screenshot.

    python tools/videoqa/realword.py OUT_DIR

Word is started as its own process (/x /w), so a Word the owner has open is never touched. Every key
goes through vq.Input (foreground must be this Word). Word is closed at the end without saving.
Exit code 0 = the title and sub-title came out as BAB I / PENDAHULUAN and 1.1 Latar Belakang.
"""
from __future__ import annotations

import os
import subprocess
import sys
import time
from pathlib import Path

import pythoncom
import win32com.client
import win32gui

sys.path.insert(0, str(Path(__file__).resolve().parent))
import vq  # noqa: E402

EXE = r"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE"
LOG = Path(os.environ["APPDATA"]) / "SkripsiKit" / "log.txt"


def app_of(main_hwnd: int):
    """The Application object of THIS Word process, through its document window (never GetObject,
    which could return the owner's Word)."""
    for h in _children(main_hwnd):
        if vq.win_class(h) == "_WwG":
            res = win32gui.SendMessageTimeout(h, 0x003D, 0, 0xFFFFFFF0, 2, 5000)[1]   # WM_GETOBJECT, native OM
            win = win32com.client.Dispatch(pythoncom.ObjectFromLresult(res, pythoncom.IID_IDispatch, 0))
            return win.Application
    raise RuntimeError("no document window")


def _children(h):
    out = []
    win32gui.EnumChildWindows(h, lambda c, _: out.append(c) or True, None)
    return out


def log_lines():
    return LOG.read_text(encoding="utf-8", errors="replace").splitlines() if LOG.exists() else []


def main(out: Path) -> int:
    out.mkdir(parents=True, exist_ok=True)
    n0 = len(log_lines())
    proc = subprocess.Popen([EXE, "/x", "/w"])
    pid, main_hwnd = proc.pid, None
    for _ in range(90):
        time.sleep(1)
        ws = [w for w in vq.word_windows(pid) if w[1] == "OpusApp"]
        if ws:
            main_hwnd = ws[0][0]
            break
    if not main_hwnd:
        print("no Word window")
        return 2
    time.sleep(6)                                  # add-ins load, deferred SkripsiKit start runs
    inp = vq.Input(main_hwnd, pid)
    try:
        inp.key("ctrl+1"); time.sleep(2.5)
        inp.text("Pendahuluan"); time.sleep(1)
        inp.key("enter"); time.sleep(0.5)
        inp.key("ctrl+2"); time.sleep(2.5)
        inp.text("Latar Belakang"); time.sleep(1)
        vq.shot(out / "realword.png")
    finally:
        app = app_of(main_hwnd)
        doc = app.ActiveDocument
        doc.ActiveWindow.View.ShowFieldCodes = False
        got = [(doc.Paragraphs(i).Range.ListFormat.ListString + " " + doc.Paragraphs(i).Range.Text).strip()
               for i in (1, 2)]
        for d in list(app.Documents):
            d.Saved = True
        app.Quit(0)
    print("paragraphs:", got)
    print("log:", *log_lines()[n0:], sep="\n  ")
    ok = got[0].replace("\x0b", " ").split() == ["BAB", "I", "PENDAHULUAN"] and got[1].endswith("Latar Belakang") \
        and got[1].startswith("1.1")
    print("OK" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(Path(sys.argv[1])))
