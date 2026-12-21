"""Screenshots of the whole install, for the scroll-driven install guide on the landing page.

    python tools/videoqa/install_shots.py setup    # Explorer, SmartScreen, the Setup wizard pages
    python tools/videoqa/install_shots.py word     # Word's first start: Welcome form, SkripsiKit ribbon

Output: work/install-shots/<nn>-<name>.png (one window each, cropped to its rectangle) + rects.json.
The setup part copies dist/SkripsiKit-Setup.exe into D:\\Unduhan with a downloaded-file mark (so Windows
shows SmartScreen like it does for a student), takes the SmartScreen shots and answers "Don't run", then
runs the copy without the mark through every wizard page (it installs the same build that is installed
now). D:\\Unduhan and the Explorer window are removed at the end. The word part uses the videoqa driver
(own Word only, settings backed up and restored).
"""
from __future__ import annotations

import ctypes
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import run  # noqa: E402
from vq import uia_dump, vk_of, win_rect  # noqa: E402  (vq makes the process DPI aware)

import win32con  # noqa: E402
import win32gui  # noqa: E402
import win32process  # noqa: E402
from PIL import ImageGrab  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]
OUT = run.WORK / "install-shots"
DEMO = Path(r"D:\Unduhan")
EXE = DEMO / "SkripsiKit-Setup.exe"
RECTS: dict[str, list[int]] = {}
user32 = ctypes.windll.user32


def log(*a):
    print(*a, flush=True)


def park():
    user32.SetCursorPos(5, 1195)
    time.sleep(0.3)


def grab(name: str, rect, pad=0):
    l, t, r, b = rect
    img = ImageGrab.grab(bbox=(l - pad, t - pad, r + pad, b + pad), all_screens=True)
    n = len(list(OUT.glob("*.png"))) + 1
    p = OUT / f"{n:02d}-{name}.png"
    img.save(p)
    RECTS[p.stem] = [l, t, r, b]
    (OUT / "rects.json").write_text(json.dumps(RECTS, indent=1), encoding="utf-8")
    log("shot", p.name, rect)
    return p


def windows():
    out = []

    def cb(h, _):
        if win32gui.IsWindowVisible(h):
            out.append((h, win32gui.GetClassName(h), win32gui.GetWindowText(h)))
    win32gui.EnumWindows(cb, None)
    return out


def wait_window(pred, timeout=20.0):
    t = time.time()
    while time.time() - t < timeout:
        for w in windows():
            if pred(w):
                return w[0]
        time.sleep(0.3)
    return None


def front(h):
    try:
        win32gui.ShowWindow(h, win32con.SW_RESTORE)
        user32.keybd_event(0x12, 0, 0, 0)            # Alt tap: Windows lets this process set the foreground
        user32.keybd_event(0x12, 0, 2, 0)
        win32gui.SetForegroundWindow(h)
    except Exception as exc:  # noqa: BLE001
        log("front failed", exc)
    time.sleep(0.6)


def key(combo: str, wait=0.8):
    parts = combo.split("+")
    vks = [vk_of(p) for p in parts]
    for v in vks:
        user32.keybd_event(v, 0, 0, 0)
    for v in reversed(vks):
        user32.keybd_event(v, 0, 2, 0)
    time.sleep(wait)


def click(x, y, wait=1.0):
    user32.SetCursorPos(int(x), int(y))
    time.sleep(0.15)
    user32.mouse_event(2, 0, 0, 0, 0)
    user32.mouse_event(4, 0, 0, 0, 0)
    time.sleep(wait)


def uia_find(pid: int, name: str):
    d = uia_dump(pid, OUT / "uia.json", OUT)
    c = [x for x in d if x["n"] == name]
    return c[0] if c else None


def pid_of(h):
    return win32process.GetWindowThreadProcessId(h)[1]


# ------------------------------------------------------------------ setup part
def mark_downloaded(p: Path, on: bool):
    ads = str(p) + ":Zone.Identifier"
    if on:
        with open(ads, "w", encoding="ascii") as f:
            f.write("[ZoneTransfer]\r\nZoneId=3\r\nReferrerUrl=https://github.com/\r\nHostUrl=https://github.com/\r\n")
    else:
        try:
            os.remove(ads)
        except OSError:
            pass


def setup_part():
    if DEMO.exists():
        raise SystemExit(f"{DEMO} exists already; not touching it")
    if any(c == "OpusApp" for _, c, _ in windows()):
        raise SystemExit("Word is open; Setup would ask to close it")
    OUT.mkdir(parents=True, exist_ok=True)
    for f in OUT.glob("*.png"):
        f.unlink()
    DEMO.mkdir()
    shutil.copy2(ROOT / "dist" / "SkripsiKit-Setup.exe", EXE)
    mark_downloaded(EXE, True)
    explorer = None
    try:
        # 1. the downloaded file in Explorer
        before = {h for h, c, t in windows() if c == "CabinetWClass"}
        subprocess.Popen(["explorer", f"/select,{EXE}"])
        explorer = wait_window(lambda w: w[1] == "CabinetWClass" and w[0] not in before and "Unduhan" in w[2])
        if explorer:
            win32gui.ShowWindow(explorer, win32con.SW_RESTORE)
            win32gui.MoveWindow(explorer, 260, 160, 1200, 720, True)
            front(explorer)
            park()
            time.sleep(1.2)
            grab("explorer", win_rect(explorer))
        # 2. SmartScreen (only when Windows shows it for a downloaded, unsigned file)
        # opened from Explorer like a student does (ShellExecute from this process would show the older
        # "Open File - Security Warning" dialog instead of SmartScreen)
        front(explorer)
        key("enter", 0.5)
        ss = wait_window(lambda w: "SmartScreen" in w[2] or w[2] == "Windows protected your PC"
                         or w[2].startswith("Setup - SkripsiKit"), 25)
        title = win32gui.GetWindowText(ss) if ss else ""
        log("after launch:", title)
        if ss and not title.startswith("Setup - SkripsiKit"):
            front(ss)
            park()
            time.sleep(1.0)
            grab("smartscreen", win_rect(ss))
            pid = pid_of(ss)
            more = uia_find(pid, "More info") or uia_find(pid, "Info selengkapnya")
            if more:
                click(more["x"] + more["w"] // 2, more["y"] + more["h"] // 2, 1.5)
                park()
                time.sleep(0.8)
                grab("smartscreen-run", win_rect(ss))
            dont = uia_find(pid, "Don't run") or uia_find(pid, "Jangan jalankan")
            if dont:
                click(dont["x"] + dont["w"] // 2, dont["y"] + dont["h"] // 2, 1.5)
            else:
                win32gui.PostMessage(ss, win32con.WM_CLOSE, 0, 0)
            time.sleep(1.5)
            mark_downloaded(EXE, False)
            front(explorer)
            key("enter", 0.5)
        # 3. the wizard, page by page
        wiz = wait_window(lambda w: w[2].startswith("Setup - SkripsiKit") and w[1].startswith("T"), 30)
        if not wiz:
            raise RuntimeError("Setup window did not open")
        time.sleep(1.5)
        steps = [("wizard-welcome", None), ("wizard-license", "alt+a"), ("wizard-ready", None),
                 ("wizard-finish", None)]
        for i, (name, pre) in enumerate(steps):
            front(wiz)
            if pre:
                key(pre, 0.6)
            park()
            time.sleep(0.8)
            grab(name, win_rect(wiz))
            key("enter", 2.5 if name == "wizard-ready" else 1.2)
            if name == "wizard-ready":
                t = time.time()
                while time.time() - t < 60:
                    if not win32gui.IsWindow(wiz):
                        break
                    if "Finish" in json.dumps(uia_dump(pid_of(wiz), OUT / "uia.json", OUT)):
                        break
                    time.sleep(1)
        t = time.time()
        while win32gui.IsWindow(wiz) and time.time() - t < 20:
            time.sleep(0.5)
        log("wizard closed:", not win32gui.IsWindow(wiz))
    finally:
        if explorer and win32gui.IsWindow(explorer):
            win32gui.PostMessage(explorer, win32con.WM_CLOSE, 0, 0)
            time.sleep(1.0)
        for _ in range(10):
            try:
                shutil.rmtree(DEMO)
                break
            except OSError:
                time.sleep(1)
        log("demo folder removed:", not DEMO.exists())


# ------------------------------------------------------------------ word part
def word_part():
    from drv import Drv
    OUT.mkdir(parents=True, exist_ok=True)
    D = Drv(run.WORK, pace=0.8, tag="install")
    v = D.v
    try:
        v.preflight()
        v.reset_first_run()
        v.start(run.STARTUP / "SkripsiKit.dotm")
        win32gui.ShowWindow(v.hwnd, 3)
        time.sleep(1.0)
        v.inp.bring_front()
        D.start_watchdog()
        th = None
        if not D.wait_modal(25):
            th = v.run_macro_async("SK_Startup")
            D.wait_modal(20)
        D.pause(2.0)
        park()
        m = D.modals()
        if m:
            grab("word-welcome", win_rect(m[0][0]), pad=0)
            full = win_rect(v.hwnd)
            grab("word-welcome-full", full)
        for _ in range(5):
            if not D.modals():
                break
            m = D.modals()
            if m:                                   # "Mulai" sits at the lower right of the form
                l, t, r, b = win_rect(m[0][0])
                click(l + (r - l) * 657 // 760, t + (b - t) * 360 // 430, 1.5)
        if th is not None:
            th.join(15)
        D.pause(1.0)
        D.tab_sk()
        D.pause(1.5)
        park()
        grab("word-ribbon", win_rect(v.hwnd))
    finally:
        try:
            if v.app is not None:
                v.quit()
        finally:
            v.kill_ours()
            v.finish()


if __name__ == "__main__":
    {"setup": setup_part, "word": word_part}[sys.argv[1]]()
