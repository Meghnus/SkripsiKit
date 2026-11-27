"""Helpers for the visible-Word video QA driver (tools/videoqa/run.py).

Safety model (owner's PC):
* every key / text / mouse send goes through `Input`, which first makes sure the foreground window
  belongs to THE Word process we started (main window or one of its dialogs/forms); otherwise it
  tries to bring Word forward and, if that fails, raises AbortRun (nothing is sent);
* only the Word PID returned by wordsession.start_word() is ever touched.
"""
from __future__ import annotations

import ctypes
import json
import subprocess
import time
from ctypes import wintypes
from pathlib import Path

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:  # noqa: BLE001
    pass

u32 = ctypes.WinDLL("user32", use_last_error=True)
k32 = ctypes.WinDLL("kernel32", use_last_error=True)
u32.GetForegroundWindow.restype = wintypes.HWND
u32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
u32.WindowFromPoint.argtypes = [wintypes.POINT]
u32.WindowFromPoint.restype = wintypes.HWND
u32.GetLastActivePopup.argtypes = [wintypes.HWND]
u32.GetLastActivePopup.restype = wintypes.HWND
u32.IsWindowVisible.argtypes = [wintypes.HWND]
u32.IsIconic.argtypes = [wintypes.HWND]
u32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
u32.BringWindowToTop.argtypes = [wintypes.HWND]
u32.SetForegroundWindow.argtypes = [wintypes.HWND]
u32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
u32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
u32.AttachThreadInput.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.BOOL]


class AbortRun(RuntimeError):
    """Foreground is not our Word: abort the whole run, send nothing."""


def pid_of(hwnd) -> int:
    p = wintypes.DWORD()
    u32.GetWindowThreadProcessId(hwnd, ctypes.byref(p))
    return p.value


def tid_of(hwnd) -> int:
    return u32.GetWindowThreadProcessId(hwnd, None)


def win_text(hwnd) -> str:
    b = ctypes.create_unicode_buffer(512)
    u32.GetWindowTextW(hwnd, b, 512)
    return b.value


def win_class(hwnd) -> str:
    b = ctypes.create_unicode_buffer(256)
    u32.GetClassNameW(hwnd, b, 256)
    return b.value


def win_rect(hwnd):
    r = wintypes.RECT()
    u32.GetWindowRect(hwnd, ctypes.byref(r))
    return r.left, r.top, r.right, r.bottom


def fg_desc() -> str:
    h = u32.GetForegroundWindow()
    if not h:
        return "none"
    return f"hwnd={h} pid={pid_of(h)} class={win_class(h)} title={win_text(h)!r}"


def word_windows(pid: int):
    """Visible top-level windows of the Word process: [(hwnd, class, title)]."""
    out = []
    EnumProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def cb(h, _):
        if u32.IsWindowVisible(h) and pid_of(h) == pid:
            out.append((h, win_class(h), win_text(h)))
        return True
    u32.EnumWindows(EnumProc(cb), 0)
    return out


def modal_windows(pid: int, main_hwnd: int):
    """Dialog-like windows of Word: MsgBox/InputBox (#32770) and VBA UserForms (ThunderDFrame)."""
    return [(h, c, t) for (h, c, t) in word_windows(pid)
            if h != main_hwnd and c in ("#32770", "ThunderDFrame", "bosa_sdm_msword")]


# ------------------------------------------------------------------ input
VK = {"ctrl": 0x11, "alt": 0x12, "shift": 0x10, "enter": 0x0D, "tab": 0x09, "esc": 0x1B, "space": 0x20,
      "up": 0x26, "down": 0x28, "left": 0x25, "right": 0x27, "home": 0x24, "end": 0x23,
      "pgup": 0x21, "pgdn": 0x22, "delete": 0x2E, "backspace": 0x08, "/": 0xBF, "[": 0xDB, "]": 0xDD,
      ",": 0xBC, ".": 0xBE, "-": 0xBD, "=": 0xBB}
for _i in range(1, 13):
    VK[f"f{_i}"] = 0x6F + _i
EXT = {0x26, 0x28, 0x25, 0x27, 0x24, 0x23, 0x21, 0x22, 0x2E}

KEYEVENTF_KEYUP, KEYEVENTF_UNICODE, KEYEVENTF_EXT = 0x2, 0x4, 0x1


class KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD), ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD), ("dwExtraInfo", ctypes.c_size_t)]


class MOUSEINPUT(ctypes.Structure):
    _fields_ = [("dx", wintypes.LONG), ("dy", wintypes.LONG), ("mouseData", wintypes.DWORD),
                ("dwFlags", wintypes.DWORD), ("time", wintypes.DWORD), ("dwExtraInfo", ctypes.c_size_t)]


class _U(ctypes.Union):
    _fields_ = [("ki", KEYBDINPUT), ("mi", MOUSEINPUT)]


class INPUT(ctypes.Structure):
    _anonymous_ = ("u",)
    _fields_ = [("type", wintypes.DWORD), ("u", _U)]


def _send(inputs):
    arr = (INPUT * len(inputs))(*inputs)
    n = u32.SendInput(len(inputs), arr, ctypes.sizeof(INPUT))
    if n != len(inputs):
        raise OSError(f"SendInput sent {n}/{len(inputs)}")


def _kbd(vk, up=False):
    flags = KEYEVENTF_KEYUP if up else 0
    if vk in EXT:
        flags |= KEYEVENTF_EXT
    scan = u32.MapVirtualKeyW(vk, 0)
    i = INPUT(type=1)
    i.ki = KEYBDINPUT(vk, scan, flags, 0, 0)
    return i


def _uni(ch, up=False):
    i = INPUT(type=1)
    i.ki = KEYBDINPUT(0, ord(ch), KEYEVENTF_UNICODE | (KEYEVENTF_KEYUP if up else 0), 0, 0)
    return i


def _mouse(flag):
    i = INPUT(type=0)
    i.mi = MOUSEINPUT(0, 0, 0, flag, 0, 0)
    return i


def vk_of(tok: str) -> int:
    t = tok.lower()
    if t in VK:
        return VK[t]
    if len(t) == 1 and t.isalnum():
        return ord(t.upper())
    raise ValueError(f"unknown key {tok!r}")


class Input:
    def __init__(self, hwnd: int, pid: int, log=print):
        self.hwnd, self.pid, self.log = hwnd, pid, log
        self.sent = 0

    def fg_ok(self) -> bool:
        h = u32.GetForegroundWindow()
        return bool(h) and pid_of(h) == self.pid

    def bring_front(self):
        target = u32.GetLastActivePopup(self.hwnd) or self.hwnd
        if u32.IsIconic(self.hwnd):
            u32.ShowWindow(self.hwnd, 9)
        fg = u32.GetForegroundWindow()
        cur = k32.GetCurrentThreadId()
        fg_tid = tid_of(fg) if fg else 0
        attached = False
        if fg_tid and fg_tid != cur:
            attached = bool(u32.AttachThreadInput(cur, fg_tid, True))
        try:
            u32.BringWindowToTop(target)
            u32.SetForegroundWindow(target)
        finally:
            if attached:
                u32.AttachThreadInput(cur, fg_tid, False)

    def guard(self):
        if self.fg_ok():
            return
        for _ in range(3):
            self.bring_front()
            time.sleep(0.4)
            if self.fg_ok():
                self.log("guard: Word re-foregrounded")
                return
        raise AbortRun("foreground is not our Word: " + fg_desc())

    def key(self, combo: str, hold=0.05):
        """combo like 'ctrl+alt+shift+1', 'alt+shift+/', 'enter', 'f9' (last token is the key)."""
        self.guard()
        vks = [vk_of(t) for t in combo.split("+")]
        mods, key = vks[:-1], vks[-1]
        _send([_kbd(v) for v in mods] + [_kbd(key)])
        time.sleep(hold)
        _send([_kbd(key, True)] + [_kbd(v, True) for v in reversed(mods)])
        self.sent += 1
        self.log(f"key {combo}")

    def text(self, s: str, delay=0.04):
        for ch in s:
            self.guard()
            if ch == "\n":
                _send([_kbd(0x0D)])
                _send([_kbd(0x0D, True)])
            else:
                _send([_uni(ch), _uni(ch, True)])
            time.sleep(delay)
        self.sent += 1
        self.log(f"text {s[:50]!r}")

    def click(self, x: int, y: int):
        self.guard()
        u32.SetCursorPos(int(x), int(y))
        time.sleep(0.3)
        h = u32.WindowFromPoint(wintypes.POINT(int(x), int(y)))
        if not h or pid_of(h) != self.pid:
            raise AbortRun(f"mouse target ({x},{y}) is not our Word: hwnd={h}")
        self.guard()
        _send([_mouse(0x2)])
        time.sleep(0.06)
        _send([_mouse(0x4)])
        self.sent += 1
        self.log(f"click {x},{y}")


# ------------------------------------------------------------------ user idle (GetLastInputInfo)
class _LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.UINT), ("dwTime", wintypes.DWORD)]


k32.GetTickCount.restype = wintypes.DWORD


def idle_ms() -> int:
    """Milliseconds since the last keyboard or mouse input of the session (ours included), modulo 2^32."""
    li = _LASTINPUTINFO(ctypes.sizeof(_LASTINPUTINFO), 0)
    if not u32.GetLastInputInfo(ctypes.byref(li)):
        raise OSError("GetLastInputInfo failed")
    return (k32.GetTickCount() - li.dwTime) & 0xFFFFFFFF


class UserActive(RuntimeError):
    """The PC did not become idle in time: no real input may be sent."""


def wait_user_idle(seconds: float, max_wait: float, poll: float = 5.0, idle=idle_ms, sleep=time.sleep,
                   clock=time.monotonic) -> float:
    """Wait until nobody has touched keyboard or mouse for `seconds`; returns the idle time in seconds.
    Raises UserActive when that did not happen within `max_wait` seconds (0 = check once)."""
    t0 = clock()
    while True:
        s = idle() / 1000.0
        if s >= seconds:
            return s
        if clock() - t0 >= max_wait:
            raise UserActive(f"PC not idle for {seconds:g} s within {max_wait:g} s (last input {s:.1f} s ago)")
        sleep(max(0.2, min(poll, seconds - s + 0.2)))


# ------------------------------------------------------------------ screenshots
def shot(path: Path):
    from PIL import ImageGrab
    path.parent.mkdir(parents=True, exist_ok=True)
    ImageGrab.grab(all_screens=True).save(path)
    return path


# ------------------------------------------------------------------ UI Automation through PowerShell
UIA_PS = r"""
param([int]$ProcId,[string]$Out)
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$root=[Windows.Automation.AutomationElement]::RootElement
$pc=New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty,$ProcId)
$tops=$root.FindAll('Children',$pc)
$res=@()
foreach($t in $tops){
  $all=$t.FindAll('Descendants',[Windows.Automation.Condition]::TrueCondition)
  foreach($e in $all){
    try{
      $c=$e.Current
      if($c.Name -eq '' -or $c.IsOffscreen){continue}
      $r=$c.BoundingRectangle
      if($r.Width -le 0 -or $r.Width -gt 3000){continue}
      $res+=[pscustomobject]@{n=$c.Name;t=$c.ControlType.ProgrammaticName;x=[int]$r.X;y=[int]$r.Y;w=[int]$r.Width;h=[int]$r.Height;id=$c.AutomationId}
    }catch{}
  }
}
$res | ConvertTo-Json -Compress | Out-File -Encoding utf8 $Out
"""


def uia_dump(pid: int, out: Path, tmp: Path):
    """Read-only accessibility dump of the Word process (names + rectangles). Sends no input."""
    tmp.mkdir(parents=True, exist_ok=True)
    ps1 = tmp / "uia_dump.ps1"
    ps1.write_text(UIA_PS, encoding="utf-8")
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps1),
                    "-ProcId", str(pid), "-Out", str(out)], capture_output=True, timeout=240)
    try:
        data = json.loads(out.read_text(encoding="utf-8-sig"))
    except Exception:  # noqa: BLE001
        return []
    return data if isinstance(data, list) else [data]


# ------------------------------------------------------------------ recorder
FFMPEG = r"C:\ProgramData\chocolatey\bin\ffmpeg.exe"


class Recorder:
    def __init__(self, path: Path, fps=15, region=None):
        """region=(left, top, width, height) on the desktop: only that part is recorded (one window)."""
        self.path, self.fps, self.region = path, fps, region
        self.proc = None
        self.t0 = None

    def start(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        if self.path.exists():
            self.path.unlink()
        cmd = [FFMPEG, "-y", "-hide_banner", "-loglevel", "error", "-f", "gdigrab", "-framerate", str(self.fps),
               "-draw_mouse", "1"]
        if self.region:
            x, y, w, h = self.region
            cmd += ["-offset_x", str(x), "-offset_y", str(y), "-video_size", f"{w - w % 2}x{h - h % 2}"]
        cmd += ["-i", "desktop", "-c:v", "libx264", "-preset", "ultrafast", "-crf", "24",
               "-pix_fmt", "yuv420p", str(self.path)]
        self.proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.DEVNULL,
                                     stderr=subprocess.PIPE)
        for _ in range(60):
            if self.path.exists() and self.path.stat().st_size > 0:
                break
            time.sleep(0.1)
        self.t0 = time.time()
        return self

    def now(self) -> float:
        return time.time() - self.t0 if self.t0 else 0.0

    def stop(self):
        if not self.proc:
            return
        try:
            self.proc.stdin.write(b"q")
            self.proc.stdin.flush()
            self.proc.wait(timeout=60)
        except Exception:  # noqa: BLE001
            self.proc.kill()
        self.proc = None
