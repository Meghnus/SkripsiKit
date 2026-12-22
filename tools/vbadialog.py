"""Watchdog that closes and reports modal dialogs of hidden automation Word.

A VBA compile error or MsgBox in a hidden Word blocks the COM call forever and shows a
dialog on the user's desktop. This closes the dialog, records its text and terminates the
automation Word so the caller can fail with a readable message.
"""
import subprocess
import threading

# "Microsoft Visual Basic" is the run-time error box (Continue / End / Debug) of a macro without an
# error handler called through Application.Run: without it such an error hung the worker until its
# timeout, with the box on the owner's screen (hang-and-bench-report.md).
TITLES = ("Microsoft Visual Basic for Applications", "Microsoft Visual Basic", "Microsoft Word", "Word",
          "SkripsiKit")
DIALOG_CLASS = "#32770"
# Modal windows that a hidden automation Word never shows on its own, whatever their title: a VBA
# UserForm shown with .Show (ThunderDFrame), Word's built-in dialogs (bosa_sdm_msword) and Office's
# newer dialogs (NUIDialog). Each blocks the COM call that opened it (hang2-report.md).
MODAL_CLASSES = ("ThunderDFrame", "bosa_sdm_msword", "NUIDialog")


def close_message(cls: str) -> tuple[int, int]:
    """(message, wParam) that closes a window of this class: WM_SYSCOMMAND SC_CLOSE (the close box, Alt+F4)
    for a VBA UserForm, WM_CLOSE for the others. WM_CLOSE posted straight to UserForms twice makes Word
    crash when it exits (VBE7.DLL+0x2c8c2d, 2026-12-22), also with an empty form without any code of ours."""
    return (0x0112, 0xF060) if cls == "ThunderDFrame" else (0x0010, 0)


def is_vba_dialog(title: str, cls: str) -> bool:
    """Pure matcher: the VBA host window by title, a modal window class, other modals by title plus
    dialog class."""
    if title == "Microsoft Visual Basic for Applications":
        return True
    if cls in MODAL_CLASSES:
        return True
    return title in TITLES and cls == DIALOG_CLASS


def _is_automation(pid: int) -> bool:
    ps = f"(Get-CimInstance Win32_Process -Filter \"ProcessId={int(pid)}\").CommandLine"
    out = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                         capture_output=True, text=True, timeout=30).stdout
    return "/Automation" in out


def _safe_is_automation(pid: int) -> bool:
    try:
        return _is_automation(pid)
    except Exception:
        return False  # unknown -> treat as the owner's Word: never touch it


class DialogWatchdog:
    def __init__(self, pids, interval: float = 0.5, kill: bool = True):
        self.pids = set(pids)
        self.interval = interval
        self.kill = kill
        self.messages: list[str] = []
        self._auto: dict[int, bool] = {}
        self._seen: set[int] = set()
        if not self.pids:
            import warnings
            warnings.warn("DialogWatchdog started with an empty PID set; it will do nothing")
        self._stop = threading.Event()
        self._thread = None

    def _automation(self, pid: int) -> bool:
        if pid not in self._auto:
            self._auto[pid] = _safe_is_automation(pid)
        return self._auto[pid]

    def start(self):
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()
        return self

    def stop(self):
        self._stop.set()
        if self._thread:
            self._thread.join(5)

    def _loop(self):
        while not self._stop.wait(self.interval):
            try:
                self.scan()
            except Exception:
                pass

    def scan(self):
        import win32con
        import win32gui
        import win32process
        found = []

        def top(hwnd, _):
            if not win32gui.IsWindowVisible(hwnd):
                return True
            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
            if (pid in self.pids and hwnd not in self._seen
                    and is_vba_dialog(win32gui.GetWindowText(hwnd),
                                                   win32gui.GetClassName(hwnd))
                    and self._automation(pid)):
                found.append((hwnd, pid))
            return True

        win32gui.EnumWindows(top, None)
        for hwnd, pid in found:
            self._seen.add(hwnd)
            texts, buttons = [win32gui.GetWindowText(hwnd)], []

            def child(h, _):
                cls = win32gui.GetClassName(h)
                t = win32gui.GetWindowText(h)
                if cls == "Static" and t:
                    texts.append(t)
                elif cls == "Button":
                    buttons.append(h)
                return True

            try:
                win32gui.EnumChildWindows(hwnd, child, None)
            except Exception:
                pass
            self.messages.append(" | ".join(texts))
            try:
                if buttons:
                    win32gui.PostMessage(buttons[0], win32con.BM_CLICK, 0, 0)
                win32gui.PostMessage(hwnd, *close_message(win32gui.GetClassName(hwnd)), 0)
            except Exception:
                pass
            if self.kill:
                try:
                    import win32api
                    h = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, pid)
                    win32api.TerminateProcess(h, 1)
                    win32api.CloseHandle(h)
                except Exception:
                    pass

    def raise_if_any(self):
        if self.messages:
            raise RuntimeError("VBA dialog: " + " || ".join(self.messages))


# ---------------------------------------------------------------- stalled COM calls

def describe_windows(pids) -> list[str]:
    """What a stalled Word may be stuck on: every top-level window of `pids`, hidden ones too (title,
    class, owner and the texts of a dialog's children), and every visible hung top-level window of
    other processes (Word may be waiting for one of them)."""
    import ctypes
    import win32gui
    import win32process
    user32 = ctypes.windll.user32
    pids = set(pids)
    lines: list[str] = []
    skip = ("MSCTFIME UI", "IME", "OleMainThreadWndClass", "CicMarshalWndClass")

    def top(h, _):
        try:
            pid = win32process.GetWindowThreadProcessId(h)[1]
            cls = win32gui.GetClassName(h)
            hung = bool(user32.IsHungAppWindow(h))
            vis = bool(win32gui.IsWindowVisible(h))
            mine = pid in pids
            if (mine and cls in skip and not hung) or (not mine and (not hung or not vis or cls in skip)):
                return True
            line = (f"{'word' if mine else 'other'} pid={pid} hwnd={h:#x} cls={cls!r} "
                    f"title={win32gui.GetWindowText(h)!r} visible={vis} hung={hung} "
                    f"owner={win32gui.GetWindow(h, 4):#x}")
            if mine and (vis or cls in ("#32770", "ThunderDFrame", "bosa_sdm_msword", "NUIDialog")):
                texts: list[str] = []

                def child(c, _):
                    t = win32gui.GetWindowText(c)
                    if t:
                        texts.append(f"{win32gui.GetClassName(c)}:{t}")
                    return True
                try:
                    win32gui.EnumChildWindows(h, child, None)
                except Exception:
                    pass
                if texts:
                    line += " children=" + repr(texts[:12])
            lines.append(line)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(top, None)
    except Exception as exc:
        lines.append(f"EnumWindows failed: {exc!r}")
    return lines


def thread_states(pid: int) -> str:
    """Thread count per (state, wait reason) of one process, e.g. "5/5:41" = 41 threads Waiting and
    Suspended (a process frozen in a debug event), "5/6:..." = waiting in user mode."""
    ps = (f"Get-CimInstance Win32_Thread -Filter \"ProcessHandle='{int(pid)}'\" | "
          "Group-Object ThreadState,ThreadWaitReason | ForEach-Object { $_.Name.Replace(', ','/') + ':' + $_.Count }")
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True,
                             timeout=60).stdout
        return " ".join(out.split())
    except Exception as exc:
        return f"unknown ({exc!r})"


def python_stacks() -> str:
    """Stacks of every thread of this Python process (which call is blocked, and on what)."""
    import sys
    import traceback
    names = {t.ident: t.name for t in threading.enumerate()}
    out = []
    for ident, frame in sys._current_frames().items():
        if ident == threading.get_ident():
            continue
        stack = traceback.format_stack(frame)[-6:]
        out.append(f"-- {names.get(ident, ident)}\n" + "".join(stack))
    return "\n".join(out)


class StallGuard:
    """Turns a COM call into the hidden session Word that never returns into a fast failure.

    `arm(pids, label)` starts a timer for one test; `disarm()` stops it. When a test runs longer than
    `seconds`, the guard records what Word shows (describe_windows, thread states) in `report`, then
    terminates those pids, but only automation Words, so the blocked call returns with an RPC error
    instead of hanging until the worker timeout."""

    def __init__(self, seconds: float, kill: bool = True):
        self.seconds = seconds
        self.kill = kill
        self.report: str | None = None
        self.label = ""
        self._timer: threading.Timer | None = None
        self._lock = threading.Lock()

    def arm(self, pids, label: str = "") -> None:
        self.disarm()
        self.report = None
        self.label = label
        if self.seconds <= 0 or not pids:
            return
        self._timer = threading.Timer(self.seconds, self._fire, args=(set(pids),))
        self._timer.daemon = True
        self._timer.start()

    def disarm(self) -> None:
        with self._lock:
            t, self._timer = self._timer, None
        if t is not None:
            t.cancel()

    def _fire(self, pids) -> None:
        parts = [f"no answer from Word {sorted(pids)} after {self.seconds:.0f} s ({self.label})"]
        for pid in sorted(pids):
            parts.append(f"threads {pid}: {thread_states(pid)}")
        parts += describe_windows(pids) or ["no window of Word and no hung window found"]
        parts.append("python threads:\n" + python_stacks())
        self.report = "\n".join(parts)
        if not self.kill:
            return
        import win32api
        import win32con
        for pid in sorted(pids):
            if not _safe_is_automation(pid):
                continue                     # never the owner's Word
            try:
                h = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, pid)
                win32api.TerminateProcess(h, 1)
                win32api.CloseHandle(h)
            except Exception:
                pass
