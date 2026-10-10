"""Watchdog that closes and reports modal dialogs of hidden automation Word.

A VBA compile error or MsgBox in a hidden Word blocks the COM call forever and shows a
dialog on the user's desktop. This closes the dialog, records its text and terminates the
automation Word so the caller can fail with a readable message.
"""
import subprocess
import threading

TITLES = ("Microsoft Visual Basic for Applications", "Microsoft Word", "SkripsiKit")
DIALOG_CLASS = "#32770"


def is_vba_dialog(title: str, cls: str) -> bool:
    """Pure matcher: the VBA host window by title, other modals by title plus dialog class."""
    if title == "Microsoft Visual Basic for Applications":
        return True
    return title in TITLES and cls == DIALOG_CLASS


def _is_automation(pid: int) -> bool:
    ps = f"(Get-CimInstance Win32_Process -Filter \"ProcessId={int(pid)}\").CommandLine"
    out = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                         capture_output=True, text=True).stdout
    return "/Automation" in out


class DialogWatchdog:
    def __init__(self, pids, interval: float = 0.5, kill: bool = True):
        self.pids = set(pids)
        self.interval = interval
        self.kill = kill
        self.messages: list[str] = []
        self._stop = threading.Event()
        self._thread = None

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
            if pid in self.pids and is_vba_dialog(win32gui.GetWindowText(hwnd),
                                                   win32gui.GetClassName(hwnd)):
                found.append((hwnd, pid))
            return True

        win32gui.EnumWindows(top, None)
        for hwnd, pid in found:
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
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass
            if self.kill and _is_automation(pid):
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
