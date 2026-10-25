from vbadialog import DialogWatchdog, is_vba_dialog


def test_matcher():
    assert is_vba_dialog("Microsoft Visual Basic for Applications", "#32770")
    assert is_vba_dialog("Microsoft Visual Basic for Applications", "Whatever")
    assert is_vba_dialog("Microsoft Word", "#32770")
    assert is_vba_dialog("Microsoft Visual Basic", "#32770")       # run-time error box (Debug / End)
    assert not is_vba_dialog("Microsoft Visual Basic", "ThunderMain")
    assert not is_vba_dialog("Microsoft Word", "OpusApp")
    assert not is_vba_dialog("Untitled - Word", "#32770")


def _probe():
    import subprocess, sys
    code = ("import ctypes;ctypes.windll.user32.MessageBoxW(0,'compile error probe',"
            "'Microsoft Word',0)")
    return subprocess.Popen([sys.executable, "-c", code])


def _scan_for(dog, seconds):
    import time
    deadline = time.time() + seconds
    while time.time() < deadline and not dog.messages:
        dog.scan()
        time.sleep(0.3)


def test_watchdog_closes_automation_dialog(monkeypatch):
    import vbadialog
    monkeypatch.setattr(vbadialog, "_is_automation", lambda pid: True)
    p = _probe()
    try:
        dog = DialogWatchdog({p.pid}, kill=False)
        _scan_for(dog, 15)
        assert any("compile error probe" in m for m in dog.messages)
        p.wait(timeout=10)
    finally:
        if p.poll() is None:
            p.kill()


def test_watchdog_ignores_non_automation(monkeypatch):
    import time
    import vbadialog
    monkeypatch.setattr(vbadialog, "_is_automation", lambda pid: False)
    p = _probe()
    try:
        dog = DialogWatchdog({p.pid}, kill=True)
        _scan_for(dog, 3)
        assert dog.messages == []
        time.sleep(0.3)
        assert p.poll() is None  # dialog still open, process untouched
    finally:
        p.kill()  # the test closes the probe itself


def test_unknown_automation_state_is_not_automation(monkeypatch):
    import vbadialog

    def boom(pid):
        raise OSError("no powershell")
    monkeypatch.setattr(vbadialog, "_is_automation", boom)
    assert vbadialog._safe_is_automation(1) is False
