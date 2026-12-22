from vbadialog import DialogWatchdog, close_message, is_vba_dialog


def test_matcher():
    assert is_vba_dialog("Microsoft Visual Basic for Applications", "#32770")
    assert is_vba_dialog("Microsoft Visual Basic for Applications", "Whatever")
    assert is_vba_dialog("Microsoft Word", "#32770")
    assert is_vba_dialog("Microsoft Visual Basic", "#32770")       # run-time error box (Debug / End)
    assert not is_vba_dialog("Microsoft Visual Basic", "ThunderMain")
    assert not is_vba_dialog("Microsoft Word", "OpusApp")
    assert not is_vba_dialog("Untitled - Word", "#32770")
    assert is_vba_dialog("Word", "#32770")                          # alert title of newer builds
    assert is_vba_dialog("Setup Dokumen", "ThunderDFrame")          # a UserForm shown modally
    assert close_message("ThunderDFrame") == (0x0112, 0xF060)       # never WM_CLOSE: Word crashed at exit
    assert is_vba_dialog("Font", "bosa_sdm_msword")                 # a built-in Word dialog
    assert is_vba_dialog("Sign in", "NUIDialog")                    # an Office dialog
    assert not is_vba_dialog("Dokumen1 - Word", "OpusApp")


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


def test_stall_guard_reports_and_ends_a_word_that_never_answers(monkeypatch):
    """hang2-report.md: a COM call into a hidden Word that never returns failed only at the worker
    timeout (900 s). The guard describes the stalled process's windows and terminates it."""
    import vbadialog
    monkeypatch.setattr(vbadialog, "_is_automation", lambda pid: True)
    monkeypatch.setattr(vbadialog, "thread_states", lambda pid: "n/a")
    p = _probe()                                         # stands in for a Word blocked in a dialog
    try:
        guard = vbadialog.StallGuard(3.0)
        guard.arm({p.pid}, "tests/x.py::test_y")
        p.wait(timeout=30)                               # terminated by the guard
        assert guard.report and "no answer from Word" in guard.report and "tests/x.py::test_y" in guard.report
        assert "compile error probe" in guard.report     # the dialog text is in the failure message
    finally:
        if p.poll() is None:
            p.kill()


def test_stall_guard_disarmed_in_time_does_nothing(monkeypatch):
    import time
    import vbadialog
    monkeypatch.setattr(vbadialog, "_is_automation", lambda pid: True)
    p = _probe()
    try:
        guard = vbadialog.StallGuard(1.0)
        guard.arm({p.pid}, "t")
        guard.disarm()
        time.sleep(1.5)
        assert guard.report is None and p.poll() is None
    finally:
        p.kill()


def test_stall_guard_never_kills_a_word_that_is_not_automation(monkeypatch):
    import time
    import vbadialog
    monkeypatch.setattr(vbadialog, "_is_automation", lambda pid: False)
    monkeypatch.setattr(vbadialog, "thread_states", lambda pid: "n/a")
    p = _probe()
    try:
        guard = vbadialog.StallGuard(1.0)
        guard.arm({p.pid}, "t")
        deadline = time.time() + 15
        while guard.report is None and time.time() < deadline:
            time.sleep(0.2)
        assert guard.report and p.poll() is None     # described, never touched
    finally:
        p.kill()


def test_unknown_automation_state_is_not_automation(monkeypatch):
    import vbadialog

    def boom(pid):
        raise OSError("no powershell")
    monkeypatch.setattr(vbadialog, "_is_automation", boom)
    assert vbadialog._safe_is_automation(1) is False
