from vbadialog import DialogWatchdog, is_vba_dialog


def test_matcher():
    assert is_vba_dialog("Microsoft Visual Basic for Applications", "#32770")
    assert is_vba_dialog("Microsoft Visual Basic for Applications", "Whatever")
    assert is_vba_dialog("Microsoft Word", "#32770")
    assert not is_vba_dialog("Microsoft Word", "OpusApp")
    assert not is_vba_dialog("Untitled - Word", "#32770")


def test_watchdog_closes_real_dialog():
    """Open a real modal MsgBox in a throwaway process and verify it is captured and closed."""
    import ctypes, subprocess, sys, time
    code = ("import ctypes;ctypes.windll.user32.MessageBoxW(0,'compile error probe',"
            "'Microsoft Word',0)")
    p = subprocess.Popen([sys.executable, "-c", code])
    try:
        dog = DialogWatchdog({p.pid}, kill=False)
        deadline = time.time() + 15
        while time.time() < deadline and not dog.messages:
            dog.scan()
            time.sleep(0.3)
        assert any("compile error probe" in m for m in dog.messages)
        p.wait(timeout=10)
    finally:
        if p.poll() is None:
            p.kill()
