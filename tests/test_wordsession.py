import os
import time
import winreg

import pytest

import wordsession

TEST_KEY = r"Software\SkripsiKitTest\DocumentRecovery"


def _quiet(msg):
    pass


def _blob(path):
    return ("\0\0" + path + "\0Document9\0").encode("utf-16-le")


def _add_key(name, path):
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, TEST_KEY + "\\" + name) as k:
        winreg.SetValueEx(k, name, 0, winreg.REG_BINARY, _blob(path))


def test_cleanup_removes_only_what_the_session_created(tmp_path, monkeypatch):
    monkeypatch.setattr(wordsession, "WORD_DIR", tmp_path)
    monkeypatch.setattr(wordsession, "RECOVERY_KEY", TEST_KEY)
    monkeypatch.setattr(wordsession, "MARKER", tmp_path / "marker")
    old = tmp_path / "AutoRecovery save of thesis.asd"     # the owner's, from before the session
    old.write_text("old")
    os.utime(old, (time.time() - 86400 * 30,) * 2)
    _add_key("OLD1", str(old))
    try:
        with wordsession.LeftoverGuard("unit", log=_quiet):
            time.sleep(2.5)
            new = tmp_path / "LiveRecovery save of Document12.asd"
            new.write_text("new")
            wra = tmp_path / "~WRA0001.asd"
            wra.write_text("new")
            keep = tmp_path / "notes.txt"                      # not a recovery file
            keep.write_text("x")
            _add_key("NEW1", str(new))
            _add_key("NEW2", str(tmp_path / "LiveRecovery save of Document13.asd"))  # file gone
            _add_key("ELSEWHERE", r"D:\elsewhere\file.asd")    # not in the Word folder
        assert not new.exists() and not wra.exists()
        assert old.exists() and keep.exists()
        assert set(wordsession._recovery_keys()) == {"OLD1", "ELSEWHERE"}
        assert not (tmp_path / "marker").exists()
    finally:
        for sub in ("OLD1", "NEW1", "NEW2", "ELSEWHERE"):
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, TEST_KEY + "\\" + sub)
            except OSError:
                pass
        for k in (TEST_KEY, r"Software\SkripsiKitTest"):
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, k)
            except OSError:
                pass


def test_marker_from_killed_session_is_cleaned(tmp_path, monkeypatch):
    monkeypatch.setattr(wordsession, "WORD_DIR", tmp_path)
    monkeypatch.setattr(wordsession, "RECOVERY_KEY", TEST_KEY)
    monkeypatch.setattr(wordsession, "MARKER", tmp_path / "marker")
    killed = wordsession.LeftoverGuard("killed", log=_quiet)
    killed.__enter__()
    killed.done = True                       # simulate: process died before cleanup ran
    (tmp_path / "marker").write_text((tmp_path / "marker").read_text().replace(
        f'"owner": {os.getpid()}', '"owner": 4'))
    time.sleep(2.5)
    left = tmp_path / "LiveRecovery save of Document5.asd"
    left.write_text("x")
    wordsession.recover_previous(log=_quiet)
    assert not left.exists()
    assert not (tmp_path / "marker").exists()


@pytest.mark.foreign_word
def test_start_word_unregisters_restart_and_guards(no_session_word):
    if os.environ.get("SK_NO_CRASHGUARD"):
        pytest.skip("crash guard disabled for diagnostics")
    import gc

    import pythoncom
    from vbom import wait_exit
    pythoncom.CoInitialize()
    app, pids, guard = wordsession.start_word()
    try:
        assert guard is not None
        for pid in pids:
            assert wordsession.restart_command(pid) is None   # no WER "/restore" relaunch
    finally:
        app.NormalTemplate.Saved = True
        app.Quit(0)
        app = None
        gc.collect()
        assert wait_exit(pids, 60000)
        guard.stop()
