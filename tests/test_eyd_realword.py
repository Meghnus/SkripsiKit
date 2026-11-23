"""Offline tests of tools/videoqa/eyd_realword.py (Tasks 39/40): no Word is started. Pre-flight decisions on faked
facts, vq.wait_user_idle on a faked clock, snapshot/restore round trips byte for byte on temp files and on a temp
registry key under HKCU\\Software\\SkripsiKitTest (created and deleted here), the crash backup, and the judges on
recorded (Spike 2) and synthetic inputs."""
from __future__ import annotations

import json
import sys
import uuid
import winreg
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools" / "videoqa"))
sys.path.insert(0, str(ROOT / "tools"))

import eyd_realword as rw  # noqa: E402
import vq  # noqa: E402

HKCU = winreg.HKEY_CURRENT_USER
GIB = 1024 ** 3


# ------------------------------------------------------------------ pre-flight
def test_preflight_go_when_all_facts_are_fine():
    assert rw.preflight_decision([], 75.0, 6 * GIB, "none", False) == []
    assert rw.preflight_decision([], 60.0, 2 * GIB, "restorable", False) == []


@pytest.mark.parametrize("words,idle,ram,backup,vbom,needle", [
    ([34880], 300.0, 8 * GIB, "none", False, "WINWORD.EXE is running (pid 34880)"),
    ([], 12.0, 8 * GIB, "none", False, "not idle"),
    ([], 300.0, int(1.5 * GIB), "none", False, "free RAM 1.5 GB"),
    ([], 300.0, 8 * GIB, "blocked", False, "cannot be restored"),
    ([], 300.0, 8 * GIB, "corrupt", False, "unreadable"),
    ([], 300.0, 8 * GIB, "none", True, "AccessVBOM"),
])
def test_preflight_refuses(words, idle, ram, backup, vbom, needle):
    why = rw.preflight_decision(words, idle, ram, backup, vbom)
    assert len(why) == 1 and needle in why[0]


def test_preflight_lists_every_reason():
    why = rw.preflight_decision([1, 2], 0.0, 0, "blocked", True)
    assert len(why) == 5


def test_wait_user_idle_waits_then_returns():
    seq = iter([5000, 20000, 61000])
    t = [0.0]
    slept = []
    got = vq.wait_user_idle(60, 600, idle=lambda: next(seq), sleep=lambda s: (slept.append(s), t.__setitem__(0, t[0] + s)),
                            clock=lambda: t[0])
    assert got == 61.0 and len(slept) == 2


def test_wait_user_idle_gives_up():
    t = [0.0]
    with pytest.raises(vq.UserActive):
        vq.wait_user_idle(60, 30, idle=lambda: 1000, sleep=lambda s: t.__setitem__(0, t[0] + s), clock=lambda: t[0])
    with pytest.raises(vq.UserActive):                      # max_wait 0 = check once
        vq.wait_user_idle(60, 0, idle=lambda: 1000, sleep=lambda s: None, clock=lambda: 0.0)


# ------------------------------------------------------------------ registry round trip (temp key)
@pytest.fixture
def temp_key():
    path = f"{rw.TEST_ROOT}\\t-{uuid.uuid4().hex}"
    try:
        yield path
    finally:
        rw.reg_delete_tree(path)
        try:
            with winreg.OpenKey(HKCU, rw.TEST_ROOT) as k:
                empty = winreg.QueryInfoKey(k)[0] == 0 and winreg.QueryInfoKey(k)[1] == 0
            if empty:
                winreg.DeleteKey(HKCU, rw.TEST_ROOT)
        except FileNotFoundError:
            pass
        with pytest.raises(FileNotFoundError):
            winreg.OpenKey(HKCU, path)


def _fill(path):
    with winreg.CreateKeyEx(HKCU, path, 0, winreg.KEY_ALL_ACCESS) as k:
        winreg.SetValueEx(k, "", 0, winreg.REG_SZ, "default")
        winreg.SetValueEx(k, "sz", 0, winreg.REG_SZ, "teks \u00e9")
        winreg.SetValueEx(k, "exp", 0, winreg.REG_EXPAND_SZ, "%APPDATA%\\x")
        winreg.SetValueEx(k, "dw", 0, winreg.REG_DWORD, 0xFFFFFFFF)
        winreg.SetValueEx(k, "qw", 0, winreg.REG_QWORD, 2 ** 40)
        winreg.SetValueEx(k, "bin", 0, winreg.REG_BINARY, bytes(range(256)))
        winreg.SetValueEx(k, "multi", 0, winreg.REG_MULTI_SZ, ["a", "b c"])
        rw._set_raw(k, "none", winreg.REG_NONE, b"\x01\x02")
    with winreg.CreateKeyEx(HKCU, path + "\\sub\\deeper", 0, winreg.KEY_ALL_ACCESS) as k:
        winreg.SetValueEx(k, "AutoSpell", 0, winreg.REG_DWORD, 0)


def _raw(path, name):
    with winreg.OpenKey(HKCU, path) as k:
        return rw._raw_value(k, name)


def test_registry_snapshot_restore_round_trip_byte_for_byte(temp_key):
    _fill(temp_key)
    snap = rw.reg_snapshot(temp_key)
    raw_before = {n: _raw(temp_key, n) for n in snap["values"]}
    assert snap["values"]["none"] == [winreg.REG_NONE, "0102"]
    # what a Word run does: change, add and delete values, add and delete subkeys
    with winreg.CreateKeyEx(HKCU, temp_key, 0, winreg.KEY_ALL_ACCESS) as k:
        winreg.SetValueEx(k, "dw", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(k, "sz", 0, winreg.REG_SZ, "changed")
        winreg.SetValueEx(k, "added", 0, winreg.REG_SZ, "x")
        winreg.DeleteValue(k, "bin")
        rw._set_raw(k, "none", winreg.REG_BINARY, b"")                  # same bytes, other type
    winreg.CreateKeyEx(HKCU, temp_key + "\\new", 0, winreg.KEY_ALL_ACCESS).Close()
    rw.reg_delete_tree(temp_key + "\\sub")
    assert rw.reg_snapshot(temp_key) != snap
    changed = rw.reg_restore(temp_key, snap)
    assert changed
    assert rw.reg_snapshot(temp_key) == snap
    assert {n: _raw(temp_key, n) for n in snap["values"]} == raw_before
    assert rw.reg_restore(temp_key, snap) == []                                  # idempotent


def test_registry_restore_removes_a_key_that_did_not_exist(temp_key):
    snap = rw.reg_snapshot(temp_key)
    assert snap == {"exists": False}
    _fill(temp_key)
    rw.reg_restore(temp_key, snap)
    with pytest.raises(FileNotFoundError):
        winreg.OpenKey(HKCU, temp_key)


# ------------------------------------------------------------------ files and crash backup
def test_file_round_trip_byte_for_byte(tmp_path):
    a, b, c = tmp_path / "settings.json", tmp_path / "x.lex", tmp_path / "absent.tsv"
    a.write_bytes(b"\xef\xbb\xbf{\"eyd\": {}}\r\n")
    b.write_bytes("\ufeffdimana\r\nDimana\r\n".encode("utf-16-le"))
    snap = rw.file_snapshot([a, b, c])
    want = {p: rw.sha(p) for p in (a, b, c)}
    a.write_bytes(b"{}")
    b.unlink()
    c.write_text("made during the run")
    rw.file_restore(snap)
    assert {p: rw.sha(p) for p in (a, b, c)} == want
    assert not c.exists()
    assert rw.file_restore(snap) == []


def test_crash_backup_states_and_restore(tmp_path, temp_key):
    path = tmp_path / "backup.json"
    assert rw.crash_backup_state(path, word_alive=False) == "none"
    f = tmp_path / "settings.json"
    f.write_bytes(b"original")
    with winreg.CreateKeyEx(HKCU, temp_key, 0, winreg.KEY_ALL_ACCESS) as k:
        winreg.SetValueEx(k, "AutoSpell", 0, winreg.REG_DWORD, 0)
    rw.write_crash_backup(path, {temp_key: rw.reg_snapshot(temp_key)}, rw.file_snapshot([f]))
    assert rw.crash_backup_state(path, word_alive=False) == "restorable"
    assert rw.crash_backup_state(path, word_alive=True) == "blocked"
    # the run crashed after changing both
    f.write_bytes(b"changed")
    with winreg.CreateKeyEx(HKCU, temp_key, 0, winreg.KEY_ALL_ACCESS) as k:
        winreg.SetValueEx(k, "AutoSpell", 0, winreg.REG_DWORD, 1)
    with pytest.raises(RuntimeError):
        rw.restore_crash_backup(path, lambda: True)       # never while a Word is alive
    assert path.exists() and f.read_bytes() == b"changed"
    rw.restore_crash_backup(path, lambda: False)
    assert f.read_bytes() == b"original" and not path.exists()
    assert _raw(temp_key, "AutoSpell") == (winreg.REG_DWORD, b"\x00\x00\x00\x00")
    path.write_text("{not json")
    assert rw.crash_backup_state(path, word_alive=False) == "corrupt"


# ------------------------------------------------------------------ judges
def test_bubble_geometry_below_caret():
    caret = (495, 445, 497, 505)                            # 60 px line (150 %, Spike 1)
    assert rw.judge_bubble_geometry((495, 505, 1015, 745), caret)["status"] == "pass"     # gap 0
    assert rw.judge_bubble_geometry((495, 565, 1015, 805), caret)["status"] == "pass"     # one line below
    r = rw.judge_bubble_geometry((495, 600, 1015, 840), caret)
    assert r["status"] == "fail" and r["gap_px"] == 95
    assert rw.judge_bubble_geometry((495, 300, 1015, 540), caret)["status"] == "fail"     # above the caret
    assert rw.judge_bubble_geometry(None, caret)["status"] == "fail"
    assert rw.judge_bubble_geometry((0, 0, 1, 1), None)["status"] == "unmeasured"


def test_apply_button_point_follows_arrange():
    # client 520 x 174 px at 144 DPI (2 px per pt): x = 52 pt, y = bottom - 43.5 pt
    assert rw.apply_button_point((100, 200, 620, 374), 144, links_visible=True) == (204, 287)
    assert rw.apply_button_point((100, 200, 620, 374), 144, links_visible=False) == (204, 317)


OURS = ["risiko (SkripsiKit)", "Abaikan", "Lihat di KBBI", "Mengapa? (EYD)"]
TAIL = ["Cut", "Copy", "Paste Options:", "Font...", "Paragraph..."]


def test_menu_text_ours_first():
    r = rw.judge_menu(OURS + TAIL, OURS, "text")
    assert r["status"] == "pass" and r["directly_before_cut"]
    assert rw.judge_menu(["Cut"] + OURS + TAIL[1:], OURS, "text")["status"] == "fail"
    assert rw.judge_menu(TAIL, OURS, "text")["status"] == "fail"


def test_menu_spell_word_items_first_then_ours():
    # recorded order (Spike 2, run 4, a word with a suggestion), with our items in place of the probe's
    spell = ["kalimat", "Ignore All", "Add to Dictionary", "Add to AutoCorrect"]
    r = rw.judge_menu(spell + OURS + TAIL, OURS, "spell")
    assert r["status"] == "pass" and r["menu"] == "spell" and r["ours_at"] == 4
    r = rw.judge_menu(["(No Spelling Suggestions)", "Ignore All", "Add to Dictionary"] + OURS + TAIL, OURS, "auto")
    assert r["status"] == "pass" and r["menu"] == "spell"


def test_menu_spell_wrong_menu_and_order_errors():
    r = rw.judge_menu(OURS + TAIL, OURS, "spell")
    assert r["status"] == "fail" and "wrong menu" in r["why"]
    r = rw.judge_menu(OURS + ["Ignore All", "Add to Dictionary"] + TAIL, OURS, "spell")
    assert r["status"] == "fail"
    r = rw.judge_menu(["Ignore All", "Add to Dictionary", "Cut"] + OURS, OURS, "spell")
    assert r["status"] == "fail"
    r = rw.judge_menu(["Ignore All", "Add to Dictionary", "Mengapa? (EYD)"] + TAIL, OURS, "spell")
    assert r["status"] == "fail"                            # incomplete / out of order
    assert rw.judge_menu(TAIL, [], "auto")["status"] == "fail"
    assert rw.judge_menu(TAIL, OURS, "probe")["status"] == "info"


def test_spelling_expectations_case_sensitive():
    assert rw.judge_spelling(["dimana", "Dimana"], present=["dimana", "Dimana"])["status"] == "pass"
    r = rw.judge_spelling(["dimana"], present=["dimana", "Dimana"])
    assert r["status"] == "fail" and r["missing"] == ["Dimana"]
    assert rw.judge_spelling(["Dimana"], absent=["dimana"])["status"] == "pass"
    assert rw.judge_spelling(["dimana"], absent=["dimana"])["status"] == "fail"


def test_spelling_not_called_is_unmeasured():
    """2026-11-23 run: typed text tagged en-US made the guard skip SpellingErrors; [] then failed "present" and
    passed "absent" (Abaikan) without measuring anything. None is "unmeasured" now."""
    for kw in ({"present": ["dimana"]}, {"absent": ["dimana"]}):
        assert rw.judge_spelling(None, **kw)["status"] == "unmeasured"
    assert rw.spelling_settled(None) is False
    assert rw.spelling_settled(["dimana", "Dimana"], present=["dimana"], absent=["analisa"]) is True
    assert rw.spelling_settled(["Dimana"], present=["dimana"]) is False
    assert rw.spelling_settled(["dimana"], absent=["dimana"]) is False


class _Errs:
    def __init__(self, words):
        self.words = words
        self.Count = len(words)

    def __call__(self, i):
        return type("E", (), {"Text": self.words[i - 1]})()


class _Rng:
    def __init__(self, lang, results):
        self.LanguageID, self.results, self.calls = lang, list(results), 0

    @property
    def SpellingErrors(self):
        self.calls += 1
        return _Errs(self.results.pop(0) if len(self.results) > 1 else self.results[0])


class _App:
    def __init__(self, dictionary=True):
        self.d = dictionary

    def Languages(self, lid):
        return type("L", (), {"ActiveSpellingDictionary": object() if self.d else None})()


def test_bubble_ms_judge():
    """Review I1: timed from the key that reaches the word's end b, only after the earlier bubble went."""
    b = 12
    assert rw.judge_bubble_ms(13, True, 12, "resiko", 80, b)["status"] == "pass"
    assert rw.judge_bubble_ms(13, True, 12, "resiko", 350, b)["status"] == "fail"
    r = rw.judge_bubble_ms(13, False, 12, "resiko", 5, b)
    assert r["status"] == "fail" and r["why"] == "earlier bubble still shown at b+1"
    assert rw.judge_bubble_ms(14, True, 13, "resiko", 50, b)["status"] == "fail"       # walk off by one
    assert rw.judge_bubble_ms(13, True, 12, " .", 50, b)["status"] == "fail"           # another finding
    assert rw.judge_bubble_ms(13, True, 12, "resiko", None, b)["status"] == "fail"     # never shown


def test_no_restart_judge_needs_removal_and_return():
    """Review I3: no_restart passes only when both case forms left the list (control still listed) and
    "dimana" came back."""
    c = rw.CONTROL_WORD
    assert rw.judge_no_restart([c], ["dimana", "Dimana", c], c)["status"] == "pass"
    r = rw.judge_no_restart(["dimana", "Dimana", c], ["dimana", "Dimana", c], c)    # .lex never re-read
    assert r["status"] == "fail" and r["why"] == "removal not observed (.lex not re-read)"
    assert rw.judge_no_restart([c], [c], c)["status"] == "fail"                    # not written back
    assert rw.judge_no_restart([], ["dimana", c], c)["status"] == "unmeasured"      # not proofed yet
    assert rw.judge_no_restart(None, ["dimana"], c)["status"] == "unmeasured"


def test_abaikan_judge_has_controls():
    """Review I3: Abaikan needs "dimana" listed before and "Dimana" still listed after."""
    assert rw.judge_abaikan(["dimana", "Dimana"], ["Dimana"])["status"] == "pass"
    assert rw.judge_abaikan(["dimana", "Dimana"], ["dimana", "Dimana"])["status"] == "fail"
    assert rw.judge_abaikan(["dimana", "Dimana"], [])["status"] == "unmeasured"     # empty: not proofed
    assert rw.judge_abaikan(["Dimana"], ["Dimana"])["status"] == "unmeasured"       # no starting state
    assert rw.judge_abaikan(None, ["Dimana"])["status"] == "unmeasured"


class _FakeRw:
    """counters() and run("SK_EYD_EntryFindings", 1) of a session whose re-check lands on the third poll."""

    def __init__(self, scans):
        self.scans, self.n = list(scans), 0

    def counters(self):
        self.n += 1
        return {"ticksScanned": self.scans[min(self.n, len(self.scans)) - 1]}

    def run(self, macro, *args):
        assert macro == "SK_EYD_EntryFindings" and args == (1,)
        return json.dumps([{"teks": "resiko"}, {"teks": " ."}])


def test_wait_recheck_polls_for_a_new_scan():
    """Review I2: a scan after the edit and a "resiko" finding; unmeasured on timeout."""
    r = rw.wait_recheck(_FakeRw([4, 4, 5]), 4, "resiko", 5)
    assert r["status"] == "pass" and r["ticksScanned"] == 5
    r = rw.wait_recheck(_FakeRw([4]), 4, "resiko", 0.6)
    assert r["status"] == "unmeasured" and "within" in r["why"]


def test_spelling_errors_guard_and_polling():
    """Only an id-ID range (not a mixed one: wdUndefined) with an Indonesian dictionary is asked; wait_spelling
    polls until Word's background speller lists the words."""
    assert rw.spelling_errors(_App(), _Rng(9999999, [["dimana"]])) is None
    assert rw.spelling_errors(_App(), _Rng(1033, [["dimana"]])) is None
    assert rw.spelling_errors(_App(False), _Rng(1057, [["dimana"]])) is None
    rng = _Rng(1057, [[], ["dimana", "Dimana"]])
    errs, ms = rw.wait_spelling(_App(), rng, present=["dimana", "Dimana"], timeout=5)
    assert errs == ["dimana", "Dimana"] and rng.calls == 2 and ms >= 400
    errs, _ = rw.wait_spelling(_App(), _Rng(1033, [["dimana"]]), present=["dimana"], timeout=5)
    assert errs is None


def test_typing_ticks_judge():
    c = {"ticksRun": 4, "armCalls": 5, "ticksSkippedTyping": 4, "ticksScanned": 0, "tickMaxMs": 3.2}
    r = rw.judge_typing_ticks(c)
    assert all(v["status"] == "pass" for v in r.values())
    r = rw.judge_typing_ticks({"ticksRun": 4, "armCalls": 9, "ticksSkippedTyping": 3, "ticksScanned": 1,
                               "tickMaxMs": 60})
    assert {k for k, v in r.items() if v["status"] == "fail"} == {"all_skipped", "no_scan", "tick_ms", "arm_calls"}
    r = rw.judge_typing_ticks({"ticksRun": 0, "armCalls": 0})
    assert r["ticks_ran"]["status"] == "fail" and r["all_skipped"]["status"] == "unmeasured"


def test_parse_point_and_lex_and_consent():
    assert rw.parse_point((None, 495, 505, 74, 60)) == (495, 505, 74, 60)
    assert rw.parse_point((495, 505, 74, 60)) == (495, 505, 74, 60)
    assert rw.parse_point((1, 2)) is None and rw.parse_point(None) is None
    assert rw.lex_entries("\ufeffdimana\r\nDimana\r\n".encode("utf-16-le")) == ["dimana", "Dimana"]
    assert rw.lex_entries(b"\xff\xfe") == []
    raw = b"\xef\xbb\xbf" + json.dumps({"uiLanguage": "id", "eyd": {"live": True}}).encode()
    out = rw.consent_settings(raw)
    assert out.startswith(b"\xef\xbb\xbf")
    d = json.loads(out.decode("utf-8-sig"))
    assert d["eyd"] == {"live": True, "lexConsent": "ya"} and d["uiLanguage"] == "id"
    assert json.loads(rw.consent_settings(b"{}"))["eyd"]["lexConsent"] == "ya"


def test_exit_code_mapping():
    ok = {"checks": {"L1": {"A": {"x": {"status": "pass"}, "f8": {"status": "info"}}}}}
    assert rw.exit_code(ok) == rw.EXIT_OK
    assert rw.exit_code({"refused": True}) == rw.EXIT_REFUSED
    assert rw.exit_code({**ok, "aborted": "input"}) == rw.EXIT_ABORT
    assert rw.exit_code({"checks": {"a": {"status": "fail"}, "b": {"status": "unmeasured"}}}) == rw.EXIT_FAIL
    assert rw.exit_code({**ok, "void": True}) == rw.EXIT_VOID
    assert rw.exit_code({"checks": {"b": {"status": "unmeasured"}}}) == rw.EXIT_UNMEASURED


def test_labels_match_the_language_files():
    lab = rw.lang_labels("id")
    assert lab["fix"].replace("{0}", "risiko") == "risiko (SkripsiKit)"
    assert [lab["ignore"], lab["kbbi"], lab["why"]] == ["Abaikan", "Lihat di KBBI", "Mengapa? (EYD)"]
    assert "Periksa" in lab["groups"] and "Caption & Daftar" in lab["groups"]
    assert set(rw.lang_labels("en")) == set(lab)


def test_dummy_ontime_module_is_ascii_crlf():
    data = rw.DUMMY_BAS.read_bytes()
    data.decode("ascii")
    assert b"\r\n" in data and b"\n" not in data.replace(b"\r\n", b"")
    assert b"Public Sub SKRW_Dummy()" in data
