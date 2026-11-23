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


def test_files_match_counts_an_empty_file_as_present(tmp_path):
    """Review M4: a 0-byte file (base64 "") is present; only None means absent."""
    e, gone = tmp_path / "empty.lex", tmp_path / "absent.tsv"
    e.write_bytes(b"")
    snap = rw.file_snapshot([e, gone])
    assert snap[str(e)] == "" and snap[str(gone)] is None
    assert rw.files_match(snap) is True
    e.unlink()
    assert rw.files_match(snap) is False                       # an empty file that went missing
    rw.file_restore(snap)
    assert rw.files_match(snap) is True and e.read_bytes() == b""
    gone.write_text("x")
    assert rw.files_match(snap) is False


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


CLEAN = {"exists": True, "entries": 3, "analisa": False, "Analisa": False}
VIA_REFRESH = {"refresh_armed": True, "refresh_ran": True, "refresh_ms": 6100, "listed_ms": 6100, "ms": 6100}
VIA_WORD = {"refresh_armed": True, "refresh_ran": True, "refresh_ms": 6100, "listed_ms": 520, "ms": 6100}


def test_no_restart_pass_via_refresh_or_word():
    """RW1-4: the underline appears without a restart and without harness help; the refresh is recorded, not
    required. path "refresh" when the armed refresh had run at the first listing, else "word"."""
    c = rw.CONTROL_WORD
    both = ["analisa", "Analisa", c]
    r = rw.judge_no_restart([c], both, c, facts=VIA_REFRESH, at_launch=CLEAN)
    assert r["status"] == "pass" and r["path"] == "refresh" and "refresh" in r["path_used"]
    assert r["refresh_armed"] is True and r["refresh_ran"] is True and r["listed_ms"] == 6100
    r = rw.judge_no_restart([c], both, c, facts=VIA_WORD, at_launch=CLEAN)
    assert r["status"] == "pass" and r["path"] == "word" and "without the add-in's refresh" in r["path_used"]
    # refresh never armed, or never ran within the wait: Word listed them by itself, still a pass
    for f in ({**VIA_REFRESH, "refresh_armed": False},
              {"refresh_armed": True, "refresh_ran": False, "refresh_ms": None, "listed_ms": 800, "ms": 25000}):
        r = rw.judge_no_restart([c], both, c, facts=f, at_launch=CLEAN)
        assert r["status"] == "pass" and r["path"] == "word"
    assert "lex_new_in_session" not in r
    r = rw.judge_no_restart([c], both, c, facts=VIA_WORD, at_launch={**CLEAN, "exists": False, "entries": 0})
    assert r["status"] == "pass" and r["lex_new_in_session"] is True


def test_no_restart_fail_or_unmeasured_without_a_listing():
    c = rw.CONTROL_WORD
    both = ["analisa", "Analisa", c]
    none_listed = {"refresh_armed": True, "refresh_ran": True, "refresh_ms": 6100, "listed_ms": None, "ms": 25000}
    r = rw.judge_no_restart([c], [c], c, forced=both, facts=none_listed, at_launch=CLEAN)
    assert r["status"] == "fail" and r["path"] == "forced" and "harness" in r["path_used"]
    r = rw.judge_no_restart([c], [c], c, forced=[c], facts=none_listed, at_launch=CLEAN)
    assert r["status"] == "fail" and r["missing"] == ["analisa", "Analisa"]
    r = rw.judge_no_restart([c], [], c, forced=[], facts=none_listed, at_launch=CLEAN)
    assert r["status"] == "unmeasured"                               # nothing proofed at all
    r = rw.judge_no_restart([c], both, c, facts=VIA_REFRESH, at_launch={**CLEAN, "Analisa": True})
    assert r["status"] == "unmeasured" and "held" in r["why"]          # review M1: the file disagrees


def test_consent_path():
    assert rw.consent_path(VIA_REFRESH) == "refresh"
    assert rw.consent_path(VIA_WORD) == "word"
    assert rw.consent_path(None) == "word"
    assert rw.consent_path({**VIA_REFRESH, "refresh_ms": None}) == "word"


def test_no_restart_judge_add_direction():
    """RW1-2: launch 4 starts without the add-in's entries. Pass only with the control listed before and
    after, both forms not flagged before and both listed after the consent, without harness help."""
    c = rw.CONTROL_WORD
    both = ["analisa", "Analisa", c]
    r = rw.judge_no_restart([c], both, c)
    assert r["status"] == "pass" and r["path"] == "word"
    assert rw.judge_no_restart(["obyek", c], ["obyek"] + both, c)["status"] == "pass"
    # not written / not re-read: fail
    r = rw.judge_no_restart([c], [c], c)
    assert r["status"] == "fail" and r["missing"] == ["analisa", "Analisa"]
    r = rw.judge_no_restart([c], ["analisa", c], c)                                   # one form only
    assert r["status"] == "fail" and r["missing"] == ["Analisa"]
    # listed only after the harness forced a re-proof: the product refresh failed
    r = rw.judge_no_restart([c], [c], c, forced=both)
    assert r["status"] == "fail" and r["path"] == "forced"
    assert rw.judge_no_restart([c], [c], c, forced=[c])["status"] == "fail"
    # no control before / after, or already flagged before: never a pass
    assert rw.judge_no_restart([], both, c)["status"] == "unmeasured"
    r = rw.judge_no_restart(["analisa", c], both, c)
    assert r["status"] == "unmeasured" and "already flagged" in r["why"]
    assert rw.judge_no_restart(["Analisa", c], both, c)["status"] == "unmeasured"
    assert rw.judge_no_restart([c], ["analisa", "Analisa"], c)["status"] == "unmeasured"   # control gone: not proofed
    assert rw.judge_no_restart([c], [], c, forced=[])["status"] == "unmeasured"
    assert rw.judge_no_restart(None, both, c)["status"] == "unmeasured"
    assert rw.judge_no_restart([c], None, c)["status"] == "unmeasured"


def test_remove_in_session_is_info_only():
    """RW1-2: Word keeps excluding removed entries until it restarts (run 3); recorded, never pass or fail."""
    c = rw.CONTROL_WORD
    r = rw.judge_remove_in_session(["analisa", "Analisa", c], c, [])
    assert r["status"] == "info" and r["observed"] == "still flagged" and r["still_listed"] == ["analisa", "Analisa"]
    r = rw.judge_remove_in_session([c], c, [])
    assert r["status"] == "info" and r["observed"] == "dropped in session"
    assert rw.judge_remove_in_session([], c, [])["observed"].startswith("not measured")
    assert rw.judge_remove_in_session(None, c, ["analisa"])["lex_still_has"] == ["analisa"]


def test_lex_facts(tmp_path):
    p = tmp_path / "x.lex"
    assert rw.lex_facts(p) == {"exists": False, "entries": 0, "analisa": False, "Analisa": False}
    p.write_bytes("﻿obyek\r\nAnalisa\r\n".encode("utf-16-le"))
    assert rw.lex_facts(p) == {"exists": True, "entries": 2, "analisa": False, "Analisa": True}


def test_abaikan_judge_has_controls():
    """Review I3: Abaikan needs "dimana" listed before and "Dimana" still listed after."""
    assert rw.judge_abaikan(["dimana", "Dimana"], ["Dimana"])["status"] == "pass"
    assert rw.judge_abaikan(["dimana", "Dimana"], ["dimana", "Dimana"])["status"] == "fail"
    assert rw.judge_abaikan(["dimana", "Dimana"], [])["status"] == "unmeasured"     # empty: not proofed
    assert rw.judge_abaikan(["Dimana"], ["Dimana"])["status"] == "unmeasured"       # no starting state
    assert rw.judge_abaikan(None, ["Dimana"])["status"] == "unmeasured"


def _audit(fresh=True, here="resiko"):
    return {"count": 3, "findings": [{"teks": "resiko", "fresh": fresh, "here": here},
                                     {"teks": "di analisis", "fresh": fresh, "here": "di analisis"},
                                     {"teks": " .", "fresh": fresh, "here": " ."}]}


def test_recheck_state():
    """RW1-3: usable = a fresh entry with the word (its span reads it) and the word at the resting caret."""
    assert rw.recheck_state(_audit(), ["resiko"], "resiko")["ok"] is True
    assert rw.recheck_state(_audit(), None, "resiko")["ok"] is True                  # caret not inside: audit only
    assert rw.recheck_state(_audit(fresh=False), ["resiko"], "resiko")["ok"] is False  # stale ("x" text scanned)
    assert rw.recheck_state(_audit(here="resixko"), None, "resiko")["ok"] is False
    assert rw.recheck_state(_audit(), [], "resiko")["ok"] is False                  # the bubble's lookup is empty
    assert rw.recheck_state({"count": 0, "findings": []}, None, "resiko")["ok"] is False
    assert rw.recheck_state(None, None, "resiko")["ok"] is False


class _FakeRw:
    """Read-only probes of a session: SK_EYD_ModelAudit / SK_EYD_FindingsAtJson give their answers poll by poll
    (the last one repeats), counters() a fixed ticksScanned."""

    def __init__(self, audits, at=(), scanned=1):
        self.audits, self.at, self.scanned, self.calls = list(audits), list(at), scanned, []

    def counters(self):
        return {"ticksScanned": self.scanned}

    def run(self, macro, *args):
        self.calls.append(macro)
        if macro == "SK_EYD_ModelAudit":
            return json.dumps(self.audits.pop(0) if len(self.audits) > 1 else self.audits[0])
        if macro == "SK_EYD_FindingsAtJson":
            v = self.at.pop(0) if len(self.at) > 1 else self.at[0]
            return json.dumps([{"teks": t} for t in v])
        raise AssertionError(f"unexpected macro {macro}")


def test_wait_recheck_identical_text_needs_no_new_scan():
    """RW1-3 (run 3): "x" then Backspace restored identical text, no tick re-scanned (ticksScanned stayed 1),
    and the entry was fresh as it was: that passes at once, without a new scan."""
    f = _FakeRw([_audit()], at=[["resiko"]], scanned=1)
    r = rw.wait_recheck(f, 1, "resiko", 5, caret_inside=lambda: True)
    assert r["status"] == "pass" and r["rescanned"] is False and r["ticksScanned"] == 1
    assert r["at_caret"] == ["resiko"] and "SK_EYD_FindingsAtJson" in f.calls


def test_wait_recheck_waits_for_a_stale_entry_to_be_rechecked():
    """A tick that re-checked the "x" text leaves the entry stale for the restored text until the next
    re-check: polled until fresh; unmeasured on timeout."""
    f = _FakeRw([_audit(fresh=False), _audit(fresh=False), _audit()], at=[[], [], ["resiko"]], scanned=3)
    r = rw.wait_recheck(f, 2, "resiko", 5, caret_inside=lambda: True)
    assert r["status"] == "pass" and r["rescanned"] is True and r["ms"] >= 400
    r = rw.wait_recheck(_FakeRw([_audit(fresh=False)], at=[[]]), 1, "resiko", 0.6, caret_inside=lambda: True)
    assert r["status"] == "unmeasured" and "fresh" in r["why"] and r["fresh"] is False
    f = _FakeRw([_audit()])                                   # caret not inside: the findings-at probe is skipped
    assert rw.wait_recheck(f, 1, "resiko", 1)["status"] == "pass"
    assert "SK_EYD_FindingsAtJson" not in f.calls


class _LexRw:
    """run("SK_EYD_LexRecheckInfo") of a session whose refresh tick runs on the n-th poll."""

    def __init__(self, ran_at):
        self.ran_at, self.n = ran_at, 0

    def run(self, macro, *args):
        assert macro == "SK_EYD_LexRecheckInfo"
        self.n += 1
        return json.dumps({"due": self.n < self.ran_at, "inSeconds": 0})


def test_wait_consent_add_waits_for_listing_and_refresh():
    c = rw.CONTROL_WORD
    want = ["dimana", "Dimana", c]
    rng = _Rng(1057, [[c], want, want, want])                 # listed on poll 2, refresh runs on poll 3
    errs, facts = rw.wait_consent_add(_LexRw(3), _App(), rng, want, 5)
    assert errs == want and facts["refresh_ran"] is True and facts["listed_ms"] is not None
    assert rng.calls == 3 and facts["refresh_ms"] > facts["listed_ms"]
    assert rw.consent_path({**facts, "refresh_armed": True}) == "word"       # Word listed them first
    rng = _Rng(1057, [[c], [c], want])                        # refresh on poll 2, listed on poll 3
    errs, facts = rw.wait_consent_add(_LexRw(2), _App(), rng, want, 5)
    assert facts["refresh_ms"] < facts["listed_ms"]
    assert rw.consent_path({**facts, "refresh_armed": True}) == "refresh"
    errs, facts = rw.wait_consent_add(_LexRw(99), _App(), _Rng(1057, [[c]]), want, 0.6)
    assert errs == [c] and facts["listed_ms"] is None and facts["refresh_ran"] is False
    errs, _ = rw.wait_consent_add(_LexRw(1), _App(), _Rng(1033, [want]), want, 5)
    assert errs is None                                       # speller guard: not called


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
    # launch 4: "tidak", every other key kept (lexOwned as the add-in left it)
    raw = json.dumps({"eyd": {"lexConsent": "ya", "lexOwned": ["dimana"], "live": True}}).encode()
    d = json.loads(rw.consent_settings(raw, "tidak"))
    assert d["eyd"] == {"lexConsent": "tidak", "lexOwned": ["dimana"], "live": True}


def test_plan_names_the_launches():
    text = rw.PLAN.format(a=rw.TEXT_A, bms=rw.BUBBLE_MS, xms=rw.X_AFTER_LEFT_MS, tms=rw.TICK_MAX_MS,
                          sms=rw.SETTLE_MAX_S, c=rw.TEXT_C, aw=rw.ADD_WAIT_S)
    assert "launch 4" in text and "eyd.lexToggle" in text and "SK_EYD_LexRemoveOwned" in text
    assert "fresh" in text and "info" in text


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


# ------------------------------------------------------------------ crash guard on our real Word (bex report)
class _FakeGuard:
    started: list = []

    def __init__(self, pid, log=None):
        self.pid, self.repairs, self.crash = pid, [], None

    def start(self):
        _FakeGuard.started.append(self.pid)
        return self


class _FailingGuard(_FakeGuard):
    def start(self):
        raise RuntimeError("crashguard: DebugActiveProcess(7) failed, error 87")


def test_real_word_gets_the_crash_guard(monkeypatch):
    monkeypatch.delenv("SK_NO_CRASHGUARD", raising=False)
    g, facts = rw.attach_guard(4242, log=lambda m: None, guard_cls=_FakeGuard)
    assert g is not None and facts == {"attached": True} and 4242 in _FakeGuard.started
    g.repairs.append("19:18:18 repaired DEP fault at 0x1dcb7509584 (..., caller VBE7.DLL+0x392368)")
    out = rw.guard_facts(g, {**facts, "wer_restart_removed": True})
    assert out["dep_repairs"] == g.repairs and out["crash"] is None and out["wer_restart_removed"] is True


def test_real_word_guard_failure_or_opt_out_is_recorded(monkeypatch):
    monkeypatch.delenv("SK_NO_CRASHGUARD", raising=False)
    g, facts = rw.attach_guard(7, log=lambda m: None, guard_cls=_FailingGuard)
    assert g is None and facts["attached"] is False and "error 87" in facts["why"]
    assert rw.guard_facts(None, facts) == facts
    monkeypatch.setenv("SK_NO_CRASHGUARD", "1")
    g, facts = rw.attach_guard(7, guard_cls=_FakeGuard)
    assert g is None and facts == {"attached": False, "why": "SK_NO_CRASHGUARD"}


def test_real_word_start_attaches_the_guard_before_anything_else():
    """The guard is attached right after Popen (Word's own start-up runs VBA: AutoExec, the ribbon load), the WER
    restart is removed after the start wait, and close() records the guard's facts in every launch."""
    import inspect
    start = inspect.getsource(rw.RealWord.start)
    assert start.index("subprocess.Popen") < start.index("attach_guard(self.pid") < start.index("wait_for(")
    assert start.index("time.sleep(15)") < start.index("unregister_restart(self.pid)")
    close = inspect.getsource(rw.RealWord.close)
    assert "self.guard.stop()" in close and 'self.res["crashguard"] = guard_facts(' in close


def test_crashguard_names_the_caller_module():
    import crashguard
    mods = [(0x7FF800000000, 0x400000, "VBE7.DLL"), (0x7FF900000000, 0x200000, "USER32.dll")]
    assert crashguard.module_of(mods, 0x7FF800392368) == "VBE7.DLL+0x392368"
    assert crashguard.module_of(mods, 0x7FF900001000) == "USER32.dll+0x1000"
    assert crashguard.module_of(mods, 0x1DCB7509584) == "0x1dcb7509584"


# ------------------------------------------------------------------ bex review round 2 (I1-I3, M4, M5)
def test_crashguard_judge_repair_fails_and_is_printed():
    """I1: a repaired DEP fault is a crash a user would have seen: the launch's crashguard check fails, the
    exit code is not OK and the console prints the repair with its caller."""
    rep = "19:52:16 repaired DEP fault at 0x1bcda21b874 (page protect 0x4, ..., caller VBE7.DLL+0x392368)"
    facts = {"attached": True, "wer_restart_removed": True, "wer_restart_still_removed": True,
             "alive_before_quit": True, "dep_repairs": [rep], "crash": None}
    j = rw.judge_crashguard(facts)
    assert j["status"] == "fail" and j["debugger_attached"] is True and j["dep_repairs"] == [rep]
    verdict = {"checks": {"L3": {"crashguard": j, "quit_saved": {"status": "pass"}}}}
    assert rw.exit_code(verdict) == rw.EXIT_FAIL
    assert rw.crashguard_lines(verdict["checks"]) == [f"  REPAIRED   L3.crashguard: {rep}"]


@pytest.mark.parametrize("facts,status,needle", [
    ({"attached": True, "wer_restart_removed": True, "wer_restart_still_removed": True, "alive_before_quit": True,
      "dep_repairs": [], "crash": None}, "pass", None),
    ({"attached": True, "crash": "unhandled exception 0xc0000005 ... (DEP, not repaired; caller at first chance "
      "VBE7.DLL+0x392368)", "dep_repairs": []}, "fail", "guard terminated Word"),
    ({"attached": False, "why": "RuntimeError('error 87')"}, "unmeasured", "not attached"),
    (None, "unmeasured", "not attached"),
    ({"attached": True, "wer_restart_removed": False}, "unmeasured", "WER restart"),
    ({"attached": True, "wer_restart_removed": True, "wer_restart_still_removed": False}, "unmeasured", "WER restart"),
    ({"attached": True, "wer_restart_removed": True, "wer_restart_still_removed": True, "alive_before_quit": False,
      "dep_repairs": []}, "unmeasured", "not running (or not checked) before Quit"),
])
def test_crashguard_judge_statuses(facts, status, needle):
    j = rw.judge_crashguard(facts)
    assert j["status"] == status
    if needle:
        assert needle in j["why"]
    code = rw.exit_code({"checks": {"L1": {"crashguard": j}}})
    assert code == {"pass": rw.EXIT_OK, "fail": rw.EXIT_FAIL, "unmeasured": rw.EXIT_UNMEASURED}[status]


def test_judge_runs_adds_the_crashguard_check_and_debugger_flag():
    results = {"L1": {"startup_copy_loaded": True, "quit": "ok", "exited": True, "options": {},
                      "crashguard": {"attached": True, "wer_restart_removed": True, "dep_repairs": ["r"]},
                      "scenarios": {"A": {"bubble": {"status": "pass"}}}}}
    verdict: dict = {}
    rw._judge_runs(verdict, results)
    assert verdict["checks"]["L1"]["crashguard"]["status"] == "fail"
    assert verdict["checks"]["L1"]["A"]["measured_under_debugger"] is True        # M6


class _AliveGuard(_FakeGuard):
    def __init__(self, pid, log=None, alive=True):
        super().__init__(pid, log)
        self._alive, self.events = alive, {"exc 0xe06d7363": 12, "6": 234}

    def alive(self):
        return self._alive


def test_pre_quit_guard_facts_alive_events_and_restart():
    """I3/M5: just before Quit the guard's liveness and event counts are recorded, and the WER restart is
    checked again."""
    f = rw.pre_quit_guard_facts(_AliveGuard(5), 5, restart_command=lambda pid: None)
    assert f == {"wer_restart_still_removed": True, "alive_before_quit": True,
                 "events_before_quit": {"exc 0xe06d7363": 12, "6": 234}}
    f = rw.pre_quit_guard_facts(_AliveGuard(5, alive=False), 5, restart_command=lambda pid: "/restore")
    assert f["wer_restart_still_removed"] is False and f["alive_before_quit"] is False
    assert rw.judge_crashguard({"attached": True, "wer_restart_removed": True, **f})["status"] == "unmeasured"


def test_real_word_retries_the_guard_and_checks_before_quit():
    """M4: one more attach after the Word window appeared, both attempts recorded; M5/I3: pre-quit facts."""
    import inspect
    start = inspect.getsource(rw.RealWord.start)
    assert start.index("self.main = ws[0][0]") < start.rindex("attach_guard(self.pid") < start.index("time.sleep(15)")
    assert 'self.guard_facts["first_attempt"] = first' in start
    close = inspect.getsource(rw.RealWord.close)
    assert close.index("pre_quit_guard_facts(self.guard, self.pid)") < close.index("a.Quit(0)")


def test_crashguard_finds_the_thunk_around_a_fault():
    """I3: the 17:22:24 crash of the guarded hidden Word (pid 3208): the thunk at ...efe4 was repaired twice,
    then the instruction at ...effc (thunk + 0x18) ran into the next page and the fault was not at a thunk
    start, so it was not repaired. thunk_start finds the thunk for a fault inside it; thunk_pages covers the
    page the thunk ran into, and (re-review N2) no page it has not reached."""
    import crashguard as cg
    base = 0x23B06D7EF00
    buf = bytes(0xE4) + cg.THUNK_PROLOGUE + bytes(0x60)
    start = base + 0xE4
    assert cg.thunk_start(buf, base, start) == start                       # fault at the thunk start
    assert cg.thunk_start(buf, base, start + 0x18) == start                # inside (the effc instruction)
    assert cg.thunk_start(buf, base, start + cg.THUNK_MAX) is None         # too far: another allocation
    assert cg.thunk_start(bytes(0x100), base, start) is None               # no thunk at all
    assert cg.thunk_pages(start, 0x23B06D7F000) == [0x23B06D7E000, 0x23B06D7F000]   # ran into the next page
    assert cg.thunk_pages(start, start + 0x18) == [0x23B06D7E000]           # page lost execute again: one page
    assert cg.thunk_pages(0x2000010, 0x2000010) == [0x2000000]


def test_crashguard_unrepaired_dep_keeps_the_first_chance_caller():
    """I2: at second chance [RSP] is inside the exception dispatcher; the crash text uses the caller read
    at first chance."""
    import inspect
    import crashguard as cg
    src = inspect.getsource(cg.CrashGuard._handle)
    first = src.index("if info.dwFirstChance:")
    assert first < src.index("self.unrepaired_dep[ev.dwThreadId] = caller_of(") < src.index("# second chance")
    tail = src[src.index("# second chance"):]
    assert "caller_of(" not in tail and "self.unrepaired_dep.get(ev.dwThreadId" in tail


# ------------------------------------------------------------------ bex re-review (N1-N4)
def test_crashguard_return_slot_at_and_inside_the_thunk():
    """N1: synthetic registers. At the thunk's first byte the return address is at [RSP]; after push rbp at
    [RSP+8]; after mov rbp, rsp (the 17:22 fault at +0x18) at [RBP+8]; inside the first two instructions or
    outside the thunk the slot is unreliable. With no thunk known, [RSP]."""
    import crashguard as cg
    start, rsp, rbp = 0x23B06D7EFE4, 0x7F0000, 0x7F1000
    assert cg.return_slot(start, rsp, rbp, start) == (rsp, "[RSP]")
    assert cg.return_slot(start + 1, rsp, rbp, start) == (rsp + 8, "[RSP+8]")
    assert cg.return_slot(start + 0x18, rsp, rbp, start) == (rbp + 8, "[RBP+8]")
    assert cg.return_slot(start + 2, rsp, rbp, start) == (None, "unreliable")
    assert cg.return_slot(start - 4, rsp, rbp, start) == (None, "unreliable")
    assert cg.return_slot(start + cg.THUNK_MAX, rsp, rbp, start) == (None, "unreliable")
    assert cg.return_slot(0x1234, rsp, rbp, None) == (rsp, "[RSP]")


def test_crashguard_caller_text_names_the_slot():
    """N1: synthetic memory. A mid-thunk caller says which slot it came from; an unreliable one says so and
    names no module (it can never pose as a USER32 hook caller)."""
    import crashguard as cg
    mods = [(0x7FF800000000, 0x400000, "VBE7.DLL"), (0x7FF900000000, 0x200000, "USER32.dll")]
    assert cg.caller_text(mods, 0x7FF800392368, "[RSP]") == "VBE7.DLL+0x392368"
    assert cg.caller_text(mods, 0x7FF900001000, "[RBP+8]") == "USER32.dll+0x1000 (via [RBP+8])"
    assert cg.caller_text(mods, None, "unreliable") == "unreliable (mid-thunk)"
    src = __import__("inspect").getsource(cg.CrashGuard._repair)
    assert "caller_of(self._h, tid, start)" in src                         # the repair line uses the thunk start
    src = __import__("inspect").getsource(cg.CrashGuard._handle)
    assert "caller_of(self._h, ev.dwThreadId, start)" in src               # and so does the unrepaired path


def test_crashguard_fault_probe_only_at_a_real_page_crossing():
    """N2: a fault away from its instruction start counts only when the instruction runs into a new page
    (fault address page-aligned, rip 1..15 bytes before it)."""
    import crashguard as cg
    assert cg.fault_probe(0x23B06D7EFE4, 0x23B06D7EFE4) == 0x23B06D7EFE4   # at the instruction (thunk start)
    assert cg.fault_probe(0x23B06D7EFFC, 0) == 0x23B06D7EFFC               # rip unknown
    assert cg.fault_probe(0x23B06D7F000, 0x23B06D7EFFC) == 0x23B06D7EFFC   # the 17:22 page crossing
    assert cg.fault_probe(0x23B06D7F004, 0x23B06D7EFFC) is None            # not page-aligned: not a crossing
    assert cg.fault_probe(0x23B06D7F000, 0x23B06D7EF00) is None            # rip too far before the page
    assert cg.fault_probe(0x23B06D7F000, 0x23B06D7F008) is None            # rip after the fault


def test_crashguard_repair_logs_a_protect_change_without_repair_and_cleans_up():
    """N4: protected pages without the fault page are logged; unrepaired_dep is emptied at second chance and
    when the thread exits."""
    import inspect
    import crashguard as cg
    rep = inspect.getsource(cg.CrashGuard._repair)
    assert "made executable, but not the fault page" in rep
    h = inspect.getsource(cg.CrashGuard._handle)
    assert "EXIT_THREAD_DEBUG_EVENT" in h and h.count("self.unrepaired_dep.pop(ev.dwThreadId, None)") == 2


@pytest.mark.parametrize("extra,needle", [
    ({}, "not checked again before Quit"),                                       # Quit path never reached
    ({"wer_restart_still_removed": True}, "not running (or not checked) before Quit"),
    ({"alive_before_quit": True}, "not checked again before Quit"),
    ({"pre_quit_error": "com_error(...)", "alive_before_quit": True, "wer_restart_still_removed": True},
     "pre-Quit guard facts failed"),
])
def test_crashguard_judge_missing_pre_quit_facts_are_unmeasured(extra, needle):
    """N3: an attached guard passes only when the pre-Quit facts were taken and are True."""
    j = rw.judge_crashguard({"attached": True, "wer_restart_removed": True, "dep_repairs": [], "crash": None,
                             **extra})
    assert j["status"] == "unmeasured" and needle in j["why"]


def test_launch4_text_holds_the_lex_words():
    """Run 6: launch 4 inserted TEXT_C (dimana) while judging LEX_WORDS (analisa), so it could never pass."""
    import inspect
    assert all(w in rw.TEXT_C4.split(" ") or w + "." in rw.TEXT_C4 for w in rw.LEX_WORDS)
    src = inspect.getsource(rw.scenario_c4)
    assert "TEXT_C4" in src and "TEXT_C +" not in src


def test_launch4_add_is_info_only():
    """RW1-5: the in-session add is recorded (judged kept), never pass or fail."""
    import inspect
    src = inspect.getsource(rw.scenario_c4)
    assert 'C["no_restart"]["status"] = "info"' in src and '["judged"]' in src
