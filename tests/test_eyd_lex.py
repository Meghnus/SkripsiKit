"""Task 26: Word's exclusion dictionary (.lex) writer, the consent question, the speller guard and the
uninstall cleaner installer/eyd-lex-clean.ps1.

Spike 3 (docs/research/eyd/spikes/spike-3-kamus-pengecualian.md) is the source of the Word behaviour:
UTF-16 LE + BOM, whole tokens only, lowercase and Capitalised entries, no entries with spaces, Word
re-reads the file within seconds (no restart), never locks or rewrites it, and a speller call on text
without proofing tools opens a modal dialog.

Safety (F11): every test writes a temp .lex (SK_EYD_SetLexPath). The real
%APPDATA%\\Microsoft\\UProof\\ExcludeDictionaryID0421.lex is only hashed, before and after every test.
"""
import hashlib
import json
import os
import re
import stat
import subprocess
import tempfile
import threading
import time
import winreg
from pathlib import Path

import pytest

import conftest
from conftest import ROOT, run, spelling_errors

CLEAN = ROOT / "installer" / "eyd-lex-clean.ps1"
REAL_LEX = Path(os.environ["APPDATA"]) / "Microsoft" / "UProof" / "ExcludeDictionaryID0421.lex"
BOM = b"\xff\xfe"
BAKU_HEAD = "id\ttidak_baku\tbaku\tkategori\tjenis\trujukan_eyd\tkbbi\tsumber\tcatatan\n"
RESTART_WORDS = ("restart", "mulai ulang", "memulai ulang")


def lang(key, ui="id"):
    return json.loads((ROOT / "profiles" / "lang" / f"{ui}.json").read_text(encoding="utf-8"))[key]


def real_lex_state():
    if not REAL_LEX.exists():
        return None
    st = REAL_LEX.stat()
    return st.st_size, st.st_mtime_ns, hashlib.sha256(REAL_LEX.read_bytes()).hexdigest()


@pytest.fixture(autouse=True)
def _real_lex_untouched():
    """The real exclusion dictionary is never written: existence, size, mtime and sha256 are equal."""
    before = real_lex_state()
    yield
    assert real_lex_state() == before, "the real ExcludeDictionaryID0421.lex changed"


# ---------- helpers ----------

def read_lex(path):
    """(bom, eol, lines) of a UTF-16 LE .lex file."""
    b = Path(path).read_bytes()
    bom = b[:2] == BOM
    text = b[2:].decode("utf-16-le") if bom else b.decode("utf-16-le")
    eol = "\r\n" if "\r\n" in text or "\n" not in text else "\n"
    if text.endswith(eol):
        text = text[:-len(eol)]
    return bom, eol, (text.split(eol) if text else [])


def write_lex(path, lines, eol="\r\n", bom=True, trail=True):
    text = eol.join(lines) + (eol if lines and trail else "")
    Path(path).write_bytes((BOM if bom else b"") + text.encode("utf-16-le"))


def last_ask(word):
    """SK_LastAsk with Word's CRLF line breaks as the lang file's LF."""
    return word.Run("SK_LastAsk").replace("\r\n", "\n").replace("\r", "\n")


def setting(word, name):
    return json.loads(word.Run("SK_EYD_Setting", name))


def wanted(word):
    return json.loads(word.Run("SK_EYD_LexWanted"))


def write_baku(eyd, rows):
    """rows: (tidak_baku, baku, kategori, jenis)"""
    text = "# test\n" + BAKU_HEAD + "".join(
        f"T{i:04d}\t{tb}\t{b}\t{k}\t{j}\t\t\tT{i:04d}\t\n" for i, (tb, b, k, j) in enumerate(rows, 1))
    (eyd.dir / "baku.tsv").write_text(text, encoding="utf-8")
    eyd.reload()


def write_kd(eyd, tertutup=(), kecuali=("keluar",)):
    text = "# test\nkata\tjenis\n" + "".join(f"{w}\ttertutup\n" for w in tertutup) + \
        "".join(f"{w}\tkecuali\n" for w in kecuali)
    (eyd.dir / "kata-depan.tsv").write_text(text, encoding="utf-8")
    eyd.reload()


def log_lines(eyd):
    p = eyd.dir.parent / "log.txt"
    return p.read_text(encoding="latin-1").splitlines() if p.exists() else []


class Lex:
    def __init__(self, word, eyd, path):
        self.word, self.eyd, self.path = word, eyd, path

    def lines(self):
        return read_lex(self.path)[2]

    def owned(self):
        return setting(self.word, "lexOwned")

    def sync(self):
        return self.word.Run("SK_EYD_LexSync")

    def consent(self, v):
        self.word.Run("SK_EYD_SetLexConsent", v)


@pytest.fixture
def lex(eyd, tmp_path):
    """A temp .lex, Indonesian proofing reported present, "as you type" reported on; settings.json is
    restored byte for byte afterwards."""
    w = eyd.word
    settings = Path(w.Run("SK_HomeDir")) / "settings.json"
    old = settings.read_bytes() if settings.exists() else None
    path = tmp_path / "ExcludeDictionaryID0421.lex"
    w.Run("SK_EYD_SetLexPath", str(path))
    w.Run("SK_EYD_SetFakeLexAvailable", True)
    w.Run("SK_EYD_SetFakeSpellAsYouType", True)
    w.Run("SK_ClearLastAsk")
    w.Run("SK_ClearLastMessage")
    try:
        yield Lex(w, eyd, path)
    finally:
        w.Run("SK_SetTestMode", True)                  # fakes, cap, hooks and the consent flag back to real
        w.Run("SK_EYD_SetLexPath", str(eyd.dir / "test.lex"))
        if old is None:
            settings.unlink(missing_ok=True)
        else:
            settings.write_bytes(old)
        w.Run("SK_ReloadSettings")


def id_doc(new_doc, paragraphs):
    d = new_doc(paragraphs)
    d.Content.LanguageID = 1057
    return d


# ---------- consent ----------

def test_consent_no_writes_nothing(lex, new_doc):
    id_doc(new_doc, ["Data dimana diolah dengan analisa."])
    lex.consent("")
    lex.word.Run("SK_SetTestAnswer", False)
    run(lex.word, "eyd.check")
    assert lang("msg.eyd.lexConsent") in last_ask(lex.word)
    assert setting(lex.word, "lexConsent") == "tidak"
    assert not lex.path.exists()
    assert lex.owned() == []


def test_consent_yes_writes_utf16le_bom_and_owned(lex, new_doc):
    id_doc(new_doc, ["Data dimana diolah dengan analisa."])
    lex.consent("")
    run(lex.word, "eyd.check")
    raw = lex.path.read_bytes()
    assert raw[:2] == BOM
    bom, eol, lines = read_lex(lex.path)
    assert eol == "\r\n" and raw.endswith("\r\n".encode("utf-16-le"))
    assert lines == wanted(lex.word)
    assert {"analisa", "Analisa", "dimana", "Dimana"} <= set(lines)
    assert lex.owned() == lines
    assert setting(lex.word, "lexCreated") is True
    assert setting(lex.word, "lexConsent") == "ya"
    assert lex.word.Run("SK_LastMessage") == lang("msg.eyd.lexDone")


def test_user_entries_preserved_and_not_owned(lex):
    write_lex(lex.path, ["kataku", "analisa"])
    lex.consent("ya")
    added = lex.sync()
    lines = lex.lines()
    assert lines[:2] == ["kataku", "analisa"]                  # file order kept, appended at the end
    assert lines.count("analisa") == 1
    assert added == len(lines) - 2
    assert "analisa" not in lex.owned() and "kataku" not in lex.owned()
    assert "Analisa" in lex.owned()
    assert setting(lex.word, "lexCreated") is False
    assert lex.word.Run("SK_EYD_LexRemoveOwned") == added
    assert read_lex(lex.path) == (True, "\r\n", ["kataku", "analisa"])
    assert lex.owned() == []


def test_sync_removes_demoted_word(lex):
    lex.consent("ya")
    lex.sync()
    assert {"analisa", "Analisa"} <= set(lex.lines())
    p = lex.eyd.dir / "baku.tsv"
    text = p.read_text(encoding="utf-8")
    new, n = re.subn(r"^(KB\d+\tanalisa\tanalisis\t)A\t", r"\1B\t", text, flags=re.M)
    assert n == 1
    p.write_text(new, encoding="utf-8")
    lex.eyd.reload()
    before = lex.lines()
    assert lex.sync() == 0
    after = lex.lines()
    assert "analisa" not in after and "Analisa" not in after
    assert after == [x for x in before if x not in ("analisa", "Analisa")]
    assert "analisa" not in lex.owned()


def test_kamus_saya_word_removed_from_lex(lex, new_doc):
    lex.consent("ya")
    id_doc(new_doc, ["Kami melakukan analisa data."])
    run(lex.word, "eyd.check")                                 # with consent: the .lex follows the data
    assert "analisa" in lex.lines()
    f = [f for f in lex.eyd.doc_check()["findings"] if f["teks"].lower() == "analisa"]
    assert f, "no finding on analisa"
    lex.word.Run("SK_EYD_AddToDict", f[0]["id"])
    assert "analisa" not in lex.lines() and "Analisa" not in lex.lines()
    assert "analisa" not in wanted(lex.word)


def test_no_consent_question_without_indonesian_proofing(lex, new_doc):
    id_doc(new_doc, ["Data dimana diolah."])
    lex.word.Run("SK_EYD_SetFakeLexAvailable", False)
    lex.consent("")
    run(lex.word, "eyd.check")
    assert lex.word.Run("SK_LastAsk") == ""
    assert setting(lex.word, "lexConsent") == ""
    assert not lex.path.exists()


def test_missing_proofing_tells_user_once(lex, new_doc):
    id_doc(new_doc, ["Data dimana diolah."])
    lex.word.Run("SK_EYD_SetFakeLexAvailable", False)
    notice = lang("msg.eyd.noIdProofing")
    shown = []
    for _ in range(2):
        lex.word.Run("SK_ClearLastMessage")
        run(lex.word, "eyd.check")
        shown.append(lex.word.Run("SK_LastMessage") == notice)
    assert shown == [True, False]
    assert setting(lex.word, "noIdNotice") is True
    assert not lex.path.exists()


def test_lex_write_message_names_the_word_restart(lex, new_doc):
    id_doc(new_doc, ["Data dimana diolah."])
    lex.consent("")
    run(lex.word, "eyd.check")
    assert lang("msg.eyd.lexConsent") in last_ask(lex.word)
    assert lex.word.Run("SK_LastMessage") == lang("msg.eyd.lexDone")
    for ui in ("id", "en"):
        for key in ("msg.eyd.lexConsent", "msg.eyd.lexDone", "msg.eyd.noIdProofing", "msg.eyd.lexSpellOff"):
            text = lang(key, ui).lower()
            if key != "msg.eyd.lexDone":
                assert not any(w in text for w in RESTART_WORDS), (ui, key)
        # RW1-5 (real-Word runs 7, 8): Word reads the exclusion .lex when it starts, not in the session
        assert "Periksa EYD" in lang("msg.eyd.lexDone", ui)
    assert "ditutup dan dibuka lagi" in lang("msg.eyd.lexDone", "id")
    assert "closed and opened again" in lang("msg.eyd.lexDone", "en")


# ---------- what is written ----------

def test_lex_cap_50000_logs_truncation(lex):
    src = (ROOT / "src" / "vba" / "modEydLex.bas").read_text(encoding="ascii")
    assert re.search(r"Const LEX_CAP As Long = 50000\b", src)
    write_baku(lex.eyd, [(w, w[2:], "A", "serapan") for w in ("zqsatu", "zqdua", "zqtiga", "zqempat")])
    write_kd(lex.eyd)
    assert len(wanted(lex.word)) == 8
    lex.consent("ya")
    n0 = sum("lex truncated" in ln for ln in log_lines(lex.eyd))
    lex.word.Run("SK_EYD_SetLexCap", 6)
    assert lex.sync() == 6
    assert lex.lines() == ["zqsatu", "Zqsatu", "zqdua", "Zqdua", "zqtiga", "Zqtiga"]
    assert lex.owned() == lex.lines()
    new = [ln for ln in log_lines(lex.eyd) if "lex truncated" in ln][n0:]
    assert len(new) == 1 and "WARN" in new[0] and new[0].endswith("lex truncated 8 -> 6"), new
    lex.word.Run("SK_EYD_SetLexCap", 0)                        # the default cap: all 8, no new line
    assert lex.sync() == 2
    assert len(lex.lines()) == 8
    assert sum("lex truncated" in ln for ln in log_lines(lex.eyd)) == n0 + 1


def test_lex_writes_lowercase_and_capitalised_for_every_entry(lex):
    write_baku(lex.eyd, [("analisa", "analisis", "A", "serapan"), ("non-formal", "nonformal", "A", "imbuhan"),
                         ("analisanya", "analisisnya", "A", "serapan")])
    write_kd(lex.eyd)
    lex.consent("ya")
    lex.sync()
    lines = lex.lines()
    assert lines == ["analisa", "Analisa", "non-formal", "Non-formal", "analisanya", "Analisanya"]
    assert not any(x.isupper() for x in lines)


def test_lex_never_writes_entries_with_space(lex, new_doc):
    write_baku(lex.eyd, [("tolak ukur", "tolok ukur", "A", "gabungan"), ("analisa", "analisis", "A", "serapan")])
    write_kd(lex.eyd)
    w = wanted(lex.word)
    assert w == ["analisa", "Analisa"]
    lex.consent("ya")
    n0 = sum("lex skipped phrase" in ln for ln in log_lines(lex.eyd))
    lex.sync()
    assert not any(" " in x or x.lower() in ("tolak", "ukur") for x in lex.lines())
    new = [ln for ln in log_lines(lex.eyd) if "lex skipped phrase" in ln][n0:]
    assert new and new[0].endswith("lex skipped phrase 1"), new
    id_doc(new_doc, ["Nilai ini menjadi tolak ukur kami."])
    assert any(f["teks"].lower() == "tolak ukur" for f in lex.eyd.doc_check()["findings"])


def test_lex_inflected_forms_are_separate_rows(lex):
    write_kd(lex.eyd)
    write_baku(lex.eyd, [("analisa", "analisis", "A", "serapan")])
    w = wanted(lex.word)
    assert "analisa" in w and "analisanya" not in w and "menganalisa" not in w
    write_baku(lex.eyd, [("analisa", "analisis", "A", "serapan"), ("analisanya", "analisisnya", "A", "serapan")])
    w = wanted(lex.word)
    assert "analisanya" in w and "Analisanya" in w and "menganalisa" not in w


def test_lex_excludes_kecuali_and_known_forms(eyd):
    w = wanted(eyd.word)
    assert {"dimana", "Dimana", "diantara", "Diantara", "analisa"} <= set(w)
    rows = [ln.split("\t") for ln in (eyd.dir / "kata-depan.tsv").read_text(encoding="utf-8").splitlines()
            if ln and not ln.startswith("#")]
    kecuali = [r[0] for r in rows if len(r) > 1 and r[1] == "kecuali"]
    assert {"keluar", "kemari", "kepada", "daripada", "kedalaman"} <= set(kecuali)
    low = {x.lower() for x in w}
    assert not low & set(kecuali)
    assert "ketengah" not in low                                # a whole-token EydLexicon entry
    assert eyd.word.Run("SK_EYD_Known", "ketengah")


def test_lex_excludes_ragam(lex):
    write_kd(lex.eyd)
    write_baku(lex.eyd, [("gimana", "bagaimana", "A", "ragam"), ("analisa", "analisis", "A", "serapan")])
    assert wanted(lex.word) == ["analisa", "Analisa"]


# ---------- proofing detection and the speller guard ----------

def test_lex_available_reads_active_dictionary(word):
    word.Run("SK_EYD_SetFakeProofing", None)
    word.Run("SK_EYD_SetFakeLexAvailable", None)
    real = word.Languages(1057).ActiveSpellingDictionary is not None
    assert real, "this machine has the Indonesian proofing tools (Spike 3)"
    assert word.Run("SK_EYD_LexAvailable") is real
    word.Run("SK_EYD_SetFakeProofing", False)
    assert word.Run("SK_EYD_LexAvailable") is False
    word.Run("SK_SetTestMode", True)


def _dialogs(pids):
    import win32gui
    import win32process
    found = []

    def top(h, _):
        if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == "#32770" and \
                win32process.GetWindowThreadProcessId(h)[1] in pids:
            found.append(h)
        return True
    win32gui.EnumWindows(top, None)
    return found


def test_reading_active_dictionary_shows_no_dialog(word):
    """Reading Languages(1035).ActiveSpellingDictionary (Finnish, no proofing tools here) in the hidden
    session Word returns Nothing and shows no modal window. Only the property is read: no speller call."""
    import win32con
    import win32gui
    pids = set(conftest._SESSION.pids)
    seen, stop = [], threading.Event()

    def watch():
        while not stop.is_set():
            for h in _dialogs(pids):
                seen.append(win32gui.GetWindowText(h))
                buttons = []

                def child(c, _):
                    if win32gui.GetClassName(c) == "Button":
                        buttons.append(c)
                    return True
                try:
                    win32gui.EnumChildWindows(h, child, None)
                except Exception:
                    pass
                if buttons:
                    win32gui.PostMessage(buttons[0], win32con.BM_CLICK, 0, 0)
                win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
            time.sleep(0.1)

    before = json.loads(word.Run("SK_EYD_Counters"))
    t = threading.Thread(target=watch, daemon=True)
    t.start()
    try:
        d = word.Languages(1035).ActiveSpellingDictionary
        if d is not None:
            pytest.skip("Finnish proofing tools are installed")
        time.sleep(3)
    finally:
        stop.set()
        t.join(2)
    assert d is None
    assert seen == [], f"modal window(s) appeared: {seen}"
    after = json.loads(word.Run("SK_EYD_Counters"))
    assert after.get("spellCalls") == before.get("spellCalls")


def _code_lines(path):
    """(line number, code) without comments; string literals are kept."""
    out = []
    for i, ln in enumerate(path.read_text(encoding="ascii").splitlines(), 1):
        code, q = [], False
        for ch in ln:
            if ch == '"':
                q = not q
            elif ch == "'" and not q:
                break
            code.append(ch)
        out.append((i, "".join(code)))
    return out


SPELLER = re.compile(r"\b(SpellingErrors|CheckSpelling|GetSpellingSuggestions|SpellingChecked)\b")
PROC = re.compile(r"^\s*(?:Public |Private |Friend )?(?:Function|Sub)\s+(\w+)", re.I)


def test_every_speller_call_goes_through_the_guard(lex, new_doc):
    hits = []
    for p in sorted((ROOT / "src").rglob("*")):
        if p.suffix.lower() not in (".bas", ".cls", ".vba"):
            continue
        proc, body = None, []
        procs = {}
        for i, code in _code_lines(p):
            m = PROC.match(code)
            if m:
                proc, body = m.group(1), []
            if proc:
                body.append(code)
                procs[proc] = body
            if SPELLER.search(code):
                hits.append((p.name, i, proc))
            if re.match(r"^\s*End (Function|Sub)\b", code):
                proc = None
        for name, i, pr in [h for h in hits if h[0] == p.name]:
            assert p.name == "modEydLex.bas", f"speller call outside modEydLex: {p.name}:{i}"
            assert pr and any("EydSpellOk(" in c for c in procs[pr]), f"unguarded speller call {p.name}:{i}"
    assert hits, "the recheck writes SpellingChecked"
    # functional: the recheck after a .lex write (EydLexSync arms it, the tick runs EydLexRecheckDue)
    d = id_doc(new_doc, ["Data dimana diolah."])
    lex.consent("ya")
    lex.word.Run("SK_EYD_ResetCounters")
    lex.word.Run("SK_EYD_SetFakeProofing", False)
    assert lex.sync() > 0
    assert json.loads(lex.word.Run("SK_EYD_LexRecheckInfo"))["due"] is True
    assert lex.word.Run("SK_EYD_LexRecheckDue", 0) == 0          # not before 5 s (Spike 3 question 3)
    assert lex.word.Run("SK_EYD_LexRecheckDue", 10) == 0         # blocked by the guard
    c = json.loads(lex.word.Run("SK_EYD_Counters"))
    assert c["spellCalls"] == 0 and c["spellBlocked"] >= 1
    assert json.loads(lex.word.Run("SK_EYD_LexRecheckInfo"))["due"] is False    # once
    lex.word.Run("SK_EYD_SetFakeProofing", True)
    assert lex.word.Run("SK_EYD_LexRemoveOwned") > 0              # a write arms it again
    d.Saved = True
    assert lex.word.Run("SK_EYD_LexRecheckDue", 10) >= 1
    assert d.Saved is True
    assert json.loads(lex.word.Run("SK_EYD_Counters"))["spellCalls"] >= 1


def test_spell_helper_asserts_language_1057(word, new_doc):
    d = new_doc(["Data ini dianalisa."])
    d.Content.LanguageID = 1033
    with pytest.raises(AssertionError, match="LanguageID"):
        spelling_errors(d.Content)
    d.Content.LanguageID = 1057
    word.Run("SK_EYD_SetFakeProofing", False)
    try:
        with pytest.raises(pytest.skip.Exception):
            spelling_errors(d.Content)
    finally:
        word.Run("SK_SetTestMode", True)


# ---------- Abaikan marks only .lex words (Task 25, F22) ----------

def _ignore_case(eyd, new_doc):
    d = id_doc(new_doc, ["Data dimana diolah.  Lalu selesai."])
    fs = eyd.doc_check()["findings"]
    sp = [f for f in fs if f["aturan"] == "SP-04"]
    kd = [f for f in fs if f["aturan"] == "KD-01" and f["teks"] == "dimana"]
    assert sp and kd
    return d, sp[0], kd[0]


def test_ignore_marks_only_lex_words(lex, new_doc):
    """Abaikan marks a .lex word (NoProofing) and nothing else, and only with the .lex consent (ruling,
    fix round 1: without our .lex Word does not underline the word, so a mark would only clutter)."""
    w = lex.word
    d, sp, kd = _ignore_case(lex.eyd, new_doc)                  # test mode: consent reads "tidak"
    assert w.Run("SK_EYD_Ignore", kd["id"], False) is True
    assert d.Content.NoProofing == 0
    lex.consent("ya")
    d, sp, kd = _ignore_case(lex.eyd, new_doc)
    assert w.Run("SK_EYD_Ignore", sp["id"], False) is True
    assert d.Content.NoProofing == 0
    assert w.Run("SK_EYD_Ignore", kd["id"], False) is True
    r = d.Range(kd["mulai"], kd["mulai"] + kd["panjang"])
    assert r.Text == "dimana" and r.NoProofing == -1
    assert d.Range(0, r.Start).NoProofing == 0 and d.Range(r.End, d.Content.End).NoProofing == 0


# ---------- fix round 1 ----------

def test_owned_recorded_before_the_replace(lex):
    """I1: a failed settings save between the merge and the replace leaves the file, the ownership and the
    folder as they were (no temp file)."""
    write_lex(lex.path, ["kataku"])
    old = lex.path.read_bytes()
    lex.consent("ya")
    lex.word.Run("SK_SetFailPoint", "eyd.lex.owned")
    assert lex.sync() == -1
    assert lex.path.read_bytes() == old
    assert lex.owned() == []
    assert sorted(p.name for p in lex.path.parent.iterdir()) == [lex.path.name]
    assert lex.sync() > 0                                        # the next sync works
    assert lex.owned() == lex.lines()[1:]


def test_sync_creates_missing_folder(lex):
    """M10: the UProof folder may be missing."""
    deep = lex.path.parent / "UProof" / "ExcludeDictionaryID0421.lex"
    lex.word.Run("SK_EYD_SetLexPath", str(deep))
    lex.consent("ya")
    assert lex.sync() > 0
    assert read_lex(deep)[2] == wanted(lex.word)


@pytest.mark.parametrize("kind", ["ansi", "utf8", "utf8bom"])
def test_lex_in_other_encoding_left_unchanged(lex, new_doc, kind):
    """I2: an exclusion list that is not UTF-16 LE is never rewritten: the sync refuses (-1, WARN), the
    user gets msg.err.command, and the cleaner leaves it byte for byte."""
    text = "kataku\r\nanalisa\r\nAnalisa\r\n"
    raw = {"ansi": text.encode("cp1252"), "utf8": text.encode("utf-8"),
           "utf8bom": b"\xef\xbb\xbf" + text.encode("utf-8")}[kind]
    lex.path.write_bytes(raw)
    lex.consent("ya")
    assert lex.sync() == -1
    assert lex.path.read_bytes() == raw
    assert any("is not UTF-16 LE" in ln and "WARN" in ln for ln in log_lines(lex.eyd))
    id_doc(new_doc, ["Data dimana diolah."])
    lex.consent("tidak")
    msg = run(lex.word, "eyd.lexToggle")                          # off -> on: the write is refused
    assert msg.startswith(lang("msg.err.command").split("{0}")[0]) and "eyd.lexToggle" in msg, msg
    assert lex.path.read_bytes() == raw
    assert sorted(p.name for p in lex.path.parent.iterdir()) == [lex.path.name]
    s = settings_file(lex.path.parent.parent / f"s-{kind}.json", ["analisa", "Analisa"], True)
    r = clean(lex.path, s)
    assert r.returncode == 0, r.stderr
    assert lex.path.read_bytes() == raw
    s.unlink()


def test_lex_without_bom_is_read_as_utf16(lex):
    write_lex(lex.path, ["kataku"], bom=False)
    lex.consent("ya")
    assert lex.sync() > 0
    bom, eol, lines = read_lex(lex.path)
    assert bom and lines[0] == "kataku" and "analisa" in lines


def test_lex_toggle_asks_then_switches_on_and_off(lex, new_doc):
    """M1, M9: eyd.lexToggle asks when never asked, then switches on (writes, lexDone) and off (removes the
    owned entries, also without proofing tools)."""
    w = lex.word
    id_doc(new_doc, ["Data dimana diolah."])
    lex.consent("")
    w.Run("SK_SetTestAnswer", False)
    run(w, "eyd.lexToggle")
    assert lang("msg.eyd.lexConsent") in last_ask(w)
    assert setting(w, "lexConsent") == "tidak" and not lex.path.exists()
    w.Run("SK_SetTestAnswer", True)
    assert run(w, "eyd.lexToggle") == lang("msg.eyd.lexDone")
    assert setting(w, "lexConsent") == "ya" and "analisa" in lex.lines()
    w.Run("SK_EYD_SetFakeLexAvailable", False)                   # proofing lost: switching off still works
    w.Run("SK_ClearLastMessage")
    run(w, "eyd.lexToggle")
    assert setting(w, "lexConsent") == "tidak"
    assert not lex.path.exists()                                  # we created it and nothing else was left
    assert lex.owned() == [] and setting(w, "lexCreated") is False
    assert run(w, "eyd.lexToggle") == lang("msg.eyd.noIdProofing")   # switching on needs the tools
    assert setting(w, "lexConsent") == "tidak"


def test_lex_skips_rows_that_are_not_lowercase(lex):
    """M2: a row with an uppercase letter is skipped and logged; every entry is lowercase or Capitalised
    from the lowercase form."""
    write_kd(lex.eyd)
    write_baku(lex.eyd, [("IPTEK", "iptek", "A", "serapan"), ("analisa", "analisis", "A", "serapan")])
    assert wanted(lex.word) == ["analisa", "Analisa"]
    lex.consent("ya")
    n0 = sum("lex skipped not lowercase" in ln for ln in log_lines(lex.eyd))
    lex.sync()
    new = [ln for ln in log_lines(lex.eyd) if "lex skipped not lowercase" in ln][n0:]
    assert new and "WARN" in new[0] and new[0].endswith("lex skipped not lowercase 1"), new
    write_kd(lex.eyd, tertutup=("mana",))
    lex.eyd.reload()
    for x in wanted(lex.word):
        assert x == x.lower() or x == x[0].upper() + x[1:].lower(), x


# ---------- test mode (F11) ----------

def test_lex_path_empty_in_test_mode_without_override(lex):
    session = json.loads(lex.word.Run("SK_EYD_LexPathInfo"))
    assert session["path"] == str(lex.path) and session["testMode"] is True
    lex.word.Run("SK_EYD_SetLexPath", "")
    try:
        info = json.loads(lex.word.Run("SK_EYD_LexPathInfo"))
        assert info["path"] == "" and info["override"] is False
        lex.consent("")
        lex.word.Run("SK_EYD_EnsureConsent")
        assert setting(lex.word, "lexConsent") == "ya"
        assert lex.sync() == 0
        assert lex.word.Run("SK_EYD_LexRemoveOwned") == 0
        assert not lex.path.exists()
        assert not any(lex.path.parent.iterdir())
    finally:
        lex.word.Run("SK_EYD_SetLexPath", str(lex.path))
    # the autouse fixture compares the real file's sha256 with its value before the test


def test_consent_never_implicit_in_test_mode(lex, new_doc):
    id_doc(new_doc, ["Data dimana diolah."])
    lex.word.Run("SK_EYD_SetSetting", "lexConsent", '""')       # stored "", not set through the test hook
    lex.word.Run("SK_ClearLastAsk")
    run(lex.word, "eyd.check")
    assert lex.word.Run("SK_LastAsk") == ""
    assert setting(lex.word, "lexConsent") == ""
    assert not lex.path.exists()


# ---------- "Check spelling as you type" (panel 3, Q1) ----------

def test_consent_dialog_spell_box_unticked(lex):
    lex.word.Run("SK_EYD_SetFakeSpellAsYouType", False)
    lex.consent("")
    lex.word.Run("SK_EYD_EnsureConsent")
    assert lex.word.Run("SK_EYD_ConsentProbe") == "box=unticked;asked=1"
    ask = last_ask(lex.word)
    assert lang("msg.eyd.lexConsent") in ask and lang("msg.eyd.lexSpellOff") in ask
    assert lang("msg.eyd.lexSpellBox") == "Nyalakan pemeriksaan ejaan saat mengetik"
    off = lang("msg.eyd.lexSpellOff").lower()
    assert "tidak menampilkan garis bawah" in off
    assert "gelembung" in off and "panel" in off and "klik kanan" in off


def test_consent_dialog_no_box_when_spell_on(lex):
    lex.consent("")
    lex.word.Run("SK_EYD_EnsureConsent")
    assert lex.word.Run("SK_EYD_ConsentProbe") == "box=absent;asked=1"
    assert lang("msg.eyd.lexSpellOff") not in last_ask(lex.word)


REG_KEYS = (r"Software\Microsoft\Shared Tools\Proofing Tools\1.0\Office",
            r"Software\Microsoft\Office\16.0\Word\Options")
REG_BACKUP = Path(tempfile.gettempdir()) / "skripsikit-t26-reg-backup.json"


def _reg_snapshot():
    snap = {}
    for key in REG_KEYS:
        vals = {}
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
                i = 0
                while True:
                    try:
                        name, value, typ = winreg.EnumValue(k, i)
                    except OSError:
                        break
                    if isinstance(value, bytes):
                        value = {"hex": value.hex()}
                    vals[name] = [value, typ]
                    i += 1
        except FileNotFoundError:
            vals = None
        snap[key] = vals
    return snap


def _reg_restore(snap):
    now = _reg_snapshot()
    for key, vals in snap.items():
        if vals is None:
            continue
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_SET_VALUE) as k:
            for name in set(now.get(key) or {}) - set(vals):
                winreg.DeleteValue(k, name)
            for name, (value, typ) in vals.items():
                if (now.get(key) or {}).get(name) != [value, typ]:
                    if isinstance(value, dict):
                        value = bytes.fromhex(value["hex"])
                    winreg.SetValueEx(k, name, 0, typ, value)


def _winword_alive():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/NH"], capture_output=True,
                         text=True).stdout
    return "WINWORD.EXE" in out.upper()


@pytest.fixture
def registry_guard():
    """Spike 3 finding 3: changing a proofing option over COM writes the registry even when the value is
    put back. A crash-safe backup in %TEMP% holds the original; a backup left by a killed run is the
    original (it is restored at once when no Word runs, and is used as the snapshot otherwise)."""
    if REG_BACKUP.exists():
        snap = json.loads(REG_BACKUP.read_text(encoding="utf-8"))
        if not _winword_alive():
            _reg_restore(snap)
    else:
        snap = _reg_snapshot()
        REG_BACKUP.write_text(json.dumps(snap), encoding="utf-8")
    yield
    _reg_restore(snap)
    assert _reg_snapshot() == snap
    REG_BACKUP.unlink()


def test_spell_box_ticked_turns_option_on(lex, registry_guard):
    w = lex.word
    original = w.Options.CheckSpellingAsYouType
    try:
        w.Run("SK_EYD_SetFakeSpellAsYouType", False)
        lex.consent("")
        w.Run("SK_SetTestVerify", True)
        w.Run("SK_EYD_EnsureConsent")
        assert w.Run("SK_EYD_ConsentProbe") == "box=unticked;asked=1"
        assert w.Options.CheckSpellingAsYouType is True
        assert setting(w, "spellOffAsked") is False
        assert lex.path.exists()
    finally:
        w.Options.CheckSpellingAsYouType = original


def test_spell_box_untouched_leaves_option_off(lex):
    w = lex.word
    assert w.Options.CheckSpellingAsYouType is False             # the quiet session Word
    w.Run("SK_EYD_SetFakeSpellAsYouType", False)
    lex.consent("")
    w.Run("SK_EYD_EnsureConsent")
    assert w.Run("SK_EYD_ConsentProbe") == "box=unticked;asked=1"
    assert w.Options.CheckSpellingAsYouType is False
    assert setting(w, "lexConsent") == "ya"
    assert setting(w, "spellOffAsked") is True
    assert "analisa" in lex.lines()


def test_spell_no_is_remembered(lex, new_doc):
    w = lex.word
    id_doc(new_doc, ["Data dimana diolah."])
    w.Run("SK_EYD_SetFakeSpellAsYouType", False)
    lex.consent("")
    w.Run("SK_SetTestAnswer", False)
    w.Run("SK_EYD_EnsureConsent")
    assert w.Run("SK_EYD_ConsentProbe") == "box=unticked;asked=1"
    assert setting(w, "spellOffAsked") is True
    w.Run("SK_ClearLastAsk")
    run(w, "eyd.check")
    w.Run("SK_EYD_EnsureConsent")                              # the panel open of Task 31
    assert w.Run("SK_LastAsk") == ""
    lex.consent("")                                            # asked again (consent reset): no box now
    w.Run("SK_EYD_EnsureConsent")
    assert w.Run("SK_EYD_ConsentProbe") == "box=absent;asked=2"


# ---------- atomic write ----------

def test_sync_writes_via_temp_and_rename(lex):
    write_lex(lex.path, ["kataku"])
    old = lex.path.read_bytes()
    lex.consent("ya")
    lex.word.Run("SK_EYD_SetLexWriteHook", "append:tambahanku")
    added = lex.sync()
    hook = json.loads(lex.word.Run("SK_EYD_LexHookInfo"))
    assert hook["ran"] is True
    assert hook["seen"].encode("utf-16-le") == old                # the target was intact before the replace
    lines = lex.lines()
    assert lines[:2] == ["kataku", "tambahanku"]                  # the change made meanwhile is kept
    assert added == len(lines) - 2 and "analisa" in lines
    assert "tambahanku" not in lex.owned()
    assert sorted(p.name for p in lex.path.parent.iterdir()) == [lex.path.name]   # no temp file left


# ---------- the uninstall cleaner ----------

def clean(lexp, settings, before=None):
    args = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(CLEAN),
            "-LexPath", str(lexp), "-SettingsPath", str(settings)]
    assert REAL_LEX != Path(lexp)
    if before:
        args += ["-BeforeWrite", str(before)]
    return subprocess.run(args, capture_output=True, text=True, timeout=120)


def settings_file(path, owned, created):
    path.write_text(json.dumps({"enabled": True, "eyd": {"lexOwned": owned, "lexCreated": created}}),
                    encoding="utf-8")
    return path


def test_clean_script_removes_only_owned(tmp_path):
    lexp = tmp_path / "x.lex"
    write_lex(lexp, ["kataku", "analisa", "Analisa", "punyaku", "obyek"])
    s = settings_file(tmp_path / "settings.json", ["analisa", "Analisa", "obyek", "Obyek"], False)
    r = clean(lexp, s)
    assert r.returncode == 0, r.stderr
    assert read_lex(lexp) == (True, "\r\n", ["kataku", "punyaku"])


def test_clean_script_keeps_preexisting_identical_entry(lex):
    write_lex(lex.path, ["analisa"])
    lex.consent("ya")
    lex.sync()
    assert "analisa" not in lex.owned() and "Analisa" in lex.owned()
    settings = Path(lex.word.Run("SK_HomeDir")) / "settings.json"
    r = clean(lex.path, settings)
    assert r.returncode == 0, r.stderr
    assert read_lex(lex.path) == (True, "\r\n", ["analisa"])


def test_clean_script_deletes_file_only_if_created_and_empty(tmp_path):
    owned = ["analisa", "Analisa"]
    a = tmp_path / "a.lex"                                        # created by us, empty afterwards: deleted
    write_lex(a, owned)
    assert clean(a, settings_file(tmp_path / "a.json", owned, True)).returncode == 0
    assert not a.exists()
    b = tmp_path / "b.lex"                                        # created by us, a user line added: kept
    write_lex(b, owned + ["kataku"])
    assert clean(b, settings_file(tmp_path / "b.json", owned, True)).returncode == 0
    assert read_lex(b) == (True, "\r\n", ["kataku"])
    c = tmp_path / "c.lex"                                        # not ours, empty afterwards: BOM only
    write_lex(c, owned)
    assert clean(c, settings_file(tmp_path / "c.json", owned, False)).returncode == 0
    assert c.read_bytes() == BOM


def test_clean_script_preserves_bom_and_eol(tmp_path):
    owned = ["analisa", "Analisa"]
    for eol in ("\r\n", "\n"):
        p = tmp_path / f"x{len(eol)}.lex"
        write_lex(p, ["satu", "analisa", "dua", "Analisa", "tiga"], eol=eol)
        assert clean(p, settings_file(tmp_path / "s.json", owned, False)).returncode == 0
        raw = p.read_bytes()
        assert raw[:2] == BOM
        assert raw[2:].decode("utf-16-le") == eol.join(["satu", "dua", "tiga"]) + eol


def test_clean_script_rereads_before_write(tmp_path):
    lexp = tmp_path / "x.lex"
    write_lex(lexp, ["kataku", "analisa", "Analisa"])
    hook = tmp_path / "hook.ps1"
    hook.write_text(f"[IO.File]::AppendAllText('{lexp}', \"baruku`r`n\", [Text.Encoding]::Unicode)\r\n",
                    encoding="ascii")
    r = clean(lexp, settings_file(tmp_path / "s.json", ["analisa", "Analisa"], True), before=hook)
    assert r.returncode == 0, r.stderr
    assert read_lex(lexp) == (True, "\r\n", ["kataku", "baruku"])


def test_clean_script_leaves_no_temp_file(tmp_path):
    owned = ["analisa", "Analisa"]
    lexp = tmp_path / "x.lex"
    write_lex(lexp, ["kataku"] + owned)
    s = settings_file(tmp_path / "s.json", owned, False)
    assert clean(lexp, s).returncode == 0
    assert not list(tmp_path.glob("*.skclean*"))
    write_lex(lexp, ["kataku"] + owned)
    s = settings_file(tmp_path / "s.json", owned, False)           # the clean above emptied lexOwned
    old = lexp.read_bytes()
    os.chmod(lexp, stat.S_IREAD)                                   # the replace fails
    try:
        r = clean(lexp, s)
        assert r.returncode != 0
        assert lexp.read_bytes() == old
        assert not list(tmp_path.glob("*.skclean*"))
    finally:
        os.chmod(lexp, stat.S_IREAD | stat.S_IWRITE)


def test_clean_script_no_owned_entry_leaves_file_untouched(tmp_path):
    lexp = tmp_path / "x.lex"
    write_lex(lexp, ["kataku", "punyaku"], eol="\n")
    os.utime(lexp, (1_600_000_000, 1_600_000_000))
    before = (lexp.read_bytes(), lexp.stat().st_mtime_ns)
    r = clean(lexp, settings_file(tmp_path / "s.json", ["analisa", "Analisa"], True))
    assert r.returncode == 0, r.stderr
    assert (lexp.read_bytes(), lexp.stat().st_mtime_ns) == before
    assert sorted(p.name for p in tmp_path.iterdir()) == ["s.json", "x.lex"]
