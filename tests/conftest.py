import base64
import json
import gc
import os
import shutil
import sys
import time
from pathlib import Path

import pytest
import pythoncom
import winreg

ROOT = Path(__file__).resolve().parents[1]
DOTM = ROOT / "dist" / "SkripsiKit.dotm"
WD_DO_NOT_SAVE = 0
SEC_KEY = r"Software\Microsoft\Office\16.0\Word\Security"
PNG_1PX = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(ROOT / "tools"))
from killauto import kill_all_automation_word  # noqa: E402
from vbom import BACKUP, ensure_exited  # noqa: E402
from vbadialog import DialogWatchdog, StallGuard  # noqa: E402
from wordsession import LeftoverGuard, _alive, note_crash, note_guard_before_quit, start_word  # noqa: E402

_DOG = None
SESSION_WORD_STARTED = False
# A test whose COM calls into the session Word have not returned after this many seconds (slowest
# test about 20 s) is failed with what Word shows, and that Word is terminated and restarted: a
# blocked call no longer hangs the whole worker until its timeout (hang2-report.md).
_STALL = StallGuard(float(os.environ.get("SK_STALL_SECONDS", "150")))


_LEFTOVERS = None


def pytest_sessionstart(session):
    """Remember what exists now; at the end remove only what this session left behind (recovery
    files/registry entries of a crashed Word, WER restarts) - see tools/wordsession.py."""
    global _LEFTOVERS
    _LEFTOVERS = LeftoverGuard("pytest").__enter__()


@pytest.hookimpl(trylast=True)
def pytest_sessionfinish(session, exitstatus):
    if _LEFTOVERS is not None:
        _LEFTOVERS.cleanup()


def pytest_configure(config):
    config.addinivalue_line(
        "markers", "foreign_word: starts its own extra Word; runs before the session Word exists")


def pytest_collection_modifyitems(items):
    """Word.exe crashes (0xc0000005) in the long-lived session Word when another automation Word
    exits while it is alive (see harness-flake-report.md), so tests that start their own extra
    Word run first, before the lazily-created session `word` fixture."""
    first = [i for i in items if i.get_closest_marker("foreign_word")]
    items[:] = first + [i for i in items if i not in first]


@pytest.fixture
def no_session_word():
    assert not SESSION_WORD_STARTED, "foreign_word tests must run before the session Word starts"


def _vbom_value():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY) as k:
            return winreg.QueryValueEx(k, "AccessVBOM")[0]
    except OSError:
        return None


def _restore_vbom(old, pids):
    """A Word that lives across a build rewrites AccessVBOM when it exits; put the original back."""
    exited = ensure_exited(pids) if pids else True
    if os.environ.get("SK_PARALLEL"):   # tools/run_tests.py owns AccessVBOM for the whole run
        return
    if _vbom_value() != old:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY, 0, winreg.KEY_SET_VALUE) as k:
            if old is None:
                try:
                    winreg.DeleteValue(k, "AccessVBOM")
                except FileNotFoundError:
                    pass
            else:
                winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, old)
    if not exited:  # let tools/vbom.recover() repair it on the next build
        BACKUP.parent.mkdir(parents=True, exist_ok=True)
        BACKUP.write_text("absent" if old is None else str(old))
        print("WARNING: test Word did not exit; AccessVBOM backup written", file=sys.stderr)


def _try_run(w, macro, *args):
    try:
        return w.Run(macro, *args)
    except Exception:  # macro introduced by a later task
        return None


_QUIET_OPTIONS = {"CheckSpellingAsYouType": False,
                  "CheckGrammarAsYouType": False, "BackgroundSave": False, "SaveInterval": 0}
_OPT_SAVED = {}


_VIEW_SAVED = {}


def _quiet_word(w):
    """Switch off background work (proofing, background save, AutoRecover) that race with the
    scripted edits in the hidden session Word; originals are restored by _unquiet_word."""
    for name, val in _QUIET_OPTIONS.items():
        try:
            _OPT_SAVED[name] = getattr(w.Options, name)
            setattr(w.Options, name, val)
        except Exception:
            _OPT_SAVED.pop(name, None)
    # The owner's Word may be set to show field codes (Alt+F9, persisted as ShowFieldValues);
    # tests read field results, so show results here. The setting is app-wide for new windows.
    _VIEW_SAVED.clear()
    try:
        d = w.Documents.Add()
        _VIEW_SAVED["ShowFieldCodes"] = d.ActiveWindow.View.ShowFieldCodes
        d.ActiveWindow.View.ShowFieldCodes = False
        # Likewise "hidden text" shown (ShowHiddenText, persisted): with it on, a hidden Word answered
        # Range.Information(wdActiveEndPageNumber) with -1 after a page-number action (2026-11-27,
        # test_pagemarks::test_toggle_position_keeps_a_chapter_pattern) and read tracked text wrong.
        _VIEW_SAVED["ShowHiddenText"] = d.ActiveWindow.View.ShowHiddenText
        d.ActiveWindow.View.ShowHiddenText = False
        d.Close(WD_DO_NOT_SAVE)
    except Exception:
        _VIEW_SAVED.clear()


_UNLOADED = []


def _unload_third_party(w):
    """Third-party COM add-ins (e.g. a third-party typing add-in) and STARTUP templates (Mendeley) hook typing, proofing
    and document events of every Word instance, including a hidden automation one; they are the
    prime suspects for the random 0xc0000005 crashes. Unloading is per-process (nothing persisted)."""
    for ca in list(w.COMAddIns):
        try:
            if ca.Connect:
                ca.Connect = False
                _UNLOADED.append(("com", ca.ProgId))
        except Exception:
            pass
    for ad in list(w.AddIns):
        try:
            if ad.Installed and "STARTUP" in str(ad.Path).upper():
                ad.Installed = False
                _UNLOADED.append(("tpl", ad.Name))
        except Exception:
            pass


def _forget_addin(w, path):
    """AddIns.Add persists a registration per call; without this the list grew by one stale
    entry per test session (260 found). Also drops entries of earlier harness Words that crashed
    before their own teardown (same name, inside the pytest-of-<user> temp root)."""
    root = str(Path(path).parents[2]).lower()
    try:
        for i in range(w.AddIns.Count, 0, -1):
            ad = w.AddIns(i)
            if ad.Name == Path(path).name and str(ad.Path).lower().startswith(root):
                ad.Delete()
    except Exception:
        pass


def _unquiet_word(w):
    for name, val in _OPT_SAVED.items():
        try:
            setattr(w.Options, name, val)
        except Exception:
            pass
    if "ShowFieldCodes" in _VIEW_SAVED:
        try:
            d = w.Documents.Add()
            d.ActiveWindow.View.ShowFieldCodes = _VIEW_SAVED["ShowFieldCodes"]
            if "ShowHiddenText" in _VIEW_SAVED:
                d.ActiveWindow.View.ShowHiddenText = _VIEW_SAVED["ShowHiddenText"]
            d.Close(WD_DO_NOT_SAVE)
        except Exception:
            pass


RPC_DEAD = (-2147023174, -2147023170, -2147417848)  # RPC unavailable / call failed / disconnected


class _Session:
    """The one hidden session Word. Restarted (at most MAX_RESTARTS times) when it dies, so a
    crash fails the test that was running instead of every later test."""
    MAX_RESTARTS = 2

    def __init__(self, tmp_path_factory):
        self.tmp = tmp_path_factory
        self.app = None
        self.pids = set()
        self.guard = None
        self.vbom_before = None
        self.addin = None
        self.restarts = 0
        self.crashes = []

    def launch(self):
        global _DOG
        self.addin = self.tmp.mktemp("addin") / "SkripsiKit.dotm"
        shutil.copy2(DOTM, self.addin)          # never lock dist/SkripsiKit.dotm
        pythoncom.CoInitialize()
        self.vbom_before = _vbom_value()
        self.app, self.pids, self.guard = start_word()
        _DOG = DialogWatchdog(self.pids).start()
        w = self.app
        try:
            w.Visible = False
            w.DisplayAlerts = 0
            _quiet_word(w)
            _unload_third_party(w)
            home = self.tmp.mktemp("skhome")
            w.AddIns.Add(str(self.addin), True)
            _try_run(w, "SK_SetTestMode", True)
            _try_run(w, "SK_SetHome", str(home))
            # F11: every .lex write of the session goes to the temp home, never to Word's real file
            _try_run(w, "SK_EYD_SetLexPath", str(home / "lex.lex"))
            self.home = home
            w.Run("SK_ResetStartedFlag")
            w.Run("SK_Startup")
        except BaseException:
            _DOG.stop()
            raise

    def dead(self):
        if self.app is None:
            return False
        if self.guard is not None and (self.guard.crash or self.guard.exited.is_set()):
            return True
        if not all(_alive(p) for p in self.pids):
            return True
        if self.guard is None:  # unguarded: a crashed Word may linger in WER; ask it over COM
            try:
                self.app.Name
            except pythoncom.com_error as exc:
                return exc.hresult in RPC_DEAD
        return False

    def crash_text(self):
        if self.guard is not None and self.guard.crash:
            return self.guard.crash
        if _STALL.report:
            return "stalled: " + _STALL.report.splitlines()[0]
        return f"Word {sorted(self.pids)} exited unexpectedly"

    def restart_after_crash(self):
        desc = self.crash_text()
        self.crashes.append(desc)
        note_crash(desc)
        self.close(dead=True)
        if self.restarts >= self.MAX_RESTARTS:
            pytest.exit(f"session Word crashed {len(self.crashes)} times: " + " || ".join(self.crashes),
                        returncode=3)
        self.restarts += 1
        self.launch()

    def close(self, dead=False):
        if _DOG is not None:
            _DOG.stop()
        w, self.app = self.app, None
        try:
            if not dead:
                note_guard_before_quit(self.guard, self.pids)
                _unquiet_word(w)
                _forget_addin(w, self.addin)
                for d in list(w.Documents):
                    d.Close(WD_DO_NOT_SAVE)
                try:
                    w.NormalTemplate.Saved = True
                finally:
                    w.Quit(WD_DO_NOT_SAVE)
        finally:
            w = None
            gc.collect()
            _restore_vbom(self.vbom_before, self.pids)
            if self.guard is not None:
                self.guard.stop()


class WordProxy:
    """Stands in for the Word.Application of the session; follows it across a crash restart."""

    def __init__(self, session):
        object.__setattr__(self, "_session", session)

    def __getattr__(self, name):
        return getattr(self._session.app, name)

    def __setattr__(self, name, value):
        setattr(self._session.app, name, value)


_SESSION = None


@pytest.fixture(scope="session")
def word(tmp_path_factory):
    global SESSION_WORD_STARTED, _SESSION
    if not DOTM.exists():
        pytest.exit("dist/SkripsiKit.dotm missing - run: python tools/build.py")
    if not os.environ.get("SK_PARALLEL"):   # serial mode only: never sweep sibling workers' Words
        kill_all_automation_word()
    SESSION_WORD_STARTED = True
    _SESSION = _Session(tmp_path_factory)
    _SESSION.launch()
    yield WordProxy(_SESSION)
    sess, _SESSION = _SESSION, None
    sess.close(dead=sess.dead())
    if _DOG.messages:
        pytest.exit("VBA dialog: " + " || ".join(_DOG.messages), returncode=3)


def _live_on_unless_set(sess):
    """eyd.live is off by default since 2026-11-26 (owner: VBE7 crash risk). The suite was written with it on,
    and Word or several tests (re)write settings.json, so before each test eyd.live is set to true. Tests of
    the defaults or of live off write their own settings inside the test."""
    home = getattr(sess, "home", None)
    if home is None:
        return
    path = Path(home) / "settings.json"
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig")) if path.exists() else {}
    except (OSError, ValueError):
        return                                   # a test left a broken file on purpose: leave it
    if not isinstance(data, dict):
        return
    eyd = data.get("eyd")
    if isinstance(eyd, dict) and eyd.get("live") is True:
        return
    data["eyd"] = dict(eyd) if isinstance(eyd, dict) else {}
    data["eyd"]["live"] = True
    path.write_text(json.dumps(data), encoding="utf-8")
    _try_run(sess.app, "SK_ReloadSettings")


@pytest.fixture(autouse=True)
def _no_vba_dialog(request):
    if _SESSION is not None and _SESSION.dead():   # crashed during an earlier test: fresh Word
        _SESSION.restart_after_crash()
    if _SESSION is not None and _SESSION.app is not None:
        _STALL.arm(_SESSION.pids, request.node.nodeid)
        # a test's Ask / old-document answer (SK_SetTestAnswer False, SK_SetTestChoice) must not
        # leak into the next test: it cancelled the next styling action (test_keys after test_forms)
        _try_run(_SESSION.app, "SK_SetTestMode", True)
        _live_on_unless_set(_SESSION)
    yield
    _STALL.disarm()
    if _DOG is not None and _DOG.messages:
        pytest.exit("VBA dialog: " + " || ".join(_DOG.messages), returncode=3)


@pytest.hookimpl(hookwrapper=True)
def pytest_runtest_makereport(item, call):
    outcome = yield
    rep = outcome.get_result()
    if _STALL.report and _STALL.label == item.nodeid:
        msg = "SESSION WORD STALLED (terminated; the next test gets a fresh Word):\n" + _STALL.report
        _STALL.label = ""                           # report it once, on the phase that was blocked
        if rep.passed:
            rep.outcome = "failed"
            rep.longrepr = msg
        else:
            rep.sections.append(("SkripsiKit harness", msg))
        return
    if call.when == "call" and _SESSION is not None and _SESSION.dead():
        msg = ("SESSION WORD CRASHED during this test: " + _SESSION.crash_text() +
               " (the next test gets a fresh Word)")
        if rep.passed:
            rep.outcome = "failed"
            rep.longrepr = msg
        else:
            rep.sections.append(("SkripsiKit harness", msg))


def pytest_terminal_summary(terminalreporter):
    from wordsession import REPAIRS, CRASHED, GUARD_NOTES
    if REPAIRS or CRASHED:
        terminalreporter.write_line(f"word harness: {len(REPAIRS)} VBE7 DEP fault(s) repaired, "
                                    f"{len(CRASHED)} Word crash(es); details in build/word-harness.log")
    for note in GUARD_NOTES:
        terminalreporter.write_line(f"word harness: WARNING {note}")


@pytest.fixture
def new_doc(word):
    created = []

    def make(paragraphs=None):
        doc = word.Documents.Add()
        if paragraphs:
            doc.Content.Text = "\r".join(paragraphs)
        doc.Activate()
        created.append(doc)
        return doc

    yield make
    for d in created:
        try:
            d.Close(WD_DO_NOT_SAVE)
        except Exception:
            pass


def run(word, action):
    word.Run("SK_Run", action)
    return _try_run(word, "SK_LastMessage") or ""


def vba_documents(word, settle=3.0):
    """Documents as the add-in's VBA sees them. Word's internal copy of the add-in template (opened
    by every key rebind, R29) shows up only there, never in Python's word.Documents; Word drops it
    asynchronously once it is idle, so wait up to `settle` seconds for it to go."""
    deadline = time.monotonic() + settle
    while True:
        names = [n for n in word.Run("SK_DocumentNames").split("|") if n]
        if not any(n.lower().endswith("skripsikit.dotm") for n in names) or time.monotonic() > deadline:
            return names
        time.sleep(0.1)


def select_para(doc, index):
    doc.Paragraphs(index).Range.Select()


def cursor_in_para(doc, index):
    r = doc.Paragraphs(index).Range
    r.Collapse(1)
    r.Select()


def para_text(doc, index):
    return doc.Paragraphs(index).Range.Text.rstrip("\r")


def cm(value):
    return value * 28.3464567


def spelling_errors(rng):
    """Task 25: the texts of rng.SpellingErrors. Speller guard (Spike 3, house rule): asserts that rng is
    tagged id-ID, then skips when Word has no Indonesian proofing tools (Languages(1057).
    ActiveSpellingDictionary is Nothing) or when the add-in's guard says no (Task 26: SK_EYD_SpellAllowed
    follows SK_EYD_SetFakeProofing), all before the speller is called, so no 'proofing tools missing'
    dialog can appear."""
    assert rng.LanguageID == 1057, f"speller guard: LanguageID {rng.LanguageID}, not id-ID"
    app = rng.Application
    if app.Languages(1057).ActiveSpellingDictionary is None:
        pytest.skip("Word has no Indonesian proofing tools")
    if _try_run(app, "SK_EYD_SpellAllowed", 1057) is False:
        pytest.skip("the speller guard says no (SK_EYD_SetFakeProofing False)")
    errs = rng.SpellingErrors
    return [errs(i).Text for i in range(1, errs.Count + 1)]


def write_png(tmp_path):
    p = tmp_path / "px.png"
    p.write_bytes(PNG_1PX)
    return p


EYD_DATA = ROOT / "data" / "eyd"


class EydHelper:
    """Task 7: EYD data copied into <home>/eyd (lexicons included). check() calls the engine
    (SK_EYD_CheckText) and batch() (SK_EYD_CheckBatch) are Task 9; doc_check() (SK_EYD_CheckDoc) is Task 23."""

    def __init__(self, word, home):
        self.word = word
        self.dir = home             # <SK_HomeDir()>\eyd

    def reload(self):
        self.word.Run("SK_EYD_Reload")

    def info(self):
        import json
        return json.loads(self.word.Run("SK_EYD_DataInfo"))

    def check(self, text, zone="isi"):
        import json
        return json.loads(self.word.Run("SK_EYD_CheckText", text, zone) or "[]")

    def batch(self, texts, zone="isi", zones=None, alone=False):
        """One SK_EYD_CheckBatch call: a findings list per text (texts never hold a newline). The
        texts are paragraphs in order (one scan state, Task 13); zones = one zone per text (optional);
        alone = every text with a fresh scan state."""
        import json
        texts = list(texts)
        assert not any("\n" in t for t in texts)
        zs = "\n".join(zones) if zones else ""
        return json.loads(self.word.Run("SK_EYD_CheckBatch", "\n".join(texts), zone, zs, bool(alone)) or "[]")

    def doc_check(self):
        """SK_EYD_CheckDoc (Task 23) on the active document: {ms, complete, langOffer, skipped,
        findings}; finding mulai/panjang are story positions (story "m", "f<i>", "e<i>")."""
        import json
        return json.loads(self.word.Run("SK_EYD_CheckDoc"))


def _safe_test_eyd_dir(word, tmp_path_factory):
    """<SK_HomeDir()>\\eyd, but only when SK_HomeDir is the session's temp home. SK_SetHome runs via
    _try_run (errors swallowed): a failed redirect must never let the fixture delete the owner's real
    %APPDATA%\\SkripsiKit\\eyd."""
    import os
    home = Path(word.Run("SK_HomeDir")).resolve()
    base = tmp_path_factory.getbasetemp().resolve()
    if base not in home.parents:
        pytest.fail(f"eyd fixture: SK_HomeDir {home} is not under the test temp folder {base}; nothing deleted")
    appdata = os.environ.get("APPDATA")
    if appdata:
        real = Path(appdata).resolve()
        if home == real or real in home.parents:
            pytest.fail(f"eyd fixture: SK_HomeDir {home} is under %APPDATA%; nothing deleted")
    return home / "eyd"


@pytest.fixture
def eyd(word, tmp_path_factory):
    home = _safe_test_eyd_dir(word, tmp_path_factory)
    if home.exists():
        shutil.rmtree(home)
    home.mkdir(parents=True)
    for p in EYD_DATA.iterdir():
        if p.is_file():
            shutil.copy2(p, home / p.name)
    word.Run("SK_EYD_Reload")
    _try_run(word, "SK_EYD_SetLexPath", str(home / "test.lex"))   # F11: a .lex of its own, removed below
    yield EydHelper(word, home)
    _try_run(word, "SK_EYD_SetLexPath", str(home.parent / "lex.lex"))   # the session path again
    if _safe_test_eyd_dir(word, tmp_path_factory) == home:
        shutil.rmtree(home, ignore_errors=True)   # later tests see the embedded fallback again
    _try_run(word, "SK_EYD_Reload")
