import base64
import gc
import shutil
import sys
from pathlib import Path

import pytest
import pythoncom
import win32com.client
import winreg

ROOT = Path(__file__).resolve().parents[1]
DOTM = ROOT / "dist" / "SkripsiKit.dotm"
WD_DO_NOT_SAVE = 0
SEC_KEY = r"Software\Microsoft\Office\16.0\Word\Security"
PNG_1PX = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(ROOT / "tools"))
from killauto import kill_automation_word  # noqa: E402
from vbom import BACKUP, ensure_exited, started_pids, word_pids  # noqa: E402
from vbadialog import DialogWatchdog  # noqa: E402

_DOG = None
SESSION_WORD_STARTED = False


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


def _quiet_word(w):
    """Switch off background work (proofing, background save, AutoRecover) that race with the
    scripted edits in the hidden session Word; originals are restored by _unquiet_word."""
    for name, val in _QUIET_OPTIONS.items():
        try:
            _OPT_SAVED[name] = getattr(w.Options, name)
            setattr(w.Options, name, val)
        except Exception:
            _OPT_SAVED.pop(name, None)


_UNLOADED = []


def _unload_third_party(w):
    """Third-party COM add-ins (Grammarly) and STARTUP templates (Mendeley) hook typing, proofing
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
    entry per test session (260 found)."""
    try:
        for i in range(w.AddIns.Count, 0, -1):
            ad = w.AddIns(i)
            if str(ad.Path).lower() == str(Path(path).parent).lower() and ad.Name == Path(path).name:
                ad.Delete()
    except Exception:
        pass


def _unquiet_word(w):
    for name, val in _OPT_SAVED.items():
        try:
            setattr(w.Options, name, val)
        except Exception:
            pass


@pytest.fixture(scope="session")
def word(tmp_path_factory):
    if not DOTM.exists():
        pytest.exit("dist/SkripsiKit.dotm missing - run: python tools/build.py")
    kill_automation_word()
    global SESSION_WORD_STARTED
    SESSION_WORD_STARTED = True
    addin = tmp_path_factory.mktemp("addin") / "SkripsiKit.dotm"
    shutil.copy2(DOTM, addin)          # never lock dist/SkripsiKit.dotm
    pythoncom.CoInitialize()
    vbom_before = _vbom_value()
    before = word_pids()
    w = win32com.client.DispatchEx("Word.Application")
    pids = started_pids(w, before)
    global _DOG
    _DOG = DialogWatchdog(pids).start()
    try:
        w.Visible = False
        w.DisplayAlerts = 0
        _quiet_word(w)
        _unload_third_party(w)
        home = tmp_path_factory.mktemp("skhome")
        w.AddIns.Add(str(addin), True)
        _try_run(w, "SK_SetTestMode", True)
        _try_run(w, "SK_SetHome", str(home))
        w.Run("SK_ResetStartedFlag")
        w.Run("SK_Startup")
    except BaseException:
        _DOG.stop()
        raise
    yield w
    _DOG.stop()
    try:
        _unquiet_word(w)
        _forget_addin(w, addin)
        for d in list(w.Documents):
            d.Close(WD_DO_NOT_SAVE)
        try:
            w.NormalTemplate.Saved = True
        finally:
            w.Quit(WD_DO_NOT_SAVE)
    finally:
        w = None
        gc.collect()
        _restore_vbom(vbom_before, pids)
    if _DOG.messages:
        pytest.exit("VBA dialog: " + " || ".join(_DOG.messages), returncode=3)


@pytest.fixture(autouse=True)
def _no_vba_dialog():
    yield
    if _DOG is not None and _DOG.messages:
        pytest.exit("VBA dialog: " + " || ".join(_DOG.messages), returncode=3)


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


def write_png(tmp_path):
    p = tmp_path / "px.png"
    p.write_bytes(PNG_1PX)
    return p
