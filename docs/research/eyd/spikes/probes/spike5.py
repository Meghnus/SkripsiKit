"""EYD checker Spike 5 driver: behaviour of Range.NoProofing (questions 1-8 of Task 5). Findings, not product code.

    python docs/research/eyd/spikes/probes/spike5.py OUT_DIR [--only CASE[,CASE...]]

A full run takes about 7 minutes; under `timeout 590` run it in two parts (q4_open needs q4_prepare's files in the
same OUT_DIR):
    ... OUT_A --only q1_marks,q2_undo,q3_track,q8_saved,q6_find,q4_prepare,q4_open
    ... OUT_B --only q5_paste,q7_styles

Hidden private Words only (start_word = DispatchEx; pid from the window handle; no input is sent). Another agent's
hidden automation Word may run at the same time: it is never touched. The run refuses to start (and refuses to
write the test .lex) while a Word that is not ours has a visible window, because the owner's Word would read the
test .lex.

Cases (one per question; the session groups only save Word starts):
  q1_marks     an excluded word (.lex entry "analisa"/"Analisa") is marked; NoProofing on the word, the paragraph,
               the whole document; SpellingErrors read each time
  q2_undo      undo steps made by NoProofing, with and without Application.UndoRecord, and what the Undo control says
  q3_track     TrackRevisions on: formatting revision? Tracking paused around the change: none?
  q8_saved     doc.Saved after NoProofing
  q6_find      Range.Find with .NoProofing = True finds the marked runs (whole paragraph, one word, inside a word)
  q4_prepare   one document saved twice as .docx: before (control) and after (test) NoProofing (one word, whole
               paragraphs, 60 single words in justified text); plus a split-only control (test minus w:noProof)
  q4_open      the files opened in a fresh Word without SkripsiKit: text, Font.Underline, Font.Italic, Revisions,
               pages, PDF export rendered by fitz: line breaks, glyph positions and pixels compared
  q5_paste     Copy, then PasteAndFormat with keep source (16), merge (20), text only (22), into the same document
               and into another one (the clipboard is backed up and put back)
  q7_styles    the built dist/SkripsiKit.dotm loaded into the probe Word (STARTUP SkripsiKit unloaded first):
               SK_ApplySetup (EnsureStyles), SK_EnsureStylesActive, SK_Run heading.1/body.1/style.normal,
               SK Daftar Pustaka applied as modOutline does, native style re-apply, Font.Reset (Ctrl+Space)

The real .lex bytes are backed up (memory + crash backup in %TEMP%, restored first by the next run) and restored
byte for byte (sha256) after the q1 session. Word's speller (SpellingErrors) is only called on id-ID text after
Languages(1057).ActiveSpellingDictionary is checked (Spike 3: a language without proofing opens a modal dialog).
"Check spelling as you type" is switched on for the q1 session and put back. The registry values under
Word\\Options, Proofing Tools\\1.0\\Office, Word\\AddInLoadTimes and Word\\Data are put back to the snapshot;
Reading Locations slots that name a file of this run are put back; the whole HKCU Word key is diffed and reported.
The snapshot is also kept as a crash backup in %TEMP%:
  - at start, a crash backup of a killed run is applied only when no WINWORD runs (an orphan probe Word may still
    hold CheckSpellingAsYouType=True and write it back on exit); otherwise it is kept, logged, and the run stops;
  - at the end, the restore is skipped while a probe Word is still alive; results.json records that, the crash
    backup is kept and house check registry_restore_done is False.
--deadline (default 510 s) stops starting new cases and q7 actions, so Word close and the restore still finish
inside an outer `timeout 590` instead of being killed.
Exit 0 = the brief's pass criteria (questions 1, 4, 6 hold; question 3 no revision when paused) and house checks.
"""
from __future__ import annotations

import argparse
import atexit
import base64
import gc
import hashlib
import json
import os
import shutil
import sys
import tempfile
import time
import winreg
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[4]
for p in (ROOT / "tools", ROOT / "tools" / "videoqa", ROOT / "tests", HERE):
    sys.path.insert(0, str(p))

import pythoncom  # noqa: E402

from vbadialog import DialogWatchdog  # noqa: E402
from vbom import wait_exit, word_pids  # noqa: E402
from wordsession import LeftoverGuard, start_word  # noqa: E402

APPDATA = Path(os.environ["APPDATA"])
UPROOF = APPDATA / "Microsoft" / "UProof"
LEX = UPROOF / "ExcludeDictionaryID0421.lex"
NORMAL = APPDATA / "Microsoft" / "Templates" / "Normal.dotm"
SETTINGS = APPDATA / "SkripsiKit" / "settings.json"
DOTM = ROOT / "dist" / "SkripsiKit.dotm"
OURS: set = set()                                # pids of the probe Words started by this run
CRASH_BACKUP = Path(tempfile.gettempdir()) / "skripsikit-spike5-lex-backup.json"
WORD_KEY = r"Software\Microsoft\Office\16.0\Word"
REG_KEYS = [WORD_KEY + r"\Options", r"Software\Microsoft\Shared Tools\Proofing Tools\1.0\Office"]
VBOM_KEY = WORD_KEY + r"\Security"
# Word's own per-start bookkeeping, also put back to the snapshot (run 1: AddInLoadTimes and Data\Settings changed)
RESTORE_KEYS = REG_KEYS + [WORD_KEY + r"\AddInLoadTimes", WORD_KEY + r"\Data"]
READING = WORD_KEY + r"\Reading Locations"
ID_ID = 1057
UNDEF = 9999999                                   # wdUndefined (mixed)
WD_FORMAT_DOCX, WD_EXPORT_PDF = 16, 17
PASTE = {"keep_source": 16, "merge": 20, "text_only": 22}   # wdFormatOriginalFormatting / SurroundingWithEmphasis / PlainText
LEX_ENTRIES = ["analisa", "Analisa"]
MISSPELT = "xqzvbkt"
P1 = "Kata analisa ini perlu diganti."
P2 = "Peneliti melakukan analisa data pada bab empat."
P3 = f"Ini kata {MISSPELT} yang salah eja."
Q1_TEXT = "\r".join([P1, P2, P3])
OUT: list = [None]
PROGRESS: list = [None]


def note(msg: str):
    line = f"{time.strftime('%H:%M:%S')} {msg}"
    print(line, flush=True)
    if PROGRESS[0]:
        with open(PROGRESS[0], "a", encoding="utf-8") as f:
            f.write(line + "\n")


def ms_since(t: float) -> float:
    return round((time.perf_counter() - t) * 1000, 1)


def np_val(v) -> object:
    """Range.NoProofing as True / False / 'mixed'."""
    v = int(v)
    return "mixed" if v == UNDEF else bool(v)


def sha_bytes(b: bytes | None):
    return hashlib.sha256(b).hexdigest() if b is not None else None


def sha(p: Path):
    return sha_bytes(p.read_bytes()) if p.exists() else None


# ------------------------------------------------------------------ foreign Words
def foreign_visible() -> dict:
    """Words that are not ours and show a visible window (the owner's Word). Hidden automation Words of another
    agent are allowed: they are never touched."""
    import vq
    out = {}
    for pid in word_pids() - OURS:
        wins = vq.word_windows(pid)
        if wins:
            out[pid] = [t for _, _, t in wins][:3]
    return out


# ------------------------------------------------------------------ .lex backup / write / restore
class Lex:
    def __init__(self):
        self.recovered = None
        if CRASH_BACKUP.exists():
            m = json.loads(CRASH_BACKUP.read_text(encoding="utf-8"))
            if m["existed"]:
                LEX.write_bytes(base64.b64decode(m["b64"]))
            elif LEX.exists():
                LEX.unlink()
            self.recovered = {"from_crash_backup": True, "sha_ok": sha(LEX) == m["sha"]}
            CRASH_BACKUP.unlink()
        self.existed = LEX.exists()
        self.orig = LEX.read_bytes() if self.existed else None
        self.orig_sha = sha_bytes(self.orig)
        CRASH_BACKUP.write_text(json.dumps({"existed": self.existed, "sha": self.orig_sha,
                                            "b64": base64.b64encode(self.orig).decode() if self.existed else None}),
                                encoding="utf-8")
        self.restores: list = []
        atexit.register(self.final)

    def write(self, entries: list[str]) -> dict:
        fv = foreign_visible()
        if fv:
            raise SystemExit(f"visible foreign Word {fv}: test .lex not written")
        data = b"\xff\xfe" + "".join(e + "\r\n" for e in entries).encode("utf-16-le")
        LEX.write_bytes(data)
        return {"entries": entries, "bytes": len(data), "sha": sha_bytes(data)}

    def restore(self) -> bool:
        if self.existed:
            LEX.write_bytes(self.orig)
        elif LEX.exists():
            LEX.unlink()
        ok = sha(LEX) == self.orig_sha
        self.restores.append(ok)
        if not ok:
            raise SystemExit("LEX NOT RESTORED: sha mismatch (crash backup kept in %s)" % CRASH_BACKUP)
        return ok

    def final(self):
        if sha(LEX) != self.orig_sha:
            self.restore()
        if sha(LEX) == self.orig_sha and CRASH_BACKUP.exists():
            CRASH_BACKUP.unlink()


# ------------------------------------------------------------------ registry and house snapshots
def reg_raw(path: str) -> dict:
    out = {}
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
            for i in range(winreg.QueryInfoKey(k)[1]):
                n, v, t = winreg.EnumValue(k, i)
                out[n] = (v, t)
    except OSError:
        pass
    return out


def reg_tree(path: str) -> dict:
    """{subpath: {name: repr(value)}} for the whole key (diff only)."""
    out = {}

    def walk(p):
        out[p] = {n: (v.hex() if isinstance(v, bytes) else v) for n, (v, t) in reg_raw(p).items()}
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, p) as k:
                subs = [winreg.EnumKey(k, i) for i in range(winreg.QueryInfoKey(k)[0])]
        except OSError:
            subs = []
        for s in subs:
            walk(p + "\\" + s)
    walk(path)
    return out


def tree_diff(a: dict, b: dict) -> dict:
    d = {}
    for k in sorted(set(a) | set(b)):
        if k not in a:
            d[k] = "key added"
        elif k not in b:
            d[k] = "key removed"
        elif a[k] != b[k]:
            d[k] = {n: (str(a[k].get(n))[:80], str(b[k].get(n))[:80]) for n in set(a[k]) | set(b[k])
                    if a[k].get(n) != b[k].get(n)}
    return d


CRASH_REG = Path(tempfile.gettempdir()) / "skripsikit-spike5-reg-backup.json"


def reg_save(path: Path, raw: dict):
    path.write_text(json.dumps({k: {n: [t, "hex", v.hex()] if isinstance(v, bytes) else [t, "v", v]
                                    for n, (v, t) in vals.items()} for k, vals in raw.items()}), encoding="utf-8")


def reg_load(path: Path) -> dict:
    m = json.loads(path.read_text(encoding="utf-8"))
    return {k: {n: (bytes.fromhex(v) if kind == "hex" else v, t) for n, (t, kind, v) in vals.items()}
            for k, vals in m.items()}


def reg_restore(raw: dict) -> list[str]:
    actions = []
    for path, vals in raw.items():
        now = reg_raw(path)
        if now == vals:
            continue
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_SET_VALUE) as k:
            for n in now:
                if n not in vals:
                    winreg.DeleteValue(k, n)
                    actions.append(f"deleted {path} {n}")
            for n, (v, t) in vals.items():
                if now.get(n) != (v, t):
                    winreg.SetValueEx(k, n, 0, t, v)
                    actions.append(f"reset {path} {n}")
    return actions


def delete_tree(path: str):
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
        subs = [winreg.EnumKey(k, i) for i in range(winreg.QueryInfoKey(k)[0])]
    for s in subs:
        delete_tree(path + "\\" + s)
    winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)


def raw_tree(path: str) -> dict:
    """{subpath: {name: (value, type)}} for a key and its subkeys (for restoring)."""
    out = {path: reg_raw(path)}
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
            subs = [winreg.EnumKey(k, i) for i in range(winreg.QueryInfoKey(k)[0])]
    except OSError:
        subs = []
    for s in subs:
        out.update(raw_tree(path + "\\" + s))
    return out


def remove_own_keys(before: dict, raw_reading: dict, out_dir: Path) -> list[str]:
    """Word bookkeeping that names a file of this run is undone: new subkeys are deleted; a Reading Locations
    slot that Word reused for one of our files gets its earlier values back."""
    actions = []
    now = reg_tree(WORD_KEY)
    marker = str(out_dir).lower()

    def ours(k):
        vals = " ".join(str(v) for v in now[k].values()).lower()
        return marker in vals or marker.replace("\\", "/") in vals
    for k in sorted(set(now) - set(before), key=len, reverse=True):
        if ours(k):
            try:
                delete_tree(k)
                actions.append(f"deleted key {k}")
            except OSError as exc:
                actions.append(f"could not delete {k}: {exc}")
    for k, vals in raw_reading.items():
        if k in now and now[k] != before.get(k) and ours(k):
            actions += reg_restore({k: vals})
    rec = WORD_KEY + r"\Resiliency\DocumentRecovery"
    if rec not in before and rec in now and not [x for x in now if x.startswith(rec + "\\")] and not now[rec]:
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, rec)
            actions.append(f"deleted empty key {rec} (absent before the run)")
        except OSError as exc:
            actions.append(f"could not delete {rec}: {exc}")
    return actions


def vbom_present() -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, VBOM_KEY) as k:
            winreg.QueryValueEx(k, "AccessVBOM")
            return True
    except OSError:
        return False


def house_snapshot() -> dict:
    return {"normal": sha(NORMAL), "normal_mtime": NORMAL.stat().st_mtime if NORMAL.exists() else None,
            "settings": sha(SETTINGS),
            "uproof": {p.name: sha(p) for p in sorted(UPROOF.iterdir()) if p.is_file()} if UPROOF.exists() else {},
            "reg": {k: {n: (v.hex() if isinstance(v, bytes) else v) for n, (v, t) in reg_raw(k).items()}
                    for k in REG_KEYS},
            "addins_key": reg_tree(WORD_KEY + r"\Addins")}


# ------------------------------------------------------------------ clipboard backup
class Clip:
    """Clipboard formats that can be read as data are put back after the paste case; handle-only formats
    (bitmaps, metafiles) are listed as lost."""
    SKIP = {2, 3, 14}                             # CF_BITMAP, CF_METAFILEPICT, CF_ENHMETAFILE: handles
    OLE = ("Ole", "DataObject", "Object Descriptor", "Link Source", "Embed Source", "Native", "ObjectLink")

    def __init__(self):
        import win32clipboard as cb
        self.cb = cb
        self.items, self.lost = [], []
        cb.OpenClipboard()
        try:
            fmt = cb.EnumClipboardFormats(0)
            while fmt:
                try:
                    name = cb.GetClipboardFormatName(fmt) if fmt >= 0xC000 else ""
                except Exception:  # noqa: BLE001
                    name = ""
                if fmt in self.SKIP or any(x in name for x in self.OLE):
                    self.lost.append(fmt)
                else:
                    try:
                        data = cb.GetClipboardData(fmt)
                        if isinstance(data, (bytes, str)):
                            self.items.append((fmt, data))
                        else:
                            self.lost.append(fmt)
                    except Exception:  # noqa: BLE001
                        self.lost.append(fmt)
                fmt = cb.EnumClipboardFormats(fmt)
        finally:
            cb.CloseClipboard()

    def restore(self) -> dict:
        cb = self.cb
        put, failed = [], []
        for _ in range(10):
            try:
                cb.OpenClipboard()
                break
            except Exception:  # noqa: BLE001
                time.sleep(0.2)
        try:
            cb.EmptyClipboard()
            for fmt, data in self.items:
                try:
                    cb.SetClipboardData(fmt, data)
                    put.append(fmt)
                except Exception:  # noqa: BLE001
                    failed.append(fmt)
        finally:
            cb.CloseClipboard()
        return {"formats_before": [f for f, _ in self.items] + self.lost, "restored": put, "failed": failed,
                "lost_handle_formats": self.lost}


# ------------------------------------------------------------------ Word session
class Session:
    """Two phases: __init__ only starts Word (nothing to undo yet); setup() changes options and loads the add-in.
    run_session calls setup() inside its try, so close() puts the options back even when setup fails half way."""

    def __init__(self, label: str):
        note(f"  start Word ({label})")
        self.t0 = time.perf_counter()
        self.opt_old: dict = {}
        self.addin = None
        pythoncom.CoInitialize()
        self.w, self.pids, self.guard = start_word()
        OURS.update(self.pids)
        self.info = {"label": label, "pids": sorted(self.pids)}
        self.dog = DialogWatchdog(self.pids).start()

    def setup(self, addin: Path | None = None, autospell: bool = True):
        w = self.w
        w.Visible = False
        w.DisplayAlerts = 0
        self.info["unloaded"] = []
        for ad in list(w.AddIns):
            try:
                if ad.Installed and "STARTUP" in str(ad.Path).upper():
                    ad.Installed = False
                    self.info["unloaded"].append(str(ad.Name))
            except Exception:  # noqa: BLE001
                pass
        found = {"CheckSpellingAsYouType": bool(w.Options.CheckSpellingAsYouType)}
        self.info["options_found"] = dict(found)
        self.info["word"] = f"{w.Version}.{w.Build}"
        if autospell:                             # only the session that reads marks needs it
            self.opt_old = found                  # recorded BEFORE the change, so close() always puts it back
            w.Options.CheckSpellingAsYouType = True
        lg = w.Languages(ID_ID)
        d = lg.ActiveSpellingDictionary
        self.speller_id = d is not None
        self.info["id_speller"] = None if d is None else str(d.Name)
        if addin is not None:
            self.addin = addin                    # set before AddIns.Add, so close() deletes the registration
            w.AddIns.Add(str(addin), True)
            home = addin.parent / "skhome"
            home.mkdir(exist_ok=True)
            for m, args in (("SK_SetTestMode", (True,)), ("SK_SetHome", (str(home),)), ("SK_ResetStartedFlag", ()),
                            ("SK_Startup", ())):
                w.Run(m, *args)
            self.info["addin"] = str(addin)
        self.info["start_ms"] = ms_since(self.t0)

    def close(self) -> dict:
        note("  close Word")
        w = self.w
        restored = {}
        try:
            for n, v in self.opt_old.items():
                setattr(w.Options, n, v)
                restored[n] = bool(getattr(w.Options, n)) == v
        except Exception as exc:  # noqa: BLE001
            restored["error"] = str(exc)
        self.info["options_restored"] = restored
        try:
            for d in list(w.Documents):
                d.Close(0)
            if self.addin is not None:            # AddIns.Add persists a registration: drop it (conftest)
                for i in range(w.AddIns.Count, 0, -1):
                    ad = w.AddIns(i)
                    if str(Path(str(ad.Path)) / str(ad.Name)).lower() == str(self.addin).lower():
                        ad.Delete()
                        self.info["addin_deleted"] = True
            w.NormalTemplate.Saved = True
        except Exception as exc:  # noqa: BLE001
            self.info["close_error"] = str(exc)
        try:
            w.Quit(0)
        except Exception as exc:  # noqa: BLE001
            self.info["quit_error"] = str(exc)
        self.w = w = None
        gc.collect()
        self.info["exited"] = wait_exit(self.pids, 60000)
        note(f"  Word exited={self.info['exited']}")
        self.dog.stop()
        if self.guard is not None:
            self.guard.stop()
        if self.dog.messages:
            self.info["dialogs"] = list(self.dog.messages)
        return self.info


def make_doc(w, text: str):
    doc = w.Documents.Add()
    doc.Content.Text = text
    rng = doc.Content
    rng.LanguageID = ID_ID
    rng.NoProofing = False
    try:
        rng.LanguageDetected = True               # no re-detection (Malay) during the probe
    except Exception:  # noqa: BLE001
        pass
    return doc


def find_text(doc, text: str, start: int = 0, case: bool = True):
    r = doc.Range(start, doc.Content.End)
    f = r.Find
    f.ClearFormatting()
    f.Text = text
    f.MatchCase = case
    f.Forward = True
    f.Wrap = 0
    f.Format = False
    return r if f.Execute() else None


def errors(s: Session, doc, recheck: bool = False) -> list[str]:
    if not s.speller_id:
        raise RuntimeError("no id-ID speller: SpellingErrors not called (Spike 3 dialog rule)")
    if recheck:
        doc.SpellingChecked = False
    return [e.Text for e in doc.Content.SpellingErrors]


def save_docx(doc, path: Path):
    doc.SaveAs2(FileName=str(path), FileFormat=WD_FORMAT_DOCX, AddToRecentFiles=False)


# ------------------------------------------------------------------ q1 / q2 / q3 / q8 / q6 / q4 prepare
def q1_marks(s: Session) -> dict:
    res: dict = {}
    doc = make_doc(s.w, Q1_TEXT)
    steps = []

    def step(name):
        e1 = errors(s, doc)
        e2 = errors(s, doc, recheck=True)
        steps.append({"step": name, "errors": e1, "errors_after_recheck": e2,
                      "analisa_marked": sum(x.lower() == "analisa" for x in e2), "count": len(e2)})
    step("baseline")
    w1 = find_text(doc, "analisa")
    w1.NoProofing = True
    res["word_range"] = [w1.Start, w1.End, w1.Text]
    step("word_P1_noproofing")
    doc.Paragraphs(2).Range.NoProofing = True
    step("paragraph_P2_noproofing")
    doc.Content.NoProofing = True
    step("whole_document_noproofing")
    res["content_noproofing"] = np_val(doc.Content.NoProofing)
    doc.Content.NoProofing = False
    step("whole_document_back_to_false")
    res["steps"] = steps
    doc.Close(0)
    b = steps[0]
    res["pass"] = (b["analisa_marked"] == 2 and steps[1]["analisa_marked"] == 1 and steps[2]["analisa_marked"] == 0
                   and steps[3]["count"] == 0 and steps[4]["analisa_marked"] == 2)
    return res


def undo_label(w) -> dict:
    """The legacy Undo control (Id 128) on CommandBars("Standard") shows the newest undo step's name; its List
    holds the step names. CommandBars.FindControl(Id=128) returns a different control in Word 2021."""
    out = {}
    try:
        for c in w.CommandBars("Standard").Controls:
            if c.Id == 128:
                out["caption"] = str(c.Caption)
                n = int(c.ListCount)
                out["list"] = [str(c.List(i)) for i in range(1, min(n, 5) + 1)]
                out["list_count"] = n
                break
    except Exception as exc:  # noqa: BLE001
        out["error"] = str(exc)[:160]
    return out


def undo_steps(doc, limit: int = 6) -> int:
    n = 0
    while n < limit and doc.Undo(1):
        n += 1
    return n


def q2_undo(s: Session) -> dict:
    w = s.w
    res: dict = {}
    # a) plain: one NoProofing set
    doc = make_doc(w, Q1_TEXT)
    doc.Activate()
    doc.UndoClear()
    find_text(doc, "analisa").NoProofing = True
    res["plain_label"] = undo_label(w)
    a = find_text(doc, "analisa")
    res["plain_before_undo"] = np_val(a.NoProofing)
    res["plain_undo_returns"] = bool(doc.Undo(1))
    res["plain_after_undo"] = np_val(find_text(doc, "analisa").NoProofing)
    res["plain_more_undo_steps"] = undo_steps(doc)
    doc.Close(0)
    # b) two ranges without a custom record: how many steps?
    doc = make_doc(w, Q1_TEXT)
    doc.Activate()
    doc.UndoClear()
    doc.Range(0, 0).InsertBefore("Awal. ")        # an earlier edit that must survive the undo of the marks
    find_text(doc, "analisa").NoProofing = True
    doc.Paragraphs(2).Range.NoProofing = True
    res["two_sets_steps"] = undo_steps(doc)
    res["two_sets_text_kept_after_all_undo"] = doc.Paragraphs(1).Range.Text.startswith("Awal. ")
    doc.Close(0)
    # c) the two sets inside UndoRecord
    doc = make_doc(w, Q1_TEXT)
    doc.Activate()
    doc.UndoClear()
    doc.Range(0, 0).InsertBefore("Awal. ")
    ur = w.UndoRecord
    ur.StartCustomRecord("SkripsiKit: Abaikan")
    res["custom_recording"] = bool(ur.IsRecordingCustomRecord)
    res["custom_name_while_recording"] = str(ur.CustomRecordName)
    find_text(doc, "analisa").NoProofing = True
    doc.Paragraphs(2).Range.NoProofing = True
    ur.EndCustomRecord()
    res["custom_label"] = undo_label(w)
    res["custom_undo_returns"] = bool(doc.Undo(1))
    res["custom_after_one_undo"] = {"word": np_val(find_text(doc, "analisa").NoProofing),
                                    "p2": np_val(doc.Paragraphs(2).Range.NoProofing),
                                    "earlier_edit_kept": doc.Paragraphs(1).Range.Text.startswith("Awal. ")}
    res["custom_more_undo_steps"] = undo_steps(doc)
    doc.Close(0)
    return res


def revs(doc) -> list:
    out = []
    for r in doc.Revisions:
        row = {"type": int(r.Type), "text": str(r.Range.Text)[:40]}
        try:
            row["format"] = str(r.FormatDescription)[:120]
        except Exception:  # noqa: BLE001
            pass
        out.append(row)
    return out


def q3_track(s: Session) -> dict:
    w = s.w
    res: dict = {}
    for mode in ("tracked", "paused", "custom_record_paused"):
        doc = make_doc(w, Q1_TEXT)
        doc.Activate()
        doc.TrackRevisions = True
        try:
            res.setdefault("track_formatting_default", bool(doc.TrackFormatting))
        except Exception as exc:  # noqa: BLE001
            res["track_formatting_default"] = f"error: {exc}"
        row: dict = {"revisions_before": doc.Revisions.Count}
        if mode == "custom_record_paused":
            w.UndoRecord.StartCustomRecord("SkripsiKit: Abaikan")
        if mode != "tracked":
            doc.TrackRevisions = False
        find_text(doc, "analisa").NoProofing = True
        doc.Paragraphs(2).Range.NoProofing = True
        if mode != "tracked":
            doc.TrackRevisions = True
        if mode == "custom_record_paused":
            w.UndoRecord.EndCustomRecord()
        row["revisions"] = revs(doc)
        row["count"] = doc.Revisions.Count
        row["track_on_after"] = bool(doc.TrackRevisions)
        row["noproofing_word"] = np_val(find_text(doc, "analisa").NoProofing)
        if mode == "custom_record_paused":
            row["undo_one"] = bool(doc.Undo(1))
            row["after_undo"] = {"word": np_val(find_text(doc, "analisa").NoProofing),
                                 "track_on": bool(doc.TrackRevisions), "count": doc.Revisions.Count}
        doc.TrackRevisions = False
        doc.Close(0)
        res[mode] = row
    # TrackFormatting off (a user setting): does a tracked change still make a revision?
    doc = make_doc(w, Q1_TEXT)
    doc.TrackRevisions = True
    try:
        doc.TrackFormatting = False
        find_text(doc, "analisa").NoProofing = True
        res["tracked_with_trackformatting_off"] = {"count": doc.Revisions.Count, "revisions": revs(doc)}
    except Exception as exc:  # noqa: BLE001
        res["tracked_with_trackformatting_off"] = f"error: {exc}"
    doc.TrackRevisions = False
    doc.Close(0)
    res["pass_paused_no_revision"] = res["paused"]["count"] == 0 and res["custom_record_paused"]["count"] == 0
    return res


def q8_saved(s: Session, out: Path) -> dict:
    w = s.w
    res: dict = {}
    doc = make_doc(w, Q1_TEXT)
    save_docx(doc, out / "q8.docx")
    res["after_save"] = bool(doc.Saved)
    find_text(doc, "analisa").NoProofing = False   # same value as before
    res["after_set_false_on_false"] = bool(doc.Saved)
    doc.Saved = True
    find_text(doc, "analisa").NoProofing = True
    res["after_set_true"] = bool(doc.Saved)
    doc.Undo(1)
    res["after_undo"] = bool(doc.Saved)
    doc.Saved = True
    w.UndoRecord.StartCustomRecord("SkripsiKit: Abaikan")
    find_text(doc, "analisa").NoProofing = True
    w.UndoRecord.EndCustomRecord()
    res["after_set_true_in_custom_record"] = bool(doc.Saved)
    doc.Close(0)
    return res


def found_runs(doc, rng=None) -> list:
    r = rng if rng is not None else doc.Content
    start_end = (r.Start, r.End)
    r = doc.Range(*start_end)
    f = r.Find
    f.ClearFormatting()
    f.Text = ""
    f.Replacement.Text = ""
    f.Format = True
    f.NoProofing = True
    f.Forward = True
    f.Wrap = 0
    out = []
    while f.Execute() and len(out) < 50:
        if r.End > start_end[1] or (out and r.Start == out[-1][0]):
            break
        out.append([r.Start, r.End, str(r.Text)])
        r.Collapse(0)
        if r.End >= start_end[1]:
            break
    return out


def q6_find(s: Session) -> dict:
    w = s.w
    res: dict = {}
    doc = make_doc(w, "\r".join([P1, P2, P3, "Paragraf kontrol tanpa tanda."]))
    a = find_text(doc, "analisa")                 # one word in P1
    a.NoProofing = True
    p2 = doc.Paragraphs(2).Range                  # whole P2 (with its paragraph mark)
    p2.NoProofing = True
    x = find_text(doc, MISSPELT)
    inner = doc.Range(x.Start + 2, x.Start + 5)   # part of a word in P3
    inner.NoProofing = True
    expected = [[a.Start, a.End], [p2.Start, p2.End], [inner.Start, inner.End]]
    runs = found_runs(doc)
    res["expected"] = expected
    res["found"] = runs
    res["exact"] = [r[:2] for r in runs] == expected
    # NoProofing=True on two adjacent runs: one hit or two?
    doc2 = make_doc(w, P1)
    r1 = find_text(doc2, "Kata")
    r1.NoProofing = True
    r2 = find_text(doc2, "analisa")
    doc2.Range(r1.End, r2.End).NoProofing = True
    res["adjacent_found"] = found_runs(doc2)
    # Find inside a sub-range only
    res["found_in_P2_only"] = found_runs(doc, doc.Paragraphs(2).Range)     # search range == the marked run
    res["found_in_P2_without_mark"] = found_runs(doc, doc.Range(p2.Start, p2.End - 1))
    res["found_in_P1_to_P2"] = found_runs(doc, doc.Range(doc.Paragraphs(1).Range.Start, p2.End))
    res["found_in_P2_to_P3"] = found_runs(doc, doc.Range(p2.Start, doc.Paragraphs(3).Range.End))
    res["found_in_P3_only"] = found_runs(doc, doc.Paragraphs(3).Range)     # run strictly inside the range
    res["found_in_word_only"] = found_runs(doc, doc.Range(a.Start, a.End))
    # Find.NoProofing = False (unmarked text)
    r = doc.Content
    f = r.Find
    f.ClearFormatting()
    f.Text = ""
    f.Format = True
    f.NoProofing = False
    f.Forward = True
    f.Wrap = 0
    res["find_false_first"] = [r.Start, r.End, str(r.Text)[:40]] if f.Execute() else None
    doc.Close(0)
    doc2.Close(0)
    res["pass"] = res["exact"]
    return res


LONG = ("Penelitian ini menggunakan pendekatan kualitatif dengan metode studi kasus pada sekolah dasar di Kota "
        "Bandung. Data dikumpulkan melalui wawancara mendalam, observasi partisipatif, dan analisa dokumen yang "
        "relevan dengan fokus penelitian. Peneliti melakukan analisa secara bertahap mulai dari reduksi data, "
        "penyajian data, hingga penarikan kesimpulan yang dapat dipertanggungjawabkan. Keabsahan data diuji "
        "dengan triangulasi sumber, triangulasi teknik, dan pemeriksaan sejawat agar temuan tidak bias. ")
MARK_WORDS = ["analisa", "kualitatif", "wawancara", "reduksi", "triangulasi", "sejawat", "Bandung", "observasi"]


def q4_prepare(s: Session, out: Path) -> dict:
    """One document saved before (control) and after (test) NoProofing: short lines with one marked word, a
    marked paragraph, an underlined/italic control line, and three justified paragraphs with many single marked
    words (justification is where a run split could move a line break)."""
    w = s.w
    w.Options.CheckSpellingAsYouType = False      # background marking slows every COM call on this page
    body = Q1_TEXT + "\r" + "Kalimat bergaris bawah dan miring untuk pembanding." + "\r" + "\r".join([LONG * 2] * 3)
    doc = make_doc(w, body)
    u = find_text(doc, "bergaris bawah")
    u.Font.Underline = 1
    find_text(doc, "miring").Font.Italic = True
    for i in range(5, doc.Paragraphs.Count + 1):
        doc.Paragraphs(i).Alignment = 3          # wdAlignParagraphJustify
    save_docx(doc, out / "q4-control.docx")
    find_text(doc, "analisa").NoProofing = True
    doc.Paragraphs(2).Range.NoProofing = True
    doc.Paragraphs(4).Range.NoProofing = True
    n = 0
    start = doc.Paragraphs(5).Range.Start
    for wd in MARK_WORDS:                         # every occurrence in the justified paragraphs
        r = doc.Range(start, doc.Content.End)
        f = r.Find
        f.ClearFormatting()
        f.Text = wd
        f.MatchCase = True
        f.MatchWholeWord = True
        f.Forward = True
        f.Wrap = 0
        f.Format = False
        while f.Execute() and n < 400:
            r.NoProofing = True
            n += 1
            r.Collapse(0)
    save_docx(doc, out / "q4-test.docx")
    doc.Close(0)
    # Split-only control: the test file with every w:noProof removed. Its runs are split exactly where the test
    # file's are, but no run carries NoProofing (no invisible property splits a run on its own: Font.Hidden=False,
    # Color=auto, Highlight=none, the same LanguageID, Spacing=0 and Position=0 all saved as one run).
    with zipfile.ZipFile(out / "q4-test.docx") as zin, zipfile.ZipFile(out / "q4-split.docx", "w",
                                                                         zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = data.replace(b"<w:noProof/>", b"")
            zout.writestr(item, data)
    res = {"marked_single_words_in_justified": n}
    for name in ("q4-control.docx", "q4-test.docx", "q4-split.docx"):
        with zipfile.ZipFile(out / name) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        res[name] = {"noProof_tags": xml.count("<w:noProof/>") + xml.count("<w:noProof "), "bytes": len(xml)}
    return res


# ------------------------------------------------------------------ q4 open in a fresh Word
def pdf_layout(path: Path, png_stem: Path) -> dict:
    import fitz
    pages, lines, chars = [], [], []
    with fitz.open(str(path)) as pd:
        for pg in pd:
            pix = pg.get_pixmap(dpi=110)
            pages.append(pix.samples)
            pix.save(str(png_stem) + f"-p{pg.number + 1}.png")
            for blk in pg.get_text("rawdict")["blocks"]:
                for ln in blk.get("lines", []):
                    t = "".join(c["c"] for sp in ln["spans"] for c in sp["chars"])
                    lines.append([pg.number + 1, t])
                    chars += [(pg.number + 1, c["c"], c["origin"][0], c["origin"][1])
                              for sp in ln["spans"] for c in sp["chars"]]
    return {"pages": pages, "lines": lines, "chars": chars, "w": pix.width}


def q4_open(s: Session, out: Path) -> dict:
    w = s.w
    res: dict = {"word_addins_installed": [str(a.Name) for a in w.AddIns if a.Installed]}
    seen = {}
    for name in ("q4-control.docx", "q4-test.docx", "q4-split.docx"):
        doc = w.Documents.Open(FileName=str(out / name), ConfirmConversions=False, ReadOnly=True,
                               AddToRecentFiles=False)
        row = {"text": str(doc.Content.Text), "underline": [], "italic": [],
               "revisions": doc.Revisions.Count, "noproofing": np_val(doc.Content.NoProofing),
               "attached_template": str(doc.AttachedTemplate.Name),
               "pages_word": int(doc.ComputeStatistics(2))}
        for i in range(1, doc.Paragraphs.Count + 1):   # per word in the short lines, per paragraph after
            pr = doc.Paragraphs(i).Range
            if i <= 4:
                for wd in pr.Words:
                    row["underline"].append([str(wd.Text), int(wd.Font.Underline)])
                    row["italic"].append(int(wd.Font.Italic))
            else:
                row["underline"].append([i, int(pr.Font.Underline)])
                row["italic"].append(int(pr.Font.Italic))
        if s.speller_id:
            row["spelling_errors"] = errors(s, doc, recheck=True)
        pdf = out / name.replace(".docx", ".pdf")
        doc.ExportAsFixedFormat(OutputFileName=str(pdf), ExportFormat=WD_EXPORT_PDF, OpenAfterExport=False)
        doc.Close(0)
        row["pdf"] = pdf_layout(pdf, out / pdf.stem)
        seen[name] = row
    res["files"] = {k: {kk: vv for kk, vv in v.items() if kk not in ("underline", "italic", "text", "pdf")}
                    for k, v in seen.items()}
    res["control_vs_test"] = compare(seen["q4-control.docx"], seen["q4-test.docx"])
    res["split_vs_test"] = compare(seen["q4-split.docx"], seen["q4-test.docx"])
    res["control_vs_split"] = compare(seen["q4-control.docx"], seen["q4-split.docx"])
    ct = res["control_vs_test"]
    # "Visually unchanged": same text, underline, italics, no revisions, same pages and line breaks, same glyphs,
    # and no glyph moved by 0.5 pt or more (two thirds of a screen pixel at 96 dpi, 100 %). Pixel identity of the
    # PDF render is recorded but not required: a run boundary alone moves glyphs by a fraction of a point.
    ct["visually_same"] = (all(ct[k] for k in ("same_text", "same_underline", "same_italic", "same_revisions",
                                               "same_page_count", "same_line_breaks", "same_glyph_sequence"))
                           and ct.get("max_glyph_shift_pt", {}).get("x", 9) < 0.5
                           and ct.get("max_glyph_shift_pt", {}).get("y", 9) < 0.5)
    res["shift_caused_by_run_split_only"] = res["split_vs_test"]["same_pdf_pixels"]
    res["pass"] = ct["visually_same"]
    return res


def compare(c: dict, t: dict) -> dict:
    cp, tp = c["pdf"], t["pdf"]
    res = {"same_text": c["text"] == t["text"], "same_underline": c["underline"] == t["underline"],
           "same_italic": c["italic"] == t["italic"], "same_revisions": c["revisions"] == t["revisions"] == 0,
           "same_page_count": len(cp["pages"]) == len(tp["pages"]) and c["pages_word"] == t["pages_word"],
           "same_line_breaks": cp["lines"] == tp["lines"], "line_count": len(cp["lines"])}
    same_glyphs = [(a[0], a[1]) for a in cp["chars"]] == [(b[0], b[1]) for b in tp["chars"]]
    res["same_glyph_sequence"] = same_glyphs
    if same_glyphs:
        dx = [abs(a[2] - b[2]) for a, b in zip(cp["chars"], tp["chars"])]
        dy = [abs(a[3] - b[3]) for a, b in zip(cp["chars"], tp["chars"])]
        res["max_glyph_shift_pt"] = {"x": round(max(dx), 3), "y": round(max(dy), 3), "glyphs": len(dx),
                                     "glyphs_moved_over_0.01pt": sum(d > 0.01 for d in dx)}
    pix = []
    for pa, pb in zip(cp["pages"], tp["pages"]):
        pix.append(sum(1 for i in range(0, len(pa), 3) if pa[i:i + 3] != pb[i:i + 3]))
    res["pixels_differing_per_page"] = pix
    res["same_pdf_pixels"] = all(x == 0 for x in pix) and len(cp["pages"]) == len(tp["pages"])
    return res


# ------------------------------------------------------------------ q5 paste
def q5_paste(s: Session) -> dict:
    w = s.w
    res: dict = {}
    clip = Clip()
    try:
        src = make_doc(w, Q1_TEXT)
        find_text(src, "analisa").NoProofing = True       # P1: one word marked
        src.Paragraphs(2).Range.NoProofing = True         # P2: whole paragraph marked
        dst = make_doc(w, "Paragraf tujuan pertama.\rParagraf tujuan kedua.")
        for mode, code in PASTE.items():
            for target in ("other_doc", "same_doc"):
                for what in ("word_in_sentence", "whole_paragraph"):
                    s_rng = src.Paragraphs(1).Range if what == "word_in_sentence" else src.Paragraphs(2).Range
                    s_rng.Copy()
                    d = dst if target == "other_doc" else src
                    pos = d.Paragraphs(d.Paragraphs.Count).Range.End - 1   # before the last paragraph mark
                    before = d.Content.End
                    r = d.Range(pos, pos)
                    r.PasteAndFormat(code)
                    ins = d.Range(pos, pos + (d.Content.End - before))
                    word = "analisa" if what == "word_in_sentence" else "Peneliti"
                    hit = find_text(d, word, start=pos)
                    row = {"inserted": str(ins.Text)[:60], "inserted_noproofing": np_val(ins.NoProofing),
                           "marked_part_noproofing": np_val(hit.NoProofing) if hit is not None else None}
                    if what == "word_in_sentence" and hit is not None:
                        k = find_text(d, "Kata", start=pos)
                        row["unmarked_part_noproofing"] = np_val(k.NoProofing) if k is not None else None
                    res[f"{mode}/{target}/{what}"] = row
                    ins.Delete()
        src.Close(0)
        dst.Close(0)
    finally:
        res["clipboard"] = clip.restore()
    return res


# ------------------------------------------------------------------ q7 styles with SkripsiKit loaded
Q7_P = ["Analisa data penelitian lapangan",
        "Bagian ini memuat analisa singkat tentang hasil yang diperoleh dari lapangan oleh peneliti.",
        "Abdullah, A. (2020). Analisa kebijakan publik. Bandung: Penerbit Ilmu."]


def q7_marks(doc) -> dict:
    out = {}
    for key, txt in (("p1_whole", Q7_P[0]), ("p2_word", "analisa"), ("p3_whole", Q7_P[2])):
        r = find_text(doc, txt)
        out[key] = np_val(r.NoProofing) if r is not None else "not found"
    r = find_text(doc, "peneliti.")
    out["p2_unmarked_rest"] = np_val(r.NoProofing) if r is not None else "not found"
    return out


def q7_mark(doc):
    find_text(doc, Q7_P[0]).NoProofing = True
    find_text(doc, "analisa").NoProofing = True
    find_text(doc, Q7_P[2]).NoProofing = True


def sk_run(w, action: str) -> str:
    w.Run("SK_Run", action)
    try:
        return str(w.Run("SK_LastMessage") or "")
    except Exception:  # noqa: BLE001
        return ""


def cursor_in(doc, i: int):
    r = doc.Paragraphs(i).Range
    r.Collapse(1)
    r.Select()


def q7_styles(s: Session) -> dict:
    w = s.w
    setup = json.dumps({"base": "umum", "presets": {}, "overrides": {}})
    res: dict = {}

    def fresh(mark_first: bool = False):
        doc = make_doc(w, "\r".join(Q7_P))
        doc.Activate()
        if mark_first:
            q7_mark(doc)
        w.Run("SK_ApplySetup", setup)
        if not mark_first:
            q7_mark(doc)
        return doc

    def action(name, fn, mark_first=False):
        if over_deadline():
            res[name] = {"error": "skipped: internal deadline reached"}
            return
        note(f"  q7 {name}")
        try:
            doc = fresh(mark_first)
            before = q7_marks(doc)
            msg = fn(doc)
            row = {"before": before, "after": q7_marks(doc),
                   "styles": [str(doc.Paragraphs(i).Style.NameLocal) for i in (1, 2, 3)]}
            if msg:
                row["message"] = msg[:120]
            doc.Close(0)
        except Exception as exc:  # noqa: BLE001
            row = {"error": repr(exc)[:300]}
        res[name] = row

    action("SK_ApplySetup_EnsureStyles_force", lambda d: w.Run("SK_ApplySetup", setup), mark_first=True)
    action("SK_EnsureStylesActive", lambda d: w.Run("SK_EnsureStylesActive"))
    action("SK_ApplySetup_again", lambda d: w.Run("SK_ApplySetup", setup))

    def run_at(i, act):
        def fn(d):
            cursor_in(d, i)
            return sk_run(w, act)
        return fn
    action("heading.1_on_p1_whole", run_at(1, "heading.1"))
    action("heading.1_twice_on_p1", lambda d: (run_at(1, "heading.1")(d), run_at(1, "heading.1")(d))[1])
    action("heading.1_on_p2_word", run_at(2, "heading.1"))
    action("heading.2_on_p2_word", run_at(2, "heading.2"))
    action("body.1_on_p2_word", run_at(2, "body.1"))
    action("style.normal_on_p2_word", run_at(2, "style.normal"))
    action("style.normal_on_p3_whole", run_at(3, "style.normal"))

    def biblio(i, twice=False):
        def fn(d):
            d.Paragraphs(i).Style = d.Styles("SK Daftar Pustaka")   # as modOutline does
            if twice:
                d.Paragraphs(i).Style = d.Styles("SK Daftar Pustaka")
        return fn
    action("SK_Daftar_Pustaka_on_p3_whole", biblio(3))
    action("SK_Daftar_Pustaka_twice_on_p3", biblio(3, True))
    action("SK_Daftar_Pustaka_on_p2_word", biblio(2))
    action("native_Heading1_reapply_p1", lambda d: setattr(d.Paragraphs(1), "Style", d.Styles(-2)))
    action("native_Normal_on_p2_word", lambda d: setattr(d.Paragraphs(2), "Style", d.Styles(-1)))
    action("Font.Reset_p2_ctrl_space", lambda d: d.Paragraphs(2).Range.Font.Reset())
    action("Font.Reset_p1_ctrl_space", lambda d: d.Paragraphs(1).Range.Font.Reset())
    # Style-level NoProofing of the SkripsiKit styles (information for Task 25)
    doc = fresh()
    st = {}
    for n in ("SK Daftar Pustaka", "SK Kutipan", "Normal"):
        try:
            st[n] = bool(doc.Styles(n).NoProofing)
        except Exception as exc:  # noqa: BLE001
            st[n] = f"error: {str(exc)[:60]}"
    res["style_noproofing"] = st
    doc.Close(0)
    cleared = {k: [m for m in ("p1_whole", "p2_word", "p3_whole")
                   if v.get("before", {}).get(m) is True and v.get("after", {}).get(m) is not True]
               for k, v in res.items() if isinstance(v, dict) and "after" in v}
    res["cleared_marks"] = cleared
    return res


# ------------------------------------------------------------------ main
DEADLINE: list = [None]                           # perf_counter time after which no new case or q7 action starts


def over_deadline() -> bool:
    return DEADLINE[0] is not None and time.perf_counter() > DEADLINE[0]


def run_session(r: dict, label: str, jobs: list, addin: Path | None = None, autospell: bool = True):
    r.setdefault("sessions", {})[label] = None
    if over_deadline():
        for name, _ in jobs:
            r[name] = {"error": "skipped: internal deadline reached before the session started"}
        return
    s = Session(label)                            # starts Word only; options and add-in are changed in setup()
    try:
        s.setup(addin, autospell)
        for name, fn in jobs:
            t = time.perf_counter()
            if over_deadline():
                r[name] = {"error": "skipped: internal deadline reached"}
                note(f"[{name}] skipped (deadline)")
                continue
            note(f"case {name}")
            try:
                r[name] = fn(s)
            except Exception as exc:  # noqa: BLE001
                r[name] = {"error": repr(exc)[:400]}
            r[name]["case_ms"] = ms_since(t)
            note(f"[{name}] {r[name]['case_ms']} ms error={r[name].get('error')}")
    finally:
        r["sessions"][label] = s.close()


def recover_crash_reg(path: Path, pids_fn=None, restore_fn=None) -> dict:
    """Registry crash backup of a killed run. It is applied only when no WINWORD runs: an orphan probe Word may
    still hold CheckSpellingAsYouType=True and would write it back when it exits. Otherwise the file is kept, a log
    line is written, and the caller stops (a new snapshot would capture the dirty values)."""
    pids_fn = pids_fn or word_pids
    restore_fn = restore_fn or reg_restore
    if not path.exists():
        return {"state": "none"}
    alive = sorted(pids_fn())
    if alive:
        note(f"registry crash backup {path} NOT applied: WINWORD {alive} alive; file kept")
        return {"state": "kept", "word_pids": alive}
    actions = restore_fn(reg_load(path))
    path.unlink()
    note(f"registry crash backup applied: {actions}")
    return {"state": "applied", "actions": actions}


def final_restore(reg_before: dict, path: Path, pids_fn=None, restore_fn=None) -> dict:
    """End-of-run registry restore. Skipped (and recorded, crash backup kept) while a probe Word is alive."""
    pids_fn = pids_fn or (lambda: word_pids() & OURS)
    restore_fn = restore_fn or reg_restore
    alive = sorted(pids_fn())
    if alive:
        note(f"registry restore SKIPPED: probe Word {alive} alive; crash backup kept at {path}")
        return {"done": False, "skipped_because_probe_word_alive": alive, "crash_backup_kept": str(path)}
    actions = restore_fn(reg_before)
    path.unlink(missing_ok=True)
    return {"done": True, "actions": actions}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("out", type=Path)
    ap.add_argument("--only", default="", help="comma-separated case names")
    ap.add_argument("--deadline", type=float, default=510.0,
                    help="seconds after which no new case starts (default 510: Word close + restore still fit "
                         "inside an outer `timeout 590`); 0 = none")
    a = ap.parse_args(argv)
    if a.deadline > 0:
        DEADLINE[0] = time.perf_counter() + a.deadline
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    OUT[0] = out
    PROGRESS[0] = out / "progress.log"
    only = {x.strip() for x in a.only.split(",") if x.strip()}
    want = (lambda n: not only or n in only)
    fv = foreign_visible()
    if fv:
        raise SystemExit(f"visible foreign Word {fv}: run paused")
    foreign_hidden = sorted(word_pids())
    recovered_reg = recover_crash_reg(CRASH_REG)  # an earlier run was killed before its registry restore
    if recovered_reg["state"] == "kept":
        raise SystemExit(f"registry crash backup {CRASH_REG} kept: WINWORD {recovered_reg['word_pids']} alive. "
                         "Run again when no Word runs (a snapshot now would capture the dirty values).")
    before = house_snapshot()
    reg_before = {k: reg_raw(k) for k in RESTORE_KEYS}
    reg_save(CRASH_REG, reg_before)
    raw_reading = raw_tree(READING)
    tree_before = reg_tree(WORD_KEY)
    r: dict = {"foreign_hidden_words_at_start": foreign_hidden, "options_snapshot": before["reg"]}
    lex = Lex()
    r["lex_original"] = {"existed": lex.existed, "sha": lex.orig_sha, "bytes": len(lex.orig or b""),
                         "recovered": lex.recovered}
    addin_dir = out / "addin"
    with LeftoverGuard("spike5"):
        try:
            jobs1 = [(n, f) for n, f in (("q1_marks", q1_marks), ("q2_undo", q2_undo), ("q3_track", q3_track),
                                         ("q8_saved", lambda s: q8_saved(s, out)), ("q6_find", q6_find),
                                         ("q4_prepare", lambda s: q4_prepare(s, out))) if want(n)]
            if jobs1:
                r["lex_write"] = lex.write(LEX_ENTRIES)
                try:
                    run_session(r, "main", jobs1)
                finally:
                    r["lex_word_rewrote"] = sha(LEX) != r["lex_write"]["sha"]
                    r["lex_restored"] = lex.restore()
            if want("q4_open") and (out / "q4-test.docx").exists():
                run_session(r, "fresh", [("q4_open", lambda s: q4_open(s, out))], autospell=False)
            if want("q5_paste"):
                run_session(r, "paste", [("q5_paste", q5_paste)], autospell=False)
            if want("q7_styles"):
                addin_dir.mkdir(exist_ok=True)
                addin = addin_dir / "SkripsiKit.dotm"
                shutil.copy2(DOTM, addin)
                r["dotm"] = {"sha": sha(DOTM), "mtime": time.ctime(DOTM.stat().st_mtime)}
                run_session(r, "skripsikit", [("q7_styles", q7_styles)], addin=addin, autospell=False)
        finally:
            lex.final()
            r["registry_recovered_from_crash_backup"] = recovered_reg
            r["registry_restore"] = final_restore(reg_before, CRASH_REG)
            if r["registry_restore"]["done"]:
                r["own_keys_removed"] = remove_own_keys(tree_before, raw_reading, out)
    after = house_snapshot()
    r["word_key_diff"] = tree_diff(tree_before, reg_tree(WORD_KEY))
    sessions = [v for v in r.get("sessions", {}).values() if v]
    house = {
        "lex_restored": all(lex.restores) and sha(LEX) == lex.orig_sha,
        "uproof_same": before["uproof"] == after["uproof"],
        "normal_same": before["normal"] == after["normal"] and before["normal_mtime"] == after["normal_mtime"],
        "settings_same": before["settings"] == after["settings"],
        "registry_restore_done": r["registry_restore"]["done"],
        "registry_same": before["reg"] == after["reg"],
        "addins_key_same": before["addins_key"] == after["addins_key"],
        "no_word_of_ours_left": not (word_pids() & OURS),
        "accessvbom_absent": not vbom_present(),
        "options_restored": all(all(x is True for x in v.get("options_restored", {"x": 0}).values())
                                for v in sessions),
        "no_dialogs": not any(v.get("dialogs") for v in sessions),
        "no_case_error": not any(isinstance(v, dict) and v.get("error") for k, v in r.items() if k.startswith("q")),
    }
    v = {"house": house}
    if "q1_marks" in r:
        v["q1"] = r["q1_marks"].get("pass")
    if "q3_track" in r:
        v["q3_paused_no_revision"] = r["q3_track"].get("pass_paused_no_revision")
        v["q3_tracked_count"] = r["q3_track"].get("tracked", {}).get("count")
    if "q4_open" in r:
        v["q4"] = r["q4_open"].get("pass")
    if "q6_find" in r:
        v["q6"] = r["q6_find"].get("pass")
    if "q7_styles" in r:
        v["q7_cleared"] = r["q7_styles"].get("cleared_marks")
    crit = [v.get(k) for k in ("q1", "q3_paused_no_revision", "q4", "q6") if k in v]
    v["all_pass"] = all(x is True for x in crit) and all(x is True for x in house.values())
    (out / "results.json").write_text(json.dumps(r, indent=1, default=str, ensure_ascii=False), encoding="utf-8")
    (out / "verdict.json").write_text(json.dumps(v, indent=1, default=str, ensure_ascii=False), encoding="utf-8")
    for k, val in v.items():
        print(k, json.dumps(val, default=str, ensure_ascii=False)[:900])
    return 0 if v["all_pass"] else 1


if __name__ == "__main__":
    sys.exit(main())
