"""EYD checker Spike 3 driver: behaviour of the Indonesian exclusion dictionary
%APPDATA%\\Microsoft\\UProof\\ExcludeDictionaryID0421.lex (questions 1-7 of Task 3). Findings, not product code.

    python docs/research/eyd/spikes/probes/spike3.py OUT_DIR [--only CASE[,CASE...]]

Hidden private Word only (start_word / DispatchEx, no input). The run refuses to start while any WINWORD is
running, because a running Word of the owner would read the test .lex.

The real .lex bytes are backed up (memory + a crash backup in %TEMP%, restored first by the next run), the test
entries are written (UTF-16 LE with BOM, one entry per CRLF line), one private hidden Word is started per case,
`doc.Content.SpellingErrors` is read for a fixed id-ID text that holds every form, Word is quit and waited for,
and the original bytes are put back and checked by sha256 after every case (the file is deleted when it did
not exist before). STARTUP templates are unloaded for each probe Word process only. "Check spelling as you type"
(off in the owner's Word, Spike 2) and "Ignore words in UPPERCASE" are switched for the run and put back before
Quit; the registry values under Word\\Options and Proofing Tools\\1.0\\Office are compared before/after the run
and put back to the snapshot (Word writes a value when an option is set through COM, even to its old value).
The snapshot is also persisted in %TEMP% and put back by the next start when a run was killed (run 2); when a
WINWORD is still running at the end, the restore is skipped (registry_restore_skipped) and the backup kept.
Each probe Word stops the run when Languages(1057).ActiveSpellingDictionary is Nothing: the speller is never run
on a language without proofing tools (a modal, visible dialog in runs 1-3 and 8).
Exit 0 = every pass criterion met.
"""
from __future__ import annotations

import argparse
import atexit
import base64
import gc
import hashlib
import json
import os
import sys
import tempfile
import time
import winreg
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
OURS: set = set()                                # pids of the probe Words started by this run
CRASH_BACKUP = Path(tempfile.gettempdir()) / "skripsikit-spike3-lex-backup.json"
REG_BACKUP = Path(tempfile.gettempdir()) / "skripsikit-spike3-reg-backup.json"
TSV = ROOT / "docs" / "research" / "eyd" / "baku-draft.tsv"
REG_KEYS = [r"Software\Microsoft\Office\16.0\Word\Options",
            r"Software\Microsoft\Shared Tools\Proofing Tools\1.0\Office"]
VBOM_KEY = r"Software\Microsoft\Office\16.0\Word\Security"
ID_ID, FI_FI = 1057, 1035
MISSPELT = "xqzvbkt"

# Every form appears exactly once in the test text, one per line: "Kata <form> ini."
BASES = ["analisa", "obyek", "ijin", "himbau", "sistim"]
DERIVED = ["menganalisa", "dianalisa", "analisanya", "menganalisanya", "obyeknya", "perijinan", "diijinkan",
           "ijinnya", "himbauan", "menghimbau"]
CASED = ["Analisa", "ANALISA", "Obyek", "Ijin", "Ramadhan", "ramadhan"]
HYPHEN = ["non-formal", "Non-formal", "sub-bab"]
PHRASE = ["tolak ukur", "olah raga"]
CONTROLS = ["analisis", "objek", "izin", "imbau", "sistem", "nonformal", "subbab", MISSPELT, MISSPELT.upper()]
FORMS = BASES + DERIVED + CASED + HYPHEN + PHRASE + CONTROLS
TEXT = "\r".join(f"Kata {f} ini." for f in FORMS)
BIG_REPEAT = 100                                  # ~18 000 words for the marking-time measurement

L_LOWER = ["analisa", "obyek", "ijin", "himbau", "sistim", "non-formal", "sub-bab", "ramadhan", "tolak ukur",
           "olah raga"]
L_CAP = ["Analisa", "Obyek", "Ramadhan", "Non-formal"]
L_UPPER = ["ANALISA", "OBYEK"]
L_DERIVED = ["analisa", "menganalisa", "dianalisa", "analisanya", "ijin", "perijinan", "diijinkan"]
SIZES = [400, 2000, 10000, 50000]


# ------------------------------------------------------------------ .lex backup / write / restore
def sha_bytes(b: bytes | None):
    return hashlib.sha256(b).hexdigest() if b is not None else None


def sha(p: Path):
    return sha_bytes(p.read_bytes()) if p.exists() else None


class Lex:
    """The real .lex: backed up once, restored byte for byte after every case and at exit."""

    def __init__(self):
        self.recovered = None
        if CRASH_BACKUP.exists():                 # an earlier run was killed before its restore
            self.recovered = self._restore_from(json.loads(CRASH_BACKUP.read_text(encoding="utf-8")))
            CRASH_BACKUP.unlink()
        self.existed = LEX.exists()
        self.orig = LEX.read_bytes() if self.existed else None
        self.orig_sha = sha_bytes(self.orig)
        CRASH_BACKUP.write_text(json.dumps({"existed": self.existed, "sha": self.orig_sha,
                                            "b64": base64.b64encode(self.orig).decode() if self.existed else None}),
                                encoding="utf-8")
        self.restores: list = []
        atexit.register(self.final)

    @staticmethod
    def _restore_from(m: dict) -> dict:
        if m["existed"]:
            LEX.write_bytes(base64.b64decode(m["b64"]))
        elif LEX.exists():
            LEX.unlink()
        return {"from_crash_backup": True, "sha_ok": sha(LEX) == m["sha"]}

    @staticmethod
    def encode(entries: list[str]) -> bytes:
        return b"\xff\xfe" + "".join(e + "\r\n" for e in entries).encode("utf-16-le")

    def write(self, entries: list[str]) -> dict:
        foreign = word_pids() - OURS
        if foreign:                               # a Word we did not start would read the test entries
            raise SystemExit(f"foreign WINWORD {sorted(foreign)} appeared: test .lex not written")
        data = self.encode(entries)
        t = time.perf_counter()
        try:
            LEX.write_bytes(data)
            return {"ok": True, "bytes": len(data), "entries": len(entries), "sha": sha_bytes(data),
                    "ms": round((time.perf_counter() - t) * 1000, 1)}
        except OSError as exc:
            return {"ok": False, "error": str(exc)}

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


def reg_values(path: str) -> dict:
    return {n: (v.hex() if isinstance(v, bytes) else v) for n, (v, t) in reg_raw(path).items()}


def reg_restore(raw: dict) -> list[str]:
    """Put the option keys back to the snapshot. Word writes a value when an option is set through COM even
    when it is set back to the value it had (run 1: Proofing Tools 1.0 Office: IgnoreUpperCase appeared)."""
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


def _enc(v):
    return {"b64": base64.b64encode(v).decode()} if isinstance(v, bytes) else v


def _dec(v):
    return base64.b64decode(v["b64"]) if isinstance(v, dict) else v


def reg_backup_write(raw: dict):
    """Persist the snapshot, so that a run killed before its finally (run 2) is undone by the next start."""
    data = {path: {n: [_enc(v), t] for n, (v, t) in vals.items()} for path, vals in raw.items()}
    REG_BACKUP.write_text(json.dumps(data), encoding="utf-8")


def reg_backup_read() -> dict:
    data = json.loads(REG_BACKUP.read_text(encoding="utf-8"))
    return {path: {n: (_dec(v), t) for n, (v, t) in vals.items()} for path, vals in data.items()}


def reg_recover_previous() -> list[str] | None:
    """At start, before anything else: put back the snapshot of a run that was killed (no WINWORD running)."""
    if not REG_BACKUP.exists():
        return None
    actions = reg_restore(reg_backup_read())
    REG_BACKUP.unlink()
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
            "reg": {k: reg_values(k) for k in REG_KEYS}}


# ------------------------------------------------------------------ Word helpers
PROGRESS: list = [None]                           # progress log path (a COM call that hangs shows here)


def note(msg: str):
    line = f"{time.strftime('%H:%M:%S')} {msg}"
    print(line, flush=True)
    if PROGRESS[0]:
        with open(PROGRESS[0], "a", encoding="utf-8") as f:
            f.write(line + "\n")


def ms_since(t: float) -> float:
    return round((time.perf_counter() - t) * 1000, 1)


def make_doc(w, text: str = TEXT, lang: int = ID_ID):
    doc = w.Documents.Add()
    rng = doc.Content
    rng.Text = text
    rng = doc.Content
    rng.LanguageID = lang
    rng.NoProofing = False
    try:
        rng.LanguageDetected = True               # no automatic re-detection (Malay) during the probe
    except Exception:  # noqa: BLE001
        pass
    return doc


def errors(doc) -> dict:
    note("  SpellingErrors")
    t = time.perf_counter()
    errs = [e.Text for e in doc.Content.SpellingErrors]
    return {"ms": ms_since(t), "texts": errs}


def marked(errs: list[str]) -> list[str]:
    """Forms of FORMS that Word marks (an error range equal to the form, or a phrase containing it)."""
    s = set(errs)
    out = []
    for f in FORMS:
        if " " in f:
            if f in s or any(part in s for part in f.split()):
                out.append(f)
        elif f in s:
            out.append(f)
    return out


def big_count(w) -> dict:
    note("  big document")
    doc = make_doc(w, (TEXT + "\r") * BIG_REPEAT)
    t = time.perf_counter()
    n = doc.Content.SpellingErrors.Count
    res = {"ms": ms_since(t), "count": n, "words": doc.Words.Count}
    doc.Close(0)
    return res


def check_spelling(w, words: list[str]) -> dict:
    """Application.CheckSpelling with and without MainDictionary (no UI)."""
    out = {}
    lang = w.Languages(ID_ID)
    variants = {"default": {}}
    try:
        variants["main_name"] = {"MainDictionary": lang.ActiveSpellingDictionary.Name}
    except Exception as exc:  # noqa: BLE001
        out["main_name_error"] = str(exc)
    try:
        variants["main_obj"] = {"MainDictionary": lang.ActiveSpellingDictionary}
    except Exception as exc:  # noqa: BLE001
        out["main_obj_error"] = str(exc)
    for name, kw in variants.items():
        row = {}
        for wd in words:
            note(f"  CheckSpelling {name} {wd}")
            try:
                row[wd] = bool(w.CheckSpelling(wd, **kw))
            except Exception as exc:  # noqa: BLE001
                row[wd] = f"error: {exc}"
        out[name] = row
    return out


def suggestions(doc, forms: list[str]) -> dict:
    out = {}
    for e in doc.Content.SpellingErrors:
        if e.Text in forms and e.Text not in out:
            try:
                out[e.Text] = [s.Name for s in e.GetSpellingSuggestions()][:4]
            except Exception as exc:  # noqa: BLE001
                out[e.Text] = f"error: {exc}"
    return out


def proofing_info(w) -> dict:
    res = {"app_path": str(w.Path)}
    proof = Path(str(w.Path)) / "PROOF"
    res["proof_dir"] = str(proof)
    res["mssp7_lex"] = sorted(p.name for p in proof.glob("MSSP7*.LEX")) if proof.exists() else []
    res["mssp7id_present"] = (proof / "MSSP7ID.LEX").exists()
    for code in (ID_ID, FI_FI, 1054, 1033):
        note(f"  Languages({code})")
        row: dict = {}
        try:
            lg = w.Languages(code)
            row["name"] = str(lg.NameLocal)
            try:
                row["SpellingDictionaryType"] = int(lg.SpellingDictionaryType)
            except Exception as exc:  # noqa: BLE001
                row["SpellingDictionaryType"] = f"error: {exc}"
            d = lg.ActiveSpellingDictionary
            row["active_dict"] = None if d is None else {"name": str(d.Name), "path": str(d.Path)}
        except Exception as exc:  # noqa: BLE001
            row["error"] = str(exc)
        res[str(code)] = row
    # No speller call on a language without proofing tools: SpellingErrors on Finnish text opened a modal,
    # VISIBLE dialog "Cannot find the proofing tools for Finnish..." even in a hidden Word with
    # DisplayAlerts = 0, and the COM call waited for OK (runs 1-3 and 8). Only the properties are read.
    return res


class Session:
    """One private hidden Word; STARTUP templates unloaded for this process only; options switched and put
    back before Quit."""

    def __init__(self):
        self.t0 = time.perf_counter()
        note("  start Word")
        pythoncom.CoInitialize()
        self.w, self.pids, self.guard = start_word()
        OURS.update(self.pids)
        self.dog = DialogWatchdog(self.pids).start()
        self.info = {"pids": sorted(self.pids), "start_ms": ms_since(self.t0)}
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
        self.opt_old = {"CheckSpellingAsYouType": bool(w.Options.CheckSpellingAsYouType),
                        "IgnoreUppercase": bool(w.Options.IgnoreUppercase)}
        self.info["options_found"] = dict(self.opt_old)
        self.info["word"] = f"{w.Version}.{w.Build}"
        # Never run the speller on id-ID text without Indonesian proofing tools: Word then shows a modal,
        # visible "Cannot find the proofing tools" dialog and the COM call blocks (runs 1-3, Finnish).
        if w.Languages(ID_ID).ActiveSpellingDictionary is None:
            self.close()
            raise SystemExit("Indonesian proofing tools not installed (Languages(1057).ActiveSpellingDictionary "
                             "is Nothing): probe stopped before any spelling check")

    def set_opt(self, name: str, value: bool):
        setattr(self.w.Options, name, value)

    def close(self) -> dict:
        t0 = time.perf_counter()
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
            w.NormalTemplate.Saved = True
        except Exception as exc:  # noqa: BLE001
            self.info["close_error"] = str(exc)
        try:
            w.Quit(0)
        except Exception as exc:  # noqa: BLE001
            self.info["quit_error"] = str(exc)
        self.info["quit_ms"] = ms_since(t0)
        self.w = w = None
        gc.collect()
        self.info["exited"] = wait_exit(self.pids, 60000)
        self.info["exit_ms"] = ms_since(t0)
        note(f"  Word exited={self.info['exited']} {self.info['exit_ms']} ms")
        self.dog.stop()
        if self.guard is not None:
            self.guard.stop()
        if self.dog.messages:
            self.info["dialogs"] = list(self.dog.messages)
        return self.info


# ------------------------------------------------------------------ cases
def filler(n: int, must: dict[int, str]) -> list[str]:
    """n entries: real non-standard words from baku-draft.tsv first, then synthetic non-words; `must` puts
    test words at fixed positions (first, middle, last)."""
    real = []
    for line in TSV.read_text(encoding="utf-8").splitlines()[1:]:
        cols = line.split("\t")
        if len(cols) > 1 and " " not in cols[1]:
            real.append(cols[1])
    taken = set(must.values())
    pool = [x for x in real if x not in taken]
    i = 0
    while len(pool) < n:
        k, s = i, ""
        for _ in range(4):
            s += chr(ord("a") + k % 26)
            k //= 26
        pool.append("zq" + s + "x")
        i += 1
    out = pool[:n - len(must)]
    for pos in sorted(must):
        out.insert(pos if pos >= 0 else len(out) + 1 + pos, must[pos])
    return out[:n]


def with_session(fn) -> dict:
    s = Session()
    res: dict = {"t": {}}
    try:
        s.set_opt("CheckSpellingAsYouType", True)
        fn(s, res)
    except Exception as exc:  # noqa: BLE001
        res["error"] = repr(exc)
    finally:
        res["session"] = s.close()
    return res


def case_base(lex: Lex) -> dict:
    def fn(s: Session, res):
        w = s.w
        s.set_opt("CheckSpellingAsYouType", False)
        t = time.perf_counter()
        doc = make_doc(w)
        res["errors_autospell_off"] = errors(doc)
        doc.Close(0)
        s.set_opt("CheckSpellingAsYouType", True)
        doc = make_doc(w)
        res["errors"] = errors(doc)
        res["t"]["errors"] = ms_since(t)
        t = time.perf_counter()
        res["check_spelling"] = check_spelling(w, ["analisa", "analisis", MISSPELT])
        res["t"]["check_spelling"] = ms_since(t)
        t = time.perf_counter()
        res["big"] = big_count(w)
        res["t"]["big"] = ms_since(t)
        t = time.perf_counter()
        res["proofing"] = proofing_info(w)
        res["t"]["proofing"] = ms_since(t)
    return with_session(fn)


def case_lex(lex: Lex, entries: list[str], caps: bool = False, extra=None) -> dict:
    res_w = lex.write(entries)

    def fn(s: Session, res):
        w = s.w
        doc = make_doc(w)
        res["errors"] = errors(doc)
        res["suggestions"] = suggestions(doc, FORMS)
        if caps:
            s.set_opt("IgnoreUppercase", not s.opt_old["IgnoreUppercase"])
            doc.SpellingChecked = False
            res["errors_ignore_upper_flipped"] = errors(doc)
            res["ignore_upper_flipped_to"] = not s.opt_old["IgnoreUppercase"]
            s.set_opt("IgnoreUppercase", s.opt_old["IgnoreUppercase"])
        if extra:
            extra(s, res)
    res = with_session(fn)
    res["lex_write"] = res_w
    res["word_rewrote_lex"] = sha(LEX) != res_w.get("sha")
    res["restored"] = lex.restore()
    return res


def case_size(lex: Lex, n: int) -> dict:
    must = {0: "analisa", n // 2: "sistim", -1: "obyek"}
    entries = filler(n, must)

    def extra(s: Session, res):
        res["big"] = big_count(s.w)
    res = case_lex(lex, entries, extra=extra)
    res["positions"] = {"first": entries[0], "middle": entries[n // 2], "last": entries[-1], "n": len(entries)}
    return res


def case_live(lex: Lex) -> dict:
    """Word started with the original .lex; L_LOWER written while Word runs; several refresh attempts."""
    def fn(s: Session, res):
        w = s.w
        steps = []
        doc1 = make_doc(w)
        steps.append(("before_write", errors(doc1)))
        res["lex_write"] = lex.write(L_LOWER)
        steps.append(("same_doc_no_action", errors(doc1)))
        doc1.SpellingChecked = False
        w.ResetIgnoreAll()
        steps.append(("recheck_document", errors(doc1)))
        time.sleep(3)
        doc1.SpellingChecked = False
        steps.append(("recheck_document_after_3s", errors(doc1)))
        doc2 = make_doc(w)
        steps.append(("new_document", errors(doc2)))
        doc1.SpellingChecked = False
        steps.append(("doc1_recheck_after_new_document", errors(doc1)))
        doc1.Content.Text = TEXT                  # the same words written again (like typing them anew)
        doc1.Content.LanguageID = ID_ID
        steps.append(("doc1_text_rewritten", errors(doc1)))
        doc2.Content.LanguageID = 1033
        doc2.Content.LanguageID = ID_ID
        doc2.SpellingChecked = False
        steps.append(("language_toggle", errors(doc2)))
        s.set_opt("CheckSpellingAsYouType", False)
        s.set_opt("CheckSpellingAsYouType", True)
        doc3 = make_doc(w)
        steps.append(("autospell_toggle_new_doc", errors(doc3)))
        res["steps"] = steps
    res = with_session(fn)
    res["restored"] = lex.restore()
    return res


def case_late_first(lex: Lex) -> dict:
    """Word started with the original .lex; L_LOWER written before Word's first spelling check."""
    def fn(s: Session, res):
        w = s.w
        doc = make_doc(w)
        res["lex_write"] = lex.write(L_LOWER)
        time.sleep(1)
        res["errors"] = errors(doc)
    res = with_session(fn)
    res["restored"] = lex.restore()
    return res


def case_live_remove(lex: Lex) -> dict:
    """Word started with L_LOWER; the original .lex put back while Word runs."""
    w_res = lex.write(L_LOWER)

    def fn(s: Session, res):
        w = s.w
        doc1 = make_doc(w)
        steps = [("with_lex", errors(doc1))]
        lex.restore()
        doc1.SpellingChecked = False
        w.ResetIgnoreAll()
        steps.append(("recheck_after_remove", errors(doc1)))
        doc2 = make_doc(w)
        steps.append(("new_document_after_remove", errors(doc2)))
        res["steps"] = steps
    res = with_session(fn)
    res["lex_write"] = w_res
    res["restored"] = lex.restore()
    return res


# ------------------------------------------------------------------ verdict
def judge(r: dict, before: dict, after: dict, lex: Lex) -> dict:
    v: dict = {}
    base = set(marked(r["base"]["errors"]["texts"])) if "base" in r else set()

    def by_lex(case: str, step_errs=None) -> list[str]:
        errs = step_errs if step_errs is not None else r.get(case, {}).get("errors", {}).get("texts", [])
        return [f for f in marked(errs) if f not in base]

    v["base_marked"] = sorted(base)
    if "base" in r:
        v["autospell_off_same"] = (r["base"]["errors_autospell_off"]["texts"] == r["base"]["errors"]["texts"])
    low = set(by_lex("lower")) if "lower" in r else set()
    v["q1_inflected"] = {f: ("already marked by Word" if f in base else ("covered" if f in low else "not covered"))
                         for f in DERIVED}
    if "derived" in r:
        v["q1_listed_derived_marked"] = sorted(set(by_lex("derived")) & set(L_DERIVED))
    q2 = {}
    for case in ("lower", "cap", "upper"):
        if case in r:
            flipped = r[case].get("errors_ignore_upper_flipped", {}).get("texts", [])
            q2[case] = {"marked": sorted(set(by_lex(case)) & set(BASES + CASED + HYPHEN)),
                        "flip_ignore_upper_to": r[case].get("ignore_upper_flipped_to"),
                        "marked_flipped": sorted(set(by_lex(case, flipped)) & set(BASES + CASED + HYPHEN))}
    v["q2_case"] = q2
    if "live" in r:
        v["q3_live"] = {name: sorted(set(by_lex("", e["texts"])) & set(BASES)) for name, e in r["live"]["steps"]}
    if "late_first" in r:
        v["q3_late_first"] = sorted(set(by_lex("late_first")) & set(BASES))
    if "live_remove" in r:
        v["q3_live_remove"] = {name: sorted(set(by_lex("", e["texts"])) & set(BASES))
                               for name, e in r["live_remove"]["steps"]}
    q4 = {"base": {"start_ms": r.get("base", {}).get("session", {}).get("start_ms"),
                   "first_check_ms": r.get("base", {}).get("errors", {}).get("ms"),
                   "big": r.get("base", {}).get("big")}}
    for n in SIZES:
        c = r.get(f"size{n}")
        if c:
            m = set(by_lex(f"size{n}"))
            q4[str(n)] = {"bytes": c["lex_write"].get("bytes"), "start_ms": c["session"]["start_ms"],
                          "first_check_ms": c.get("errors", {}).get("ms"), "big": c.get("big"),
                          "first_marked": "analisa" in m, "middle_marked": "sistim" in m, "last_marked": "obyek" in m}
    v["q4_size"] = q4
    if "lower" in r:
        v["q5_hyphen_phrase"] = {f: f in low for f in HYPHEN + PHRASE}
        v["q5_raw_errors"] = [e for e in r["lower"]["errors"]["texts"]
                              if any(x in e for x in ("non", "sub", "tolak", "ukur", "olah", "raga"))]
    if "base" in r:
        v["q6_proofing"] = r["base"]["proofing"]
        v["q7_check_spelling"] = {"base": r["base"]["check_spelling"],
                                  "lower": r.get("lower", {}).get("check_spelling")}
    lower_pass = bool(low) and all(f in low for f in BASES)
    cases = [c for c in r.values() if isinstance(c, dict) and "session" in c]
    house = {
        "lex_restored_every_case": all(c.get("restored", True) for c in cases) and all(lex.restores),
        "lex_sha_now_equals_orig": sha(LEX) == lex.orig_sha,
        "uproof_same": before["uproof"] == after["uproof"],
        "normal_same": before["normal"] == after["normal"] and before["normal_mtime"] == after["normal_mtime"],
        "settings_same": before["settings"] == after["settings"],
        "registry_same": before["reg"] == after["reg"],
        "no_word_left": not word_pids(),
        "accessvbom_absent": not vbom_present(),
        "options_restored": all(all(x is True for x in c["session"].get("options_restored", {"x": 0}).values())
                                for c in cases),
        "no_dialogs": not any(c["session"].get("dialogs") for c in cases),
        "no_case_error": not any(c.get("error") for c in cases),
    }
    if before["reg"] != after["reg"]:
        house["registry_diff"] = {k: {n: (before["reg"][k].get(n), after["reg"][k].get(n))
                                      for n in set(before["reg"][k]) | set(after["reg"][k])
                                      if before["reg"][k].get(n) != after["reg"][k].get(n)} for k in REG_KEYS}
    v["house"] = house
    v["listed_forms_marked"] = {"pass": lower_pass, "lower_marked_by_lex": sorted(low)}
    v["all_pass"] = lower_pass and all(x is True for k, x in house.items() if k != "registry_diff")
    return v


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("out", type=Path)
    ap.add_argument("--only", default="", help="comma-separated case names (base always runs)")
    a = ap.parse_args(argv)
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    PROGRESS[0] = out / "progress.log"
    foreign = word_pids()
    if foreign:
        raise SystemExit(f"WINWORD running {sorted(foreign)}: it would read the test .lex; run paused")
    reg_recovered = reg_recover_previous()        # a killed earlier run: registry first, then the .lex
    lex = Lex()
    before = house_snapshot()
    reg_before = {k: reg_raw(k) for k in REG_KEYS}
    reg_backup_write(reg_before)
    (out / "lex-original.bin").write_bytes(lex.orig or b"")
    cases = {
        "base": lambda: case_base(lex),
        "lower": lambda: case_lex(lex, L_LOWER, caps=True,
                                  extra=lambda s, res: res.update(check_spelling=check_spelling(
                                      s.w, ["analisa", "Analisa", "analisis", "obyek", MISSPELT]))),
        "cap": lambda: case_lex(lex, L_CAP, caps=True),
        "upper": lambda: case_lex(lex, L_UPPER, caps=True),
        "derived": lambda: case_lex(lex, L_DERIVED),
        "live": lambda: case_live(lex),
        "late_first": lambda: case_late_first(lex),
        "live_remove": lambda: case_live_remove(lex),
    }
    for n in SIZES:
        cases[f"size{n}"] = (lambda n=n: case_size(lex, n))
    only = {x.strip() for x in a.only.split(",") if x.strip()}
    r: dict = {"lex_original": {"existed": lex.existed, "sha": lex.orig_sha, "bytes": len(lex.orig or b""),
                                "recovered": lex.recovered},
               "registry_recovered_from_crash_backup": reg_recovered}
    with LeftoverGuard("spike3"):
        try:
            for name, fn in cases.items():
                if only and name != "base" and name not in only:
                    continue
                t = time.perf_counter()
                note(f"case {name}")
                r[name] = fn()
                r[name]["case_ms"] = ms_since(t)
                note(f"[{name}] {r[name]['case_ms']} ms error={r[name].get('error')}")
                if word_pids():
                    raise SystemExit(f"Word still running after case {name}")
        finally:
            lex.final()
            left = word_pids()
            if left:                              # Word may still write options: keep the backup for next start
                r["registry_restore_skipped"] = f"WINWORD {sorted(left)} still running; {REG_BACKUP} kept"
                note("registry_restore_skipped: " + r["registry_restore_skipped"])
            else:
                r["registry_restore"] = reg_restore(reg_before)
                REG_BACKUP.unlink(missing_ok=True)
    after = house_snapshot()
    verdict = judge(r, before, after, lex)
    verdict["registry_restore_actions"] = r.get("registry_restore")
    verdict["registry_recovered_from_crash_backup"] = r.get("registry_recovered_from_crash_backup")
    if "registry_restore_skipped" in r:
        verdict["registry_restore_skipped"] = r["registry_restore_skipped"]
        verdict["all_pass"] = False
    (out / "results.json").write_text(json.dumps(r, indent=1, default=str, ensure_ascii=False), encoding="utf-8")
    (out / "verdict.json").write_text(json.dumps(verdict, indent=1, default=str, ensure_ascii=False),
                                      encoding="utf-8")
    for k, val in verdict.items():
        print(k, json.dumps(val, default=str, ensure_ascii=False)[:900])
    return 0 if verdict["all_pass"] else 1


if __name__ == "__main__":
    sys.exit(main())
