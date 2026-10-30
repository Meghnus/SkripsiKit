"""Real-thesis negative corpus for the EYD checker (Task 36, P5a): intake with anonymisation, and the record.

    python tools/eyd_nyata.py intake --src <folder> --out <folder> --izin <file> [--ganti <tsv>] [--no-lock]
    python tools/eyd_nyata.py record --out <folder> [--doc <md>] [--ganti <tsv>]

The real texts, their anonymised copies and any sentence taken from them never enter the repo. `--out`
must lie outside the repo (suggestion: %LOCALAPPDATA%\\SkripsiKit-dev\\eyd-nyata-<date>). Only the record
(docs/research/eyd/korpus-nyata.md: source, permission, hashes, word counts) is committed.

intake, per `<src>/*.docx` (the source folder is only read; each file is first copied to a private temp
folder and Word opens that copy):
  1. a private hidden Word (wordsession.start_word) with a temp copy of dist/SkripsiKit.dotm and a temp
     SkripsiKit home opens the file read only and saves it as `<out>/anon/<first 8 hex of sha256>.docx`
     (the original file name is not kept);
  2. on the copy: built-in properties (Author, Last Author, Company, Manager, Title, Subject, Keywords,
     Comments) and all custom properties cleared, RemovePersonalInformation on, comments deleted,
     header and footer text cleared; revisions are kept (never accepted), track changes is switched off
     so the replacements below are plain edits;
  3. text replacements in the body, notes and text boxes: e-mail addresses, phone numbers (08 / +62)
     and NIM-like digit runs (8-15 digits, never inside a citation field) first, then each `--ganti`
     row, longest first (MatchCase, MatchWholeWord, formatting untouched); e-mail/phone in hyperlink
     field codes too. Years, money, table numbers and statistics are not touched;
  4. name candidates (capitalised words unknown to SK_EYD_Known, >= 3 times outside the bibliography
     zone) go to `<out>/kandidat-nama.txt` for the owner; nothing is replaced automatically;
  5. `<out>/catatan.json`: sha256 of the original and of the copy, the checkable word count (word tokens
     of SK_EYD_Tokens over the non-skip paragraphs of the engine's paragraph walk), replacements per kind,
     the date, and the permission text.
Word is quit with wdDoNotSaveChanges; the add-in registration is removed again; AccessVBOM is restored.
Any Word use needs .superpowers/word.lock (house rules): intake takes it unless --no-lock is given.
Each copy is anonymised in a private temp folder and moved into <out>/anon/ only when it succeeded.
`<out>/kandidat-nama.txt` holds real names: never copy it into the repo or the .superpowers folder.

record writes the izin text scrubbed (e-mail, phone, NIM and the --ganti names; default TSV = the one
intake used) and prints it first, so it can be checked before it is committed.
"""
from __future__ import annotations

import argparse
import datetime as dt
import gc
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
from collections import Counter
from pathlib import Path
from typing import Callable

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
DOTM = ROOT / "dist" / "SkripsiKit.dotm"
EYD_DATA = ROOT / "data" / "eyd"
RECORD = ROOT / "docs" / "research" / "eyd" / "korpus-nyata.md"
MIN_WORDS = 30000
NO_TEXT_LINE = "Teks tidak disimpan di repo; salinan teranonim ada di folder kerja pemilik/pengembang."
KANDIDAT_WARNING = "berisi nama asli: jangan disalin ke repo atau ke folder .superpowers"

KINDS = ("ganti", "surel", "telepon", "nim")
SUREL_GANTI = "surel@contoh.id"
TELEPON_GANTI = "080000000000"
NIM_GANTI = "00000000"

_EMAIL = r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}"
# 08 or +62, then 8-12 more digits that may be split by single spaces or hyphens (F36)
_PHONE = r"(?<![\w+])(?:\+62|08)(?:[ -]?\d){8,12}(?!\d)"
# a run of 8-15 digits that is not part of a decimal / grouped number, a path or a longer word
_NIM = r"(?<![\w.,/])\d{8,15}(?![\w]|[.,/]\d)"
PATTERN = re.compile(f"(?P<surel>{_EMAIL})|(?P<telepon>{_PHONE})|(?P<nim>{_NIM})")
REPLACEMENT = {"surel": SUREL_GANTI, "telepon": TELEPON_GANTI, "nim": NIM_GANTI}
_WORD_TOKEN = re.compile(r"[^\W\d_]+")


# ---------------------------------------------------------------- pure helpers (no Word)
def _whole(word: str) -> re.Pattern:
    return re.compile(r"(?<!\w)" + re.escape(word) + r"(?!\w)")


def sensitive_hits(text: str) -> list[tuple[str, str]]:
    """(kind, literal) for every e-mail, phone number and NIM-like digit run in text, in order."""
    return [(m.lastgroup, m.group(0)) for m in PATTERN.finditer(text)]


def ordered_ganti(ganti: dict[str, str]) -> list[tuple[str, str]]:
    """Owner rows, longest first (a full name before its parts)."""
    return sorted(((a, p) for a, p in ganti.items() if a), key=lambda r: (-len(r[0]), r[0]))


def anon_text(text: str, ganti: dict[str, str]) -> tuple[str, Counter]:
    """The replacements of intake on a plain string: e-mail, phone and NIM first (one pass, so a
    placeholder is never matched again), then each owner row longest first, case-sensitive and whole
    word. Returns the new text and a Counter of replacements per kind (ganti, surel, telepon, nim)."""
    cnt: Counter = Counter()

    def sub(m: re.Match) -> str:
        cnt[m.lastgroup] += 1
        return REPLACEMENT[m.lastgroup]

    out = PATTERN.sub(sub, text)
    for asli, pengganti in ordered_ganti(ganti):
        out, n = _whole(asli).subn(lambda _m, p=pengganti: p, out)
        if n:
            cnt["ganti"] += n
    return out, cnt


def name_candidates(texts: list[str], known: Callable[[str], bool], minimum: int = 3) -> list[str]:
    """Capitalised words (first letter upper case, the rest lower case) that occur at least `minimum`
    times in texts and for which known(word) is False; most frequent first. known is asked only about
    the frequent words (F36: intake passes SK_EYD_Known of its Word session, tests a set lookup)."""
    cnt: Counter = Counter()
    for t in texts:
        for w in _WORD_TOKEN.findall(t):
            if len(w) >= 2 and w[0].isupper() and w[1:].islower():
                cnt[w] += 1
    frequent = sorted((w for w, n in cnt.items() if n >= minimum), key=lambda w: (-cnt[w], w))
    return [w for w in frequent if not known(w)]


def read_ganti(path: Path | None) -> dict[str, str]:
    """Owner TSV `asli<TAB>pengganti`; empty lines and `#` lines are ignored."""
    if path is None:
        return {}
    out: dict[str, str] = {}
    for n, line in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), 1):
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        cells = line.split("\t")
        if len(cells) < 2 or not cells[0].strip():
            raise SystemExit(f"--ganti {path}: baris {n} bukan 'asli<TAB>pengganti'")
        out[cells[0].strip()] = cells[1].strip()
    return out


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def inside(child: Path, parent: Path) -> bool:
    c, p = os.path.normcase(str(child.resolve())), os.path.normcase(str(parent.resolve()))
    return c == p or c.startswith(p.rstrip("\\/") + os.sep)


def default_out() -> str:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    return str(Path(base) / "SkripsiKit-dev" / f"eyd-nyata-{dt.date.today().isoformat()}")


# ---------------------------------------------------------------- Word session
WD_DO_NOT_SAVE = 0
WD_FORMAT_DOCX = 16
WD_REPLACE_ALL = 2
WD_FIND_STOP = 0
WD_COLLAPSE_END = 0
TEXT_STORIES = (1, 2, 3, 5)              # main, footnotes, endnotes, text frames
CITATION_FIELDS = (81, 96, 97)           # ADDIN (reference managers), CITATION, BIBLIOGRAPHY
HYPERLINK_FIELD = 88
BUILTIN_PROPS = ("Author", "Last Author", "Company", "Manager", "Title", "Subject", "Keywords", "Comments")
SEC_KEY = r"Software\Microsoft\Office\16.0\Word\Security"
_QUIET = {"CheckSpellingAsYouType": False, "CheckGrammarAsYouType": False,
          "BackgroundSave": False, "SaveInterval": 0}


def _vbom_value():
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY) as k:
            return winreg.QueryValueEx(k, "AccessVBOM")[0]
    except OSError:
        return None


def _vbom_restore(old) -> None:
    import winreg
    if os.environ.get("SK_PARALLEL") or _vbom_value() == old:   # the test runner owns it in parallel mode
        return
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if old is None:
            try:
                winreg.DeleteValue(k, "AccessVBOM")
            except FileNotFoundError:
                pass
        else:
            winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, old)


class Session:
    """One private hidden Word with a temp copy of the add-in and a temp SkripsiKit home."""

    def __init__(self, tmp: Path):
        self.tmp = tmp
        self.app = None
        self.pids: set[int] = set()
        self.guard = None
        self.dog = None
        self.addin = tmp / "addin" / "SkripsiKit.dotm"
        self.home = tmp / "skhome"
        self.saved_opts: dict = {}
        self.vbom = None

    def __enter__(self):
        import pythoncom
        from vbadialog import DialogWatchdog
        from wordsession import start_word
        self.addin.parent.mkdir(parents=True)
        shutil.copy2(DOTM, self.addin)                       # never lock dist/SkripsiKit.dotm
        (self.home / "eyd").mkdir(parents=True)
        for p in EYD_DATA.iterdir():
            if p.is_file():
                shutil.copy2(p, self.home / "eyd" / p.name)
        pythoncom.CoInitialize()
        self.vbom = _vbom_value()
        self.app, self.pids, self.guard = start_word()
        try:
            self.dog = DialogWatchdog(self.pids).start()
            w = self.app
            w.Visible = False
            w.DisplayAlerts = 0
            for name, val in _QUIET.items():
                try:
                    self.saved_opts[name] = getattr(w.Options, name)
                    setattr(w.Options, name, val)
                except Exception:  # noqa: BLE001
                    self.saved_opts.pop(name, None)
            self._unload_third_party()
            w.AddIns.Add(str(self.addin), True)
            w.Run("SK_SetTestMode", True)
            w.Run("SK_SetHome", str(self.home))
            w.Run("SK_EYD_SetLexPath", str(self.home / "lex.lex"))   # never Word's real .lex
            w.Run("SK_EYD_Reload")
        except BaseException:
            self.__exit__(None, None, None)
            raise
        return self

    def _unload_third_party(self) -> None:
        """Per process, nothing persisted (same as the test harness): reference-manager templates and
        COM add-ins hook every Word and crash hidden automation Words."""
        w = self.app
        for ca in list(w.COMAddIns):
            try:
                if ca.Connect:
                    ca.Connect = False
            except Exception:  # noqa: BLE001
                pass
        for ad in list(w.AddIns):
            try:
                if ad.Installed and "STARTUP" in str(ad.Path).upper():
                    ad.Installed = False
            except Exception:  # noqa: BLE001
                pass

    def __exit__(self, *exc):
        from vbom import ensure_exited
        w, self.app = self.app, None
        try:
            if w is not None:
                try:
                    for d in list(w.Documents):
                        d.Close(WD_DO_NOT_SAVE)
                    for name, val in self.saved_opts.items():
                        try:
                            setattr(w.Options, name, val)
                        except Exception:  # noqa: BLE001
                            pass
                    for i in range(w.AddIns.Count, 0, -1):      # AddIns.Add persists a registration
                        ad = w.AddIns(i)
                        if str(Path(str(ad.Path)) / str(ad.Name)).lower() == str(self.addin).lower():
                            ad.Delete()
                    w.NormalTemplate.Saved = True
                finally:
                    w.Quit(WD_DO_NOT_SAVE)
        finally:
            w = None
            gc.collect()
            if self.dog is not None:
                self.dog.stop()
            exited = ensure_exited(self.pids) if self.pids else True
            _vbom_restore(self.vbom)
            if self.guard is not None:
                self.guard.stop()
            if not exited:
                print("PERINGATAN: Word privat tidak keluar", file=sys.stderr)
        if self.dog is not None and self.dog.messages:
            raise SystemExit("dialog VBA muncul: " + " || ".join(self.dog.messages))
        return False

    # ------------------------------------------------------------ one document
    def open_copy(self, staged: Path, copy: Path):
        w = self.app
        doc = w.Documents.Open(FileName=str(staged), ConfirmConversions=False, ReadOnly=True,
                               AddToRecentFiles=False, PasswordDocument="sk-no-password",  # a protected file fails, never prompts
                               Revert=False, Visible=True, NoEncodingDialog=True)
        doc.SaveAs2(FileName=str(copy), FileFormat=WD_FORMAT_DOCX, AddToRecentFiles=False)
        return doc


def _stories(doc):
    for s in doc.StoryRanges:
        r = s
        while r is not None:
            if r.StoryType in TEXT_STORIES:
                yield r
            r = r.NextStoryRange


def _find_args(literal: str, whole: bool) -> dict:
    return dict(FindText=literal.replace("^", "^^"), MatchCase=True, MatchWholeWord=whole,
                MatchWildcards=False, MatchSoundsLike=False, MatchAllWordForms=False,
                Forward=True, Wrap=WD_FIND_STOP, Format=False)


def _replace_all(story, literal: str, repl: str, whole: bool) -> None:
    r = story.Duplicate
    f = r.Find
    f.ClearFormatting()
    f.Replacement.ClearFormatting()
    f.Execute(ReplaceWith=repl.replace("^", "^^"), Replace=WD_REPLACE_ALL, **_find_args(literal, whole))


def _in_citation(story, start: int, end: int) -> bool:
    for fld in story.Fields:
        if fld.Type not in CITATION_FIELDS:
            continue
        code = fld.Code
        try:
            last = fld.Result.End
        except Exception:  # noqa: BLE001
            last = code.End
        if code.Start - 1 <= start and end <= last + 1:
            return True
    return False


def _replace_nim(story, literal: str) -> int:
    """Find loop (not ReplaceAll): a hit inside a citation field is left alone."""
    n = 0
    r = story.Duplicate
    for _ in range(100000):
        f = r.Find
        f.ClearFormatting()
        if not f.Execute(**_find_args(literal, True)):
            break
        if not _in_citation(story, r.Start, r.End):
            r.Text = NIM_GANTI
            n += 1
        r.Collapse(WD_COLLAPSE_END)
    return n


def anonymise_doc(doc, ganti: dict[str, str]) -> Counter:
    cnt: Counter = Counter()
    doc.TrackRevisions = False                       # replacements are plain edits, never revisions
    for name in BUILTIN_PROPS:
        try:
            doc.BuiltInDocumentProperties(name).Value = ""
        except Exception:  # noqa: BLE001
            pass
    props = doc.CustomDocumentProperties
    for i in range(props.Count, 0, -1):
        props(i).Delete()
    if doc.Comments.Count:
        doc.DeleteAllComments()
    doc.RemovePersonalInformation = True             # Author / Last Author / revision authors on save
    for sec in doc.Sections:                         # R1: never checked; often names and campus
        for i in (1, 2, 3):
            for hf in (sec.Headers(i), sec.Footers(i)):
                try:                                 # also a first-page / even-page part that is
                    if not hf.LinkToPrevious:        # switched off (Exists False) but still in the file
                        hf.Range.Text = ""
                except Exception:  # noqa: BLE001
                    pass
    for story in _stories(doc):
        hits = sensitive_hits(story.Text)
        for kind, literal in dict.fromkeys(hits):    # distinct, in order
            if kind == "nim":
                cnt["nim"] += _replace_nim(story, literal)
            else:
                cnt[kind] += sum(1 for k, x in hits if (k, x) == (kind, literal))
                _replace_all(story, literal, REPLACEMENT[kind], False)
        for fld in story.Fields:                      # mailto: / tel: in hyperlink codes
            if fld.Type == HYPERLINK_FIELD:
                code = fld.Code.Text
                new, c = anon_text(code, {})
                if new != code:
                    fld.Code.Text = new
                    cnt.update(c)
        for asli, pengganti in ordered_ganti(ganti):
            n = len(_whole(asli).findall(story.Text))
            if n:
                _replace_all(story, asli, pengganti, True)
                cnt["ganti"] += n
    return cnt


def analyse_doc(app, doc) -> tuple[int, list[str]]:
    """Checkable words (word tokens of the non-skip paragraphs) and the texts outside the
    bibliography zone, from the engine's own paragraph walk (SK_EYD_Paras + SK_EYD_Tokens)."""
    doc.Activate()
    paras = json.loads(app.Run("SK_EYD_Paras") or "[]")
    words, texts = 0, []
    for p in paras:
        text = str(p.get("text") or "")
        if p.get("skipWhy") != "pustaka":
            texts.append(text.replace("￼", " "))
        if p.get("zone") != "skip" and text.strip():
            toks = json.loads(app.Run("SK_EYD_Tokens", text) or "[]")
            words += sum(1 for t in toks if t.get("k") == "w")
    return words, texts


# ---------------------------------------------------------------- commands
def intake(src: Path, out: Path, izin: Path, ganti_path: Path | None) -> dict:
    ganti = read_ganti(ganti_path)
    files = sorted(p for p in src.iterdir()
                   if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"))
    if not files:
        raise SystemExit(f"--src {src}: tidak ada berkas .docx")
    if not DOTM.exists():
        raise SystemExit("dist/SkripsiKit.dotm tidak ada: jalankan dulu python tools/build.py (di bawah word.lock)")
    (out / "anon").mkdir(parents=True, exist_ok=True)
    today = dt.date.today().isoformat()
    record = {"izin": izin.read_text(encoding="utf-8-sig").strip(), "dibuat": today,
              "ganti_tsv": str(ganti_path.resolve()) if ganti_path else "", "berkas": []}
    shutil.copy2(izin, out / "izin.txt")
    candidates: dict[str, list[str]] = {}
    tmp = Path(tempfile.mkdtemp(prefix="sk-nyata-"))
    try:
        with Session(tmp) as s:
            seen = set()
            for i, path in enumerate(files, 1):
                h = sha256(path)
                short = h[:8]
                if short in seen:
                    print(f"  berkas {i}: salinan ganda ({short}), dilewati")
                    continue
                seen.add(short)
                staged = tmp / f"src-{short}.docx"
                shutil.copyfile(path, staged)        # Word never opens the owner's folder
                work = tmp / f"anon-{short}.docx"    # anonymised in temp; moved to anon/ only on success
                copy = out / "anon" / f"{short}.docx"
                copy.unlink(missing_ok=True)         # a re-run never leaves an older copy behind
                doc = s.open_copy(staged, work)
                try:
                    cnt = anonymise_doc(doc, ganti)
                    doc.Save()
                    words, texts = analyse_doc(s.app, doc)
                    for w in name_candidates(texts, lambda x: bool(s.app.Run("SK_EYD_Known", x))):
                        candidates.setdefault(w, []).append(short)
                finally:
                    doc.Close(WD_DO_NOT_SAVE)
                    doc = None
                staged.unlink(missing_ok=True)
                if sha256(path) != h:
                    raise SystemExit(f"berkas sumber {i} berubah selama intake")
                shutil.move(str(work), str(copy))
                record["berkas"].append({"sha256_asli": h, "sha256_salinan": sha256(copy), "kata": words,
                                         "ganti": {k: cnt.get(k, 0) for k in KINDS}, "tanggal": today})
                print(f"  {short}: {words} kata, penggantian {dict(cnt) or '-'}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    (out / "catatan.json").write_text(json.dumps(record, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    lines = [f"# {KANDIDAT_WARNING}",
             "# Salinan masih memuat revisi terlacak; teks terhapus bisa memuat nama asli.",
             "# Kandidat nama: kata berhuruf kapital yang tidak dikenal leksikon, >= 3 kali di luar daftar pustaka.",
             "# Tambahkan yang memang nama ke berkas --ganti (asli<TAB>pengganti), lalu jalankan intake lagi.",
             "# kata<TAB>berkas"]
    lines += [f"{w}\t{','.join(fs)}" for w, fs in sorted(candidates.items())]
    (out / "kandidat-nama.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    total = sum(b["kata"] for b in record["berkas"])
    print(f"{len(record['berkas'])} berkas, {total} kata terperiksa, {len(candidates)} kandidat nama "
          f"-> {out / 'kandidat-nama.txt'}")
    if total < MIN_WORDS:
        print(f"KURANG: {total} < {MIN_WORDS} kata terperiksa")
    return record


def scrub_izin(text: str, ganti: dict[str, str]) -> str:
    """The izin text as it goes into the committed record: e-mail, phone and NIM always replaced, and
    the owner's --ganti names too (review I1: no real person of the corpus is named in the repo)."""
    return anon_text(text, ganti)[0]


def record_md(out: Path, doc: Path, ganti: dict[str, str] | None = None) -> str:
    """Writes the record. ganti None = the --ganti TSV that intake used (path kept in catatan.json)."""
    data = json.loads((out / "catatan.json").read_text(encoding="utf-8"))
    if ganti is None:
        stored = str(data.get("ganti_tsv") or "")
        if stored and not Path(stored).is_file():
            raise SystemExit(f"TSV --ganti dari intake ({stored}) tidak ada lagi; berikan record --ganti <tsv>")
        ganti = read_ganti(Path(stored)) if stored else {}
    rows = data.get("berkas", [])
    total = sum(int(b["kata"]) for b in rows)
    izin = [("> " + l) if l.strip() else ">" for l in scrub_izin(str(data.get("izin", "")), ganti).splitlines()]
    print("Teks izin yang akan masuk ke repo (periksa sebelum git add):")
    print("\n".join(izin))
    lines = ["# Korpus skripsi nyata (uji negatif EYD, P5a)", "",
             f"Dicatat {data.get('dibuat', '')} dengan `python tools/eyd_nyata.py record`.", "",
             "## Sumber dan izin", "", "Disalin dari berkas izin pemilik:", ""] + izin + [
             "", "## Berkas", "",
             "| Hash (8) | Kata terperiksa | Ganti | Surel | Telepon | NIM |",
             "|---|---:|---:|---:|---:|---:|"]
    for b in rows:
        g = b.get("ganti", {})
        lines.append(f"| `{b['sha256_asli'][:8]}` | {int(b['kata'])} | " +
                     " | ".join(str(int(g.get(k, 0))) for k in KINDS) + " |")
    lines += ["", f"Total: {len(rows)} berkas, {total} kata terperiksa"
              + ("" if total >= MIN_WORDS else f" (kurang dari {MIN_WORDS})") + ".", "",
              "Hash = 8 digit heksadesimal pertama sha256 berkas asli; sha256 lengkap asli dan salinan ada di "
              "`catatan.json` folder kerja.", "", NO_TEXT_LINE, ""]
    text = "\n".join(lines)
    doc.parent.mkdir(parents=True, exist_ok=True)
    doc.write_text(text, encoding="utf-8")
    return text


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("intake", help="anonimkan folder .docx pemilik ke folder kerja di luar repo")
    a.add_argument("--src", required=True, type=Path, help="folder .docx pemilik (hanya dibaca)")
    a.add_argument("--out", required=True, type=Path,
                   help=f"folder kerja di luar repo, mis. {default_out()}")
    a.add_argument("--izin", required=True, type=Path,
                   help="berkas teks izin: pemberi teks, pemberi izin, tanggal, cakupan "
                        "('pengujian internal SkripsiKit, tidak disebarkan')")
    a.add_argument("--ganti", type=Path, help="TSV pemilik asli<TAB>pengganti (nama, kampus)")
    a.add_argument("--no-lock", action="store_true", help="pemanggil sudah memegang .superpowers/word.lock")
    r = sub.add_parser("record", help="tulis docs/research/eyd/korpus-nyata.md dari <out>/catatan.json")
    r.add_argument("--out", required=True, type=Path)
    r.add_argument("--doc", type=Path, default=RECORD, help="berkas catatan (bawaan: %(default)s)")
    r.add_argument("--ganti", type=Path,
                   help="TSV asli<TAB>pengganti untuk teks izin (bawaan: TSV yang dipakai intake)")
    args = ap.parse_args(argv)

    if args.cmd == "record":
        if not (args.out / "catatan.json").is_file():
            ap.error(f"{args.out / 'catatan.json'} tidak ada; jalankan intake dulu")
        if args.ganti is not None and not args.ganti.is_file():
            ap.error(f"--ganti {args.ganti} tidak ada")
        record_md(args.out, args.doc, read_ganti(args.ganti) if args.ganti else None)
        print(f"ditulis: {args.doc}")
        return 0

    src, out = args.src.resolve(), args.out.resolve()
    if inside(out, ROOT):
        ap.error(f"--out {out} ada di dalam repo {ROOT}; pilih folder di luar repo, mis. {default_out()}")
    if not src.is_dir():
        ap.error(f"--src {src} bukan folder")
    if inside(out, src) or inside(src, out):
        ap.error("--out dan --src tidak boleh bertumpuk")
    if not args.izin.is_file() or not args.izin.read_text(encoding="utf-8-sig").strip():
        ap.error(f"--izin {args.izin}: berkas izin tidak ada atau kosong")
    if args.ganti is not None and not args.ganti.is_file():
        ap.error(f"--ganti {args.ganti} tidak ada")
    read_ganti(args.ganti)                           # format errors before Word starts
    from wordsession import LeftoverGuard
    if not args.no_lock:
        from run_tests import acquire_lock, release_lock
        acquire_lock("eyd_nyata intake")
    try:
        with LeftoverGuard("eyd_nyata"):
            intake(src, out, args.izin, args.ganti)
    finally:
        if not args.no_lock:
            release_lock()
    return 0


if __name__ == "__main__":
    sys.exit(main())
