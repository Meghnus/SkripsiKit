"""EYD checker Spike 4 driver: text extraction and offset mapping (questions 1-6 of Task 4). Findings, not product
code.

    python docs/research/eyd/spikes/probes/spike4.py OUT_DIR [--seed N] [--keep-docs]

* Builds the probe template from spike4.bas with make_probe.py (private hidden Word; AccessVBOM is set only for
  that build and put back by tools/vbom.py).
* Starts ONE private hidden Word with DispatchEx (tools/wordsession.start_word), remembers its pid and only ever
  quits / waits for / kills that pid. No keyboard or mouse input. STARTUP templates are unloaded in this process
  only. Speller APIs are never called. No Word option is set except View.ShowFieldCodes, which is read first and
  put back (it persists app-wide); registry keys of Word options are compared before/after and reported.
* Holds .superpowers/word.lock (house rule) for the whole run. %APPDATA%\\Microsoft\\Bibliography\\Sources.xml is
  hashed, backed up (crash-safe) and put back byte for byte, or deleted when it did not exist. The probe never
  calls Bibliography.Sources.Add (Word writes that file when a CITATION field is updated after it).
* Fixture A holds every construct of question 5 (see build_constructs). Fixture B is a ~30,000-word document
  (question 1-4 timings).
* The probe's segment walk (Spike4_Extract) returns, per paragraph, the engine text and its map. 100 spans in
  checkable text (forced: >= 10 across a formatting-run boundary, >= 5 right after a hyperlink, >= 5 right after
  a smart tag) are mapped by Spike4_MapSpan and checked with doc.Range(a, b).Text == span, with field codes
  hidden and shown.
Exit 0 = every pass criterion met. Results: OUT_DIR/spike4-results.json.
"""
from __future__ import annotations

import argparse
import base64
import gc
import hashlib
import json
import os
import random
import struct
import subprocess
import sys
import tempfile
import time
import winreg
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[4]
for p in (ROOT / "tools", ROOT / "tests", HERE):
    sys.path.insert(0, str(p))

import pythoncom  # noqa: E402

from make_probe import make_probe  # noqa: E402
from vbadialog import DialogWatchdog  # noqa: E402
from vbom import wait_exit, word_pids  # noqa: E402
from wordsession import start_word  # noqa: E402

PH = "\ufffc"
REC, FLD = "\ue000", "\ue001"                  # record / field separators of the probe output
APPDATA = Path(os.environ["APPDATA"])
WORD_DIR = APPDATA / "Microsoft" / "Word"
NORMAL = APPDATA / "Microsoft" / "Templates" / "Normal.dotm"
SOURCES = APPDATA / "Microsoft" / "Bibliography" / "Sources.xml"   # Word's master source list (owner data)
SOURCES_BACKUP = Path(tempfile.gettempdir()) / "skripsikit-spike4-sources-backup.json"
REG_KEYS = [r"Software\Microsoft\Office\16.0\Word\Options",
            r"Software\Microsoft\Shared Tools\Proofing Tools\1.0\Office",
            r"Software\Microsoft\Office\16.0\Word\Security"]
WD_FIELD_EMPTY, WD_FIELD_HYPERLINK = -1, 88
CSL = ('{"citationID":"a1b2c3","properties":{"noteIndex":0},"citationItems":[{"id":"ITEM-1","itemData":{"type":'
       '"article-journal","title":"Analisis hasil belajar siswa","author":[{"family":"Ali","given":"A."}],'
       '"issued":{"date-parts":[["2020"]]}},"uris":["http://www.mendeley.com/documents/?uuid=0000"]}],'
       '"mendeley":{"formattedCitation":"(Ali, 2020)","plainTextFormattedCitation":"(Ali, 2020)"},'
       '"schema":"https://github.com/citation-style-language/schema/raw/master/csl-citation.json"}')
ZOT = '{"citationID":"z9","properties":{"formattedCitation":"(Budi, 2019)"},"citationItems":[{"id":7}]}'
ENC = ('<EndNote><Cite><Author>Citra</Author><Year>2018</Year><RecNum>3</RecNum><DisplayText>(Citra, 2018)'
       '</DisplayText></Cite></EndNote>')
SMART_PKG = ('<?xml version="1.0" standalone="yes"?><?mso-application progid="Word.Document"?>'
             '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
             '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
             '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
             'officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>'
             '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.'
             'wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/'
             'wordprocessingml/2006/main"><w:body>{body}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>')
ST_URI = "urn:schemas-microsoft-com:office:smarttags"


def st_par(parts) -> str:
    """parts: list of plain strings and (element, text) tuples -> one w:p with w:smartTag elements."""
    out = []
    for p in parts:
        if isinstance(p, tuple):
            out.append(f'<w:smartTag w:uri="{ST_URI}" w:element="{p[0]}"><w:r><w:t xml:space="preserve">{p[1]}'
                       '</w:t></w:r></w:smartTag>')
        else:
            out.append(f'<w:r><w:t xml:space="preserve">{p}</w:t></w:r>')
    return "<w:p>" + "".join(out) + "</w:p>"


SMART_PARAS = [["Penelitian dilakukan di kota ", ("City", "Bandung"), " pada musim hujan."],
               ["Kampus itu berada di ", ("place", "Jawa Barat"), " dan ", ("City", "Garut"), " juga."],
               ["Data dikumpulkan pada ", ("date", "1 Januari 2020"), " oleh tim peneliti."]]
SMART_WORDS = ["Bandung", "Jawa Barat", "Garut", "1 Januari 2020"]
# words split over several formatting runs: (needle, offset of the run boundary inside the needle, run attr)
RUN_WORDS = [("olah", 2, "Bold"), ("pendidikan", 3, "Italic"), ("masyarakat", 2, "Underline"),
             ("penelitian", 2, "Color"), ("katanya", 4, "Size"), ("sekolah", 3, "Bold"),
             ("berdasarkan", 5, "Italic"), ("pembelajaran", 6, "Bold")]
VOCAB = ("penelitian siswa guru sekolah hasil analisis data metode kualitatif kuantitatif pembelajaran kelas "
         "nilai belajar teori kajian pustaka responden angket wawancara observasi dokumentasi validitas "
         "reliabilitas uji hipotesis variabel pengaruh hubungan signifikan populasi sampel teknik pengumpulan "
         "instrumen langkah tahap proses kegiatan pendidikan masyarakat program evaluasi pengembangan model "
         "media materi peserta didik kemampuan berpikir kritis kreatif motivasi minat prestasi lingkungan "
         "budaya bahasa indonesia daerah kota desa pemerintah kebijakan ekonomi sosial kesehatan teknologi "
         "informasi komunikasi digital sistem aplikasi pengguna kepuasan kualitas layanan dan yang di ke dari "
         "untuk dengan pada adalah ini itu juga dalam tidak akan dapat oleh sebagai karena sehingga bahwa").split()


# ------------------------------------------------------------------ house checks
def sha(p: Path):
    return hashlib.sha256(p.read_bytes()).hexdigest() if p.exists() else None


def reg_values(path: str) -> dict:
    out = {}
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
            for i in range(winreg.QueryInfoKey(k)[1]):
                n, v, t = winreg.EnumValue(k, i)
                out[n] = v.hex() if isinstance(v, bytes) else v
    except OSError:
        pass
    return out


def recovery_files() -> dict:
    out = {}
    if WORD_DIR.exists():
        for p in WORD_DIR.iterdir():
            n = p.name.lower()
            if n.endswith(".asd") or n.startswith(("~wra", "~wrl")):
                out[p.name] = p.stat().st_mtime
    return out


def house() -> dict:
    return {"normal": sha(NORMAL), "sources": sha(SOURCES), "reg": {k: reg_values(k) for k in REG_KEYS},
            "recovery": recovery_files()}


class WordLock:
    """House rule "Word lock": .superpowers/word.lock is created exclusively before any Word use and deleted
    afterwards. A lock older than 45 min while no WINWORD runs is stale and is taken over."""
    PATH = ROOT / ".superpowers" / "word.lock"

    def __init__(self, task: str):
        self.text = f"{task} {time.strftime('%Y-%m-%d %H:%M:%S')} pid={os.getpid()}"
        self.held = False

    def acquire(self):
        while True:
            try:
                fd = os.open(self.PATH, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="utf-8") as f:
                    f.write(self.text + "\n")
                self.held = True
                return
            except FileExistsError:
                try:
                    age = time.time() - self.PATH.stat().st_mtime
                except OSError:
                    continue                          # released between the two calls
                if age > 45 * 60 and not word_pids():
                    note(f"word.lock is stale ({age / 60:.0f} min, no WINWORD): taking it over")
                    self.PATH.unlink(missing_ok=True)
                    continue
                note(f"word.lock held: {self.PATH.read_text(encoding='utf-8', errors='replace').strip()}; waiting")
                time.sleep(30)

    def release(self):
        if self.held:
            try:
                if self.PATH.read_text(encoding="utf-8").strip() == self.text:
                    self.PATH.unlink()
            except OSError:
                pass
            self.held = False


class SourcesGuard:
    """%APPDATA%\\Microsoft\\Bibliography\\Sources.xml is backed up (memory + crash backup in %TEMP%) before any
    Word starts and put back byte for byte afterwards (deleted when it did not exist). A run that was killed is
    repaired by the next run before anything else, as the .lex / registry backups of Spikes 3 and 5 are. The probe
    never calls Bibliography.Sources.Add, so this is a safety net only."""

    def __init__(self):
        self.recovered = None
        if SOURCES_BACKUP.exists():
            self.recovered = self._put(json.loads(SOURCES_BACKUP.read_text(encoding="utf-8")))
            SOURCES_BACKUP.unlink()
        self.state = {"existed": SOURCES.exists(),
                      "b64": base64.b64encode(SOURCES.read_bytes()).decode() if SOURCES.exists() else None}
        self.sha = sha(SOURCES)
        SOURCES_BACKUP.write_text(json.dumps(self.state), encoding="utf-8")

    @staticmethod
    def _put(state: dict) -> str:
        if state["existed"]:
            data = base64.b64decode(state["b64"])
            if not SOURCES.exists() or SOURCES.read_bytes() != data:
                SOURCES.parent.mkdir(parents=True, exist_ok=True)
                SOURCES.write_bytes(data)
                return "restored"
            return "unchanged"
        if SOURCES.exists():
            SOURCES.unlink()
            return "deleted"
        return "absent"

    def restore(self) -> dict:
        """Call only after our Word has exited (Word rewrites the file on exit)."""
        action = self._put(self.state)
        ok = sha(SOURCES) == self.sha
        if ok:
            SOURCES_BACKUP.unlink(missing_ok=True)
        return {"action": action, "sha_ok": ok, "recovered_previous": self.recovered}


def note(msg: str):
    print(f"{time.strftime('%H:%M:%S')} {msg}", flush=True)


def png(path: Path):
    raw = b"".join(b"\x00" + b"\x20\x60\xc0" * 8 for _ in range(8))

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xffffffff)
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 8, 8, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def add_note(coll, rng, text: str):
    """Footnotes/Endnotes.Add ignores its Text argument through late-bound COM (probed): set the text after."""
    n = coll.Add(rng)
    n.Range.Text = text
    return n


# ------------------------------------------------------------------ fixture A: every construct
class Builder:
    def __init__(self, d):
        self.d = d
        self.first = True
        self.log: list[str] = []

    def para(self, text: str) -> int:
        """Append a paragraph; return its start position."""
        d = self.d
        if self.first:
            d.Content.Text = text
            self.first = False
            return 0
        d.Content.InsertParagraphAfter()
        e = d.Content
        e.Collapse(0)
        e.InsertAfter(text)
        return d.Paragraphs.Last.Range.Start

    def rng(self, a: int, b: int | None = None):
        return self.d.Range(a, a if b is None else b)

    def field_with_result(self, pos: int, code: str, result: str):
        """Mendeley-like field: Fields.Add with wdFieldEmpty, then the code is swapped (keeps the result)."""
        f = self.d.Fields.Add(self.rng(pos), WD_FIELD_EMPTY, f'QUOTE "{result}"', False)
        f.Code.Text = f" {code} "
        return f

    def gaps(self, s: int, text: str) -> list[int]:
        """Document positions between the two spaces of every double space in text (field insertion points)."""
        out, i = [], text.find("  ")
        while i >= 0:
            out.append(s + i + 1)
            i = text.find("  ", i + 2)
        return out

    def at(self, s: int, text: str, needle: str, end: bool = False) -> int:
        i = text.index(needle)
        return s + i + (len(needle) if end else 0)


def build_constructs(w, d, scratch: Path) -> dict:
    b = Builder(d)
    info: dict = {"notes": []}
    # 1-4 citation fields (ADDIN with results; one ADDIN without a result as Fields.Add leaves it)
    s = b.para("Menurut penelitian terdahulu  hasilnya sangat baik.")
    d.Bookmarks.Add("bm1", b.rng(s + 19, s + 28))                      # "terdahulu"
    b.field_with_result(s + 29, "ADDIN CSL_CITATION " + CSL, "(Ali, 2020)")
    s = b.para("Kajian lain  menunjukkan hal serupa.")
    b.field_with_result(s + 12, "ADDIN ZOTERO_ITEM CSL_CITATION " + ZOT, "(Budi, 2019)")
    s = b.para("Data awal  juga mendukung temuan ini.")
    b.field_with_result(s + 10, "ADDIN EN.CITE " + ENC, "(Citra, 2018)")
    s = b.para("Sitasi kosong  tetap aman di sini.")
    d.Fields.Add(b.rng(s + 14), WD_FIELD_EMPTY, "ADDIN CSL_CITATION " + CSL, False)
    # 5 CITATION: code swapped into a QUOTE field. Never Bibliography.Sources.Add: updating a CITATION field
    # after it makes Word write the source into the owner's %APPDATA%\Microsoft\Bibliography\Sources.xml
    # (runs 1-6 did, the controller removed the file). This path has no invisible SDT wrapper; the wrapper of a
    # real Word citation was covered in runs 1-6 and is handled by ReadPiece's length bisection.
    s = b.para("Sumber bawaan  dikutip di sini.")
    b.field_with_result(s + 14, "CITATION Ali20 \\l 1057", "(Ali, 2020)")
    # 6 SEQ (shown and \h), 7 REF, 8 nested
    t6 = "Tabel  berisi data penelitian dan Gambar  tersembunyi nomornya."
    s = b.para(t6)
    g = b.gaps(s, t6)
    d.Fields.Add(b.rng(g[1]), WD_FIELD_EMPTY, "SEQ Gambar \\h", False)
    d.Fields.Add(b.rng(g[0]), WD_FIELD_EMPTY, "SEQ Tabel \\* ARABIC", False)
    s = b.para("Lihat bagian  untuk rincian lanjut.")
    d.Fields.Add(b.rng(s + 13), WD_FIELD_EMPTY, "REF bm1 \\h", False)
    s = b.para("Nomor  ini bersarang dalam kutipan.")
    outer = d.Fields.Add(b.rng(s + 6), WD_FIELD_EMPTY, 'QUOTE "Tabel "', False)
    d.Fields.Add(b.rng(outer.Code.End - 2), WD_FIELD_EMPTY, "SEQ Tabel \\* ARABIC", False)
    outer.Update()
    # 9 footnote and endnote reference marks (and a field and two paragraphs inside notes)
    t9 = "Pernyataan ini didukung data yang kuat."
    s = b.para(t9)
    add_note(d.Endnotes, b.rng(b.at(s, t9, "data", True)), "CATAKHIR1 sumber data primer.")
    add_note(d.Footnotes, b.rng(s + 14), "CATKAKI1 penjelasan istilah pertama.")
    s = b.para("Kalimat kedua dan ketiga cukup jelas.")
    add_note(d.Footnotes, b.rng(s + 24), "CATKAKI3 baris satu.")
    add_note(d.Footnotes, b.rng(s + 13), "CATKAKI2 lihat juga  di sana.")
    fn2 = d.Footnotes(2).Range
    fn2s = fn2.Start
    ins = fn2.Duplicate
    ins.SetRange(fn2s + fn2.Text.index("  ") + 1, fn2s + fn2.Text.index("  ") + 1)
    fn2.Fields.Add(ins, WD_FIELD_EMPTY, 'QUOTE "(Dewi, 2021)"', False)
    f3 = d.Footnotes(3).Range
    f3.InsertParagraphAfter()
    f3 = d.Footnotes(3).Range
    f3.InsertAfter("CATKAKI3B baris dua.")
    s = b.para("Ringkasan akhir bab ini.")
    add_note(d.Endnotes, b.rng(s + 15), "CATAKHIR2 catatan penutup.")
    info["fn2_start"] = fn2s
    # 10 table cells
    b.para("Tabel berikut memuat data.")
    d.Content.InsertParagraphAfter()
    t = d.Tables.Add(d.Paragraphs.Last.Range, 2, 2)
    for (r, c), txt in {(1, 1): "sel pertama berisi kata", (1, 2): "sel kedua juga",
                        (2, 1): "baris kedua kolom satu", (2, 2): "kolom terakhir tabel"}.items():
        t.Cell(r, c).Range.Text = txt
    b.para("Paragraf sesudah tabel ini.")
    # 11 inline shape
    png(scratch / "spike4-tiny.png")
    s = b.para("Gambar  menunjukkan alur penelitian.")
    d.InlineShapes.AddPicture(str(scratch / "spike4-tiny.png"), False, True, b.rng(s + 7))
    # 12 content controls (rich text, plain text)
    s = b.para("Isian nama siswa dan kelas diisi oleh guru.")
    d.ContentControls.Add(1, b.rng(s + 21, s + 26))                    # plain text: "kelas"
    d.ContentControls.Add(0, b.rng(s + 6, s + 16))                     # rich text: "nama siswa"
    # 13 OMath
    s = b.para("Rumus x=y+1 digunakan dalam analisis data.")
    om = d.OMaths.Add(b.rng(s + 6, s + 11))
    om.OMaths(1).BuildUp()
    # 14 hidden text: mid, end, whole paragraph
    s = b.para("Hasil RAHASIA penelitian ini tinggi sekali.")
    b.rng(s + 6, s + 14).Font.Hidden = True
    s = b.para("PARAGRAFTERSEMBUNYI semua isinya.")
    b.rng(s, s + 33).Font.Hidden = True
    s = b.para("Akhir kalimat ini RAHASIAJUGA")
    b.rng(s + 18, s + 29).Font.Hidden = True
    # 15 tracked insertion and deletion
    s = b.para("Hasil sangat tinggi menurut data.")
    d.TrackRevisions = True
    b.rng(s + 20).InsertAfter("sekali ")
    b.rng(s + 6, s + 13).Delete()
    d.TrackRevisions = False
    # 16 optional hyphen, non-breaking hyphen, nbsp
    b.para("Kata pe\x1fnelitian non\x1eformal dan 10\xa0kg beras.")
    # 17 words over several formatting runs (R1)
    s = b.para("Kegiatan olah raga dalam pendidikan masyarakat menurut penelitian katanya di sekolah "
               "berdasarkan pembelajaran aktif.")
    txt = d.Paragraphs.Last.Range.Text
    for needle, cut, attr in RUN_WORDS:
        i = txt.index(needle)
        r = b.rng(s + i, s + i + cut)
        if attr == "Color":
            r.Font.Color = 255
        elif attr == "Size":
            r.Font.Size = 14
        elif attr == "Underline":
            r.Font.Underline = 1
        else:
            setattr(r.Font, attr, True)
    # 18 HYPERLINK field around a word; AutoFormat-made hyperlink (same mechanism as AutoCorrect's)
    t18 = "Silakan lihat situs ini untuk data lengkap dan kunjungi laman lalu baca."
    s = b.para(t18)
    a = b.at(s, t18, "laman")
    d.Hyperlinks.Add(Anchor=b.rng(a, a + 5), Address="http://contoh.ac.id/laman")
    a = b.at(s, t18, "situs")
    d.Hyperlinks.Add(Anchor=b.rng(a, a + 5), Address="http://contoh.ac.id/")
    sd = w.Documents.Add()
    info["autoformat_replace_hyperlinks"] = bool(w.Options.AutoFormatReplaceHyperlinks)
    sd.Content.Text = "Data tersedia di http://contoh.ac.id/data untuk umum."
    sd.Content.AutoFormat()
    info["autoformat_hyperlinks"] = sd.Hyperlinks.Count
    s = b.para("")
    b.rng(s).FormattedText = sd.Range(0, sd.Content.End - 1).FormattedText
    sd.Close(0)
    # 19 smart tags (InsertXML)
    st0 = d.Content.End - 1
    for parts in SMART_PARAS:
        s = b.para("")
        b.rng(s).InsertXML(SMART_PKG.replace("{body}", st_par(parts)))
    # remove the empty paragraphs InsertXML may leave behind
    for i in range(d.Paragraphs.Count, 0, -1):
        r = d.Paragraphs(i).Range
        if r.Start < st0:
            break
        if r.Text == "\r" and i < d.Paragraphs.Count:
            r.Delete()
    xml = d.Content.WordOpenXML
    info["smarttags_in_wordopenxml"] = xml.count("<w:smartTag ")
    # 20 italic runs inside a paragraph
    s = b.para("Istilah in situ dan et al. sering dipakai dalam tulisan ilmiah.")
    b.rng(s + 8, s + 15).Italic = True
    b.rng(s + 20, s + 26).Italic = True
    # 21 comment
    s = b.para("Kalimat ini diberi komentar oleh dosen.")
    d.Comments.Add(b.rng(s + 8, s + 11), "Perbaiki kalimat ini.")
    # 22 text box and header / footer holding finding words (never listed, R1)
    d.Shapes.AddTextbox(1, 72, 500, 220, 40).TextFrame.TextRange.Text = "KATATEKSBOKS analisa di kotak teks."
    d.Sections(1).Headers(1).Range.Text = "KATAHEADER analisa di kepala halaman."
    d.Sections(1).Footers(1).Range.Text = "KATAFOOTER analisa di kaki halaman."
    # filler for random spans
    rnd = random.Random(7)
    for _ in range(6):
        b.para(" ".join(rnd.choice(VOCAB) for _ in range(18)).capitalize() + ".")
    d.Fields.Update()
    return info


# ------------------------------------------------------------------ fixture B: ~30,000 words
def build_big(w, words: int = 30000, seed: int = 11) -> tuple:
    rnd = random.Random(seed)
    paras, n = [], 0
    while n < words:
        k = rnd.randint(12, 38)
        paras.append(" ".join(rnd.choice(VOCAB) for _ in range(k)).capitalize() + ".")
        n += k
    d = w.Documents.Add()
    # empty paragraphs where tables go
    table_at = set(range(40, len(paras), max(1, len(paras) // 20)))
    lines = []
    for i, p in enumerate(paras):
        if i in table_at:
            lines.append("")
        lines.append(p)
    text = "\r".join(lines)
    d.Content.Text = text
    offs, o = [], 0
    for ln in lines:
        offs.append(o)
        o += len(ln) + 1
    # italic and bold runs (no shift)
    for i in range(0, len(lines), 9):
        ln = lines[i]
        if len(ln) > 30:
            a = rnd.randint(0, len(ln) - 20)
            d.Range(offs[i] + a, offs[i] + a + 12).Italic = True
    # constructs from the end so earlier offsets stay valid
    nf = nfoot = nt = 0
    for i in range(len(lines) - 1, -1, -1):
        ln = lines[i]
        if ln == "":
            t = d.Tables.Add(d.Range(offs[i], offs[i]), 3, 3)
            for c in range(1, 10):
                t.Range.Cells(c).Range.Text = " ".join(rnd.choice(VOCAB) for _ in range(3))
                n += 3
            nt += 1
            continue
        if i % 11 == 0:
            pos = offs[i] + ln.index(" ", len(ln) // 2)
            f = d.Fields.Add(d.Range(pos, pos), WD_FIELD_EMPTY, 'QUOTE "(Ali, 2020)"', False)
            f.Code.Text = " ADDIN CSL_CITATION " + CSL + " "
            nf += 1
        if i % 19 == 0:
            pos = offs[i] + len(ln) - 1
            add_note(d.Footnotes, d.Range(pos, pos), "Lihat " + " ".join(rnd.choice(VOCAB) for _ in range(8)))
            nfoot += 1
            n += 9
    return d, {"words": n, "paragraphs_text": len(paras), "fields": nf, "footnotes": nfoot, "tables": nt}


# ------------------------------------------------------------------ extraction result
def parse_extract(raw: str) -> tuple[dict, list[dict]]:
    parts = raw.split(REC)
    info = {}
    for kv in parts[0].split(";"):
        if "=" in kv:
            k, v = kv.split("=", 1)
            info[k] = v
    recs = []
    for i, line in enumerate(parts[1:], start=1):
        f = line.split(FLD)
        recs.append({"rec": i, "key": f[0], "idx": int(f[1]), "start": int(f[2]), "end": int(f[3]),
                     "inTable": f[4] == "1", "skip": f[5], "segs": f[6], "ph": f[7], "ital": f[8], "text": f[9]})
    return info, recs


def segs_of(rec) -> list[tuple[int, int, int]]:
    return [tuple(int(x) for x in s.split(":")) for s in rec["segs"].split(";") if s]


def ph_of(rec) -> list[tuple[int, int, int, str]]:
    out = []
    for s in rec["ph"].split(";"):
        if s:
            t, a, b, k = s.split(":")
            out.append((int(t), int(a), int(b), k))
    return out


def text_off(rec, docpos: int):
    for t, dpos, ln in segs_of(rec):
        if dpos <= docpos < dpos + ln:
            return t + docpos - dpos
    return None


def checkable(rec, off: int, ln: int) -> bool:
    """Span lies inside one segment and holds no placeholder."""
    if PH in rec["text"][off:off + ln]:
        return False
    return any(t <= off and off + ln <= t + n for t, _, n in segs_of(rec))


def main_recs(recs):
    return [r for r in recs if r["key"] == "m"]


def make_spans(d, recs, seed: int) -> list[dict]:
    rnd = random.Random(seed)
    spans: list[dict] = []
    m = main_recs(recs)

    def add(rec, off, ln, why):
        if off is None or ln < 1 or off < 0 or off + ln > len(rec["text"]):
            spans.append({"rec": rec["rec"], "off": off, "len": ln, "why": why, "bad": "cannot place"})
            return
        if not checkable(rec, off, ln):
            spans.append({"rec": rec["rec"], "off": off, "len": ln, "why": why, "bad": "not checkable",
                          "text": rec["text"][off:off + ln]})
            return
        spans.append({"rec": rec["rec"], "off": off, "len": ln, "why": why, "text": rec["text"][off:off + ln]})

    # across a formatting-run boundary: 2 spans per split word (>= 10)
    for needle, cut, _ in RUN_WORDS:
        rec = next(r for r in m if needle in r["text"] and "Kegiatan olah" in r["text"])
        i = rec["text"].index(needle)
        add(rec, i + cut - 1, 2, f"run:{needle}")
        add(rec, i, len(needle), f"run:{needle}")
    # right after a hyperlink (each placeholder of a HYPERLINK field; three hyperlinks)
    hl_starts = [f.Code.Start - 1 for f in d.Fields if f.Type == WD_FIELD_HYPERLINK]
    n_after = 0
    for rec in m:
        for t, a, b, k in ph_of(rec):
            if a in hl_starts:
                for ln in (1, 3, 6):
                    add(rec, t + 1, ln, "after-hyperlink")
                    n_after += 1
    # right after a smart tag
    for wd in SMART_WORDS:
        rec = next(r for r in m if wd in r["text"])
        i = rec["text"].index(wd) + len(wd)
        for ln in (1, 4):
            add(rec, i, ln, f"after-smarttag:{wd}")
    # right after other constructs (fields, cc, omath, shape, hidden, deleted, note marks)
    for rec in m:
        for t, a, b, k in ph_of(rec):
            if a not in hl_starts and t + 2 <= len(rec["text"]) and PH not in rec["text"][t + 1:t + 3]:
                add(rec, t + 1, 2, f"after-{k}")
    for needle in ("penelitian ini tinggi", "tinggi sekali menurut", "baris dua", "baris satu", "Akhir kalimat ini"):
        rec = next((r for r in recs if needle in r["text"]), None)
        if rec is not None:
            add(rec, rec["text"].index(needle), len(needle), f"gap-or-note:{needle}")
    # random spans in checkable text
    pool = [(r, t, n) for r in recs for t, _, n in segs_of(r) if n > 0]
    weights = [n for _, _, n in pool]
    tries = 0
    while len(spans) < 100 and tries < 10000:
        tries += 1
        rec, t, n = rnd.choices(pool, weights)[0]
        ln = rnd.randint(1, min(14, n))
        off = t + rnd.randint(0, n - ln)
        if checkable(rec, off, ln):
            add(rec, off, ln, "random")
    return spans


def story_obj(d, key: str):
    if key == "m":
        return d.Content
    return d.StoryRanges(2 if key.startswith("f") else 3)


def check_spans(w, d, spans, recs) -> dict:
    byrec = {r["rec"]: r for r in recs}
    ok = 0
    fails = []
    for sp in spans:
        if "bad" in sp:
            fails.append(sp)
            continue
        res = w.Run("Spike4_MapSpan", sp["rec"], sp["off"], sp["len"])
        if res == "x":
            fails.append({**sp, "bad": "no map"})
            continue
        a, b = (int(x) for x in res.split(":"))
        st = story_obj(d, byrec[sp["rec"]]["key"])
        r = st.Duplicate
        r.SetRange(a, b)
        got = r.Text
        if got == sp["text"]:
            ok += 1
        else:
            fails.append({**sp, "bad": "text differs", "got": got, "map": res})
    return {"ok": ok, "total": len(spans), "fails": fails}


def expect_texts(recs) -> dict:
    """Exact engine text of key paragraphs (F7: placeholders and gaps)."""
    want = {
        "Menurut penelitian terdahulu " + PH + " hasilnya sangat baik.": "addin csl",
        "Kajian lain " + PH + " menunjukkan hal serupa.": "addin zotero",
        "Data awal " + PH + " juga mendukung temuan ini.": "addin en.cite",
        "Sitasi kosong " + PH + " tetap aman di sini.": "addin without result",
        "Sumber bawaan " + PH + " dikutip di sini.": "citation",
        "Tabel " + PH + " berisi data penelitian dan Gambar " + PH + " tersembunyi nomornya.": "seq, seq \\h",
        "Lihat bagian " + PH + " untuk rincian lanjut.": "ref",
        "Nomor " + PH + " ini bersarang dalam kutipan.": "nested",
        "Pernyataan ini" + PH + " didukung data" + PH + " yang kuat.": "note marks",
        "Gambar " + PH + " menunjukkan alur penelitian.": "inline shape",
        "Isian " + PH + " dan " + PH + " diisi oleh guru.": "content controls",
        "Rumus " + PH + " digunakan dalam analisis data.": "omath",
        "Hasil penelitian ini tinggi sekali.": "hidden mid",
        "Akhir kalimat ini ": "hidden end",
        "Hasil tinggi sekali menurut data.": "tracked",
        "Kata pe\x1fnelitian non\x1eformal dan 10\xa0kg beras.": "special chars",
        "Silakan lihat " + PH + " ini untuk data lengkap dan kunjungi " + PH + " lalu baca.": "hyperlinks",
        "Data tersedia di " + PH + " untuk umum.": "autoformat hyperlink",
        "Penelitian dilakukan di kota Bandung pada musim hujan.": "smart tag",
        "Kalimat ini diberi komentar oleh dosen.": "comment (no character, no position)",
        "sel pertama berisi kata": "table cell",
    }
    texts = {r["text"] for r in recs}
    got = {}
    for t, label in want.items():
        got[label] = t in texts
        if not got[label]:
            near = [r["text"] for r in recs if t[:10].replace(PH, "") in r["text"]]
            got[label + " (got)"] = near[:2]
    return got


def expect_italic(recs) -> dict:
    """Italic runs in text coordinates: whole words "in situ" / "et al." and the italic part of split words."""
    out = {}
    r = next(x for x in recs if x["text"].startswith("Istilah in situ"))
    t = r["text"]
    want = f'{t.index("in situ")}:7;{t.index("et al.")}:6;'
    out["in situ, et al."] = {"want": want, "got": r["ital"], "ok": r["ital"] == want}
    r = next(x for x in recs if x["text"].startswith("Kegiatan olah"))
    t = r["text"]
    want = "".join(f"{t.index(n)}:{c};" for n, c, a in RUN_WORDS if a == "Italic")
    out["split words"] = {"want": want, "got": r["ital"], "ok": r["ital"] == want}
    return out


def run(out: Path, seed: int, keep_docs: bool) -> dict:
    res: dict = {"seed": seed}
    before = house()
    res["foreign_word_at_start"] = sorted(word_pids())
    res["foreign_seen"] = list(res["foreign_word_at_start"])
    probe = out / "spike4.dotm"
    note("building probe")
    t = time.perf_counter()
    make_probe(probe, [HERE / "spike4.bas"])
    res["build_s"] = round(time.perf_counter() - t, 1)
    pythoncom.CoInitialize()
    w, pids, guard = start_word()
    res["pids"] = sorted(pids)
    note(f"word pid {sorted(pids)}")
    dog = DialogWatchdog(pids).start()
    ad = d = big = None
    sfc_orig = None
    try:
        w.Visible = False
        w.DisplayAlerts = 0
        res["word"] = f"{w.Version}.{w.Build}"
        res["check_spelling_as_you_type"] = bool(w.Options.CheckSpellingAsYouType)
        unloaded = []
        for a in list(w.AddIns):
            try:
                if a.Installed and "STARTUP" in str(a.Path).upper():
                    a.Installed = False                  # this process only
                    unloaded.append(a.Name)
            except Exception:  # noqa: BLE001
                pass
        res["unloaded_startup"] = unloaded
        d = w.Documents.Add()
        sfc_orig = bool(d.ActiveWindow.View.ShowFieldCodes)
        res["show_field_codes_orig"] = sfc_orig
        d.ActiveWindow.View.ShowFieldCodes = False
        res["foreign_seen"] = sorted(set(res["foreign_seen"]) | (word_pids() - set(pids)))
        note("fixture A")
        res["fixture_a"] = build_constructs(w, d, out)
        if keep_docs:
            d.SaveAs2(str(out / "spike4-constructs.docx"), 16)
        ad = w.AddIns.Add(str(probe), True)
        res["ping"] = w.Run("Spike4_Ping")
        d.Activate()
        res["view"] = {"revisions_view": d.ActiveWindow.View.RevisionsView,
                       "markup_mode": d.ActiveWindow.View.MarkupMode,
                       "show_hidden": bool(d.ActiveWindow.View.ShowHiddenText),
                       "show_all": bool(d.ActiveWindow.View.ShowAll)}
        # ---- question 5: codes hidden
        note("extract (codes hidden)")
        d.Saved = True
        info, recs = parse_extract(w.Run("Spike4_Extract", 0))
        res["saved_after_extract"] = bool(d.Saved)
        res["extract_hidden_codes"] = info
        res["records"] = [{k: v for k, v in r.items()} for r in recs]
        res["expected_texts"] = expect_texts(recs)
        res["italic_exact"] = expect_italic(recs)
        res["skipped_detail"] = []
        for rec in recs:
            if rec["skip"]:
                st = story_obj(d, rec["key"])
                q = st.Duplicate
                cells = []
                for k in range(rec["start"], min(rec["end"], rec["start"] + 200)):
                    q.SetRange(k, k + 1)
                    cells.append(f"{k}:{q.Text!r}")
                res["skipped_detail"].append({"rec": rec["rec"], "text": rec["text"], "segs": rec["segs"],
                                              "ph": rec["ph"], "chars": " ".join(cells)})
        spans = make_spans(d, recs, seed)
        res["span_mix"] = {"total": len(spans),
                           "run_boundary": sum(s["why"].startswith("run:") for s in spans),
                           "after_hyperlink": sum(s["why"] == "after-hyperlink" for s in spans),
                           "after_smarttag": sum(s["why"].startswith("after-smarttag") for s in spans)}
        res["spans_codes_hidden"] = check_spans(w, d, spans, recs)
        res["spans"] = spans
        # ---- codes shown
        note("extract (codes shown)")
        d.ActiveWindow.View.ShowFieldCodes = True
        info2, recs2 = parse_extract(w.Run("Spike4_Extract", 0))
        res["extract_shown_codes"] = info2
        res["same_records_when_codes_shown"] = [(r["text"], r["segs"], r["ph"]) for r in recs] == \
                                               [(r["text"], r["segs"], r["ph"]) for r in recs2]
        res["spans_codes_shown"] = check_spans(w, d, spans, recs2)
        d.ActiveWindow.View.ShowFieldCodes = False
        # ---- hyperlink display text read as text (option for Task 22)
        info3, recs3 = parse_extract(w.Run("Spike4_Extract", 1))
        hl_spans = []
        for rec in recs3:
            for needle in ("situs", "laman", "http://contoh.ac.id/data"):
                if needle in rec["text"] and rec["key"] == "m":
                    i = rec["text"].index(needle)
                    hl_spans.append({"rec": rec["rec"], "off": i, "len": len(needle), "why": "hl-text:" + needle,
                                     "text": needle})
        res["hyperlink_text_mode"] = {"info": info3, "spans": check_spans(w, d, hl_spans, recs3),
                                      "texts": [r["text"] for r in recs3 if "lihat" in r["text"].lower()
                                                or "tersedia" in r["text"]]}
        # ---- question 6: story walk
        res["stories"] = w.Run("Spike4_Stories")
        keys = sorted({r["key"] for r in recs})
        alltext = "\n".join(r["text"] for r in recs)
        res["story_walk"] = {
            "keys": keys,
            "per_key": {k: [r["text"] for r in recs if r["key"] == k] for k in keys if k != "m"},
            "has_all_notes": all(x in alltext for x in ("CATKAKI1", "CATKAKI2", "CATKAKI3 ", "CATKAKI3B",
                                                       "CATAKHIR1", "CATAKHIR2")),
            "no_header_footer_textbox": not any(x in alltext for x in ("KATAHEADER", "KATAFOOTER", "KATATEKSBOKS")),
            "no_hidden_words": not any(x in alltext for x in ("RAHASIA", "PARAGRAFTERSEMBUNYI")),
            "main_has_no_note_text": not any("CATKAKI" in r["text"] or "CATAKHIR" in r["text"]
                                             for r in recs if r["key"] == "m"),
        }
        # ---- questions 1-4 (and a span check on the big document too)
        note("fixture B (30k words)")
        big, binfo = build_big(w)
        res["fixture_b"] = binfo
        big.Activate()
        res["foreign_seen"] = sorted(set(res["foreign_seen"]) | (word_pids() - set(pids)))
        note("perf")
        perf = w.Run("Spike4_Perf")
        res["perf_raw"] = perf
        note("extract big")
        t = time.perf_counter()
        infob, recsb = parse_extract(w.Run("Spike4_Extract", 0))
        res["extract_big"] = infob
        res["extract_big_python_roundtrip_ms"] = round((time.perf_counter() - t) * 1000)
        rnd = random.Random(seed + 1)
        pool = [(r, t0, n) for r in recsb for t0, _, n in segs_of(r) if n > 0]
        bsp = []
        while len(bsp) < 200:
            rec, t0, n = rnd.choice(pool)
            ln = rnd.randint(1, min(14, n))
            off = t0 + rnd.randint(0, n - ln)
            if checkable(rec, off, ln):
                bsp.append({"rec": rec["rec"], "off": off, "len": ln, "why": "big-random",
                            "text": rec["text"][off:off + ln]})
        res["spans_big"] = check_spans(w, big, bsp, recsb)
        res["big_keys"] = sorted({r["key"][0] for r in recsb})
        res["big_note_keys"] = len({r["key"] for r in recsb if r["key"] != "m"})
    finally:
        try:
            if ad is not None:
                ad.Installed = False
            ad = None
            from conftest import _forget_addin
            _forget_addin(w, probe)
        except Exception as exc:  # noqa: BLE001
            res["unload_error"] = str(exc)
        try:
            for doc in list(w.Documents):
                doc.Saved = True
                doc.Close(0)
        except Exception:  # noqa: BLE001
            pass
        if sfc_orig is not None:
            try:
                x = w.Documents.Add()
                x.ActiveWindow.View.ShowFieldCodes = sfc_orig
                x.Close(0)
                x = None
            except Exception as exc:  # noqa: BLE001
                res["sfc_restore_error"] = str(exc)
        try:
            w.NormalTemplate.Saved = True
        except Exception:  # noqa: BLE001
            pass
        d = big = None
        try:
            w.Quit(0)
        except Exception:  # noqa: BLE001
            pass
        w = None
        gc.collect()
        res["exited"] = wait_exit(pids, 60000)
        if not res["exited"]:
            for pid in pids:                              # only our own pid
                subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True)
            res["killed_own"] = sorted(pids)
        dog.stop()
        if guard is not None:
            guard.stop()
        res["dialogs"] = dog.messages
    after = house()
    res["house"] = {"normal_same": before["normal"] == after["normal"],
                    "sources_same": before["sources"] == after["sources"],
                    "reg_diff": {k: {n: [before["reg"][k].get(n), after["reg"][k].get(n)]
                                     for n in set(before["reg"][k]) | set(after["reg"][k])
                                     if before["reg"][k].get(n) != after["reg"][k].get(n)
                                     and n != "VisiFlm"} for k in REG_KEYS},   # Word rewrites it every session
                    "new_recovery_files": sorted(set(after["recovery"]) - set(before["recovery"])),
                    "vbom_present": "AccessVBOM" in after["reg"][REG_KEYS[2]],
                    "other_word_at_end": sorted(word_pids() - set(res["pids"]))}
    return res


def parse_perf(raw: str) -> dict:
    out = {}
    for kv in raw.split(";"):
        k, _, v = kv.partition("=")
        out[k] = v
    return out


def fnum(s: str) -> float:
    return float(s.replace(",", "."))


def judge(res: dict) -> dict:
    perf = parse_perf(res["perf_raw"])
    n = int(perf["paras"])
    timing = {}
    for k, v in perf.items():
        if "/med=" in v:
            timing[k] = fnum(v.split("/med=")[1])
    per_para = {k: round(timing[k] / n, 4) for k in timing
                if k.startswith(("q2_", "q3_", "q4_"))}
    # the reads the chosen strategy uses (style name, outline level through the style cache, table spans,
    # NoProofing / Font.Hidden / Font.Italic); Paragraph.OutlineLevel and Information are reported, not used
    chosen = ("q2_style_name", "q2_outline_via_style_cache", "q3_table_spans", "q4_noproofing", "q4_font_hidden",
              "q4_font_italic")
    extract_ms = timing.get("extract_walk_with_output")
    j = {
        "spans_100_codes_hidden": res["spans_codes_hidden"]["ok"] == res["spans_codes_hidden"]["total"] >= 100,
        "spans_100_codes_shown": res["spans_codes_shown"]["ok"] == res["spans_codes_shown"]["total"] >= 100,
        "span_mix": (res["span_mix"]["run_boundary"] >= 10 and res["span_mix"]["after_hyperlink"] >= 5
                     and res["span_mix"]["after_smarttag"] >= 5),
        "story_walk": all(res["story_walk"][k] for k in ("has_all_notes", "no_header_footer_textbox",
                                                         "main_has_no_note_text")),
        "extract_30k_le_1200ms": extract_ms is not None and extract_ms <= 1200 and res["fixture_b"]["words"] >= 30000,
        "per_paragraph_reads_le_0_3ms_chosen": all(per_para[k] <= 0.3 for k in chosen),
        "expected_engine_texts": all(v for k, v in res["expected_texts"].items() if not k.endswith("(got)")),
        "italic_runs_exact": all(v["ok"] for v in res["italic_exact"].values()),
        "no_skipped_paragraph": res["extract_hidden_codes"].get("skipped") == "0",
        "no_dialogs": not res["dialogs"],
        "word_exited": res["exited"],
        "vbom_absent": not res["house"]["vbom_present"],
        "normal_unchanged": res["house"]["normal_same"],
        "sources_xml_unchanged": res["house"]["sources_same"] and res["sources_xml"]["sha_ok"],
    }
    j["all"] = all(j.values())
    j["per_paragraph_reads_le_0_3ms_every_read (informative)"] = all(v <= 0.3 for v in per_para.values())
    j["document_stays_saved_after_extract (informative)"] = res.get("saved_after_extract")
    return {"criteria": j, "timing_ms_median": timing, "per_paragraph_ms": per_para, "paragraphs": n,
            "extract_ms": extract_ms}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("out", type=Path)
    ap.add_argument("--seed", type=int, default=4)
    ap.add_argument("--keep-docs", action="store_true")
    a = ap.parse_args(argv)
    a.out.mkdir(parents=True, exist_ok=True)
    lock = WordLock("Task 4 spike4")
    src = None
    restore = None
    try:
        lock.acquire()
        src = SourcesGuard()                          # before make_probe: its build Word is a Word too
        res = run(a.out.resolve(), a.seed, a.keep_docs)
    finally:
        if src is not None:
            restore = src.restore()                   # every probe Word has exited (or was killed) by now
        lock.release()
    res["sources_xml"] = {**restore, "changed_during_run": not res["house"]["sources_same"]}
    try:
        res["judge"] = judge(res)
    except Exception as exc:  # noqa: BLE001
        res["judge_error"] = repr(exc)
    (a.out / "spike4-results.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    j = res.get("judge", {})
    print(json.dumps({"criteria": j.get("criteria"), "per_paragraph_ms": j.get("per_paragraph_ms"),
                      "extract_ms": j.get("extract_ms"), "house": res["house"], "dialogs": res["dialogs"]},
                     ensure_ascii=False, indent=1))
    return 0 if j.get("criteria", {}).get("all") else 1


if __name__ == "__main__":
    sys.exit(main())
