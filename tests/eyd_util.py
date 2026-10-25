"""Shared helpers for the EYD tests (Task 9): the corpus TSV parser and `code_lines`.

Corpus TSV (tests/eyd/korpus/*.tsv), columns `kalimat`, `zona`, `harapan`, `catatan`:
- `kalimat` is literal text except two escapes: `\\t` (tab) and `\\uXXXX` (one char, e.g. U+00A0, U+FFFC).
- `zona` empty = `isi`.
- `harapan` = items joined by ` | `; each item is `RULE:"teks"→"saran"` with JSON-quoted strings
  (`""` = no fix, `∅` unquoted = the deletion fix: saran [""], Task 13). Empty = no finding at all.
  Only saran[0] is compared.
- `catatan` may start with one or more `neg:<RULE>` marks (a negative aimed at that rule); free text follows.
Lines starting with `#` and blank lines are skipped; the first other line is the header.
"""
import json
import re
from collections import Counter
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path

from test_i18n import code_lines  # noqa: F401  (one comment-stripping implementation, F63)

ROOT = Path(__file__).resolve().parents[1]
KORPUS = ROOT / "tests" / "eyd" / "korpus"
RULE_ID = r"[A-Z]{2,3}-[0-9A-Z]{1,3}[a-z]?"
JSTR = r'"(?:[^"\\]|\\.)*"'
DELETE = "∅"           # harapan saran of a deletion fix (finding saran == [""])
ITEM = re.compile(rf"({RULE_ID}):({JSTR})→({JSTR}|{DELETE})")
NEG = re.compile(rf"neg:({RULE_ID})")
ESC = re.compile(r"\\(t|u[0-9A-Fa-f]{4})")


@dataclass
class Row:
    path: Path
    line: int
    kalimat: str
    zona: str
    harapan: list = field(default_factory=list)   # [(aturan, teks, saran0)]
    neg: list = field(default_factory=list)       # rule ids this row is a negative for
    catatan: str = ""

    def where(self):
        return f"{self.path.name}:{self.line} {self.kalimat!r} (zona {self.zona})"


def unescape(text):
    return ESC.sub(lambda m: "\t" if m.group(1) == "t" else chr(int(m.group(1)[1:], 16)), text)


def parse_harapan(cell, where=""):
    cell = cell.strip()
    out = []
    pos = 0
    while pos < len(cell):
        m = ITEM.match(cell, pos)
        if not m:
            raise ValueError(f"{where}: bad harapan item at {cell[pos:]!r}")
        sar = DELETE if m.group(3) == DELETE else json.loads(m.group(3))
        out.append((m.group(1), json.loads(m.group(2)), sar))
        pos = m.end()
        if pos < len(cell):
            if not cell.startswith(" | ", pos):
                raise ValueError(f"{where}: expected ' | ' at {cell[pos:]!r}")
            pos += 3
    return out


def parse_neg(cell):
    """The leading neg:<RULE> marks of a catatan cell."""
    out = []
    rest = cell.strip()
    while True:
        m = NEG.match(rest)
        if not m:
            return out
        out.append(m.group(1))
        rest = rest[m.end():].lstrip(" ,;")


def read_korpus(path):
    rows, head = [], None
    for n, line in enumerate(path.read_text(encoding="utf-8").split("\n"), 1):
        line = line.rstrip("\r")
        if not line.strip() or line.startswith("#"):
            continue
        cells = line.split("\t")
        if head is None:
            head = cells
            assert head[:4] == ["kalimat", "zona", "harapan", "catatan"], f"{path.name}: header {head}"
            continue
        cells += [""] * (4 - len(cells))
        where = f"{path.name}:{n}"
        rows.append(Row(path=path, line=n, kalimat=unescape(cells[0]), zona=cells[1].strip() or "isi",
                        harapan=parse_harapan(cells[2], where), neg=parse_neg(cells[3]), catatan=cells[3]))
    return rows


def korpus_files():
    return sorted(KORPUS.glob("*.tsv"))


def all_rows():
    return [r for p in korpus_files() for r in read_korpus(p)]


@contextmanager
def eyd_advanced(eyd, on=True):
    """eyd.advanced ("Saran lanjutan") on for the block; settings.json is restored byte for byte."""
    path = Path(eyd.word.Run("SK_HomeDir")) / "settings.json"
    old = path.read_bytes() if path.exists() else None
    eyd.word.Run("SK_EYD_SetSetting", "advanced", "true" if on else "false")
    try:
        yield
    finally:
        if old is None:
            path.unlink(missing_ok=True)
        else:
            path.write_bytes(old)
        eyd.word.Run("SK_ReloadSettings")


def check_rows(eyd, rows):
    """Findings per row: one SK_EYD_CheckBatch call per zona, each row checked alone (a fresh scan
    state, Task 13: rows are independent paragraphs). The corpus runs with "Saran lanjutan" on, so
    category C rules show (TK-04b); the filters have their own tests. Returns {id(row): findings}."""
    out = {}
    by_zone = {}
    for r in rows:
        assert "\n" not in r.kalimat, r.where()
        by_zone.setdefault(r.zona, []).append(r)
    with eyd_advanced(eyd):
        for zona, group in by_zone.items():
            found = eyd.batch([r.kalimat for r in group], zona, alone=True)
            assert len(found) == len(group), (zona, len(found), len(group))
            for r, f in zip(group, found):
                out[id(r)] = f
    return out


def saran0(f):
    """First suggestion; "" = no fix (message only), DELETE = the deletion fix."""
    if not f["saran"]:
        return ""
    return DELETE if f["saran"][0] == "" else f["saran"][0]


def triples(findings):
    """Multiset of (aturan, teks, saran0): a duplicated or missing identical finding still shows."""
    return Counter((f["aturan"], f["teks"], saran0(f)) for f in findings)


def u16slice(text, start, length):
    """text[start:start+length] in UTF-16 code units, as VBA counts offsets (astral chars are 2)."""
    return text.encode("utf-16-le")[2 * start:2 * (start + length)].decode("utf-16-le", errors="replace")


def overlap(a0, a1, b0, b1):
    """Engine overlap (P12): a shared raw character, two empty spans at one offset, or an empty span
    strictly inside the other."""
    if a1 > a0 and b1 > b0:
        return a0 < b1 and b0 < a1
    if a1 == a0 and b1 == b0:
        return a0 == b0
    if a1 == a0:
        return b0 < a0 < b1
    return a0 < b0 < a1


# ---------- document fixtures (Task 22) ----------

OBJ = "￼"                     # placeholder char of skipped text (F7)
WD_FIELD_EMPTY = -1
H1, H2 = -2, -3                    # wdStyleHeading1 / wdStyleHeading2
NORMAL = -1
NONBAB, KUTIPAN, PUSTAKA = "SK Judul Non-Bab", "SK Kutipan", "SK Daftar Pustaka"
CSL = ('{"citationID":"a1b2c3","properties":{"noteIndex":0},"citationItems":[{"id":"ITEM-1","itemData":'
       '{"type":"article-journal","title":"Analisis hasil belajar","author":[{"family":"Ali","given":"A."}],'
       '"issued":{"date-parts":[["2020"]]}}}],"schema":"https://github.com/citation-style-language/schema/raw/'
       'master/csl-citation.json"}')
SMART_PKG = ('<?xml version="1.0" standalone="yes"?><?mso-application progid="Word.Document"?>'
             '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
             '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
             '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
             'officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>'
             '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.'
             'wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/'
             'wordprocessingml/2006/main"><w:body>{body}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>')
SMART_URI = "urn:schemas-microsoft-com:office:smarttags"
# SkripsiKit paragraph styles a fixture may need (name -> outline level; 10 = body text)
SK_STYLES = {NONBAB: 1, KUTIPAN: 10, PUSTAKA: 10}


def smart_para(parts):
    """parts: plain strings and (element, text) tuples -> one w:p with w:smartTag elements."""
    out = []
    for p in parts:
        if isinstance(p, tuple):
            out.append(f'<w:smartTag w:uri="{SMART_URI}" w:element="{p[0]}"><w:r><w:t xml:space="preserve">'
                       f'{p[1]}</w:t></w:r></w:smartTag>')
        else:
            out.append(f'<w:r><w:t xml:space="preserve">{p}</w:t></w:r>')
    return "<w:p>" + "".join(out) + "</w:p>"


class DocBuilder:
    """Builds a fixture document through COM, one paragraph at a time. para() returns the paragraph
    start; every paragraph gets its style explicitly (a new paragraph would inherit the previous one).
    Never uses Bibliography.Sources.Add (house rule): citation fields use the code-swap path."""

    def __init__(self, doc):
        self.d = doc
        self.first = doc.Content.End <= 1

    def style(self, name):
        if isinstance(name, int):
            return self.d.Styles(name)
        try:
            return self.d.Styles(name)
        except Exception:
            st = self.d.Styles.Add(name, 1)           # wdStyleTypeParagraph
            st.ParagraphFormat.OutlineLevel = SK_STYLES.get(name, 10)
            return st

    def para(self, text, style=NORMAL):
        d = self.d
        if self.first:
            d.Content.Text = text
            self.first = False
        else:
            d.Content.InsertParagraphAfter()
            e = d.Content
            e.Collapse(0)
            e.InsertAfter(text)
        p = d.Paragraphs(d.Paragraphs.Count)
        p.Style = self.style(style)
        return p.Range.Start

    def rng(self, a, b=None):
        return self.d.Range(a, a if b is None else b)

    def find(self, start, needle, end=False):
        """Document position of needle in the paragraph that starts at start (its end when end=True)."""
        text = self.d.Range(start, self.d.Content.End).Text
        i = text.index(needle)
        return start + i + (len(needle) if end else 0)

    def word_range(self, start, needle):
        a = self.find(start, needle)
        return self.rng(a, a + len(needle))

    def citation(self, pos, result="(Ali, 2020)", code="ADDIN CSL_CITATION " + CSL):
        """Reference-manager-like field: wdFieldEmpty with a QUOTE code, then the code is swapped."""
        f = self.d.Fields.Add(self.rng(pos), WD_FIELD_EMPTY, f'QUOTE "{result}"', False)
        f.Code.Text = f" {code} "
        return f

    def note(self, coll, pos, text):
        """Footnotes/Endnotes.Add ignores Text through late-bound COM (Spike 4): set it after."""
        n = coll.Add(self.rng(pos))
        n.Range.Text = text
        return n

    def smart(self, parts):
        """A paragraph holding w:smartTag elements (InsertXML, flat OPC); must be the first content."""
        assert self.first, "smart() must build the first paragraph"
        self.d.Content.InsertXML(SMART_PKG.replace("{body}", smart_para(parts)))
        self.first = False
        while self.d.Paragraphs.Count > 1 and self.d.Paragraphs(self.d.Paragraphs.Count).Range.Text == "\r":
            last = self.d.Paragraphs(self.d.Paragraphs.Count - 1).Range
            r = self.d.Range(last.End - 1, last.End)
            r.Delete()
            if self.d.Paragraphs.Count == 1:
                break
        return 0


def doc_paras(word):
    """Every item of EydParagraphs(ActiveDocument) (SK_EYD_Paras), each with "i"."""
    return json.loads(word.Run("SK_EYD_Paras") or "[]")


def doc_zones(word):
    return json.loads(word.Run("SK_EYD_Zones") or "[]")


def map_probe(word, index, offset, length):
    return json.loads(word.Run("SK_EYD_MapProbe", index, offset, length))


def para_at(word, index, doc_lang="id"):
    return json.loads(word.Run("SK_EYD_ParagraphAt", index, doc_lang))


def item_with(items, needle):
    """The one item whose text holds needle."""
    hits = [i for i in items if needle in i["text"]]
    assert len(hits) == 1, (needle, [i["text"] for i in items])
    return hits[0]


def item_check(eyd, item):
    """Findings of the engine for one extracted paragraph, in its zone (judul with its headingCase)."""
    zone = item["zone"]
    if zone == "judul" and item.get("headingCase"):
        zone += ":" + item["headingCase"]
    return eyd.check(item["text"], zone)


@contextmanager
def eyd_setting(eyd, name, value_json):
    """eyd.<name> set for the block; settings.json is restored byte for byte."""
    path = Path(eyd.word.Run("SK_HomeDir")) / "settings.json"
    old = path.read_bytes() if path.exists() else None
    eyd.word.Run("SK_EYD_SetSetting", name, value_json)
    try:
        yield
    finally:
        if old is None:
            path.unlink(missing_ok=True)
        else:
            path.write_bytes(old)
        eyd.word.Run("SK_ReloadSettings")
