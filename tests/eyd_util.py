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
