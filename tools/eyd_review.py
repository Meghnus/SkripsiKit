"""Stratified owner review of the EYD checker (Task 38, P5c).

    python tools/eyd_review.py make --seed 20261024 [--nyata <out>] [--timpa]
    python tools/eyd_review.py check [--nyata <out>]
    python tools/eyd_review.py read [--nyata <out>]

Three parts, one owner:
1. Per A rule: at least 5 rows of the corpus (tests/eyd/korpus/*.tsv) for every rule of category A in
   data/eyd/rules.json, 3 positive and 2 negative where the corpus has them, plus one question block
   (US-03 and other words written with kw). Own sentences only.
2. Real corpus: every finding in `<out>/gate-findings.json` (Task 37) of a rule of category A (whatever the
   finding's own category, e.g. a US-03 or LX-A finding that fell to B), every LX-R finding (a B rule, but
   P7 needs its verdicts) and any other finding of category A, with 60 characters of context each side.
   Real text: written only to `<out>/tinjauan-nyata.md`, never into the repo.
3. Random 50: corpus rows drawn at random (seed) over all families, proportional to family size with at
   least one per family, never a row (or the same sentence and zone) of part 1.
Parts 1 and 3 go to docs/research/eyd/tinjauan-pemilik.md (committed).

make   writes the files. It refuses to overwrite a file that already holds answers unless --timpa.
check  part 1 has >= 5 rows for every A rule; part 3 has exactly 50 rows and no overlap with part 1; with
       --nyata, part 2 has exactly one row per finding to review. Exit 1 naming what is missing.
read   parses the filled files. With --nyata: writes `<out>/verdicts.json` ({finding id: "benar"|"salah"},
       the format of tools/eyd_gate.py --verdicts) once every part-2 row has a valid answer, and
       `<out>/tinjauan-hasil.json` (the "tidak" rows of parts 1 and 3 as corpus fixes to make, and the
       owner's answer to the kw question). Exit 1 while any row is unanswered or invalid.
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import random
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
KORPUS = ROOT / "tests" / "eyd" / "korpus"
RULES = ROOT / "data" / "eyd" / "rules.json"
DOC = ROOT / "docs" / "research" / "eyd" / "tinjauan-pemilik.md"
NYATA_MD = "tinjauan-nyata.md"
FINDINGS = "gate-findings.json"
VERDICTS = "verdicts.json"
HASIL = "tinjauan-hasil.json"
SEED = 20261024
PART1_MIN, POS_WANT, NEG_WANT = 5, 3, 2
PART3_N = 50
WORDS = {2: "dua", 3: "tiga", 5: "lima", 50: "lima puluh"}   # numbers in the owner's prose (EYD V: words)
CONTEXT = 60                       # characters of context each side in gate-findings.json (eyd_gate._context)
EXTRA_RULES = ("LX-R",)            # B rules whose real-corpus findings still need verdicts (P7)
DELETE = "∅"                       # korpus harapan of a deletion fix

RULE_ID = r"[A-Z]{2,3}-[0-9A-Z]{1,3}[a-z]?"
JSTR = r'"(?:[^"\\]|\\.)*"'
ITEM = re.compile(rf"({RULE_ID}):({JSTR})→({JSTR}|{DELETE})")
NEG = re.compile(rf"neg:({RULE_ID})")
ESC = re.compile(r"\\(t|u[0-9A-Fa-f]{4})")
RULE_RE = re.compile(rf"\b({RULE_ID})\b")
SRC_RE = re.compile(r"^\s*(\d+)\s*·\s*([\w.-]+\.tsv:\d+)\s*$")
ID_RE = re.compile(r"^\s*(\d+)\s*·\s*`([^`]+)`\s*$")
PART_RE = re.compile(r"^##\s+Bagian\s+([123])\b")
ANSWER_LINE = "**Jawaban:**"
VERSI_RE = re.compile(r"<!-- versi-data: ([0-9a-f]+) -->")
PREFIXES = ("saran", "ragu")       # Catatan prefixes [saran] / [ragu] in part 2 (counted per rule)

POS, NEG_KIND = "harus ditandai", "tidak boleh ditandai"
YA = {"ya", "setuju", "y"}
TIDAK = {"tidak", "tidak setuju", "t"}
BENAR, SALAH = "benar", "salah"

# characters shown visibly in a cell (they would vanish or break the table otherwise)
SHOW = {"\t": "⟨tab⟩", " ": "⟨spasi tak putus⟩", "￼": "⟨objek⟩", "\r": "⟨¶⟩", "\n": "⟨¶⟩",
        "\x0b": "⟨baris baru⟩", "\x07": "⟨sel⟩", "­": "⟨tanda hubung lunak⟩", "​": "⟨spasi nol⟩"}
ZONA = {"judul": "judul", "judul:title": "judul, gaya kapital tiap kata", "judul:sentence":
        "judul, gaya kapital awal kalimat", "poin": "butir", "tabel": "tabel", "keterangan": "keterangan",
        "catatan": "catatan kaki"}
MD_ESC = {"\\": "\\\\", "|": "\\|", "*": "\\*", "_": "\\_", "`": "\\`", "[": "\\[", "]": "\\]", "~": "\\~",
          "<": "&lt;", ">": "&gt;"}


# ---------------------------------------------------------------- corpus (same format as tests/eyd_util.py)
@dataclass
class Row:
    berkas: str
    baris: int
    kalimat: str
    zona: str
    harapan: list = field(default_factory=list)   # [(aturan, teks, saran0)]
    neg: list = field(default_factory=list)

    @property
    def key(self) -> str:
        return f"{self.berkas}:{self.baris}"

    @property
    def family(self) -> str:
        return self.berkas[:-4] if self.berkas.endswith(".tsv") else self.berkas


def _unescape(text: str) -> str:
    return ESC.sub(lambda m: "\t" if m.group(1) == "t" else chr(int(m.group(1)[1:], 16)), text)


def _harapan(cell: str, where: str) -> list:
    cell, out, pos = cell.strip(), [], 0
    while pos < len(cell):
        m = ITEM.match(cell, pos)
        if not m:
            raise SystemExit(f"{where}: harapan tidak terbaca di {cell[pos:]!r}")
        sar = DELETE if m.group(3) == DELETE else json.loads(m.group(3))
        out.append((m.group(1), json.loads(m.group(2)), sar))
        pos = m.end()
        if pos < len(cell):
            if not cell.startswith(" | ", pos):
                raise SystemExit(f"{where}: pemisah ' | ' tidak ada di {cell[pos:]!r}")
            pos += 3
    return out


def _neg(cell: str) -> list:
    out, rest = [], cell.strip()
    while True:
        m = NEG.match(rest)
        if not m:
            return out
        out.append(m.group(1))
        rest = rest[m.end():].lstrip(" ,;")


def read_korpus(folder: Path = KORPUS) -> list[Row]:
    rows = []
    for path in sorted(folder.glob("*.tsv")):
        head = None
        for n, line in enumerate(path.read_text(encoding="utf-8").split("\n"), 1):
            line = line.rstrip("\r")
            if not line.strip() or line.startswith("#"):
                continue
            cells = line.split("\t")
            if head is None:
                head = cells
                continue
            cells += [""] * (4 - len(cells))
            where = f"{path.name}:{n}"
            rows.append(Row(path.name, n, _unescape(cells[0]), cells[1].strip() or "isi",
                            _harapan(cells[2], where), _neg(cells[3])))
    return rows


def load_rules(path: Path | None = None) -> dict:
    return json.loads((path or RULES).read_text(encoding="utf-8"))


def a_rules(data: dict) -> list[str]:
    return [r["id"] for r in data["rules"] if r.get("category") == "A"]


def rule_url(data: dict, rid: str) -> str | None:
    for r in data["rules"]:
        if r["id"] == rid and r.get("eyd"):
            return data.get("eydBase", "") + r["eyd"]
    return None


# ---------------------------------------------------------------- selection (pure)
def _shuffled(rows: list, rng: random.Random) -> list:
    rows = sorted(rows, key=lambda r: (r.berkas, r.baris))
    return rng.sample(rows, len(rows))


def select_part1(rows: list[Row], rules: list[str], rng: random.Random) -> list[tuple[str, str, Row]]:
    """[(rule, kind, row)]: per A rule (rules.json order) POS_WANT positives and NEG_WANT negatives where
    the corpus has them, filled up to PART1_MIN from the other kind; rows not yet used by an earlier rule
    first."""
    used: set = set()
    out = []
    for rid in rules:
        pos = [r for r in rows if any(h[0] == rid for h in r.harapan)]
        neg = [r for r in rows if rid in r.neg and not any(h[0] == rid for h in r.harapan)]

        def order(cands):
            fresh = [r for r in cands if r.key not in used]
            seen = [r for r in cands if r.key in used]
            return _shuffled(fresh, rng) + _shuffled(seen, rng)

        pos, neg = order(pos), order(neg)
        n_pos = min(len(pos), max(POS_WANT, PART1_MIN - min(len(neg), NEG_WANT)))
        n_neg = min(len(neg), PART1_MIN - n_pos)
        n_pos = min(len(pos), max(n_pos, PART1_MIN - n_neg))
        for r in pos[:n_pos]:
            out.append((rid, POS, r))
            used.add(r.key)
        for r in neg[:n_neg]:
            out.append((rid, NEG_KIND, r))
            used.add(r.key)
    return out


def _allocate(sizes: dict, total: int) -> dict:
    """Proportional quotas (largest remainder), at least 1 per non-empty family, capped at its size."""
    fams = [f for f, n in sizes.items() if n > 0]
    if sum(sizes[f] for f in fams) < total:
        raise SystemExit(f"bagian 3: korpus sisa hanya {sum(sizes.values())} baris, perlu {total}")
    quota = {f: 1 for f in fams}
    while sum(quota.values()) < total:
        n_all = sum(sizes[f] for f in fams)
        best = max((f for f in fams if quota[f] < sizes[f]),
                   key=lambda f: (total * sizes[f] / n_all - quota[f], sizes[f], f))
        quota[best] += 1
    return quota


def select_part3(rows: list[Row], part1: list, rng: random.Random, n: int = PART3_N) -> list[Row]:
    taken = {r.key for _, _, r in part1}
    texts = {(r.kalimat, r.zona) for _, _, r in part1}
    pool = [r for r in rows if r.key not in taken and (r.kalimat, r.zona) not in texts]
    seen, uniq = set(), []
    for r in sorted(pool, key=lambda r: (r.berkas, r.baris)):       # one row per sentence and zone
        if (r.kalimat, r.zona) not in seen:
            seen.add((r.kalimat, r.zona))
            uniq.append(r)
    fams: dict = {}
    for r in uniq:
        fams.setdefault(r.family, []).append(r)
    quota = _allocate({f: len(v) for f, v in fams.items()}, n)
    out = []
    for f in sorted(fams):
        out += _shuffled(fams[f], rng)[:quota.get(f, 0)]
    return sorted(out, key=lambda r: (r.berkas, r.baris))


def review_findings(findings: list, data: dict) -> list:
    """Part 2: every finding of an A rule (any finding category), of LX-R, or of category A; in rules.json
    order, then file, story and position."""
    a = set(a_rules(data))
    order = {r["id"]: i for i, r in enumerate(data["rules"])}
    want = [f for f in findings
            if f.get("aturan") in a or f.get("aturan") in EXTRA_RULES or f.get("kategori") == "A"]
    return sorted(want, key=lambda f: (order.get(f.get("aturan"), 999), str(f.get("berkas")),
                                       str(f.get("story")), int(f.get("mulai") or 0), str(f.get("id"))))


# ---------------------------------------------------------------- rendering
def show(text: str, edges: bool = True) -> str:
    """Cell text: runs of 2+ spaces (and, with edges, spaces at either end) as ·, odd characters named."""
    text = re.sub(r" {2,}", lambda m: "·" * len(m.group()), text)
    if edges:
        text = re.sub(r"^ +| +$", lambda m: "·" * len(m.group()), text)
    out = []
    for ch in text:
        if ch in SHOW:
            out.append(SHOW[ch])
        elif ord(ch) < 32:
            out.append(f"⟨U+{ord(ch):04X}⟩")
        else:
            out.append(MD_ESC.get(ch, ch))
    return "".join(out)


def kalimat_cell(r: Row) -> str:
    zona = "" if r.zona == "isi" else f"⟨{ZONA.get(r.zona, r.zona)}⟩ "
    return zona + show(r.kalimat)


def _saran(s) -> str:
    if s == DELETE:
        return " → dihapus"
    if s == "":
        return " (tanpa saran)"
    return f' → "{show(s)}"'


def temuan_cell(r: Row) -> str:
    if not r.harapan:
        return "tidak ada temuan"
    return "<br>".join(f'{rid}: ' + (f'"{show(teks)}"' if teks else "⟨di sini⟩") + _saran(sar)
                       for rid, teks, sar in r.harapan)


def link(data: dict, rid: str) -> str:
    url = rule_url(data, rid)
    return f"[{rid}]({url})" if url else rid


def table_row(cells: list) -> str:
    return "| " + " | ".join(cells) + " |"


HEAD_1 = ["No", "Kalimat", "Temuan", "Aturan", "Setuju?", "Catatan"]
HEAD_2 = ["No", "Konteks", "Temuan", "Aturan", "Benar/Salah?", "Catatan"]
SEP = "|---:|---|---|---|---|---|"

INTRO = """\
# Tinjauan pemilik: korpus pemeriksa EYD

<!-- versi-data: {versi} -->
Dibuat dengan `python tools/eyd_review.py make --seed {seed}`. Semua kalimat di sini adalah kalimat buatan
sendiri dari korpus uji (`tests/eyd/korpus/*.tsv`), bukan kalimat skripsi nyata.

## Petunjuk untuk pemilik

1. Baca kalimat di kolom **Kalimat** dan hasil yang diharapkan dari pemeriksa di kolom **Temuan**.
2. Isi kolom **Setuju?** dengan `ya` bila hasil itu benar menurut EYD V atau `tidak` bila keliru.
3. Bila `tidak`, tulis alasannya atau bentuk yang benar di kolom **Catatan**.
4. Jangan ubah kolom lain. Kolom **No** memuat nomor urut dan letak kalimat di korpus.
5. Jawab juga pertanyaan di akhir bagian 1.

Cara membaca kolom **Aturan** dan **Temuan**:

- Kolom **Temuan** memuat semua temuan yang diharapkan pada kalimat itu, termasuk temuan aturan lain. Label
  *harus ditandai* atau *tidak boleh ditandai* di kolom **Aturan** berlaku untuk aturan yang tertulis tepat di
  depannya.
- *harus ditandai*: kalimat itu memuat kesalahan yang harus ditemukan oleh aturan tersebut.
- *tidak boleh ditandai*: aturan tersebut tidak boleh menandai apa pun di kalimat itu.
- *tidak ada temuan*: pemeriksa tidak boleh menandai apa pun di kalimat itu.
- `KT-08: "ibukota" → "ibu kota"`: kata yang ditandai aturan KT-08 beserta sarannya; *(tanpa saran)* berarti
  pemeriksa hanya memberi tahu, *dihapus* berarti bagian yang ditandai dibuang, dan ⟨di sini⟩ berarti
  sesuatu perlu disisipkan pada titik itu.
- Kode aturan adalah tautan ke kaidah EYD V.

Tanda khusus di kolom **Kalimat**:

- `·` adalah spasi; tanda ini hanya muncul bila ada dua spasi atau lebih yang berurutan atau ada spasi di
  tepi kalimat.
- ⟨tab⟩ adalah tab, ⟨spasi tak putus⟩ adalah spasi yang menjaga dua kata tetap sebaris, dan ⟨objek⟩ adalah
  tempat nomor catatan kaki atau objek lain.
- Tanda di awal kalimat menunjukkan letaknya: ⟨judul⟩, ⟨butir⟩ (butir rincian), ⟨tabel⟩, ⟨keterangan⟩
  (keterangan gambar atau tabel), dan ⟨catatan kaki⟩. Kalimat tanpa tanda itu berada di bagian isi.

Bagian 2 (temuan pada skripsi nyata) disimpan dalam berkas terpisah di folder kerja karena memuat teks nyata.
Berkas itu tidak masuk ke repo.
"""

KW_BLOCK = """\
### Pertanyaan untuk pemilik

Aturan US-03 mengganti *kw* dengan *ku* (misalnya *kwalitas* menjadi *kualitas*). Kini aturan itu melewati
*dakwah*, *takwa*, *takwil*, dan *takwim* beserta turunannya. Apakah kata lain yang lazim ditulis dengan *kw*,
yaitu *bakwan*, *kwetiau*, *taekwondo*, dan *kwartir*, juga perlu dilewati?

Tulis jawaban (`ya` atau `tidak`, boleh dengan alasan) sesudah tanda titik dua pada baris berikut.

{line} {answer}
"""

INTRO_2 = """\
# Tinjauan pemilik: temuan pada skripsi nyata (bagian 2)

**Berkas ini memuat potongan teks skripsi nyata. Jangan salin ke repo, ke folder `.superpowers`, atau ke tempat
lain; simpan hanya di folder kerja ini.**

Dibuat dengan `python tools/eyd_review.py make --nyata` dari `{findings}` (hasil pemeriksaan {tanggal}).
Jumlah temuan yang ditinjau: {n} dari {total}.

## Petunjuk untuk pemilik

1. Setiap baris adalah satu temuan pemeriksa EYD pada skripsi nyata. Di kolom **Konteks**, bagian yang
   ditandai dicetak tebal. Di kiri dan kanannya ada paling banyak enam puluh karakter teks.
2. Isi kolom **Benar/Salah?** dengan:
   - `benar` bila bagian itu memang salah menurut EYD V dan saran di kolom **Temuan** tepat; untuk temuan
     *(tanpa saran)*, `benar` cukup berarti bagian yang ditandai memang salah;
   - `salah` bila temuan itu keliru, misalnya karena kata itu sudah benar atau merupakan nama diri, istilah,
     atau kutipan.

   Tulis juga `salah` bila kesalahannya memang ada, tetapi sarannya keliru. Awali catatannya dengan `[saran]`,
   lalu tulis saran yang benar.
3. Bila ragu, tulis `salah`, awali catatannya dengan `[ragu]`, lalu jelaskan keraguan itu.
4. Catatan lain di kolom **Catatan** boleh ditulis tanpa awalan.
5. Jangan ubah kolom lain. Kolom **No** memuat kode temuan yang dipakai untuk mencatat putusan.

Tanda khusus di kolom **Konteks**:

- `·` adalah spasi; tanda ini hanya muncul bila ada dua spasi atau lebih berurutan, atau bila spasi itu
  sendiri yang ditandai.
- `…` menunjukkan bahwa teks di sebelahnya terpotong.
- ⟨¶⟩ adalah batas paragraf, ⟨tab⟩ adalah tab, ⟨sel⟩ adalah batas sel tabel, dan ⟨di sini⟩ adalah titik
  tempat sesuatu perlu disisipkan.
"""


def data_version(korpus: Path = KORPUS, rules: Path | None = None) -> str:
    """sha8 of the corpus files and rules.json (line endings normalised): stable across makes and machines."""
    h = hashlib.sha256()
    for path in sorted(korpus.glob("*.tsv")) + [rules or RULES]:
        h.update(path.name.encode("utf-8") + b"\0")
        h.update(path.read_bytes().replace(b"\r\n", b"\n") + b"\0")
    return h.hexdigest()[:8]


def render_pemilik(data: dict, part1: list, part3: list[Row], seed: int, versi: str, answer: str = "") -> str:
    lines = [INTRO.format(seed=seed, versi=versi)]
    lines.append("## Bagian 1: contoh per aturan A\n")
    lines.append(f"Bila korpus memilikinya, setiap aturan kategori A mendapat paling sedikit {WORDS[PART1_MIN]} "
                 f"kalimat: {WORDS[POS_WANT]} yang harus ditandai dan {WORDS[NEG_WANT]} yang tidak boleh ditandai. "
                 f"Jumlah baris: {len(part1)}.\n")
    no = 0
    current = None
    for rid, kind, r in part1:
        if rid != current:
            if current is not None:
                lines.append("")
            current = rid
            lines.append(f"### {rid}\n")
            lines.append(table_row(HEAD_1))
            lines.append(SEP)
        no += 1
        lines.append(table_row([f"{no} · {r.key}", kalimat_cell(r), temuan_cell(r), f"{link(data, rid)} {kind}",
                                "", ""]))
    lines.append("")
    lines.append(KW_BLOCK.format(line=ANSWER_LINE, answer=answer).rstrip() + "\n")
    lines.append(f"## Bagian 3: {WORDS[PART3_N]} kalimat acak\n")
    lines.append(f"Baris di bagian ini diambil secara acak (benih {seed}) dari semua keluarga korpus, sebanding "
                 "dengan ukuran tiap keluarga, dan tidak ada yang sama dengan baris bagian 1. Cara mengisinya sama "
                 f"dengan bagian 1. Jumlah baris: {len(part3)}.\n")
    lines.append(table_row(HEAD_1))
    lines.append(SEP)
    for r in part3:
        no += 1
        rules = [f"{link(data, rid)} {POS}" for rid in dict.fromkeys(h[0] for h in r.harapan)]
        rules += [f"{link(data, rid)} {NEG_KIND}" for rid in r.neg if rid not in {h[0] for h in r.harapan}]
        rules = "<br>".join(rules) or "—"
        lines.append(table_row([f"{no} · {r.key}", kalimat_cell(r), temuan_cell(r), rules, "", ""]))
    return "\n".join(lines) + "\n"


def _saran_f(f: dict) -> str:
    sar = f.get("saran")
    if isinstance(sar, str):
        sar = [sar]
    sar = [s for s in (sar or []) if s is not None]
    if not sar:
        return " (tanpa saran)"
    if sar == [""]:
        return " → dihapus"
    return " → " + " / ".join(f'"{show(str(s))}"' for s in sar if s != "")


def konteks_cell(f: dict) -> str:
    teks, kiri, kanan = str(f.get("teks") or ""), str(f.get("kiri") or ""), str(f.get("kanan") or "")
    mid = show(teks) if teks else "⟨di sini⟩"
    left = ("…" if len(kiri) >= CONTEXT else "") + show(kiri, edges=False)       # … = cut by eyd_gate
    right = show(kanan, edges=False) + ("…" if len(kanan) >= CONTEXT else "")
    return f"{left}**{mid}**{right}"


def render_nyata(data: dict, rows: list, total: int, src: Path, tanggal: str) -> str:
    lines = [INTRO_2.format(tanggal=tanggal or "-", findings=src.name, n=len(rows), total=total)]
    lines.append("## Bagian 2: temuan pada skripsi nyata\n")
    lines.append(table_row(HEAD_2))
    lines.append(SEP)
    for no, f in enumerate(rows, 1):
        pesan = show(str(f.get("pesan") or ""))
        teks = str(f.get("teks") or "")
        temuan = (f'"{show(teks)}"' if teks else "⟨di sini⟩") + _saran_f(f) + (f"<br>{pesan}" if pesan else "")
        lines.append(table_row([f"{no} · `{f['id']}`", konteks_cell(f), temuan, link(data, str(f["aturan"])),
                                "", ""]))
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------- parsing the filled files
@dataclass
class Line:
    part: int
    no: int
    ref: str            # corpus key (parts 1 and 3) or finding id (part 2)
    kalimat: str
    temuan: str
    aturan: str
    jawab: str
    catatan: str

    @property
    def rule(self) -> str | None:
        m = RULE_RE.search(self.aturan)
        return m.group(1) if m else None


def split_row(line: str) -> list[str]:
    cells = re.split(r"(?<!\\)\|", line.strip())
    if cells and cells[0] == "":
        cells = cells[1:]
    if cells and cells[-1] == "":
        cells = cells[:-1]
    cells = [c.strip() for c in cells]
    if len(cells) > 6:                     # an unescaped | typed into the last column
        cells = cells[:5] + [" | ".join(cells[5:])]
    return cells + [""] * (6 - len(cells))


def parse_doc(text: str) -> tuple[list[Line], str | None]:
    """Table rows of every part and the kw answer (None when the answer line is missing)."""
    out, part, answer = [], None, None
    for raw in text.splitlines():
        m = PART_RE.match(raw)
        if m:
            part = int(m.group(1))
            continue
        if raw.startswith(ANSWER_LINE):
            answer = raw[len(ANSWER_LINE):].strip()
            continue
        if part is None or not raw.lstrip().startswith("|"):
            continue
        cells = split_row(raw)
        if cells[0] == "No" or re.fullmatch(r":?-+:?", cells[0].replace(" ", "")):
            continue
        m = (ID_RE if part == 2 else SRC_RE).match(cells[0])
        if not m:
            out.append(Line(part, -1, "", *cells[1:]))
            continue
        out.append(Line(part, int(m.group(1)), m.group(2), *cells[1:]))
    return out, answer


def norm(answer: str) -> str:
    return re.sub(r"[`*_.!]", "", answer).strip().lower()


def answered(lines: list[Line], answer: str | None) -> bool:
    return any(norm(l.jawab) or l.catatan.strip() for l in lines) or bool(answer and answer.strip())


# ---------------------------------------------------------------- check
def check_pemilik(lines: list[Line], data: dict) -> list[str]:
    problems = []
    bad = [l for l in lines if l.part in (1, 3) and l.no < 0]
    for l in bad:
        problems.append(f"bagian {l.part}: baris tanpa nomor dan letak yang terbaca ({l.kalimat[:40]!r})")
    part1 = [l for l in lines if l.part == 1 and l.no >= 0]
    part3 = [l for l in lines if l.part == 3 and l.no >= 0]
    per_rule: dict = {}
    for l in part1:
        per_rule[l.rule] = per_rule.get(l.rule, 0) + 1
    for rid in a_rules(data):
        n = per_rule.get(rid, 0)
        if n < PART1_MIN:
            problems.append(f"bagian 1: aturan {rid} punya {n} baris (paling sedikit {PART1_MIN})")
    if len(part3) != PART3_N:
        problems.append(f"bagian 3: {len(part3)} baris (harus tepat {PART3_N})")
    refs = {l.ref for l in part1}
    texts = {l.kalimat for l in part1}
    for l in part3:
        if l.ref in refs or l.kalimat in texts:
            problems.append(f"bagian 3: baris {l.no} ({l.ref}) juga ada di bagian 1")
    return problems


def check_nyata(lines: list[Line], want: list) -> list[str]:
    problems = []
    rows = [l for l in lines if l.part == 2]
    for l in rows:
        if l.no < 0:
            problems.append("bagian 2: baris tanpa kode temuan yang terbaca")
    have: dict = {}
    for l in rows:
        if l.no >= 0:
            have[l.ref] = have.get(l.ref, 0) + 1
    ids = [str(f["id"]) for f in want]
    for i in ids:
        if i not in have:
            problems.append(f"bagian 2: temuan {i} tidak punya baris")
        elif have[i] > 1:
            problems.append(f"bagian 2: temuan {i} punya {have[i]} baris")
    for i in sorted(set(have) - set(ids)):
        problems.append(f"bagian 2: baris {i} tidak cocok dengan temuan di {FINDINGS} (temuan lama?)")
    return problems


# ---------------------------------------------------------------- commands
def _findings(out: Path) -> dict:
    path = out / FINDINGS
    if not path.is_file():
        raise SystemExit(f"{path} tidak ada: jalankan dulu tools/eyd_gate.py --nyata {out}")
    return json.loads(path.read_text(encoding="utf-8"))


def _write(path: Path, text: str, timpa: bool) -> None:
    if path.exists() and not timpa:
        lines, answer = parse_doc(path.read_text(encoding="utf-8"))
        if answered(lines, answer):
            raise SystemExit(f"{path} sudah berisi jawaban; pakai --timpa untuk menimpanya")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8", newline="\n")


def cmd_make(args) -> int:
    data = load_rules(args.rules)
    rng = random.Random(args.seed)
    rows = read_korpus(args.korpus)
    rules = a_rules(data)
    part1 = select_part1(rows, rules, rng)
    part3 = select_part3(rows, part1, rng)
    _write(args.doc, render_pemilik(data, part1, part3, args.seed, data_version(args.korpus, args.rules)),
           args.timpa)
    print(f"{args.doc}: bagian 1 {len(part1)} baris untuk {len(rules)} aturan A, bagian 3 {len(part3)} baris")
    for rid in rules:
        mine = [k for r, k, _ in part1 if r == rid]
        print(f"  {rid}: {len(mine)} baris ({mine.count(POS)} harus ditandai, {mine.count(NEG_KIND)} tidak boleh)")
    fam: dict = {}
    for r in part3:
        fam[r.family] = fam.get(r.family, 0) + 1
    print("  bagian 3 per keluarga: " + ", ".join(f"{k} {v}" for k, v in sorted(fam.items())))
    if args.nyata:
        src = args.nyata / FINDINGS
        if not src.is_file():
            print(f"{src} belum ada: bagian 2 tidak dibuat (jalankan dulu tools/eyd_gate.py --nyata)")
            return 0
        found = _findings(args.nyata)
        want = review_findings(found.get("findings", []), data)
        path = args.nyata / NYATA_MD
        _write(path, render_nyata(data, want, len(found.get("findings", [])), src, str(found.get("tanggal") or "")),
               args.timpa)
        print(f"{path}: bagian 2 {len(want)} baris (teks nyata: jangan disalin ke repo)")
    return 0


def cmd_check(args) -> int:
    data = load_rules(args.rules)
    if not args.doc.is_file():
        raise SystemExit(f"{args.doc} tidak ada: jalankan dulu make")
    text = args.doc.read_text(encoding="utf-8")
    lines, answer = parse_doc(text)
    problems = check_pemilik(lines, data)
    m = VERSI_RE.search(text)
    if m and m.group(1) != data_version(args.korpus, args.rules):
        print("PERINGATAN: korpus atau rules.json berubah sejak make (versi-data lain); baris bisa usang, "
              "read mencari letaknya lagi")
    if answer is None:
        problems.append(f"bagian 1: baris {ANSWER_LINE} untuk pertanyaan kw tidak ada")
    n2 = None
    if args.nyata:
        path = args.nyata / NYATA_MD
        want = review_findings(_findings(args.nyata).get("findings", []), data)
        if not path.is_file():
            problems.append(f"{path} tidak ada: jalankan make --nyata")
        else:
            nl, _ = parse_doc(path.read_text(encoding="utf-8"))
            problems += check_nyata(nl, want)
            n2 = len([l for l in nl if l.part == 2])
    for p in problems:
        print("KURANG: " + p)
    if problems:
        return 1
    n1 = len([l for l in lines if l.part == 1])
    msg = f"periksa: lulus (bagian 1: {n1} baris untuk {len(a_rules(data))} aturan A; bagian 3: {PART3_N} baris"
    print(msg + (f"; bagian 2: {n2} baris)" if n2 is not None else ")"))
    return 0


def _locate(line: Line, rows: list[Row]) -> str:
    """Where the row is now: the recorded line if it still holds the sentence, else a search by text."""
    by_key = {r.key: r for r in rows}
    r = by_key.get(line.ref)
    if r is not None and kalimat_cell(r) == line.kalimat:
        return r.key
    hits = [r.key for r in rows if kalimat_cell(r) == line.kalimat]
    return ", ".join(hits) if hits else "tidak ditemukan lagi (korpus sudah berubah)"


def note_kind(catatan: str) -> str:
    """[saran] = real error, wrong suggestion; [ragu] = owner unsure; any other note = lain."""
    m = re.match(r"\s*`?\\?\[(\w+)\\?\]", catatan)          # also \[saran\] from a Markdown editor
    return m.group(1).lower() if m and m.group(1).lower() in PREFIXES else "lain"


def note_counts(notes: list) -> dict:
    out: dict = {}
    for n in notes:
        c = out.setdefault(n["aturan"] or "?", {k: 0 for k in PREFIXES + ("lain",)})
        c[n["jenis"]] += 1
    return out


def default_hasil() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    return Path(base) / "SkripsiKit-dev" / HASIL


def cmd_read(args) -> int:
    data = load_rules(args.rules)
    if not args.doc.is_file():
        raise SystemExit(f"{args.doc} tidak ada")
    lines, answer = parse_doc(args.doc.read_text(encoding="utf-8"))
    rows = read_korpus(args.korpus)
    problems, fixes, notes = [], [], []
    for l in lines:
        if l.part not in (1, 3):
            continue
        a = norm(l.jawab)
        if a in YA:
            continue
        if a in TIDAK:
            fixes.append({"bagian": l.part, "no": l.no, "letak": l.ref, "letakSekarang": _locate(l, rows),
                          "aturan": l.rule, "kalimat": l.kalimat, "temuan": l.temuan, "catatan": l.catatan})
        elif not a:
            problems.append(f"bagian {l.part} baris {l.no} ({l.ref}): belum dijawab")
        else:
            problems.append(f"bagian {l.part} baris {l.no} ({l.ref}): jawaban {l.jawab!r} bukan ya/tidak")
    if not answer:
        problems.append("pertanyaan kw (US-03): belum dijawab")
    print(f"Bagian 1 dan 3: {len(fixes)} baris tidak setuju (perbaikan korpus):")
    for f in fixes:
        print(f"  bagian {f['bagian']} no {f['no']} {f['letak']} (sekarang {f['letakSekarang']}), aturan "
              f"{f['aturan']}: {f['kalimat']} | temuan {f['temuan']} | catatan: {f['catatan'] or '-'}")
    print(f"CATATAN pemilik (US-03, kata lain dengan kw): {answer or '(belum dijawab)'}")
    if args.nyata:
        path = args.nyata / NYATA_MD
        found = _findings(args.nyata)
        want = review_findings(found.get("findings", []), data)
        if not path.is_file():
            raise SystemExit(f"{path} tidak ada")
        nl, _ = parse_doc(path.read_text(encoding="utf-8"))
        part2 = check_nyata(nl, want)
        verdicts = {}
        for l in nl:
            if l.part != 2 or l.no < 0:
                continue
            a = norm(l.jawab)
            if l.catatan.strip():
                notes.append({"id": l.ref, "aturan": l.rule, "putusan": a, "jenis": note_kind(l.catatan),
                              "catatan": l.catatan.strip()})
            if a in (BENAR, SALAH):
                verdicts[l.ref] = a
            elif not a:
                part2.append(f"bagian 2 baris {l.no} ({l.ref}): belum dijawab")
            else:
                part2.append(f"bagian 2 baris {l.no} ({l.ref}): jawaban {l.jawab!r} bukan benar/salah")
        problems += part2
        out = args.nyata / VERDICTS
        if part2:
            print(f"{out} tidak ditulis: bagian 2 belum lengkap")
        else:
            verdicts = {str(f["id"]): verdicts[str(f["id"])] for f in want}
            out.write_text(json.dumps(verdicts, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
            n_salah = sum(1 for v in verdicts.values() if v == SALAH)
            print(f"{out}: {len(verdicts)} putusan ({len(verdicts) - n_salah} benar, {n_salah} salah)")
    hasil = {"tanggal": dt.date.today().isoformat(), "tidakSetuju": fixes, "jawabanKw": answer or "",
             "belumLengkap": problems}
    if args.nyata:
        hasil["catatanNyata"] = notes                      # real text possible: this file stays outside the repo
        hasil["jenisCatatanPerAturan"] = note_counts(notes)
        for rid, c in hasil["jenisCatatanPerAturan"].items():
            print(f"  catatan bagian 2 {rid}: " + ", ".join(f"{k} {v}" for k, v in c.items()))
    args.hasil.parent.mkdir(parents=True, exist_ok=True)
    args.hasil.write_text(json.dumps(hasil, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    print(f"{args.hasil}: catatan tinjauan")
    for p in problems:
        print("KURANG: " + p)
    return 1 if problems else 0


def parse(argv):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("make", "check", "read"):
        p = sub.add_parser(name)
        p.add_argument("--nyata", type=Path, help="folder kerja Task 36/37 (berisi gate-findings.json), di luar repo")
        p.add_argument("--doc", type=Path, default=DOC, help="berkas bagian 1 dan 3")
        p.add_argument("--rules", type=Path, default=None, help=argparse.SUPPRESS)
        p.add_argument("--korpus", type=Path, default=KORPUS, help=argparse.SUPPRESS)
        if name == "make":
            p.add_argument("--seed", type=int, default=SEED)
            p.add_argument("--timpa", action="store_true", help="timpa berkas yang sudah berisi jawaban")
        if name == "read":
            p.add_argument("--hasil", type=Path, help=f"tulis {HASIL} ke sini (bawaan: <nyata>/{HASIL}, "
                           f"tanpa --nyata %%LOCALAPPDATA%%/SkripsiKit-dev/{HASIL}); di luar repo")
    args = ap.parse_args(argv)
    if args.nyata:
        from eyd_nyata import inside
        args.nyata = args.nyata.resolve()
        if inside(args.nyata, ROOT):
            ap.error(f"--nyata {args.nyata} ada di dalam repo; teks nyata harus di luar repo")
        if not args.nyata.is_dir():
            ap.error(f"--nyata {args.nyata} bukan folder")
    if args.cmd == "read":
        from eyd_nyata import inside
        args.hasil = (args.hasil or (args.nyata / HASIL if args.nyata else default_hasil())).resolve()
        if inside(args.hasil, ROOT):
            ap.error(f"--hasil {args.hasil} ada di dalam repo; catatan tinjauan disimpan di luar repo")
    return args


def main(argv: list[str] | None = None) -> int:
    args = parse(argv)
    return {"make": cmd_make, "check": cmd_check, "read": cmd_read}[args.cmd](args)


if __name__ == "__main__":
    sys.exit(main())
