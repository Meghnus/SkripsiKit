"""Per-rule false-positive gate of the EYD checker (Task 37, P5b, P7).

    python tools/eyd_gate.py [--nyata <out>] [--verdicts <file>] [--apply] [--lang-report]
                             [--report-json <file>] [--no-lock]

Two corpora, one rule: the false-positive rate is counted per rule, never as an aggregate.
- Clean corpus (tests/eyd/bersih/*.txt, own writing): the texts are correct by construction, so every
  finding is a false positive. Each file goes through SK_EYD_CheckBatch in one call (paragraph order and
  zones kept, default settings: no "Saran lanjutan").
- Real corpus (`--nyata <out>`, the Task 36 work folder): each `<out>/anon/*.docx` is copied to a temp
  folder, opened read only in the private hidden Word and checked with SK_EYD_CheckDoc (zones, quotes and
  fields as in real use). The findings go to `<out>/gate-findings.json` (outside the repo, with context
  for the owner review of Task 38). A finding is a false positive only when `--verdicts` (Task 38
  `verdicts.json`, {finding id: "benar"|"salah"}) marks it "salah"; without verdicts the real corpus is
  reported but not judged.

Clean corpus file format (UTF-8): `#` lines are comments (licence header), blank lines are skipped, every
other line is one paragraph. Line prefixes: `== ` = a heading (zone judul), `- ` = a list item (zone
poin), `[ket] ` = a caption (zone keterangan), `[en] ` = an English paragraph (the document layer skips it
as foreign: never checked, never counted, only used by the language check);
`*...*` = an italic run (the markers are removed; findings with cekMiring inside it are dropped, as the
document layer does).

Output: per rule and corpus the findings, false positives, unjudged findings, words and false positives
per 1,000 words. The gate holds for a rule of category A when that (unrounded) rate is <= 1 on each corpus.
Status of an A rule: LULUS, GAGAL (over the gate, even as a lower bound), or BELUM DINILAI (real-corpus
findings without a verdict: never reported as passing). A real document whose SK_EYD_CheckDoc fails or is
incomplete stops the run (its words would dilute every rate). Verdicts that match no current finding are
counted and warned about. A corpus with 0 words is an error.
Exit code: 1 when an A rule is GAGAL on either corpus, or BELUM DINILAI on the real corpus with --verdicts
(also after --apply has demoted it: the gate failed and the data changed); otherwise 0.

--apply (data changes only):
  - each A rule over 1 per 1,000 words on either corpus: `category: "B"` plus
    `"demoted": "gerbang <date> <corpus>"` in data/eyd/rules.json;
  - LX-R over 1 per 1,000 words on the real corpus: `"defaultOff": true` on LX-R (P7);
  - each LX-A word with a false positive: a `kata<TAB>alasan` row in data/eyd/src/turun.tsv (F59);
  - each clean-corpus KT-01 hit: its word joins the list kt01Bukan (F54);
  - reruns `tools/eyd_data.py build`, reloads the data and prints one corpus row per false positive, to
    paste into the matching tests/eyd/korpus/*.tsv. Clean corpus: the sentence itself (it is ours) with the
    findings the engine gives now. Real corpus: never the real sentence, only a template naming the finding
    (the developer writes an own sentence).
--lang-report (P2): the language call (SK_EYD_LangProbe with the rules.json thresholds) of every clean
  paragraph, and with --nyata `<out>/bahasa.tsv`: every real-corpus paragraph classified `en` or `?`, with
  its counted words and English share (real text: written only to the work folder, never printed).
--report-json: the per-rule table as JSON (F61). It never holds real-corpus text.

Any Word use needs .superpowers/word.lock (house rules): the tool takes it unless --no-lock is given.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
BERSIH = ROOT / "tests" / "eyd" / "bersih"
RULES = ROOT / "data" / "eyd" / "rules.json"
TURUN = ROOT / "data" / "eyd" / "src" / "turun.tsv"
DOC = ROOT / "docs" / "research" / "eyd" / "gerbang-positif-palsu.md"
GATE = 1.0                       # false positives per 1,000 words (P5b)
TEKS_MAX = 40                    # most characters of a real-corpus finding text that --apply prints
CORPORA = ("bersih", "nyata")
DELETE = "∅"                # korpus harapan of a deletion fix (finding saran == [""])
ABBREV = {"dkk", "hlm", "no", "dr", "al", "dll", "dsb", "dst", "yth", "prof", "ir", "drs", "m.pd", "s.pd",
          "jl", "kab", "kec", "tbk", "pt", "cv", "vol", "ed", "h", "m", "s", "a", "b", "c", "d", "e"}
# line prefixes of the clean corpus: zone of the paragraph ("en" = English, skipped like the document layer)
PREFIX = {"== ": "judul", "- ": "poin", "[ket] ": "keterangan", "[en] ": "en"}


# ---------------------------------------------------------------- clean corpus (pure)
@dataclass
class Para:
    berkas: str
    baris: int
    text: str
    zona: str = "isi"
    en: bool = False
    ital: list = field(default_factory=list)      # [(start, length)] in UTF-16 units

    def where(self) -> str:
        return f"{self.berkas}:{self.baris}"


def u16len(s: str) -> int:
    return len(s.encode("utf-16-le")) // 2


def parse_line(line: str) -> tuple[str, list]:
    """Removes the `*` italic markers; returns the text and the italic runs (UTF-16 start, length)."""
    out, ital, pos, start = [], [], 0, None
    for ch in line:
        if ch == "*":
            if start is None:
                start = pos
            else:
                if pos > start:
                    ital.append((start, pos - start))
                start = None
            continue
        out.append(ch)
        pos += u16len(ch)
    if start is not None:
        raise ValueError(f"unbalanced '*' in {line!r}")
    return "".join(out), ital


def read_bersih(folder: Path = BERSIH) -> list[Para]:
    paras = []
    for path in sorted(folder.glob("*.txt")):
        if path.name.startswith("LICENSE-"):
            continue
        for n, raw in enumerate(path.read_text(encoding="utf-8").split("\n"), 1):
            line = raw.rstrip("\r")
            if not line.strip() or line.startswith("#"):
                continue
            zona, en = "isi", False
            for prefix, z in PREFIX.items():
                if line.startswith(prefix):
                    zona, line = z, line[len(prefix):]
                    break
            if zona == "en":
                zona, en = "isi", True
            text, ital = parse_line(line)
            if "\t" in text:
                raise ValueError(f"{path.name}:{n}: tab in a clean paragraph")
            paras.append(Para(path.name, n, text, zona, en, ital))
    return paras


def ital_arg(ital: list) -> str:
    return ";".join(f"{a}:{n}" for a, n in ital)


def in_ital(f: dict, ital: list) -> bool:
    a, b = int(f["mulai"]), int(f["mulai"]) + int(f["panjang"])
    return any(s <= a and b <= s + n for s, n in ital)


def sentence_at(text: str, start: int, length: int) -> str:
    """The sentence of text (a clean paragraph) that holds the span (UTF-16 offsets)."""
    pos, cut = 0, [0]
    units = []
    for ch in text:
        units.append(pos)
        pos += u16len(ch)
    for m in re.finditer(r"[.?!]\s+(?=[\"“(]?[A-Z0-9])", text):
        before = text[:m.start()].split()
        last = before[-1].lower().rstrip(".") if before else ""
        if last in ABBREV or re.fullmatch(r"(?:[a-z]\.)+[a-z]?", last):
            continue
        cut.append(m.end())
    cut.append(len(text))
    for a, b in zip(cut, cut[1:]):
        ua = units[a] if a < len(units) else pos
        ub = units[b] if b < len(units) else pos
        if ua <= start < ub or (start == ub and length == 0):
            return text[a:b].strip()
    return text.strip()


def saran0(f: dict) -> str:
    if not f.get("saran"):
        return ""
    return DELETE if f["saran"][0] == "" else f["saran"][0]


def harapan(findings: list) -> str:
    items = []
    for f in findings:
        s = saran0(f)
        sar = DELETE if s == DELETE else json.dumps(s, ensure_ascii=False)
        items.append(f'{f["aturan"]}:{json.dumps(f["teks"], ensure_ascii=False)}→{sar}')
    return " | ".join(items)


def escape_kalimat(text: str) -> str:
    out = []
    for ch in text:
        if ch == "\t":
            out.append("\\t")
        elif ord(ch) < 32 or ch in " ￼­":
            out.append(f"\\u{ord(ch):04X}")
        else:
            out.append(ch)
    return "".join(out)


# ---------------------------------------------------------------- rules data (pure)
def load_rules(path: Path | None = None) -> dict:
    """rules.json; RULES is read at call time (tests point it at a temp copy)."""
    return json.loads((path or RULES).read_text(encoding="utf-8"))


def lang_call(probe: dict, settings: dict) -> str:
    """The paragraph walk's call (modEydScan.Finish): ? below shortParaWords, en at englishRatio."""
    short = int(settings.get("shortParaWords", 8))
    ratio = float(settings.get("englishRatio", 0.6))
    if probe["counted"] < short:
        return "?"
    return "en" if probe["en"] >= ratio * probe["counted"] else "id"


def load_verdicts(path: Path) -> dict:
    """Task 38 verdicts.json (tools/eyd_review.py read): {finding id: "benar"|"salah"}, normalised."""
    return {str(k): str(v).lower() for k, v in json.loads(Path(path).read_text(encoding="utf-8")).items()}


PASS, FAIL, OPEN = "LULUS", "GAGAL", "BELUM DINILAI"


def rule_rows(rules: list, findings: list, words: int, verdicts: dict | None, judged: bool) -> list[dict]:
    """One row per rule of rules.json (in file order).

    Clean corpus (judged=True, verdicts=None): every finding is a false positive. Real corpus without
    verdicts (judged=False): nothing is judged. With verdicts: fp = findings marked "salah", unjudged =
    findings without a verdict. The unrounded rate decides (as a lower bound while findings are
    unjudged); per1000 is shown only when nothing is unjudged. Status of an A rule: GAGAL when the rate is
    over the gate, else BELUM DINILAI when findings are unjudged, else LULUS."""
    if words <= 0:
        raise SystemExit("korpus tanpa kata: gerbang tidak dapat dihitung (0 kata bukan lulus)")
    by = Counter(f["aturan"] for f in findings)
    by_a = Counter(f["aturan"] for f in findings if f.get("kategori") == "A")
    rows = []
    for r in rules:
        rid = r["id"]
        n = by[rid]
        row = {"aturan": rid, "kategori": r["category"], "findings": n, "findingsA": by_a[rid], "words": words}
        if verdicts is None and judged:
            fp, unjudged = n, 0
        elif verdicts is None:
            fp, unjudged = None, n
        else:
            mine = [f for f in findings if f["aturan"] == rid]
            row["judged"] = sum(1 for f in mine if f["id"] in verdicts)
            fp = sum(1 for f in mine if verdicts.get(f["id"]) == "salah")
            unjudged = n - row["judged"]
        rate = None if fp is None else 1000.0 * fp / words
        row["fp"], row["unjudged"], row["rate"] = fp, unjudged, rate
        row["per1000"] = round(rate, 3) if rate is not None and not unjudged else None
        if r["category"] == "A":
            if rate is not None and rate > GATE:
                row["status"] = FAIL
            elif unjudged:
                row["status"] = OPEN
            else:
                row["status"] = PASS
        rows.append(row)
    return rows


def failures(rows: list) -> list[dict]:
    """A rules over the gate (the unrounded rate decides)."""
    return [r for r in rows if r.get("status") == FAIL]


def undecided(rows: list) -> list[dict]:
    """A rules with findings that have no verdict: never reported as passing."""
    return [r for r in rows if r.get("status") == OPEN]


def orphan_verdicts(verdicts: dict, findings: list) -> list[str]:
    """Verdict ids that match no current finding (offsets moved, data changed, finding gone)."""
    ids = {f["id"] for f in findings}
    return sorted(k for k in verdicts if k not in ids)


def demote(text: str, rid: str, note: str) -> str:
    """rules.json text with rule rid set to category B plus "demoted" (hand formatting kept)."""
    pat = re.compile(r'("id": "' + re.escape(rid) + r'",\n(\s*)"category": )"A",\n')
    m = pat.search(text)
    if not m:
        raise SystemExit(f"rules.json: aturan {rid} kategori A tidak ditemukan")
    repl = m.group(1) + '"B",\n' + m.group(2) + f'"demoted": {json.dumps(note, ensure_ascii=False)},\n'
    return text[:m.start()] + repl + text[m.end():]


def default_off(text: str, rid: str) -> str:
    pat = re.compile(r'("id": "' + re.escape(rid) + r'",\n(\s*)"category": "[ABC]",\n)')
    m = pat.search(text)
    if not m:
        raise SystemExit(f"rules.json: aturan {rid} tidak ditemukan")
    block = text[m.end():text.find("\n    }", m.end())]
    if '"defaultOff": true' in block:
        return text
    return text[:m.end()] + m.group(2) + '"defaultOff": true,\n' + text[m.end():]


def add_to_list(text: str, name: str, words: list) -> str:
    """Appends words (not yet present) to the one-line list `name` of rules.json `lists`."""
    m = re.search(r'("' + re.escape(name) + r'": \[)([^\]\n]*)(\])', text)
    if not m:
        raise SystemExit(f"rules.json: daftar {name} tidak ditemukan")
    have = json.loads("[" + m.group(2) + "]")
    new = [w for w in dict.fromkeys(words) if w not in have]
    if not new:
        return text
    body = m.group(2) + "".join(", " + json.dumps(w, ensure_ascii=False) for w in new)
    return text[:m.start()] + m.group(1) + body + m.group(3) + text[m.end():]


def turun_add(path: Path, words: list, alasan: str) -> list:
    """Appends `kata<TAB>alasan` rows for words not yet in turun.tsv; returns the added words."""
    text = path.read_text(encoding="utf-8")
    have = {l.split("\t")[0].strip().lower() for l in text.splitlines()
            if l.strip() and not l.startswith("#")}
    new = [w for w in dict.fromkeys(w.lower() for w in words) if w not in have]
    if new:
        if not text.endswith("\n"):
            text += "\n"
        text += "".join(f"{w}\t{alasan}\n" for w in new)
        path.write_text(text, encoding="utf-8")
    return new


def kt01_word(teks: str) -> str:
    return teks.split()[-1].lower() if teks.split() else teks.lower()


# ---------------------------------------------------------------- engine calls (Word)
def batch(app, texts: list, zones: list) -> list:
    if not texts:
        return []
    raw = app.Run("SK_EYD_CheckBatch", "\n".join(texts), "isi", "\n".join(zones), False)
    out = json.loads(raw or "[]")
    if len(out) != len(texts):
        raise SystemExit(f"SK_EYD_CheckBatch: {len(out)} hasil untuk {len(texts)} paragraf")
    return out


def word_count(app, text: str) -> int:
    toks = json.loads(app.Run("SK_EYD_Tokens", text) or "[]")
    return sum(1 for t in toks if t.get("k") == "w")


def check_bersih(app, paras: list) -> tuple[list, int, dict]:
    """Findings (each with berkas, baris, zona) and checked words of the clean corpus."""
    findings, words, per_file = [], 0, Counter()
    files: dict[str, list] = {}
    for p in paras:
        files.setdefault(p.berkas, []).append(p)
    for name, group in files.items():
        todo = [p for p in group if not p.en]
        for p, fs in zip(todo, batch(app, [p.text for p in todo], [p.zona for p in todo])):
            n = word_count(app, p.text)
            words += n
            per_file[name] += n
            for f in fs:
                if f.get("cekMiring") and in_ital(f, p.ital):
                    continue
                f = dict(f)
                f["id"] = f"{p.berkas}:{p.baris}:{f['mulai']}:{f['aturan']}"
                f["berkas"], f["baris"], f["zona"] = p.berkas, p.baris, p.zona
                findings.append(f)
    return findings, words, dict(per_file)


def cold_start(app) -> dict:
    """Wall-clock ms (COM call included) of the first data load, lexicon load and English-list load
    after SK_EYD_Reload, and of a warm language probe (carry: English list cold start).
    Side effect: SK_EYD_Reload on the Word it is given (the data is read again from the same home)."""
    import time
    app.Run("SK_EYD_Reload")
    marks = [time.perf_counter()]
    app.Run("SK_EYD_DataInfo")                      # rules, lists, TSVs
    marks.append(time.perf_counter())
    app.Run("SK_EYD_Known", "uji")                  # hunspell lexicon
    marks.append(time.perf_counter())
    app.Run("SK_EYD_LangProbe", "data uji")         # en_US.txt (IsEnglishToken)
    marks.append(time.perf_counter())
    app.Run("SK_EYD_LangProbe", "data uji")
    marks.append(time.perf_counter())
    ms = [round(1000 * (b - a), 1) for a, b in zip(marks, marks[1:])]
    return {"dataMs": ms[0], "lexiconMs": ms[1], "englishMs": ms[2], "warmProbeMs": ms[3]}


def lang_bersih(app, paras: list, settings: dict) -> dict:
    """The language call of every clean paragraph against what it is ([en] or Indonesian)."""
    cold = cold_start(app)
    wrong, share_id, share_en, calls = [], [], [], Counter()
    for p in paras:
        probe = json.loads(app.Run("SK_EYD_LangProbe", p.text, ital_arg(p.ital)))
        call = lang_call(probe, settings)
        calls[("en" if p.en else "id") + ">" + call] += 1
        share = probe["en"] / probe["counted"] if probe["counted"] else 0.0
        if probe["counted"] >= int(settings.get("shortParaWords", 8)):     # only these can be called en
            (share_en if p.en else share_id).append(share)
        if (p.en and call != "en") or (not p.en and call == "en"):
            wrong.append({"tempat": p.where(), "harus": "en" if p.en else "id", "panggilan": call,
                          "kata": probe["counted"], "en": probe["en"]})
    return {"panggilan": dict(sorted(calls.items())), "salah": wrong, "mulaiDingin": cold,
            "maksEnDiId": round(max(share_id), 3) if share_id else None,
            "minEnDiEn": round(min(share_en), 3) if share_en else None,
            "settings": {"englishRatio": settings.get("englishRatio"),
                         "shortParaWords": settings.get("shortParaWords")}}


WD_DO_NOT_SAVE = 0
STORY_TYPE = {"m": 1, "f": 2, "e": 3}


def _context(doc, story: str, a: int, n: int, width: int = 60) -> tuple[str, str]:
    try:
        r = doc.StoryRanges(STORY_TYPE[story[:1]])
        end = r.End
        r.SetRange(max(0, a - width), a)
        left = r.Text or ""
        r.SetRange(a + n, min(end, a + n + width))
        return left, r.Text or ""
    except Exception:  # noqa: BLE001
        return "", ""


def check_nyata(app, out: Path, tmp: Path, lang: bool, settings: dict) -> tuple[list, int, list]:
    """Findings (with ids and context) and checked words of the real corpus; bahasa rows when lang."""
    files = sorted((out / "anon").glob("*.docx"))
    if not files:
        raise SystemExit(f"--nyata {out}: tidak ada anon/*.docx")
    findings, words, bahasa = [], 0, []
    for path in files:
        short = path.stem
        staged = tmp / f"gate-{short}.docx"
        shutil.copyfile(path, staged)
        doc = app.Documents.Open(FileName=str(staged), ConfirmConversions=False, ReadOnly=True,
                                 AddToRecentFiles=False, PasswordDocument="sk-no-password",
                                 Revert=False, Visible=True, NoEncodingDialog=True)
        try:
            doc.Activate()
            res = json.loads(app.Run("SK_EYD_CheckDoc") or "null")
            if not isinstance(res, dict) or res.get("complete") is not True:
                # a failed or partial check would add words without findings and dilute every rate
                why = "null" if not isinstance(res, dict) else "complete=" + json.dumps(res.get("complete"))
                raise SystemExit(f"berkas {short}: SK_EYD_CheckDoc gagal ({why}); gerbang dihentikan, "
                                 "kata berkas ini tidak dihitung")
            paras = json.loads(app.Run("SK_EYD_Paras") or "[]")
            n = 0
            for p in paras:
                text = str(p.get("text") or "")
                if p.get("zone") != "skip" and text.strip():
                    n += word_count(app, text)
                if lang and text.strip():
                    probe = json.loads(app.Run("SK_EYD_LangProbe", text, str(p.get("ital") or "")))
                    call = lang_call(probe, settings)
                    if call in ("en", "?"):
                        share = probe["en"] / probe["counted"] if probe["counted"] else 0.0
                        bahasa.append([short, p.get("i"), call, p.get("zone"), p.get("skipWhy"),
                                       probe["counted"], f"{share:.2f}",
                                       re.sub(r"[\t\r\n\x0b]", " ", text)])
            words += n
            for f in res.get("findings", []):
                g = {k: f.get(k) for k in ("aturan", "kategori", "story", "mulai", "panjang", "teks", "saran",
                                            "pesan", "kelompok")}
                g["id"] = f"{short}:{f.get('story')}:{f.get('mulai')}:{f.get('aturan')}"
                g["berkas"] = short
                g["kiri"], g["kanan"] = _context(doc, str(f.get("story") or "m"), int(f.get("mulai") or 0),
                                                 int(f.get("panjang") or 0))
                findings.append(g)
            print(f"  {short}: {n} kata, {len(res.get('findings', []))} temuan")
        finally:
            doc.Close(WD_DO_NOT_SAVE)
            doc = None
            staged.unlink(missing_ok=True)
    return findings, words, bahasa


# ---------------------------------------------------------------- report
def table(rows: list, corpus: str) -> list[str]:
    lines = [f"Korpus {corpus}: {rows[0]['words'] if rows else 0} kata",
             "| Aturan | Kat. | Temuan | Temuan A | Positif palsu | Belum dinilai | Per 1.000 kata | Gerbang |",
             "|---|---|---:|---:|---:|---:|---:|---|"]
    for r in rows:
        if r["findings"] == 0 and r["kategori"] != "A" and r["aturan"] not in ("KT-01", "LX-R"):
            continue
        if r["per1000"] is not None:
            rate = f"{r['per1000']:.2f}"
        elif r["rate"] is not None:
            rate = f">= {r['rate']:.2f}"                  # lower bound while findings are unjudged
        else:
            rate = "-"
        fp = "-" if r["fp"] is None else str(r["fp"])
        lines.append(f"| {r['aturan']} | {r['kategori']} | {r['findings']} | {r['findingsA']} | {fp} | "
                     f"{r['unjudged']} | {rate} | {r.get('status', '')} |")
    lines.append("(baris aturan B/C tanpa temuan tidak dicetak; JSON memuat semua aturan)")
    return lines


def write_json(path: Path, report: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")


# ---------------------------------------------------------------- apply
def rebuild() -> None:
    """tools/eyd_data.py build (turun.tsv feeds the baku.tsv categories)."""
    subprocess.run([sys.executable, str(ROOT / "tools" / "eyd_data.py"), "build"], check=True, cwd=ROOT)


def reload_data(app, home: Path | None) -> None:
    """Copies data/eyd into the session's eyd home (when the tool owns it) and reloads."""
    if home is not None:
        for p in (ROOT / "data" / "eyd").iterdir():
            if p.is_file():
                shutil.copy2(p, home / p.name)
    app.Run("SK_EYD_Reload")


def apply(app, home: Path | None, report: dict, bersih: list, nyata: list, paras: list) -> list[str]:
    """The data changes of --apply; returns the corpus rows to paste (printed by main)."""
    date = dt.date.today().isoformat()
    text = RULES.read_text(encoding="utf-8")
    changes = []
    for corpus in CORPORA:
        for r in failures(report.get(corpus, {}).get("rows", [])):
            if f'"id": "{r["aturan"]}",' in text and re.search(
                    r'"id": "' + re.escape(r["aturan"]) + r'",\n\s*"category": "A"', text):
                text = demote(text, r["aturan"], f"gerbang {date} {corpus}")
                changes.append(f"{r['aturan']}: A -> B (gerbang {date} {corpus}, {r['rate']:.3f} per 1.000 kata)")
    lxr = [r for r in report.get("nyata", {}).get("rows", []) if r["aturan"] == "LX-R"]
    if lxr and lxr[0]["rate"] is not None and lxr[0]["rate"] > GATE:      # a lower bound already decides
        new = default_off(text, "LX-R")
        if new != text:
            text = new
            changes.append(f"LX-R: defaultOff (korpus nyata {lxr[0]['rate']:.3f} per 1.000 kata)")
    salah = set(report.get("_salah", []))
    fps = {"bersih": bersih, "nyata": [f for f in nyata if f["id"] in salah]}
    kt01 = [kt01_word(f["teks"]) for f in bersih if f["aturan"] == "KT-01"]
    if kt01:
        new = add_to_list(text, "kt01Bukan", kt01)
        if new != text:
            text = new
            changes.append(f"kt01Bukan + {sorted(set(kt01))}")
    if changes:
        RULES.write_text(text, encoding="utf-8")
        json.loads(RULES.read_text(encoding="utf-8"))         # still valid JSON
    for corpus, fs in fps.items():
        lxa = [f["teks"] for f in fs if f["aturan"] == "LX-A"]
        added = turun_add(TURUN, lxa, f"gerbang {date} {corpus}: positif palsu LX-A") if lxa else []
        if added:
            changes.append(f"turun.tsv + {added}")
    rebuild()
    reload_data(app, home)
    for c in changes:
        print("UBAH: " + c)
    if not changes:
        print("UBAH: tidak ada")
    rows = []
    by_where = {p.where(): p for p in paras}
    for f in bersih:
        p = by_where[f"{f['berkas']}:{f['baris']}"]
        sent = sentence_at(p.text, int(f["mulai"]), int(f["panjang"]))
        now = batch(app, [sent], [p.zona])[0]
        rule = f["aturan"]
        if any(g["aturan"] == rule for g in now):
            note = f"gerbang {date} {p.where()}: positif palsu {rule} yang masih muncul (perilaku sekarang)"
        else:
            note = f"neg:{rule} gerbang {date} {p.where()}"
        rows.append("\t".join([escape_kalimat(sent), "" if p.zona == "isi" else p.zona, harapan(now), note]))
    for f in fps["nyata"]:
        rows.append("\t".join([f"<KALIMAT SENDIRI yang memuat {json.dumps(capped(f['teks']), ensure_ascii=False)}>",
                               "", "", f"neg:{f['aturan']} gerbang {date} nyata {f['id']}"]))
    return rows


def capped(teks, limit: int = TEKS_MAX) -> str:
    """A real-corpus finding text as printed: at most `limit` characters, so it never carries a sentence."""
    teks = re.sub(r"\s+", " ", str(teks or ""))
    return teks if len(teks) <= limit else teks[:limit - 1] + "…"


# ---------------------------------------------------------------- main
def gate_line(rows: list) -> str:
    """lulus only when every A rule is LULUS; otherwise the failed and the unjudged rules by name."""
    bad, open_ = failures(rows), undecided(rows)
    if not bad and not open_:
        return "lulus"
    parts = []
    if bad:
        parts.append("gagal " + ", ".join(f"{r['aturan']} {r['rate']:.3f}" for r in bad))
    if open_:
        parts.append("belum dinilai " + ", ".join(f"{r['aturan']} ({r['unjudged']} temuan tanpa putusan)"
                                                  for r in open_))
    return "; ".join(parts)


def exit_code(report: dict, verdicts_given: bool) -> int:
    """1 when an A rule failed on either corpus, or (with --verdicts) has unjudged real-corpus findings."""
    for corpus in CORPORA:
        rows = report.get(corpus, {}).get("rows", [])
        if failures(rows) or (corpus == "nyata" and verdicts_given and undecided(rows)):
            return 1
    return 0


def run(app, args, home: Path | None, tmp: Path) -> dict:
    data = load_rules()
    rules, settings = data["rules"], data.get("settings", {})
    report: dict = {"tanggal": dt.date.today().isoformat(), "gerbang": GATE}
    paras = read_bersih(args.bersih)
    bersih, words, per_file = check_bersih(app, paras)
    report["bersih"] = {"words": words, "berkas": per_file, "rows": rule_rows(rules, bersih, words, None, True),
                        "temuan": [{k: f[k] for k in ("aturan", "kategori", "berkas", "baris", "teks", "saran")}
                                   for f in bersih]}
    if args.lang_report:
        report["bersih"]["bahasa"] = lang_bersih(app, paras, settings)
    nyata, bahasa = [], []
    if args.nyata:
        verdicts = None
        if args.verdicts:
            verdicts = load_verdicts(args.verdicts)
        nyata, nwords, bahasa = check_nyata(app, args.nyata, tmp, args.lang_report, settings)
        write_json(args.nyata / "gate-findings.json", {"tanggal": report["tanggal"], "words": nwords,
                                                        "findings": nyata})
        report["nyata"] = {"words": nwords, "rows": rule_rows(rules, nyata, nwords, verdicts, verdicts is not None),
                           "berkas": len({f["berkas"] for f in nyata})}
        if verdicts is not None:
            report["_salah"] = sorted(k for k, v in verdicts.items() if v == "salah")
            orphans = orphan_verdicts(verdicts, nyata)
            report["nyata"]["putusanYatim"] = len(orphans)
            if orphans:
                print(f"PERINGATAN: {len(orphans)} putusan tidak cocok dengan temuan sekarang (posisi atau data "
                      "berubah sejak tinjauan?); putusan itu tidak dipakai")
        if args.lang_report:
            path = args.nyata / "bahasa.tsv"
            lines = ["# berisi teks nyata: jangan disalin ke repo",
                     "berkas\tparagraf\tbahasa\tzona\tlewat\tkata\tporsi_en\tteks"]
            lines += ["\t".join(str(c) for c in row) for row in bahasa]
            path.write_text("\n".join(lines) + "\n", encoding="utf-8")
            report["nyata"]["bahasa"] = {"en": sum(1 for b in bahasa if b[2] == "en"),
                                         "?": sum(1 for b in bahasa if b[2] == "?"), "berkas": str(path)}
    for corpus in CORPORA:
        if corpus in report:
            print("\n".join(table(report[corpus]["rows"], corpus)))
            print(f"GERBANG {corpus}: " + gate_line(report[corpus]["rows"]))
    if args.nyata and not args.verdicts:
        print("korpus nyata belum dinilai: menunggu putusan pemilik (verdicts.json, Task 38)")
    if args.lang_report:
        lb = report["bersih"]["bahasa"]
        print(f"bahasa bersih: {lb['panggilan']}; salah panggil {len(lb['salah'])}; "
              f"porsi en tertinggi di paragraf id {lb['maksEnDiId']}, terendah di paragraf en {lb['minEnDiEn']}")
        for w in lb["salah"]:
            print(f"  {w['tempat']}: harus {w['harus']}, dipanggil {w['panggilan']} ({w['en']}/{w['kata']})")
        print(f"mulai dingin (ms, termasuk panggilan COM): {lb['mulaiDingin']}")
    if args.apply:
        rows = apply(app, home, report, bersih, nyata, paras)
        print(f"Baris korpus untuk ditempel ({len(rows)}):")
        for r in rows:
            print(r)
    report.pop("_salah", None)
    if args.report_json:
        write_json(args.report_json, report)
    return report


def parse(argv):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--nyata", type=Path, help="folder kerja Task 36 (berisi anon/*.docx), di luar repo")
    ap.add_argument("--verdicts", type=Path, help="verdicts.json Task 38 ({id temuan: benar|salah})")
    ap.add_argument("--apply", action="store_true", help="terapkan penurunan ke data dan cetak baris korpus")
    ap.add_argument("--lang-report", action="store_true", help="laporan panggilan bahasa (P2)")
    ap.add_argument("--report-json", type=Path, help="tulis tabel per aturan sebagai JSON")
    ap.add_argument("--bersih", type=Path, default=BERSIH, help=argparse.SUPPRESS)
    ap.add_argument("--no-lock", action="store_true", help="pemanggil sudah memegang .superpowers/word.lock")
    args = ap.parse_args(argv)
    if args.verdicts and not args.nyata:
        ap.error("--verdicts butuh --nyata")
    if args.nyata:
        from eyd_nyata import inside
        args.nyata = args.nyata.resolve()
        if inside(args.nyata, ROOT):
            ap.error(f"--nyata {args.nyata} ada di dalam repo; korpus nyata harus di luar repo")
        if not (args.nyata / "anon").is_dir():
            ap.error(f"--nyata {args.nyata}: folder anon tidak ada (jalankan eyd_nyata.py intake dulu)")
    if args.verdicts and not args.verdicts.is_file():
        ap.error(f"--verdicts {args.verdicts} tidak ada")
    return args


def main(argv: list[str] | None = None, app=None) -> int:
    """app = a Word that already has the add-in and the EYD data loaded (tests); otherwise the tool
    starts its own private hidden Word under word.lock."""
    args = parse(argv)
    tmp = Path(tempfile.mkdtemp(prefix="sk-gate-"))
    report: dict = {}
    try:
        if app is not None:
            report = run(app, args, None, tmp)
            return exit_code(report, bool(args.verdicts))
        from eyd_nyata import Session
        from wordsession import LeftoverGuard
        if not (ROOT / "dist" / "SkripsiKit.dotm").exists():
            raise SystemExit("dist/SkripsiKit.dotm tidak ada: jalankan dulu python tools/build.py (di bawah word.lock)")
        if not args.no_lock:
            from run_tests import acquire_lock
            acquire_lock("eyd_gate")
        try:
            with LeftoverGuard("eyd_gate"):
                with Session(tmp / "word") as s:
                    report = run(s.app, args, s.home / "eyd", tmp)
        finally:
            if not args.no_lock:
                from run_tests import release_lock
                release_lock()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return exit_code(report, bool(args.verdicts))


if __name__ == "__main__":
    sys.exit(main())
