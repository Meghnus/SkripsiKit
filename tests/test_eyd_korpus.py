"""Task 9: the EYD rule engine against the corpus (tests/eyd/korpus/*.tsv), plus engine-wide checks.

Each corpus file is one family (sp = spacing). The row format is documented in tests/eyd_util.py.
"""
import json
from collections import Counter

import pytest

from eyd_util import (KORPUS, ROOT, all_rows, check_rows, code_lines, korpus_files, overlap, read_korpus, triples,
                      u16slice)

RULES = ROOT / "data" / "eyd" / "rules.json"
BAKU = ROOT / "data" / "eyd" / "baku.tsv"
ENGINE = ROOT / "src" / "vba" / "modEydRules.bas"
NOT_BAKU_RULES = ("US-01", "US-03", "US-08", "LX-K")      # F31: LX outranks them on every baku row


def rule_ids():
    return [r["id"] for r in json.loads(RULES.read_text(encoding="utf-8"))["rules"]]


@pytest.mark.parametrize("path", korpus_files(), ids=lambda p: p.stem)
def test_family(eyd, path):
    rows = read_korpus(path)
    assert rows, path.name
    found = check_rows(eyd, rows)
    bad = []
    for r in rows:
        got, want = triples(found[id(r)]), Counter(r.harapan)
        if got != want:
            bad.append(f"{r.where()}\n    want {sorted(want)}\n    got  {sorted(got)}")
    assert not bad, "\n".join(bad)


def test_coverage():
    ids = rule_ids()
    rows = all_rows()
    pos = Counter(a for r in rows for a in {h[0] for h in r.harapan})
    neg = Counter(n for r in rows for n in set(r.neg))
    unknown = sorted((set(pos) | set(neg)) - set(ids))
    assert not unknown, f"corpus names rules not in rules.json: {unknown}"
    short = [f"{i}: {pos[i]} positive, {neg[i]} neg rows" for i in ids if pos[i] < 3 or neg[i] < 3]
    assert not short, "\n".join(short)
    baku = set()
    for line in BAKU.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or not line.strip():
            continue
        cells = line.split("\t")
        if cells[0] == "tidak_baku":
            continue
        baku.add(cells[0].strip().lower())
    clash = [f"{r.where()}: {a} {t!r} is a tidak_baku of baku.tsv"
             for r in rows for a, t, _ in r.harapan if a in NOT_BAKU_RULES and t.lower() in baku]
    assert not clash, "\n".join(clash)


@pytest.fixture
def corpus_findings(eyd):
    rows = all_rows()
    found = check_rows(eyd, rows)
    return [(r, found[id(r)]) for r in rows]


def test_finding_offsets_point_into_input(corpus_findings):
    bad = []
    for r, fs in corpus_findings:
        for f in fs:
            if u16slice(r.kalimat, f["mulai"], f["panjang"]) != f["teks"]:
                bad.append(f"{r.where()}: {f['aturan']} {f['mulai']}+{f['panjang']} -> {f['teks']!r}")
    assert not bad, "\n".join(bad)


def test_finding_shape(eyd):
    f = eyd.check("hasil  penelitian")[0]
    assert list(f) == ["id", "aturan", "kategori", "mulai", "panjang", "teks", "saran", "pesan", "urlEyd",
                       "urlKbbi", "kelompok", "cekMiring"]
    assert f["aturan"] == "SP-04" and f["kategori"] == "A" and f["saran"] == [" "]
    assert f["urlEyd"] == "https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/"
    assert f["kelompok"] == "tandaBaca" and f["cekMiring"] is False and f["pesan"]
    assert eyd.check("hasil   penelitian")[0]["kategori"] == "B"


def test_one_finding_per_span(eyd, corpus_findings):
    bad = []
    for r, fs in corpus_findings:
        for i, a in enumerate(fs):
            for b in fs[i + 1:]:
                if overlap(a["mulai"], a["mulai"] + a["panjang"], b["mulai"], b["mulai"] + b["panjang"]):
                    bad.append(f"{r.where()}: {a['aturan']} {a['teks']!r} overlaps {b['aturan']} {b['teks']!r}")
    assert not bad, "\n".join(bad)
    fs = eyd.check("( lihat Tabel 2 )")
    assert [(f["aturan"], f["teks"]) for f in fs] == [("SP-03", "( "), ("SP-03", " )")]


def test_no_finding_contains_placeholder_or_url(word, corpus_findings):
    bad = []
    for r, fs in corpus_findings:
        urls = [(t["s"], t["s"] + t["n"]) for t in json.loads(word.Run("SK_EYD_Tokens", r.kalimat) or "[]")
                if t["k"] == "u"]
        for f in fs:
            a, b = f["mulai"], f["mulai"] + f["panjang"]
            if "￼" in f["teks"] or any(overlap(a, b, u0, u1) for u0, u1 in urls):
                bad.append(f"{r.where()}: {f['aturan']} {f['teks']!r}")
    assert not bad, "\n".join(bad)


def test_zone_selects_rules(eyd):
    assert [f["aturan"] for f in eyd.check("hasil  penelitian", "isi")] == ["SP-04"]
    assert eyd.check("hasil  penelitian", "judul") == []
    assert [f["aturan"] for f in eyd.check("hasil ( uji )", "judul:title")] == ["SP-03", "HK-21", "SP-03"]


def test_batch_keeps_rows(eyd):
    got = eyd.batch(["hasil  penelitian", "", "data ,lalu"])
    assert [[f["aturan"] for f in fs] for fs in got] == [["SP-04"], [], ["SP-01"]]


def test_no_word_model_calls_in_engine():
    banned = (".Words", ".Characters", ".Range(", "ActiveDocument", "Selection", "Open ", "ReadTextUtf8")
    text = ENGINE.read_text(encoding="ascii")
    bad = [line.strip() for line in code_lines(text) if any(b in line for b in banned)]
    assert not bad, bad


def test_corpus_files_exist():
    assert (KORPUS / "sp.tsv").exists()


@pytest.mark.parametrize("text, want", [
    ("hasil  penelitian", [("SP-04", "A")]),
    ("hasil   penelitian", [("SP-04", "B")]),
    ("   Hasil penelitian", [("SP-04", "B")]),
    ("hasil   penelitian", [("SP-04", "B")]),
    ("berat 5   kg", []),
])
def test_sp04_categories(eyd, text, want):
    assert [(f["aturan"], f["kategori"]) for f in eyd.check(text)] == want


# ---------- engine robustness (fix round 1: I3, I4) ----------

def _rule(rid, patterns):
    return {"id": rid, "category": "A", "group": "tandaBaca", "eyd": "penggunaan-tanda-baca/",
            "message": "uji", "patterns": patterns}


def _home_rules(eyd, extra):
    """Writes <home>/eyd/rules.json = the shipped rules with `extra` in front, then reloads."""
    doc = json.loads(RULES.read_text(encoding="utf-8"))
    doc["rules"] = extra + doc["rules"]
    (eyd.dir / "rules.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    eyd.reload()


def _log(eyd):
    p = eyd.dir.parent / "log.txt"
    return p.read_text(encoding="utf-8", errors="replace") if p.exists() else ""


def test_bad_rule_is_skipped_once_and_others_still_fire(eyd):
    bad = [
        _rule("ZZ-01", [{"match": [{"k": "s"}], "span": [1, 3], "fix": " "}]),          # span outside match
        _rule("ZZ-02", [{"match": [{"k": "w", "minLen": "abc"}], "fix": "x"}]),        # not a number
        _rule("ZZ-03", [{"fix": "x"}]),                                                # no match
        _rule("ZZ-04", "oops"),                                                        # patterns not an array
        _rule("ZZ-05", [{"match": [{"k": "w", "like": "[a"}], "fix": "x"}]),           # invalid Like pattern
        _rule("ZZ-06", [{"match": [{"k": "w"}], "fix": "{3}"}]),                       # fix names no predicate
    ]
    before = _log(eyd)
    _home_rules(eyd, bad)
    assert json.loads(eyd.word.Run("SK_EYD_DataInfo"))["source"] == "file"
    for _ in range(3):                                   # compiled once, not per paragraph
        assert [f["aturan"] for f in eyd.check("hasil  penelitian")] == ["SP-04"]
    assert [[f["aturan"] for f in fs] for fs in eyd.batch(["data ,lalu", "Uji Kemahiran(UKBI)"])] == \
        [["SP-01"], ["TKR-01"]]
    new = _log(eyd)[len(before):]
    for rid in ("ZZ-01", "ZZ-02", "ZZ-03", "ZZ-04", "ZZ-05", "ZZ-06"):
        assert new.count(f"rule {rid} skipped") == 1, (rid, new)


def test_patterns_over_boundaries_are_refused(eyd):
    rules = [
        _rule("ZZ-11", [{"match": [{"k": "s"}, {"k": "u"}], "fix": "{2}"}]),                 # span covers u
        _rule("ZZ-12", [{"match": [{"k": "s"}, {"k": "x"}], "span": [1, 1], "fix": "{2}"}]),  # fix names x
        _rule("ZZ-13", [{"match": [{"k": "s"}, {"k": "u"}], "span": [1, 1], "fix": " "}]),    # names u, outside span
    ]
    before = _log(eyd)
    _home_rules(eyd, rules)
    fs = eyd.check("lihat  https://contoh.ac.id")
    assert [(f["aturan"], f["teks"], f["saran"]) for f in fs] == [("ZZ-13", "  ", [" "])]
    assert eyd.check("data ￼") == []
    new = _log(eyd)[len(before):]
    assert "rule ZZ-11 skipped" in new and "rule ZZ-12 skipped" in new and "rule ZZ-13 skipped" not in new


def test_check_error_is_contained(eyd):
    text = "hasil  penelitian ini ,lalu"
    assert [f["aturan"] for f in eyd.check(text)] == ["SP-04", "SP-01"]
    before = _log(eyd)
    eyd.word.Run("SK_EYD_TestFault", 3)                  # raise at token 3, after the SP-04 candidate
    assert [f["aturan"] for f in eyd.check(text)] == ["SP-04"]
    assert "ERROR EYD: check stopped" in _log(eyd)[len(before):]
    assert [f["aturan"] for f in eyd.check(text)] == ["SP-04", "SP-01"]   # the fault fires once


# ---------- Task 12: headings and captions ----------

def test_tt06_labels_from_profile(eyd):
    """F55: the label comes from the umum profile's captions.labels / custom, plus Grafik."""
    for text, label in (("Gambar 2. Alur", "Gambar 2."), ("Tabel 2. Alur", "Tabel 2."),
                        ("Grafik 3. Tren", "Grafik 3."), ("Lampiran 1. Kuesioner", "Lampiran 1."),
                        ("Rumus 4. Regresi", "Rumus 4.")):
        got = [(f["aturan"], f["teks"]) for f in eyd.check(text, "keterangan")]
        assert got == [("TT-06", label)], (text, got)
    assert eyd.check("Dokumen 2. Alur", "keterangan") == []


def test_judul_zone_selects_rules(eyd):
    assert [f["aturan"] for f in eyd.check("Latar Belakang.", "judul")] == ["TT-10"]
    assert [f["aturan"] for f in eyd.check("Latar Belakang.", "isi")] == []
    assert [f["aturan"] for f in eyd.check("Pengaruh Media Terhadap Hasil", "judul")] == []
    assert [f["aturan"] for f in eyd.check("Pengaruh Media Terhadap Hasil", "judul:title")] == ["HK-21"]
    assert [f["aturan"] for f in eyd.check("Pengaruh Media Terhadap Hasil", "isi")] == []
