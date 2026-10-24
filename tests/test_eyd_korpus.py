"""Task 9: the EYD rule engine against the corpus (tests/eyd/korpus/*.tsv), plus engine-wide checks.

Each corpus file is one family (sp = spacing). The row format is documented in tests/eyd_util.py.
"""
import json
from collections import Counter

import pytest

from eyd_util import KORPUS, ROOT, all_rows, check_rows, code_lines, korpus_files, overlap, read_korpus, triples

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
        got, want = triples(found[id(r)]), set(r.harapan)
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
            if r.kalimat[f["mulai"]:f["mulai"] + f["panjang"]] != f["teks"]:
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
    assert [f["aturan"] for f in eyd.check("hasil ( uji )", "judul:title")] == ["SP-03", "SP-03"]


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
