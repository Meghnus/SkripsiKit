"""Task 9: the EYD rule engine against the corpus (tests/eyd/korpus/*.tsv), plus engine-wide checks.

Each corpus file is one family (sp = spacing). The row format is documented in tests/eyd_util.py.
"""
import json
from collections import Counter

import pytest

from eyd_util import (KORPUS, ROOT, all_rows, check_rows, code_lines, eyd_advanced, korpus_files, overlap,
                      read_korpus, triples, u16slice)

RULES = ROOT / "data" / "eyd" / "rules.json"
BAKU = ROOT / "data" / "eyd" / "baku.tsv"
ENGINE = ROOT / "src" / "vba" / "modEydRules.bas"
NOT_BAKU_RULES = ("US-01", "US-03", "US-08", "LX-K")      # F31: LX outranks them on every baku row


def baku_rows(path=BAKU):
    """tidak_baku (lower) -> row dict of baku.tsv; the header names the columns (the first one is `id`)."""
    out, head = {}, None
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or not line.strip():
            continue
        cells = line.split("\t")
        if head is None:
            head = cells
            assert "tidak_baku" in head, head
            continue
        row = dict(zip(head, cells))
        out[row["tidak_baku"].strip().lower()] = row
    return out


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
    baku = set(baku_rows())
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


def test_pattern_message_key(eyd):
    a = eyd.check("(2011, hlm.20)")
    b = eyd.check("(2011, hal. 20)")
    assert [f["aturan"] for f in a] == ["SA-07"] and [f["aturan"] for f in b] == ["SA-07"]
    assert "spasi" in a[0]["pesan"] and "hlm." in b[0]["pesan"] and "spasi" not in b[0]["pesan"]
    assert a[0]["pesan"] != b[0]["pesan"] and a[0]["saran"] == [] and b[0]["saran"] == []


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


# ---------- Task 13: comma and colon ----------

def _ids(fs):
    return [f["aturan"] for f in fs]


def test_koma_corpus_exists():
    assert (KORPUS / "koma.tsv").exists()


def test_tk04_karena_b_sehingga_c(eyd):
    """Panel 3 Q4: ", karena" is TK-04 (B); ", sehingga" is TK-04b (C), shown only with Saran lanjutan."""
    fs = eyd.check("nilai meningkat, karena dapat")
    assert [(f["aturan"], f["kategori"], f["teks"], f["saran"]) for f in fs] == [("TK-04", "B", ", ", [" "])]
    assert eyd.check("nilai meningkat, sehingga dapat") == []                 # default filter: C hidden
    with eyd_advanced(eyd):
        fs = eyd.check("nilai meningkat, sehingga dapat")
        assert [(f["aturan"], f["kategori"], f["saran"]) for f in fs] == [("TK-04b", "C", [" "])]
    assert eyd.check("nilai meningkat, sehingga dapat") == []
    for neg in ("hasil naik, misalnya, karena beban", "hasil naik (lihat Tabel 2), karena beban"):
        assert eyd.check(neg) == [], neg


def test_td03_legend_exceptions(eyd):
    """Panel 3 Q6: legends are skipped; elsewhere TD-03 is B without a fix; never in tables."""
    for neg in ("Ho : Tidak ada pengaruh", "H1 : Ada pengaruh", "Y : variabel terikat"):
        assert eyd.check(neg) == [], neg
    assert eyd.batch(["Keterangan:", "X1 : motivasi", "X2 : minat"]) == [[], [], []]
    for pos in ("Tujuan : menguji", "Metode penelitian : kuantitatif"):
        fs = eyd.check(pos)
        assert [(f["aturan"], f["kategori"], f["teks"], f["saran"]) for f in fs] == [("TD-03", "B", " :", [])], pos
    assert eyd.check("Tujuan : menguji", "tabel") == []


def test_td03_block_follows_batch_order(eyd):
    """The Keterangan / dengan block is scan state: it depends on the paragraph order inside one batch,
    ends at a longer paragraph or a heading, and never leaks into the next call."""
    legend = ["Keterangan:", "X1 : motivasi belajar", "Motivasi belajar : skor angket"]
    assert [_ids(fs) for fs in eyd.batch(legend)] == [[], [], []]
    assert [_ids(fs) for fs in eyd.batch(list(reversed(legend)))] == [["TD-03"], [], []]
    assert [_ids(fs) for fs in eyd.batch(["dengan:", "Motivasi belajar : skor angket"])] == [[], []]
    # Task 14: the opener "dimana" is itself a KD-01 finding (F42); the block it opens still holds no TD-03
    assert [_ids(fs) for fs in eyd.batch(["dimana:", "Motivasi belajar : skor angket"])] == [["KD-01"], []]
    # M4: an opener paragraph without ":" opens no block
    assert [_ids(fs) for fs in eyd.batch(["Dengan demikian, hipotesis diterima.", "Tujuan : menguji"])] == \
        [[], ["TD-03"]]
    long = ("Paragraf ini menjelaskan hasil uji regresi dengan jumlah kata yang jauh lebih banyak "
            "dari dua belas kata.")
    assert [_ids(fs) for fs in eyd.batch(["Keterangan:", long, "Tujuan : menguji"])] == [[], [], ["TD-03"]]
    assert [_ids(fs) for fs in eyd.batch(["Keterangan:", "", "Tujuan : menguji"])] == [[], [], []]
    got = eyd.batch(["Keterangan:", "Hasil Penelitian", "Tujuan : menguji"], zones=["isi", "judul", ""])
    assert [_ids(fs) for fs in got] == [[], [], ["TD-03"]]                      # a heading closes the block
    eyd.batch(["Keterangan:"])
    assert [_ids(fs) for fs in eyd.batch(["Tujuan : menguji"])] == [["TD-03"]]  # fresh state per call
    assert [_ids(fs) for fs in eyd.batch(["Keterangan:", "Tujuan : menguji"], alone=True)] == [[], ["TD-03"]]
    assert _ids(eyd.check("Tujuan : menguji")) == ["TD-03"]                    # one paragraph: no state


def _apply(text, f):
    return text[:f["mulai"]] + f["saran"][0] + text[f["mulai"] + f["panjang"]:]


def test_deletion_fix(eyd):
    """M4: fix "{del}" gives saran [""] (delete the span); a message-only finding gives saran []."""
    text = "Kegiatan ini meliputi: persiapan dan pelaksanaan."
    fs = eyd.check(text)
    assert [(f["aturan"], f["teks"], f["saran"]) for f in fs] == [("TD-01", ":", [""])]
    assert _apply(text, fs[0]) == "Kegiatan ini meliputi persiapan dan pelaksanaan."
    for text, want in (("Kegiatan ini meliputi:persiapan dan evaluasi.", "Kegiatan ini meliputi persiapan dan evaluasi."),
                       ("Data penelitian ini berupa :skor angket.", "Data penelitian ini berupa skor angket."),
                       ("Kegiatan ini meliputi : persiapan.", "Kegiatan ini meliputi persiapan."),
                       ("Jumlah sampel adalah:30 siswa.", "Jumlah sampel adalah 30 siswa.")):
        fs = eyd.check(text)                                           # I3: never glues two words
        assert _ids(fs) == ["TD-01"] and _apply(text, fs[0]) == want, (text, fs)
    text = "Data penelitian ini berupa : skor angket."                  # TD-01 deletion wins over TD-03
    fs = eyd.check(text)
    assert [(f["aturan"], f["teks"], f["saran"]) for f in fs] == [("TD-01", " :", [""])]
    assert _apply(text, fs[0]) == "Data penelitian ini berupa skor angket."
    assert eyd.check("Tujuan : menguji")[0]["saran"] == []
    rules = [
        _rule("ZZ-21", [{"match": [{"k": "w", "eq": "zzhapus"}, {"k": "s"}], "fix": ["{del}", "{1}"]}]),
        _rule("ZZ-22", [{"match": [{"k": "w", "eq": "zzkosong"}, {"k": "s", "opt": 1}, {"k": "p", "eq": ";"}],
                         "span": [2, 2], "fix": "{del}"}]),
    ]
    _home_rules(eyd, rules)
    text = "data zzhapus  lalu"
    fs = eyd.check(text)                                               # SP-04 on the spaces loses (P12)
    assert [(f["aturan"], f["teks"], f["saran"]) for f in fs] == [("ZZ-21", "zzhapus  ", ["", "zzhapus"])]
    assert _apply(text, fs[0]) == "data lalu"
    assert eyd.check("data zzkosong; lalu") == []                      # an empty span: no deletion


def test_anchor_index_matches_like_a_scan(eyd):
    """Patterns indexed by a later eq predicate still match at the paragraph start and next to it."""
    assert [(f["aturan"], f["teks"]) for f in eyd.check(" ,lalu")] == [("SP-01", " ,")]
    assert [(f["aturan"], f["teks"]) for f in eyd.check(" )lalu")] == [("SP-03", " )")]
    assert [(f["aturan"], f["teks"]) for f in eyd.check("a ,b ,c")] == [("SP-01", " ,"), ("SP-01", " ,")]


def test_anchor_index_gives_the_same_findings_as_without(eyd):
    """M3: the whole corpus gives identical findings with the index anchor on and off."""
    rows = all_rows()
    try:
        eyd.word.Run("SK_EYD_SetAnchor", False)
        off = check_rows(eyd, rows)
    finally:
        eyd.word.Run("SK_EYD_SetAnchor", True)
    on = check_rows(eyd, rows)
    bad = [r.where() for r in rows if on[id(r)] != off[id(r)]]
    assert not bad, "\n".join(bad)


def test_tk02_categories(eyd):
    """I1 (panel): tetapi / sedangkan are A only with >= 3 words on both sides and no juga after;
    melainkan is always B; phrases, correlatives and the "kecuali" sense give nothing."""
    cases = [
        ("Model ini sudah diuji tetapi hasilnya belum diterapkan.", [("TK-02", "A")]),
        ("Kelas A memakai media sedangkan kelas B tidak.", [("TK-02", "A")]),
        ("Model ini sudah diuji tetapi belum diterapkan.", [("TK-02", "B")]),
        ("Model ini sangat sederhana tetapi juga efektif dipakai.", [("TK-02", "B")]),
        ("Hasilnya bukan kenaikan melainkan penurunan.", [("TK-02", "B")]),
        ("Harganya murah tetapi bagus.", []),
        ("Siswa tidak hanya membaca tetapi juga menulis.", []),
        ("Tiada Tuhan melainkan Allah.", []),
        ("Model itu murah akan tetapi kurang tahan lama sekali.", []),
    ]
    for text, want in cases:
        assert [(f["aturan"], f["kategori"]) for f in eyd.check(text)] == want, text


# ---------- Task 15: compounds and bound forms ----------

def kt(eyd, text, rule):
    return [(f["teks"], f["saran"][0] if f["saran"] else None, f["kategori"])
            for f in eyd.check(text) if f["aturan"] == rule]


@pytest.mark.parametrize("text", [
    "Usaha Mikro Kecil dan Menengah",
    "mikro dan makro",
    "mikro atau makro",
    "pasca Reformasi",
])
def test_kt02_exceptions_dan_atau_kapital(eyd, text):
    assert kt(eyd, text, "KT-02") == []


def test_mikro_makro_never_A(eyd):
    rows = {}
    for line in (ROOT / "data" / "eyd" / "terikat.tsv").read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or not line.strip():
            continue
        cells = line.split("	")
        rows[cells[0]] = cells[1]
    assert rows["mikro"] == "B" and rows["makro"] == "B"
    for text in ("analisis mikro ekonomi", "analisis makro ekonomi", "kajian mikro biologi"):
        assert {c for _, _, c in kt(eyd, text, "KT-02")} <= {"B"}, text


def test_kt02_categories(eyd):
    assert kt(eyd, "pendidikan non formal", "KT-02") == [("non formal", "nonformal", "A")]
    assert kt(eyd, "pendidikan non-formal", "KT-02") == [("non-formal", "nonformal", "A")]
    assert kt(eyd, "mahasiswa anti korupsi", "KT-02") == [("anti korupsi", "antikorupsi", "B")]
    # a bound form that is also a free word fires only when the joined form is confirmed (F4)
    assert kt(eyd, "kami antar barang", "KT-02") == []
    assert kt(eyd, "kerja ekstra untuk lulus", "KT-02") == []


def test_kt_row_categories(eyd):
    assert kt(eyd, "ia ingin tahu apa lagi", "KT-11")[0][2] == "B"
    assert kt(eyd, "mungkin barang kali berhasil", "KT-11")[0][2] == "B"
    assert kt(eyd, "mengikuti olah raga", "KT-11")[0][2] == "A"
    assert kt(eyd, "tinggal di ibukota", "KT-08")[0][2] == "A"
    assert kt(eyd, "bertemu orangtua", "KT-08")[0][2] == "B"
    assert kt(eyd, "mereka bertanggungjawab", "KT-10")[0][2] == "A"
    assert kt(eyd, "mereka bekerjasama", "KT-10")[0][2] == "B"


def test_map_fix_carries_capitals(eyd):
    assert kt(eyd, "Kerjasama itu baik.", "KT-08")[0][1] == "Kerja sama"
    assert kt(eyd, "KERJASAMA ITU BAIK.", "KT-08") == []          # all capitals: not lower, not upper1
    assert kt(eyd, "Olah Raga itu baik.", "KT-11")[0][1] == "Olahraga"
    assert kt(eyd, "OLAH RAGA ITU BAIK.", "KT-11")[0][1] == "OLAHRAGA"


def test_kt06_native_needs_known_stem_and_lower_case(eyd):
    assert kt(eyd, "mereka teman2 baik", "KT-06") == [("teman2", "teman-teman", "A")]
    assert kt(eyd, "mereka Teman2 baik", "KT-06") == []
    assert kt(eyd, "mereka zzqx2 baik", "KT-06") == []
    assert kt(eyd, "luas 25 cm2", "KT-06") == []


# ---------- Task 17: numbers ----------

def test_angka_corpus_exists():
    assert (KORPUS / "angka.tsv").exists()


def test_ab07_context_from_data(eyd):
    """P10: the AB-07 context words are data (urutan.tsv); a new row works without a code change."""
    assert _ids(eyd.check("jilid ke 2")) == []
    path = eyd.dir / "urutan.tsv"
    text = path.read_text(encoding="utf-8")
    path.write_text(text.rstrip("\n") + "\njilid\tsebelum\n", encoding="utf-8")
    eyd.reload()
    fs = eyd.check("jilid ke 2")
    assert [(f["aturan"], f["teks"], f["saran"]) for f in fs] == [("AB-07", "ke 2", ["ke-2"])]


def test_ab11_message_only_is_not_a_deletion(eyd):
    """F5: AB-11 never changes text: saran [] (message only), never [""] (the deletion fix)."""
    fs = eyd.check("Skor rata-rata 3.45 poin pada tes itu.")
    assert [(f["aturan"], f["kategori"], f["teks"], f["saran"]) for f in fs] == [("AB-11", "B", "3.45", [])]
    assert fs[0]["pesan"].startswith("Dalam teks berbahasa Indonesia, desimal ditulis dengan koma")


def test_number_categories(eyd):
    """P9: AB-01 is B; P3: AB-06 is B (contested) with both suggestions; AB-04 gives Sebanyak."""
    got = [(f["aturan"], f["kategori"], f["saran"]) for f in eyd.check("Dalam penelitian ini terdapat 3 kelas.")]
    assert got == [("AB-01", "B", ["tiga"])]
    got = [(f["aturan"], f["kategori"], f["saran"]) for f in eyd.check("Harga buku Rp 25.000,- per eksemplar.")]
    assert got == [("AB-06", "B", ["Rp25.000,00", "Rp25.000"])]
    got = [(f["aturan"], f["kategori"], f["saran"]) for f in eyd.check("25 siswa menjawab dengan benar.")]
    assert got == [("AB-04", "B", ["Sebanyak 25"])]
    fs = eyd.check("2020 merupakan tahun pertama penelitian.")       # M1: a year gets its own message
    assert [(f["aturan"], f["saran"]) for f in fs] == [("AB-04", [])]
    assert "Tahun 2020" in fs[0]["pesan"] and "Sebanyak" not in fs[0]["pesan"]
    # M4: "ke + number" after a sebelum word is A only when no word follows ("ke" may be a preposition)
    for text, cat in (("Hasil itu dicapai pada tahap ke 2.", "A"), ("Kegiatan tahap ke 2 dimulai besok.", "B"),
                      ("Ia mencoba untuk ke 2 kalinya.", "A")):
        got = [(f["aturan"], f["kategori"]) for f in eyd.check(text)]
        assert got == [("AB-07", cat)], text


# ---------- Task 19: lexical rules ----------

def _baku_edit(eyd, word, **changes):
    """Edits the temp-home baku.tsv row of `word` (column=value) and reloads."""
    path = eyd.dir / "baku.tsv"
    lines, head, done = [], None, False
    for line in path.read_text(encoding="utf-8").split("\n"):
        cells = line.rstrip("\r").split("\t")
        if head is None and not line.startswith("#") and line.strip():
            head = cells
        elif head and len(cells) == len(head) and cells[head.index("tidak_baku")] == word:
            for k, v in changes.items():
                cells[head.index(k)] = v
            line = "\t".join(cells)
            done = True
        lines.append(line)
    assert done, word
    path.write_text("\n".join(lines), encoding="utf-8")
    eyd.reload()


def test_baku_data_has_verified_rows():
    """The KBBI merge is done (F30): LX-A has real rows to fire on."""
    rows = baku_rows().values()
    verified = [r for r in rows if r["kategori"] == "A" and r["kbbi"] == "ya"]
    assert len(verified) >= 3
    assert any(r["kategori"] == "B" and not r["kbbi"] and r["jenis"] != "ragam" for r in rows)


def test_lx_messages_follow_kbbi_status(eyd):
    """F30: a pair that nobody checked against KBBI never says 'menurut KBBI'."""
    def lx(text):
        return [(f["aturan"], f["kategori"], f["pesan"]) for f in eyd.check(text) if f["aturan"].startswith("LX-")]

    assert baku_rows()["dianalisa"]["kategori"] == "B" and baku_rows()["dianalisa"]["kbbi"] == ""
    assert lx("Data dianalisa lagi.") == [
        ("LX-B", "B", "Bentuk baku yang disarankan: dianalisis. Periksa dulu maknanya dalam kalimat.")]
    assert lx("Ada resiko lain.") == [("LX-A", "A", "Bentuk baku menurut KBBI: risiko.")]
    assert lx("Hasil survey itu.") == [
        ("LX-B", "B", "Bentuk baku menurut KBBI: survei. Periksa dulu maknanya dalam kalimat.")]
    _baku_edit(eyd, "dianalisa", kategori="A", kbbi="ya")
    assert lx("Data dianalisa lagi.") == [("LX-A", "A", "Bentuk baku menurut KBBI: dianalisis.")]
    _baku_edit(eyd, "dianalisa", kategori="A", kbbi="")      # A that nobody checked is LX-B without KBBI
    assert lx("Data dianalisa lagi.") == [
        ("LX-B", "B", "Bentuk baku yang disarankan: dianalisis. Periksa dulu maknanya dalam kalimat.")]
    for f in eyd.check("Ada tapi lain."):                     # ragam: B whatever the row says
        assert (f["aturan"], f["kategori"]) == ("LX-R", "B") and f["pesan"].startswith("Ragam cakapan")


def test_baku_phrase_lookup_is_explicit(eyd):
    """Panel extra: a phrase row matches consecutive words joined by exactly one plain space."""
    def lx(text):
        return [(f["teks"], f["saran"]) for f in eyd.check(text) if f["aturan"].startswith("LX-")]

    assert lx("Al Qur'an itu") == [("Al Qur'an", ["Al-Qur'an"])]
    assert lx("Al Qur'an itu") == [("Al Qur'an", ["Al-Qur'an"])]
    for no in ("Al  Qur'an itu", "Al, Qur'an itu", "Al ￼ Qur'an itu", "Al\tQur'an itu", "Al Qur itu"):
        assert lx(no) == [], no
    assert lx("Hasil foto copy dan foto copy") == [("foto copy", ["fotokopi"])] * 2
    assert lx("foto  copy") == []                              # fuzzy spacing is not a match


def test_lx_counts_ignore_lx_r_visibility(eyd):
    """The data-quote hint counts ragam words even when LX-R is hidden (defaultOff)."""
    text = "Hasil tapi nggak bagus dan udah selesai."
    assert json.loads(eyd.word.Run("SK_EYD_LxCounts", text)) == {"words": 7, "ragam": 3}
    doc = json.loads(RULES.read_text(encoding="utf-8"))
    for r in doc["rules"]:
        if r["id"] == "LX-R":
            r["defaultOff"] = True
    (eyd.dir / "rules.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    eyd.reload()
    assert eyd.check(text) == []
    assert json.loads(eyd.word.Run("SK_EYD_LxCounts", text)) == {"words": 7, "ragam": 3}
    assert json.loads(eyd.word.Run("SK_EYD_LxCounts", "Analisa data resiko", "tabel")) == {"words": 3, "ragam": 0}


def test_lx_suggestion_case_and_urls(eyd):
    fs = eyd.check("Analisa dan ANALISA dan analisa")
    assert [(f["teks"], f["saran"]) for f in fs] == [
        ("Analisa", ["Analisis"]), ("ANALISA", ["ANALISIS"]), ("analisa", ["analisis"])]
    assert all(f["urlKbbi"].lower().endswith("/analisis") for f in fs)
    assert eyd.check("hasil  data")[0]["urlKbbi"] == ""
    assert eyd.check("Penelitian oleh Analisa Putri") == []


def test_us_categories(eyd):
    """F4: A only when the suggestion is a known word; else B. US-08 is contested B."""
    def one(text, rule):
        return [(f["kategori"], f["saran"]) for f in eyd.check(text) if f["aturan"] == rule]

    assert one("uji kolektifitas itu", "US-01") == [("A", ["kolektivitas"])]
    assert one("uji adaptifitas itu", "US-01") == [("B", ["adaptivitas"])]
    assert one("uji kwartet itu", "US-03") == [("A", ["kuartet"])]
    assert one("uji sekwensial itu", "US-03") == [("B", ["sekuensial"])]
    assert one("uji shahih itu", "US-08") == [("B", ["sahih"])]
    assert one("uji dzalim itu", "US-08") == []                 # KnownWord already


def test_hm03_flags_and_kamus_saya(eyd):
    fs = eyd.check("Peserta memakai software dan hardware untuk uji.")
    assert [(f["aturan"], f["kategori"], f["saran"], f["cekMiring"], f["pesan"]) for f in fs] == \
        [("HM-03", "B", [], True, "Kata asing ditulis miring.")] * 2
    eyd.word.Run("SK_EYD_AddKamusSaya", "software")
    assert [f["teks"] for f in eyd.check("Peserta memakai software dan hardware untuk uji.")] == ["hardware"]
    # a word of kamus saya inside a run of foreign words splits the run instead of hiding all of it
    assert [f["teks"] for f in eyd.check("Metode machine learning dipakai.")] == ["machine learning"]
    eyd.word.Run("SK_EYD_AddKamusSaya", "machine")
    assert [f["teks"] for f in eyd.check("Metode machine learning dipakai.")] == ["learning"]


def test_is_english_token_is_one_predicate(eyd):
    """HM-03 takes IsEnglishToken as is: a word in the English list that Indonesian also knows is not foreign."""
    assert eyd.check("Data dan media serta server dan platform diuji.") == []
    assert [f["teks"] for f in eyd.check("Peserta memakai framework itu.")] == ["framework"]


def test_leksikal_corpus_exists():
    assert (KORPUS / "leksikal.tsv").exists()


def test_us08_has_no_campus_override():
    """Task 11 found no campus guideline on Arabic transliteration: no profile lowers US-08."""
    import glob
    for p in glob.glob(str(ROOT / "profiles" / "format" / "*.json")):
        prof = json.loads(open(p, encoding="utf-8").read())
        assert "US-08" not in (prof.get("eyd", {}).get("overrides", {})), p


def test_lxk_candidates_and_no_file(eyd):
    """Task 21 / F57: LX-K fills ctx("kandidat") (kata TAB saran), the engine writes no kandidat.tsv."""
    fs = eyd.check("Mereka berbelanja di fasar pagi hari.")
    assert [(f["aturan"], f["kategori"], f["saran"], f["pesan"]) for f in fs] == \
        [("LX-K", "B", ["pasar"], "Mungkin maksud Anda: pasar.")]
    assert json.loads(eyd.word.Run("SK_EYD_Kandidat", "Sambal fedas dan fasar pagi.")) == \
        ["fedas\tpedas", "fasar\tpasar"]
    assert json.loads(eyd.word.Run("SK_EYD_Kandidat", "Teks fakta dan visi.")) == []
    assert not (eyd.dir / "kandidat.tsv").exists()
    assert not (eyd.dir.parent / "kandidat.tsv").exists()


def test_lxk_never_apply_safe_and_max_three(eyd):
    fs = eyd.check("Mereka berbelanja di fasar pagi hari.")
    assert fs and all(f["kategori"] == "B" for f in fs)
    for f in eyd.check("Teks fasar kharga syabun qamar."):
        assert len(f["saran"]) <= 3
