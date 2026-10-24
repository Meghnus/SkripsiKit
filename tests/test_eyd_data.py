"""Task 6: data pipeline (tools/eyd_data.py), closed lists, pinned third-party lexicons.

Pure Python: no Word. Run with `python -m pytest -q tests/test_eyd_data.py`.
"""
import codecs
import csv
import hashlib
import json
import re
import shutil
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "eyd"
SRC = DATA / "src"
DRAFT = ROOT / "docs" / "research" / "eyd" / "baku-draft.tsv"
sys.path.insert(0, str(ROOT / "tools"))

import eyd_data  # noqa: E402

LICENCE_LINE = ("# Copyright (c) 2026 Meghnus. GPL-3.0 atau lisensi komersial dari pemilik; "
                "lihat data/eyd/LICENSE-DATA.md.")
LICENCE_SENTENCE = LICENCE_LINE[2:]

SCHEMAS = {
    "baku.tsv": ["id", "tidak_baku", "baku", "kategori", "jenis", "rujukan_eyd", "kbbi", "sumber", "catatan"],
    "gabungan.tsv": ["salah", "benar", "aturan", "kategori", "sumber"],
    "kata-depan.tsv": ["kata", "jenis"],
    "terikat.tsv": ["bentuk", "kategori"],
    "pun.tsv": ["kata", "jenis"],
    "singkatan.tsv": ["salah", "benar", "aturan"],
    "singkatan-titik.tsv": ["kata"],
    "satuan.tsv": ["kata"],
    "gelar.tsv": ["gelar"],
    "fungsi.tsv": ["kata"],
    "bangsa-bahasa.tsv": ["kata"],
    "hari-bulan.tsv": ["kata", "jenis", "kategori"],
    "penghubung.tsv": ["frasa", "kategori"],
    "pustaka-judul.tsv": ["varian"],
    "konsonan.tsv": ["dari", "ke"],
    "urutan.tsv": ["kata", "posisi"],
    "angka-konteks.tsv": ["kata", "jenis"],
    "src/turun.tsv": ["kata", "alasan"],
    "src/gabungan-aturan.tsv": ["id", "aturan"],
    "src/gabungan-tangan.tsv": ["salah", "benar", "aturan", "kategori", "sumber"],
    "src/keluarkan.tsv": ["id", "alasan"],
}

# catalogue (docs/research/eyd/aturan-eyd-v.md) lists the closed lists must cover
KD01 = {"atas", "bawah", "dalam", "luar", "antara", "samping", "depan", "belakang", "sini", "sana", "situ",
        "mana", "mana-mana", "tengah", "sekitar", "seberang", "sebelah", "muka", "tepi"}
KD_KECUALI = {"keluar", "kemari", "kepada", "daripada", "kedalaman"}
PR02_KONJUNGSI = {"adapun", "andaipun", "ataupun", "bagaimanapun", "biarpun", "jikapun", "kalaupun",
                  "kendatipun", "maupun", "meskipun", "sekalipun", "sementangpun", "sungguhpun", "walaupun"}
PUSTAKA = {"daftar pustaka", "pustaka", "kepustakaan", "daftar kepustakaan", "referensi", "daftar referensi",
           "rujukan", "daftar rujukan", "sumber rujukan", "bibliografi", "literatur", "daftar literatur",
           "references", "reference list", "bibliography", "works cited"}
KONSONAN = {("f", "p"), ("p", "f"), ("v", "f"), ("z", "j"), ("j", "z"), ("sy", "s"), ("kh", "k"), ("kh", "h"),
            ("q", "k"), ("dz", "z"), ("ts", "s"), ("ph", "f"), ("kw", "ku"), ("ch", "k"), ("ch", "c")}
TK05 = {"oleh karena itu", "oleh sebab itu", "dengan demikian", "sehubungan dengan itu", "meskipun demikian",
        "walaupun demikian", "akan tetapi", "namun", "selain itu", "dengan kata lain", "di samping itu"}

# F37: sha256 of lower-case product names (1- and 2-word spellings) that must never appear in the
# repo. Only the hashes are stored; no name is written in clear text anywhere.
DENY = {
    "835412584a94a1d576209384e59d4fb171ba6d7e41dabf7647f52f9f219f18a9",
    "edd7d850b0838efe467d3e063f685273c0ee729ed85f01a363096e26a68139ee",
    "6a72982ae2af4aeec2c13697f87358ae137d3f25da8ae9295999cf57d3e96424",
    "441b5c4ba4e4ed27dcd3a0f199261f90cd068cc8619e14c987fac3b12ed86395",
    "8ca66d3389b1bdacdf34bbe496f77a1c35bbedfcaedbcb5907a14a641ebfc530",
    "c96ca1a06a929f56ed5533897f4f049e22e9d6872134229ecbae47cf0b13b95a",
}


def _sha(s):
    return hashlib.sha256(s.encode("utf-8")).hexdigest()


# --- helpers -----------------------------------------------------------------------------------

def read_tsv(path):
    """Shipped TSV: '#' comment lines, then a header row, then rows (plain tab split)."""
    lines = Path(path).read_text(encoding="utf-8").splitlines()
    body = [ln for ln in lines if not ln.startswith("#")]
    head = body[0].split("\t")
    return head, [dict(zip(head, ln.split("\t"))) for ln in body[1:] if ln.strip()]


def draft_rows():
    with open(DRAFT, encoding="utf-8", newline="") as f:
        rows = [r for r in csv.reader(f, delimiter="\t") if r and not r[0].startswith("#")]
    return [dict(zip(rows[0], r)) for r in rows[1:]]


def own_tsvs():
    return sorted(DATA.glob("*.tsv")) + sorted(SRC.glob("*.tsv"))


DRAFT_HEAD = ["id", "tidak_baku", "baku", "kategori_usulan", "jenis", "ambigu", "rujukan_eyd", "cek_word_id_ID",
              "cek_hunspell_id", "tautan_kbbi", "kbbi_manual", "status", "catatan"]


def fixture_data(tmp_path, rows, aturan=None, tangan=None):
    """Copy the shipped lists to tmp_path/data, write a fixture draft; return (draft, data_dir).

    aturan: rows for src/gabungan-aturan.tsv (default none, since fixture drafts have no gabungan rows;
    src/keluarkan.tsv is emptied too); "real" keeps both shipped files."""
    data = tmp_path / "data"
    (data / "src").mkdir(parents=True)
    for p in DATA.glob("*.tsv"):
        shutil.copy(p, data / p.name)
    for p in SRC.glob("*.tsv"):
        shutil.copy(p, data / "src" / p.name)
    if aturan != "real":
        (data / "src" / "keluarkan.tsv").write_text(
            "\n".join([LICENCE_LINE, "# sumber: fixture", "id\talasan"]) + "\n", encoding="utf-8")
        aturan = aturan or {}
        (data / "src" / "gabungan-aturan.tsv").write_text(
            "\n".join([LICENCE_LINE, "# sumber: fixture", "id\taturan"] + [f"{k}\t{v}" for k, v in aturan.items()])
            + "\n", encoding="utf-8")
    if tangan is not None:
        with open(data / "src" / "gabungan-tangan.tsv", "a", encoding="utf-8") as f:
            for r in tangan:
                f.write("\t".join(r) + "\n")
    base = {"kategori_usulan": "A", "ambigu": "tidak", "rujukan_eyd": "https://ejaan.kemendikdasmen.go.id/eyd/",
            "cek_word_id_ID": "", "cek_hunspell_id": "", "tautan_kbbi": "", "kbbi_manual": "", "status": "",
            "catatan": "fixture"}
    draft = tmp_path / "draft.tsv"
    lines = ["\t".join(DRAFT_HEAD)]
    for r in rows:
        full = dict(base, **r)
        lines.append("\t".join(full[k] for k in DRAFT_HEAD))
    draft.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return draft, data


# --- promotion and routing ---------------------------------------------------------------------

def test_only_kbbi_confirmed_unambiguous_rows_are_A():
    draft = {r["id"]: r for r in draft_rows()}
    _, rows = read_tsv(DATA / "baku.tsv")
    a_rows = [r for r in rows if r["kategori"] == "A"]
    assert a_rows, "the KBBI-checked draft must promote some rows to A"
    for r in a_rows:
        d = draft[r["sumber"]]
        assert d["kbbi_manual"] == "ya" and d["ambigu"] == "tidak", r["id"]
        assert r["kbbi"] == "ya"
    _, gab = read_tsv(DATA / "gabungan.tsv")
    for r in gab:
        if r["kategori"] == "A" and not r["sumber"].startswith("manual:"):
            d = draft[r["sumber"]]
            assert d["kbbi_manual"] == "ya" and d["ambigu"] == "tidak", r["sumber"]


def test_unknown_kbbi_value_fails(tmp_path):
    draft, data = fixture_data(tmp_path, [{"id": "KB9001", "tidak_baku": "resiko", "baku": "risiko",
                                           "jenis": "serapan", "kbbi_manual": "?"}])
    with pytest.raises(SystemExit) as e:
        eyd_data.build(draft=draft, data_dir=data)
    assert "KB9001" in str(e.value)


def test_kbbi_tidak_rows_dropped(tmp_path):
    draft, data = fixture_data(tmp_path, [{"id": "KB9002", "tidak_baku": "resiko", "baku": "risiko",
                                           "jenis": "serapan", "kbbi_manual": "tidak"},
                                          {"id": "KB9003", "tidak_baku": "analisa", "baku": "analisis",
                                           "jenis": "serapan", "kbbi_manual": " Ya "}])
    eyd_data.build(draft=draft, data_dir=data)
    _, rows = read_tsv(data / "baku.tsv")
    assert [(r["id"], r["kategori"], r["kbbi"]) for r in rows] == [("KB9003", "A", "ya")]


def test_spacing_pairs_routed_to_gabungan():
    _, gab = read_tsv(DATA / "gabungan.tsv")
    by = {r["salah"]: r for r in gab}
    _, aturan = read_tsv(SRC / "gabungan-aturan.tsv")
    aturan = {r["id"]: r["aturan"] for r in aturan}
    assert by["olah raga"]["aturan"] == "KT-11" == aturan["KB0322"] and by["olah raga"]["sumber"] == "KB0322"
    assert by["non formal"]["aturan"] == "KT-02"
    assert by["bertanggungjawab"]["aturan"] == "KT-10" and by["bertanggungjawab"]["sumber"] == "KB0314"
    assert by["bekerjasama"]["aturan"] == "KT-10" and by["bekerjasama"]["sumber"] == "KB0316"
    assert by["dari pada"]["aturan"] == "KT-11" and by["dari pada"]["sumber"] == "KB0339"
    assert "Al Qur'an" not in by
    _, baku = read_tsv(DATA / "baku.tsv")
    assert any(r["tidak_baku"] == "Al Qur'an" and r["sumber"] == "KB0238" for r in baku)


def test_gabungan_aturan_covers_every_gabungan_row():
    _, aturan = read_tsv(SRC / "gabungan-aturan.tsv")
    ids = [r["id"] for r in aturan]
    assert len(ids) == len(set(ids))
    assert {r["aturan"] for r in aturan} <= {"KT-08", "KT-09", "KT-10", "KT-11"}
    want = {r["id"] for r in draft_rows() if r["jenis"] == "gabungan"
            and eyd_data.squash(r["tidak_baku"]) == eyd_data.squash(r["baku"])}
    assert set(ids) == want


def test_gabungan_row_without_rule_fails(tmp_path):
    draft, data = fixture_data(tmp_path, [{"id": "KB9010", "tidak_baku": "olah raga", "baku": "olahraga",
                                           "jenis": "gabungan", "kbbi_manual": "ya"}], aturan={})
    with pytest.raises(SystemExit) as e:
        eyd_data.build(draft=draft, data_dir=data)
    assert "KB9010" in str(e.value)


def test_kata_depan_rows_not_shipped():
    kd = {r["tidak_baku"].lower() for r in draft_rows() if r["jenis"] == "kata-depan"}
    assert {"dimana", "diantara", "dibawah", "dirumah", "dikampus", "kedepan", "darimana", "dimana-mana"} <= kd
    _, baku = read_tsv(DATA / "baku.tsv")
    _, gab = read_tsv(DATA / "gabungan.tsv")
    shipped = {r["tidak_baku"].lower() for r in baku} | {r["salah"].lower() for r in gab}
    assert not (kd & shipped)


def test_kata_depan_rows_covered_by_lists():
    lists = eyd_data.load_kata_depan(DATA)
    seen = {}
    for r in draft_rows():
        if r["jenis"] != "kata-depan":
            continue
        jenis = eyd_data.covered_by_kd(r["tidak_baku"], r["baku"], lists)
        assert jenis in ("tertutup", "terbuka"), r["id"]
        seen[r["tidak_baku"].lower()] = jenis
    assert {k for k, v in seen.items() if v == "terbuka"} == {"dirumah", "disekolah", "dikampus"}
    assert seen["dimana"] == seen["diantara"] == seen["kedepan"] == seen["darimana"] == "tertutup"
    assert seen["dimana-mana"] == "tertutup"
    assert eyd_data.covered_by_kd("dimanapun", "di mana pun", lists) == "tertutup"
    assert eyd_data.covered_by_kd("dikolong", "di kolong", lists) is None
    assert eyd_data.covered_by_kd("diatas", "diatas", lists) is None


def test_uncovered_kata_depan_row_fails(tmp_path):
    draft, data = fixture_data(tmp_path, [{"id": "KB9020", "tidak_baku": "dikolong", "baku": "di kolong",
                                           "jenis": "kata-depan"}])
    with pytest.raises(SystemExit) as e:
        eyd_data.build(draft=draft, data_dir=data)
    assert "KB9020" in str(e.value)


def test_ragam_rows_never_A(tmp_path):
    draft, data = fixture_data(tmp_path, [{"id": "KB9030", "tidak_baku": "gimana", "baku": "bagaimana",
                                           "jenis": "ragam", "kbbi_manual": "ya"}])
    eyd_data.build(draft=draft, data_dir=data)
    _, rows = read_tsv(data / "baku.tsv")
    assert [(r["id"], r["kategori"]) for r in rows] == [("KB9030", "B")]
    _, shipped = read_tsv(DATA / "baku.tsv")
    ragam = [r for r in shipped if r["jenis"] == "ragam"]
    assert ragam and all(r["kategori"] == "B" for r in ragam)
    # ledger ruling: the informal register stays B as LX-R (jenis=ragam)
    informal = {"tapi", "udah", "nggak", "enggak", "aja", "kayak", "bikin", "gede", "karna"}
    assert informal <= {r["tidak_baku"] for r in ragam}


def test_turun_demotes_word(tmp_path):
    draft, data = fixture_data(tmp_path, [{"id": "KB9040", "tidak_baku": "Resiko", "baku": "risiko",
                                           "jenis": "serapan", "kbbi_manual": "ya"}])
    with open(data / "src" / "turun.tsv", "a", encoding="utf-8") as f:
        f.write("resiko\tfixture: positif palsu\n")
    eyd_data.build(draft=draft, data_dir=data)
    _, rows = read_tsv(data / "baku.tsv")
    assert [(r["id"], r["kategori"], r["kbbi"]) for r in rows] == [("KB9040", "B", "ya")]


def test_pada_hal_never_ships():
    """Controller ruling: 'pada hal' -> 'padahal' (KB0326) was wrong 6 of 6 times in real theses."""
    _, out = read_tsv(SRC / "keluarkan.tsv")
    assert "KB0326" in {r["id"] for r in out}
    words = "pada hal ini".split()
    phrases = {" ".join(words[i:j]) for i in range(len(words)) for j in range(i + 1, len(words) + 1)}
    _, baku = read_tsv(DATA / "baku.tsv")
    _, gab = read_tsv(DATA / "gabungan.tsv")
    shipped = {r["tidak_baku"].lower() for r in baku} | {r["salah"].lower() for r in gab}
    assert not (phrases & shipped)
    assert "KB0326" not in {r["sumber"] for r in baku} | {r["sumber"] for r in gab}


def test_keluarkan_drops_row_and_checks_ids(tmp_path):
    rows = [{"id": "KB9050", "tidak_baku": "resiko", "baku": "risiko", "jenis": "serapan", "kbbi_manual": "ya"},
            {"id": "KB9051", "tidak_baku": "analisa", "baku": "analisis", "jenis": "serapan"}]
    draft, data = fixture_data(tmp_path, rows)
    keluar = data / "src" / "keluarkan.tsv"
    keluar.write_text("\n".join([LICENCE_LINE, "# sumber: fixture", "id\talasan",
                                 "KB9050\tfixture: positif palsu"]) + "\n", encoding="utf-8")
    eyd_data.build(draft=draft, data_dir=data)
    _, out = read_tsv(data / "baku.tsv")
    assert [r["id"] for r in out] == ["KB9051"]
    with open(keluar, "a", encoding="utf-8") as f:
        f.write("KB9999\tno such row\n")
    with pytest.raises(SystemExit) as e:
        eyd_data.build(draft=draft, data_dir=data)
    assert "KB9999" in str(e.value)


def test_hand_gabungan_rows_survive_rebuild(tmp_path):
    hand = ["salahgabung", "salah gabung", "KT-08", "B", "manual:KT-08"]
    shutil.copy(DRAFT, tmp_path / "draft-real.tsv")
    _, data = fixture_data(tmp_path, [], aturan="real", tangan=[hand])
    for _ in range(2):
        eyd_data.build(draft=tmp_path / "draft-real.tsv", data_dir=data)
        _, gab = read_tsv(data / "gabungan.tsv")
        assert [r for r in gab if r["salah"] == "salahgabung"] == [dict(zip(SCHEMAS["gabungan.tsv"], hand))]
    _, shipped_hand = read_tsv(SRC / "gabungan-tangan.tsv")
    _, gab = read_tsv(DATA / "gabungan.tsv")
    for r in shipped_hand:
        assert r in gab


def test_generated_files_are_current(tmp_path):
    """baku.tsv and gabungan.tsv are never edited by hand (F65): a fresh build reproduces them."""
    data = tmp_path / "data"
    shutil.copytree(DATA, data, ignore=shutil.ignore_patterns("id_ID.*", "en_US.txt"))
    eyd_data.build(draft=DRAFT, data_dir=data)
    for name in ("baku.tsv", "gabungan.tsv"):
        assert (data / name).read_bytes() == (DATA / name).read_bytes(), name


def test_baku_and_gabungan_disjoint():
    _, baku = read_tsv(DATA / "baku.tsv")
    _, gab = read_tsv(DATA / "gabungan.tsv")
    b = [r["tidak_baku"].lower() for r in baku]
    g = [r["salah"].lower() for r in gab]
    assert len(b) == len(set(b)) and len(g) == len(set(g))
    assert not (set(b) & set(g))


# --- schemas, licence, provenance --------------------------------------------------------------

def test_no_definitions_columns():
    for name, cols in SCHEMAS.items():
        head, _ = read_tsv(DATA / name)
        assert head == cols, name
    shipped = {p.relative_to(DATA).as_posix() for p in own_tsvs()}
    assert shipped == set(SCHEMAS)


def test_lists_cover_catalogue():
    _, kd = read_tsv(DATA / "kata-depan.tsv")
    assert {r["jenis"] for r in kd} <= {"tertutup", "kecuali", "terbuka"}
    assert {r["kata"] for r in kd if r["jenis"] == "tertutup"} >= KD01
    assert {r["kata"] for r in kd if r["jenis"] == "kecuali"} >= KD_KECUALI
    assert len([r for r in kd if r["jenis"] == "terbuka"]) >= 90
    _, pun = read_tsv(DATA / "pun.tsv")
    assert {r["jenis"] for r in pun} <= {"ganti", "konjungsi"}
    assert {r["kata"] for r in pun if r["jenis"] == "konjungsi"} == PR02_KONJUNGSI
    _, pj = read_tsv(DATA / "pustaka-judul.tsv")
    assert {r["varian"] for r in pj} >= PUSTAKA
    _, ks = read_tsv(DATA / "konsonan.tsv")
    assert {(r["dari"], r["ke"]) for r in ks} >= KONSONAN
    _, st = read_tsv(DATA / "singkatan-titik.tsv")
    assert {r["kata"] for r in st} >= {"dkk.", "dll.", "dsb.", "dst.", "hlm.", "no.", "yth."}
    assert all(r["kata"].endswith(".") for r in st)
    _, hb = read_tsv(DATA / "hari-bulan.tsv")
    assert {r["kata"]: r["kategori"] for r in hb}["minggu"] == "B"
    _, ph = read_tsv(DATA / "penghubung.tsv")
    assert {r["frasa"] for r in ph if r["kategori"] == "A"} == TK05
    assert {r["frasa"] for r in ph if r["kategori"] == "B"} == {"jadi", "kemudian", "selanjutnya"}


def test_third_party_files_pinned():
    text = (DATA / "SUMBER.md").read_text(encoding="utf-8")
    for name in ("id_ID.dic", "id_ID.aff", "en_US.txt"):
        m = re.search(r"`" + re.escape(name) + r"`[^\n]*?\b([0-9a-f]{64})\b", text)
        assert m, name
        assert hashlib.sha256((DATA / name).read_bytes()).hexdigest() == m.group(1), name
    for lic in ("LICENSE-hunspell-id.txt", "LICENSE-SCOWL.txt"):
        assert (DATA / lic).stat().st_size > 500, lic
    assert "github.com/LibreOffice/dictionaries" in text and eyd_data.HUNSPELL_COMMIT in text
    assert eyd_data.SCOWL_URL in text


def _ngrams(words):
    for n in (1, 2, 3):
        for i in range(len(words) - n + 1):
            yield " ".join(words[i:i + n])


def _scan_hashes(text):
    words = re.findall(r"[a-z0-9]+", text.lower())
    return {_sha(g) for g in _ngrams(words)}


def test_no_competitor_names():
    # self-check: a name built at run time (rot13, never stored in clear) is found by the scan
    probe = "Lihat juga " + codecs.decode("Rnflxevcfv", "rot13") + " untuk perbandingan."
    assert _scan_hashes(probe) & DENY
    hits = []
    for base in (ROOT / "data", ROOT / "src", ROOT / "tests" / "eyd"):
        if not base.exists():
            continue
        for p in base.rglob("*"):
            if p.is_file() and "_nyata" not in p.parts:
                text = p.read_bytes().decode("utf-8", errors="ignore")
                if _scan_hashes(text) & DENY:
                    hits.append(str(p.relative_to(ROOT)))
    assert not hits


def test_data_licence_headers():
    for p in own_tsvs():
        lines = p.read_text(encoding="utf-8").splitlines()
        assert lines[0] == LICENCE_LINE, p.name
        assert lines[1].startswith("# sumber: ") and len(lines[1]) > len("# sumber: "), p.name
        assert not lines[2].startswith("#"), p.name
    lic = (DATA / "LICENSE-DATA.md").read_text(encoding="utf-8")
    assert "GPL-3.0" in lic and "komersial" in lic and "Copyright (c) 2026 Meghnus" in lic
    contrib = (ROOT / "CONTRIBUTING.md").read_text(encoding="utf-8")
    assert "Signed-off-by" in contrib and "CLA" in contrib
    rules = DATA / "rules.json"
    if not rules.exists():
        pytest.skip("rules.json arrives in Task 7 (F23)")
    assert json.loads(rules.read_text(encoding="utf-8"))["licence"] == LICENCE_SENTENCE


def test_every_row_has_provenance():
    ids = {r["id"] for r in draft_rows()}
    for name in ("baku.tsv", "gabungan.tsv"):
        _, rows = read_tsv(DATA / name)
        assert rows, name
        for r in rows:
            s = r["sumber"]
            assert s, (name, r)
            assert (s.startswith("manual:") and len(s) > len("manual:")) or s in ids, (name, s)


def test_kbbi_column_is_status_only():
    _, baku = read_tsv(DATA / "baku.tsv")
    assert {r["kbbi"] for r in baku} <= {"ya", ""}
    for p in own_tsvs():
        _, rows = read_tsv(p)
        for r in rows:
            for k, v in r.items():
                assert len(v) <= 120, (p.name, k, v)


def test_context_lists_are_data():
    _, ur = read_tsv(DATA / "urutan.tsv")
    have = {(r["kata"], r["posisi"]) for r in ur}
    assert {r["posisi"] for r in ur} <= {"sebelum", "sesudah"}
    assert have >= {("tahap", "sebelum"), ("bab", "sebelum"), ("peringkat", "sebelum"), ("putaran", "sebelum"),
                    ("tempat", "sebelum"), ("tahun", "sebelum"), ("semester", "sebelum"),
                    ("kalinya", "sesudah"), ("kali", "sesudah")}
    _, ak = read_tsv(DATA / "angka-konteks.tsv")
    assert {r["jenis"] for r in ak} <= {"nomor", "statistik"}
    assert {r["kata"] for r in ak if r["jenis"] == "nomor"} >= {"bab", "halaman", "tabel", "gambar", "tahun"}
    assert {r["kata"] for r in ak if r["jenis"] == "statistik"} >= {"n", "p", "r", "t", "f", "df", "sd"}
