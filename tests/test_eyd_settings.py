"""Task 7: EYD data loader (modEydData): home files first, embedded fallback, list refs.

Drives the hidden session Word (tests/conftest.py); the `eyd` fixture copies data/eyd/* into
<SK_HomeDir()>\\eyd. Later tasks (10, 11) add their tests here.
"""
import json
import shutil
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "eyd"


def tsv_rows(name):
    lines = [ln for ln in (DATA / name).read_text(encoding="utf-8").split("\n")
             if ln.strip() and not ln.startswith("#")]
    head = lines[0].split("\t")
    return [dict(zip(head, ln.split("\t"))) for ln in lines[1:]]


def list_json(word, ref, categories=False):
    return json.loads(word.Run("SK_EYD_ListJson", ref, categories))


def test_loader_file_then_embedded(word, eyd):
    rules = json.loads((DATA / "rules.json").read_text(encoding="utf-8"))
    baku = {r["tidak_baku"].strip().lower() for r in tsv_rows("baku.tsv")}
    info = eyd.info()
    assert info["source"] == "file"
    assert info["rules"] == len(rules["rules"])
    assert info["baku"] == len(baku)
    assert info["lists"] == len(rules["lists"])
    (eyd.dir / "rules.json").unlink()
    eyd.reload()
    emb = eyd.info()
    assert emb["source"] == "embedded"
    assert emb["rules"] == info["rules"] and emb["lists"] == info["lists"] and emb["baku"] == info["baku"]
    shutil.rmtree(eyd.dir)                      # no home data at all: every TSV comes from modEmbeddedEyd
    eyd.reload()
    assert eyd.info() == emb
    assert list_json(word, "@kata-depan:kata?jenis=tertutup") == \
        {r["kata"].lower(): True for r in tsv_rows("kata-depan.tsv") if r["jenis"] == "tertutup"}


def test_list_refs(word, eyd):
    kd = tsv_rows("kata-depan.tsv")
    gab = tsv_rows("gabungan.tsv")
    assert list_json(word, "@agama") == {k: True for k in
                                         ["islam", "kristen", "katolik", "hindu", "buddha", "konghucu",
                                          "alkitab", "allah"]}
    tertutup = {r["kata"].strip().lower(): True for r in kd if r["jenis"] == "tertutup"}
    assert list_json(word, "@kdTempat") == tertutup                     # inline name -> ref
    assert list_json(word, "kdTempat") == tertutup                      # bare name accepted too
    assert list_json(word, "@kata-depan") == {r["kata"].strip().lower(): True for r in kd}  # first column
    want = {}
    for r in gab:
        if r["aturan"] == "KT-11":
            want.setdefault(r["salah"].strip().lower(), r["benar"].strip())
    assert list_json(word, "@gab11") == want                            # map list keeps the case of b
    ref = "@gabungan:salah>benar?aturan=KT-11|KT-09&categoryCol=kategori"
    cats = {}
    for r in gab:
        if r["aturan"] in ("KT-11", "KT-09"):
            cats.setdefault(r["salah"].strip().lower(), r["kategori"])
    assert set(list_json(word, ref)) == set(cats)
    assert list_json(word, ref, True) == cats
    assert list_json(word, "@tidakada") == {}
    info = eyd.info()
    assert info["source"] == "file"


def test_tsv_reader_crlf_comments_and_trim(word, eyd):
    (eyd.dir / "kata-depan.tsv").write_bytes(
        "# komentar\r\n# sumber: uji\r\nkata\tjenis\r\n  Di \ttertutup\r\n\r\nKE\ttertutup\r\n"
        "kepada\tterbuka\r\nCafé\ttertutup".encode("utf-8"))
    eyd.reload()
    assert list_json(word, "@kdTempat") == {"di": True, "ke": True, "café": True}
    assert list_json(word, "@kata-depan:jenis") == {"tertutup": True, "terbuka": True}


def test_settings_from_rules_json(word, eyd):
    doc = json.loads((DATA / "rules.json").read_text(encoding="utf-8"))
    assert json.loads(word.Run("SK_EYD_SettingsJson")) == doc["settings"]


class _FakeWord:
    def __init__(self, home):
        self.home = str(home)

    def Run(self, name, *args):
        assert name == "SK_HomeDir"
        return self.home


def test_eyd_fixture_never_deletes_outside_test_home(tmp_path_factory):
    """Safety guard of the `eyd` fixture: a home outside the test temp folder (e.g. a failed
    SK_SetHome leaving the real %APPDATA%/SkripsiKit) fails the test before anything is deleted."""
    import os
    import pytest
    from conftest import _safe_test_eyd_dir
    real = Path(os.environ["APPDATA"]) / "SkripsiKit"
    with pytest.raises(pytest.fail.Exception, match="not under the test temp folder"):
        _safe_test_eyd_dir(_FakeWord(real), tmp_path_factory)
    with pytest.raises(pytest.fail.Exception):
        _safe_test_eyd_dir(_FakeWord(Path("C:/")), tmp_path_factory)
    ok = tmp_path_factory.mktemp("skhome")
    assert _safe_test_eyd_dir(_FakeWord(ok), tmp_path_factory) == ok.resolve() / "eyd"


def known(word, w):
    return bool(word.Run("SK_EYD_Known", w))


def test_known_word(word, eyd):
    for w in ("menganalisis", "dikembangkan", "penyusunannya", "bukunya", "buku", "memperbaiki",
              "pengetahuan", "kemampuan", "Penyusunan", "di", "ke", "ia", "ya", "si",
              "memperhatikan", "diperkenalkan", "kesejahteraan", "berlari", "pelajari", "menyanyi",
              "memukul"):
        assert known(word, w), w
    for w in ("menganalisa", "analisa", "xyzkan", "xyz", "qwrtp"):
        assert not known(word, w), w
    info = eyd.info()
    assert info["lexicon"] > 40000
    assert info["off"] == ""


def test_lexicon_load_time(word, eyd):
    t0 = time.perf_counter()
    assert known(word, "buku")
    wall = time.perf_counter() - t0
    info = eyd.info()
    print(f"lexicon load: {info['lexMs']} ms in VBA, {wall:.3f} s wall (incl. COM), {info['lexicon']} stems")
    assert 0 < info["lexicon"]
    assert wall <= 3.0                  # wall incl. COM and rules load; the 1.5 s target is on lexMs
    assert info["lexMs"] <= 1500


def _lex_rules():
    doc = json.loads((DATA / "rules.json").read_text(encoding="utf-8"))
    doc["rules"].append({
        "id": "ZZ-LEX", "category": "B", "group": "ejaan", "eyd": "x/",
        "message": "Kata tidak dikenal.",
        "patterns": [{"match": [{"k": "w", "lex": False, "minLen": 4}]}]})
    doc["rules"].append({
        "id": "ZZ-NAT", "category": "B", "group": "ejaan", "eyd": "x/", "message": "x",
        "native": "NOPE", "lexical": True})
    return doc


def test_missing_dic_switches_lexical_rules_off(word, eyd):
    (eyd.dir / "rules.json").write_text(json.dumps(_lex_rules()), encoding="utf-8")
    eyd.reload()
    assert eyd.info()["off"] == ""
    assert [f["aturan"] for f in eyd.check("tulis xyzkanqq")] == ["ZZ-LEX"]
    assert eyd.check("tulis buku") == []
    (eyd.dir / "id_ID.dic").unlink()
    eyd.reload()
    assert eyd.info()["off"] == "ZZ-LEX,ZZ-NAT"
    assert eyd.check("tulis xyzkanqq") == []
    assert not known(word, "buku")


def test_empty_dic_counts_as_unavailable(word, eyd):
    (eyd.dir / "rules.json").write_text(json.dumps(_lex_rules()), encoding="utf-8")
    (eyd.dir / "id_ID.dic").write_text("", encoding="utf-8")
    eyd.reload()
    assert eyd.info()["off"] == "ZZ-LEX,ZZ-NAT"
    assert eyd.check("tulis xyzkanqq") == []
    (eyd.dir / "id_ID.dic").write_text("0\n", encoding="utf-8")
    eyd.reload()
    assert eyd.info()["off"] == "ZZ-LEX,ZZ-NAT"


def test_confirm_lexicon_demotes_unknown_suggestion(word, eyd):
    doc = json.loads((DATA / "rules.json").read_text(encoding="utf-8"))
    doc["rules"].append({
        "id": "ZZ-CONF", "category": "A", "group": "ejaan", "eyd": "x/", "message": "m",
        "patterns": [{"match": [{"k": "w", "eq": ["aaa"]}], "fix": "buku", "confirmLexicon": True},
                     {"match": [{"k": "w", "eq": ["bbb"]}], "fix": "xyzkanqq", "confirmLexicon": True}]})
    (eyd.dir / "rules.json").write_text(json.dumps(doc), encoding="utf-8")
    eyd.reload()
    assert [f["kategori"] for f in eyd.check("aaa")] == ["A"]
    assert [f["kategori"] for f in eyd.check("bbb")] == ["B"]
