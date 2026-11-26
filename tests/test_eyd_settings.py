"""Task 7: EYD data loader (modEydData): home files first, embedded fallback, list refs.

Drives the hidden session Word (tests/conftest.py); the `eyd` fixture copies data/eyd/* into
<SK_HomeDir()>\\eyd. Later tasks (10, 11) add their tests here.
"""
import json
import pytest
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


def lexical_ids(*extra):
    """Ids of the shipped rules that need id_ID.dic (rules.json "lexical": true), plus extra ids."""
    doc = json.loads((DATA / "rules.json").read_text(encoding="utf-8"))
    return ",".join([r["id"] for r in doc["rules"] if r.get("lexical")] + list(extra))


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
    got = eyd.info()
    assert got.pop("off") == lexical_ids()      # the dictionary is not embedded: lexical rules are off
    assert dict(emb, off="") == dict(got, off="")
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
    assert eyd.info()["off"] == lexical_ids("ZZ-LEX", "ZZ-NAT")
    assert eyd.check("tulis xyzkanqq") == []
    assert not known(word, "buku")


def test_empty_dic_counts_as_unavailable(word, eyd):
    (eyd.dir / "rules.json").write_text(json.dumps(_lex_rules()), encoding="utf-8")
    (eyd.dir / "id_ID.dic").write_text("", encoding="utf-8")
    eyd.reload()
    assert eyd.info()["off"] == lexical_ids("ZZ-LEX", "ZZ-NAT")
    assert eyd.check("tulis xyzkanqq") == []
    (eyd.dir / "id_ID.dic").write_text("0\n", encoding="utf-8")
    eyd.reload()
    assert eyd.info()["off"] == lexical_ids("ZZ-LEX", "ZZ-NAT")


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


# ---------------------------------------------------------------- Task 11: settings, overrides, filters

def _home(word):
    return Path(word.Run("SK_HomeDir"))


def _put_settings(word, obj):
    (_home(word) / "settings.json").write_text(json.dumps(obj), encoding="utf-8")
    word.Run("SK_ReloadSettings")


def _use_profile(word, overrides, **eyd_settings):
    """A temp-home format profile carrying eyd.overrides, made the default profile."""
    prof = _home(word) / "profiles" / "format"
    prof.mkdir(parents=True, exist_ok=True)
    (prof / "uji-eyd.json").write_text(json.dumps(
        {"id": "uji-eyd", "extends": "umum", "name": "Uji", "eyd": {"overrides": overrides}}), encoding="utf-8")
    _put_settings(word, {"formatProfile": "uji-eyd", "eyd": eyd_settings} if eyd_settings
                  else {"formatProfile": "uji-eyd"})
    word.Run("SK_EYD_Reload")


@pytest.fixture
def zz(word, eyd):
    """Synthetic ZZ rules in <home>/eyd/rules.json; settings and the test profile are removed after."""
    doc = json.loads((DATA / "rules.json").read_text(encoding="utf-8"))

    def rule(rid, cat, word_, **extra):
        r = {"id": rid, "category": cat, "group": "ejaan", "eyd": "x/", "message": "uji " + rid,
             "patterns": [{"match": [{"k": "w", "eq": [word_]}], "fix": "benar"}]}
        r.update(extra)
        return r

    doc["rules"] = [rule("ZZ-01", "A", "zzsatu"), rule("ZZ-02", "B", "zzdua"), rule("ZZ-03", "C", "zztiga"),
                    rule("ZZ-04", "B", "tapi", defaultOff=True), rule("LX-ZZ", "B", "zzkata")]
    (eyd.dir / "rules.json").write_text(json.dumps(doc), encoding="utf-8")
    eyd.reload()
    yield eyd
    home = _home(word)
    (home / "settings.json").unlink(missing_ok=True)
    (home / "profiles" / "format" / "uji-eyd.json").unlink(missing_ok=True)
    word.Run("SK_ReloadSettings")


def _ids(findings):
    return [f["aturan"] for f in findings]


def _setting(word, name):
    return json.loads(word.Run("SK_EYD_Setting", name))


def test_default_settings_values(word, zz):
    _put_settings(word, {})               # Task 29: every key bind stores its automatic pick (shortcutChosen)
    assert [_setting(word, n) for n in ("live", "advanced", "skipItalic", "disabledRules", "lexConsent",
                                        "lexOwned", "lexCreated", "lexDataVersion", "tickSeconds",
                                        "pendingUserName", "enabledRules", "shortcut", "shortcutChosen",
                                        "noIdNotice")] == \
        [False, False, False, [], "", [], False, "", 1, "", [], "", "", False]   # live off (owner, 2026-11-26)
    assert _setting(word, "kbbiUrl") == "https://kbbi.kemendikdasmen.go.id/entri/{0}"


def test_partial_eyd_settings_fall_back(word, zz):
    _put_settings(word, {"eyd": {"live": True}})
    assert _setting(word, "live") is True
    assert _setting(word, "kbbiUrl") == "https://kbbi.kemendikdasmen.go.id/entri/{0}"
    assert _setting(word, "lexCreated") is False
    assert _setting(word, "disabledRules") == []
    word.Run("SK_EYD_SetSetting", "advanced", "true")
    assert _setting(word, "advanced") is True
    assert _setting(word, "live") is True                       # the partial block is kept


def test_disabled_rule_hidden(word, zz):
    assert _ids(zz.check("zzsatu")) == ["ZZ-01"]
    _put_settings(word, {"eyd": {"disabledRules": ["ZZ-01"]}})
    assert zz.check("zzsatu") == []
    assert _ids(zz.check("zzdua")) == ["ZZ-02"]


def _log(word):
    p = _home(word) / "log.txt"
    return p.read_text(encoding="utf-8", errors="replace") if p.exists() else ""


def test_override_lowers_never_raises(word, zz):
    _use_profile(word, {"ZZ-01": "B", "ZZ-02": "A", "ZZ-03": "B"}, advanced=True)
    before = _log(word).count("WARN  EYD: campus profile override ZZ-02")
    got = {f["aturan"]: f["kategori"] for f in zz.check("zzsatu zzdua zztiga")}
    assert got == {"ZZ-01": "B", "ZZ-02": "B", "ZZ-03": "C"}
    zz.check("zzdua")                                           # logged once, not per check
    assert _log(word).count("WARN  EYD: campus profile override ZZ-02") == before + 1
    assert zz.check("zzsatu")[0]["kategori"] == "B"


def test_override_off_hides(word, zz):
    _use_profile(word, {"ZZ-02": "off"})
    assert zz.check("zzdua") == []
    assert _ids(zz.check("zzsatu")) == ["ZZ-01"]


def test_profile_lowered_list(word, zz):
    assert json.loads(word.Run("SK_EYD_ProfileLowered")) == {}                  # Umum
    _use_profile(word, {"ZZ-02": "off"})
    assert json.loads(word.Run("SK_EYD_ProfileLowered")) == {"ZZ-02": "B→off"}
    _use_profile(word, {"ZZ-02": "A", "ZZ-03": "B", "ZZ-01": "C", "ZZ-99": "off"})   # raise, unknown id
    assert json.loads(word.Run("SK_EYD_ProfileLowered")) == {"ZZ-01": "A→C"}


def test_default_off_rule_hidden_until_enabled(word, zz):
    assert zz.check("tapi hasilnya") == []
    _put_settings(word, {"eyd": {"enabledRules": ["ZZ-04"]}})
    assert _ids(zz.check("tapi hasilnya")) == ["ZZ-04"]
    _put_settings(word, {"eyd": {"enabledRules": ["ZZ-04"], "disabledRules": ["ZZ-04"]}})
    assert zz.check("tapi hasilnya") == []                                     # disabled wins


def test_c_only_when_advanced(word, zz):
    assert zz.check("zztiga") == []
    _put_settings(word, {"eyd": {"advanced": True}})
    got = zz.check("zztiga")
    assert [(f["aturan"], f["kategori"]) for f in got] == [("ZZ-03", "C")]


def test_kamus_saya_suppresses_word_findings(word, zz):
    assert _ids(zz.check("zzkata zzsatu")) == ["LX-ZZ", "ZZ-01"]
    word.Run("SK_EYD_AddKamusSaya", "ZZKata")
    assert _ids(zz.check("zzkata zzsatu")) == ["ZZ-01"]
    assert _ids(zz.check("ZZKATA")) == []
    kamus = (zz.dir / "kamus-saya.tsv").read_text(encoding="utf-8").splitlines()
    assert kamus.count("zzkata") == 1 and "kata" in kamus
    word.Run("SK_EYD_AddKamusSaya", "zzkata")                                    # no duplicate row
    assert (zz.dir / "kamus-saya.tsv").read_text(encoding="utf-8").splitlines().count("zzkata") == 1
    assert json.loads(word.Run("SK_EYD_KamusJson")) == ["zzkata"]


def test_reset_keeps_lex_keys(word, zz):
    from conftest import run
    _put_settings(word, {"keysProfile": "alt",
                         "eyd": {"lexConsent": "ya", "lexOwned": ["id.lex"], "lexCreated": True, "live": True}})
    word.Run("SK_SetTestAnswer", True)
    run(word, "settings.reset")
    assert word.Run("SK_GetSetting", "keysProfile") == "ctrl"
    assert _setting(word, "lexConsent") == "ya"
    assert _setting(word, "lexOwned") == ["id.lex"]
    assert _setting(word, "lexCreated") is True
    assert _setting(word, "live") is False                                       # everything else is reset


# ---------------------------------------------------------------- Task 13 fix round 2 (M2)

@pytest.fixture
def same_span(word, eyd):
    """Two rules on one span: a C rule first (it wins the dedupe when visible), then a B rule; and a
    word rule (LX-) first, then a B rule, for kamus saya."""
    doc = json.loads((DATA / "rules.json").read_text(encoding="utf-8"))

    def rule(rid, cat, word_):
        return {"id": rid, "category": cat, "group": "ejaan", "eyd": "x/", "message": "uji " + rid,
                "patterns": [{"match": [{"k": "w", "eq": [word_]}], "fix": "benar" + rid[-2:]}]}

    doc["rules"] = [rule("ZZ-31", "C", "zzsama"), rule("ZZ-32", "B", "zzsama"),
                    rule("LX-ZY", "B", "zzkamus"), rule("ZZ-33", "B", "zzkamus")]
    (eyd.dir / "rules.json").write_text(json.dumps(doc), encoding="utf-8")
    eyd.reload()
    yield eyd
    (_home(word) / "settings.json").unlink(missing_ok=True)
    word.Run("SK_ReloadSettings")


def _cats(findings):
    return [(f["aturan"], f["kategori"]) for f in findings]


def test_hidden_finding_never_wins_the_span(word, same_span):
    """M2: the visibility filter runs before the overlap dedupe, so a hidden finding (C without
    Saran lanjutan, disabled, profile off, kamus saya) never hides a visible one on the same span."""
    assert _cats(same_span.check("zzsama")) == [("ZZ-32", "B")]                 # C hidden: B shows
    _put_settings(word, {"eyd": {"advanced": True}})
    assert _cats(same_span.check("zzsama")) == [("ZZ-31", "C")]                 # both visible: order decides
    _put_settings(word, {"eyd": {"advanced": True, "disabledRules": ["ZZ-31"]}})
    assert _cats(same_span.check("zzsama")) == [("ZZ-32", "B")]
    _put_settings(word, {"eyd": {"advanced": True, "disabledRules": ["ZZ-31", "ZZ-32"]}})
    assert same_span.check("zzsama") == []
    assert _cats(same_span.check("zzkamus")) == [("LX-ZY", "B")]
    word.Run("SK_EYD_AddKamusSaya", "zzkamus")
    assert _cats(same_span.check("zzkamus")) == [("ZZ-33", "B")]               # kamus saya: the other rule shows
    assert [f["id"] for f in same_span.check("zzkamus zzsama zzkamus")] == ["f1", "f2"]    # ids stay dense
