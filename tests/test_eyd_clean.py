"""Task 37: the per-rule false-positive gate (P5b, P7) on the clean corpus (tests/eyd/bersih) and, when
SK_EYD_NYATA points to a Task 36 work folder with verdicts.json, on the real-thesis corpus.

The gate itself is tools/eyd_gate.py; these tests call it in process with the session Word (the eyd
fixture's data), so no second Word is started. The real-corpus path is also tested on a synthetic
fixture document: the report and the console never hold its text."""
import json
import os
import re
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
import eyd_gate  # noqa: E402

RULES = ROOT / "data" / "eyd" / "rules.json"
DOC = ROOT / "docs" / "research" / "eyd" / "gerbang-positif-palsu.md"
BERSIH = ROOT / "tests" / "eyd" / "bersih"
_CACHE = {}


def _rules():
    return json.loads(RULES.read_text(encoding="utf-8"))["rules"]


@pytest.fixture
def report(eyd, tmp_path):
    """The clean-corpus gate report (tools/eyd_gate.py --report-json), computed once per run."""
    if "bersih" not in _CACHE:
        out = tmp_path / "gate.json"
        assert eyd_gate.main(["--report-json", str(out)], app=eyd.word) == 0
        _CACHE["bersih"] = json.loads(out.read_text(encoding="utf-8"))
    return _CACHE["bersih"]


def _a_rule_failures(rows):
    """A rules over the gate or with unjudged findings, each named (never a None comparison)."""
    bad = [f"{r['aturan']}: {r['fp']} positif palsu / {r['words']} kata = {r['rate']:.3f} per 1.000 kata"
           for r in eyd_gate.failures(rows)]
    bad += [f"{r['aturan']}: {r['unjudged']} temuan tanpa putusan (belum dinilai)" for r in eyd_gate.undecided(rows)]
    return bad


# ---------------------------------------------------------------- pure checks (no Word)

def test_clean_corpus_files_have_licence_notes():
    texts = sorted(p for p in BERSIH.glob("*.txt") if not p.name.startswith("LICENSE-"))
    assert len(texts) >= 10
    bad = []
    for p in texts:
        lic = BERSIH / f"LICENSE-{p.stem}.txt"
        if not lic.is_file():
            bad.append(f"{p.name}: no {lic.name}")
            continue
        note = lic.read_text(encoding="utf-8")
        if not re.search(r"^Lisensi: .*(GPL|CC|PolyForm)", note, re.M) or not re.search(r"^URL sumber: \S", note, re.M):
            bad.append(f"{lic.name}: needs 'Lisensi:' and 'URL sumber:' lines")
        if not p.read_text(encoding="utf-8").startswith("# Copyright"):
            bad.append(f"{p.name}: licence header missing")
    assert not bad, "\n".join(bad)


def test_clean_corpus_parses():
    paras = eyd_gate.read_bersih()
    assert {p.zona for p in paras} >= {"isi", "judul", "poin"}
    assert any(p.en for p in paras) and any(p.ital for p in paras)
    for p in paras:
        assert "*" not in p.text and "\t" not in p.text, p.where()


def test_parse_line_italics_in_utf16_units():
    text, ital = eyd_gate.parse_line("Kata 😀 *software* dan *data base*.")
    assert text == "Kata 😀 software dan data base."
    assert [eyd_gate.u16len(text[:5 + 2]), ital] == [8, [(8, 8), (21, 9)]]
    with pytest.raises(ValueError):
        eyd_gate.parse_line("tanpa *penutup")


def test_rules_text_edits_keep_json(tmp_path):
    text = RULES.read_text(encoding="utf-8")
    a_rule = next(r["id"] for r in _rules() if r["category"] == "A")
    new = eyd_gate.demote(text, a_rule, "gerbang 2026-10-31 bersih")
    new = eyd_gate.default_off(new, "LX-R")
    assert eyd_gate.default_off(new, "LX-R") == new
    new = eyd_gate.add_to_list(new, "kt01Bukan", ["dinas", "kursi"])
    doc = json.loads(new)
    rule = {r["id"]: r for r in doc["rules"]}
    assert rule[a_rule]["category"] == "B" and rule[a_rule]["demoted"] == "gerbang 2026-10-31 bersih"
    assert rule["LX-R"]["defaultOff"] is True
    assert doc["lists"]["kt01Bukan"].count("dinas") == 1 and doc["lists"]["kt01Bukan"].count("kursi") == 1
    turun = tmp_path / "turun.tsv"
    turun.write_text("# kepala\nkata\talasan\nresiko\tlama\n", encoding="utf-8")
    assert eyd_gate.turun_add(turun, ["Resiko", "analisa", "analisa"], "gerbang uji") == ["analisa"]
    assert turun.read_text(encoding="utf-8").endswith("analisa\tgerbang uji\n")


def test_rule_rows_judge_only_with_verdicts():
    rules = [{"id": "ZZ-01", "category": "A"}, {"id": "ZZ-02", "category": "B"}]
    fs = [{"id": "a", "aturan": "ZZ-01", "kategori": "A"}, {"id": "b", "aturan": "ZZ-01", "kategori": "A"},
          {"id": "c", "aturan": "ZZ-02", "kategori": "B"}]
    open_rows = eyd_gate.rule_rows(rules, fs, 1000, None, False)
    assert [(r["findings"], r["fp"], r["per1000"], r["unjudged"]) for r in open_rows] == \
        [(2, None, None, 2), (1, None, None, 1)]
    assert open_rows[0]["status"] == "BELUM DINILAI" and eyd_gate.gate_line(open_rows).startswith("belum dinilai")
    judged = eyd_gate.rule_rows(rules, fs, 1000, {"a": "salah", "b": "benar"}, True)
    # ZZ-02 has a finding but no verdict (outside the owner review): unjudged, no rate shown
    assert [(r["fp"], r["per1000"], r["judged"], r["unjudged"]) for r in judged] == [(1, 1.0, 2, 0), (0, None, 0, 1)]
    assert judged[0]["status"] == "LULUS" and eyd_gate.failures(judged) == []
    assert [r["aturan"] for r in eyd_gate.failures(eyd_gate.rule_rows(rules, fs, 1000, None, True))] == ["ZZ-01"]
    # I1: partial coverage is never a pass; a lower bound over the gate already fails
    part = eyd_gate.rule_rows(rules, fs, 1000, {"a": "benar"}, True)
    assert part[0]["status"] == "BELUM DINILAI" and part[0]["unjudged"] == 1 and part[0]["per1000"] is None
    assert eyd_gate.gate_line(part) == "belum dinilai ZZ-01 (1 temuan tanpa putusan)"
    assert eyd_gate.exit_code({"nyata": {"rows": part}}, True) == 1
    assert eyd_gate.exit_code({"nyata": {"rows": part}}, False) == 0
    low = eyd_gate.rule_rows(rules, fs, 999, {"a": "salah", "b": "salah"}, True)
    assert low[0]["status"] == "GAGAL"
    assert eyd_gate.orphan_verdicts({"a": "benar", "zz": "salah"}, fs) == ["zz"]
    # minor: the unrounded rate decides (1.0003 per 1,000 would round to 1.0); 0 words is an error
    three = [{"id": str(i), "aturan": "ZZ-01", "kategori": "A"} for i in range(3)]
    edge = eyd_gate.rule_rows(rules, three, 2999, None, True)          # 1.000333 per 1,000
    assert edge[0]["per1000"] == 1.0 and edge[0]["status"] == "GAGAL"
    with pytest.raises(SystemExit):
        eyd_gate.rule_rows(rules, fs, 0, None, True)
    assert eyd_gate.capped("x" * 100) == "x" * 39 + "…" and eyd_gate.capped("resiko") == "resiko"


def test_lxr_default_follows_gate():
    """P7: when the record shows an LX-R rate > 1 per 1,000 on the real corpus, LX-R is off by default."""
    doc = DOC.read_text(encoding="utf-8")
    m = re.search(r"^Laju LX-R korpus nyata \(P7\): (belum diukur|([0-9]+(?:,[0-9]+)?) per 1\.000 kata)", doc, re.M)
    assert m, "gerbang-positif-palsu.md: no 'Laju LX-R korpus nyata (P7): ...' line"
    lxr = next(r for r in _rules() if r["id"] == "LX-R")
    if m.group(2) and float(m.group(2).replace(",", ".")) > eyd_gate.GATE:
        assert lxr.get("defaultOff") is True
    else:
        assert "defaultOff" not in lxr


# ---------------------------------------------------------------- clean corpus (Word)

def test_clean_corpus_size(report):
    assert report["bersih"]["words"] >= 20000, report["bersih"]["words"]


def test_each_a_rule_within_gate_clean(report):
    bad = _a_rule_failures(report["bersih"]["rows"])
    assert not bad, "aturan A di atas gerbang (korpus bersih):\n" + "\n".join(bad)


def test_b_rules_target_reported(report):
    """F61: one row per B rule, numbers only; no assertion on the rate (target, not gate)."""
    b_rules = sorted(r["id"] for r in _rules() if r["category"] == "B")
    rows = [r for r in report["bersih"]["rows"] if r["kategori"] == "B"]
    assert sorted(r["aturan"] for r in rows) == b_rules
    for r in rows:
        for key in ("findings", "words", "per1000"):
            assert isinstance(r[key], (int, float)) and not isinstance(r[key], bool), (r["aturan"], key, r[key])


def test_kt01_rate_reported(report):
    """F54: the KT-01 clean rate is in the record; every clean KT-01 hit has its word in kt01Bukan."""
    row = next(r for r in report["bersih"]["rows"] if r["aturan"] == "KT-01")
    m = re.search(r"^Laju KT-01 korpus bersih \(F54\): ([0-9]+) temuan, ([0-9]+,[0-9]+) per 1\.000 kata",
                  DOC.read_text(encoding="utf-8"), re.M)
    assert m, "gerbang-positif-palsu.md: no 'Laju KT-01 korpus bersih (F54): ...' line"
    assert int(m.group(1)) == row["findings"], (m.group(0), row)
    bukan = set(json.loads(RULES.read_text(encoding="utf-8"))["lists"]["kt01Bukan"])
    missing = [f["teks"] for f in report["bersih"]["temuan"]
               if f["aturan"] == "KT-01" and eyd_gate.kt01_word(f["teks"]) not in bukan]
    assert not missing, missing


def test_clean_language_calls(eyd):
    """P2 carry: the thresholds (tuned with the light scan) call no clean Indonesian paragraph English
    and every English abstract paragraph English."""
    settings = json.loads(RULES.read_text(encoding="utf-8"))["settings"]
    got = eyd_gate.lang_bersih(eyd.word, eyd_gate.read_bersih(), settings)
    assert not got["salah"], got["salah"]


# ---------------------------------------------------------------- real corpus (Word)

def test_each_a_rule_within_gate_real(eyd, tmp_path):
    out = os.environ.get("SK_EYD_NYATA")
    if not out or not (Path(out) / "verdicts.json").is_file():
        pytest.skip("menunggu korpus nyata dan putusan pemilik")
    rep = tmp_path / "nyata.json"
    code = eyd_gate.main(["--nyata", out, "--verdicts", str(Path(out) / "verdicts.json"),
                          "--report-json", str(rep)], app=eyd.word)
    rows = json.loads(rep.read_text(encoding="utf-8"))["nyata"]["rows"]
    bad = _a_rule_failures(rows)          # over the gate, or A findings without a verdict (I1)
    assert not bad, "aturan A gagal atau belum dinilai (korpus nyata):\n" + "\n".join(bad)
    assert code == 0


SECRET = "Zelvarianto"          # stands in for real text: it must never reach the report or the console


def _fixture_corpus(word, tmp_path):
    out = tmp_path / "nyata"
    (out / "anon").mkdir(parents=True)
    doc = word.Documents.Add()
    try:
        doc.Content.Text = "\r".join([
            f"Menurut {SECRET}, ada resiko lain dalam hasil  penelitian ini yang perlu dibahas oleh para "
            "peneliti di kampus dan sekolah.",
            f"Pada bagian berikutnya {SECRET} menulis data ,lalu membahas temuan itu bersama para guru "
            "di sekolah tersebut.",
            "This paragraph is written in English and should be classified as English text by the scan.",
        ])
        doc.SaveAs2(FileName=str(out / "anon" / "abcd1234.docx"), FileFormat=16, AddToRecentFiles=False)
    finally:
        doc.Close(0)
    clean = tmp_path / "bersih"
    clean.mkdir()
    (clean / "mini.txt").write_text("# uji\nHasil penelitian ini menunjukkan peningkatan.\n", encoding="utf-8")
    return out, clean


def test_real_corpus_path_on_fixture(eyd, tmp_path, capsys, monkeypatch):
    """--nyata/--verdicts/--apply/--lang-report on a synthetic anonymised copy: gate-findings.json and
    bahasa.tsv go to the work folder; the report JSON and the console never hold a sentence of it;
    a "salah" LX-A finding gives a turun.tsv row and a template corpus row, not the sentence."""
    out, clean = _fixture_corpus(eyd.word, tmp_path)
    rep = tmp_path / "r.json"
    assert eyd_gate.main(["--nyata", str(out), "--bersih", str(clean), "--report-json", str(rep)],
                         app=eyd.word) == 0
    found = json.loads((out / "gate-findings.json").read_text(encoding="utf-8"))["findings"]
    by_rule = {f["aturan"]: f for f in found}
    assert {"LX-A", "SP-04", "SP-01"} <= set(by_rule), sorted(by_rule)
    assert SECRET in by_rule["LX-A"]["kiri"] + by_rule["LX-A"]["kanan"]       # context for the owner review
    report = json.loads(rep.read_text(encoding="utf-8"))
    lxa = next(r for r in report["nyata"]["rows"] if r["aturan"] == "LX-A")
    assert lxa["findings"] == 1 and lxa["fp"] is None and lxa["per1000"] is None   # not judged yet
    assert lxa["status"] == "BELUM DINILAI" and lxa["unjudged"] == 1
    printed = capsys.readouterr().out
    assert SECRET not in rep.read_text(encoding="utf-8") and SECRET not in printed
    assert "GERBANG nyata: belum dinilai" in printed and "GERBANG nyata: lulus" not in printed   # I1

    verdicts = tmp_path / "verdicts.json"
    verdicts.write_text(json.dumps({by_rule["LX-A"]["id"]: "salah", by_rule["SP-04"]["id"]: "benar",
                                    "00000000:m:0:LX-A": "salah"}), encoding="utf-8")       # one orphan
    rules = tmp_path / "rules.json"
    rules.write_text(RULES.read_text(encoding="utf-8"), encoding="utf-8")
    turun = tmp_path / "turun.tsv"
    turun.write_text("kata\talasan\n", encoding="utf-8")
    monkeypatch.setattr(eyd_gate, "RULES", rules)
    monkeypatch.setattr(eyd_gate, "TURUN", turun)
    monkeypatch.setattr(eyd_gate, "rebuild", lambda: None)
    assert eyd_gate.main(["--nyata", str(out), "--verdicts", str(verdicts), "--bersih", str(clean), "--apply",
                          "--lang-report", "--report-json", str(rep)], app=eyd.word) == 1   # LX-A failed
    printed = capsys.readouterr().out
    report = json.loads(rep.read_text(encoding="utf-8"))
    rows = {r["aturan"]: r for r in report["nyata"]["rows"]}
    assert report["nyata"]["putusanYatim"] == 1 and "PERINGATAN: 1 putusan tidak cocok" in printed
    assert rows["SP-01"]["status"] == "BELUM DINILAI" and rows["LX-A"]["status"] == "GAGAL"
    assert (rows["LX-A"]["fp"], rows["LX-A"]["judged"]) == (1, 1) and rows["SP-04"]["fp"] == 0
    words = report["nyata"]["words"]
    assert rows["LX-A"]["per1000"] == round(1000.0 / words, 3)
    # LX-A is over the gate on this tiny corpus: --apply demotes it in the (temp) rules.json
    lx = {r["id"]: r for r in json.loads(rules.read_text(encoding="utf-8"))["rules"]}["LX-A"]
    assert lx["category"] == "B" and lx["demoted"].endswith(" nyata")
    assert "resiko\tgerbang " in turun.read_text(encoding="utf-8")
    assert '<KALIMAT SENDIRI yang memuat "resiko">' in printed and "neg:LX-A gerbang" in printed
    assert SECRET not in printed and SECRET not in rep.read_text(encoding="utf-8")
    bahasa = (out / "bahasa.tsv").read_text(encoding="utf-8")
    assert bahasa.startswith("# berisi teks nyata") and "\ten\t" in bahasa
    assert report["nyata"]["bahasa"]["en"] == 1


class _CheckDocFails:
    """The session Word, except SK_EYD_CheckDoc returns `result` (I2: a failed or partial check)."""

    def __init__(self, app, result):
        self._app, self._result = app, result

    def Run(self, name, *args):
        if name == "SK_EYD_CheckDoc":
            return self._result
        return self._app.Run(name, *args)

    def __getattr__(self, name):
        return getattr(self._app, name)


@pytest.mark.parametrize("result", ["null", json.dumps({"ms": 1, "complete": False, "findings": []})],
                         ids=["null", "incomplete"])
def test_real_corpus_stops_on_failed_check(eyd, tmp_path, result):
    """I2: a document whose check failed or is incomplete stops the gate with its sha8; its words are
    never counted (they would dilute every rate)."""
    out, clean = _fixture_corpus(eyd.word, tmp_path)
    rep = tmp_path / "r.json"
    with pytest.raises(SystemExit, match="abcd1234"):
        eyd_gate.main(["--nyata", str(out), "--bersih", str(clean), "--report-json", str(rep)],
                      app=_CheckDocFails(eyd.word, result))
    assert not rep.exists() and not (out / "gate-findings.json").exists()