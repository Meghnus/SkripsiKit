"""Task 36: real-thesis negative corpus, intake and anonymisation (tools/eyd_nyata.py).

Fixtures use invented names only. The Word test runs `intake` as a subprocess (its own private Word via
wordsession.start_word, --no-lock: the test runner holds .superpowers/word.lock); it is marked
foreign_word so it runs before the session Word exists. The fixture .docx is written with python-docx.
"""
import hashlib
import json
import subprocess
import sys
import zipfile
from collections import Counter

import pytest

from conftest import ROOT

sys.path.insert(0, str(ROOT / "tools"))
import eyd_nyata  # noqa: E402
from eyd_nyata import anon_text, name_candidates  # noqa: E402

TOOL = ROOT / "tools" / "eyd_nyata.py"
IZIN = ("Teks diberikan oleh Rina (contoh fiktif, rina@kampus.ac.id), izin oleh pembimbing fiktif, 31 Oktober 2026.\n"
        "Cakupan: pengujian internal SkripsiKit, tidak disebarkan.\n")


def _run(*args, timeout=60):
    return subprocess.run([sys.executable, str(TOOL), *map(str, args)], cwd=ROOT, capture_output=True,
                          text=True, timeout=timeout)


def _sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_anon_patterns():
    text = "NIM 1907015123, surel rina@kampus.ac.id, HP 0812 3456 7890 atau +62 812-3456-7890"
    out, cnt = anon_text(text, {})
    assert out == "NIM 00000000, surel surel@contoh.id, HP 080000000000 atau 080000000000"
    assert cnt == Counter({"nim": 1, "surel": 1, "telepon": 2})
    for keep in ("tahun 2020", "Rp5.000", "Tabel 4.1", "p = 0,05", "n = 120.000.000", "ISBN 978-602-1234-56-7"):
        assert anon_text(keep, {}) == (keep, Counter()), keep


def test_anon_owner_list_whole_words():
    ganti = {"Rina": "Mahasiswa A"}
    assert anon_text("Rina menulis", ganti) == ("Mahasiswa A menulis", Counter({"ganti": 1}))
    for keep in ("Rinaldi menulis", "rina menulis"):
        assert anon_text(keep, ganti) == (keep, Counter()), keep
    # longest first: the full name before its part
    out, cnt = anon_text("Rina Sari dan Rina", {"Rina": "Mahasiswa A", "Rina Sari": "Mahasiswa B"})
    assert out == "Mahasiswa B dan Mahasiswa A" and cnt == Counter({"ganti": 2})


def _src_and_izin(tmp_path):
    src = tmp_path / "src"
    src.mkdir()
    (src / "a.docx").write_bytes(b"not opened")
    izin = tmp_path / "izin.txt"
    izin.write_text(IZIN, encoding="utf-8")
    return src, izin


def test_intake_refuses_out_inside_repo(tmp_path):
    src, izin = _src_and_izin(tmp_path)
    out = ROOT / "tmp-nyata"
    assert not out.exists()
    try:
        r = _run("intake", "--src", src, "--out", out, "--izin", izin, "--no-lock")
        assert r.returncode != 0
        assert "di dalam repo" in r.stderr
        assert not out.exists()
    finally:
        if out.exists():
            import shutil
            shutil.rmtree(out)


def test_intake_requires_izin(tmp_path):
    src, _ = _src_and_izin(tmp_path)
    out = tmp_path / "out"
    r = _run("intake", "--src", src, "--out", out, "--no-lock")
    assert r.returncode != 0
    assert not out.exists()
    empty = tmp_path / "kosong.txt"
    empty.write_text("  \n", encoding="utf-8")
    r = _run("intake", "--src", src, "--out", out, "--izin", empty, "--no-lock")
    assert r.returncode != 0 and "izin" in r.stderr
    assert not out.exists()


def test_name_candidates_takes_known_callable():
    import conftest
    before = conftest.SESSION_WORD_STARTED
    got = name_candidates(["Rina hadir. Rina pergi. Rina pulang. Data diolah."],
                          known=lambda w: w.lower() in {"data"})
    assert got == ["Rina"]
    assert conftest.SESSION_WORD_STARTED == before          # no Word started
    # known is asked only about frequent words, with the word as written
    asked = []
    name_candidates(["Rina hadir. Rina pergi. Rina pulang. Budi datang."], known=lambda w: asked.append(w))
    assert asked == ["Rina"]


def _fixture_docx(path):
    import docx
    d = docx.Document()
    p = d.add_paragraph("Rina menganalisa data.")
    d.add_comment(p.runs, text="Catatan dari Rina", author="Rina", initials="R")
    d.add_paragraph("Kontak: rina@kampus.ac.id, HP 0812 3456 7890, NIM 1907015123.")
    d.core_properties.author = "Rina"
    d.core_properties.title = "Skripsi Rina"
    d.sections[0].footer.paragraphs[0].text = "Rina 2026"
    d.sections[0].header.paragraphs[0].text = "Skripsi Rina"
    d.save(str(path))


@pytest.fixture(scope="module")
def intake_out(tmp_path_factory):
    import conftest
    assert not conftest.SESSION_WORD_STARTED, "foreign_word: must run before the session Word starts"
    base = tmp_path_factory.mktemp("nyata")
    src = base / "sumber"
    src.mkdir()
    thesis = src / "skripsi-rina.docx"
    _fixture_docx(thesis)
    izin = base / "izin.txt"
    izin.write_text(IZIN, encoding="utf-8")
    ganti = base / "ganti.tsv"
    ganti.write_text("# asli\tpengganti\nRina\tMahasiswa A\n", encoding="utf-8")
    out = base / "kerja"
    before = _sha(thesis)
    r = _run("intake", "--src", src, "--out", out, "--izin", izin, "--ganti", ganti, "--no-lock", timeout=400)
    assert r.returncode == 0, r.stdout + r.stderr
    return {"src": src, "thesis": thesis, "sha": before, "out": out, "log": r.stdout + r.stderr}


@pytest.mark.foreign_word
def test_intake_docx_strips_properties_and_comments(no_session_word, intake_out):
    import docx
    out = intake_out["out"]
    assert _sha(intake_out["thesis"]) == intake_out["sha"]              # the source is never modified
    assert sorted(p.name for p in intake_out["src"].iterdir()) == ["skripsi-rina.docx"]
    short = intake_out["sha"][:8]
    copy = out / "anon" / f"{short}.docx"
    assert sorted(p.name for p in (out / "anon").iterdir()) == [copy.name]  # the file name is not kept
    d = docx.Document(str(copy))
    assert (d.core_properties.author or "") == ""
    assert (d.core_properties.title or "") == ""
    assert "Rina" not in (d.core_properties.last_modified_by or "")
    assert len(list(d.comments)) == 0
    with zipfile.ZipFile(copy) as z:                                     # no part keeps a trace
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()}
    leaks = [n for n, t in parts.items() if "Rina" in t or "rina@" in t or "1907015123" in t or "3456 7890" in t]
    assert not leaks, leaks
    assert all(p.text == "" for s in d.sections for p in s.footer.paragraphs)
    texts = [p.text for p in d.paragraphs]
    assert texts[0] == "Mahasiswa A menganalisa data."
    assert texts[1] == "Kontak: surel@contoh.id, HP 080000000000, NIM 00000000."
    assert all(p.text == "" for s in d.sections for p in s.header.paragraphs)
    rec = json.loads((out / "catatan.json").read_text(encoding="utf-8"))
    assert "skripsi-rina" not in json.dumps(rec)
    (b,) = rec["berkas"]
    assert b["sha256_asli"] == intake_out["sha"]
    assert b["sha256_salinan"] == _sha(copy)
    assert b["ganti"] == {"ganti": 1, "surel": 1, "telepon": 1, "nim": 1}
    assert 0 < b["kata"] < 20
    kandidat = (out / "kandidat-nama.txt").read_text(encoding="utf-8")
    assert kandidat.startswith("# " + eyd_nyata.KANDIDAT_WARNING + "\n")
    assert (out / "izin.txt").read_text(encoding="utf-8") == IZIN


@pytest.mark.foreign_word
def test_record_has_no_text(no_session_word, intake_out, tmp_path):
    md = tmp_path / "korpus-nyata.md"
    r = _run("record", "--out", intake_out["out"], "--doc", md)
    assert r.returncode == 0, r.stdout + r.stderr
    text = md.read_text(encoding="utf-8")
    assert "menganalisa data" not in text
    # I1: the izin text is scrubbed with the patterns and the --ganti TSV that intake used
    assert "Rina" not in text and "rina@" not in text
    assert "> Teks diberikan oleh Mahasiswa A (contoh fiktif, surel@contoh.id)" in text
    assert "Teks diberikan oleh Mahasiswa A" in r.stdout                 # printed before it is written
    assert "pengujian internal SkripsiKit, tidak disebarkan" in text
    assert intake_out["sha"][:8] in text
    assert eyd_nyata.NO_TEXT_LINE in text
    assert "kurang dari 30000" in text


def test_record_scrubs_izin_without_word(tmp_path):
    """I1: an izin with an e-mail address, a phone number and a --ganti name reaches the record without them."""
    out = tmp_path / "kerja"
    out.mkdir()
    izin = "Diberikan oleh Rina Sari (rina.sari@kampus.ac.id, 0812-3456-7890).\nCakupan: pengujian internal."
    (out / "catatan.json").write_text(json.dumps({"izin": izin, "dibuat": "2026-10-31", "ganti_tsv": "",
                                                  "berkas": []}), encoding="utf-8")
    ganti = tmp_path / "ganti.tsv"
    ganti.write_text("Rina Sari\tMahasiswa A\n", encoding="utf-8")
    md = tmp_path / "rec.md"
    r = _run("record", "--out", out, "--doc", md, "--ganti", ganti)
    assert r.returncode == 0, r.stdout + r.stderr
    text = md.read_text(encoding="utf-8")
    for leak in ("Rina", "rina.sari@", "3456"):
        assert leak not in text and leak not in r.stdout, leak
    assert "> Diberikan oleh Mahasiswa A (surel@contoh.id, 080000000000)." in text
    # without --ganti (and none stored by intake) the contact data is still scrubbed
    r = _run("record", "--out", out, "--doc", md)
    assert r.returncode == 0, r.stdout + r.stderr
    text = md.read_text(encoding="utf-8")
    assert "rina.sari@" not in text and "3456" not in text


# ---------------------------------------------------------------- Task 38: stratified owner review
import eyd_gate  # noqa: E402
import eyd_review  # noqa: E402

MARK = "Zaskia"            # invented marker in the synthetic "real" context: must stay in <out>


def _finding(sha, mulai, aturan, kategori, teks, saran, kiri, kanan):
    return {"id": f"{sha}:m:{mulai}:{aturan}", "aturan": aturan, "kategori": kategori, "story": "m",
            "mulai": mulai, "panjang": len(teks), "teks": teks, "saran": [saran] if saran is not None else [],
            "pesan": "Pesan contoh.", "kelompok": "", "berkas": sha, "kiri": kiri, "kanan": kanan}


# 7 findings of A rules (US-03 and LX-A with category B among them), 1 LX-R, and 2 of other B rules
FINDINGS_A = [
    _finding("aa11bb22", 10, "LX-A", "A", "analisa", "analisis", f"Menurut {MARK}, hasil ", " data itu jelas."),
    _finding("aa11bb22", 90, "LX-A", "B", "resiko", "risiko", "Kebun itu punya ", " | banjir *tinggi*."),
    _finding("aa11bb22", 200, "US-03", "B", "kwintal", "kuintal", "Panen padi mencapai tiga ", " per petak."),
    _finding("aa11bb22", 300, "KT-08", "A", "kerjasama", "kerja sama", "Program ", " itu\rberjalan."),
    _finding("cc33dd44", 15, "SP-01", "A", " ", "", "Data ini ", ", lalu diolah."),
    _finding("cc33dd44", 70, "KD-01", "A", "dimana", "di mana", "Kota ", " ia tinggal."),
    _finding("cc33dd44", 140, "TKR-01", "A", "", ".", "Kalimat ini tanpa titik", ""),
]
FINDINGS_OTHER = [
    _finding("cc33dd44", 400, "LX-R", "B", "gimana", "bagaimana", "Peneliti bertanya ", " caranya."),
    _finding("cc33dd44", 500, "TK-01", "B", "dan", "dan,", "Ada guru, siswa ", " orang tua."),
    _finding("cc33dd44", 600, "LX-B", "B", "jaman", "zaman", "Pada ", " dulu."),
]


def _review(*args):
    return eyd_review.main([str(a) for a in args])


def _out(tmp_path, findings=None):
    out = tmp_path / "kerja"
    (out / "anon").mkdir(parents=True)
    findings = FINDINGS_A + FINDINGS_OTHER if findings is None else findings
    (out / "gate-findings.json").write_text(json.dumps({"tanggal": "2026-10-31", "words": 5000,
                                                        "findings": findings}, ensure_ascii=False),
                                            encoding="utf-8")
    return out


def _rows(path, part):
    lines, _ = eyd_review.parse_doc(path.read_text(encoding="utf-8"))
    return [l for l in lines if l.part == part]


def _fill(path, answer_for, kw=None):
    """Writes answer_for(no) -> (answer, catatan) into the last two cells of every table row."""
    out = []
    for raw in path.read_text(encoding="utf-8").split("\n"):
        cells = eyd_review.split_row(raw) if raw.startswith("| ") else None
        m = cells and (eyd_review.SRC_RE.match(cells[0]) or eyd_review.ID_RE.match(cells[0]))
        if m:
            ans, note = answer_for(int(m.group(1)))
            raw = "| " + " | ".join(cells[:4] + [ans, note]) + " |"
        if kw is not None and raw.startswith(eyd_review.ANSWER_LINE):
            raw = f"{eyd_review.ANSWER_LINE} {kw}"
        out.append(raw)
    path.write_text("\n".join(out), encoding="utf-8")


def test_review_parts_counts(tmp_path, capsys):
    doc = tmp_path / "tinjauan-pemilik.md"
    assert _review("make", "--seed", eyd_review.SEED, "--doc", doc) == 0
    assert _review("check", "--doc", doc) == 0
    data = eyd_review.load_rules()
    rules = eyd_review.a_rules(data)
    part1, part3 = _rows(doc, 1), _rows(doc, 3)
    for rid in rules:
        mine = [l for l in part1 if l.rule == rid]
        assert len(mine) >= 5, rid
        assert sum(eyd_review.POS in l.aturan for l in mine) >= 3, rid          # the corpus has them for all
        assert sum(eyd_review.NEG_KIND in l.aturan for l in mine) >= 2, rid
    assert len(part3) == 50
    assert not {l.ref for l in part3} & {l.ref for l in part1}
    assert len({l.ref.split(":")[0] for l in part3}) == len(list(eyd_review.KORPUS.glob("*.tsv")))  # all families
    text = doc.read_text(encoding="utf-8")
    assert "kwetiau" in text and eyd_review.ANSWER_LINE in text                   # the kw question block
    # same seed, same selection
    again = tmp_path / "lagi.md"
    _review("make", "--seed", eyd_review.SEED, "--doc", again)
    assert again.read_text(encoding="utf-8") == text
    # one row of an A rule removed: check fails and names the rule
    first = next(l for l in part1 if l.rule == rules[0])
    lines = [ln for ln in text.split("\n") if not ln.startswith(f"| {first.no} · ")]
    doc.write_text("\n".join(lines), encoding="utf-8")
    capsys.readouterr()
    assert _review("check", "--doc", doc) == 1
    assert f"aturan {rules[0]} punya 4 baris" in capsys.readouterr().out
    # part 2: one row per A-rule finding (any finding category) and per LX-R finding, nothing else
    out = _out(tmp_path)
    doc2 = tmp_path / "baru.md"
    assert _review("make", "--doc", doc2, "--nyata", out) == 0
    part2 = _rows(out / "tinjauan-nyata.md", 2)
    a_ids = [f["id"] for f in FINDINGS_A]
    assert len([l for l in part2 if l.ref in a_ids]) == 7
    assert sorted(l.ref for l in part2) == sorted(a_ids + [FINDINGS_OTHER[0]["id"]])
    assert _review("check", "--doc", doc2, "--nyata", out) == 0
    # a missing part-2 row is named
    nyata = out / "tinjauan-nyata.md"
    gone = FINDINGS_A[2]["id"]
    nyata.write_text("\n".join(ln for ln in nyata.read_text(encoding="utf-8").split("\n") if gone not in ln),
                     encoding="utf-8")
    capsys.readouterr()
    assert _review("check", "--doc", doc2, "--nyata", out) == 1
    assert f"temuan {gone} tidak punya baris" in capsys.readouterr().out


def test_review_read_feeds_gate(tmp_path, capsys):
    doc = tmp_path / "tinjauan-pemilik.md"
    out = _out(tmp_path)
    assert _review("make", "--doc", doc, "--nyata", out) == 0
    nyata = out / "tinjauan-nyata.md"
    salah = {FINDINGS_A[1]["id"], FINDINGS_OTHER[0]["id"]}
    by_no = {l.no: l.ref for l in _rows(nyata, 2)}
    # incomplete part 2: no verdicts.json, exit 1, the open row is named
    _fill(nyata, lambda no: ("" if no == 1 else "benar", ""))
    capsys.readouterr()
    assert _review("read", "--doc", doc, "--nyata", out) == 1
    assert not (out / "verdicts.json").exists()
    assert f"bagian 2 baris 1 ({by_no[1]}): belum dijawab" in capsys.readouterr().out
    # complete: every part-2 finding gets a verdict in the format eyd_gate --verdicts reads
    _fill(nyata, lambda no: ("Salah" if by_no[no] in salah else "**benar**", ""))
    _fill(doc, lambda no: ("tidak", "saran keliru") if no == 3 else ("ya", ""), kw="tidak, kecuali taekwondo")
    capsys.readouterr()
    assert _review("read", "--doc", doc, "--nyata", out) == 0
    log = capsys.readouterr().out
    verdicts = eyd_gate.load_verdicts(out / "verdicts.json")
    findings = json.loads((out / "gate-findings.json").read_text(encoding="utf-8"))["findings"]
    assert set(verdicts) == {f["id"] for f in FINDINGS_A} | {FINDINGS_OTHER[0]["id"]}
    assert {k for k, v in verdicts.items() if v == "salah"} == salah
    assert eyd_gate.orphan_verdicts(verdicts, findings) == []
    rows = {r["aturan"]: r for r in eyd_gate.rule_rows(eyd_review.load_rules()["rules"], findings, 5000,
                                                        verdicts, True)}
    for rid in ("LX-A", "US-03", "KT-08", "SP-01", "KD-01", "TKR-01", "LX-R"):
        assert rows[rid]["unjudged"] == 0, rid
    assert rows["LX-A"]["fp"] == 1 and rows["LX-R"]["fp"] == 1 and rows["KT-08"]["fp"] == 0
    assert rows["TK-01"]["unjudged"] == 1                                       # B rules are not reviewed
    assert all(r.get("status") != eyd_gate.OPEN for r in rows.values())
    hasil = json.loads((out / "tinjauan-hasil.json").read_text(encoding="utf-8"))
    assert hasil["jawabanKw"] == "tidak, kecuali taekwondo"
    assert "tidak, kecuali taekwondo" in log
    (fix,) = hasil["tidakSetuju"]
    assert fix["no"] == 3 and fix["catatan"] == "saran keliru" and fix["letakSekarang"] == fix["letak"]


def test_review_keeps_real_text_out_of_repo(tmp_path, capsys):
    doc = tmp_path / "tinjauan-pemilik.md"
    out = _out(tmp_path)
    assert _review("make", "--doc", doc, "--nyata", out) == 0
    captured = capsys.readouterr()
    nyata = (out / "tinjauan-nyata.md").read_text(encoding="utf-8")
    assert MARK in nyata and "Jangan salin ke repo" in nyata
    assert MARK not in doc.read_text(encoding="utf-8") and MARK not in captured.out + captured.err
    assert "\r" not in nyata and "\\| banjir \\*tinggi\\*" in nyata and "**·**" in nyata  # table stays intact
    assert "**⟨di sini⟩**" in nyata
    with pytest.raises(SystemExit):
        _review("make", "--doc", doc, "--nyata", ROOT / "docs")                 # --nyata inside the repo
    # a file with answers is not overwritten without --timpa
    _fill(doc, lambda no: ("ya", ""))
    with pytest.raises(SystemExit, match="--timpa"):
        _review("make", "--doc", doc)
    assert _review("make", "--doc", doc, "--timpa") == 0


def test_review_committed_doc(capsys):
    """The committed parts 1 and 3 pass check; the tool's corpus reader agrees with the test parser."""
    from eyd_util import all_rows
    assert _review("check") == 0, capsys.readouterr().out
    mine = eyd_review.read_korpus()
    theirs = all_rows()
    assert [(r.key, r.kalimat, r.zona, r.harapan, r.neg) for r in mine] == \
        [(f"{r.path.name}:{r.line}", r.kalimat, r.zona, r.harapan, r.neg) for r in theirs]
    text = eyd_review.DOC.read_text(encoding="utf-8")
    assert "Task 38" not in text and "P5c" not in text                          # no project jargon for the owner
    assert f"<!-- versi-data: {eyd_review.data_version()} -->" in text          # stable: no date, data hash


def test_review_invalid_answers_notes_and_stale_rows(tmp_path, capsys):
    """Fix round 1: invalid answers, part-2 notes with [saran]/[ragu], stale rows, --timpa on part 2,
    read without --nyata, a part-1 row that is no longer in the corpus."""
    doc = tmp_path / "tinjauan-pemilik.md"
    out = _out(tmp_path)
    assert _review("make", "--doc", doc, "--nyata", out) == 0
    nyata = out / "tinjauan-nyata.md"
    by_no = {l.no: l.ref for l in _rows(nyata, 2)}
    rule = {f["id"]: f["aturan"] for f in FINDINGS_A + FINDINGS_OTHER}
    lxa = [no for no, i in by_no.items() if rule[i] == "LX-A"]
    (kd01,) = [no for no, i in by_no.items() if rule[i] == "KD-01"]
    notes = {lxa[0]: ("salah", "[saran] seharusnya analisis data"), lxa[1]: ("salah", "\\[ragu\\] istilah bidang?"),
             kd01: ("benar", "cocok")}
    _fill(nyata, lambda no: ("mungkin", "") if no == 1 else notes.get(no, ("benar", "")))
    _fill(doc, lambda no: ("barangkali", "") if no == 2 else ("ya", ""), kw="ya")
    capsys.readouterr()
    assert _review("read", "--doc", doc, "--nyata", out) == 1
    log = capsys.readouterr().out
    assert f"bagian 2 baris 1 ({by_no[1]}): jawaban 'mungkin' bukan benar/salah" in log
    assert "jawaban 'barangkali' bukan ya/tidak" in log
    assert not (out / "verdicts.json").exists()
    hasil = json.loads((out / "tinjauan-hasil.json").read_text(encoding="utf-8"))
    assert hasil["jenisCatatanPerAturan"]["LX-A"] == {"saran": 1, "ragu": 1, "lain": 0}
    assert {n["id"]: n["jenis"] for n in hasil["catatanNyata"]}[by_no[kd01]] == "lain"
    assert hasil["belumLengkap"]
    # a stale part-2 row (finding no longer in gate-findings.json) is named by check and read
    stale = "ffff0000:m:1:LX-A"
    nyata.write_text(nyata.read_text(encoding="utf-8").rstrip("\n") +
                     f"\n| 99 · `{stale}` | …x **y** z… | \"y\" | LX-A | benar |  |\n", encoding="utf-8")
    capsys.readouterr()
    assert _review("check", "--doc", doc, "--nyata", out) == 1
    assert f"baris {stale} tidak cocok" in capsys.readouterr().out
    # the answered part-2 file is kept unless --timpa
    fresh = tmp_path / "salinan.md"
    with pytest.raises(SystemExit, match="--timpa"):
        _review("make", "--doc", fresh, "--nyata", out)
    assert "mungkin" in nyata.read_text(encoding="utf-8")
    assert _review("make", "--doc", tmp_path / "salinan2.md", "--nyata", out, "--timpa") == 0
    assert "mungkin" not in nyata.read_text(encoding="utf-8") and stale not in nyata.read_text(encoding="utf-8")
    # read without --nyata writes the kw answer and the fixes to --hasil; a part-1 row edited away is reported
    _fill(doc, lambda no: ("tidak", "baris diubah") if no == 2 else ("ya", ""), kw="tidak")
    edited = "\n".join(ln.replace(" | ", " | DIUBAH ", 1) if ln.startswith("| 2 · ") else ln
                       for ln in doc.read_text(encoding="utf-8").split("\n"))
    doc.write_text(edited, encoding="utf-8")
    hasil_path = tmp_path / "hasil" / "tinjauan-hasil.json"
    capsys.readouterr()
    assert _review("read", "--doc", doc, "--hasil", hasil_path) == 0
    hasil = json.loads(hasil_path.read_text(encoding="utf-8"))
    assert hasil["jawabanKw"] == "tidak" and "catatanNyata" not in hasil
    (fix,) = hasil["tidakSetuju"]
    assert fix["no"] == 2 and fix["letakSekarang"].startswith("tidak ditemukan lagi")
    with pytest.raises(SystemExit):
        _review("read", "--doc", doc, "--hasil", ROOT / "docs" / "hasil.json")  # never inside the repo
