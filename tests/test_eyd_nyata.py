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
