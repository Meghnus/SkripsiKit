"""Mode Tugas (owner round 4): document types beside the thesis, their profiles and numbering.
Research: docs/research/mode-tugas.md."""
import json

import pytest

from conftest import ROOT, cm

TUGAS = sorted((ROOT / "profiles" / "format").glob("tugas-*.json"))
POSITIONS = {"bottomCenter", "bottomRight", "topRight", "none"}
KINDS = {"skripsi", "makalah", "proposal-kegiatan", "proposal-penelitian"}


def approx(a, b, tol=0.6):
    return abs(a - b) <= tol


def setup(word, base, presets=None):
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": presets or {}, "overrides": {}}))


def titles(word, doc, steps):
    for i, action in steps:
        doc.Paragraphs(i).Range.Select()
        word.Selection.Collapse(1)
        word.Run("SK_Run", action)
    return [doc.Paragraphs(i).Range.ListFormat.ListString for i, _ in steps]


def test_four_tugas_profiles():
    assert [p.stem for p in TUGAS] == ["tugas-hibah-kampus", "tugas-makalah", "tugas-pkm",
                                      "tugas-proposal-kegiatan"]


@pytest.mark.parametrize("path", TUGAS, ids=lambda p: p.stem)
def test_tugas_profile_shape(path):
    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["id"] == path.stem and data["extends"] == "umum"
    assert data["name"] and data["source"] and data["docType"] in KINDS - {"skripsi"}
    for part in data.get("pageNumbers", {}).values():
        for key in ("position", "chapterFirstPage"):
            if key in part:
                assert part[key] in POSITIONS


def test_doc_types_of_profiles(word):
    assert word.Run("SK_ProfileDocType", "umum") == "skripsi"
    assert word.Run("SK_ProfileDocType", "kampus-upi") == "skripsi"
    assert word.Run("SK_ProfileDocType", "tugas-makalah") == "makalah"
    assert word.Run("SK_ProfileDocType", "tugas-proposal-kegiatan") == "proposal-kegiatan"
    assert word.Run("SK_ProfileDocType", "tugas-pkm") == "proposal-penelitian"
    assert word.Run("SK_ProfileDocType", "tugas-hibah-kampus") == "proposal-penelitian"


def test_makalah_letters_and_text_under_subheadings(word, new_doc):
    doc = new_doc(["Pendahuluan", "Latar Belakang", "Sub", "Isi"])
    setup(word, "tugas-makalah")
    assert titles(word, doc, [(1, "heading.1"), (2, "heading.2"), (3, "heading.3")]) == ["BAB I", "A.", "1."]
    assert doc.Styles(-3).NextParagraphStyle.NameLocal == "SK Isi 2"      # Enter after A. = Isi level 2
    assert doc.Styles(-4).NextParagraphStyle.NameLocal == "SK Isi 3"
    assert word.Run("SK_DocProfileValue", "captions.numbering") == "sequential"
    ps = doc.Sections(1).PageSetup
    for got, want in ((ps.TopMargin, 4), (ps.LeftMargin, 4), (ps.BottomMargin, 3), (ps.RightMargin, 3)):
        assert approx(got, cm(want)), (got, want)


def test_proposal_kegiatan_roman_dot_on_one_line(word, new_doc):
    doc = new_doc(["Pendahuluan", "Latar Belakang", "Rincian Kegiatan"])
    setup(word, "tugas-proposal-kegiatan")
    assert titles(word, doc, [(1, "heading.1"), (2, "heading.2"), (3, "heading.1")]) == ["I.", "A.", "II."]
    p1 = doc.Paragraphs(1)
    assert not p1.Range.Text.startswith("\x0b")                          # "I. PENDAHULUAN" on one line
    assert p1.Alignment == 0 and not doc.Styles(-2).ParagraphFormat.PageBreakBefore
    ps = doc.Sections(1).PageSetup
    for got, want in ((ps.TopMargin, 3), (ps.LeftMargin, 3), (ps.BottomMargin, 2), (ps.RightMargin, 2)):
        assert approx(got, cm(want)), (got, want)
    assert word.Run("SK_DocProfileValue", "pageNumbers.body.position") == "bottomRight"


def test_pkm_bab_arabic_dot_and_spacing_115(word, new_doc):
    doc = new_doc(["Pendahuluan", "Latar Belakang"])
    setup(word, "tugas-pkm")
    assert titles(word, doc, [(1, "heading.1"), (2, "heading.2")]) == ["BAB 1.", "1.1"]
    n = doc.Styles(-1).ParagraphFormat
    assert n.LineSpacingRule == 5 and approx(n.LineSpacing, 12 * 1.15, 0.3)     # wdLineSpaceMultiple
    ps = doc.Sections(1).PageSetup
    for got, want in ((ps.TopMargin, 3), (ps.LeftMargin, 4), (ps.BottomMargin, 3), (ps.RightMargin, 3)):
        assert approx(got, cm(want)), (got, want)


def test_hibah_kampus_is_thesis_like(word, new_doc):
    doc = new_doc(["Pendahuluan", "Latar Belakang"])
    setup(word, "tugas-hibah-kampus")
    assert titles(word, doc, [(1, "heading.1"), (2, "heading.2")]) == ["BAB I", "1.1"]


def test_switching_preset_drops_the_chapter_dot(word, new_doc):
    """Every numbering preset sets chapterSuffix, so desimal on a proposal-kegiatan base is "BAB I"."""
    doc = new_doc(["Pendahuluan"])
    setup(word, "tugas-proposal-kegiatan", {"numbering": "desimal"})
    assert titles(word, doc, [(1, "heading.1")]) == ["BAB I"]


def test_setup_lists_profiles_of_the_document_type(word, new_doc):
    new_doc(["x"])
    setup(word, "tugas-makalah")
    parts = word.Run("SK_FormProbe", "setupkind:proposal-penelitian").split("|")
    assert parts[:2] == ["makalah", "tugas-makalah"]                      # opens on the document's type
    assert parts[2] == "Proposal Penelitian (PKM / hibah kampus)"
    assert set(parts[3:-2]) == {"tugas-pkm", "tugas-hibah-kampus"}
    btn_top, height = float(parts[-2]), float(parts[-1])
    assert btn_top + 24 < height
    parts = word.Run("SK_FormProbe", "setupkind:skripsi").split("|")
    assert "umum" in parts and "kampus-upi" in parts and "tugas-makalah" not in parts[3:-2]
