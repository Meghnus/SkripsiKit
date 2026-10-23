"""Kerangka Dokumen (mode Tugas, owner round 4): outlines inserted with SkripsiKit styles.
Outlines: profiles/outlines/*.json; research: docs/research/mode-tugas.md."""
import json

import pytest

from conftest import ROOT, run

OUTLINES = sorted((ROOT / "profiles" / "outlines").glob("*.json"))
KINDS = {"coverTitle", "cover", "title", "h1", "h2", "h3", "body", "biblio", "toc"}


def heading_strings(doc, level):
    name = doc.Styles(-1 - level).NameLocal
    return [(p.Range.ListFormat.ListString, p.Range.Text.replace("\x0b", "").strip("\r"))
            for p in doc.Paragraphs if p.Style.NameLocal == name]


def style_texts(doc, style):
    return [p.Range.Text.strip("\r\x0c") for p in doc.Paragraphs if p.Style.NameLocal == style]


@pytest.mark.parametrize("path", OUTLINES, ids=lambda p: p.stem)
def test_outline_shape(path):
    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["id"] == path.stem and data["name"] and data["nameEn"]
    assert data["docType"] in {"skripsi", "makalah", "proposal-kegiatan", "proposal-penelitian"}
    if "profile" in data:
        assert (ROOT / "profiles" / "format" / f"{data['profile']}.json").exists()
    kinds = [it[0] for it in data["items"]]
    assert set(kinds) <= KINDS and kinds.count("toc") == 1 and "h1" in kinds


def test_outline_list_is_ordered(word):
    assert word.Run("SK_OutlineList").split("|") == ["skripsi", "proposal-skripsi", "makalah",
                                                     "proposal-kegiatan", "pkm", "hibah-kampus"]


def test_makalah_outline_in_a_new_document(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertOutline", "makalah", True)
    assert word.Run("SK_DocProfileValue", "id") == "tugas-makalah"        # the format follows the outline
    assert heading_strings(doc, 1) == [("BAB I", "PENDAHULUAN"), ("BAB II", "PEMBAHASAN"), ("BAB III", "PENUTUP")]
    assert [s for s, _ in heading_strings(doc, 2)][:3] == ["A.", "B.", "C."]
    assert style_texts(doc, "SK Judul Non-Bab") == ["KATA PENGANTAR", "DAFTAR ISI", "DAFTAR PUSTAKA"]
    assert style_texts(doc, "SK Judul Cover") == ["MAKALAH"]
    assert doc.Variables("SK_Cover").Value == "1"
    assert doc.TablesOfContents.Count == 1
    toc = doc.TablesOfContents(1).Range.Text
    assert "PENDAHULUAN" in toc and "Latar Belakang" in toc and "MAKALAH" not in toc
    latar = [p for p in doc.Paragraphs if p.Range.Text.startswith("Latar Belakang")][0]
    assert latar.Next().Style.NameLocal == "SK Isi 2"                    # body under A. (makalah)
    assert style_texts(doc, "SK Daftar Pustaka") == ["[Tulis daftar pustaka di sini, urut abjad.]"]


def test_proposal_kegiatan_outline_roman_titles_and_new_page(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertOutline", "proposal-kegiatan", True)
    assert [s for s, _ in heading_strings(doc, 1)] == ["I.", "II.", "III."]
    first = [p for p in doc.Paragraphs if p.Style.NameLocal == doc.Styles(-2).NameLocal][0]
    assert first.Format.PageBreakBefore                                   # not on the Daftar Isi page
    second = [p for p in doc.Paragraphs if p.Style.NameLocal == doc.Styles(-2).NameLocal][1]
    assert not second.Format.PageBreakBefore


def test_pkm_outline_has_no_cover(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertOutline", "pkm", True)
    assert [s for s, _ in heading_strings(doc, 1)] == ["BAB 1.", "BAB 2.", "BAB 3.", "BAB 4."]
    assert style_texts(doc, "SK Judul Cover") == [] and style_texts(doc, "SK Subjudul") == []
    assert heading_strings(doc, 2)[-1] == ("4.2", "Jadwal Kegiatan")


def test_without_cover(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertOutline", "proposal-skripsi", False)
    assert style_texts(doc, "SK Judul Cover") == [] and style_texts(doc, "SK Subjudul") == []
    assert doc.Paragraphs(1).Range.Text.startswith("LEMBAR PERSETUJUAN PEMBIMBING")
    assert heading_strings(doc, 2)[-1] == ("3.5", "Jadwal Penelitian")


def test_outline_in_a_document_with_text_asks_first(word, new_doc):
    doc = new_doc(["Teks yang sudah ada."])
    word.Run("SK_SetTestAnswer", False)
    try:
        assert not word.Run("SK_InsertOutline", "makalah", True)
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert doc.Content.Text == "Teks yang sudah ada.\r" and doc.Variables.Count == 0


def test_outline_keeps_existing_text_below(word, new_doc):
    doc = new_doc(["", "Teks lama di bawah."])
    doc.Paragraphs(1).Range.Select()
    word.Selection.Collapse(1)
    assert word.Run("SK_InsertOutline", "makalah", False)
    assert doc.Paragraphs(doc.Paragraphs.Count).Range.Text.startswith("Teks lama di bawah.")


def test_styled_skripsi_document_asks_before_switching_format(word, new_doc):
    doc = new_doc()
    word.Run("SK_ApplySetup", json.dumps({"base": "kampus-upi", "presets": {}, "overrides": {}}))
    word.Run("SK_SetTestAnswer", False)                                   # keep the UPI format
    try:
        assert word.Run("SK_InsertOutline", "makalah", True)
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert word.Run("SK_DocProfileValue", "id") == "kampus-upi"
    assert [s for s, _ in heading_strings(doc, 2)][:2] == ["1.1", "1.2"]  # UPI decimal numbers


def test_default_outline_follows_the_document_type(word, new_doc):
    new_doc()
    assert word.Run("SK_DefaultOutline") == "skripsi"
    word.Run("SK_ApplySetup", json.dumps({"base": "tugas-pkm", "presets": {}, "overrides": {}}))
    assert word.Run("SK_DefaultOutline") == "pkm"


def test_ribbon_action_in_quiet_mode(word, new_doc):
    new_doc()
    assert "Kerangka Dokumen" in run(word, "outline.insert")


def test_single_undo_removes_the_outline(word, new_doc):
    doc = new_doc()
    word.Run("SK_ApplySetup", json.dumps({"base": "tugas-makalah", "presets": {}, "overrides": {}}))
    assert word.Run("SK_InsertOutline", "makalah", True)
    doc.Undo(1)
    assert doc.Content.Text.strip("\r") == ""
