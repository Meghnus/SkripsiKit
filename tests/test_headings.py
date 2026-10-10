import json

import pytest

from conftest import cursor_in_para, para_text, run


def setup(word, preset=None):
    presets = {"numbering": preset} if preset else {}
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": presets, "overrides": {}}))


def apply(word, doc, steps):
    for index, action in steps:
        cursor_in_para(doc, index)
        run(word, action)


def ls(doc, i):
    return doc.Paragraphs(i).Range.ListFormat.ListString


def seq_count(doc, i):
    return sum("SEQ SKBab" in f.Code.Text for f in doc.Paragraphs(i).Range.Fields)


@pytest.mark.parametrize("text,expected", [
    ("BAB I PENDAHULUAN", "BAB|6|1"),
    ("BAB IV", "BAB|6|1"),
    ("CHAPTER 2 Method", "BAB|10|1"),
    ("1.1 Latar", "DEC|4|2"),
    ("1.1.1. Sub", "DEC|7|3"),
    ("A. Rumusan", "UPLETTER|3|1"),
    ("a. butir", "LOWLETTER|3|1"),
    ("1) satu", "NUMPAREN|3|1"),
    ("(1) satu", "PNUM|4|1"),
    ("(a) x", "PLET|4|1"),
    ("1. satu", "NUMDOT|3|1"),
    ("Pendahuluan", "NONE|0|0"),
    ("1,5 juta", "NONE|0|0"),
    ("2020 adalah", "NONE|0|0"),
    ("BABAK baru", "NONE|0|0"),
    ("BAB ini membahas", "NONE|0|0"),
])
def test_parse_manual_number(word, text, expected):
    assert word.Run("SK_ParseManualNumber", text) == expected


def test_bab_numbering_line_break_and_seq(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi", "Tinjauan Pustaka"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (3, "heading.1")])
    assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-2).NameLocal
    assert ls(doc, 1) == "BAB I"
    assert ls(doc, 3) == "BAB II"
    assert doc.Paragraphs(1).Range.Text.startswith("\x0b")
    assert seq_count(doc, 1) == 1


def test_subchapters_are_arabic_under_roman_chapter(word, new_doc):
    doc = new_doc(["A", "Latar", "B", "Teori", "Sub"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (2, "heading.2"), (3, "heading.1"),
                      (4, "heading.2"), (5, "heading.3")])
    assert ls(doc, 2) == "1.1"
    assert ls(doc, 4) == "2.1"
    assert ls(doc, 5) == "2.1.1"


@pytest.mark.parametrize("preset,l1,l2,l3", [
    ("huruf", "BAB I", "A.", "1."),
    ("bab-arab", "BAB 1", "1.1", "1.1.1"),
    ("chapter", "CHAPTER I", "1.1", "1.1.1"),
    ("ipb", "I", "1.1", "1.1.1"),
    ("tanpa-nomor", "", "", ""),
])
def test_numbering_presets(word, new_doc, preset, l1, l2, l3):
    doc = new_doc(["Pendahuluan", "Latar", "Sub"])
    setup(word, preset)
    apply(word, doc, [(1, "heading.1"), (2, "heading.2"), (3, "heading.3")])
    assert (ls(doc, 1), ls(doc, 2), ls(doc, 3)) == (l1, l2, l3)


def test_ipb_and_tanpa_nomor_have_no_line_break(word, new_doc):
    for preset in ("ipb", "tanpa-nomor"):
        doc = new_doc(["Pendahuluan"])
        setup(word, preset)
        apply(word, doc, [(1, "heading.1")])
        assert not doc.Paragraphs(1).Range.Text.startswith("\x0b")


def test_heading_strips_manual_number(word, new_doc):
    doc = new_doc(["BAB I PENDAHULUAN", "1.1 Latar Belakang", "A. Rumusan Masalah"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (2, "heading.2"), (3, "heading.2")])
    assert para_text(doc, 1).lstrip("\x0b").startswith("PENDAHULUAN")
    assert ls(doc, 1) == "BAB I"
    assert para_text(doc, 2).startswith("Latar Belakang")
    assert para_text(doc, 3).startswith("Rumusan Masalah")


def test_reapplying_heading_is_idempotent(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (1, "heading.1"), (1, "heading.1")])
    assert doc.Paragraphs(1).Range.Text.count("\x0b") == 1
    assert seq_count(doc, 1) == 1
    assert ls(doc, 1) == "BAB I"


def test_style_normal_cleans_heading(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (1, "style.normal")])
    assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-1).NameLocal
    assert "\x0b" not in doc.Paragraphs(1).Range.Text
    assert seq_count(doc, 1) == 0
    assert ls(doc, 1) == ""


def test_nonchapter_and_subtitle(word, new_doc):
    doc = new_doc(["Kata Pengantar", "Nama Penulis"])
    setup(word)
    apply(word, doc, [(1, "title.nonchapter"), (2, "title.subtitle")])
    assert doc.Paragraphs(1).Style.NameLocal == "SK Judul Non-Bab"
    assert doc.Paragraphs(2).Style.NameLocal == "SK Subjudul"
    assert ls(doc, 1) == ""


def test_multiple_selected_paragraphs(word, new_doc):
    doc = new_doc(["Bab", "Satu", "Dua"])
    setup(word)
    apply(word, doc, [(1, "heading.1")])
    doc.Range(doc.Paragraphs(2).Range.Start, doc.Paragraphs(3).Range.End).Select()
    run(word, "heading.2")
    assert (ls(doc, 2), ls(doc, 3)) == ("1.1", "1.2")


def test_single_undo_reverts_heading(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    apply(word, doc, [(1, "heading.1")])
    doc.Undo(1)
    assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-1).NameLocal
    assert para_text(doc, 1) == "Pendahuluan"
