import json
import re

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
    return sum("seq skbab" in f.Code.Text.lower() for f in doc.Paragraphs(i).Range.Fields)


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
    ("II. TINJAUAN PUSTAKA", "ROMAN|4|1"),
    ("IV. HASIL", "ROMAN|4|1"),
    ("VIVID kata", "NONE|0|0"),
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
    ("angka", "BAB I", "1.", "a."),                     # Mode Tugas without A. (backlog B1)
    ("bab-arab", "BAB 1", "1.1", "1.1.1"),
    ("chapter", "CHAPTER I", "1.1", "1.1.1"),
    ("ipb", "I", "1.1", "1.1.1"),
    ("tanpa-nomor", "", "", ""),
    ("romawi-huruf", "I.", "A.", "1."),                 # proposal kegiatan (owner round 4)
    ("pkm", "BAB 1.", "1.1", "1.1.1"),                  # PKM 2026: "BAB 1. PENDAHULUAN"
])
def test_numbering_presets(word, new_doc, preset, l1, l2, l3):
    doc = new_doc(["Pendahuluan", "Latar", "Sub"])
    setup(word, preset)
    apply(word, doc, [(1, "heading.1"), (2, "heading.2"), (3, "heading.3")])
    assert (ls(doc, 1), ls(doc, 2), ls(doc, 3)) == (l1, l2, l3)


def test_ipb_and_tanpa_nomor_have_no_line_break(word, new_doc):
    for preset in ("ipb", "tanpa-nomor", "romawi-huruf", "pkm"):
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


def sk_bab_count(doc):
    return sum(1 for lt in doc.ListTemplates if lt.Name == "SK_Bab")


def test_blank_paragraphs_are_skipped(word, new_doc):
    doc = new_doc(["Pendahuluan", "", "Tinjauan"])
    setup(word)
    doc.Range(doc.Paragraphs(1).Range.Start, doc.Paragraphs(3).Range.End).Select()
    run(word, "heading.1")
    assert ls(doc, 1) == "BAB I"
    assert ls(doc, 2) == ""
    assert ls(doc, 3) == "BAB II"
    assert doc.Paragraphs(2).Style.NameLocal == doc.Styles(-1).NameLocal
    assert seq_count(doc, 2) == 0


def test_heading_on_single_empty_line_then_type_title(word, new_doc):
    doc = new_doc(["", "Isi."])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    assert ls(doc, 1) == "BAB I" and seq_count(doc, 1) == 1
    word.Selection.TypeText("Pendahuluan")
    assert ls(doc, 1) == "BAB I" and seq_count(doc, 1) == 1
    p1 = doc.Paragraphs(1).Range
    assert p1.Fields(1).Code.Start <= p1.Start + 1                     # field first (task 8b)
    assert para_text(doc, 1).strip("\x0b").upper() == "PENDAHULUAN"   # typed after it


@pytest.mark.parametrize("action,style", [("heading.2", -3), ("title.nonchapter", "SK Judul Non-Bab")])
def test_other_titles_on_single_empty_line(word, new_doc, action, style):
    doc = new_doc(["BAB I", "", "Isi."])
    setup(word)
    cursor_in_para(doc, 2)
    run(word, action)
    want = doc.Styles(style).NameLocal
    assert doc.Paragraphs(2).Style.NameLocal == want


def test_page_break_line_is_never_a_title(word, new_doc):
    doc = new_doc(["satu", "dua"])
    setup(word)
    doc.Paragraphs(1).Range.InsertParagraphAfter()
    doc.Paragraphs(2).Range.InsertBefore(chr(12))
    cursor_in_para(doc, 2)
    run(word, "heading.1")
    assert seq_count(doc, 2) == 0 and ls(doc, 2) == ""


def test_setup_twice_keeps_single_list_template(word, new_doc, tmp_path):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    setup(word)
    assert sk_bab_count(doc) == 1
    assert doc.Styles(-2).ListTemplate.Name == "SK_Bab"
    path = str(tmp_path / "reopen.docx")
    doc.SaveAs2(path, 16)
    doc.Close(0)
    doc = word.Documents.Open(path)
    try:
        setup(word)
        assert sk_bab_count(doc) == 1
        assert doc.Styles(-2).ListTemplate.Name == "SK_Bab"
    finally:
        doc.Close(0)


def test_heading1_then_heading2_leaves_no_seq(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (1, "heading.2")])
    assert seq_count(doc, 1) == 0
    assert "" not in doc.Paragraphs(1).Range.Text


def test_nonchapter_after_heading1_removes_seq(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (1, "title.nonchapter")])
    assert seq_count(doc, 1) == 0
    assert "" not in doc.Paragraphs(1).Range.Text


def test_title_text_survives(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    apply(word, doc, [(1, "heading.1")])
    assert para_text(doc, 1).split("")[0].lower().endswith("pendahuluan")


def test_multi_paragraph_heading_single_undo(word, new_doc):
    doc = new_doc(["Satu", "Dua"])
    setup(word)
    doc.Range(doc.Paragraphs(1).Range.Start, doc.Paragraphs(2).Range.End).Select()
    run(word, "heading.1")
    assert ls(doc, 2) == "BAB II"
    doc.Undo(1)
    assert ls(doc, 1) == "" and ls(doc, 2) == ""
    assert seq_count(doc, 1) == 0 and seq_count(doc, 2) == 0


def test_roman_dotted_prefix_is_stripped(word, new_doc):
    doc = new_doc(["II. TINJAUAN PUSTAKA", "IV. HASIL"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (2, "heading.1")])
    assert "II." not in doc.Paragraphs(1).Range.Text
    assert "IV." not in doc.Paragraphs(2).Range.Text
    assert para_text(doc, 1).lstrip("").startswith("TINJAUAN")
    assert (ls(doc, 1), ls(doc, 2)) == ("BAB I", "BAB II")


@pytest.mark.parametrize("text", ["PENDAHULUAN", "BAB I"])
def test_heading_shows_field_results_not_codes(word, new_doc, text):
    doc = new_doc([text, "isi"])
    setup(word)
    apply(word, doc, [(1, "heading.1")])
    assert not doc.ActiveWindow.View.ShowFieldCodes
    codes = [f.Code.Text for f in doc.Paragraphs(1).Range.Fields if f.ShowCodes]
    assert codes == []


def test_repaired_chapter_field_shows_result_not_code(word, new_doc):
    doc = new_doc(["PENDAHULUAN", "isi"])
    setup(word)
    doc.Paragraphs(1).Style = -2                    # Heading 1 from Word's gallery: no SEQ yet
    cursor_in_para(doc, 2)
    run(word, "numbering.update")
    fields = list(doc.Paragraphs(1).Range.Fields)
    assert [f.Code.Text.strip() for f in fields] == ["SEQ SKBab \h"]
    assert not any(f.ShowCodes for f in fields)


def test_heading_result_view_after_codes_were_shown(word, new_doc):
    """B1: a Word that has shown field codes (owner's Alt+F9, ShowFieldValues=0) gives every new field
    ShowCodes=True; setting False on such a field is a no-op, so the old fix did nothing there.
    Toggling the window view reproduces that process state in a hidden Word."""
    other = new_doc()
    other.ActiveWindow.View.ShowFieldCodes = True
    other.ActiveWindow.View.ShowFieldCodes = False
    doc = new_doc(["PENDAHULUAN", "isi", "Tinjauan"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (3, "heading.1")])
    assert not doc.ActiveWindow.View.ShowFieldCodes
    assert [f.Code.Text for f in doc.Fields if f.ShowCodes] == []
    assert doc.Fields.Count == 2


BODY = "Ini adalah isi bab satu yang sudah mulai diketik."


def caret_at_end(word, doc, index):
    cursor_in_para(doc, index)
    word.Selection.EndKey(5)


def body_doc(word, new_doc, body=BODY):
    doc = new_doc(["Pendahuluan", body])
    setup(word)
    apply(word, doc, [(1, "heading.1")])
    doc.Paragraphs(2).Style = doc.Styles("SK Isi 1")
    return doc


@pytest.mark.parametrize("action,style_id,expect", [
    ("heading.1", -2, "BAB II"),
    ("heading.2", -3, None),
    ("title.nonchapter", None, None),
])
def test_shortcut_at_end_of_body_text_starts_new_title(word, new_doc, action, style_id, expect):
    doc = body_doc(word, new_doc)
    before = doc.Paragraphs.Count
    caret_at_end(word, doc, 2)
    run(word, action)
    assert doc.Paragraphs.Count == before + 1
    assert doc.Paragraphs(2).Style.NameLocal == "SK Isi 1"
    assert para_text(doc, 2) == BODY
    new = doc.Paragraphs(3)
    if style_id is not None:
        assert new.Style.NameLocal == doc.Styles(style_id).NameLocal
    else:
        assert new.Style.NameLocal == "SK Judul Non-Bab"
    if expect:
        assert new.Range.ListFormat.ListString == expect
    if action == "heading.2":
        assert new.Range.ListFormat.ListString == "1.1"
    word.Selection.TypeText("Tinjauan Pustaka")
    assert "tinjauan pustaka" in doc.Paragraphs(3).Range.Text.lower()
    assert para_text(doc, 2) == BODY


def test_short_titleish_body_line_converted_in_place(word, new_doc):
    doc = body_doc(word, new_doc, "Tinjauan Pustaka")
    before = doc.Paragraphs.Count
    caret_at_end(word, doc, 2)
    run(word, "heading.1")
    assert doc.Paragraphs.Count == before
    assert doc.Paragraphs(2).Range.ListFormat.ListString == "BAB II"


def test_caret_mid_body_sentence_converted_in_place(word, new_doc):
    doc = body_doc(word, new_doc)
    before = doc.Paragraphs.Count
    cursor_in_para(doc, 2)
    word.Selection.MoveRight(1, 10)
    run(word, "heading.1")
    assert doc.Paragraphs.Count == before
    assert doc.Paragraphs(2).Range.ListFormat.ListString == "BAB II"


# Task 8b: the chapter title is typed after Ctrl+1 and Enter continues in body text. The hidden
# chapter field used to sit after the caret, so Enter split the title and made a centred "BAB II".
@pytest.mark.parametrize("start", ["blank", "after_body", "typed_title"])
def test_enter_after_chapter_title_gives_body_text(word, new_doc, start):
    if start == "typed_title":
        doc = new_doc(["Pendahuluan"])
    else:
        doc = new_doc(["Ini adalah isi pembuka yang sudah mulai diketik.", ""])
    setup(word)
    if start == "blank":
        cursor_in_para(doc, 2)
        run(word, "heading.1")
        word.Selection.TypeText("Pendahuluan")
    elif start == "after_body":
        cursor_in_para(doc, 1)
        word.Selection.EndKey(5)
        run(word, "heading.1")
        word.Selection.TypeText("Pendahuluan")
    else:
        cursor_in_para(doc, 1)
        run(word, "heading.1")
        word.Selection.EndKey(6)                            # end of the title, before the paragraph mark
    title = [i for i in range(1, doc.Paragraphs.Count + 1)
             if doc.Paragraphs(i).Style.NameLocal == doc.Styles(-2).NameLocal]
    assert len(title) == 1
    i = title[0]
    word.Selection.TypeParagraph()
    word.Selection.TypeText("Bagian ini menjelaskan latar belakang.")
    assert para_text(doc, i).strip("\x0b") == "Pendahuluan" and ls(doc, i) == "BAB I"
    assert seq_count(doc, i) == 1
    body = doc.Paragraphs(i + 1)
    assert para_text(doc, i + 1) == "Bagian ini menjelaskan latar belakang."
    assert body.Style.NameLocal == "SK Isi 1" and body.Alignment != 1
    assert ls(doc, i + 1) == "" and seq_count(doc, i + 1) == 0


def test_chapter_field_is_at_the_start_of_the_title(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    p = doc.Paragraphs(1)
    assert p.Range.Fields.Count == 1
    assert p.Range.Fields(1).Code.Start <= p.Range.Start + 1


# Final review #2: titles made before task 8b keep the chapter field at the END of the paragraph, so
# Enter after the title still split off a numbered "BAB". The style upgrade (schema change) and
# numbering.update move such a field to the start; the title text stays as it is.
def old_title_doc(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi bab satu"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    p = doc.Paragraphs(1)
    p.Range.Fields(1).Delete()
    r = p.Range
    r.MoveEnd(1, -1)
    r.Collapse(0)
    doc.Fields.Add(r, -1, r"SEQ SKBab \h", False)                   # where round 2 put it
    p = doc.Paragraphs(1)
    assert p.Range.Fields(1).Code.Start > p.Range.Start + 5
    return doc


def field_at_start(doc, i):
    p = doc.Paragraphs(i)
    return seq_count(doc, i) == 1 and p.Range.Fields(1).Code.Start <= p.Range.Start + 1


def test_style_upgrade_moves_old_chapter_field_to_the_start(word, new_doc):
    doc = old_title_doc(word, new_doc)
    text = para_text(doc, 1)
    v = doc.Variables("SkripsiKit.Applied")
    v.Value = "8" + v.Value[v.Value.index("|"):]                     # styled by an older version
    cursor_in_para(doc, 2)
    run(word, "body.1")
    assert field_at_start(doc, 1)
    plain = lambda t: re.sub("\x13[^\x15]*\x15", "", t).replace("\x0b", "")  # noqa: E731  (no field codes)
    assert plain(para_text(doc, 1)) == plain(text) == "Pendahuluan"
    assert ls(doc, 1) == "BAB I"


def test_numbering_update_moves_old_chapter_field_to_the_start(word, new_doc):
    doc = old_title_doc(word, new_doc)
    cursor_in_para(doc, 2)
    run(word, "numbering.update")
    assert field_at_start(doc, 1)
    word.Selection.SetRange(doc.Paragraphs(1).Range.End - 1, doc.Paragraphs(1).Range.End - 1)
    word.Selection.TypeParagraph()
    word.Selection.TypeText("Latar belakang.")
    assert ls(doc, 1) == "BAB I" and ls(doc, 2) == "" and seq_count(doc, 2) == 0
