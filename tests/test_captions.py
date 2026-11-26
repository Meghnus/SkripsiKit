import json
from pathlib import Path

import pytest

from conftest import cursor_in_para, para_text, run, write_png

CHAPTERS = ["Bab 1", "a", "Bab 2", "b", "Bab 3", "c", "Bab 4", "Struktur A", "Struktur B", "Bab 5", "Peta"]


def setup(word, presets=None):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": presets or {}, "overrides": {}}))


def chapters_doc(word, new_doc, presets=None):
    doc = new_doc(CHAPTERS)
    setup(word, presets)
    for i in (1, 3, 5, 7, 10):
        cursor_in_para(doc, i)
        run(word, "heading.1")
    return doc


def caption(word, doc, i, action="caption.figure"):
    cursor_in_para(doc, i)
    return run(word, action)


def text(doc, i):
    doc.Fields.Update()
    return para_text(doc, i)


def test_per_chapter_numbers_reset_each_chapter(word, new_doc):
    doc = chapters_doc(word, new_doc)
    for i in (8, 9, 11):
        caption(word, doc, i)
    assert text(doc, 8).startswith("Gambar 4.1 Struktur A")
    assert text(doc, 9).startswith("Gambar 4.2 Struktur B")
    assert text(doc, 11).startswith("Gambar 5.1 Peta")
    assert doc.Paragraphs(8).Style.NameLocal == doc.Styles(-35).NameLocal


def test_roman_chapter_caption_format(word, new_doc):
    doc = chapters_doc(word, new_doc, {"caption": "romanChapter"})
    caption(word, doc, 8)
    assert text(doc, 8).startswith("Gambar IV.1")


def test_sequential_captions(word, new_doc):
    doc = chapters_doc(word, new_doc, {"caption": "sequential"})
    for i in (8, 9, 11):
        caption(word, doc, i)
    assert [text(doc, i).split(" ")[1] for i in (8, 9, 11)] == ["1", "2", "3"]


def test_table_caption_goes_above_table(word, new_doc):
    doc = new_doc(["Bab 1", "sebelum", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    tbl = doc.Tables.Add(doc.Paragraphs(3).Range, 2, 2)
    tbl.Cell(1, 1).Range.Select()
    word.Selection.Collapse(1)
    run(word, "caption.table")
    tbl = doc.Tables(1)
    above = doc.Range(tbl.Range.Start - 1, tbl.Range.Start - 1).Paragraphs(1)
    doc.Fields.Update()
    assert above.Range.Text.startswith("Tabel 1.1")
    assert above.KeepWithNext


def test_figure_caption_below_picture(word, new_doc, tmp_path):
    doc = new_doc(["Bab 1", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, doc.Paragraphs(2).Range)
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    assert text(doc, 3).startswith("Gambar 1.1")
    assert doc.Paragraphs(2).KeepWithNext


def test_caption_before_any_chapter_falls_back(word, new_doc):
    doc = new_doc(["Judul", "Struktur"])
    setup(word)
    msg = caption(word, doc, 2)
    assert "Belum ada BAB" in msg
    assert text(doc, 2).startswith("Gambar 1 Struktur")


def test_list_of_figures(word, new_doc):
    doc = chapters_doc(word, new_doc)
    caption(word, doc, 8)
    caption(word, doc, 9)
    doc.Content.InsertParagraphAfter()
    last = doc.Paragraphs.Count
    cursor_in_para(doc, last)
    run(word, "list.figures")
    assert doc.TablesOfFigures.Count == 1
    body = doc.TablesOfFigures(1).Range.Text
    assert "Gambar 4.1" in body and "Gambar 4.2" in body


def test_english_labels(word, new_doc):
    doc = new_doc(["Introduction", "Diagram"])
    setup(word, {"numbering": "chapter"})
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    caption(word, doc, 2)
    assert text(doc, 2).startswith("Figure 1.1")


def test_custom_label_and_list(word, new_doc):
    doc = new_doc(["Bab 1", "E = mc2", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    word.Run("SK_SetSetting", "lastCustomLabel", "Rumus")
    caption(word, doc, 2, "caption.custom")
    assert text(doc, 2).startswith("Rumus 1.1")
    cursor_in_para(doc, 3)
    run(word, "list.custom")
    assert "Rumus 1.1" in doc.TablesOfFigures(1).Range.Text


def test_apa_caption_style(word, new_doc):
    doc = new_doc(["Bab 1", "Judul tabel"])
    setup(word, {"caption": "apa"})
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    caption(word, doc, 2, "caption.table")
    t = text(doc, 2)
    assert t.startswith("Tabel 1.1\x0b")
    assert doc.Paragraphs(2).Range.Characters(1).Bold


def test_apa_title_text_is_italic(word, new_doc):
    doc = new_doc(["Bab 1", "Judul tabel"])
    setup(word, {"caption": "apa"})
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    caption(word, doc, 2, "caption.table")
    r = doc.Paragraphs(2).Range
    assert r.Find.Execute("Judul")
    assert r.Italic


def test_caption_twice_is_idempotent(word, new_doc):
    doc = chapters_doc(word, new_doc)
    caption(word, doc, 8)
    msg = caption(word, doc, 8)
    t = text(doc, 8)
    assert t.startswith("Gambar 4.1 Struktur A") and t.count("Gambar") == 1
    assert "sudah ada" in msg


def test_caption_twice_on_picture_adds_no_second_caption(word, new_doc, tmp_path):
    doc = new_doc(["Bab 1", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, doc.Paragraphs(2).Range)
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    n = doc.Paragraphs.Count
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    assert doc.Paragraphs.Count == n
    assert text(doc, 3).startswith("Gambar 1.1")
    assert not doc.Paragraphs(3).KeepWithNext
    assert doc.Paragraphs(2).KeepWithNext


def test_caption_on_heading_refused(word, new_doc):
    doc = chapters_doc(word, new_doc)
    msg = caption(word, doc, 1)
    assert msg
    assert "Gambar" not in para_text(doc, 1)
    assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-2).NameLocal


def test_caption_inserted_before_existing_renumbers(word, new_doc):
    doc = chapters_doc(word, new_doc)
    caption(word, doc, 9)
    assert text(doc, 9).startswith("Gambar 4.1")
    caption(word, doc, 8)
    assert text(doc, 8).startswith("Gambar 4.1")
    assert text(doc, 9).startswith("Gambar 4.2")


def test_caption_after_nonchapter_title_no_duplicate(word, new_doc):
    doc = new_doc(["Bab 1", "x", "Daftar", "Struktur"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 3)
    run(word, "title.nonchapter")
    caption(word, doc, 2)
    caption(word, doc, 4)
    assert text(doc, 2).startswith("Gambar 1.1")
    assert text(doc, 4).startswith("Gambar 1.2")


def test_list_of_figures_not_duplicated(word, new_doc):
    doc = chapters_doc(word, new_doc)
    caption(word, doc, 8)
    doc.Content.InsertParagraphAfter()
    cursor_in_para(doc, doc.Paragraphs.Count)
    run(word, "list.figures")
    cursor_in_para(doc, doc.Paragraphs.Count)
    msg = run(word, "list.figures")
    assert doc.TablesOfFigures.Count == 1
    assert "sudah ada" in msg


def _two_pictures(word, new_doc, tmp_path, overrides=None):
    doc = new_doc(["Bab 1", "", ""])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": overrides or {}}))
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    png = str(write_png(tmp_path))
    doc.InlineShapes.AddPicture(png, False, True, doc.Paragraphs(2).Range)
    doc.InlineShapes.AddPicture(png, False, True, doc.Paragraphs(3).Range)
    return doc


def test_two_consecutive_pictures_each_get_caption_below(word, new_doc, tmp_path):
    doc = _two_pictures(word, new_doc, tmp_path)
    cursor_in_para(doc, 2)
    run(word, "caption.figure")        # pic1, cap1, pic2
    cursor_in_para(doc, 4)
    run(word, "caption.figure")
    doc.Fields.Update()
    assert doc.Paragraphs.Count == 5
    assert para_text(doc, 3).startswith("Gambar 1.1")
    assert para_text(doc, 5).startswith("Gambar 1.2")


def test_two_consecutive_pictures_each_get_caption_above(word, new_doc, tmp_path):
    doc = _two_pictures(word, new_doc, tmp_path, {"captions": {"figurePosition": "above"}})
    cursor_in_para(doc, 3)
    run(word, "caption.figure")        # pic1, cap2, pic2
    cursor_in_para(doc, 2)
    run(word, "caption.figure")        # cap1, pic1, cap2, pic2
    doc.Fields.Update()
    assert doc.Paragraphs.Count == 5
    assert para_text(doc, 2).startswith("Gambar 1.1")
    assert para_text(doc, 4).startswith("Gambar 1.2")


def test_caption_chapter_fields_without_marker_do_not_count_as_chapter(word, new_doc):
    doc = new_doc(["Judul", "Struktur"])
    setup(word)
    doc.Fields.Add(doc.Paragraphs(1).Range.Characters(1), -1, r"SEQ SKBab \c \* ARABIC", False)
    msg = caption(word, doc, 2)
    assert "Belum ada BAB" in msg
    assert text(doc, 2).startswith("Gambar 1 Struktur")


def test_appendix_captions_count_1_2_3_whatever_the_chapter(word, new_doc):
    """R35/B10: Lampiran 1, 2 even after BAB IV with per-chapter captions."""
    doc = chapters_doc(word, new_doc)
    caption(word, doc, 8, "caption.appendix")
    caption(word, doc, 11, "caption.appendix")
    assert text(doc, 8).startswith("Lampiran 1 "), text(doc, 8)
    assert text(doc, 11).startswith("Lampiran 2 "), text(doc, 11)
    caption(word, doc, 9)                                   # figures still count per chapter
    assert text(doc, 9).startswith("Gambar 4.1")


def test_picture_paragraph_is_centred_without_indent(word, new_doc, tmp_path):
    """B12: the paragraph holding a captioned picture does not inherit the body first-line indent."""
    doc = new_doc(["Bab 1", "isi", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 3)
    run(word, "body.1")                                    # an indented body paragraph holds the picture
    doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, doc.Paragraphs(3).Range)
    assert doc.Paragraphs(3).FirstLineIndent > 0
    cursor_in_para(doc, 3)
    run(word, "caption.figure")
    pic = doc.Paragraphs(3)
    assert pic.Range.InlineShapes.Count == 1
    assert pic.Alignment == 1 and pic.FirstLineIndent == 0 and pic.LeftIndent == 0
    assert pic.Style.NameLocal == "SK Gambar"                # centred by its style, not directly (8b)


def test_text_paragraph_with_inline_icon_is_not_centred(word, new_doc, tmp_path):
    """M3: only a paragraph that is just the picture is centred; a text paragraph with a small inline
    icon keeps its alignment and indent."""
    doc = new_doc(["Bab 1", "isi", "teks dengan ikon: "])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 3)
    run(word, "body.1")
    rng = doc.Paragraphs(3).Range
    rng.MoveEnd(1, -1)
    rng.Collapse(0)
    doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, rng)
    before = (doc.Paragraphs(3).Alignment, doc.Paragraphs(3).FirstLineIndent)
    cursor_in_para(doc, 3)
    run(word, "caption.figure")
    p = doc.Paragraphs(3)
    assert p.Range.InlineShapes.Count == 1 and "teks dengan ikon" in p.Range.Text
    assert (p.Alignment, p.FirstLineIndent) == before and p.FirstLineIndent > 0


def test_showfieldresult_logs_when_field_is_gone(word, new_doc):
    """M2: no silent no-op when the re-fetched field cannot be found."""
    new_doc(["x"])
    log = Path(word.Run("SK_HomeDir")) / "log.txt"
    before = log.read_text(encoding="utf-8", errors="replace") if log.exists() else ""
    word.Run("SK_ProbeShowFieldGone")
    after = log.read_text(encoding="utf-8", errors="replace")
    assert "ShowFieldResult" in after[len(before):]


def test_table_caption_formats_cells_as_table_text(word, new_doc):
    """B12: cells still in body text styling become single-spaced, left aligned, no first-line indent."""
    doc = new_doc(["Bab 1", "sebelum", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    for i in (2, 3):
        cursor_in_para(doc, i)
        run(word, "body.1")
    tbl = doc.Tables.Add(doc.Paragraphs(3).Range, 2, 2)
    for r in (1, 2):
        for c in (1, 2):
            tbl.Cell(r, c).Range.Text = "sel"
            tbl.Cell(r, c).Range.Style = doc.Styles("SK Isi 1")
    tbl.Cell(2, 2).Range.Style = doc.Styles("SK Poin 1")    # a deliberate other style stays
    tbl.Cell(1, 1).Range.Select()
    run(word, "caption.table")
    cell = doc.Tables(1).Cell(1, 1).Range.Paragraphs(1)
    assert cell.Style.NameLocal == "SK Isi Tabel"
    assert cell.FirstLineIndent == 0 and cell.Alignment == 0 and cell.LineSpacingRule == 0
    assert doc.Tables(1).Cell(2, 2).Range.Paragraphs(1).Style.NameLocal == "SK Poin 1"


def _enter_at_end(word, doc, i, text="Teks lanjutan."):
    cursor_in_para(doc, i)
    word.Selection.EndKey(5)
    word.Selection.TypeParagraph()
    word.Selection.TypeText(text)
    return doc.Paragraphs(i + 1)


def _assert_body(para, text="Teks lanjutan."):
    assert para.Range.Text.rstrip("\r") == text
    assert para.Style.NameLocal == "SK Isi 1", para.Style.NameLocal
    assert para.Alignment != 1 and not para.KeepWithNext and para.FirstLineIndent > 0


@pytest.mark.parametrize("position", ["below", "above"])
def test_enter_after_figure_caption_and_picture_gives_body_text(word, new_doc, tmp_path, position):
    """Task 8b: Enter at the end of the caption or of the centred picture continues in body text."""
    doc = new_doc(["Bab 1", "", "sesudah"])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {},
                                          "overrides": {"captions": {"figurePosition": position}}}))
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, doc.Paragraphs(2).Range)
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    word.Selection.TypeText("Judul gambar")
    word.Selection.TypeParagraph()
    word.Selection.TypeText("Teks lanjutan.")
    cap = [i for i in range(1, doc.Paragraphs.Count + 1) if doc.Paragraphs(i).Style.NameLocal == doc.Styles(-35).NameLocal]
    assert len(cap) == 1
    _assert_body(doc.Paragraphs(cap[0] + 1))
    pic = [i for i in range(1, doc.Paragraphs.Count + 1) if doc.Paragraphs(i).Range.InlineShapes.Count][0]
    _assert_body(_enter_at_end(word, doc, pic))


def test_enter_after_table_caption_gives_body_text(word, new_doc):
    doc = new_doc(["Bab 1", "sebelum", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    doc.Tables.Add(doc.Paragraphs(3).Range, 2, 2)
    doc.Tables(1).Cell(1, 1).Range.Select()
    word.Selection.Collapse(1)
    run(word, "caption.table")
    word.Selection.TypeText("Judul tabel")
    word.Selection.TypeParagraph()
    word.Selection.TypeText("Teks lanjutan.")
    new = doc.Paragraphs(4)
    assert new.Range.Text.rstrip("\r") == "Teks lanjutan."
    assert new.Style.NameLocal == "SK Isi 1" and new.Alignment != 1


@pytest.mark.parametrize("first,second,label", [("caption.appendix", "caption.table", "Tabel 1.1 "),
                                                ("caption.table", "caption.appendix", "Lampiran 1 ")])
def test_second_caption_label_replaces_the_first(word, new_doc, first, second, label):
    """Owner test 2026-11-26: Lampiran then Tabel on one paragraph gave "Tabel 1.1 Lampiran 1 ...";
    the second label now replaces the first (one number, one list)."""
    doc = new_doc(["Bab 1", "Daftar responden"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    caption(word, doc, 2, first)
    caption(word, doc, 2, second)
    got = text(doc, 2)
    assert got.startswith(label + "Daftar responden"), got
    seqs = [f.Code.Text.split()[1].upper() for f in doc.Paragraphs(2).Range.Fields
            if f.Code.Text.strip().upper().startswith("SEQ ")]
    assert ("LAMPIRAN" in seqs) != ("TABEL" in seqs), seqs
