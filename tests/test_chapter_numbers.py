"""chapnum.*: one chapter numbers its subheadings A, B, C or 1, 2, 3 and the others keep the guide's numbers.
ReleaseTitles: sentences numbered with title shortcuts do not jump to the next page as one block."""
import json

import pytest

from conftest import cursor_in_para, run


def setup(word, preset="huruf"):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"numbering": preset}, "overrides": {}}))


def chapters(word, new_doc, preset="huruf"):
    """Two chapters of BAB / sub / subsub / sub / body: paragraphs 1-5 and 6-10."""
    doc = new_doc(["Materi", "Satu", "Rinci", "Dua", "Isi."] + ["Latihan", "Soal satu", "Rinci", "Soal dua", "Isi."])
    run(word, "settings.langId")
    setup(word, preset)
    for start in (1, 6):
        for i, action in enumerate(("heading.1", "heading.2", "heading.3", "heading.2", "body.1")):
            cursor_in_para(doc, start + i)
            run(word, action)
    return doc


def act(word, doc, i, action):
    cursor_in_para(doc, i)
    return run(word, action)


def nums(doc, *idx):
    return [doc.Paragraphs(i).Range.ListFormat.ListString for i in idx]


def test_only_this_chapter_changes(word, new_doc):
    doc = chapters(word, new_doc)
    assert nums(doc, 2, 3, 4, 7, 8, 9) == ["A.", "1.", "B.", "A.", "1.", "B."]
    look = [(doc.Paragraphs(i).LeftIndent, doc.Paragraphs(i).FirstLineIndent) for i in range(1, 11)]
    assert "1, 2, 3" in act(word, doc, 7, "chapnum.angka")
    assert nums(doc, 2, 3, 4, 7, 8, 9) == ["A.", "1.", "B.", "1.", "a.", "2."]
    assert nums(doc, 1, 6) == ["BAB I", "BAB II"]
    now = [(doc.Paragraphs(i).LeftIndent, doc.Paragraphs(i).FirstLineIndent) for i in range(1, 11)]
    assert all(abs(a - b) < 0.6 for x, y in zip(look, now) for a, b in zip(x, y)), (look, now)
    doc.Undo()
    assert nums(doc, 7, 8, 9) == ["A.", "1.", "B."] and "SK_NB" not in " ".join(b.Name for b in doc.Bookmarks)


def test_new_subheading_follows_its_chapter(word, new_doc):
    doc = chapters(word, new_doc)
    act(word, doc, 6, "chapnum.angka")                       # from the chapter title
    act(word, doc, 10, "heading.2")
    act(word, doc, 5, "heading.2")
    assert nums(doc, 2, 4, 5) == ["A.", "B.", "C."]
    assert nums(doc, 7, 9, 10) == ["1.", "2.", "3."]


def test_a_chapter_without_subheadings_yet(word, new_doc):
    doc = new_doc(["Materi", "Satu"])
    setup(word)
    act(word, doc, 1, "heading.1")
    act(word, doc, 1, "chapnum.angka")
    act(word, doc, 2, "heading.2")
    assert nums(doc, 2) == ["1."]


def test_next_chapter_is_back_at_the_guide(word, new_doc):
    doc = chapters(word, new_doc)
    act(word, doc, 1, "chapnum.angka")
    doc.Content.InsertAfter("\rBaru\rSub baru")
    act(word, doc, 11, "heading.1")
    act(word, doc, 12, "heading.2")
    assert nums(doc, 2, 4, 7, 9, 12) == ["1.", "2.", "A.", "B.", "A."]
    act(word, doc, 4, "heading.1")                           # a new BAB inside the chosen chapter
    assert nums(doc, 2, 7) == ["1.", "A."]


def test_two_chapters_count_on_their_own(word, new_doc):
    doc = chapters(word, new_doc, "desimal")
    act(word, doc, 2, "chapnum.angka")
    act(word, doc, 7, "chapnum.angka")
    assert nums(doc, 2, 4, 7, 9) == ["1.", "2.", "1.", "2."]
    act(word, doc, 7, "chapnum.huruf")
    assert nums(doc, 2, 4, 7, 9) == ["1.", "2.", "A.", "B."]
    act(word, doc, 2, "chapnum.default")
    act(word, doc, 7, "chapnum.default")
    assert nums(doc, 2, 3, 4, 7, 8, 9) == ["1.1", "1.1.1", "1.2", "2.1", "2.1.1", "2.2"]


def test_choice_survives_setup_and_reopening(word, new_doc, tmp_path):
    doc = chapters(word, new_doc)
    act(word, doc, 7, "chapnum.angka")
    setup(word, "desimal")
    assert nums(doc, 2, 4, 7, 9) == ["1.1", "1.2", "1.", "2."]
    path = str(tmp_path / "bab.docx")
    doc.SaveAs2(path, 12)
    doc.Close(0)
    doc = word.Documents.Open(path)
    try:
        run(word, "numbering.update")
        assert nums(doc, 2, 4, 7, 9) == ["1.1", "1.2", "1.", "2."]
    finally:
        doc.Close(0)


def test_moved_and_deleted_chapters(word, new_doc):
    doc = chapters(word, new_doc)
    act(word, doc, 7, "chapnum.angka")
    doc.Paragraphs(9).Range.Cut()                            # a question moved into the first chapter
    doc.Range(doc.Paragraphs(5).Range.Start, doc.Paragraphs(5).Range.Start).Paste()
    run(word, "fields.update")
    assert nums(doc, 2, 4, 5, 8) == ["A.", "B.", "C.", "1."]
    doc.Paragraphs(7).Range.Delete()                         # the chosen chapter's title goes, its choice too
    run(word, "fields.update")
    assert not [b.Name for b in doc.Bookmarks if b.Name.startswith("SK_NB_")]
    assert nums(doc, 7) == ["D."]


@pytest.mark.parametrize("action", ["style.normal", "body.1"])
def test_subheading_made_body_loses_its_number(word, new_doc, action):
    doc = chapters(word, new_doc)
    act(word, doc, 7, "chapnum.angka")
    act(word, doc, 9, action)
    assert nums(doc, 7, 9) == ["1.", ""]


def test_enter_after_a_subheading_gives_body_text(word, new_doc):
    doc = chapters(word, new_doc)
    act(word, doc, 7, "chapnum.angka")
    end = doc.Paragraphs(9).Range.End - 1
    doc.Range(end, end).Select()
    word.Selection.TypeParagraph()
    word.Selection.TypeText("Isi baru.")
    assert nums(doc, 10) == [""] and doc.Paragraphs(10).Style.NameLocal == "SK Isi 1"


def test_typed_look_of_a_title_stays(word, new_doc):
    doc = chapters(word, new_doc)
    doc.Paragraphs(9).Range.Font.Bold = False
    doc.Paragraphs(9).Alignment = 1
    for action in ("chapnum.angka", "chapnum.default"):
        act(word, doc, 7, action)
        assert not doc.Paragraphs(9).Range.Font.Bold and doc.Paragraphs(9).Alignment == 1, action


def test_number_letters_changed_by_the_user_are_kept(word, new_doc):
    doc = chapters(word, new_doc)
    lvl = next(t for t in doc.ListTemplates if t.Name == "SK_Bab").ListLevels(3)
    lvl.Font.Bold = False
    lvl.TextPosition = 90
    act(word, doc, 7, "chapnum.angka")
    mine = doc.Paragraphs(8).Range.ListFormat.ListTemplate.ListLevels(3)
    assert mine.Font.Bold == 0 and abs(mine.TextPosition - 90) < 0.6


def test_subheading_between_two_others(word, new_doc):
    doc = chapters(word, new_doc)
    act(word, doc, 7, "chapnum.angka")
    doc.Paragraphs(8).Range.InsertParagraphAfter()
    doc.Paragraphs(9).Range.InsertBefore("Soal sisipan")
    act(word, doc, 9, "heading.2")
    assert nums(doc, 7, 9, 10) == ["1.", "2.", "3."] and nums(doc, 2, 4) == ["A.", "B."]


def test_same_does_not_spread_the_chapter_numbers(word, new_doc):
    doc = chapters(word, new_doc)
    act(word, doc, 7, "chapnum.angka")
    act(word, doc, 7, "layout.same")
    assert nums(doc, 2, 4, 7, 9) == ["A.", "B.", "1.", "2."]


def test_toc_lists_the_chapter_numbers(word, new_doc):
    doc = chapters(word, new_doc)
    act(word, doc, 7, "chapnum.angka")
    doc.Content.InsertParagraphAfter()
    act(word, doc, doc.Paragraphs.Count, "toc.insert")
    toc = doc.TablesOfContents(1).Range.Text
    assert "A.\tSatu" in toc and "1.\tSoal satu" in toc and "2.\tSoal dua" in toc


def test_menu_shows_on_titles_with_the_current_choice(word, new_doc):
    doc = chapters(word, new_doc)
    cursor_in_para(doc, 5)
    assert word.Run("SK_NumCtxProbe").startswith("0|")
    cursor_in_para(doc, 7)
    assert word.Run("SK_NumCtxProbe") == "1|default"
    run(word, "chapnum.angka")
    assert word.Run("SK_NumCtxProbe") == "1|angka"
    cursor_in_para(doc, 2)
    assert word.Run("SK_NumCtxProbe") == "1|default"


def test_no_chapter_above(word, new_doc):
    doc = new_doc(["Sub", "Isi."])
    run(word, "settings.langId")
    setup(word)
    act(word, doc, 1, "heading.2")
    assert "judul BAB" in run(word, "chapnum.angka")
    assert nums(doc, 1) == ["A."]


SENTENCE = "Tujuan penelitian adalah untuk menetapkan objektivitas berdasarkan pada bukti-bukti empiris dan hukum. " * 2


def sentences_doc(word, new_doc):
    """The owner's document of 2026-12-25: half a page of text, then H3 titles with H4 sentences only."""
    filler = ["Isi paragraf pembuka yang cukup panjang untuk mengisi beberapa baris. " * 4] * 5
    doc = new_doc(["Bab", *filler, "Pendekatan", "Beberapa pendekatan:"]
                  + ["Positivistik", SENTENCE, SENTENCE, "Interpretif", SENTENCE, SENTENCE, "Kritis", SENTENCE, SENTENCE] * 2)
    setup(word)
    return doc, 9


def test_numbered_sentences_do_not_jump_as_one_block(word, new_doc):
    doc, first = sentences_doc(word, new_doc)
    act(word, doc, 1, "heading.1")
    act(word, doc, first - 2, "heading.2")
    for i in range(first, doc.Paragraphs.Count + 1):
        act(word, doc, i, "heading.3" if len(doc.Paragraphs(i).Range.Text) < 40 else "heading.4")
    assert doc.Paragraphs(first).Range.Information(3) == doc.Paragraphs(first - 1).Range.Information(3)
    assert doc.Paragraphs(first).KeepWithNext and not doc.Paragraphs(first + 1).KeepWithNext


def test_fields_update_repairs_an_existing_document(word, new_doc):
    doc, first = sentences_doc(word, new_doc)
    act(word, doc, 1, "heading.1")
    for i in range(first, doc.Paragraphs.Count + 1):
        doc.Paragraphs(i).Style = doc.Styles(-4 if len(doc.Paragraphs(i).Range.Text) < 40 else -5)
    before = doc.Paragraphs(first).Range.Information(3)
    assert before > doc.Paragraphs(first - 1).Range.Information(3)          # the jump
    run(word, "fields.update")
    assert doc.Paragraphs(first).Range.Information(3) == doc.Paragraphs(first - 1).Range.Information(3)


def test_titles_with_text_below_stay_kept(word, new_doc):
    doc = new_doc(["Bab", "Pendek", "Pendek juga", SENTENCE, "Isi."])
    setup(word)
    for i, a in ((1, "heading.1"), (2, "heading.2"), (3, "heading.2"), (4, "heading.2")):
        act(word, doc, i, a)
    assert [bool(doc.Paragraphs(i).KeepWithNext) for i in (1, 2, 3, 4)] == [True] * 4
