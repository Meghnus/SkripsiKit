import json

from conftest import cursor_in_para, run

PAGE = 33


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def page_fields(r):
    return sum(1 for f in r.Fields if f.Type == PAGE)


def pages(doc):
    doc.Repaginate()
    return doc.ComputeStatistics(2)


def apply(word, doc, steps):
    for i, a in steps:
        cursor_in_para(doc, i)
        run(word, a)


def test_roman_bottom_center(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    apply(word, doc, [(1, "page.roman")])
    sec = doc.Sections(1)
    assert page_fields(sec.Footers(1).Range) == 1
    assert sec.Footers(1).PageNumbers.NumberStyle == 2
    assert sec.Footers(1).Range.ParagraphFormat.Alignment == 1


def test_section_break_then_arabic(word, new_doc):
    doc = new_doc(["depan", "isi"])
    setup(word)
    apply(word, doc, [(1, "page.roman"), (2, "section.break")])
    assert doc.Sections.Count == 2
    doc.Sections(2).Range.Paragraphs(1).Range.Select()
    word.Selection.Collapse(1)
    run(word, "page.arabicBottom")
    s2 = doc.Sections(2)
    assert not s2.Footers(1).LinkToPrevious
    assert page_fields(s2.Footers(1).Range) == 1
    assert s2.Footers(1).PageNumbers.NumberStyle == 0
    assert s2.Footers(1).PageNumbers.RestartNumberingAtSection
    assert doc.Sections(1).Footers(1).PageNumbers.NumberStyle == 2


def test_top_right_toggle_and_clear(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    apply(word, doc, [(1, "page.arabicTopRight")])
    sec = doc.Sections(1)
    assert page_fields(sec.Headers(1).Range) == 1
    assert sec.Headers(1).Range.ParagraphFormat.Alignment == 2
    apply(word, doc, [(1, "page.togglePosition")])
    assert page_fields(sec.Headers(1).Range) == 0
    assert page_fields(sec.Footers(1).Range) == 1
    apply(word, doc, [(1, "page.clear")])
    assert page_fields(sec.Headers(1).Range) + page_fields(sec.Footers(1).Range) == 0


def test_continue_and_restart(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    apply(word, doc, [(1, "page.arabicBottom"), (1, "page.continue")])
    assert not doc.Sections(1).Footers(1).PageNumbers.RestartNumberingAtSection
    apply(word, doc, [(1, "page.restart")])
    pn = doc.Sections(1).Footers(1).PageNumbers
    assert pn.RestartNumberingAtSection and pn.StartingNumber == 1


def chapter_doc(word, new_doc):
    doc = new_doc(["Halaman judul", "Pendahuluan", "a", "Tinjauan", "b", "Metode", "c"])
    setup(word)
    apply(word, doc, [(2, "heading.1"), (4, "heading.1"), (6, "heading.1")])
    return doc


def check_auto_chapter(doc):
    h1 = doc.Styles(-2).NameLocal
    assert sum(1 for p in doc.Paragraphs if p.Style.NameLocal == h1) == 3
    assert doc.Paragraphs.Count == 7
    assert doc.Sections.Count == 4
    assert pages(doc) == 4
    for i in (2, 3, 4):
        sec = doc.Sections(i)
        assert sec.PageSetup.DifferentFirstPageHeaderFooter
        assert page_fields(sec.Footers(2).Range) == 1        # first page: bottom centre
        assert sec.Footers(2).Range.ParagraphFormat.Alignment == 1
        assert page_fields(sec.Headers(1).Range) == 1        # other pages: top right
        assert sec.Headers(1).Range.ParagraphFormat.Alignment == 2
        assert sec.Range.Paragraphs(1).PageBreakBefore == 0
    assert doc.Sections(2).Headers(1).PageNumbers.RestartNumberingAtSection
    assert not doc.Sections(3).Headers(1).PageNumbers.RestartNumberingAtSection


def test_auto_chapter(word, new_doc):
    doc = chapter_doc(word, new_doc)
    apply(word, doc, [(2, "page.autoChapter")])
    check_auto_chapter(doc)


def test_auto_chapter_idempotent(word, new_doc):
    doc = chapter_doc(word, new_doc)
    apply(word, doc, [(2, "page.autoChapter")])
    cursor_in_para(doc, 1)
    run(word, "page.autoChapter")
    run(word, "page.autoChapter")
    check_auto_chapter(doc)


def test_auto_chapter_without_chapters(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    cursor_in_para(doc, 1)
    assert "Belum ada BAB" in run(word, "page.autoChapter")


GEN = ["Sampul", "Kata Pengantar", "x", "Daftar Isi", "y", "Pendahuluan", "a", "Tinjauan", "b",
       "Daftar Pustaka", "ref"]


def gen_doc(word, new_doc):
    doc = new_doc(GEN)
    setup(word)
    apply(word, doc, [(2, "title.nonchapter"), (4, "title.nonchapter"), (10, "title.nonchapter"),
                      (6, "heading.1"), (8, "heading.1")])
    return doc


def test_title_list_text(word, new_doc):
    gen_doc(word, new_doc)
    lines = word.Run("SK_TitleListText").split("\n")
    assert lines[0].startswith("1|NONBAB|Kata Pengantar")
    assert lines[2].startswith("3|BAB|")
    assert len(lines) == 5


def test_page_generator(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananAtas", True, False)
    s = doc.Sections
    cover = s(1)
    assert page_fields(cover.Footers(1).Range) + page_fields(cover.Headers(1).Range) == 0
    front = doc.Paragraphs(2).Range.Sections(1)
    assert front.Footers(1).PageNumbers.NumberStyle == 2
    assert front.Footers(1).PageNumbers.RestartNumberingAtSection
    assert page_fields(front.Footers(1).Range) == 1
    chap = doc.Paragraphs(6).Range.Sections(1)
    assert chap.Headers(1).PageNumbers.NumberStyle == 0
    biblio = doc.Paragraphs(doc.Paragraphs.Count - 1).Range.Sections(1)
    assert biblio.Index > chap.Index
    assert page_fields(biblio.Footers(1).Range) == 1
    assert page_fields(biblio.Headers(1).Range) == 0
    assert not biblio.PageSetup.DifferentFirstPageHeaderFooter
    assert pages(doc) == 6


def test_page_generator_rejects_start_after_chapter(word, new_doc):
    gen_doc(word, new_doc)
    word.Run("SK_ClearLastMessage")
    word.Run("SK_PageGen", 3, "kananAtas", False, False)
    assert "sebelum BAB" in word.Run("SK_LastMessage")


def test_page_reset(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "bawahTengah", False, True)
    word.Run("SK_PageReset")
    total = sum(page_fields(sec.Headers(h).Range) + page_fields(sec.Footers(h).Range)
                for sec in doc.Sections for h in (1, 2, 3))
    assert total == 0
