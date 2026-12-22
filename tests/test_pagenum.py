import json

import pytest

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
    assert lines[0].lower().startswith("1|nonbab|kata pengantar")
    assert lines[2].lower().startswith("3|bab|")
    assert "pendahuluan" in lines[2].lower()
    assert "tinjauan" in lines[3].lower()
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
    word.Run("SK_PageGen", 4, "kananAtas", False, False)
    assert "sebelum BAB" in word.Run("SK_LastMessage")


def test_page_reset(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "bawahTengah", False, True)
    word.Run("SK_PageReset")
    total = sum(page_fields(sec.Headers(h).Range) + page_fields(sec.Footers(h).Range)
                for sec in doc.Sections for h in (1, 2, 3))
    assert total == 0


# ---------------- fix round 1 ----------------

WD_ADJ_PAGE = 1      # wdActiveEndAdjustedPageNumber
WD_SECTION = 2       # wdActiveEndSectionNumber


def rendered(doc):
    """(section, displayed page number) for every page, in order, from the first paragraph of each page."""
    out = []
    seen = set()
    for para in doc.Paragraphs:
        r = para.Range
        r.Collapse(1)
        key = r.Information(3)                        # wdActiveEndPageNumber
        if key in seen:
            continue
        seen.add(key)
        out.append((r.Information(WD_SECTION), r.Information(WD_ADJ_PAGE)))
    return out


def sec_fields(sec):
    return sum(page_fields(sec.Headers(i).Range) + page_fields(sec.Footers(i).Range) for i in (1, 2, 3))


def fields_by_section(doc):
    return [sec_fields(s) for s in doc.Sections]


def field_para_alignment(r):
    for para in r.Paragraphs:
        if page_fields(para.Range):
            return para.Alignment
    return None


def set_hf(sec, text, header=True):
    hf = sec.Headers(1) if header else sec.Footers(1)
    hf.Range.Text = text


def test_header_text_preserved(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    sec = doc.Sections(1)
    set_hf(sec, "Skripsi XYZ", header=True)
    orig = sec.Headers(1).Range.Paragraphs(1).Alignment
    for action in ("page.arabicTopRight", "page.arabicTopRight", "page.togglePosition",
                   "page.togglePosition", "page.arabicTopRight"):
        apply(word, doc, [(1, action)])
        hdr = sec.Headers(1).Range
        assert page_fields(sec.Headers(1).Range) + page_fields(sec.Footers(1).Range) == 1
        assert hdr.Paragraphs(1).Range.Text.startswith("Skripsi XYZ")
        assert hdr.Paragraphs(1).Alignment == orig
        assert not page_fields(hdr.Paragraphs(1).Range)
        assert hdr.Paragraphs.Count <= 2          # the number never adds more than one paragraph
    assert field_para_alignment(sec.Headers(1).Range) == 2
    apply(word, doc, [(1, "page.clear")])
    hdr = sec.Headers(1).Range
    assert page_fields(hdr) == 0
    assert hdr.Text.replace("\r", "").strip() == "Skripsi XYZ"
    assert hdr.Paragraphs(1).Alignment == orig


def test_footer_with_tabs_is_blank(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    set_hf(doc.Sections(1), "\t\t ", header=False)
    apply(word, doc, [(1, "page.arabicBottom")])
    assert doc.Sections(1).Footers(1).Range.Paragraphs.Count == 1


def test_header_text_preserved_by_generator(word, new_doc):
    doc = gen_doc(word, new_doc)
    chap = doc.Paragraphs(6).Range.Sections(1)
    set_hf(chap, "Skripsi XYZ", header=True)
    orig = chap.Headers(1).Range.Paragraphs(1).Alignment
    for _ in range(2):
        word.Run("SK_PageGen", 1, "kananAtas", True, False)
        chap = doc.Paragraphs(6).Range.Sections(1)
        hdr = chap.Headers(1).Range
        assert page_fields(hdr) == 1
        assert hdr.Paragraphs(1).Range.Text.startswith("Skripsi XYZ")
        assert hdr.Paragraphs(1).Alignment == orig


def test_page_reset_flags(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananAtas", True, True)
    word.Run("SK_PageReset")
    for sec in doc.Sections:
        pn = sec.Headers(1).PageNumbers
        assert pn.NumberStyle == 0
        assert not pn.RestartNumberingAtSection
        assert not pn.IncludeChapterNumber
        assert not sec.PageSetup.DifferentFirstPageHeaderFooter
        assert not sec.PageSetup.OddAndEvenPagesHeaderFooter
    assert "Pemisah bagian" in word.Run("SK_LastMessage")


def test_generator_rendered_numbers(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananAtas", True, False)
    pg = rendered(doc)
    assert len(pg) == 6
    front = doc.Paragraphs(2).Range.Sections(1).Index
    chap = doc.Paragraphs(6).Range.Sections(1).Index
    nums_front = [n for s, n in pg if s == front]
    nums_chap = [n for s, n in pg if chap <= s < chap + 2]
    assert nums_front == list(range(1, len(nums_front) + 1))
    assert doc.Sections(front).Footers(1).PageNumbers.NumberStyle == 2
    assert nums_chap == list(range(1, len(nums_chap) + 1))      # restarts at 1 on BAB I, then continues
    assert doc.Sections(chap).Footers(2).Range.Paragraphs(1).Alignment == 1


def test_chapter_first_page_bottom_other_pages_top_right(word, new_doc):
    doc = new_doc(["Pendahuluan"] + ["isi paragraf"] * 80)
    setup(word)
    apply(word, doc, [(1, "heading.1")])
    for para in doc.Paragraphs:
        para.Range.ParagraphFormat.SpaceAfter = 24
    apply(word, doc, [(1, "page.autoChapter")])
    assert pages(doc) >= 3
    sec = doc.Sections(1)
    assert sec.PageSetup.DifferentFirstPageHeaderFooter
    assert page_fields(sec.Footers(2).Range) == 1 and page_fields(sec.Headers(2).Range) == 0
    assert sec.Footers(2).Range.Paragraphs(1).Alignment == 1
    assert page_fields(sec.Headers(1).Range) == 1 and page_fields(sec.Footers(1).Range) == 0
    assert sec.Headers(1).Range.Paragraphs(1).Alignment == 2
    assert [n for s, n in rendered(doc)] == list(range(1, pages(doc) + 1))


def test_bottom_right_layout(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananBawah", True, False)
    chap = doc.Paragraphs(6).Range.Sections(1)
    assert not chap.PageSetup.DifferentFirstPageHeaderFooter
    assert page_fields(chap.Footers(1).Range) == 1 and page_fields(chap.Headers(1).Range) == 0
    assert chap.Footers(1).Range.Paragraphs(1).Alignment == 2
    biblio = doc.Paragraphs(doc.Paragraphs.Count - 1).Range.Sections(1)
    assert page_fields(biblio.Footers(1).Range) == 1
    assert biblio.Footers(1).Range.Paragraphs(1).Alignment == 2


def test_odd_even(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananAtas", True, True)
    chap = doc.Paragraphs(6).Range.Sections(1)
    assert chap.PageSetup.OddAndEvenPagesHeaderFooter
    assert page_fields(chap.Headers(1).Range) == 1 and chap.Headers(1).Range.Paragraphs(1).Alignment == 2
    assert page_fields(chap.Headers(3).Range) == 1 and chap.Headers(3).Range.Paragraphs(1).Alignment == 0
    assert page_fields(doc.Sections(1).Headers(3).Range) + page_fields(doc.Sections(1).Footers(3).Range) == 0
    word.Run("SK_PageGen", 1, "kananAtas", True, False)
    chap = doc.Paragraphs(6).Range.Sections(1)
    assert not chap.PageSetup.OddAndEvenPagesHeaderFooter
    assert sum(page_fields(s.Headers(3).Range) + page_fields(s.Footers(3).Range) for s in doc.Sections) == 0


def test_generator_idempotent_across_options(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananAtas", True, False)
    n_true = doc.Sections.Count
    assert fields_by_section(doc) == [0, 1, 2, 2, 1]
    word.Run("SK_PageGen", 1, "kananAtas", False, False)
    assert doc.Sections.Count == n_true
    assert fields_by_section(doc) == [0, 1, 2, 2, 2]
    biblio = doc.Paragraphs(doc.Paragraphs.Count - 1).Range.Sections(1)
    assert biblio.PageSetup.DifferentFirstPageHeaderFooter
    word.Run("SK_PageGen", 1, "kananAtas", False, False)
    assert doc.Sections.Count == n_true
    assert fields_by_section(doc) == [0, 1, 2, 2, 2]
    word.Run("SK_PageGen", 1, "kananAtas", True, False)
    assert doc.Sections.Count == n_true
    assert fields_by_section(doc) == [0, 1, 2, 2, 1]
    word.Run("SK_PageGen", 1, "kananAtas", True, False)
    assert doc.Sections.Count == n_true
    assert fields_by_section(doc) == [0, 1, 2, 2, 1]
    assert doc.Paragraphs.Count == len(GEN)


def test_rejected_generator_keeps_spec(word, new_doc):
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananAtas", False, False)
    word.Run("SK_PageGen", 4, "bawahTengah", False, False)
    assert "sebelum BAB" in word.Run("SK_LastMessage")
    chap = doc.Paragraphs(6).Range.Sections(1)
    assert page_fields(chap.Headers(1).Range) == 1


def test_heading_at_document_start(word, new_doc):
    doc = new_doc(["Pendahuluan", "a", "Tinjauan", "b"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (3, "heading.1")])
    apply(word, doc, [(1, "page.autoChapter")])
    apply(word, doc, [(1, "page.autoChapter")])
    assert doc.Sections.Count == 2
    assert doc.Paragraphs.Count == 4
    assert fields_by_section(doc) == [2, 2]


def test_page_generator_returns_success_flag(word, new_doc):
    gen_doc(word, new_doc)
    assert word.Run("SK_PageGen", 4, "kananAtas", False, False) is False
    assert word.Run("SK_PageGen", 99, "kananAtas", False, False) is False
    assert word.Run("SK_PageGen", 1, "kananAtas", True, False) is True


# ---------------- final fix wave: no blank pages (I4), non-chapter sections (I5), M12, M15 ----------------

def break_only_sections(doc):
    """Indexes of sections whose text is nothing but breaks/blanks (they print as blank pages)."""
    out = []
    for s in doc.Sections:
        t = s.Range.Text
        for ch in ("\x0c", "\r", "\x0b", " ", "\t"):
            t = t.replace(ch, "")
        if not t:
            out.append(s.Index)
    return out


def para_index(doc, text):
    return [i for i in range(1, doc.Paragraphs.Count + 1)
            if doc.Paragraphs(i).Range.Text.lstrip("\x0b").upper().startswith(text.upper())][0]


def ctrl_enter_after(doc, text):
    """Insert a manual page break (Ctrl+Enter: its own paragraph in Word 2013+) after paragraph `text`.
    (A raw Chr(12) in Range.Text makes a malformed break that hangs Word; never build fixtures that way.)"""
    r = doc.Paragraphs(para_index(doc, text)).Range
    r.Collapse(0)
    r.InsertBreak(7)                                              # wdPageBreak


def test_auto_chapter_reuses_manual_page_break(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi satu", "Tinjauan", "isi dua"])
    setup(word)
    ctrl_enter_after(doc, "isi satu")
    assert doc.Paragraphs(3).Range.Text == "\x0c\r"
    apply(word, doc, [(1, "heading.1"), (para_index(doc, "Tinjauan"), "heading.1")])
    apply(word, doc, [(1, "page.autoChapter")])
    assert doc.Sections.Count == 2
    assert break_only_sections(doc) == []
    assert "\x0c" not in doc.Sections(1).Range.Text[:-1]           # Ctrl+Enter replaced by the break
    assert pages(doc) == 2


def test_auto_chapter_after_existing_break_and_blank_line(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi satu", "", "Tinjauan", "isi dua"])
    setup(word)
    r = doc.Paragraphs(2).Range
    doc.Range(r.End - 1, r.End - 1).InsertBreak(2)                 # user's own section break
    assert doc.Sections.Count == 2
    apply(word, doc, [(1, "heading.1"), (para_index(doc, "Tinjauan"), "heading.1")])
    apply(word, doc, [(1, "page.autoChapter")])
    assert doc.Sections.Count == 2
    assert break_only_sections(doc) == []
    assert doc.Sections(2).Range.Paragraphs(1).Range.Text.lstrip("\x0b").upper().startswith("TINJAUAN")
    assert pages(doc) == 2


def test_auto_chapter_keeps_bookmarked_blank_line(word, new_doc):
    """m6: a blank line before a BAB that holds a bookmark (a REF or hyperlink target) is kept."""
    doc = new_doc(["Pendahuluan", "isi satu", "", "Tinjauan", "isi dua"])
    setup(word)
    doc.Bookmarks.Add("skTarget", doc.Paragraphs(3).Range)
    apply(word, doc, [(1, "heading.1"), (para_index(doc, "Tinjauan"), "heading.1")])
    apply(word, doc, [(1, "page.autoChapter")])
    assert doc.Bookmarks.Exists("skTarget")
    assert doc.Sections.Count == 2


def test_generator_no_blank_page_with_ctrl_enter(word, new_doc):
    doc = new_doc(["Sampul", "Kata Pengantar", "x", "Pendahuluan", "a", "Tinjauan", "b"])
    setup(word)
    for text in ("a", "x", "Sampul"):
        ctrl_enter_after(doc, text)
    assert doc.Paragraphs.Count == 10
    apply(word, doc, [(para_index(doc, "Kata Pengantar"), "title.nonchapter"),
                      (para_index(doc, "Pendahuluan"), "heading.1"),
                      (para_index(doc, "Tinjauan"), "heading.1")])
    assert word.Run("SK_PageGen", 1, "kananAtas", False, False)
    assert break_only_sections(doc) == []
    for s in doc.Sections:                                 # no Ctrl+Enter left in front of a section break
        assert "\x0c" not in s.Range.Text[:-1], s.Index
    assert pages(doc) == doc.Sections.Count == 4


def test_generator_landscape_section_is_not_a_chapter(word, new_doc):
    doc = new_doc(["Sampul", "Kata Pengantar", "x", "Pendahuluan", "a", "Tabel lebar", "b", "Tinjauan", "c"])
    setup(word)
    apply(word, doc, [(2, "title.nonchapter"), (4, "heading.1"), (8, "heading.1")])
    for text in ("Tabel lebar", "a"):                     # landscape section around the wide table
        r = doc.Paragraphs(para_index(doc, text)).Range
        doc.Range(r.End - 1, r.End - 1).InsertBreak(2)
    land = doc.Paragraphs(para_index(doc, "Tabel lebar")).Range.Sections(1)
    land.PageSetup.Orientation = 1
    assert word.Run("SK_PageGen", 1, "kananAtas", False, False)
    chap = doc.Paragraphs(para_index(doc, "Pendahuluan")).Range.Sections(1)
    land = doc.Paragraphs(para_index(doc, "Tabel lebar")).Range.Sections(1)
    after = doc.Paragraphs(para_index(doc, "b")).Range.Sections(1)
    assert chap.PageSetup.DifferentFirstPageHeaderFooter
    for sec in (land, after):
        assert sec.Index > chap.Index
        assert not sec.PageSetup.DifferentFirstPageHeaderFooter
        assert page_fields(sec.Headers(1).Range) == 1 and page_fields(sec.Footers(1).Range) == 0
        assert field_para_alignment(sec.Headers(1).Range) == 2
        assert not sec.Headers(1).PageNumbers.RestartNumberingAtSection
    nxt = doc.Paragraphs(para_index(doc, "Tinjauan")).Range.Sections(1)
    nums = [n for s, n in rendered(doc) if chap.Index <= s < nxt.Index]
    assert nums == list(range(1, len(nums) + 1))           # BAB I numbering continues through the table


def test_generator_appendix_after_bibliography(word, new_doc):
    """M12: 'Daftar Pustaka dan sesudahnya' also covers the appendix section after the bibliography."""
    doc = new_doc(GEN + ["Lampiran", "isi lampiran"])
    setup(word)
    apply(word, doc, [(2, "title.nonchapter"), (4, "title.nonchapter"), (10, "title.nonchapter"),
                      (12, "title.nonchapter"), (6, "heading.1"), (8, "heading.1")])
    r = doc.Paragraphs(11).Range
    doc.Range(r.End - 1, r.End - 1).InsertBreak(2)          # appendix in its own section
    assert word.Run("SK_PageGen", 1, "kananAtas", True, False)
    app = doc.Paragraphs(para_index(doc, "Lampiran")).Range.Sections(1)
    biblio = doc.Paragraphs(para_index(doc, "Daftar Pustaka")).Range.Sections(1)
    assert app.Index > biblio.Index
    for sec in (biblio, app):
        assert not sec.PageSetup.DifferentFirstPageHeaderFooter
        assert page_fields(sec.Footers(1).Range) == 1 and page_fields(sec.Headers(1).Range) == 0


def test_section_break_refused_outside_body(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    doc.Footnotes.Add(doc.Paragraphs(1).Range.Characters(1), Text="catatan")
    doc.Footnotes(1).Range.Select()
    assert "isi dokumen" in run(word, "section.break")
    assert doc.Sections.Count == 1


def test_title_list_skips_empty_titles_and_shows_bab_number(word, new_doc):
    """B11: an empty SK Judul Non-Bab paragraph is no row; BAB rows start with their number."""
    doc = gen_doc(word, new_doc)
    doc.Paragraphs(2).Range.InsertParagraphAfter()          # empty paragraph right after the Kata Pengantar title
    doc.Paragraphs(3).Style = doc.Styles("SK Judul Non-Bab")
    lines = word.Run("SK_TitleListText").split("\n")
    assert len(lines) == 5, lines
    assert all(l.split("|", 2)[2].strip() for l in lines)
    babs = [l for l in lines if "|bab|" in l.lower()]
    assert babs[0].split("|", 2)[2].upper().startswith("BAB I "), babs
    assert babs[1].split("|", 2)[2].upper().startswith("BAB II "), babs


# ---------------- round 3 / task 3: start title that is (or follows) a BAB ----------------

def kp_doc(word, new_doc):
    doc = new_doc(["Kata Pengantar", "x", "Pendahuluan", "a"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (3, "heading.1")])
    return doc


def test_generator_converts_bab_start_title_on_yes(word, new_doc):
    doc = kp_doc(word, new_doc)
    word.Run("SK_SetTestAnswer", True)
    assert word.Run("SK_PageGen", 1, "kananAtas", False, False) is True
    assert doc.Paragraphs(1).Style.NameLocal == "SK Judul Non-Bab"
    assert doc.Paragraphs(1).Range.ListFormat.ListString == ""
    assert doc.Paragraphs(1).Range.Fields.Count == 0
    assert doc.Paragraphs(3).Range.ListFormat.ListString == "BAB I"


def test_generator_keeps_bab_start_title_on_no(word, new_doc):
    doc = kp_doc(word, new_doc)
    word.Run("SK_SetTestAnswer", False)
    try:
        assert word.Run("SK_PageGen", 1, "kananAtas", False, False) is False
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-2).NameLocal
    assert doc.Paragraphs(1).Range.ListFormat.ListString == "BAB I"
    assert doc.Paragraphs(3).Range.ListFormat.ListString == "BAB II"


def test_generator_names_bab_above_start_title(word, new_doc):
    doc = new_doc(["Pendahuluan", "a", "Kata Pengantar", "x", "Tinjauan", "b"])
    setup(word)
    apply(word, doc, [(1, "heading.1"), (3, "title.nonchapter"), (5, "heading.1")])
    word.Run("SK_ClearLastMessage")
    assert word.Run("SK_PageGen", 2, "kananAtas", False, False) is False
    msg = word.Run("SK_LastMessage")
    assert "BAB I" in msg and "Pendahuluan" in msg and "halaman 1" in msg


def test_section_break_after_centred_title_continues_in_body_text(word, new_doc):
    """Task 8b: a break typed at the end of a centred title leaves the caret in body text, not in an
    empty centred title paragraph (which also carried page-break-before)."""
    doc = new_doc(["KATA PENGANTAR", "isi"])
    setup(word)
    apply(word, doc, [(1, "title.nonchapter")])
    cursor_in_para(doc, 1)
    word.Selection.EndKey(5)
    run(word, "section.break")
    caret = word.Selection.Paragraphs(1)
    assert caret.Style.NameLocal == "SK Isi 1"
    assert caret.Alignment != 1 and not caret.PageBreakBefore
    assert doc.Paragraphs(1).Style.NameLocal == "SK Judul Non-Bab"
    assert doc.Paragraphs(1).Range.Text.startswith("KATA PENGANTAR")


def test_generator_and_auto_chapter_after_an_inline_shape_range(word, new_doc, tmp_path):
    """Once the session has read an InlineShape.Range (EYD extraction does), formatting a section could
    link the previous section's footer again: the front matter lost its number (2026-11-26). The
    page-number loops run last to first (LAST_TO_FIRST in modPageNum)."""
    from test_pagemarks import _touch_inline_shape_range
    _touch_inline_shape_range(word, new_doc, tmp_path)
    doc = gen_doc(word, new_doc)
    word.Run("SK_PageGen", 1, "kananAtas", True, False)
    assert fields_by_section(doc) == [0, 1, 2, 2, 1]
    assert not any(s.Footers(1).LinkToPrevious or s.Headers(1).LinkToPrevious for s in doc.Sections)
    doc = chapter_doc(word, new_doc)
    apply(word, doc, [(2, "page.autoChapter")])
    check_auto_chapter(doc)


# ---------------- profiles that number the outer side (two-sided printing) ----------------

def two_sided_doc(word, new_doc, base, presets=None):
    """Cover, Kata Pengantar, Daftar Isi, BAB I (3 pages), BAB II (2 pages), set up with profile base."""
    from test_pagemarks import UPI_TEXTS
    doc = new_doc(UPI_TEXTS[:8] + ["akhir bab satu"] + UPI_TEXTS[8:])
    over = {}
    if base == "outsideBottom":                                      # no campus asks for it: set over Umum
        base, over = "umum", {"pageNumbers": {"body": {"position": "outsideBottom"}, "front": {"position": "bottomRight"}}}
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": presets or {}, "overrides": over}))
    apply(word, doc, [(2, "title.nonchapter"), (4, "title.nonchapter"), (6, "heading.1"), (10, "heading.1")])
    for i in (2, 4, 6, 8, 9, 10, 12):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 8
    word.Run("SK_SetTestAnswer", True)
    return doc


# positions of the pages i, ii (front matter), then 1-3 (BAB I) and 4-5 (BAB II)
OUTER = {
    "kampus-ipb": ["topRight", "topLeft", "topRight", "topLeft", "topRight", "topLeft", "topRight"],
    "kampus-binus": ["bottomCenter", "bottomCenter", "bottomCenter", "topLeft", "topRight", "bottomCenter", "topRight"],
    "outsideBottom": ["bottomRight", "bottomRight", "bottomCenter", "bottomLeft", "bottomRight", "bottomCenter",
                          "bottomRight"],
}


def numbered(positions):
    kinds = [(1, "lowerRoman"), (2, "lowerRoman")] + [(n, "arabic") for n in range(1, 6)]
    return [None] + [(n, style, pos) for (n, style), pos in zip(kinds, positions)]


@pytest.mark.parametrize("base", sorted(OUTER))
def test_generator_follows_an_outer_profile(word, new_doc, base):
    from test_pagemarks import content_pages
    doc = two_sided_doc(word, new_doc, base)
    doc.Sections(1).Headers(1).Range.Text = "Judul Skripsi"
    for _ in range(2):                                               # a second run gives the same layout
        assert word.Run("SK_PageGen", 1, "", False, False) is True
        assert all(s.PageSetup.OddAndEvenPagesHeaderFooter for s in doc.Sections)
        assert content_pages(word, doc)[0] == numbered(OUTER[base])
        for s in doc.Sections:                                       # the running header stays on even pages
            assert s.Headers(3).Range.Text.count("Judul Skripsi") == 1, s.Index


@pytest.mark.parametrize("base", sorted(OUTER))
def test_page_number_form_defaults_follow_an_outer_profile(word, new_doc, base):
    from test_pagemarks import content_pages
    doc = two_sided_doc(word, new_doc, base)
    rows = word.Run("SK_FormProbe", "pagenumrows")
    front = {"kampus-ipb": "outside", "kampus-binus": "bottomCenter", "outsideBottom": "bottomRight"}[base]
    assert rows == f"2|lowerRoman|{front};4|arabic|chapter"
    assert word.Run("SK_PageNumApply", True, rows) is True
    assert content_pages(word, doc)[0] == numbered(OUTER[base])
    word.Run("SK_RecomputePageNumbers")                              # odd/even headers are on by now
    assert content_pages(word, doc)[0] == numbered(OUTER[base])


@pytest.mark.parametrize("base", sorted(OUTER))
def test_auto_chapter_follows_an_outer_profile(word, new_doc, base):
    from test_pagemarks import content_pages
    doc = two_sided_doc(word, new_doc, base)
    for _ in range(2):
        apply(word, doc, [(6, "page.autoChapter")])
        assert content_pages(word, doc)[0] == [None] * 3 + numbered(OUTER[base])[3:]


def test_one_sided_layout_over_an_outer_profile(word, new_doc):
    """A layout picked in the Generator without odd/even pages is one-sided throughout, front matter too."""
    from test_pagemarks import content_pages
    doc = two_sided_doc(word, new_doc, "kampus-ipb")
    assert word.Run("SK_PageGen", 1, "", False, False) is True
    assert word.Run("SK_PageGen", 1, "kananAtas", False, False) is True
    assert not any(s.PageSetup.OddAndEvenPagesHeaderFooter for s in doc.Sections)
    assert content_pages(word, doc)[0] == numbered(
        ["topRight", "topRight", "bottomCenter", "topRight", "topRight", "bottomCenter", "topRight"])


def test_one_sided_profile_stays_one_sided(word, new_doc):
    from test_pagemarks import content_pages
    doc = two_sided_doc(word, new_doc, "umum")
    want = numbered(["bottomCenter", "bottomCenter", "bottomCenter", "topRight", "topRight", "bottomCenter", "topRight"])
    assert word.Run("SK_PageGen", 1, "", False, False) is True
    assert not any(s.PageSetup.OddAndEvenPagesHeaderFooter for s in doc.Sections)
    assert content_pages(word, doc) == (want, 0)
    apply(word, doc, [(6, "page.autoChapter")])
    assert not any(s.PageSetup.OddAndEvenPagesHeaderFooter for s in doc.Sections)
    assert content_pages(word, doc) == (want, 0)


def test_toggle_keeps_the_generated_outer_side(word, new_doc):
    from test_pagemarks import content_pages
    doc = two_sided_doc(word, new_doc, "kampus-binus")
    assert word.Run("SK_PageGen", 1, "", False, False) is True
    cursor_in_para(doc, 7)                                           # BAB I: outer side, kept
    assert "sisi luar atas" in run(word, "page.togglePosition")
    assert content_pages(word, doc)[0] == numbered(OUTER["kampus-binus"])
    cursor_in_para(doc, 2)                                           # front matter: bottom centre, moves on both sides
    run(word, "page.togglePosition")
    sec = doc.Paragraphs(2).Range.Sections(1)
    assert [page_fields(sec.Headers(h).Range) for h in (1, 3)] == [1, 1]
    assert [page_fields(sec.Footers(h).Range) for h in (1, 3)] == [0, 0]


def test_generator_form_shows_odd_even_for_an_outer_profile(word, new_doc):
    two_sided_doc(word, new_doc, "kampus-ipb")
    assert word.Run("SK_FormProbe", "pagegenodd") == "-1|0|0|-1"     # ticked and locked; given back with a layout
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))
    assert word.Run("SK_FormProbe", "pagegenodd") == "0|-1|0|-1"
