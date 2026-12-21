"""Round 3 / task 4: page numbers "from this page on" (marks: bookmark SK_PN_<id> + document variable)."""
import json

from conftest import cursor_in_para, run

PAGE = 33                 # wdFieldPage
WD_ADJ_PAGE = 1           # wdActiveEndAdjustedPageNumber: the DISPLAYED number
WD_PAGE = 3               # wdActiveEndPageNumber: the physical page
STYLE_NAMES = {0: "arabic", 1: "upperRoman", 2: "lowerRoman"}
ALIGN = {0: "Left", 1: "Center", 2: "Right"}

TEXTS = ["Sampul", "Kata Pengantar", "isi kata pengantar", "Daftar Isi", "isi daftar isi",
         "Pendahuluan", "isi bab satu", "Tinjauan Pustaka", "isi bab dua", "Metode", "isi bab tiga"]
TITLES = (2, 4, 6, 8, 10)          # each title starts a new page: 6 pages in all


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def pages(doc):
    doc.Repaginate()
    return doc.ComputeStatistics(2)


def six_pages(word, new_doc):
    doc = new_doc(TEXTS)
    setup(word)
    for i in TITLES:
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 6
    word.Run("SK_SetTestAnswer", True)
    return doc


def page_start(doc, n):
    """First position of physical page n (Document.GoTo by page hangs a hidden Word later on)."""
    lo, hi = 0, doc.Content.End - 1
    while lo < hi:
        mid = (lo + hi) // 2
        if doc.Range(mid, mid).Information(WD_PAGE) >= n:
            hi = mid
        else:
            lo = mid + 1
    return lo


def goto_page(word, doc, n):
    doc.Repaginate()
    p = page_start(doc, n)
    doc.Range(p, p).Select()
    word.Selection.Collapse(1)
    assert word.Selection.Information(WD_PAGE) == n


def act(word, doc, page, action):
    goto_page(word, doc, page)
    return run(word, action)


def page_fields(r):
    return sum(1 for f in r.Fields if f.Type == PAGE)


def info(word, doc, n):
    """(displayed number, number style, position) of physical page n; position "none" = no PAGE field."""
    goto_page(word, doc, n)
    sel = word.Selection
    num = sel.Information(WD_ADJ_PAGE)
    sec = sel.Sections(1)
    first = doc.Range(sec.Range.Start, sec.Range.Start).Information(WD_PAGE) == n
    if sec.PageSetup.DifferentFirstPageHeaderFooter and first:
        hf = 2
    elif sec.PageSetup.OddAndEvenPagesHeaderFooter and num % 2 == 0:
        hf = 3
    else:
        hf = 1
    pos = "none"
    for where, story in (("top", sec.Headers(hf)), ("bottom", sec.Footers(hf))):
        for para in story.Range.Paragraphs:
            if page_fields(para.Range):
                pos = where + ALIGN.get(para.Alignment, "?")
    return num, STYLE_NAMES.get(sec.Headers(1).PageNumbers.NumberStyle, "?"), pos


def shown(word, doc, n):
    num, style, pos = info(word, doc, n)
    return None if pos == "none" else (num, style, pos)


def marks(word):
    s = word.Run("SK_PageMarks")
    return s.split(";") if s else []


def texts(doc):
    """Paragraph texts; a section break also ends a paragraph, so the terminator is dropped."""
    return [doc.Paragraphs(i).Range.Text.rstrip("\r\x0c") for i in range(1, doc.Paragraphs.Count + 1)]


def content_pages(word, doc):
    """shown() of every page that holds text, in order, and the number of empty pages Word added
    (with odd/even headers on, Word inserts an empty even page when a restart at 1 follows an odd
    page, so that odd numbers stay on right-hand pages in duplex printing)."""
    doc.Repaginate()
    used = sorted({doc.Range(p.Range.Start, p.Range.Start).Information(WD_PAGE) for p in doc.Paragraphs})
    return [shown(word, doc, n) for n in used], pages(doc) - len(used)


def var(doc, name):
    for v in doc.Variables:
        if v.Name == name:
            return v.Value
    return None


def sk_names(doc):
    return ([b.Name for b in doc.Bookmarks if b.Name.startswith("SK_PN_")] +
            [v.Name for v in doc.Variables if v.Name.startswith("SK_PN_") or v.Name == "SK_Cover"])


def break_only_sections(doc):
    out = []
    for s in doc.Sections:
        t = s.Range.Text
        for ch in ("\x0c", "\r", "\x0b", " ", "\t"):
            t = t.replace(ch, "")
        if not t:
            out.append(s.Index)
    return out


# ---------------- owner's scenario ----------------

def test_roman_from_page_2_with_cover(word, new_doc):
    doc = six_pages(word, new_doc)
    before = texts(doc)
    msg = act(word, doc, 2, "page.roman")
    assert var(doc, "SK_Cover") == "1"
    assert shown(word, doc, 1) is None
    assert [shown(word, doc, n) for n in range(2, 7)] == [
        (i, "lowerRoman", "bottomCenter") for i in range(1, 6)]
    assert "mulai halaman 2" in msg
    assert texts(doc) == before and pages(doc) == 6
    assert break_only_sections(doc) == []
    assert marks(word) == ["2|lowerRoman|bottomCenter"]


def test_arabic_from_page_4_continues_to_end(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.roman")
    msg = act(word, doc, 4, "page.arabicBottom")
    assert "mulai halaman 4" in msg
    assert shown(word, doc, 1) is None
    assert [shown(word, doc, n) for n in (2, 3)] == [(1, "lowerRoman", "bottomCenter"),
                                                     (2, "lowerRoman", "bottomCenter")]
    assert [shown(word, doc, n) for n in (4, 5, 6)] == [(i, "arabic", "bottomCenter") for i in (1, 2, 3)]
    assert len(texts(doc)) == len(TEXTS) and pages(doc) == 6
    assert marks(word) == ["2|lowerRoman|bottomCenter", "4|arabic|bottomCenter"]


def test_reapply_at_same_page_replaces_mark(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.roman")
    act(word, doc, 4, "page.arabicBottom")
    act(word, doc, 2, "page.romanUpper")
    assert [shown(word, doc, n) for n in (2, 3)] == [(1, "upperRoman", "bottomCenter"),
                                                     (2, "upperRoman", "bottomCenter")]
    assert [shown(word, doc, n) for n in (4, 5, 6)] == [(i, "arabic", "bottomCenter") for i in (1, 2, 3)]
    act(word, doc, 4, "page.arabicTopRight")
    assert marks(word) == ["2|upperRoman|bottomCenter", "4|arabic|topRight"]
    assert shown(word, doc, 5) == (2, "arabic", "topRight")
    assert pages(doc) == 6


def test_clear_from_page_5(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.roman")
    act(word, doc, 4, "page.arabicBottom")
    act(word, doc, 5, "page.clear")
    assert shown(word, doc, 4) == (1, "arabic", "bottomCenter")
    assert shown(word, doc, 5) is None and shown(word, doc, 6) is None
    assert shown(word, doc, 2) == (1, "lowerRoman", "bottomCenter")
    assert marks(word)[-1] == "5|none|none"


def test_cover_no_numbers_page_1(word, new_doc):
    doc = six_pages(word, new_doc)
    word.Run("SK_SetTestAnswer", False)
    try:
        act(word, doc, 1, "page.arabicBottom")
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert var(doc, "SK_Cover") == "0"
    assert [shown(word, doc, n) for n in range(1, 7)] == [(i, "arabic", "bottomCenter") for i in range(1, 7)]


def test_cover_moves_page_1_mark_to_page_2(word, new_doc):
    doc = six_pages(word, new_doc)
    msg = act(word, doc, 1, "page.roman")
    assert "halaman 2" in msg
    assert shown(word, doc, 1) is None
    assert shown(word, doc, 2) == (1, "lowerRoman", "bottomCenter")
    assert marks(word) == ["2|lowerRoman|bottomCenter"]


def test_cover_question_asked_once(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.roman")
    word.Run("SK_SetTestAnswer", False)               # a second question would now answer "no cover"
    try:
        act(word, doc, 4, "page.arabicBottom")
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert var(doc, "SK_Cover") == "1"
    assert shown(word, doc, 1) is None


# ---------------- variants ----------------

def test_position_variants(word, new_doc):
    doc = six_pages(word, new_doc)
    for action, expected in (("page.arabicTopLeft", "topLeft"), ("page.arabicTopCenter", "topCenter"),
                             ("page.arabicTopRight", "topRight"), ("page.arabicBottomLeft", "bottomLeft"),
                             ("page.arabicBottom", "bottomCenter"),
                             ("page.arabicBottomRight", "bottomRight")):
        act(word, doc, 3, action)
        assert shown(word, doc, 3) == (1, "arabic", expected), action
        assert shown(word, doc, 6) == (4, "arabic", expected), action
    act(word, doc, 3, "page.romanUpper")
    assert shown(word, doc, 4) == (2, "upperRoman", "bottomCenter")
    assert len(marks(word)) == 1
    assert pages(doc) == 6


def test_outside_odd_right_even_left(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.arabicOutside")
    assert doc.Sections(doc.Sections.Count).PageSetup.OddAndEvenPagesHeaderFooter
    # umum: body numbers sit at the top, so the outside number goes into the header
    shown_pages, empty = content_pages(word, doc)
    assert shown_pages == [None, (1, "arabic", "topRight"), (2, "arabic", "topLeft"),
                           (3, "arabic", "topRight"), (4, "arabic", "topLeft"), (5, "arabic", "topRight")]
    assert empty == 1                 # Word's even page behind the cover: "1" lands on a right page


def test_roman_at_any_position(word, new_doc):
    """Owner round 5: Roman numbers are no longer limited to the guideline position; every position
    of the No. Halaman submenus works for both Roman styles."""
    doc = six_pages(word, new_doc)
    msg = act(word, doc, 3, "page.romanUpperTopRight")
    assert shown(word, doc, 3) == (1, "upperRoman", "topRight")
    assert shown(word, doc, 6) == (4, "upperRoman", "topRight")
    assert "I, II, III" in msg and "kanan atas" in msg
    for action, expected in (("page.romanTopLeft", "topLeft"), ("page.romanTopCenter", "topCenter"),
                             ("page.romanTopRight", "topRight"), ("page.romanBottomLeft", "bottomLeft"),
                             ("page.romanBottomCenter", "bottomCenter"),
                             ("page.romanBottomRight", "bottomRight"),
                             ("page.romanUpperBottomLeft", "bottomLeft"),
                             ("page.romanUpperTopCenter", "topCenter")):
        act(word, doc, 3, action)
        style = "upperRoman" if "Upper" in action else "lowerRoman"
        assert shown(word, doc, 3) == (1, style, expected), action
        assert shown(word, doc, 5) == (3, style, expected), action
    assert len(marks(word)) == 1
    assert pages(doc) == 6


def test_roman_outside_odd_right_even_left(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.romanOutside")
    assert doc.Sections(doc.Sections.Count).PageSetup.OddAndEvenPagesHeaderFooter
    shown_pages, empty = content_pages(word, doc)
    assert shown_pages == [None, (1, "lowerRoman", "topRight"), (2, "lowerRoman", "topLeft"),
                           (3, "lowerRoman", "topRight"), (4, "lowerRoman", "topLeft"), (5, "lowerRoman", "topRight")]
    assert empty == 1


def test_odd_even_document_mirrors(word, new_doc):
    doc = six_pages(word, new_doc)
    doc.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter = True
    act(word, doc, 2, "page.arabicBottomRight")
    shown_pages, empty = content_pages(word, doc)
    assert shown_pages[1:4] == [
        (1, "arabic", "bottomRight"), (2, "arabic", "bottomLeft"), (3, "arabic", "bottomRight")]
    assert empty == 1
    act(word, doc, 3, "page.arabicTopCenter")          # page 3 = the first numbered page now
    shown_pages, empty = content_pages(word, doc)
    assert shown_pages[1:3] == [(1, "arabic", "topCenter"), (2, "arabic", "topCenter")]
    assert len(marks(word)) == 1


def chapter_doc(word, new_doc):
    """Cover, Kata Pengantar (1 page), BAB I over two pages, BAB II."""
    doc = new_doc(["Sampul", "Kata Pengantar", "x", "Pendahuluan"] + ["isi bab satu yang panjang"] * 45 +
                  ["Tinjauan", "y"])
    setup(word)
    word.Run("SK_SetTestAnswer", True)
    doc.Paragraphs(2).PageBreakBefore = True
    for i in (4, doc.Paragraphs.Count - 1):
        cursor_in_para(doc, i)
        run(word, "heading.1")
    for i in (4, doc.Paragraphs.Count - 1):
        doc.Paragraphs(i).PageBreakBefore = True
    return doc


def page_of(doc, index):
    r = doc.Paragraphs(index).Range
    r.Collapse(1)
    return r.Information(WD_PAGE)


def test_chapter_pattern(word, new_doc):
    doc = chapter_doc(word, new_doc)
    n = doc.Paragraphs.Count
    bab1, bab2 = page_of(doc, 4), page_of(doc, n - 1)
    assert bab2 - bab1 >= 2                                   # BAB I has a second page
    act(word, doc, 2, "page.roman")
    act(word, doc, bab1, "page.arabicChapter")
    assert shown(word, doc, bab1) == (1, "arabic", "bottomCenter")      # chapter first page
    assert shown(word, doc, bab1 + 1) == (2, "arabic", "topRight")      # other pages
    # every BAB in the range opens its own section: BAB II gets the chapter first page position too
    assert shown(word, doc, bab2)[2] == "bottomCenter"
    assert doc.Paragraphs.Count == n
    assert marks(word)[-1] == f"{bab1}|arabic|chapter"


def test_chapter_mark_before_two_babs_in_one_section(word, new_doc):
    doc = chapter_doc(word, new_doc)
    n = doc.Paragraphs.Count
    before = texts(doc)
    bab1, bab2 = page_of(doc, 4), page_of(doc, n - 1)
    pages_before = pages(doc)
    assert doc.Sections.Count == 1
    act(word, doc, 2, "page.arabicChapter")                   # mark on Kata Pengantar, before both BABs
    assert doc.Sections.Count >= 3                            # BAB I and BAB II each start a section
    assert shown(word, doc, bab1)[2] == "bottomCenter"
    assert shown(word, doc, bab2)[2] == "bottomCenter"
    assert shown(word, doc, bab1 + 1)[2] == "topRight"
    assert doc.Paragraphs.Count == n and texts(doc) == before
    assert pages(doc) == pages_before


# ---------------- robustness ----------------

def test_paragraph_straddling_page_start(word, new_doc):
    long = " ".join(["kalimat panjang yang mengalir melewati batas halaman"] * 60)
    doc = new_doc(["Sampul", long, "penutup"])
    setup(word)
    word.Run("SK_SetTestAnswer", True)
    r = doc.Paragraphs(2).Range
    assert r.Characters(1).Information(WD_PAGE) == 1 and r.Characters(r.Characters.Count).Information(WD_PAGE) >= 2
    before = texts(doc)
    act(word, doc, 2, "page.arabicBottom")
    assert texts(doc) == before
    assert break_only_sections(doc) == []
    start = doc.Paragraphs(2).Range
    start.Collapse(1)
    assert start.Information(WD_PAGE) == 2                    # the straddling paragraph opens page 2
    assert shown(word, doc, 2) == (1, "arabic", "bottomCenter")
    assert shown(word, doc, 1) is None


def ctrl_enter_after(doc, index):
    r = doc.Paragraphs(index).Range
    r.Collapse(0)
    r.InsertBreak(7)                                          # wdPageBreak (its own paragraph)


def test_ctrl_enter_document(word, new_doc):
    doc = new_doc(TEXTS)
    setup(word)
    word.Run("SK_SetTestAnswer", True)
    for i in sorted((t - 1 for t in TITLES), reverse=True):
        ctrl_enter_after(doc, i)
    assert pages(doc) == 6
    content = [t for t in texts(doc) if t.strip("\x0c")]
    act(word, doc, 2, "page.roman")
    act(word, doc, 4, "page.arabicBottom")
    assert [t for t in texts(doc) if t.strip("\x0c")] == content
    assert pages(doc) == 6
    assert break_only_sections(doc) == []
    for s in doc.Sections:                    # no Ctrl+Enter left right before a section break
        assert not s.Range.Text[:-1].rstrip("\r").endswith("\x0c"), s.Index
    assert shown(word, doc, 4) == (1, "arabic", "bottomCenter")
    assert shown(word, doc, 3) == (2, "lowerRoman", "bottomCenter")


def test_marks_survive_save_and_reopen(word, new_doc, tmp_path):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.roman")
    act(word, doc, 4, "page.arabicBottom")
    path = str(tmp_path / "marks.docx")
    doc.SaveAs2(path, 16)
    doc.Close(0)
    doc = word.Documents.Open(path)
    try:
        doc.Activate()
        assert marks(word) == ["2|lowerRoman|bottomCenter", "4|arabic|bottomCenter"]
        assert var(doc, "SK_Cover") == "1"
        act(word, doc, 2, "page.arabicTopRight")
        # later mark kept; same style as the mark before it, so the count goes on (2026-11-29)
        assert shown(word, doc, 4) == (3, "arabic", "bottomCenter")
        assert shown(word, doc, 3) == (2, "arabic", "topRight")
    finally:
        doc.Close(0)


def test_toggle_position_changes_governing_mark(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 4, "page.arabicTopRight")
    act(word, doc, 5, "page.togglePosition")
    assert marks(word) == ["4|arabic|bottomCenter"]
    assert shown(word, doc, 4) == (1, "arabic", "bottomCenter")
    assert shown(word, doc, 6) == (3, "arabic", "bottomCenter")


def gen_doc(word, new_doc):
    doc = new_doc(["Sampul", "Kata Pengantar", "x", "Daftar Isi", "y", "Pendahuluan", "a", "Tinjauan", "b",
                   "Daftar Pustaka", "ref"])
    setup(word)
    word.Run("SK_SetTestAnswer", True)
    for i, a in ((2, "title.nonchapter"), (4, "title.nonchapter"), (10, "title.nonchapter"),
                 (6, "heading.1"), (8, "heading.1")):
        cursor_in_para(doc, i)
        run(word, a)
    return doc


def test_never_renumbers_pages_before_the_caret(word, new_doc):
    doc = gen_doc(word, new_doc)
    assert word.Run("SK_PageGen", 1, "kananAtas", True, False)
    n = pages(doc)
    before = [info(word, doc, p) for p in range(1, n + 1)]
    act(word, doc, n, "page.arabicBottomLeft")
    after = [info(word, doc, p) for p in range(1, n + 1)]
    assert after[:-1] == before[:-1]
    assert after[-1][2] == "bottomLeft"


def test_generator_and_reset_remove_marks(word, new_doc):
    doc = gen_doc(word, new_doc)
    act(word, doc, 2, "page.roman")
    assert sk_names(doc)
    assert word.Run("SK_PageGen", 1, "kananAtas", True, False)
    assert sk_names(doc) == [] and marks(word) == []
    act(word, doc, 2, "page.roman")
    assert sk_names(doc)
    word.Run("SK_PageReset")
    assert sk_names(doc) == []


def test_auto_chapter_with_marks(word, new_doc):
    doc = gen_doc(word, new_doc)
    act(word, doc, 2, "page.roman")
    cursor_in_para(doc, 1)
    run(word, "page.autoChapter")
    bab1 = page_of(doc, 6)
    assert shown(word, doc, 2) == (1, "lowerRoman", "bottomCenter")
    assert shown(word, doc, bab1) == (1, "arabic", "bottomCenter")
    assert f"{bab1}|arabic|chapter" in marks(word)


def test_single_page_document_asks_no_cover(word, new_doc):
    doc = new_doc(["a"])
    setup(word)
    word.Run("SK_SetTestAnswer", False)
    try:
        cursor_in_para(doc, 1)
        run(word, "page.arabicBottom")
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert var(doc, "SK_Cover") is None
    assert shown(word, doc, 1) == (1, "arabic", "bottomCenter")


# ---------------- "No. Halaman" form: SK_PageNumApply ----------------

def test_pagenum_apply_happy_path(word, new_doc):
    doc = six_pages(word, new_doc)
    before = texts(doc)
    word.Run("SK_ClearLastMessage")
    assert word.Run("SK_PageNumApply", True, "2|lowerRoman|bottomCenter;4|arabic|topLeft") is True
    assert var(doc, "SK_Cover") == "1"
    assert marks(word) == ["2|lowerRoman|bottomCenter", "4|arabic|topLeft"]
    assert shown(word, doc, 1) is None
    assert shown(word, doc, 2) == (1, "lowerRoman", "bottomCenter")
    assert shown(word, doc, 4) == (1, "arabic", "topLeft")
    assert texts(doc) == before


def test_pagenum_apply_rejects_bad_order_without_change(word, new_doc):
    doc = six_pages(word, new_doc)
    act(word, doc, 2, "page.roman")
    before_marks, before_texts, secs = marks(word), texts(doc), doc.Sections.Count
    word.Run("SK_ClearLastMessage")
    assert word.Run("SK_PageNumApply", True, "4|arabic|bottomCenter;2|lowerRoman|bottomCenter") is False
    assert "berurutan" in word.Run("SK_LastMessage")
    assert word.Run("SK_PageNumApply", False, "9|arabic|bottomCenter") is False       # beyond the page count
    assert word.Run("SK_PageNumApply", False, "") is False
    assert marks(word) == before_marks and texts(doc) == before_texts and doc.Sections.Count == secs


def test_pagenum_apply_removing_a_row_removes_its_mark(word, new_doc):
    doc = six_pages(word, new_doc)
    assert word.Run("SK_PageNumApply", True, "2|lowerRoman|bottomCenter;4|arabic|bottomCenter") is True
    assert len(marks(word)) == 2
    assert word.Run("SK_PageNumApply", True, "4|arabic|bottomCenter") is True
    assert marks(word) == ["4|arabic|bottomCenter"]
    assert shown(word, doc, 2) is None and shown(word, doc, 3) is None
    assert shown(word, doc, 4) == (1, "arabic", "bottomCenter")


def add_table(doc, after_para, rows, cols=3):
    doc.Paragraphs(after_para).Range.InsertParagraphAfter()
    doc.Paragraphs(after_para + 1).PageBreakBefore = False
    t = doc.Tables.Add(doc.Paragraphs(after_para + 1).Range, rows, cols)
    for c in t.Range.Cells:
        c.Range.Text = "isi"
    t.Range.ParagraphFormat.PageBreakBefore = False
    return t


def test_pagenum_apply_refuses_a_table_page_before_any_change(word, new_doc):
    """Final review #1: a row whose page starts inside a table is refused before anything changes
    (it used to be refused only after the later rows had been applied)."""
    doc = new_doc(["Sampul", "Bab satu", "isi", "Bab dua", "isi"])
    setup(word)
    for i in (2, 4):
        doc.Paragraphs(i).PageBreakBefore = True
    t = add_table(doc, 1, 70, 1)                              # runs on from page 1 to page 2
    doc.Repaginate()
    assert doc.Range(t.Range.End - 1, t.Range.End - 1).Information(WD_PAGE) >= 2
    p2 = page_start(doc, 2)
    assert doc.Range(p2, p2).Information(12)                  # wdWithInTable: page 2 starts in it
    bab2 = [k for k in range(1, doc.Paragraphs.Count + 1) if doc.Paragraphs(k).Range.Text.startswith("Bab dua")][0]
    pg = doc.Range(doc.Paragraphs(bab2).Range.Start, doc.Paragraphs(bab2).Range.Start).Information(WD_PAGE)
    before, secs = texts(doc), doc.Sections.Count
    word.Run("SK_ClearLastMessage")
    assert word.Run("SK_PageNumApply", True, f"2|lowerRoman|bottomCenter;{pg}|arabic|bottomCenter") is False
    assert "tabel" in word.Run("SK_LastMessage").lower()
    assert marks(word) == [] and var(doc, "SK_Cover") is None
    assert doc.Sections.Count == secs and texts(doc) == before
    assert all(page_fields(s.Footers(1).Range) + page_fields(s.Headers(1).Range) == 0 for s in doc.Sections)


def test_pagenum_form_keeps_marks_beyond_its_rows(word, new_doc):
    """Final review #4: the form shows five rows; Terapkan must not delete a sixth mark it never showed."""
    doc = new_doc(["Sampul"] + [f"halaman {i}" for i in range(2, 9)])
    setup(word)
    for i in range(2, 9):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 8
    word.Run("SK_SetTestAnswer", True)
    for pg, style in ((2, "lowerRoman"), (3, "upperRoman"), (4, "arabic"), (5, "lowerRoman"), (6, "arabic"),
                      (7, "none")):
        assert word.Run("SK_SetPageNumberFrom", pg, style, "none" if style == "none" else "bottomCenter") == pg
    before = marks(word)
    assert len(before) == 6
    rows = word.Run("SK_FormProbe", "pagenumrows")
    assert word.Run("SK_PageNumApply", True, rows) is True
    assert marks(word) == before
    assert shown(word, doc, 8) is None


def test_outside_mark_keeps_running_header_on_earlier_even_pages(word, new_doc):
    """Final review #5: switching odd/even headers on must not wipe the running header of the pages
    before the caret page (their even header gets a copy of the primary one)."""
    doc = six_pages(word, new_doc)
    doc.Sections(1).Headers(1).Range.Text = "Judul Skripsi"
    act(word, doc, 5, "page.arabicOutside")
    s1 = doc.Sections(1)
    assert s1.PageSetup.OddAndEvenPagesHeaderFooter
    assert "Judul Skripsi" in s1.Headers(3).Range.Text            # pages 2 and 4 keep the text
    assert "Judul Skripsi" in s1.Headers(1).Range.Text
    assert page_fields(s1.Headers(3).Range) + page_fields(s1.Footers(3).Range) == 0
    last = doc.Sections(doc.Sections.Count)
    assert "Judul Skripsi" in last.Headers(3).Range.Text and page_fields(last.Headers(3).Range) == 1


def test_cover_keeps_footer_text_without_the_number(word, new_doc):
    """Final review #6: the cover hides only the number, not the rest of the footer of page 1."""
    doc = six_pages(word, new_doc)
    f = doc.Sections(1).Footers(1).Range
    f.Text = "Universitas Contoh "
    r = doc.Sections(1).Footers(1).Range
    r.Collapse(0)
    r.Move(1, -1)
    doc.Fields.Add(r, PAGE)
    act(word, doc, 4, "page.arabicBottom")                      # cover question answered Yes
    s1 = doc.Sections(1)
    assert s1.PageSetup.DifferentFirstPageHeaderFooter
    assert "Universitas Contoh" in s1.Footers(2).Range.Text
    assert page_fields(s1.Footers(2).Range) == 0
    assert "Universitas Contoh" in s1.Footers(1).Range.Text and page_fields(s1.Footers(1).Range) == 1


def test_toggle_position_keeps_a_chapter_pattern(word, new_doc):
    """Final review #9: the toggle does not turn a chapter (or outside) pattern into one fixed position."""
    doc = chapter_doc(word, new_doc)
    bab1 = page_of(doc, 4)
    act(word, doc, bab1, "page.arabicChapter")
    before = marks(word)
    msg = act(word, doc, bab1 + 1, "page.togglePosition")
    assert marks(word) == before
    assert msg
    assert shown(word, doc, bab1)[2] == "bottomCenter" and shown(word, doc, bab1 + 1)[2] == "topRight"


def _touch_inline_shape_range(word, new_doc, tmp_path):
    """Once anything in this Word session has read an InlineShape.Range (here a picture in another,
    closed document; in the product the EYD extraction does it), Word refuses the second of two
    LinkToPrevious = False on one section inside one macro: run-time error 4605 "there is no previous
    section" (hang-and-bench-report.md). The state lasts for the whole session."""
    from conftest import write_png
    pic = new_doc(["x"])
    pic.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, pic.Range(0, 0))
    assert pic.InlineShapes(1).Range.Start >= 0
    pic.Close(0)


def _two_sections(new_doc):
    doc = new_doc(["Sampul", "isi", "isi", "isi"])
    for i in (2, 3, 4):
        doc.Paragraphs(i).PageBreakBefore = True
    start = doc.Paragraphs(3).Range.Start
    doc.Range(start - 1, start - 1).InsertBreak(2)              # wdSectionBreakNextPage
    return doc


def test_unlink_section_after_an_inline_shape_range(word, new_doc, tmp_path):
    _touch_inline_shape_range(word, new_doc, tmp_path)
    doc = _two_sections(new_doc)
    word.Run("UnlinkSection", doc.Sections(2))
    sec = doc.Sections(2)
    assert [sec.Headers(i).LinkToPrevious for i in (1, 2, 3)] == [False] * 3
    assert [sec.Footers(i).LinkToPrevious for i in (1, 2, 3)] == [False] * 3


def test_page_number_mark_after_an_inline_shape_range(word, new_doc, tmp_path):
    """The test_forms hang (w1 order, after test_bagan): SK_SetPageNumberFrom never returned."""
    _touch_inline_shape_range(word, new_doc, tmp_path)
    doc = new_doc(["Sampul", "isi", "isi", "isi"])
    setup(word)
    for i in (2, 3, 4):
        doc.Paragraphs(i).PageBreakBefore = True
    word.Run("SK_SetTestAnswer", False)
    assert word.Run("SK_SetPageNumberFrom", 3, "arabic", "topRight") == 3
    sec = doc.Sections(2)
    assert not sec.Headers(1).LinkToPrevious and not sec.Footers(1).LinkToPrevious
    assert sec.Headers(1).Range.Fields.Count == 1


# ---------------- chapters at bottom centre, other pages bottom right (owner, UPI, 2026-11-29) ----------------

UPI_TEXTS = ["Sampul", "Kata Pengantar", "isi kata pengantar", "Daftar Isi", "isi daftar isi",
             "Pendahuluan", "isi bab satu", "lanjutan bab satu", "Tinjauan Pustaka", "isi bab dua",
             "lanjutan bab dua"]
# physical pages: 1 cover, 2 kata pengantar, 3 daftar isi, 4-5 BAB I, 6-7 BAB II


def upi_doc(word, new_doc, presets=None):
    doc = new_doc(UPI_TEXTS)
    word.Run("SK_ApplySetup", json.dumps({"base": "kampus-upi", "presets": presets or {}, "overrides": {}}))
    for i, action in ((2, "title.nonchapter"), (4, "title.nonchapter"), (6, "heading.1"), (9, "heading.1")):
        cursor_in_para(doc, i)
        run(word, action)
    for i in (3, 5, 7, 8, 10, 11):
        doc.Paragraphs(i).PageBreakBefore = i in (8, 11)
    for i in (2, 4, 6, 9):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 7
    word.Run("SK_SetTestAnswer", True)
    return doc


def test_rows_of_one_style_continue_the_count(word, new_doc):
    """Owner: a row per BAB page (first page bottom centre, next page bottom right) restarted at 1 on
    every row. Rows of the same style now continue; only the change from Roman to Arabic restarts."""
    doc = upi_doc(word, new_doc)
    rows = "2|lowerRoman|bottomCenter;4|arabic|bottomCenter;5|arabic|bottomRight;6|arabic|bottomCenter"
    assert word.Run("SK_PageNumApply", True, rows) is True
    got = [shown(word, doc, n) for n in range(1, 8)]
    assert got == [None, (1, "lowerRoman", "bottomCenter"), (2, "lowerRoman", "bottomCenter"),
                   (1, "arabic", "bottomCenter"), (2, "arabic", "bottomRight"),
                   (3, "arabic", "bottomCenter"), (4, "arabic", "bottomCenter")]


def test_chapter_pattern_with_bottom_right_preset(word, new_doc):
    """Setup Dokumen "kanan bawah, awal BAB bawah tengah" + Pola BAB: first page of each BAB bottom
    centre, every other body page bottom right, one count through all chapters."""
    doc = upi_doc(word, new_doc, {"pagenum": "kananBawahBab"})
    assert word.Run("SK_PageNumApply", True, "2|lowerRoman|bottomCenter;4|arabic|chapter") is True
    got = [shown(word, doc, n) for n in range(4, 8)]
    assert got == [(1, "arabic", "bottomCenter"), (2, "arabic", "bottomRight"),
                   (3, "arabic", "bottomCenter"), (4, "arabic", "bottomRight")]
    assert shown(word, doc, 2) == (1, "lowerRoman", "bottomCenter")


def test_generator_bottom_right_chapter_layout(word, new_doc):
    doc = upi_doc(word, new_doc)
    assert word.Run("SK_PageGen", 1, "kananBawahBab", False, False) is True
    got = [shown(word, doc, n) for n in range(4, 8)]
    assert got == [(1, "arabic", "bottomCenter"), (2, "arabic", "bottomRight"),
                   (3, "arabic", "bottomCenter"), (4, "arabic", "bottomRight")]


def test_generator_numbers_bibliography_when_chapter_pages_have_none(word, new_doc):
    """UII PAI: no number on a chapter's first page. The generator's "Daftar Pustaka at the bottom" part
    used that same "none" and left the bibliography and every page after it unnumbered."""
    doc = new_doc(["Sampul", "Kata Pengantar", "isi", "Pendahuluan", "isi bab satu", "lanjutan bab satu",
                   "Daftar Pustaka", "rujukan", "rujukan lanjutan"])
    word.Run("SK_ApplySetup", json.dumps({"base": "kampus-uii-pai", "presets": {}, "overrides": {}}))
    for i, action in ((2, "title.nonchapter"), (4, "heading.1"), (7, "title.nonchapter")):
        cursor_in_para(doc, i)
        run(word, action)
    for i in (2, 4, 6, 7, 9):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 6
    word.Run("SK_SetTestAnswer", True)
    assert word.Run("SK_PageGen", 1, "", True, False) is True
    assert shown(word, doc, 3) is None                       # first page of BAB I: none (UII hlm. 9-10)
    assert shown(word, doc, 4)[2] == "bottomRight"
    assert shown(word, doc, 5) == (3, "arabic", "bottomRight")
    assert shown(word, doc, 6) == (4, "arabic", "bottomRight")


# ---------------- double-sided printing with "kanan bawah, awal BAB bawah tengah" (owner, 2026-12-21) ----------------

def upi_duplex_doc(word, new_doc, presets=None):
    """UPI document with a three-page BAB I: cover, Kata Pengantar, Daftar Isi, BAB I (3 pages), BAB II (2)."""
    doc = new_doc(UPI_TEXTS[:8] + ["akhir bab satu"] + UPI_TEXTS[8:])
    word.Run("SK_ApplySetup", json.dumps({"base": "kampus-upi", "presets": presets or {}, "overrides": {}}))
    for i, action in ((2, "title.nonchapter"), (4, "title.nonchapter"), (6, "heading.1"), (10, "heading.1")):
        cursor_in_para(doc, i)
        run(word, action)
    for i in (2, 4, 6, 8, 9, 10, 12):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 8
    word.Run("SK_SetTestAnswer", True)
    return doc


DUPLEX_UPI = [None, (1, "lowerRoman", "bottomCenter"), (2, "lowerRoman", "bottomCenter"),
              (1, "arabic", "bottomCenter"), (2, "arabic", "bottomLeft"), (3, "arabic", "bottomRight"),
              (4, "arabic", "bottomCenter"), (5, "arabic", "bottomRight")]


def test_duplex_generator_bottom_right_chapter_layout(word, new_doc):
    """Generator, layout kananBawahBab, odd/even pages on: a BAB's first page stays bottom centre, odd
    pages bottom right, even pages bottom left; the one empty page Word adds is the back of the cover."""
    doc = upi_duplex_doc(word, new_doc)
    assert word.Run("SK_PageGen", 1, "kananBawahBab", False, True) is True
    shown_pages, empty = content_pages(word, doc)
    assert shown_pages == DUPLEX_UPI
    assert empty == 1
    assert doc.Range(doc.Paragraphs(2).Range.Start, doc.Paragraphs(2).Range.Start).Information(WD_PAGE) == 3


def test_duplex_chapter_marks_with_bottom_right_preset(word, new_doc):
    """No. Halaman per halaman, Pola BAB row, Setup preset kananBawahBab, document already odd/even."""
    doc = upi_duplex_doc(word, new_doc, {"pagenum": "kananBawahBab"})
    doc.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter = True
    assert word.Run("SK_PageNumApply", True, "2|lowerRoman|bottomCenter;4|arabic|chapter") is True
    shown_pages, empty = content_pages(word, doc)
    assert shown_pages == DUPLEX_UPI
    assert empty == 1


def test_mirror_preset_keeps_campus_margins(word, new_doc):
    """Margin "cermin" with UPI replaced the campus margins by 2.5/2.5/3/2.5 cm. It now only mirrors:
    UPI's left margin (4 cm) becomes the inside one, the right (3 cm) the outside one."""
    doc = upi_duplex_doc(word, new_doc, {"pagenum": "kananBawahBab", "margin": "cermin"})
    ps = doc.Sections(1).PageSetup
    assert ps.MirrorMargins
    assert [round(x / 28.3465, 1) for x in (ps.TopMargin, ps.BottomMargin, ps.LeftMargin, ps.RightMargin)] == \
        [4.0, 3.0, 4.0, 3.0]
    assert word.Run("SK_PageGen", 1, "kananBawahBab", False, True) is True
    assert content_pages(word, doc)[0] == DUPLEX_UPI
    assert doc.Sections(doc.Sections.Count).PageSetup.MirrorMargins
