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
        assert shown(word, doc, 4) == (1, "arabic", "bottomCenter")        # later mark kept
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
