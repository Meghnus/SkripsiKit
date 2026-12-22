"""Round 3 / task 6: landscape pages (page.landscape / page.portrait, hook SK_Landscape).

Convention: the TOP of a landscape page faces the binding (portrait LEFT edge). Its page number is a
rotated text box in the section's header story that sits at the same physical spot and reads in the
same direction as the portrait number once the book is bound; the PDF tests check exactly that."""
import json

import pytest

from conftest import cm, run

PAGE = 33                 # wdFieldPage
WD_ADJ_PAGE = 1           # wdActiveEndAdjustedPageNumber: the DISPLAYED number
WD_PAGE = 3               # wdActiveEndPageNumber: the physical page
PORTRAIT, LANDSCAPE = 0, 1
BOX = "SK_LPN|"

TEXTS = ["Halaman satu", "Halaman dua", "Tabel 3.1 Data yang lebar", "Halaman empat", "Halaman lima"]


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def pages(doc):
    doc.Repaginate()
    return doc.ComputeStatistics(2)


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


def sec_of_page(doc, n):
    p = page_start(doc, n)
    return doc.Range(p, p).Sections(1)


def goto_page(word, doc, n):
    doc.Repaginate()
    p = page_start(doc, n)
    doc.Range(p, p).Select()
    word.Selection.Collapse(1)
    assert word.Selection.Information(WD_PAGE) == n


def geometry(doc, n):
    ps = sec_of_page(doc, n).PageSetup
    return (ps.Orientation, round(ps.PageWidth), round(ps.PageHeight), round(ps.TopMargin),
            round(ps.RightMargin), round(ps.BottomMargin), round(ps.LeftMargin))


def rotated(g):
    """Portrait geometry -> the landscape one: top faces the binding (portrait left)."""
    _, w, h, top, right, bottom, left = g
    return (LANDSCAPE, h, w, left, top, right, bottom)


def numbers(doc):
    doc.Repaginate()
    return [doc.Range(page_start(doc, n), page_start(doc, n)).Information(WD_ADJ_PAGE)
            for n in range(1, pages(doc) + 1)]


def page_fields(r):
    return sum(1 for f in r.Fields if f.Type == PAGE)


def plain_fields(sec):
    return sum(page_fields(sec.Headers(i).Range) + page_fields(sec.Footers(i).Range) for i in (1, 2, 3))


def boxes(sec, hf=1):
    """Positions of the landscape number boxes anchored in header hf of sec."""
    sr = sec.Headers(hf).Range.ShapeRange
    out = []
    for i in range(1, sr.Count + 1):
        shp = sr.Item(i)
        if shp.AlternativeText.startswith(BOX):
            tr = shp.TextFrame.TextRange
            assert any(f.Type == PAGE for f in tr.Fields), "box without PAGE field"
            out.append(shp.AlternativeText[len(BOX):])
    return out


def all_boxes(doc):
    return {s.Index: [b for hf in (1, 2, 3) for b in boxes(s, hf)] for s in doc.Sections}


def texts(doc):
    out = []
    for i in range(1, doc.Paragraphs.Count + 1):
        t = doc.Paragraphs(i).Range.Text.rstrip("\r\x0c\x07")
        if t:
            out.append(t)
    return out


def add_table(doc, after_para, rows, cols=3):
    doc.Paragraphs(after_para).Range.InsertParagraphAfter()
    doc.Paragraphs(after_para + 1).PageBreakBefore = False
    t = doc.Tables.Add(doc.Paragraphs(after_para + 1).Range, rows, cols)
    for c in t.Range.Cells:
        c.Range.Text = "isi"
    t.Range.ParagraphFormat.PageBreakBefore = False
    return t


def five_pages(word, new_doc, position="bottomCenter"):
    """5 pages; page 3 holds a caption and a table; numbers 1..5 from page 1 (no cover)."""
    doc = new_doc(TEXTS)
    setup(word)
    for i in (2, 3, 4, 5):
        doc.Paragraphs(i).PageBreakBefore = True
    add_table(doc, 3, 3)
    assert pages(doc) == 5
    word.Run("SK_SetTestAnswer", False)                 # page 1 is not a cover
    assert word.Run("SK_SetPageNumberFrom", 1, "arabic", position) == 1
    word.Run("SK_SetTestAnswer", True)
    return doc


def landscape(word, pages_text, to_landscape=True):
    ok = word.Run("SK_Landscape", pages_text, to_landscape)
    return ok, word.Run("SK_LastMessage")


# ---------------- only the chosen pages ----------------

def test_only_chosen_page_turns_landscape(word, new_doc):
    doc = five_pages(word, new_doc)
    before = [geometry(doc, n) for n in range(1, 6)]
    text_before = texts(doc)
    ok, msg = landscape(word, "3")
    assert ok, msg
    assert "landscape" in msg.lower()
    assert pages(doc) == 5                               # no blank page
    assert texts(doc) == text_before                     # no text change
    after = [geometry(doc, n) for n in range(1, 6)]
    assert after[2] == rotated(before[2])
    for n in (0, 1, 3, 4):
        assert after[n] == before[n], n + 1
    assert numbers(doc) == [1, 2, 3, 4, 5]               # numbering continues, no restart
    land = sec_of_page(doc, 3)
    assert boxes(land) == ["bottomCenter"]
    assert plain_fields(land) == 0
    for n in (2, 4):
        sec = sec_of_page(doc, n)
        assert all_boxes(doc)[sec.Index] == []
        assert page_fields(sec.Footers(1).Range) == 1
    assert len(word.Run("SK_PageMarks").split(";")) == 1    # the new breaks are not marks


def test_message_names_every_page_the_landscape_content_takes(word, new_doc):
    """A full portrait page laid across a landscape page needs two pages: the message names both
    (it said "page 2 is now landscape; other pages are unchanged")."""
    doc = five_pages(word, new_doc)
    r = doc.Paragraphs(2).Range
    r.MoveEnd(1, -1)
    def fill(lines):
        r.Text = "\r".join(["baris"] * lines)
        r.ParagraphFormat.PageBreakBefore = False        # the new paragraphs inherit page 2's break
        r.Paragraphs(1).PageBreakBefore = True

    n = 10                                               # short lines: a landscape page holds fewer of them
    while True:                                          # page 2 as full as it gets on one portrait page
        fill(n + 2)
        if pages(doc) > 5:
            break
        n += 2
    fill(n)
    assert pages(doc) == 5
    ok, msg = landscape(word, "2")
    assert ok, msg
    assert pages(doc) == 6
    assert msg.startswith("Halaman 2-3 sekarang landscape.")


def test_several_ranges_each_become_landscape(word, new_doc):
    doc = five_pages(word, new_doc)
    before = [geometry(doc, n) for n in range(1, 6)]
    ok, msg = landscape(word, "2, 4-5")
    assert ok, msg
    assert pages(doc) == 5
    after = [geometry(doc, n) for n in range(1, 6)]
    assert after[0] == before[0] and after[2] == before[2]
    for n in (1, 3, 4):
        assert after[n] == rotated(before[n]), n + 1
    assert sec_of_page(doc, 4).Index == sec_of_page(doc, 5).Index     # 4-5 is one section
    assert numbers(doc) == [1, 2, 3, 4, 5]


@pytest.mark.parametrize("text", ["", "0", "6", "4-3", "3,3", "2-3, 3", "x", "3-", "3 4"])
def test_invalid_page_input_changes_nothing(word, new_doc, text):
    doc = five_pages(word, new_doc)
    n_sec = doc.Sections.Count
    ok, msg = landscape(word, text)
    assert not ok
    assert msg
    assert doc.Sections.Count == n_sec
    assert all(geometry(doc, n)[0] == PORTRAIT for n in range(1, 6))


# ---------------- page.portrait ----------------

def test_portrait_restores_orientation_margins_and_plain_number(word, new_doc, tmp_path):
    doc = five_pages(word, new_doc)
    before = [geometry(doc, n) for n in range(1, 6)]
    assert landscape(word, "3")[0]
    path = tmp_path / "ls.docx"
    doc.SaveAs2(str(path))
    doc.Close(0)
    doc = word.Documents.Open(str(path))
    doc.Activate()
    try:
        ok, msg = landscape(word, "3", False)
        assert ok, msg
        assert "portrait" in msg.lower()
        assert [geometry(doc, n) for n in range(1, 6)] == before
        assert all(not b for b in all_boxes(doc).values())
        assert page_fields(sec_of_page(doc, 3).Footers(1).Range) == 1
        assert numbers(doc) == [1, 2, 3, 4, 5]
        assert not [b.Name for b in doc.Bookmarks if b.Name.startswith("SK_LS_")]
        assert not [v.Name for v in doc.Variables if v.Name.startswith("SK_LS_")]
    finally:
        doc.Close(0)


def test_portrait_on_a_portrait_page_changes_nothing(word, new_doc):
    doc = five_pages(word, new_doc)
    n_sec = doc.Sections.Count
    ok, msg = landscape(word, "2", False)
    assert not ok and msg
    assert doc.Sections.Count == n_sec


def test_ribbon_actions_use_the_caret_page(word, new_doc):
    doc = five_pages(word, new_doc)
    goto_page(word, doc, 3)
    msg = run(word, "page.landscape")
    assert "landscape" in msg.lower()
    assert geometry(doc, 3)[0] == LANDSCAPE
    assert geometry(doc, 2)[0] == geometry(doc, 4)[0] == PORTRAIT
    goto_page(word, doc, 3)
    msg = run(word, "page.portrait")
    assert "portrait" in msg.lower()
    assert all(geometry(doc, n)[0] == PORTRAIT for n in range(1, 6))


# ---------------- the page-number engine keeps the boxes ----------------

def test_recompute_and_marks_keep_the_box(word, new_doc):
    doc = five_pages(word, new_doc)
    assert landscape(word, "3")[0]
    word.Run("SK_RecomputePageNumbers")
    land = sec_of_page(doc, 3)
    assert boxes(land) == ["bottomCenter"] and plain_fields(land) == 0
    # a new mark on page 2 with another position: the landscape box follows it
    assert word.Run("SK_SetPageNumberFrom", 2, "arabic", "topRight") == 2
    land = sec_of_page(doc, 3)
    assert boxes(land) == ["topRight"] and plain_fields(land) == 0
    assert numbers(doc)[1:] == [2, 3, 4, 5]          # same style as the page-1 mark: the count goes on
    # no number from page 1 on: the box goes too
    assert word.Run("SK_SetPageNumberFrom", 1, "none", "none") == 1
    assert word.Run("SK_SetPageNumberFrom", 2, "none", "none") == 2
    assert all(not b for b in all_boxes(doc).values())
    assert sum(plain_fields(s) for s in doc.Sections) == 0
    assert geometry(doc, 3)[0] == LANDSCAPE


def test_toggle_position_moves_the_box(word, new_doc):
    doc = five_pages(word, new_doc)
    assert landscape(word, "3")[0]
    goto_page(word, doc, 3)
    run(word, "page.togglePosition")
    assert boxes(sec_of_page(doc, 3)) == ["topRight"]
    assert page_fields(sec_of_page(doc, 2).Headers(1).Range) == 1


GEN = ["Sampul", "Kata Pengantar", "x", "Pendahuluan", "a", "Tabel lebar", "b", "Tinjauan", "c"]


def gen_doc(word, new_doc):
    doc = new_doc(GEN)
    setup(word)
    from conftest import cursor_in_para
    for i, a in ((2, "title.nonchapter"), (4, "heading.1"), (8, "heading.1")):
        cursor_in_para(doc, i)
        run(word, a)
    for t in ("Tabel lebar", "b"):
        i = [k for k in range(1, doc.Paragraphs.Count + 1)
             if doc.Paragraphs(k).Range.Text.rstrip("\r") == t][0]
        doc.Paragraphs(i).PageBreakBefore = True
    return doc


def page_of_text(doc, t):
    for k in range(1, doc.Paragraphs.Count + 1):
        r = doc.Paragraphs(k).Range
        if r.Text.rstrip("\r\x0c") == t:
            return doc.Range(r.Start, r.Start).Information(WD_PAGE)
    raise AssertionError(t)


def test_generator_autochapter_and_reset_keep_landscape_numbers_consistent(word, new_doc):
    doc = gen_doc(word, new_doc)
    assert word.Run("SK_PageGen", 1, "kananAtas", False, False)
    pg = page_of_text(doc, "Tabel lebar")
    assert landscape(word, str(pg))[0]
    land = sec_of_page(doc, pg)
    assert boxes(land) == ["topRight"] and plain_fields(land) == 0
    nums = numbers(doc)
    assert nums[pg - 1] == nums[pg - 2] + 1 and nums[pg] == nums[pg - 1] + 1
    # the generator again: the landscape section keeps a box, never a plain number
    assert word.Run("SK_PageGen", 1, "kananAtas", False, False)
    land = sec_of_page(doc, pg)
    assert geometry(doc, pg)[0] == LANDSCAPE
    assert boxes(land) == ["topRight"] and plain_fields(land) == 0
    assert numbers(doc) == nums
    from conftest import cursor_in_para
    cursor_in_para(doc, 4)
    run(word, "page.autoChapter")
    land = sec_of_page(doc, pg)
    assert boxes(land) == ["topRight"] and plain_fields(land) == 0
    word.Run("SK_PageReset")
    assert all(not b for b in all_boxes(doc).values())
    assert geometry(doc, pg)[0] == LANDSCAPE


def test_setup_again_keeps_the_landscape_page(word, new_doc):
    doc = five_pages(word, new_doc)
    before = [geometry(doc, n) for n in range(1, 6)]
    assert landscape(word, "3")[0]
    setup(word)
    after = [geometry(doc, n) for n in range(1, 6)]
    assert after[2] == rotated(before[2])
    assert [after[n] for n in (0, 1, 3, 4)] == [before[n] for n in (0, 1, 3, 4)]
    assert boxes(sec_of_page(doc, 3)) == ["bottomCenter"]


# ---------------- tables at the page boundary ----------------

def test_page_starting_with_a_table(word, new_doc):
    doc = new_doc(["Halaman satu", "Halaman dua", "Halaman empat"])
    setup(word)
    doc.Paragraphs(2).PageBreakBefore = True
    doc.Paragraphs(3).PageBreakBefore = True
    t = add_table(doc, 2, 3)
    t.Rows(1).Range.ParagraphFormat.PageBreakBefore = True     # the table starts page 3
    assert pages(doc) == 4
    word.Run("SK_SetTestAnswer", False)
    word.Run("SK_SetPageNumberFrom", 1, "arabic", "bottomCenter")
    text_before = texts(doc)
    ok, msg = landscape(word, "3")
    assert ok, msg
    assert pages(doc) == 4
    assert texts(doc) == text_before
    assert geometry(doc, 3)[0] == LANDSCAPE
    assert geometry(doc, 2)[0] == geometry(doc, 4)[0] == PORTRAIT
    assert doc.Tables(1).Range.Sections(1).PageSetup.Orientation == LANDSCAPE
    assert numbers(doc) == [1, 2, 3, 4]


def test_table_running_on_to_the_next_page_is_refused(word, new_doc):
    doc = new_doc(TEXTS)
    setup(word)
    for i in (2, 3, 4, 5):
        doc.Paragraphs(i).PageBreakBefore = True
    add_table(doc, 3, 45)                                 # page 3 table runs on to page 4
    n = pages(doc)
    assert n == 6
    n_sec = doc.Sections.Count
    ok, msg = landscape(word, "3")
    assert not ok
    assert "tabel" in msg.lower() and "3-4" in msg
    assert doc.Sections.Count == n_sec
    ok, msg = landscape(word, "3-4")
    assert ok, msg
    assert geometry(doc, 3)[0] == LANDSCAPE


# ---------------- placement and reading direction, checked on the PDF ----------------

def pdf_numbers(doc, path):
    """{page: (number, bbox in portrait coordinates, reading direction in portrait coordinates)} of
    the line that holds only digits (the page number)."""
    fitz = pytest.importorskip("fitz")
    doc.ExportAsFixedFormat(str(path), 17)
    out = {}
    with fitz.open(str(path)) as pdf:
        for i, pg in enumerate(pdf, start=1):
            w, h = pg.rect.width, pg.rect.height
            for b in pg.get_text("dict")["blocks"]:
                for line in b.get("lines", []):
                    t = "".join(s["text"] for s in line["spans"]).strip()
                    if not t.isdigit():
                        continue
                    x0, y0, x1, y1 = line["bbox"]
                    dx, dy = line["dir"]
                    if w > h:      # landscape: portrait x = landscape y, portrait y = width - landscape x
                        box = (y0, w - x1, y1, w - x0)
                        d = (round(dy), round(-dx))
                    else:
                        box = (x0, y0, x1, y1)
                        d = (round(dx), round(dy))
                    out[i] = (int(t), box, d)
    return out


def centre(b):
    return ((b[0] + b[2]) / 2, (b[1] + b[3]) / 2)


def close(a, b, tol=6):
    (ax, ay), (bx, by) = centre(a), centre(b)
    return abs(ax - bx) <= tol and abs(ay - by) <= tol


@pytest.mark.parametrize("position", ["bottomCenter", "topRight", "bottomLeft"])
def test_number_sits_and_reads_like_the_portrait_number_once_bound(word, new_doc, tmp_path, position):
    doc = five_pages(word, new_doc, position)
    assert landscape(word, "3")[0]
    nums = pdf_numbers(doc, tmp_path / "ls.pdf")
    assert [nums[n][0] for n in range(1, 6)] == [1, 2, 3, 4, 5]
    for n in range(1, 6):
        assert nums[n][2] == (1, 0), (n, nums[n])        # reads left to right in portrait view
    assert close(nums[3][1], nums[2][1]), (nums[3], nums[2])
    assert close(nums[3][1], nums[4][1]), (nums[3], nums[4])


def test_odd_even_document_keeps_the_mirror(word, new_doc, tmp_path):
    doc = new_doc(TEXTS + ["Halaman enam"])
    setup(word)
    for i in (2, 3, 4, 5, 6):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 6
    word.Run("SK_SetTestAnswer", False)
    assert word.Run("SK_SetPageNumberFrom", 1, "arabic", "outside") == 1
    assert landscape(word, "2-3")[0]
    land = sec_of_page(doc, 2)
    assert land.Index == sec_of_page(doc, 3).Index
    assert boxes(land, 1) == ["topRight"] and boxes(land, 3) == ["topLeft"]
    assert plain_fields(land) == 0
    nums = pdf_numbers(doc, tmp_path / "oe.pdf")
    assert [nums[n][0] for n in range(1, 7)] == [1, 2, 3, 4, 5, 6]
    assert close(nums[2][1], nums[4][1]), (nums[2], nums[4])     # even: outside = left
    assert close(nums[3][1], nums[5][1]), (nums[3], nums[5])     # odd: outside = right
    assert not close(nums[4][1], nums[5][1])
    assert nums[2][2] == nums[3][2] == (1, 0)


# ---------------- final review #7, #11 ----------------

def test_hand_made_landscape_section_after_ours_is_left_alone(word, new_doc):
    """A landscape section the user made with Word's Layout tab right after ours keeps a plain number
    (it is not a piece split off ours: its margins are Word's, not our rotation)."""
    doc = five_pages(word, new_doc)
    assert landscape(word, "3")[0]
    assert word.Run("SK_SetPageNumberFrom", 5, "arabic", "bottomCenter") == 5   # page 4: its own section
    own = sec_of_page(doc, 4)
    assert own.Index == sec_of_page(doc, 3).Index + 1
    own.PageSetup.Orientation = LANDSCAPE                  # turned by hand, Word's own margin swap
    # Word 16.0.20625 swaps the margins the same way our rotation does, so with umum's 4-3-4-3 margins a
    # hand-turned section looks exactly like a split piece (treated as ours). Older builds swapped them the
    # other way; set that geometry so the rule "only our exact rotated setup counts" is tested on any build.
    own.PageSetup.LeftMargin, own.PageSetup.RightMargin = cm(4), cm(3)
    word.Run("SK_RecomputePageNumbers")
    own = sec_of_page(doc, 4)
    assert all_boxes(doc)[own.Index] == []
    assert plain_fields(own) >= 1
    assert boxes(sec_of_page(doc, 3)) == ["bottomCenter"]


def test_caret_in_a_footnote_uses_its_page(word, new_doc):
    doc = five_pages(word, new_doc)
    k = [i for i in range(1, doc.Paragraphs.Count + 1) if doc.Paragraphs(i).Range.Text.startswith("Halaman empat")][0]
    r = doc.Paragraphs(k).Range
    r.Collapse(0)
    r.Move(1, -1)
    fn = doc.Footnotes.Add(r)
    fn.Range.Text = "catatan"
    assert doc.Range(r.Start, r.Start).Information(WD_PAGE) == 4
    fn.Range.Select()
    word.Selection.Collapse(1)
    run(word, "page.landscape")
    assert geometry(doc, 4)[0] == LANDSCAPE
    assert all(geometry(doc, n)[0] == PORTRAIT for n in (1, 2, 3, 5))


def test_mirror_margins_even_page_number_sits_like_the_portrait_one(word, new_doc, tmp_path):
    """Final review #3: with mirror margins (preset cermin) an even page's text column is mirrored, so
    the even-page number box of a landscape page follows the mirrored column."""
    doc = new_doc(TEXTS + ["Halaman enam"])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"margin": "cermin"}, "overrides": {}}))
    assert doc.Sections(1).PageSetup.MirrorMargins
    for i in (2, 3, 4, 5, 6):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 6
    word.Run("SK_SetTestAnswer", False)
    assert word.Run("SK_SetPageNumberFrom", 1, "arabic", "outside") == 1
    assert landscape(word, "2-3")[0]
    nums = pdf_numbers(doc, tmp_path / "mirror.pdf")
    assert [nums[n][0] for n in range(1, 7)] == [1, 2, 3, 4, 5, 6]
    assert close(nums[2][1], nums[4][1]), (nums[2], nums[4])     # even pages
    assert close(nums[3][1], nums[5][1]), (nums[3], nums[5])     # odd pages


@pytest.mark.parametrize("base, odd, even", [("kampus-ipb", "topRight", "topLeft"),
                                             ("kampus-binus", "topRight", "topLeft"),
                                             ("umum", "bottomRight", "bottomLeft")])
def test_outer_profile_numbers_landscape_pages_on_the_outer_side(word, new_doc, tmp_path, base, odd, even):
    """A profile position "outside" / "outsideBottom": the landscape pages of a chapter carry the odd and the
    even number where the portrait pages have them (mirror margins included), also after a second run."""
    from conftest import cursor_in_para
    doc = new_doc(["Pendahuluan"] + TEXTS[1:] + ["Halaman enam"])
    over = {"pageNumbers": {"body": {"position": "outsideBottom"}}} if base == "umum" else {}      # no campus asks for it
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": {}, "overrides": over}))
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    for i in (2, 3, 4, 5, 6):
        doc.Paragraphs(i).PageBreakBefore = True
    assert pages(doc) == 6
    run(word, "page.autoChapter")
    assert landscape(word, "2-3")[0]
    for again in (False, True):
        if again:
            cursor_in_para(doc, 1)
            run(word, "page.autoChapter")
        land = sec_of_page(doc, 2)
        assert boxes(land, 1) == [odd] and boxes(land, 3) == [even]
        assert plain_fields(land) == 0
        nums = pdf_numbers(doc, tmp_path / f"{base}-{again}.pdf")
        assert [nums[n][0] for n in range(2, 7)] == [2, 3, 4, 5, 6]
        assert close(nums[2][1], nums[4][1]), (nums[2], nums[4])
        assert close(nums[3][1], nums[5][1]), (nums[3], nums[5])
        assert not close(nums[4][1], nums[5][1])


def test_auto_chapter_turns_an_existing_landscape_page_to_the_outer_side(word, new_doc):
    """Numbered one-sided first, landscape page made, then the campus profile chosen: the landscape page
    inside the chapter gets its even number on the outer side too."""
    from conftest import cursor_in_para
    doc = new_doc(["Pendahuluan"] + TEXTS[1:] + ["Halaman enam"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    for i in (2, 3, 4, 5, 6):
        doc.Paragraphs(i).PageBreakBefore = True
    run(word, "page.autoChapter")
    assert landscape(word, "2-3")[0]
    assert boxes(sec_of_page(doc, 2), 1) == ["topRight"]
    word.Run("SK_ApplySetup", json.dumps({"base": "kampus-ipb", "presets": {}, "overrides": {}}))
    cursor_in_para(doc, 1)
    run(word, "page.autoChapter")
    land = sec_of_page(doc, 2)
    assert boxes(land, 1) == ["topRight"] and boxes(land, 3) == ["topLeft"]


def test_ipb_even_page_number_is_three_cm_from_the_outer_edge(word, new_doc, tmp_path):
    """IPB (revision of 4 September 2020, hlm. 138 butir 3): "batas kanan atau kiri 3 cm" on both sides."""
    doc = new_doc(["Halaman satu", "Halaman dua"])
    word.Run("SK_ApplySetup", json.dumps({"base": "kampus-ipb", "presets": {}, "overrides": {}}))
    doc.Paragraphs(2).PageBreakBefore = True
    word.Run("SK_SetTestAnswer", False)
    assert word.Run("SK_SetPageNumberFrom", 1, "arabic", "chapter") == 1
    fitz = pytest.importorskip("fitz")
    doc.ExportAsFixedFormat(str(tmp_path / "ipb.pdf"), 17)
    width = doc.Sections(1).PageSetup.PageWidth
    with fitz.open(str(tmp_path / "ipb.pdf")) as pdf:               # words: the line box also holds Word's trailing space
        box = [[w for w in pg.get_text("words") if w[4] == str(n)][0] for n, pg in enumerate(pdf, start=1)]
    assert abs(width - box[0][2] - cm(3)) < 2                       # odd: right end 3 cm from the right edge
    assert abs(box[1][0] - cm(3)) < 2                               # even: left end 3 cm from the left edge
