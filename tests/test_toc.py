import json

from conftest import cursor_in_para, para_text, run


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def build(word, new_doc):
    doc = new_doc(["", "Kata Pengantar", "x", "Pendahuluan", "Latar", "Sub"])
    setup(word)
    for i, a in [(2, "title.nonchapter"), (4, "heading.1"), (5, "heading.2"), (6, "heading.3")]:
        cursor_in_para(doc, i)
        run(word, a)
    return doc


def test_toc_contents(word, new_doc):
    doc = build(word, new_doc)
    word.Run("SK_SetSetting", "tocDepth", 3)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    body = doc.TablesOfContents(1).Range.Text
    assert "Kata Pengantar" in body
    assert "BAB I Pendahuluan" in body
    lines = [l.strip() for l in body.split("\r")]
    assert any(l.startswith("BAB I Pendahuluan") for l in lines)
    assert any(l.startswith("1.1") and "Latar" in l for l in lines)
    assert "Sub" in body
    assert "\x0b" not in body


def test_toc_depth_setting(word, new_doc):
    doc = build(word, new_doc)
    word.Run("SK_SetSetting", "tocDepth", 2)
    try:
        cursor_in_para(doc, 1)
        run(word, "toc.insert")
        assert "Sub" not in doc.TablesOfContents(1).Range.Text
    finally:
        word.Run("SK_SetSetting", "tocDepth", 3)


def test_toc_t_switch_uses_list_separator(word):
    sep = word.International(17)
    code = word.Run("SK_TocCode", 3)
    assert f'\\t "SK Judul Non-Bab{sep}1"' in code
    assert '\\o "1-3"' in code


def test_update_fields_renumbers_captions(word, new_doc):
    doc = new_doc(["Bab", "Struktur"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    doc.Paragraphs(1).Range.InsertParagraphBefore()
    doc.Paragraphs(1).Range.InsertBefore("Bab Baru")
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    run(word, "fields.update")
    assert para_text(doc, 3).startswith("Gambar 2.1")


def test_numbering_update_relinks(word, new_doc):
    doc = new_doc(["Bab", "Latar"])
    setup(word)
    for i, a in [(1, "heading.1"), (2, "heading.2")]:
        cursor_in_para(doc, i)
        run(word, a)
    doc.Paragraphs(2).Range.ListFormat.RemoveNumbers()
    cursor_in_para(doc, 2)
    run(word, "numbering.update")
    run(word, "heading.2")
    assert doc.Paragraphs(2).Range.ListFormat.ListString == "1.1"


def test_toc_insert_twice_single_toc(word, new_doc):
    doc = build(word, new_doc)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    cursor_in_para(doc, 1)
    msg = run(word, "toc.insert")
    assert doc.TablesOfContents.Count == 1
    assert "sudah ada" in msg
    run(word, "caption.figure")  # caption list must not count as a TOC
    assert doc.TablesOfContents.Count == 1


def test_toc_mid_text_keeps_surroundings(word, new_doc):
    doc = new_doc(["Awal sisa teks", "Bab"])
    setup(word)
    cursor_in_para(doc, 2)
    run(word, "heading.1")
    r = doc.Paragraphs(1).Range
    r.SetRange(r.Start + 4, r.Start + 4)
    r.Select()
    run(word, "toc.insert")
    assert doc.TablesOfContents.Count == 1
    texts = [doc.Paragraphs(i).Range.Text for i in range(1, doc.Paragraphs.Count + 1)]
    assert any(t.strip() == "Awal" for t in texts)
    assert any(t.strip() == "sisa teks" for t in texts)


def test_toc_refused_in_table(word, new_doc):
    doc = new_doc(["Bab"])
    setup(word)
    t = doc.Tables.Add(doc.Paragraphs(1).Range, 1, 1)
    t.Cell(1, 1).Range.Select()
    msg = run(word, "toc.insert")
    assert doc.TablesOfContents.Count == 0
    assert "tabel" in msg


def test_toc_reflects_renumbered_chapter(word, new_doc):
    doc = build(word, new_doc)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    n = doc.Paragraphs.Count
    last = doc.Paragraphs(n).Range
    last.InsertParagraphAfter()
    doc.Paragraphs(doc.Paragraphs.Count).Range.InsertBefore("Bab Dua")
    cursor_in_para(doc, doc.Paragraphs.Count)
    run(word, "heading.1")
    run(word, "fields.update")
    body = doc.TablesOfContents(1).Range.Text
    assert "BAB II Bab Dua" in body


def test_update_fields_skips_locked_and_reports(word, new_doc):
    doc = new_doc(["Bab", "Struktur"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    doc.Fields.Add(doc.Paragraphs(2).Range, -1, "DATE", False).Locked = True
    msg = run(word, "fields.update")
    assert "terkunci" in msg



# ---------------- final fix wave: field whitelist (I6), APA lists (M4), chapter SEQ repair (M6) ----------------

WD_FIELD_EMPTY = -1


def _field_path(p):
    return str(p).replace("\\", "\\\\")


def _linked_doc(word, new_doc, tmp_path):
    """A thesis with a pasted web picture (INCLUDEPICTURE) and an included text (INCLUDETEXT)."""
    from conftest import write_png
    png = write_png(tmp_path)
    src = tmp_path / "sumber.docx"
    other = word.Documents.Add()
    other.Content.Text = "teks sumber asli"
    other.SaveAs2(str(src), 16)
    other.Close(0)
    doc = new_doc(["Bab", "Struktur", "gambar", "teks"])
    doc.Activate()
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    r = doc.Paragraphs(3).Range
    r.Collapse(1)
    pic = doc.Fields.Add(r, WD_FIELD_EMPTY, f'INCLUDEPICTURE "{_field_path(png)}"', False)
    pic.Update()
    r = doc.Paragraphs(4).Range
    r.Collapse(1)
    inc = doc.Fields.Add(r, WD_FIELD_EMPTY, f'INCLUDETEXT "{_field_path(src)}"', False)
    inc.Update()
    assert pic.Result.InlineShapes.Count == 1
    assert "teks sumber asli" in inc.Result.Text
    png.unlink()                                  # the sources disappear (web page gone, file moved)
    src.unlink()
    return doc, pic, inc


def _check_linked(pic, inc):
    assert pic.Result.InlineShapes.Count == 1
    assert "teks sumber asli" in inc.Result.Text
    assert "Error" not in pic.Result.Text and "Error" not in inc.Result.Text


def test_update_all_keeps_linked_results(word, new_doc, tmp_path):
    doc, pic, inc = _linked_doc(word, new_doc, tmp_path)
    cursor_in_para(doc, 1)
    run(word, "fields.update")
    _check_linked(pic, inc)
    assert para_text(doc, 2).startswith("Gambar 1.1")          # SkripsiKit's own fields still update


def test_export_pdf_keeps_linked_results(word, new_doc, tmp_path):
    doc, pic, inc = _linked_doc(word, new_doc, tmp_path)
    word.Run("SK_SetSetting", "exportDir", str(tmp_path / "pdf"))
    try:
        cursor_in_para(doc, 1)
        assert "PDF tersimpan" in run(word, "export.pdf")
    finally:
        word.Run("SK_SetSetting", "exportDir", "")
    _check_linked(pic, inc)


def test_field_whitelist(word):
    ok = {12: "SEQ", 33: "PAGE", 26: "NUMPAGES", 66: "SECTIONPAGES", 3: "REF", 37: "PAGEREF", 10: "STYLEREF",
          72: "NOTEREF", 96: "CITATION", 97: "BIBLIOGRAPHY"}
    never = {67: "INCLUDEPICTURE", 68: "INCLUDETEXT", 56: "LINK", 45: "DDE", 46: "DDEAUTO", 81: "ADDIN",
             39: "FILLIN", 38: "ASK", 59: "MERGEFIELD", 31: "DATE"}
    for t, name in ok.items():
        assert word.Run("SK_UpdatableField", t), name
    for t, name in never.items():
        assert not word.Run("SK_UpdatableField", t), name


def test_update_all_refreshes_noteref(word, new_doc):
    """m2: a NOTEREF cross-reference to a footnote follows the footnote's new number."""
    doc = new_doc(["Pendahuluan", "kalimat satu", "kalimat dua", "lihat catatan"])
    r = doc.Paragraphs(3).Range
    r.MoveEnd(1, -1)
    r.Collapse(0)
    fn = doc.Footnotes.Add(r)
    fn.Range.Text = "catatan kedua"
    doc.Bookmarks.Add("skNote", fn.Reference)
    r = doc.Paragraphs(4).Range
    r.MoveEnd(1, -1)
    r.Collapse(0)
    ref = doc.Fields.Add(r, WD_FIELD_EMPTY, "NOTEREF skNote", False)
    ref.Update()
    assert ref.Result.Text == "1"
    r = doc.Paragraphs(2).Range
    r.MoveEnd(1, -1)
    r.Collapse(0)
    doc.Footnotes.Add(r).Range.Text = "catatan pertama"       # the bookmarked note is now note 2
    assert ref.Result.Text == "1"
    cursor_in_para(doc, 1)
    run(word, "fields.update")
    noteref = [f for f in doc.Fields if f.Type == 72]
    assert len(noteref) == 1 and noteref[0].Result.Text == "2"


def test_apa_figure_list_one_line(word, new_doc):
    doc = new_doc(["Bab 1", "Judul tabel", "daftar"])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"caption": "apa"}, "overrides": {}}))
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 2)
    run(word, "caption.table")
    cursor_in_para(doc, 3)
    run(word, "list.tables")
    body = doc.TablesOfFigures(1).Range.Text
    assert "Tabel 1.1" in body and "\x0b" not in body
    run(word, "fields.update")
    body = doc.TablesOfFigures(1).Range.Text
    assert "Tabel 1.1" in body and "\x0b" not in body


def test_numbering_update_adds_missing_chapter_field(word, new_doc):
    doc = new_doc(["Bab Satu", "Bab Dua", "Struktur"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    doc.Paragraphs(2).Style = doc.Styles(-2)              # Heading 1 from Word's style gallery
    assert doc.Paragraphs(2).Range.Fields.Count == 0
    cursor_in_para(doc, 2)
    run(word, "numbering.update")
    assert any("SKBAB" in f.Code.Text.upper() for f in doc.Paragraphs(2).Range.Fields)
    cursor_in_para(doc, 3)
    run(word, "caption.figure")
    assert para_text(doc, 3).startswith("Gambar 2.1")


def test_titles_show_typed_case_and_match_toc(word, new_doc):
    """Owner decision: no automatic capitals; heading text and TOC entry read the same."""
    doc = new_doc(["", "Kata Pengantar", "Pendahuluan"])
    setup(word)
    for i, a in [(2, "title.nonchapter"), (3, "heading.1")]:
        cursor_in_para(doc, i)
        run(word, a)
    for name in (-2, "SK Judul Non-Bab", "SK Subjudul"):
        assert not doc.Styles(name).Font.AllCaps
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    body = doc.TablesOfContents(1).Range.Text
    assert "Pendahuluan" in body and "PENDAHULUAN" not in body
    assert "Kata Pengantar" in body and "KATA PENGANTAR" not in body


def test_toc_and_figure_list_leave_the_caret_in_body_text(word, new_doc):
    """Task 8b: after toc.insert / list.figures under a centred title the caret is not in a centred
    paragraph, and Enter after a list entry is not centred either."""
    doc = new_doc(["DAFTAR ISI", "", "DAFTAR GAMBAR", "", "Bab", "isi"])
    setup(word)
    for i, a in ((1, "title.nonchapter"), (3, "title.nonchapter"), (5, "heading.1")):
        cursor_in_para(doc, i)
        run(word, a)
    for i, a in ((2, "toc.insert"), (None, "list.figures")):
        if i is None:
            i = [k for k in range(1, doc.Paragraphs.Count + 1) if para_text(doc, k) == "DAFTAR GAMBAR"][0] + 1
        cursor_in_para(doc, i)
        run(word, a)
        assert word.Selection.Paragraphs(1).Alignment != 1, a
    for st in [doc.Styles(-19 - k) for k in range(1, 10)] + [doc.Styles(-36)]:   # TOC 1-9, Table of Figures
        assert st.ParagraphFormat.Alignment != 1
        assert st.NextParagraphStyle.ParagraphFormat.Alignment != 1


# ---------------- cover title (SK_Cover = "1"): page 1 is not listed in the Daftar Isi ----------------

COVER_TEXTS = ["Sampul Skripsi", "Kata Pengantar", "isi kata pengantar", "Daftar Isi", "", "Pendahuluan",
               "isi bab satu"]
COVER_ROWS = "2|lowerRoman|bottomCenter;4|arabic|chapter"
COVER_STYLE = "SK Judul Cover"


def cover_doc(word, new_doc):
    """Cover (page 1), Kata Pengantar (2), Daftar Isi (3, the TOC goes in its blank paragraph), BAB I (4)."""
    doc = new_doc(COVER_TEXTS)
    setup(word)
    for i, a in [(2, "title.nonchapter"), (4, "title.nonchapter"), (6, "heading.1")]:
        cursor_in_para(doc, i)
        run(word, a)
    word.Run("SK_SetTestAnswer", True)
    return doc


def style_of(doc, index):
    return doc.Paragraphs(index).Style.NameLocal


def cover_text(doc):
    return para_text(doc, 1).rstrip("")          # the section break after the cover page


def toc_lines(doc):
    body = doc.TablesOfContents(1).Range.Text
    return [l.strip() for l in body.split("\r") if l.strip()]


def insert_toc(word, doc):
    cursor_in_para(doc, 5)
    run(word, "toc.insert")


def test_cover_title_is_not_in_toc(word, new_doc):
    doc = cover_doc(word, new_doc)
    assert word.Run("SK_PageNumApply", True, COVER_ROWS) is True
    cursor_in_para(doc, 1)
    run(word, "title.nonchapter")
    assert style_of(doc, 1) == COVER_STYLE
    assert cover_text(doc) == "Sampul Skripsi"                       # the text is never changed
    assert doc.Styles(COVER_STYLE).ParagraphFormat.OutlineLevel == 10  # body text: no TOC level
    insert_toc(word, doc)
    lines = toc_lines(doc)
    assert not any("Sampul" in l for l in lines)
    assert lines[0].startswith("Kata Pengantar") and lines[0].endswith("i")
    assert style_of(doc, 2) == "SK Judul Non-Bab"                       # page 2 is never converted
    cursor_in_para(doc, 2)
    run(word, "title.nonchapter")                                      # not even when given again
    assert style_of(doc, 2) == "SK Judul Non-Bab"


def test_cover_answer_later_converts_and_back(word, new_doc):
    doc = cover_doc(word, new_doc)
    assert word.Run("SK_PageNumApply", False, COVER_ROWS) is True
    cursor_in_para(doc, 1)
    run(word, "title.nonchapter")
    assert style_of(doc, 1) == "SK Judul Non-Bab"
    insert_toc(word, doc)
    assert any(l.startswith("Sampul Skripsi") for l in toc_lines(doc))
    assert word.Run("SK_PageNumApply", True, COVER_ROWS) is True        # the cover answer becomes "yes"
    assert style_of(doc, 1) == COVER_STYLE
    assert style_of(doc, 2) == "SK Judul Non-Bab"
    lines = toc_lines(doc)
    assert not any("Sampul" in l for l in lines)
    assert lines[0].startswith("Kata Pengantar") and lines[0].endswith("i")
    assert word.Run("SK_PageNumApply", False, COVER_ROWS) is True       # and back to "no cover"
    assert style_of(doc, 1) == "SK Judul Non-Bab"
    assert any(l.startswith("Sampul Skripsi") for l in toc_lines(doc))
    assert cover_text(doc) == "Sampul Skripsi"


def test_no_cover_keeps_page_1_title_in_toc(word, new_doc):
    doc = cover_doc(word, new_doc)
    assert word.Run("SK_PageNumApply", False, COVER_ROWS) is True
    cursor_in_para(doc, 1)
    run(word, "title.nonchapter")
    assert style_of(doc, 1) == "SK Judul Non-Bab"
    insert_toc(word, doc)
    run(word, "fields.update")
    assert style_of(doc, 1) == "SK Judul Non-Bab"
    assert any(l.startswith("Sampul Skripsi") for l in toc_lines(doc))


def test_update_converts_cover_title_made_by_hand(word, new_doc):
    """Safety pass: a page-1 Judul Non-Bab given from Word's style gallery is converted by fields.update,
    numbering.update and toc.insert; a BAB heading on page 1 is never touched."""
    for action in ("fields.update", "numbering.update", "toc.insert"):
        doc = cover_doc(word, new_doc)
        assert word.Run("SK_PageNumApply", True, COVER_ROWS) is True
        insert_toc(word, doc)
        doc.Paragraphs(1).Style = doc.Styles("SK Judul Non-Bab")
        cursor_in_para(doc, 3)
        run(word, action)
        assert style_of(doc, 1) == COVER_STYLE, action
        assert style_of(doc, 2) == "SK Judul Non-Bab", action
        assert not any("Sampul" in l for l in toc_lines(doc)), action
        doc.Close(0)


def test_cover_never_touches_a_bab_on_page_1(word, new_doc):
    doc = cover_doc(word, new_doc)
    assert word.Run("SK_PageNumApply", True, COVER_ROWS) is True
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    h1 = style_of(doc, 1)
    run(word, "fields.update")
    assert style_of(doc, 1) == h1
    assert word.Run("SK_PageNumApply", False, COVER_ROWS) is True
    assert word.Run("SK_PageNumApply", True, COVER_ROWS) is True
    assert style_of(doc, 1) == h1
