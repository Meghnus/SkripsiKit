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
