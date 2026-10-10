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

