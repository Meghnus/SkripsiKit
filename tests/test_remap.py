import json

from conftest import cursor_in_para, para_text, run

OLD = ["BAB I", "PENDAHULUAN", "1.1 Latar Belakang", "Paragraf isi biasa yang cukup panjang.",
       "1.1.1 Sub Latar", "BAB II TINJAUAN PUSTAKA", "2.1 Teori", "DAFTAR PUSTAKA", "Penulis. 2020. Buku."]


def setup(word, preset=None):
    presets = {"numbering": preset} if preset else {}
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": presets, "overrides": {}}))


def ls(doc, i):
    return doc.Paragraphs(i).Range.ListFormat.ListString


def test_preview_lists_candidates(word, new_doc):
    new_doc(OLD)
    setup(word)
    lines = word.Run("SK_RemapPreviewText").split("\n")
    kinds = [l.split("|")[2] for l in lines]
    assert kinds == ["BABMERGE", "DEC", "DEC", "BAB", "DEC", "NONBAB"]


def test_remap_old_document(word, new_doc):
    doc = new_doc(OLD)
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    assert doc.Paragraphs.Count == len(OLD) - 1
    assert ls(doc, 1) == "BAB I"
    assert para_text(doc, 1).lstrip("\x0b").startswith("PENDAHULUAN")
    assert (ls(doc, 2), para_text(doc, 2)) == ("1.1", "Latar Belakang")
    assert doc.Paragraphs(3).Style.NameLocal == doc.Styles(-1).NameLocal
    assert ls(doc, 4) == "1.1.1"
    assert ls(doc, 5) == "BAB II"
    assert para_text(doc, 5).lstrip("\x0b").startswith("TINJAUAN PUSTAKA")
    assert ls(doc, 6) == "2.1"
    assert doc.Paragraphs(7).Style.NameLocal == "SK Judul Non-Bab"
    assert doc.Paragraphs(8).Style.NameLocal == doc.Styles(-1).NameLocal


def test_remap_letter_preset(word, new_doc):
    doc = new_doc(["BAB I PENDAHULUAN", "A. Latar Belakang", "1. Sub", "a. Subsub"])
    setup(word, "huruf")
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    assert [ls(doc, i) for i in range(1, 5)] == ["BAB I", "A.", "1.", "a."]


def test_remap_angka_preset(word, new_doc):
    """Backlog B1: angka has no A. level; 1. / a. / 1) map to levels 2-4 and A. stays body text."""
    doc = new_doc(["BAB I PENDAHULUAN", "1. Latar Belakang", "a. Sub", "1) Subsub", "A. Bukan Judul"])
    setup(word, "angka")
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    assert [ls(doc, i) for i in range(1, 5)] == ["BAB I", "1.", "a.", "1)"]
    assert doc.Paragraphs(5).Style.NameLocal == doc.Styles(-1).NameLocal


def test_letters_ignored_in_decimal_preset(word, new_doc):
    doc = new_doc(["BAB I PENDAHULUAN", "A. Latar Belakang"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    assert doc.Paragraphs(2).Style.NameLocal == doc.Styles(-1).NameLocal


def test_long_paragraph_not_remapped(word, new_doc):
    doc = new_doc(["1.1 " + "kata " * 60])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-1).NameLocal


def test_body_text_unchanged(word, new_doc):
    src = ["BAB I", "PENDAHULUAN", "1.1 Latar Belakang", "Paragraf isi biasa yang cukup panjang.",
           "1.500 responden menjawab.", "Bab I membahas latar belakang.", "10.30 WIB peserta hadir.",
           "2.5 persen sampel dipilih."]
    doc = new_doc(src)
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    texts = [para_text(doc, i) for i in range(1, doc.Paragraphs.Count + 1)]
    for body in src[3:]:
        assert body in texts
        idx = texts.index(body) + 1
        assert doc.Paragraphs(idx).Style.NameLocal == doc.Styles(-1).NameLocal


def test_false_positives_not_in_preview(word, new_doc):
    new_doc(["1.500 responden menjawab.", "Bab I membahas latar belakang.", "10.30 WIB peserta hadir.",
             "2.5 persen sampel dipilih."])
    setup(word)
    assert word.Run("SK_RemapPreviewText") == ""


def test_huruf_body_list_not_remapped(word, new_doc):
    doc = new_doc(["BAB I PENDAHULUAN", "1. Responden menjawab setuju.", "a. Kuesioner disebarkan."])
    setup(word, "huruf")
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    assert para_text(doc, 2) == "1. Responden menjawab setuju."
    assert para_text(doc, 3) == "a. Kuesioner disebarkan."


def test_huruf_before_chapter_ignored(word, new_doc):
    new_doc(["A. Latar Belakang"])
    setup(word, "huruf")
    assert word.Run("SK_RemapPreviewText") == ""


def test_table_cell_not_remapped(word, new_doc):
    doc = new_doc(["Pengantar tabel", "x"])
    setup(word)
    doc.Paragraphs(2).Range.Text = ""
    t = doc.Tables.Add(doc.Paragraphs(2).Range, 1, 1)
    t.Cell(1, 1).Range.Text = "1.1 Latar Belakang"
    assert "Latar" not in word.Run("SK_RemapPreviewText")


def test_bab_followed_by_blank(word, new_doc):
    new_doc(["BAB I", "", "PENDAHULUAN"])
    setup(word)
    assert word.Run("SK_RemapPreviewText") == ""


def test_bab_followed_by_body_sentence(word, new_doc):
    new_doc(["BAB I", "Ini adalah kalimat isi yang panjang."])
    setup(word)
    assert word.Run("SK_RemapPreviewText") == ""


def test_bab_followed_by_candidate(word, new_doc):
    new_doc(["BAB II", "2.1 Teori"])
    setup(word)
    kinds = [l.split("|")[2] for l in word.Run("SK_RemapPreviewText").split("\n")]
    assert kinds == ["DEC"]


def test_remap_single_undo(word, new_doc):
    doc = new_doc(OLD)
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "remap.headings")
    assert doc.Paragraphs.Count == len(OLD) - 1
    doc.Undo(1)
    assert [para_text(doc, i) for i in range(1, doc.Paragraphs.Count + 1)] == OLD


# ---------------- final fix wave: heading-styled legacy numbering (I2, Ruling R26) ----------------

LEGACY = ["KATA PENGANTAR", "Terima kasih.", "BAB I PENDAHULUAN", "1.1 Latar Belakang", "Isi latar.",
          "BAB II", "TINJAUAN PUSTAKA", "Isi."]


def legacy_doc(new_doc):
    doc = new_doc(LEGACY)
    for i, lvl in ((1, 1), (3, 1), (4, 2), (6, 1), (7, 1)):
        doc.Paragraphs(i).Style = doc.Styles(-1 - lvl)          # Heading n applied by hand
    return doc


def test_preview_lists_heading_styled_numbers(word, new_doc):
    legacy_doc(new_doc)
    lines = word.Run("SK_RemapPreviewText").split("\n")
    assert [l.split("|")[2] for l in lines] == ["NONBAB", "HNUM", "HNUM", "BABMERGE"]
    assert [l.split("|")[1] for l in lines] == ["0", "1", "2", "1"]


def test_remap_heading_styled_numbers(word, new_doc):
    doc = legacy_doc(new_doc)
    cursor_in_para(doc, 2)
    run(word, "remap.headings")
    h1 = doc.Styles(-2).NameLocal
    assert doc.Paragraphs(1).Style.NameLocal == "SK Judul Non-Bab"
    assert doc.Paragraphs(1).Range.ListFormat.ListString == ""
    assert ls(doc, 3) == "BAB I"
    assert para_text(doc, 3).lstrip("\x0b").startswith("PENDAHULUAN")          # no doubled "BAB I"
    assert (ls(doc, 4), para_text(doc, 4)) == ("1.1", "Latar Belakang")
    assert ls(doc, 6) == "BAB II"
    assert para_text(doc, 6).lstrip("\x0b").startswith("TINJAUAN PUSTAKA")
    chapters = [i for i in range(1, doc.Paragraphs.Count + 1) if doc.Paragraphs(i).Style.NameLocal == h1]
    assert chapters == [3, 6]
    for i in chapters:                                   # SEQ SKBab present: captions count chapters
        assert any("SKBAB" in f.Code.Text.upper() for f in doc.Paragraphs(i).Range.Fields)


def test_sk_headings_not_listed_again(word, new_doc):
    doc = new_doc(["Pendahuluan", "Latar"])
    setup(word)
    for i, a in ((1, "heading.1"), (2, "heading.2")):
        cursor_in_para(doc, i)
        run(word, a)
    assert word.Run("SK_RemapPreviewText") == ""
