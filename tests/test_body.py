import json

from conftest import cm, cursor_in_para, run


def setup(word, preset=None):
    presets = {"numbering": preset} if preset else {}
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": presets, "overrides": {}}))


def act(word, doc, i, action):
    cursor_in_para(doc, i)
    run(word, action)


def ls(doc, i):
    return doc.Paragraphs(i).Range.ListFormat.ListString


def test_body_level_indent(word, new_doc):
    doc = new_doc(["isi satu", "isi dua", "isi tiga"])
    setup(word)
    act(word, doc, 1, "body.1")
    act(word, doc, 2, "body.2")
    act(word, doc, 3, "body.3")
    assert doc.Paragraphs(1).Style.NameLocal == "SK Isi 1"
    assert abs(doc.Paragraphs(2).LeftIndent - cm(1.0)) < 0.6
    assert abs(doc.Paragraphs(3).LeftIndent - cm(1.25)) < 0.6


def test_list_levels_and_continuation(word, new_doc):
    doc = new_doc(["satu", "dua", "anak", "tiga"])
    setup(word)
    for i, a in [(1, "list.1"), (2, "list.1"), (3, "list.2"), (4, "list.1")]:
        act(word, doc, i, a)
    assert [ls(doc, i) for i in range(1, 5)] == ["1.", "2.", "a.", "3."]


def test_new_list_restarts_after_body_text(word, new_doc):
    doc = new_doc(["satu", "dua", "paragraf biasa", "satu lagi"])
    setup(word)
    for i, a in [(1, "list.1"), (2, "list.1"), (4, "list.1")]:
        act(word, doc, i, a)
    assert ls(doc, 4) == "1."


def test_list_not_in_toc_outline(word, new_doc):
    doc = new_doc(["satu"])
    setup(word)
    act(word, doc, 1, "list.1")
    assert doc.Paragraphs(1).OutlineLevel == 10   # body text


def test_spacing_replacements(word, new_doc):
    doc = new_doc(["x"])
    setup(word)
    act(word, doc, 1, "spacing.2")
    assert doc.Paragraphs(1).LineSpacingRule == 2
    act(word, doc, 1, "spacing.1")
    assert doc.Paragraphs(1).LineSpacingRule == 0
    act(word, doc, 1, "spacing.15")
    assert doc.Paragraphs(1).LineSpacingRule == 1


def test_body_style_names_and_level9(word, new_doc):
    doc = new_doc(["a", "b", "c", "d"])
    setup(word)
    act(word, doc, 1, "body.2")
    act(word, doc, 2, "body.3")
    act(word, doc, 3, "body.9")
    assert doc.Paragraphs(1).Style.NameLocal == "SK Isi 2"
    assert doc.Paragraphs(2).Style.NameLocal == "SK Isi 3"
    assert doc.Paragraphs(3).Style.NameLocal == "SK Isi 9"


def test_poin_indents(word, new_doc):
    doc = new_doc(["satu", "anak"])
    setup(word)
    act(word, doc, 1, "list.1")
    act(word, doc, 2, "list.2")
    assert doc.Paragraphs(1).Style.NameLocal == "SK Poin 1"
    assert doc.Paragraphs(2).Style.NameLocal == "SK Poin 2"
    assert abs(doc.Paragraphs(1).LeftIndent - cm(0.63)) < 0.6
    assert abs(doc.Paragraphs(1).FirstLineIndent + cm(0.63)) < 0.6
    assert abs(doc.Paragraphs(2).LeftIndent - cm(1.26)) < 0.6
    assert abs(doc.Paragraphs(2).FirstLineIndent + cm(0.63)) < 0.6


def test_poin_template_unique_on_reapply(word, new_doc):
    doc = new_doc(["Judul", "isi"])
    setup(word)
    act(word, doc, 1, "heading.1")
    before = doc.Paragraphs(1).Range.ListFormat.ListString
    setup(word)
    names = [lt.Name for lt in doc.ListTemplates]
    assert names.count("SK_Poin") == 1
    assert names.count("SK_Bab") == 1
    assert doc.Styles(-2).ListTemplate.Name == "SK_Bab"
    assert doc.Paragraphs(1).Range.ListFormat.ListString == before


def test_blank_paragraphs_skipped(word, new_doc):
    doc = new_doc(["satu", "", "tiga"])
    setup(word)
    for action in ("body.1", "list.1"):
        doc.Content.Select()
        run(word, action)
        assert doc.Paragraphs(2).Style.NameLocal not in ("SK Isi 1", "SK Poin 1")
        assert ls(doc, 2) == ""


def test_list_to_body_clears_number(word, new_doc):
    doc = new_doc(["satu", "dua"])
    setup(word)
    act(word, doc, 1, "list.1")
    assert ls(doc, 1) == "1."
    act(word, doc, 1, "body.1")
    assert ls(doc, 1) == ""
    assert doc.Paragraphs(1).Style.NameLocal == "SK Isi 1"


def test_heading_indent_not_shifted_by_style_link(word, new_doc):
    doc = new_doc(["Sub"])
    setup(word)
    act(word, doc, 1, "heading.2")
    assert abs(doc.Paragraphs(1).LeftIndent - cm(1.0)) < 0.6
    assert abs(doc.Paragraphs(1).FirstLineIndent + cm(1.0)) < 0.6
