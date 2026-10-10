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
