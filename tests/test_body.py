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
    assert abs(doc.Paragraphs(2).LeftIndent - cm(1.27)) < 0.6
    assert abs(doc.Paragraphs(3).LeftIndent - cm(1.27)) < 0.6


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
    assert abs(doc.Paragraphs(1).LeftIndent - cm(1.27)) < 0.6
    assert abs(doc.Paragraphs(1).FirstLineIndent + cm(1.27)) < 0.6


# Task 8c: SkripsiKit's numbered points stay in the one list their styles are linked to, so Word's own
# right-click "Continue Numbering" / "Restart at 1" (the same commands as NumberingContinue /
# NumberingRestart) work on them; list.n after a point continues it, after body text restarts.
def points_doc(word, new_doc):
    doc = new_doc(["satu", "dua", "paragraf biasa di tengah.", "tiga", "empat", "anak", "lima"])
    setup(word)
    for i, a in ((1, "list.1"), (2, "list.1"), (4, "list.1"), (5, "list.1"), (6, "list.2"), (7, "list.1")):
        act(word, doc, i, a)
    return doc


def all_ls(doc):
    return [ls(doc, i) for i in range(1, doc.Paragraphs.Count + 1)]


def test_points_after_restarted_list_continue_it(word, new_doc):
    doc = points_doc(word, new_doc)
    assert all_ls(doc) == ["1.", "2.", "", "1.", "2.", "a.", "3."]


def test_word_continue_numbering_works_on_points(word, new_doc):
    doc = points_doc(word, new_doc)
    cursor_in_para(doc, 4)
    word.CommandBars.ExecuteMso("NumberingContinue")
    assert all_ls(doc) == ["1.", "2.", "", "3.", "4.", "a.", "5."]
    cursor_in_para(doc, 4)
    word.CommandBars.ExecuteMso("NumberingRestart")
    assert all_ls(doc) == ["1.", "2.", "", "1.", "2.", "a.", "3."]


def test_word_restart_at_1_works_on_points(word, new_doc):
    doc = new_doc(["satu", "dua", "tiga", "empat"])
    setup(word)
    for i in range(1, 5):
        act(word, doc, i, "list.1")
    assert all_ls(doc) == ["1.", "2.", "3.", "4."]
    cursor_in_para(doc, 3)
    word.CommandBars.ExecuteMso("NumberingRestart")
    assert all_ls(doc) == ["1.", "2.", "1.", "2."]
    cursor_in_para(doc, 3)
    word.CommandBars.ExecuteMso("NumberingContinue")
    assert all_ls(doc) == ["1.", "2.", "3.", "4."]


def test_list_after_title_restarts(word, new_doc):
    doc = new_doc(["satu", "dua", "Sub", "satu lagi", "dua lagi"])
    setup(word)
    for i, a in ((1, "list.1"), (2, "list.1"), (3, "heading.2"), (4, "list.1"), (5, "list.1")):
        act(word, doc, i, a)
    assert [ls(doc, i) for i in (1, 2, 4, 5)] == ["1.", "2.", "1.", "2."]


# Task 8d: a numbered title or point has no tab stop of its own in its list level (like Word's own
# heading lists). That tab stop lay on the ruler's hanging-indent marker and caught the mouse, so
# dragging the hanging indent or the left-indent box of a sub-title changed nothing.
NO_TAB = 9999999


def test_list_levels_have_no_tab_stop(word, new_doc):
    doc = new_doc(["Bab", "Latar", "satu"])
    setup(word)
    for i, a in ((1, "heading.1"), (2, "heading.2"), (3, "list.1")):
        act(word, doc, i, a)
    for name, n in (("SK_Bab", 9), ("SK_Poin", 6)):
        lt = doc.Styles(-3 if name == "SK_Bab" else "SK Poin 1").ListTemplate
        assert [lt.ListLevels(k).TabPosition for k in range(1, n + 1)] == [NO_TAB] * n, name
    assert 'w:val="num"' not in doc.Content.WordOpenXML
    h2 = doc.Paragraphs(2)                                  # the title text still starts at 1 cm
    assert abs(h2.LeftIndent - cm(1.27)) < 0.6 and abs(h2.FirstLineIndent + cm(1.27)) < 0.6
    left = doc.Sections(1).PageSetup.LeftMargin
    assert abs(h2.Range.Characters(1).Information(5) - (left + cm(1.27))) < 2


def test_paragraph_indent_of_a_subtitle_can_be_changed(word, new_doc):
    """What the ruler does: the paragraph's own indents; the number stays, the text moves."""
    doc = new_doc(["Bab", "Latar"])
    setup(word)
    act(word, doc, 1, "heading.1")
    act(word, doc, 2, "heading.2")
    h2 = doc.Paragraphs(2)
    h2.LeftIndent = cm(2.0)
    h2.FirstLineIndent = -cm(2.0)
    left = doc.Sections(1).PageSetup.LeftMargin
    assert ls(doc, 2) == "1.1"
    assert abs(h2.Range.Characters(1).Information(5) - (left + cm(2.0))) < 2


def test_old_tab_stops_are_removed_on_restyle(word, new_doc):
    doc = new_doc(["Bab", "Latar"])
    setup(word)
    act(word, doc, 1, "heading.1")
    act(word, doc, 2, "heading.2")
    lt = doc.Styles(-3).ListTemplate
    lt.ListLevels(2).TabPosition = cm(1.0)                  # as schema 8 left it
    stamp = [v for v in doc.Variables if v.Name.lower().startswith("sk") and "|" in str(v.Value)]
    stamp[0].Value = "8|" + stamp[0].Value.split("|", 1)[1]
    act(word, doc, 2, "heading.2")
    assert doc.Styles(-3).ListTemplate.ListLevels(2).TabPosition == NO_TAB


def test_failed_restart_command_falls_back_to_a_new_list(word, new_doc):
    """Final review #8: when Word's Restart command fails, the new list still starts at 1."""
    doc = new_doc(["satu", "dua", "paragraf biasa di tengah.", "tiga", "empat"])
    setup(word)
    for i in (1, 2):
        act(word, doc, i, "list.1")
    word.Run("SK_SetFailPoint", "listcommand")
    try:
        act(word, doc, 4, "list.1")
    finally:
        word.Run("SK_SetFailPoint", "")
    act(word, doc, 5, "list.1")
    assert all_ls(doc) == ["1.", "2.", "", "1.", "2."]
