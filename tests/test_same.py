"""Owner 2026-11-28: "Samakan semua" - the right-click item (action layout.same) that makes every title of
one level, or every paragraph of one body style, look like the one the user moved or re-numbered. Titles
and body text never follow each other. The choice lives in the document spec's overrides and survives a
later EnsureStyles. No application event is involved: the callbacks only read the Selection."""
import json

from conftest import cm, cursor_in_para, run

TOL = 0.6


def setup(word, preset=None, base="umum"):
    presets = {"numbering": preset} if preset else {}
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": presets, "overrides": {}}))


def act(word, doc, i, action):
    cursor_in_para(doc, i)
    run(word, action)


def titles_doc(word, new_doc, preset=None):
    """BAB + three level-2 titles, each followed by one SK Isi 1 paragraph (paragraph numbers 1..7)."""
    doc = new_doc(["Pendahuluan", "Sub a", "Isi a.", "Sub b", "Isi b.", "Sub c", "Isi c."])
    run(word, "settings.langId")
    setup(word, preset)
    act(word, doc, 1, "heading.1")
    for i in (2, 4, 6):
        act(word, doc, i, "heading.2")
    for i in (3, 5, 7):
        act(word, doc, i, "body.1")
    return doc


def bab_template(doc):
    for lt in doc.ListTemplates:
        if lt.Name == "SK_Bab":
            return lt
    raise AssertionError("no SK_Bab")


def indents(doc, i):
    p = doc.Paragraphs(i)
    return p.LeftIndent, p.FirstLineIndent, p.RightIndent


def spec_of(doc):
    return json.loads(doc.Variables("SkripsiKit.Profile").Value)


def liststrings(doc, idx):
    return [doc.Paragraphs(i).Range.ListFormat.ListString for i in idx]


def test_title_positions_follow_and_body_stays(word, new_doc):
    doc = titles_doc(word, new_doc)
    body_before = [indents(doc, i) for i in (3, 5, 7)]
    bab_before = indents(doc, 1)
    lt = bab_template(doc)
    lvl3_before = (lt.ListLevels(3).NumberPosition, lt.ListLevels(3).TextPosition)
    p = doc.Paragraphs(2)
    p.LeftIndent = cm(2.0)
    p.FirstLineIndent = -cm(1.0)
    cursor_in_para(doc, 2)
    msg = run(word, "layout.same")
    assert msg == "3 sub-bab level 2 disamakan.", msg
    for i in (2, 4, 6):
        left, first, _ = indents(doc, i)
        assert abs(left - cm(2.0)) < TOL and abs(first + cm(1.0)) < TOL, (i, left, first)
    assert [indents(doc, i) for i in (3, 5, 7)] == body_before          # body text did not move
    assert indents(doc, 1) == bab_before
    lt = bab_template(doc)
    assert abs(lt.ListLevels(2).NumberPosition - cm(1.0)) < TOL
    assert abs(lt.ListLevels(2).TextPosition - cm(2.0)) < TOL
    assert (lt.ListLevels(3).NumberPosition, lt.ListLevels(3).TextPosition) == lvl3_before
    assert abs(float(word.Run("SK_DocProfileValue", "headings.2.textPos")) - 2.0) < 0.01
    assert abs(float(word.Run("SK_DocProfileValue", "headings.2.numberPos")) - 1.0) < 0.01
    assert liststrings(doc, (2, 4, 6)) == ["1.1", "1.2", "1.3"]            # numbers untouched


def test_new_title_of_the_level_uses_the_chosen_positions(word, new_doc):
    doc = titles_doc(word, new_doc)
    p = doc.Paragraphs(4)
    p.LeftIndent = cm(2.5)
    p.FirstLineIndent = -cm(1.5)
    act(word, doc, 4, "layout.same")
    doc.Content.InsertParagraphAfter()
    doc.Paragraphs(doc.Paragraphs.Count).Range.Text = "Sub d"
    act(word, doc, doc.Paragraphs.Count, "heading.2")
    left, first, _ = indents(doc, doc.Paragraphs.Count)
    assert abs(left - cm(2.5)) < TOL and abs(first + cm(1.5)) < TOL


def test_moving_back_to_the_default_drops_the_choice(word, new_doc):
    doc = titles_doc(word, new_doc)
    default = indents(doc, 2)
    p = doc.Paragraphs(2)
    p.LeftIndent = cm(2.0)
    p.FirstLineIndent = -cm(1.0)
    act(word, doc, 2, "layout.same")
    assert "2" in spec_of(doc)["overrides"].get("headings", {})
    p.LeftIndent, p.FirstLineIndent = default[0], default[1]
    act(word, doc, 2, "layout.same")
    assert "headings" not in spec_of(doc)["overrides"]
    for i in (2, 4, 6):
        assert all(abs(a - b) < TOL for a, b in zip(indents(doc, i), default))


def test_body_paragraphs_follow_and_titles_stay(word, new_doc):
    doc = titles_doc(word, new_doc)
    run(word, "settings.langId")
    heads_before = [indents(doc, i) for i in (1, 2, 4, 6)]
    p = doc.Paragraphs(3)
    p.LeftIndent = cm(0.5)
    p.FirstLineIndent = cm(2.0)
    p.RightIndent = cm(1.0)
    cursor_in_para(doc, 3)
    msg = run(word, "layout.same")
    assert msg == "3 paragraf isi disamakan.", msg
    for i in (3, 5, 7):
        left, first, right = indents(doc, i)
        assert abs(left - cm(0.5)) < TOL and abs(first - cm(2.0)) < TOL and abs(right - cm(1.0)) < TOL, i
    assert [indents(doc, i) for i in (1, 2, 4, 6)] == heads_before
    st = doc.Styles("SK Isi 1").ParagraphFormat
    assert abs(st.FirstLineIndent - cm(2.0)) < TOL and abs(st.RightIndent - cm(1.0)) < TOL
    assert abs(float(word.Run("SK_DocProfileValue", "bodyIndent.SK Isi 1.firstLine")) - 2.0) < 0.01
    assert word.Run("SK_DocProfileValue", "headings.2.textPos") in (None, "")   # no title key written


def test_body_keeps_the_other_direct_format(word, new_doc):
    doc = titles_doc(word, new_doc)
    doc.Paragraphs(5).Alignment = 1                                        # centred by hand
    doc.Paragraphs(3).FirstLineIndent = cm(2.0)
    act(word, doc, 3, "layout.same")
    assert doc.Paragraphs(5).Alignment == 1
    assert abs(doc.Paragraphs(5).FirstLineIndent - cm(2.0)) < TOL


def test_normal_paragraphs_follow(word, new_doc):
    doc = new_doc(["Satu isi.", "Dua isi.", "Tiga isi."])
    run(word, "settings.langId")
    setup(word)
    doc.Paragraphs(2).FirstLineIndent = cm(2.5)
    doc.Paragraphs(2).LeftIndent = cm(0.5)
    cursor_in_para(doc, 2)
    msg = run(word, "layout.same")
    assert msg == "3 paragraf isi disamakan.", msg
    for i in (1, 3):
        left, first, _ = indents(doc, i)
        assert abs(left - cm(0.5)) < TOL and abs(first - cm(2.5)) < TOL, i
    assert abs(float(word.Run("SK_DocProfileValue", "bodyIndent.Normal.firstLine")) - 2.5) < 0.01


def test_number_format_follows_from_one_title_changed_in_the_template(word, new_doc):
    doc = titles_doc(word, new_doc, "huruf")
    assert liststrings(doc, (2, 4, 6)) == ["A.", "B.", "C."]
    lvl = bab_template(doc).ListLevels(2)
    lvl.NumberFormat = "%2."                                                # the user: A. -> 1.
    lvl.NumberStyle = 0
    msg = run_same(word, doc, 2)
    assert msg == "3 sub-bab level 2 disamakan.", msg
    assert liststrings(doc, (2, 4, 6)) == ["1.", "2.", "3."]
    assert word.Run("SK_DocProfileValue", "headings.2.numberFormat") == "%2."
    assert int(word.Run("SK_DocProfileValue", "headings.2.numberStyle")) == 0


def run_same(word, doc, i):
    cursor_in_para(doc, i)
    return run(word, "layout.same")


def test_title_moved_into_a_new_list_goes_back_into_sk_bab(word, new_doc):
    doc = titles_doc(word, new_doc, "huruf")
    lt2 = doc.ListTemplates.Add(True)
    for n in (1, 2):                                                        # Word may put the title on either level
        lt2.ListLevels(n).NumberFormat = f"%{n})"
        lt2.ListLevels(n).NumberStyle = 0
    p = doc.Paragraphs(2)
    p.Range.ListFormat.ApplyListTemplateWithLevel(ListTemplate=lt2, ContinuePreviousList=False,
                                                  ApplyTo=2, ApplyLevel=1)
    assert p.Range.ListFormat.ListTemplate.Name != "SK_Bab"
    run_same(word, doc, 2)
    assert doc.Paragraphs(2).Range.ListFormat.ListTemplate.Name == "SK_Bab"
    assert liststrings(doc, (2, 4, 6)) == ["1)", "2)", "3)"]
    assert word.Run("SK_DocProfileValue", "headings.2.numberFormat") == "%2)"


def test_number_format_with_a_foreign_placeholder_is_not_copied(word):
    assert word.Run("SK_MapNumberFormat", "%1.", 1, 2) == "1|%2."
    assert word.Run("SK_MapNumberFormat", "%1.%2", 2, 2) == "1|%1.%2"
    assert word.Run("SK_MapNumberFormat", "%1.%2", 1, 2) == "0|"
    assert word.Run("SK_MapNumberFormat", "(%3)", 3, 4) == "1|(%4)"
    assert word.Run("SK_MapNumberFormat", "-", 1, 2) == "0|"


def test_choice_survives_restyling(word, new_doc):
    doc = titles_doc(word, new_doc, "huruf")
    lvl = bab_template(doc).ListLevels(2)
    lvl.NumberFormat = "%2."
    lvl.NumberStyle = 0
    p = doc.Paragraphs(2)
    p.LeftIndent = cm(2.0)
    p.FirstLineIndent = -cm(1.0)
    doc.Paragraphs(3).FirstLineIndent = cm(2.0)
    run_same(word, doc, 2)
    run_same(word, doc, 3)
    # (1) Setup again with the stored spec
    word.Run("SK_ApplySetup", doc.Variables("SkripsiKit.Profile").Value)
    check_choice(doc)
    # (2) a stale stamp: the next command styles the document again from the stored spec
    doc.Variables("SkripsiKit.Applied").Value = "stale"
    act(word, doc, 7, "body.1")
    assert doc.Variables("SkripsiKit.Applied").Value != "stale"
    check_choice(doc)
    names = [lt.Name for lt in doc.ListTemplates]
    assert names.count("SK_Bab") == 1


def check_choice(doc):
    assert liststrings(doc, (2, 4, 6)) == ["1.", "2.", "3."]
    lt = bab_template(doc)
    assert abs(lt.ListLevels(2).TextPosition - cm(2.0)) < TOL
    assert abs(lt.ListLevels(2).NumberPosition - cm(1.0)) < TOL
    for i in (2, 4, 6):
        assert abs(doc.Paragraphs(i).LeftIndent - cm(2.0)) < TOL, i
    for i in (3, 5, 7):
        assert abs(doc.Paragraphs(i).FirstLineIndent - cm(2.0)) < TOL, i


def test_own_numbering_document_moves_only_the_indents(word, new_doc):
    doc = new_doc(["Pendahuluan", "Sub a", "Isi a.", "Sub b", "Sub c"])
    run(word, "settings.langId")
    doc.Variables.Add("SkripsiKit.HeadingNumbers", "own")                   # as UseOwnNumbering leaves a document
    doc.Variables.Add("SkripsiKit.NumbersAsked", "1")
    setup(word, "tanpa-nomor")
    assert word.Run("SK_OwnNumbering")
    for i in (2, 4, 5):
        act(word, doc, i, "heading.2")
    assert liststrings(doc, (2, 4, 5)) == ["", "", ""]
    p = doc.Paragraphs(4)
    p.LeftIndent = cm(1.5)
    p.FirstLineIndent = -cm(0.5)
    msg = run_same(word, doc, 4)
    assert msg == "3 sub-bab level 2 disamakan.", msg
    for i in (2, 4, 5):
        left, first, _ = indents(doc, i)
        assert abs(left - cm(1.5)) < TOL and abs(first + cm(0.5)) < TOL, i
    assert abs(doc.Styles(-3).ParagraphFormat.LeftIndent - cm(1.5)) < TOL
    assert liststrings(doc, (2, 4, 5)) == ["", "", ""]                      # no number was added
    assert not [lt for lt in doc.ListTemplates if lt.Name == "SK_Bab" and lt.ListLevels(2).NumberFormat]
    word.Run("SK_ApplySetup", doc.Variables("SkripsiKit.Profile").Value)
    assert abs(doc.Styles(-3).ParagraphFormat.LeftIndent - cm(1.5)) < TOL
    assert abs(doc.Styles(-3).ParagraphFormat.FirstLineIndent + cm(0.5)) < TOL


def test_context_item_label_and_visibility(word, new_doc):
    doc = titles_doc(word, new_doc)
    act(word, doc, 4, "list.1")                                             # a numbered point
    doc.Paragraphs(6).Style = doc.Styles(-35)                               # Caption
    probe = {}
    for i, name in ((1, "bab"), (2, "sub"), (3, "body"), (4, "point"), (6, "caption")):
        cursor_in_para(doc, i)
        probe[name] = word.Run("SK_SameCtxProbe")
    assert probe["bab"] == "1|Samakan semua judul BAB seperti ini"
    assert probe["sub"] == "1|Samakan semua sub-bab level 2 seperti ini"
    assert probe["body"] == "1|Samakan semua paragraf isi seperti ini"
    assert probe["point"].startswith("0|") and probe["caption"].startswith("0|")
    run(word, "settings.langEn")
    try:
        cursor_in_para(doc, 2)
        assert word.Run("SK_SameCtxProbe") == "1|Make all level 2 subheadings like this one"
    finally:
        run(word, "settings.langId")


def test_context_item_hidden_in_a_document_not_set_up(word, new_doc):
    doc = new_doc(["Judul", "isi"])
    cursor_in_para(doc, 1)
    assert word.Run("SK_SameCtxProbe").startswith("0|")
    run(word, "settings.langId")
    assert "belum diatur" in run(word, "layout.same")
    assert doc.Paragraphs(1).LeftIndent == 0


def test_context_menu_item_in_the_ribbon_part_calls_the_action(word, new_doc):
    doc = titles_doc(word, new_doc)
    doc.Paragraphs(2).LeftIndent = cm(2.0)
    doc.Paragraphs(2).FirstLineIndent = -cm(1.0)
    cursor_in_para(doc, 2)
    word.Run("SK_SameCtxClick")
    assert abs(doc.Paragraphs(4).LeftIndent - cm(2.0)) < TOL


def test_setup_keeps_the_choice_for_the_same_base_and_drops_it_for_another(word, new_doc):
    doc = titles_doc(word, new_doc)
    doc.Paragraphs(2).LeftIndent = cm(2.0)
    doc.Paragraphs(2).FirstLineIndent = -cm(1.0)
    run_same(word, doc, 2)
    kept = json.loads(word.Run("SK_SetupSpecFor", "umum"))
    assert kept["overrides"]["headings"]["2"]["textPos"] == 2.0
    other = json.loads(word.Run("SK_SetupSpecFor", "kampus-ugm-fib"))
    assert "headings" not in other["overrides"]


def test_large_document_finishes(word, new_doc):
    texts = []
    for c in range(1, 6):
        texts.append(f"Bab {c}")
        for s in range(8):
            texts.append(f"Sub {c}.{s}")
            texts += [f"Isi paragraf nomor {k} dari sub bab ini." for k in range(15)]
    doc = new_doc(texts)
    run(word, "settings.langId")
    setup(word)
    for i, t in enumerate(texts, 1):
        if t.startswith("Bab "):
            act(word, doc, i, "heading.1")
        elif t.startswith("Sub "):
            act(word, doc, i, "heading.2")
    first_sub = [i for i, t in enumerate(texts, 1) if t.startswith("Sub ")][0]
    doc.Paragraphs(first_sub).LeftIndent = cm(2.0)
    doc.Paragraphs(first_sub).FirstLineIndent = -cm(1.0)
    import time
    t0 = time.time()
    msg = run_same(word, doc, first_sub)
    took = time.time() - t0
    assert msg == "40 sub-bab level 2 disamakan.", msg
    assert took < 90, took


def test_setup_with_another_numbering_drops_the_number_format_choice(word, new_doc):
    # the document was set up with the "huruf" preset; Setup's spec for the same base has no preset
    doc = titles_doc(word, new_doc, "huruf")
    lvl = bab_template(doc).ListLevels(2)
    lvl.NumberFormat = "%2."
    lvl.NumberStyle = 0
    doc.Paragraphs(2).LeftIndent = cm(2.0)
    doc.Paragraphs(2).FirstLineIndent = -cm(1.0)
    run_same(word, doc, 2)
    assert word.Run("SK_DocProfileValue", "headings.2.numberFormat") == "%2."
    new = json.loads(word.Run("SK_SetupSpecFor", "umum"))
    h2 = new["overrides"]["headings"]["2"]
    assert "numberFormat" not in h2 and "numberStyle" not in h2 and "trailing" not in h2
    assert h2["textPos"] == 2                                          # positions stay


def test_setup_with_the_same_numbering_keeps_the_number_format_choice(word, new_doc):
    doc = titles_doc(word, new_doc)
    lvl = bab_template(doc).ListLevels(2)
    lvl.NumberFormat = "%2."
    lvl.NumberStyle = 0
    run_same(word, doc, 2)
    kept = json.loads(word.Run("SK_SetupSpecFor", "umum"))
    assert kept["overrides"]["headings"]["2"]["numberFormat"] == "%2."
