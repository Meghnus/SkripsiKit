import json

import pytest

from conftest import ROOT, cm

SPEC_UMUM = json.dumps({"base": "umum", "presets": {}, "overrides": {}})


def approx(a, b, tol=0.6):
    return abs(a - b) <= tol


def test_normal_style_from_profile(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    st = doc.Styles(-1)
    assert st.Font.Name == "Times New Roman"
    assert st.Font.Size == 12
    assert st.ParagraphFormat.LineSpacingRule == 1          # 1.5 lines
    assert st.ParagraphFormat.Alignment == 3                 # justify
    assert approx(st.ParagraphFormat.FirstLineIndent, cm(1.27))
    assert st.ParagraphFormat.SpaceAfter == 0
    assert st.LanguageID == 1057


def test_page_setup_from_profile(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    ps = doc.Sections(1).PageSetup
    assert approx(ps.TopMargin, cm(4))
    assert approx(ps.BottomMargin, cm(3))
    assert approx(ps.LeftMargin, cm(4))
    assert approx(ps.RightMargin, cm(3))
    assert approx(ps.PageWidth, cm(21), 1.5)


@pytest.mark.parametrize("paper,w,h", [("A5", 14.8, 21), ("B5", 17.6, 25), ("Kuarto", 21.5, 28),
                                       ("f4", 21.5, 33), ("Legal", 21.59, 35.56)])
def test_paper_sizes(word, new_doc, paper, w, h):
    """page.paper beyond A4/Letter/Legal sets the custom size (case-insensitive)."""
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {},
                                          "overrides": {"page": {"paper": paper}}}))
    ps = doc.Sections(1).PageSetup
    assert approx(ps.PageWidth, cm(w), 1) and approx(ps.PageHeight, cm(h), 1)


def test_paper_size_landscape_keeps_long_side_wide(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {},
                                          "overrides": {"page": {"paper": "F4", "orientation": "landscape"}}}))
    ps = doc.Sections(1).PageSetup
    assert approx(ps.PageWidth, cm(33), 1) and approx(ps.PageHeight, cm(21.5), 1)


def test_heading1_style(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    st = doc.Styles(-2)
    assert st.Font.Name == "Times New Roman"
    assert st.Font.Bold
    assert not st.Font.AllCaps
    assert st.Font.Color == -16777216                        # automatic, not theme blue
    assert st.ParagraphFormat.Alignment == 1
    assert st.ParagraphFormat.PageBreakBefore
    assert st.ParagraphFormat.SpaceAfter == 0                 # guide silent: body spacing (2026-11-28)


def test_custom_styles_exist(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    names = {doc.Styles(i).NameLocal for i in range(1, doc.Styles.Count + 1)}
    for n in ["SK Judul Non-Bab", "SK Subjudul", "SK Isi 1", "SK Isi 9", "SK Poin 1",
              "SK Kutipan", "SK Daftar Pustaka", "SK Abstrak", "SK Sumber", "SK Isi Tabel"]:
        assert n in names
    nb = doc.Styles("SK Judul Non-Bab")
    assert nb.ParagraphFormat.OutlineLevel == 1
    assert nb.ParagraphFormat.PageBreakBefore
    assert doc.Styles(-30).Font.Size == 10                   # footnote text
    assert doc.Styles(-35).Font.Name == "Times New Roman"    # caption


@pytest.mark.parametrize("preset,rule", [("2", 2), ("1", 0)])
def test_spacing_presets(word, new_doc, preset, rule):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"spacing": preset}, "overrides": {}}))
    assert doc.Styles(-1).ParagraphFormat.LineSpacingRule == rule


def test_margin_preset(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"margin": "3-3-4-3"}, "overrides": {}}))
    assert approx(doc.Sections(1).PageSetup.TopMargin, cm(3))


def test_ensure_styles_is_idempotent_until_forced(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    doc.Styles(-1).Font.Name = "Arial"
    word.Run("SK_EnsureStylesActive")
    assert doc.Styles(-1).Font.Name == "Arial"               # stamp unchanged -> untouched
    word.Run("SK_ApplySetup", SPEC_UMUM)
    assert doc.Styles(-1).Font.Name == "Times New Roman"


def test_body_indent_styles_follow_heading_text(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    assert approx(doc.Styles("SK Isi 1").ParagraphFormat.LeftIndent, 0)
    assert approx(doc.Styles("SK Isi 2").ParagraphFormat.LeftIndent, cm(1.27))
    assert approx(doc.Styles("SK Isi 3").ParagraphFormat.LeftIndent, cm(1.27))


# Owner 2026-11-28: a decimal title's text lines up with a paragraph's first line (first-line indent)
# when the number fits before it with 0.25 cm to spare; otherwise the fixed 1.0 / 1.25 / 1.5 cm.
@pytest.mark.parametrize("base,expected", [
    ("umum", (1.27, 1.27, 1.5)),            # first-line indent 1.27: "1.1.1.1" needs 1.41
    ("kampus-ipb", (1.0, 1.25, 1.5)),       # 1.0: "2.1.1" needs 1.1
    ("kampus-ub-ft", (1.0, 1.25, 1.5)),     # 0.75: "1.1" needs 0.78
])
def test_title_text_lines_up_with_the_first_line(word, new_doc, base, expected):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": {}, "overrides": {}}))
    lt = doc.Styles(-3).ListTemplate
    got = tuple(round(lt.ListLevels(i).TextPosition / 28.3465, 2) for i in (2, 3, 4))
    assert got == expected


def test_spec_change_reapplies_without_force(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    assert doc.Styles(-1).ParagraphFormat.LineSpacingRule == 1
    word.Run("SK_SetDocSpec", json.dumps({"base": "umum", "presets": {"spacing": "2"}, "overrides": {}}))
    word.Run("SK_EnsureStylesActive")
    assert doc.Styles(-1).ParagraphFormat.LineSpacingRule == 2


def test_stale_canary_reapplies(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    doc.Styles(-30).Font.Size = 14                           # canary: footnote size
    word.Run("SK_EnsureStylesActive")
    assert doc.Styles(-30).Font.Size == 10
    doc.Styles("SK Judul Non-Bab").Delete()                  # canary: missing custom style
    word.Run("SK_EnsureStylesActive")
    names = {doc.Styles(i).NameLocal for i in range(1, doc.Styles.Count + 1)}
    assert "SK Judul Non-Bab" in names


def test_multi_section_setup(word, new_doc):
    doc = new_doc(["a", "b", "c"])
    doc.Range(doc.Paragraphs(1).Range.End - 1, doc.Paragraphs(1).Range.End - 1).InsertBreak(2)
    doc.Range(doc.Content.End - 2, doc.Content.End - 2).InsertBreak(2)
    assert doc.Sections.Count == 3
    doc.Sections(2).PageSetup.Orientation = 1
    word.Run("SK_ApplySetup", SPEC_UMUM)
    assert doc.Sections(2).PageSetup.Orientation == 1
    assert doc.Sections(1).PageSetup.Orientation == 0
    for i in (1, 2, 3):
        assert approx(doc.Sections(i).PageSetup.LeftMargin, cm(4))
        assert approx(doc.Sections(i).PageSetup.RightMargin, cm(3))


def test_title_styles_continue_in_body_text(word, new_doc):
    """B5: Enter after a Judul Non-Bab / Subjudul gives body text, not a new title page."""
    doc = new_doc(["KATA PENGANTAR", "Subjudul"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    for i, action in ((1, "title.nonchapter"), (2, "title.subtitle")):
        doc.Paragraphs(i).Range.Select()
        word.Run("SK_Run", action)
    assert doc.Styles("SK Judul Non-Bab").NextParagraphStyle.NameLocal == "SK Isi 1"
    assert doc.Styles("SK Subjudul").NextParagraphStyle.NameLocal == "SK Isi 1"
    doc.Paragraphs(1).Range.Select()
    word.Selection.EndKey(5)
    word.Selection.TypeParagraph()
    new = doc.Paragraphs(2)
    assert new.Style.NameLocal == "SK Isi 1" and not new.PageBreakBefore


def test_old_style_schema_is_reapplied(word, new_doc):
    """The NextParagraphStyle change bumped STYLE_SCHEMA: a document styled by the previous schema is
    restyled on the next command (R25 consent applies only to unstamped documents)."""
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    doc.Styles("SK Judul Non-Bab").NextParagraphStyle = doc.Styles("SK Judul Non-Bab")
    doc.Styles(-35).NextParagraphStyle = doc.Styles(-35)                 # Caption (schema 9, task 8b)
    stamp = [v for v in doc.Variables if v.Name.lower().startswith("sk") and "|" in str(v.Value)]
    assert stamp, [v.Name for v in doc.Variables]
    stamp[0].Value = "8|" + stamp[0].Value.split("|", 1)[1]
    word.Run("SK_EnsureStylesActive")
    assert doc.Styles("SK Judul Non-Bab").NextParagraphStyle.NameLocal == "SK Isi 1"
    assert doc.Styles(-35).NextParagraphStyle.NameLocal == "SK Isi 1"


@pytest.mark.parametrize("base, presets, level2_next, level3_next", [
    ("umum", {}, "SK Isi 1", "SK Isi 1"),                  # most guides: body starts at the left margin
    ("kampus-upi", {}, "SK Isi 1", "SK Isi 1"),            # UPI 2019 hlm. 36, 54
    ("kampus-uinsuka-pai", {}, "SK Isi 2", "SK Isi 3"),    # UIN SuKa PAI 2025: aligned with the title text
    ("kampus-upi", {"underHeading": "headingText"}, "SK Isi 2", "SK Isi 3"),   # Setup choice (owner round 4)
    ("kampus-uinsuka-pai", {"underHeading": "margin"}, "SK Isi 1", "SK Isi 1"),
])
def test_enter_after_subheading_follows_the_guide(word, new_doc, base, presets, level2_next, level3_next):
    """body.underHeading: "margin" (default) or "headingText" (docs/research/pedoman/), or the
    Setup Dokumen choice "Isi di bawah sub-bab"."""
    doc = new_doc(["Pendahuluan", "Latar", "Sub"])
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": presets, "overrides": {}}))
    for i, action in ((1, "heading.1"), (2, "heading.2"), (3, "heading.3")):
        doc.Paragraphs(i).Range.Select()
        word.Run("SK_Run", action)
    assert doc.Styles(-3).NextParagraphStyle.NameLocal == level2_next
    assert doc.Styles(-4).NextParagraphStyle.NameLocal == level3_next
    doc.Paragraphs(2).Range.Select()
    word.Selection.EndKey(5)
    word.Selection.TypeParagraph()
    assert doc.Paragraphs(3).Style.NameLocal == level2_next


# Task 8b (owner round 3): "some commands go to centre although I want to continue writing".
# Every paragraph style SkripsiKit defines or modifies that is centred under a profile: Enter at the
# end of such a paragraph continues in ordinary body text, never centred.
CENTRED_CANDIDATES = ["SK Judul Non-Bab", "SK Subjudul", "SK Gambar", "SK Sumber", "SK Isi Tabel",
                      "SK Kutipan", "SK Daftar Pustaka", "SK Abstrak"]
BASES = ["umum"] + sorted(p.stem for p in (ROOT / "profiles" / "format").glob("kampus-*.json"))


@pytest.mark.parametrize("base", BASES)
def test_enter_after_every_centred_style_gives_body_text(word, new_doc, base):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": {}, "overrides": {}}))
    names = CENTRED_CANDIDATES + [doc.Styles(i).NameLocal for i in [-35] + [-1 - k for k in range(1, 10)]]
    centred = [n for n in names if doc.Styles(n).ParagraphFormat.Alignment == 1]
    assert {"SK Judul Non-Bab", "SK Gambar"} <= set(centred)
    for name in centred:
        doc.Content.Text = "Judul"
        p = doc.Paragraphs(1)
        p.Style = doc.Styles(name)
        p.Range.Select()
        word.Selection.EndKey(6)
        word.Selection.TypeParagraph()
        new = doc.Paragraphs(2)
        assert new.Style.NameLocal.startswith("SK Isi "), (name, new.Style.NameLocal)
        assert new.Alignment != 1 and not new.PageBreakBefore, name
        assert new.Range.ListFormat.ListString == "", name


SK_PLAIN = ["SK Isi %d" % i for i in range(1, 10)] + ["SK Poin 1", "SK Kutipan", "SK Abstrak"]


def _plain_like_normal(doc):
    n = doc.Styles(-1)
    for nm in SK_PLAIN:
        st = doc.Styles(nm)
        assert st.ParagraphFormat.Alignment == n.ParagraphFormat.Alignment, nm
        assert not st.Font.Bold and st.Font.Size == n.Font.Size, nm
    assert doc.Styles("SK Isi 1").ParagraphFormat.FirstLineIndent == n.ParagraphFormat.FirstLineIndent


def test_styles_made_at_a_centred_cover_line_are_not_centred(word, new_doc):
    """Owner round 4: Styles.Add copies the caret's formatting; the first Ctrl+1 typed after a centred,
    bold cover line made every SK Isi style centred, so Enter after the title typed centred text."""
    doc = new_doc(["TUGAS BIOTEKNOLOGI", "Pendahuluan"])
    p = doc.Paragraphs(1)
    p.Alignment = 1
    p.FirstLineIndent = 0
    p.Range.Font.Bold = True
    p.Range.Font.Size = 16
    p.Range.Select()
    word.Selection.Collapse(1)
    word.Run("SK_Run", "heading.1")
    assert doc.Styles(-1).ParagraphFormat.Alignment == 3            # justified body (profile)
    _plain_like_normal(doc)


def test_restyling_repairs_centred_body_styles(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    for nm in SK_PLAIN:                                            # as an older version left them
        doc.Styles(nm).ParagraphFormat.Alignment = 1
        doc.Styles(nm).Font.Bold = True
    doc.Styles("SK Isi 1").ParagraphFormat.FirstLineIndent = -36
    doc.Variables("SkripsiKit.Applied").Value = "11|old"           # styled by the previous schema
    word.Run("SK_Run", "body.1")
    _plain_like_normal(doc)


# Owner rule (2026-11-28): a title and its gaps follow the body spacing unless the guide states a value.
# A stated gap of N spasi adds (N - line spacing of the paragraph above) x 1.15 x 12 pt, in half points.
def test_titles_follow_body_spacing_when_guide_is_silent(word, new_doc):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", SPEC_UMUM)
    for idx in (-2, -3, -4):
        pf = doc.Styles(idx).ParagraphFormat
        assert (pf.LineSpacingRule, pf.SpaceBefore, pf.SpaceAfter) == (1, 0, 0)
    for name in ("SK Judul Non-Bab", "SK Subjudul"):
        pf = doc.Styles(name).ParagraphFormat
        assert (pf.LineSpacingRule, pf.SpaceAfter) == (1, 0)
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"spacing": "2"}, "overrides": {}}))
    assert doc.Styles(-3).ParagraphFormat.LineSpacingRule == 2


@pytest.mark.parametrize("base,idx,expected", [
    ("kampus-uii-pai", -2, (2, 0, 27.5)),     # body 2; BAB title to subbab 4 spasi
    ("kampus-uii-pai", -3, (2, 0, 0)),        # subbab to text 2 spasi = body
    ("kampus-ipb", -3, (0, 14, 0)),           # body 1; subbab 2 spasi below the paragraph above
    ("kampus-ipb", -4, (0, 7, 0)),            # sub-subbab 1,5 spasi above
    ("kampus-ub-ft", -3, (0, 0, 7)),          # titles 1 spasi in a 1,5 body: gap to the text stays 1,5
    ("kampus-unair-fst", -2, (0, 0, 27.5)),   # BAB to title 1 spasi; title to subbab 2 x 1,5 spasi
])
def test_stated_title_gaps(word, new_doc, base, idx, expected):
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": {}, "overrides": {}}))
    pf = doc.Styles(idx).ParagraphFormat
    assert (pf.LineSpacingRule, pf.SpaceBefore, pf.SpaceAfter) == expected
