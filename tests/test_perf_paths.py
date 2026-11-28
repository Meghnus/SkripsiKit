"""Owner 2026-11-28: SkripsiKit must feel light on a big document in a visible Word. The whole-document
actions were reworked (no per-paragraph Paragraph.X reads, no walk over every field, Find for the chapter
titles, no doc.Paragraphs(idx) per remap item). These tests pin the behaviour that must not drift; the
timings are measured by tools/perf_probe.py on a synthetic 390-page thesis (tools/perf_doc.py)."""
import json
import re

from conftest import ROOT, cursor_in_para, para_text, run

VBA = ROOT / "src" / "vba"


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def chapters(word, new_doc, extra=()):
    doc = new_doc(["Pendahuluan", "Latar", "Struktur", "isi", "Metode", "Alur"] + list(extra))
    setup(word)
    for i, a in [(1, "heading.1"), (2, "heading.2"), (5, "heading.1")]:
        cursor_in_para(doc, i)
        run(word, a)
    for i in (3, 6):
        cursor_in_para(doc, i)
        run(word, "caption.figure")
    return doc


def last_blank(doc):
    doc.Content.InsertParagraphAfter()
    return doc.Paragraphs.Count


def pagerefs(rng):
    return [f for f in rng.Fields if f.Type == 37]


# ---------------- fields.update does not rebuild the lists' own fields one by one ----------------

def test_update_all_rebuilds_the_lists_once_and_keeps_every_entry(word, new_doc):
    doc = chapters(word, new_doc)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    cursor_in_para(doc, last_blank(doc))
    run(word, "list.figures")
    toc_before = doc.TablesOfContents(1).Range.Text
    n_refs = len(pagerefs(doc.TablesOfContents(1).Range))
    assert n_refs >= 3 and "Gambar 2.1" in doc.TablesOfFigures(1).Range.Text
    msg = run(word, "fields.update")
    assert msg == "", msg                                  # nothing skipped, nothing failed
    assert doc.TablesOfContents.Count == 1 and doc.TablesOfFigures.Count == 1
    assert doc.TablesOfContents(1).Range.Text == toc_before
    assert len(pagerefs(doc.TablesOfContents(1).Range)) == n_refs
    lines = [ln for ln in doc.TablesOfContents(1).Range.Text.split("\r") if ln.strip()]
    assert all(re.search(r"\d\s*$", ln) for ln in lines), lines      # every entry still ends in a page number


def test_update_all_follows_a_changed_heading_in_the_list(word, new_doc):
    doc = chapters(word, new_doc)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    h = [i for i in range(1, doc.Paragraphs.Count + 1) if para_text(doc, i).strip() == "Latar"][0]
    doc.Paragraphs(h).Range.InsertBefore("Baru ")
    run(word, "fields.update")
    assert "Baru Latar" in doc.TablesOfContents(1).Range.Text


def test_update_all_leaves_a_locked_list_alone(word, new_doc):
    doc = chapters(word, new_doc)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    before = doc.TablesOfContents(1).Range.Text
    doc.TablesOfContents(1).Range.Fields(1).Locked = True
    h = [i for i in range(1, doc.Paragraphs.Count + 1) if para_text(doc, i).strip() == "Latar"][0]
    doc.Paragraphs(h).Range.InsertBefore("Baru ")
    msg = run(word, "fields.update")
    assert "terkunci" in msg
    assert doc.TablesOfContents(1).Range.Text == before and "Baru" not in before


def test_update_all_still_updates_the_footer_story(word, new_doc):
    doc = new_doc(["Satu"])
    setup(word)
    for _ in range(2):
        doc.Content.InsertAfter("\f")
    f = doc.Sections(1).Footers(1).Range.Fields.Add(doc.Sections(1).Footers(1).Range, 26)     # NUMPAGES
    f.Result.Text = "9"
    doc.Repaginate()
    pages = str(doc.ComputeStatistics(2))
    assert pages != "9"
    run(word, "fields.update")
    assert doc.Sections(1).Footers(1).Range.Fields(1).Result.Text.strip() == pages


def test_empty_list_stays_blank_until_a_caption_exists(word, new_doc):
    doc = new_doc(["Pendahuluan", "Struktur", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 3)
    msg = run(word, "list.figures")
    assert "belum ada caption" in msg
    assert doc.TablesOfFigures(1).Range.Text.strip() == ""
    cursor_in_para(doc, 2)
    run(word, "caption.figure")
    run(word, "fields.update")
    assert "Gambar 1.1" in doc.TablesOfFigures(1).Range.Text


def test_list_found_again_through_the_tables_of_figures(word, new_doc):
    doc = chapters(word, new_doc)
    cursor_in_para(doc, last_blank(doc))
    run(word, "list.figures")
    msg = run(word, "list.figures")
    assert "sudah ada" in msg and doc.TablesOfFigures.Count == 1


# ---------------- chapter and title lists by Find ----------------

def test_title_list_orders_chapters_and_non_chapter_titles(word, new_doc):
    doc = new_doc(["Kata Pengantar", "x", "Pendahuluan", "y", "Daftar Isi", "", "Metode", "z"])
    setup(word)
    for i, a in [(1, "title.nonchapter"), (3, "heading.1"), (5, "title.nonchapter"), (6, "title.nonchapter"),
                 (7, "heading.1")]:
        cursor_in_para(doc, i)
        run(word, a)
    doc.Paragraphs(6).Range.InsertBefore("")                 # the empty non-chapter paragraph is no title
    lines = word.Run("SK_TitleListText").split("\n")
    kinds = [ln.split("|")[1] for ln in lines]
    assert kinds == ["NONBAB", "BAB", "NONBAB", "BAB"], lines
    assert "kata pengantar" in lines[0].lower() and "metode" in lines[3].lower()


def test_style_find_ignores_leftover_find_settings(word, new_doc):
    """Word keeps Find settings between callers (they are the Find dialog's too): a leftover formatting
    search, such as the EYD checker's "no proofing" one, must not narrow the chapter / title lists."""
    doc = new_doc(["Kata Pengantar", "x", "Pendahuluan", "y", "Metode", "z"])
    setup(word)
    for i, a in [(1, "title.nonchapter"), (3, "heading.1"), (5, "heading.1")]:
        cursor_in_para(doc, i)
        run(word, a)
    f = doc.Content.Find
    try:
        f.ClearFormatting()
        f.Format = True
        f.NoProofing = True                                   # what a marks run leaves behind
        lines = word.Run("SK_TitleListText").split("\n")
        assert [ln.split("|")[1] for ln in lines] == ["NONBAB", "BAB", "BAB"], lines
    finally:
        f.NoProofing = 9999999
        f.ClearFormatting()
        f.Format = False


def test_auto_chapter_still_starts_every_chapter_in_a_section(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi a", "Metode", "isi b", "Penutup", "isi c"])
    setup(word)
    for i in (1, 3, 5):
        cursor_in_para(doc, i)
        run(word, "heading.1")
    run(word, "page.autoChapter")
    assert doc.Sections.Count == 3


# ---------------- static guards against the slow patterns ----------------

def src(name):
    return (VBA / name).read_text(encoding="ascii")


def proc(text, name):
    m = re.search(rf"(?:Public |Private )?(?:Sub|Function) {name}\((?:.|\n)*?\nEnd (?:Sub|Function)", text)
    assert m, name
    return m.group(0)


def code_of(text):
    return "\n".join(re.sub(r"'.*$", "", ln) for ln in text.splitlines())


def test_whole_document_actions_avoid_the_slow_reads():
    # Paragraph.LeftIndent / .OutlineLevel / .Alignment cost tens of ms per call in a visible Word on a long
    # document; Paragraph.Format.X and Range based reads do not.
    for name, fn in (("modSame.bas", "SameBody"), ("modSame.bas", "ResetKeepingLook"),
                     ("modRemap.bas", "ShouldSkip"), ("modStyles.bas", "HasOldTitles")):
        body = re.sub(r"\.Format\.\w+", "", code_of(proc(src(name), fn)))
        assert not re.search(r"(pr|para)\.(LeftIndent|FirstLineIndent|RightIndent|OutlineLevel|Alignment|"
                             r"SpaceBefore|SpaceAfter|KeepWithNext|KeepTogether|PageBreakBefore|LineSpacing)",
                             body), (name, fn)
    assert "Paragraphs.OutlineLevel" in proc(src("modStyles.bas"), "HasOldTitles")


def test_update_all_fields_does_not_walk_doc_fields():
    text = src("modTOC.bas")
    for fn in ("UpdateAllFields", "BlankEmptyCaptionLists"):
        assert "In doc.Fields" not in code_of(proc(text, fn)), fn
    assert "In doc.Fields" not in code_of(proc(text, "TocLocked"))
    assert "TocFieldOf(toc)" in code_of(proc(text, "TocLocked"))
    one = code_of(proc(text, "TocFieldOf"))                       # the walks are only fallbacks, in this order
    assert one.index("r.Fields(1)") < one.index("In r.Fields") < one.index("In d.Fields")
    assert "In doc.Fields" not in code_of(proc(src("modCaptions.bas"), "HasCaptionOf"))


def test_chapter_lists_use_a_find_not_a_walk():
    pn = src("modPageNum.bas")
    for fn in ("ChapterParagraphs", "TitleParagraphs"):
        body = code_of(proc(pn, fn))
        assert "StyleParagraphs" in body and "In doc.Paragraphs" not in body, fn
    toc = src("modTOC.bas")
    for fn in ("RepairChapterFields", "MoveChapterFieldsToStart"):
        body = code_of(proc(toc, fn))
        assert "StyleParagraphs" in body and "In doc.Paragraphs" not in body, fn


def test_remap_apply_goes_to_the_recorded_position():
    text = src("modRemap.bas")
    body = code_of(proc(text, "RemapApply"))
    assert "ParaOfItem(" in body and "doc.Paragraphs(" not in body
    scan = code_of(proc(text, "RemapPreview"))
    assert scan.count("NotePos i, para") >= 6                 # every kind of item records where it sits


def test_style_find_is_self_contained():
    body = code_of(proc(src("modHeadings.bas"), "StyleParagraphs"))
    for needle in ("NoProofing", "prevEnd", "RestoreStyleFind", "SaveFind", ".Format = True", ".ClearFormatting"):
        assert needle in body, needle
    assert "Format = False" in code_of(proc(src("modHeadings.bas"), "RestoreStyleFind"))


def test_remap_commit_ends_busy_once():
    body = code_of(proc(src("modRemap.bas"), "RemapCommit"))
    assert body.index("busyOn = False") > body.index("BusyEnd")
    assert body.index("busyOn = False") < body.index("RemapCommit = True")


# ---------------- review round: lists whose entries hold fields, hidden titles, the user's Find settings

def test_list_with_nested_fields_is_found_blanked_and_updated(word, new_doc):
    doc = chapters(word, new_doc)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    cursor_in_para(doc, last_blank(doc))
    run(word, "list.figures")
    assert len(pagerefs(doc.TablesOfFigures(1).Range)) >= 2          # entries carry PAGEREF / HYPERLINK fields
    assert "sudah ada" in run(word, "list.figures")                   # found again through its field
    assert doc.TablesOfFigures.Count == 1
    for f in [f for f in doc.Fields if f.Type == 12 and "SKBAB" not in f.Code.Text.upper()]:
        f.Delete()                                                    # no caption left: the list blanks
    run(word, "fields.update")
    assert "Gambar" not in doc.TablesOfFigures(1).Range.Text


def test_field_stretches_leave_every_list_out(word, new_doc):
    doc = chapters(word, new_doc)
    cursor_in_para(doc, 1)
    run(word, "toc.insert")
    cursor_in_para(doc, last_blank(doc))
    run(word, "list.figures")
    spans = [tuple(int(x) for x in p.split("-")) for p in word.Run("SK_FieldStretches").split(";")]
    lists = [doc.TablesOfContents(1).Range, doc.TablesOfFigures(1).Range]
    for r in lists:
        assert not any(a < r.End and b > r.Start for a, b in spans), (spans, r.Start, r.End)
    for f in doc.Fields:                                              # no TOC field is walked by the pass
        if f.Type == 13:
            at = f.Code.Start - 1
            assert not any(a <= at < b for a, b in spans), at
    assert not word.Run("SK_UpdatableField", 13)


def test_hidden_heading_still_counts_as_a_title(word, new_doc):
    doc = new_doc(["Kata Pengantar", "x", "Pendahuluan", "y", "Metode", "z"])
    setup(word)
    for i, a in [(1, "title.nonchapter"), (3, "heading.1"), (5, "heading.1")]:
        cursor_in_para(doc, i)
        run(word, a)
    view = doc.ActiveWindow.View
    shown = view.ShowHiddenText
    try:
        doc.Paragraphs(3).Range.Font.Hidden = True
        doc.Paragraphs(1).Range.Font.Hidden = True
        view.ShowHiddenText = False
        lines = word.Run("SK_TitleListText").split("\n")
        assert [ln.split("|")[1] for ln in lines] == ["NONBAB", "BAB", "BAB"], lines
        doc.Paragraphs(3).Range.Fields(1).Delete()                      # chapter field of the hidden title gone
        run(word, "numbering.update")
        assert any("SKBAB" in f.Code.Text.upper() for f in doc.Paragraphs(3).Range.Fields)
        assert view.ShowHiddenText is False or view.ShowHiddenText == 0   # the view stays as the user had it
    finally:
        view.ShowHiddenText = shown


def test_users_find_settings_survive_the_title_list(word, new_doc):
    doc = chapters(word, new_doc)
    f = word.Selection.Find                                           # the Find dialog's settings
    f.ClearFormatting()
    f.Text = "contoh"
    f.Forward = False
    f.Wrap = 1
    f.MatchCase = True
    f.MatchWildcards = False
    try:
        word.Run("SK_TitleListText")
        g = word.Selection.Find
        assert (g.Text, g.Forward, g.Wrap, g.MatchCase, g.Format) == ("contoh", False, 1, True, False)
    finally:
        f.Text = ""
        f.Forward = True
        f.Wrap = 0
        f.MatchCase = False
