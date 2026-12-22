"""Footnote format (profile key `footnote`): note-text indent and spacing in the Footnote Text style, and
numbering that runs through the document or restarts in every chapter (modFootnotes)."""
import json

import pytest

from conftest import cursor_in_para, run
from test_pagenum import apply, chapter_doc, check_auto_chapter, fields_by_section, pages, rendered

CM = 28.3465
WD_RESTART_CONTINUOUS, WD_RESTART_SECTION = 0, 1
CHAPTERS = ["Pendahuluan", "isi satu", "Tinjauan", "isi dua", "isi tiga", "Metode", "isi empat"]


def setup(word, **footnote):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {},
                                          "overrides": {"footnote": footnote} if footnote else {}}))


def note(doc, idx, text="catatan"):
    r = doc.Paragraphs(idx).Range
    fn = doc.Footnotes.Add(doc.Range(r.End - 1, r.End - 1))
    fn.Range.Text = text          # Footnotes.Add ignores Text through late-bound COM
    return fn


def shown(doc):
    """The number Word prints for every footnote (a NOTEREF field reads it), in document order."""
    out = []
    for i in range(1, doc.Footnotes.Count + 1):
        nm = f"skfn{i}"
        doc.Bookmarks.Add(nm, doc.Footnotes(i).Reference)
        end = doc.Content.End - 1
        fld = doc.Fields.Add(doc.Range(end, end), -1, f"NOTEREF {nm}", False)
        fld.Update()
        out.append(fld.Result.Text)
        fld.Delete()
        doc.Bookmarks(nm).Delete()
    return out


def approx(a, b, tol=0.6):
    return abs(a - b) <= tol


def chapters_with_notes(word, new_doc):
    """BAB I (one note), BAB II (two notes), BAB III (one note); chapters only break the page."""
    doc = new_doc(CHAPTERS)
    setup(word)
    apply(word, doc, [(1, "heading.1"), (3, "heading.1"), (6, "heading.1")])
    for i in (2, 4, 5, 7):
        note(doc, i)
    return doc


def test_footnote_style_indent_and_spacing(word, new_doc):
    doc = new_doc(["isi"])
    setup(word, firstLineIndent=1.5, spaceAfter=6)
    pf = doc.Styles(-30).ParagraphFormat                    # Footnote Text
    assert approx(pf.FirstLineIndent, 1.5 * CM) and approx(pf.LeftIndent, 0)
    assert pf.SpaceAfter == 6
    setup(word, hanging=0.75)                               # number at the margin, wrapped lines under the text
    pf = doc.Styles(-30).ParagraphFormat
    assert approx(pf.LeftIndent, 0.75 * CM) and approx(pf.FirstLineIndent, -0.75 * CM)
    assert pf.SpaceAfter == 0


def test_continuous_numbering_counts_through_the_chapters(word, new_doc):
    doc = chapters_with_notes(word, new_doc)
    assert shown(doc) == ["1", "2", "3", "4"]
    assert doc.Sections.Count == 1                          # continuous makes no sections


def test_per_chapter_restarts_in_every_chapter(word, new_doc):
    doc = chapters_with_notes(word, new_doc)
    n_pages, n_paras = pages(doc), doc.Paragraphs.Count
    setup(word, restart="perChapter")
    assert shown(doc) == ["1", "1", "2", "1"]               # the note in BAB II is number 1
    assert doc.Sections.Count == 3
    h1 = doc.Styles(-2).NameLocal
    for sec in doc.Sections:
        assert sec.Range.Paragraphs(1).Style.NameLocal == h1
        assert sec.Range.FootnoteOptions.NumberingRule == WD_RESTART_SECTION
    assert pages(doc) == n_pages and doc.Paragraphs.Count == n_paras     # no blank page, no text change
    note(doc, 3)                                            # a note added later in BAB II
    assert shown(doc) == ["1", "1", "2", "3", "1"]


def test_switching_back_to_continuous(word, new_doc):
    doc = chapters_with_notes(word, new_doc)
    setup(word, restart="perChapter")
    setup(word)
    assert shown(doc) == ["1", "2", "3", "4"]
    assert all(s.Range.FootnoteOptions.NumberingRule == WD_RESTART_CONTINUOUS for s in doc.Sections)


def test_new_chapter_gets_its_own_count(word, new_doc):
    doc = new_doc(CHAPTERS[:5])
    setup(word, restart="perChapter")
    apply(word, doc, [(1, "heading.1")])
    note(doc, 2)
    note(doc, 4)
    assert shown(doc) == ["1", "2"]
    apply(word, doc, [(3, "heading.1")])                    # BAB II made with Ctrl+1
    assert doc.Sections.Count == 2
    assert shown(doc) == ["1", "1"]


def test_section_inside_the_first_chapter_keeps_counting(word, new_doc):
    """A section break inside BAB I (as a landscape page makes) continues the chapter's notes."""
    doc = new_doc(["Pendahuluan", "isi satu", "isi dua", "Tinjauan", "isi tiga"])
    setup(word, restart="perChapter")
    apply(word, doc, [(1, "heading.1"), (4, "heading.1")])
    for i in (2, 3, 5):
        note(doc, i)
    cursor_in_para(doc, 3)
    assert run(word, "section.break") == ""                 # no warning
    assert doc.Sections.Count == 3
    assert shown(doc) == ["1", "2", "1"]
    note(doc, 2, "catatan baru")                            # added later before the break: Perbarui renumbers
    run(word, "fields.update")
    assert shown(doc) == ["1", "2", "3", "1"]


def test_section_inside_a_later_chapter_is_reported(word, new_doc):
    """Word cannot continue BAB II's count in a section of its own (a continuous section counts every
    earlier note of the document): its notes restart at 1 and the user is told."""
    doc = chapters_with_notes(word, new_doc)
    note(doc, 2, "catatan kedua")                           # BAB I: two notes, BAB II: one before the break
    setup(word, restart="perChapter")
    cursor_in_para(doc, 5)
    msg = run(word, "section.break")
    assert doc.Sections.Count == 4
    assert shown(doc) == ["1", "2", "1", "1", "1"]          # BAB II would need 2 after the break
    assert msg.startswith("1 catatan kaki ada di section di tengah bab")


def test_commands_with_the_cursor_in_a_footnote(word, new_doc):
    """Right after typing a note the cursor is in the note. A visible Word refuses section and
    page-number work there (4605 "the object refers to a footnote"; Setup Dokumen was left half
    applied); a hidden Word does not, so this pins the cure: the commands work from the note's
    reference and give the cursor back to the note."""
    doc = chapters_with_notes(word, new_doc)
    apply(word, doc, [(2, "page.roman")])                   # a page mark: new chapter sections renumber pages
    doc.Footnotes(3).Range.Select()
    spec = json.dumps({"base": "umum", "presets": {}, "overrides": {"footnote": {"restart": "perChapter"}}})
    assert word.Run("SK_ApplySetupSafe", spec) is True
    assert word.Selection.StoryType == 2 and word.Selection.Footnotes(1).Index == 3
    assert shown(doc) == ["1", "1", "2", "1"]
    for action in ("page.autoChapter", "numbering.update", "page.arabicBottom"):
        doc.Footnotes(3).Range.Select()
        assert "gagal" not in run(word, action), action
        assert word.Selection.StoryType == 2, action


def test_undo_after_setup_brings_back_the_previous_setup(word, new_doc):
    """Ctrl+Z after Setup Dokumen undid the page setup and the footnote numbering but not the setup the
    document stores (Word does not undo document variables): the form showed the undone choice and the
    next command applied it again. Now the stored setup follows the Undo."""
    doc = chapters_with_notes(word, new_doc)
    before = doc.Variables("SkripsiKit.Profile").Value
    per = json.dumps({"base": "umum", "presets": {}, "overrides": {"footnote": {"restart": "perChapter"}}})
    assert word.Run("SK_ApplySetupSafe", per) is True
    doc.Undo()
    run(word, "numbering.update")                           # Perbarui, the next SkripsiKit command
    assert doc.Variables("SkripsiKit.Profile").Value == before
    assert shown(doc) == ["1", "2", "3", "4"]


@pytest.mark.parametrize("lost", ["typed chapter number", "first paragraph deleted", "everything retyped"])
def test_the_setup_stays_when_the_first_text_is_deleted(word, new_doc, lost):
    """Setup's undo bookmark sits at the start of the document and goes with the first text. The next
    command took that for an undone Setup and brought the default guideline back without a word."""
    doc = new_doc(["Bab 1", "Judul", "Isi"])
    spec = {"base": "kampus-upi", "presets": {"caption": "sequential"}, "overrides": {}}
    assert word.Run("SK_ApplySetupSafe", json.dumps(spec)) is True
    stored = doc.Variables("SkripsiKit.Profile").Value
    if lost == "typed chapter number":
        cursor_in_para(doc, 1)
        run(word, "heading.1")
    elif lost == "first paragraph deleted":
        doc.Paragraphs(1).Range.Delete()
    else:
        doc.Content.Text = "Teks baru"
    doc.Bookmarks.ShowHidden = True
    assert doc.Bookmarks.Count == 0                         # the case under test
    run(word, "numbering.update")
    assert doc.Variables("SkripsiKit.Profile").Value == stored
    assert word.Run("SK_DocProfileValue", "captions.numbering") == "sequential"


def test_undo_of_the_first_setup_brings_the_default_back(word, new_doc):
    doc = new_doc(["Judul", "Isi"])
    left = doc.PageSetup.LeftMargin
    spec = {"base": "kampus-upi", "presets": {"caption": "sequential"}, "overrides": {}}
    assert word.Run("SK_ApplySetupSafe", json.dumps(spec)) is True
    assert doc.PageSetup.LeftMargin != left
    doc.Undo()
    assert doc.PageSetup.LeftMargin == left
    run(word, "numbering.update")
    assert word.Run("SK_DocProfileValue", "captions.numbering") == "perChapter"


def test_list_of_figures_stays_before_the_chapter_section(word, new_doc):
    """Per-chapter notes make BAB I a section at once, so "DAFTAR GAMBAR" just before it ends with the
    section break: the list goes under that title, not onto BAB I's first page."""
    doc = new_doc(["DAFTAR GAMBAR", "Pendahuluan", "isi satu", "gambar"])
    setup(word, restart="perChapter")
    apply(word, doc, [(1, "title.nonchapter"), (2, "heading.1"), (4, "caption.figure")])
    assert doc.Sections.Count == 2
    r = doc.Paragraphs(1).Range
    r.MoveEnd(1, -1)
    r.Collapse(0)
    r.Select()                                              # end of the title, as after clicking there
    run(word, "list.figures")
    assert doc.TablesOfFigures.Count == 1
    assert doc.TablesOfFigures(1).Range.Sections(1).Index == 1
    assert doc.Sections(2).Range.Paragraphs(1).Style.NameLocal == doc.Styles(-2).NameLocal


def page_layout(doc):
    return ([n for _, n in rendered(doc)], fields_by_section(doc),
            [(s.PageSetup.DifferentFirstPageHeaderFooter, s.Headers(1).PageNumbers.RestartNumberingAtSection)
             for s in doc.Sections])


def test_auto_chapter_page_numbers_unchanged_by_per_chapter(word, new_doc):
    doc = chapter_doc(word, new_doc)
    apply(word, doc, [(2, "page.autoChapter")])
    check_auto_chapter(doc)
    before = page_layout(doc)
    setup(word, restart="perChapter")
    assert doc.Sections.Count == 4 and pages(doc) == 4
    assert page_layout(doc) == before


def test_marked_page_numbers_and_toc_unchanged_by_per_chapter(word, new_doc):
    """Chapters split into sections under a "from this page" mark keep their page numbers and the
    Daftar Isi its page numbers."""
    doc = new_doc(["", "Pendahuluan", "a", "Tinjauan", "b", "Metode", "c"])
    setup(word)
    apply(word, doc, [(2, "heading.1"), (4, "heading.1"), (6, "heading.1"), (1, "toc.insert")])
    page = doc.Paragraphs.Count - 5                         # "Pendahuluan" after the Daftar Isi paragraphs
    apply(word, doc, [(page, "page.arabicBottom"), (1, "fields.update")])
    before = [n for _, n in rendered(doc)]
    toc = doc.TablesOfContents(1).Range.Text
    sections = doc.Sections.Count
    setup(word, restart="perChapter")
    run(word, "fields.update")
    assert doc.Sections.Count == sections + 2
    assert [n for _, n in rendered(doc)] == before
    assert doc.TablesOfContents(1).Range.Text == toc
