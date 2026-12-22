"""page.removeBlank ("Hapus Halaman Kosong"): empty pages go, everything the reader sees stays, one Ctrl+Z undoes it."""
import difflib
import json
import re
import sys
import time

import pytest

from conftest import ROOT, WD_DO_NOT_SAVE, run, write_png

sys.path.insert(0, str(ROOT / "tools"))
import perf_doc  # noqa: E402

LANG = json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))
PAGE_BREAK, SECTION_NEXT = 7, 2


def build(new_doc, *parts):
    """parts: a text = a paragraph, "|" = Ctrl+Enter, "" = Enter, "§" = a section break (next page)."""
    doc = new_doc()
    for i, p in enumerate(parts):
        r = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        if p == "|":
            r.InsertBreak(PAGE_BREAK)
        elif p == "§":
            r.InsertBreak(SECTION_NEXT)
        else:
            r.InsertAfter(p)
            if i < len(parts) - 1:
                doc.Content.InsertParagraphAfter()
    return doc


def pages(doc):
    return doc.ComputeStatistics(2)


def page_of(doc, text):
    r = doc.Content
    assert r.Find.Execute(text), text
    return r.Information(3)


def body(doc):
    """The main text as XML, one tag per line (the rest of the package holds times and session ids)."""
    x = doc.Content.WordOpenXML
    x = re.sub(r' w:rsid\w*="[^"]*"', "", x[x.index("<w:body>"):x.index("</w:body>")])
    return x.replace("><", ">\n<").split("\n")


def same(before, after):
    return "\n".join(difflib.unified_diff(before, after, lineterm="", n=1))


def words(doc):
    return [t for t in doc.Content.Text.replace("\x0c", "\r").split("\r") if t.strip()]


def remove(word, answer=True):
    word.Run("SK_ClearLastAsk")
    word.Run("SK_SetTestAnswer", answer)
    msg = run(word, "page.removeBlank")
    return msg, word.Run("SK_LastAsk")


def test_two_breaks_leave_one_empty_page(word, new_doc):
    doc = build(new_doc, "Satu", "|", "|", "Dua")          # the owner's document of 2026-12-22
    assert pages(doc) == 3
    before = doc.Content.Text
    msg, ask = remove(word)
    assert ask.startswith("Hapus halaman kosong ini?") and "Halaman 2 " in ask
    assert msg == LANG["msg.blank.done"].replace("{0}", "1")
    assert pages(doc) == 2 and page_of(doc, "Dua") == 2     # the first break stays: a new page was wanted
    assert words(doc) == ["Satu", "Dua"]
    doc.Undo()
    assert doc.Content.Text == before and pages(doc) == 3


def test_several_pages_are_one_question(word, new_doc):
    doc = build(new_doc, "Satu", "|", "|", "Dua", "|", "", "", "|", "Tiga", "|", "|", "|", "Empat")
    msg, ask = remove(word)
    assert "Hapus 4 halaman kosong?" in ask and "Halaman 2, 4, 6, dan 7 " in ask
    assert pages(doc) == 4 and [page_of(doc, w) for w in ("Satu", "Dua", "Tiga", "Empat")] == [1, 2, 3, 4]
    doc.Undo()
    assert pages(doc) == 8                                  # one Ctrl+Z for all of them


@pytest.mark.parametrize("n,names", [(2, "2 dan 3"), (5, "2, 3, 4, 5, dan 6"), (9, "2, 3, 4, 5, 6, dan 4 lainnya")])
def test_page_names(word, new_doc, n, names):
    doc = build(new_doc, "Satu", *["|"] * (n + 1), "Dua")
    _, ask = remove(word, answer=False)
    assert f"Halaman {names} " in ask and f"Hapus {n} halaman" in ask
    assert pages(doc) == n + 2


def test_no_leaves_the_document_alone(word, new_doc):
    doc = build(new_doc, "Satu", "|", "|", "Dua")
    before = body(doc)
    msg, ask = remove(word, answer=False)
    assert ask and not msg and not same(before, body(doc))


@pytest.mark.parametrize("parts", [("Satu",), ("Satu", "|", "Dua"), ("", ""), ("|", "|", "")])
def test_nothing_to_remove(word, new_doc, parts):
    doc = build(new_doc, *parts)
    before = doc.Content.Text
    msg, ask = remove(word)
    assert msg == LANG["msg.blank.none"] and not ask and doc.Content.Text == before


def test_first_and_last_page(word, new_doc):
    doc = build(new_doc, "|", "Satu", "|", "", "")
    assert pages(doc) == 3
    remove(word)
    assert pages(doc) == 1 and words(doc) == ["Satu"]


def test_break_before_a_section_break(word, new_doc):
    doc = build(new_doc, "Satu", "|", "", "§", "Dua")
    doc.Sections(1).PageSetup.LeftMargin = 100
    doc.Sections(2).PageSetup.LeftMargin = 50
    assert pages(doc) == 3
    remove(word)
    assert pages(doc) == 2 and doc.Sections.Count == 2 and page_of(doc, "Dua") == 2
    assert [round(s.PageSetup.LeftMargin) for s in doc.Sections] == [100, 50]


def test_break_before_a_title_that_opens_its_page(word, new_doc):
    doc = build(new_doc, "Satu", "|", "", "", "Dua")
    doc.Paragraphs(doc.Paragraphs.Count).PageBreakBefore = True
    assert pages(doc) == 3
    remove(word)
    assert pages(doc) == 2 and page_of(doc, "Dua") == 2 and words(doc) == ["Satu", "Dua"]


@pytest.mark.parametrize("tail", ["end", "section", "title"])
def test_enter_spills_over_a_full_page(word, new_doc, tail):
    doc = build(new_doc, *["Baris"] * 20, "")
    doc.Content.ParagraphFormat.SpaceAfter = 0
    while pages(doc) == 1:                                  # fill page 1 to its last line, then one Enter more
        doc.Paragraphs(1).Range.InsertBefore("Baris\r")
    doc.Paragraphs(1).Range.Font.Italic = True
    if tail != "end":
        doc.Content.InsertParagraphAfter()
        r = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        if tail == "section":
            r.InsertBreak(SECTION_NEXT)
        doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertAfter("Dua")
        if tail == "title":
            doc.Paragraphs(doc.Paragraphs.Count).PageBreakBefore = True
        assert pages(doc) == 3
    n = len(words(doc))
    remove(word)
    assert pages(doc) == (1 if tail == "end" else 2) and len(words(doc)) == n


def test_what_shows_or_matters_keeps_its_page(word, new_doc, tmp_path):
    def middle(doc):
        return doc.Range(doc.GoTo(1, 1, 2).Start, doc.GoTo(1, 1, 2).Start)

    def picture(doc):
        doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, middle(doc))

    def shape(doc):
        doc.Shapes.AddShape(1, 100, 100, 80, 80, middle(doc))

    def bookmark(doc):
        doc.Bookmarks.Add("rujukan", middle(doc))

    def table(doc):
        doc.Tables.Add(middle(doc), 2, 2)

    def hidden(doc):
        r = middle(doc)
        r.InsertAfter("catatan")
        r.Font.Hidden = True

    def number(doc):
        middle(doc).Paragraphs(1).Range.ListFormat.ApplyNumberDefault()

    for add in (picture, shape, bookmark, table, hidden, number):
        doc = build(new_doc, "Satu", "|", "", "|", "Dua")
        add(doc)
        before = doc.Content.Text
        msg, ask = remove(word)
        assert not ask and msg == LANG["msg.blank.none"] and doc.Content.Text == before, add.__name__


def test_outline_with_page_numbers_keeps_its_sections(word, new_doc):
    doc = new_doc()
    word.Run("SK_ApplySetup", json.dumps({"base": "kampus-upi", "presets": {}, "overrides": {}}))
    assert word.Run("SK_InsertOutline", "skripsi", True)
    run(word, "page.autoChapter")
    n, secs, text = pages(doc), doc.Sections.Count, words(doc)
    msg, ask = remove(word)
    assert not ask and msg == LANG["msg.blank.none"]        # nothing SkripsiKit makes itself is an empty page
    r = doc.Content
    assert r.Find.Execute("Sistematika Penulisan")
    end = r.Paragraphs(1).Next().Range.End
    for _ in range(2):
        doc.Range(end, end).InsertBreak(PAGE_BREAK)
    assert pages(doc) > n
    remove(word)
    assert (doc.Sections.Count, words(doc)) == (secs, text)
    assert run(word, "page.removeBlank") == LANG["msg.blank.none"]
    nums = [s.Footers(1).PageNumbers.RestartNumberingAtSection for s in doc.Sections]
    assert any(nums)


def test_big_document_is_quick(word, tmp_path):
    path = tmp_path / "besar.docx"
    perf_doc.write(path, 1100)
    doc = word.Documents.Open(str(path), False, False, False)
    try:
        doc.Activate()
        end = doc.Paragraphs(doc.Paragraphs.Count // 2).Range.End
        for _ in range(2):
            doc.Range(end, end).InsertBreak(PAGE_BREAK)
        n = pages(doc)
        t = time.perf_counter()
        _, ask = remove(word)
        t = time.perf_counter() - t
        print(n, "pages", round(t, 1), "s", ask[:90])
        assert ask and pages(doc) < n and t < 30
    finally:
        doc.Close(WD_DO_NOT_SAVE)


def test_cek_format_lists_them_and_changes_nothing(word, new_doc):
    doc = build(new_doc, "Satu", "|", "|", "Dua", "|", "", "|", "|", "Tiga", "Empat")
    p = doc.Paragraphs(doc.Paragraphs.Count).Range.Start
    for _ in range(3):
        doc.Range(p, p).InsertBreak(PAGE_BREAK)            # three breaks at one place
    before = body(doc)
    run(word, "format.check")
    row = {r["id"]: r for r in json.loads(word.Run("SK_CekJson"))["rows"]}["blankPage"]
    assert row["text"] == "Halaman kosong (5 tempat)" and "Hapus Halaman Kosong" in row["hint"]
    assert not same(before, body(doc))
    assert word.Run("SK_CekGo", 1, 2) == "" and word.Selection.Information(3) == 4
    _, ask = remove(word)
    assert "Hapus 5 halaman kosong?" in ask                 # the button and the check count the same
    run(word, "format.check")
    assert "blankPage" not in [r["id"] for r in json.loads(word.Run("SK_CekJson"))["rows"]]
