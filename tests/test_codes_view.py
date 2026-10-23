"""R36: every action must work with field-code view ON (the owner's Alt+F9 state); R43: afterwards
the window shows field results, not codes."""
import json
import threading

import pytest

from conftest import cursor_in_para, run, write_png
from killauto import kill_automation_word


class Hang(Exception):
    pass


def with_watchdog(seconds, fn):
    """Run fn; if Word spins longer than `seconds` kill only the automation Word (the call then
    fails with an RPC error that is reported as a hang)."""
    fired = []

    def kill():
        fired.append(1)
        kill_automation_word()
    t = threading.Timer(seconds, kill)
    t.start()
    try:
        return fn()
    except Exception as exc:
        if fired:
            raise Hang(f"Word did not return within {seconds}s with field codes ON") from exc
        raise
    finally:
        t.cancel()


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def front_matter_doc(word, new_doc, tmp_path):
    """DAFTAR GAMBAR / DAFTAR TABEL titles, BAB with a picture and caption; codes ON afterwards."""
    doc = new_doc(["DAFTAR GAMBAR", "DAFTAR TABEL", "PENDAHULUAN", "Latar", ""])
    setup(word)
    for i, act in ((1, "title.nonchapter"), (2, "title.nonchapter"), (3, "heading.1"), (4, "heading.2")):
        cursor_in_para(doc, i)
        run(word, act)
    doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, doc.Paragraphs(doc.Paragraphs.Count).Range)
    cursor_in_para(doc, doc.Paragraphs.Count)
    run(word, "caption.figure")
    word.Selection.TypeText("Judul gambar")
    return doc


def blank_after_title(word, doc, title):
    """The documented flow: cursor at the end of the title, Enter (the new paragraph keeps the title style)."""
    for i, p in enumerate(doc.Paragraphs, 1):
        if p.Range.Text.strip() == title:
            cursor_in_para(doc, i)
            word.Selection.EndKey(5)
            word.Selection.TypeParagraph()
            return i + 1
    raise AssertionError(title)


@pytest.mark.parametrize("action", ["list.figures", "list.tables"])
def test_caption_list_with_codes_on_does_not_hang(word, new_doc, tmp_path, action):
    doc = front_matter_doc(word, new_doc, tmp_path)
    doc.ActiveWindow.View.ShowFieldCodes = True
    try:
        blank_after_title(word, doc, "DAFTAR GAMBAR" if action == "list.figures" else "DAFTAR TABEL")
        msg = with_watchdog(60, lambda: run(word, action))
        assert doc.TablesOfFigures.Count == 1, msg
        assert not doc.ActiveWindow.View.ShowFieldCodes, "R43: results view after the action"
    finally:
        doc.ActiveWindow.View.ShowFieldCodes = False


def codes_on(doc):
    doc.ActiveWindow.View.ShowFieldCodes = True


@pytest.mark.parametrize("action", ["toc.insert", "fields.update", "numbering.update", "remap.headings"])
def test_action_survives_codes_on_and_restores_view(word, new_doc, tmp_path, action):
    """R36: each action finishes with field codes ON; R43: the view shows results afterwards."""
    doc = front_matter_doc(word, new_doc, tmp_path)
    blank_after_title(word, doc, "DAFTAR TABEL")
    codes_on(doc)
    try:
        with_watchdog(60, lambda: run(word, action))
        assert not doc.ActiveWindow.View.ShowFieldCodes, action
        if action == "toc.insert":
            assert doc.TablesOfContents.Count == 1
    finally:
        doc.ActiveWindow.View.ShowFieldCodes = False


def test_page_generator_survives_codes_on(word, new_doc, tmp_path):
    doc = front_matter_doc(word, new_doc, tmp_path)
    blank_after_title(word, doc, "DAFTAR TABEL")
    codes_on(doc)
    try:
        assert with_watchdog(60, lambda: word.Run("SK_PageGen", 1, "kananAtas", True, False)) is True
        assert not doc.ActiveWindow.View.ShowFieldCodes
        assert doc.Sections.Count >= 2
    finally:
        doc.ActiveWindow.View.ShowFieldCodes = False


@pytest.mark.parametrize("point, macro", [("titlelist", "SK_TitleListText"), ("pagereset", "SK_PageReset"),
                                          ("remapapplyall", "SK_RemapApplyAll"), ("remapcommit", "SK_RemapCommitAll")])
def test_guarded_procedure_error_restores_view_and_guard(word, new_doc, point, macro):
    """I1: an error inside a procedure that holds the view guard (outside SK_Run) must put the user's
    guard released (results view, R43), so the next action is guarded again."""
    doc = new_doc(["BAB I PENDAHULUAN", "isi"])
    setup(word)
    codes_on(doc)
    try:
        word.Run("SK_SetFailPoint", point)
        result = word.Run(macro)
        if macro == "SK_RemapCommitAll":
            assert result == "ERR:5", result         # RemapCommit still re-raises to its caller
        assert not doc.ActiveWindow.View.ShowFieldCodes, f"{macro}: results view expected"
        assert word.Run("SK_CodesGuardHeld") is False, f"{macro}: guard stuck"
        codes_on(doc)
        got, during, after = word.Run("SK_ProbeGuard").split("|")
        assert (got, during, after) == ("1", "0", "0"), "a later action must still get the guard"
    finally:
        word.Run("SK_SetFailPoint", "")
        doc.ActiveWindow.View.ShowFieldCodes = False


def test_codes_view_restored_after_failed_action(word, new_doc):
    doc = new_doc(["isi"])
    setup(word)
    codes_on(doc)
    try:
        run(word, "sk.fail")
        assert not doc.ActiveWindow.View.ShowFieldCodes
        assert word.Run("SK_CodesGuardHeld") is False
    finally:
        doc.ActiveWindow.View.ShowFieldCodes = False


def test_action_sees_results_view_while_running(word, new_doc):
    """The guard really switches to results for the action: the heading action reads the same text
    whatever the user's view (the SEQ code text would otherwise be part of Range.Text)."""
    doc = new_doc(["PENDAHULUAN", "isi"])
    setup(word)
    codes_on(doc)
    try:
        cursor_in_para(doc, 1)
        run(word, "heading.1")
        cursor_in_para(doc, 1)
        run(word, "heading.1")                       # re-applying must not duplicate the field
        assert doc.Paragraphs(1).Range.Fields.Count == 1
        assert not doc.ActiveWindow.View.ShowFieldCodes
    finally:
        doc.ActiveWindow.View.ShowFieldCodes = False


def test_list_goes_into_a_plain_paragraph_without_blank_leftovers(word, new_doc, tmp_path):
    """B4: the paragraph typed after the title becomes the list's home; no empty title paragraph and no
    extra page break remain, also after Perbarui Semua."""
    doc = front_matter_doc(word, new_doc, tmp_path)
    title_row = blank_after_title(word, doc, "DAFTAR GAMBAR") - 1
    run(word, "list.figures")
    run(word, "fields.update")
    non_bab = [p for p in doc.Paragraphs if p.Style.NameLocal == "SK Judul Non-Bab"]
    assert [p.Range.Text.strip() for p in non_bab] == ["DAFTAR GAMBAR", "DAFTAR TABEL"]
    tof = doc.TablesOfFigures(1).Range
    assert not tof.Paragraphs(1).PageBreakBefore
    title_page = doc.Paragraphs(title_row).Range.Information(3)
    assert tof.Information(3) == title_page, "the list must start on the page of its title"
    assert not any(p.Range.Text.strip() == "" and p.PageBreakBefore for p in doc.Paragraphs)


def test_empty_list_says_so_in_indonesian(word, new_doc):
    doc = new_doc(["DAFTAR TABEL", ""])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "title.nonchapter")
    cursor_in_para(doc, 2)
    msg = run(word, "list.tables")
    assert "belum ada caption" in msg and "Perbarui Semua" in msg
    assert doc.TablesOfFigures.Count == 1
    # no English Word text in the document: the empty list shows nothing, also after Perbarui Semua
    assert "entries found" not in doc.Content.Text
    run(word, "fields.update")
    assert "entries found" not in doc.Content.Text and doc.TablesOfFigures.Count == 1
