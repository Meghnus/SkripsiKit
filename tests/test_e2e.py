"""End-to-end proof (spec 7.2 case 15): a thesis formatted with SkripsiKit keeps its formatting when
opened in a Word that does not have the add-in.

Both Words are started through wordsession.start_word() (crash guard), one after the other (never two
at once), and each is quit in `finally`. The test is marked foreign_word because it owns its Words:
the long-lived session Word of the other tests crashes when another automation Word exits while it
is alive (tests/conftest.py), so this runs before the session Word exists.
"""
import gc
import json
import shutil

import pytest
import pythoncom

from conftest import (DOTM, _forget_addin, _quiet_word, _restore_vbom, _unload_third_party,
                      _unquiet_word, _vbom_value, cursor_in_para, run)
from vbadialog import DialogWatchdog
from vbom import wait_exit
from wordsession import start_word

THESIS = ["Sampul", "Kata Pengantar", "Terima kasih.", "Daftar Isi", "", "BAB I PENDAHULUAN",
          "1.1 Latar Belakang", "Isi latar.", "Struktur organisasi", "BAB II TINJAUAN PUSTAKA",
          "2.1 Teori", "Isi teori.", "Daftar Pustaka", "Penulis. 2020. Buku."]


def _quit(app, pids, guard, vbom_before):
    try:
        app.NormalTemplate.Saved = True
        app.Quit(0)
    finally:
        app = None
        gc.collect()
        _restore_vbom(vbom_before, pids)
        assert wait_exit(pids, 60000)
        if guard is not None:
            guard.stop()


def _build_thesis(out, tmp_path):
    """Format THESIS with the add-in in a private Word and save it as .docx."""
    vbom_before = _vbom_value()
    word, pids, guard = start_word()
    dog = DialogWatchdog(pids).start()
    addin = tmp_path / "addin" / "SkripsiKit.dotm"
    addin.parent.mkdir()
    shutil.copy2(DOTM, addin)
    try:
        word.Visible = False
        word.DisplayAlerts = 0
        _quiet_word(word)
        _unload_third_party(word)
        word.AddIns.Add(str(addin), True)
        word.Run("SK_SetTestMode", True)
        home = tmp_path / "skhome"
        home.mkdir()
        word.Run("SK_SetHome", str(home))
        word.Run("SK_ResetStartedFlag")
        word.Run("SK_Startup")

        doc = word.Documents.Add()
        doc.Content.Text = "\r".join(THESIS)
        doc.Activate()
        # the Setup Dokumen path: the spec the dialog builds when "Umum" is picked and nothing else (C1)
        spec = word.Run("SK_SetupSpecFor", "umum")
        assert json.loads(spec) == {"base": "umum", "presets": {}, "overrides": {}}
        word.Run("SK_ApplySetup", spec)
        cursor_in_para(doc, 1)
        run(word, "remap.headings")
        cursor_in_para(doc, 2)
        run(word, "title.nonchapter")
        cursor_in_para(doc, 4)
        run(word, "title.nonchapter")
        idx = [i for i in range(1, doc.Paragraphs.Count + 1)
               if doc.Paragraphs(i).Range.Text.startswith("Struktur")][0]
        cursor_in_para(doc, idx)
        run(word, "caption.figure")
        cursor_in_para(doc, 5)
        run(word, "toc.insert")
        word.Run("SK_PageGen", 1, "kananAtas", True, False)
        run(word, "fields.update")
        doc.SaveAs2(str(out), 16)
        doc.Close(0)
        assert not dog.messages, dog.messages
    finally:
        dog.stop()
        try:
            _unquiet_word(word)
            _forget_addin(word, addin)
        finally:
            _quit(word, pids, guard, vbom_before)


PAGE = 33
WD_ADJ_PAGE = 1          # wdActiveEndAdjustedPageNumber


def _find(d, text):
    """The body paragraph starting with text (TOC entries skipped)."""
    toc_styles = {d.Styles(-20 - k).NameLocal for k in range(9)}
    for i in range(1, d.Paragraphs.Count + 1):
        if d.Paragraphs(i).Style.NameLocal in toc_styles:
            continue
        if d.Paragraphs(i).Range.Text.lstrip("\x0b").upper().startswith(text.upper()):
            return d.Paragraphs(i)
    raise AssertionError(f"paragraph {text!r} not found")


def _page_fields(r):
    return sum(1 for f in r.Fields if f.Type == PAGE)


def _field_alignment(r):
    for para in r.Paragraphs:
        if _page_fields(para.Range):
            return para.Alignment
    return None


def _shown_number(para):
    r = para.Range
    r.Collapse(1)
    return r.Information(WD_ADJ_PAGE)


def _check_layout(d):
    """Spec 7.2 case 15 / final review I9: styles, sections and page numbers read back in plain Word."""
    h1 = d.Styles(-2)
    assert h1.Font.Bold and not h1.Font.AllCaps and h1.Font.Name == "Times New Roman" and h1.Font.Size == 12
    assert h1.ParagraphFormat.PageBreakBefore and h1.ParagraphFormat.Alignment == 1
    h2 = d.Styles(-3)
    assert h2.Font.Bold and not h2.ParagraphFormat.PageBreakBefore
    assert d.Styles(-1).ParagraphFormat.LineSpacingRule == 1                  # 1.5 lines
    d.Repaginate()
    cover = d.Sections(1)
    assert sum(_page_fields(cover.Headers(i).Range) + _page_fields(cover.Footers(i).Range) for i in (1, 2, 3)) == 0
    front = _find(d, "Kata Pengantar").Range.Sections(1)
    assert front.Index > cover.Index
    pn = front.Footers(1).PageNumbers
    assert pn.NumberStyle == 2 and pn.RestartNumberingAtSection and pn.StartingNumber == 1   # i, ii, iii
    assert _page_fields(front.Footers(1).Range) == 1 and _field_alignment(front.Footers(1).Range) == 1
    assert not front.PageSetup.DifferentFirstPageHeaderFooter
    assert _shown_number(_find(d, "Kata Pengantar")) == 1
    bab1 = _find(d, "PENDAHULUAN")
    s1 = bab1.Range.Sections(1)
    assert s1.Index > front.Index and s1.Range.Paragraphs(1).Range.Start == bab1.Range.Start
    pn = s1.Headers(1).PageNumbers
    assert pn.NumberStyle == 0 and pn.RestartNumberingAtSection and pn.StartingNumber == 1   # arabic from 1
    assert _shown_number(bab1) == 1
    assert s1.PageSetup.DifferentFirstPageHeaderFooter
    assert _page_fields(s1.Footers(2).Range) == 1 and _field_alignment(s1.Footers(2).Range) == 1  # first page: bottom centre
    assert _page_fields(s1.Headers(1).Range) == 1 and _field_alignment(s1.Headers(1).Range) == 2  # other pages: top right
    s2 = _find(d, "TINJAUAN PUSTAKA").Range.Sections(1)
    assert s2.Index > s1.Index and not s2.Headers(1).PageNumbers.RestartNumberingAtSection
    assert s2.PageSetup.DifferentFirstPageHeaderFooter
    biblio = _find(d, "Daftar Pustaka").Range.Sections(1)
    assert biblio.Index > s2.Index and not biblio.PageSetup.DifferentFirstPageHeaderFooter
    assert _page_fields(biblio.Footers(1).Range) == 1 and _field_alignment(biblio.Footers(1).Range) == 1
    assert _shown_number(_find(d, "Daftar Pustaka")) > _shown_number(_find(d, "TINJAUAN PUSTAKA"))


@pytest.mark.foreign_word
def test_full_thesis_flow_survives_without_addin(tmp_path, no_session_word):
    pythoncom.CoInitialize()
    out = tmp_path / "skripsi.docx"
    _build_thesis(out, tmp_path)
    assert out.exists()

    vbom_before = _vbom_value()
    plain, pids, guard = start_word()      # a fresh Word that never loads SkripsiKit
    try:
        plain.Visible = False
        plain.DisplayAlerts = 0
        _unload_third_party(plain)          # an installed SkripsiKit in STARTUP (per-process only)
        _quiet_word(plain)                  # also shows field results, not codes (restored below)
        assert not [a for a in plain.AddIns if "skripsikit" in a.Name.lower() and a.Installed]
        assert not [t for t in plain.Templates if "skripsikit" in t.Name.lower()]
        d = plain.Documents.Open(str(out))
        _check_layout(d)
        texts = [d.Paragraphs(i).Range.ListFormat.ListString for i in range(1, d.Paragraphs.Count + 1)]
        assert "BAB I" in texts and "BAB II" in texts and "1.1" in texts and "2.1" in texts
        toc = d.TablesOfContents(1).Range.Text
        assert "BAB I" in toc and "Kata Pengantar" in toc
        body = d.Content.Text
        assert "Gambar 1.1" in body
        assert d.Styles(-1).Font.Name == "Times New Roman"
        d.Close(0)
    finally:
        _unquiet_word(plain)
        _quit(plain, pids, guard, vbom_before)
