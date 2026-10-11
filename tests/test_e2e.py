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
        word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))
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
        assert not [a for a in plain.AddIns if "skripsikit" in a.Name.lower()]
        d = plain.Documents.Open(str(out))
        texts = [d.Paragraphs(i).Range.ListFormat.ListString for i in range(1, d.Paragraphs.Count + 1)]
        assert "BAB I" in texts and "BAB II" in texts and "1.1" in texts and "2.1" in texts
        toc = d.TablesOfContents(1).Range.Text
        assert "BAB I" in toc and "Kata Pengantar" in toc
        body = d.Content.Text
        assert "Gambar 1.1" in body
        assert d.Styles(-1).Font.Name == "Times New Roman"
        d.Close(0)
    finally:
        _quit(plain, pids, guard, vbom_before)
