"""Final fix wave: minor findings that are reachable under automation (M2, M3, M7, deferred minors)."""
import json
from pathlib import Path

from conftest import cursor_in_para, para_text, run

OLD_FORMAT_ASK = "Dokumen ini memakai format Word lama"


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def _log(word):
    p = Path(word.Run("SK_HomeDir")) / "log.txt"
    return p.read_text(encoding="utf-8", errors="replace") if p.exists() else ""


def test_old_format_no_is_remembered(word, new_doc, tmp_path):
    """M3: answering No to the .doc conversion prompt is not asked again on every shortcut."""
    doc = new_doc(["x"])
    path = tmp_path / "lama-tetap.doc"
    doc.SaveAs2(str(path), 0)
    doc.Close(0)
    old = word.Documents.Open(str(path))
    old.Activate()
    before = _log(word).count(OLD_FORMAT_ASK)
    word.Run("SK_SetTestAnswer", False)
    try:
        run(word, "sk.ping")
        run(word, "sk.ping")
    finally:
        word.Run("SK_SetTestAnswer", True)
        assert word.ActiveDocument.CompatibilityMode <= 12          # kept as the user chose
        word.ActiveDocument.Close(0)
    assert _log(word).count(OLD_FORMAT_ASK) == before + 1


def test_track_changes_paused_during_action(word, new_doc):
    """M7: SkripsiKit's formatting does not flood the revision list; tracking is back on afterwards."""
    doc = new_doc(["Pendahuluan", "isi"])
    setup(word)
    doc.TrackRevisions = True
    try:
        cursor_in_para(doc, 1)
        run(word, "heading.1")
        assert doc.TrackRevisions
        assert doc.Revisions.Count == 0
        assert doc.Paragraphs(1).Range.ListFormat.ListString == "BAB I"
    finally:
        doc.TrackRevisions = False


def test_conflict_notice_once_per_set(word):
    """M2: the Normal.dotm conflict notice is shown once per distinct conflict set."""
    a, b = "Ctrl+Alt+G (FileSave)\n", "Ctrl+1 (Macro1)\n"
    assert word.Run("SK_ConflictNoticeDue", a)
    assert not word.Run("SK_ConflictNoticeDue", a)
    assert word.Run("SK_ConflictNoticeDue", b)
    assert not word.Run("SK_ConflictNoticeDue", "")
    word.Run("SK_SetSetting", "conflictNotice", "")


def test_bab_word_not_roman(word):
    """Task 5 minor: 'BAB CIVIL' is not a chapter number; NBSP after BAB is."""
    assert word.Run("SK_ParseManualNumber", "BAB CIVIL ENGINEERING").startswith("NONE")
    assert word.Run("SK_ParseManualNumber", "BAB IV HASIL").startswith("BAB|7")
    assert word.Run("SK_ParseManualNumber", "BAB 12 PENUTUP").startswith("BAB|7")
    assert word.Run("SK_ParseManualNumber", "BAB II TINJAUAN").startswith("BAB|7")
    assert word.Run("SK_ParseManualNumber", "BAB XL").startswith("BAB")


def test_heading_skips_page_break_paragraph(word, new_doc):
    """Task 5 minor: a paragraph holding only a page break / NBSP is blank for heading actions."""
    doc = new_doc(["Pendahuluan", "isi"])
    setup(word)
    doc.Paragraphs(2).Range.Text = " "
    doc.Paragraphs(1).Range.Select()
    word.Selection.MoveEnd(4, 1)                                   # wdParagraph: both paragraphs
    run(word, "heading.1")
    h1 = doc.Styles(-2).NameLocal
    assert doc.Paragraphs(1).Style.NameLocal == h1
    assert doc.Paragraphs(2).Style.NameLocal != h1


def test_time_unit_whole_word(word, new_doc):
    """Task 11 minor: 'Wibawa ...' is a title, '10.30 WIB ...' stays body text."""
    new_doc(["BAB I PENDAHULUAN", "1.1 Wibawa Guru", "1.2 WIB Peserta"])
    setup(word)
    kinds = [line.split("|")[3] for line in word.Run("SK_RemapPreviewText").split("\n")]
    assert "1.1 Wibawa Guru" in kinds and "1.2 WIB Peserta" not in kinds

