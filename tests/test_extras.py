import json
from pathlib import Path

from conftest import cursor_in_para, run


def setup(word):
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))


def test_export_pdf(word, new_doc, tmp_path):
    doc = new_doc(["Pendahuluan", "isi"])
    setup(word)
    word.Run("SK_SetSetting", "exportDir", str(tmp_path))
    cursor_in_para(doc, 1)
    msg = run(word, "export.pdf")
    pdfs = list(tmp_path.glob("*.pdf"))
    assert len(pdfs) == 1 and pdfs[0].stat().st_size > 0
    assert "PDF tersimpan" in msg
    word.Run("SK_SetSetting", "exportDir", "")


def test_proofing_language(word, new_doc):
    doc = new_doc(["ABSTRACT", "This study examines.", "ABSTRAK", "Penelitian ini mengkaji."])
    setup(word)
    for i in (1, 3):
        cursor_in_para(doc, i)
        run(word, "title.nonchapter")
    run(word, "proofing.language")
    assert doc.Paragraphs(2).Range.LanguageID == 1033
    assert doc.Paragraphs(4).Range.LanguageID == 1057


def test_change_chapter_format(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    word.Run("SK_ChangeChapterFormat", "CHAPTER", "arabic")
    assert doc.Paragraphs(1).Range.ListFormat.ListString == "CHAPTER 1"


def test_format_copy_paste(word, new_doc):
    doc = new_doc(["tebal", "biasa"])
    doc.Paragraphs(1).Range.Font.Bold = True
    doc.Paragraphs(1).Range.Select()
    run(word, "format.copy")
    doc.Paragraphs(2).Range.Select()
    run(word, "format.paste")
    assert doc.Paragraphs(2).Range.Font.Bold


def test_reset_settings(word):
    home = Path(word.Run("SK_HomeDir"))
    word.Run("SK_SetSetting", "keysProfile", "alt")
    custom = home / "profiles" / "format" / "custom-uji.json"
    custom.parent.mkdir(parents=True, exist_ok=True)
    custom.write_text('{"id": "custom-uji", "extends": "umum"}', encoding="utf-8")
    word.Run("SK_SetTestAnswer", True)
    run(word, "settings.reset")
    assert word.Run("SK_GetSetting", "keysProfile") == "ctrl"
    assert not custom.exists()
    assert not (home / "settings.json").exists()


def test_reset_declined_keeps_settings(word):
    word.Run("SK_SetSetting", "keysProfile", "alt")
    word.Run("SK_SetTestAnswer", False)
    run(word, "settings.reset")
    assert word.Run("SK_GetSetting", "keysProfile") == "alt"
    word.Run("SK_SetTestAnswer", True)
    run(word, "settings.reset")


def test_profile_change_after_setup_not_stale(word, new_doc):
    """R19 cache: the parsed profile must follow SK_ApplySetup / SK_SetDocSpec / saved profiles."""
    new_doc(["isi"])
    setup(word)
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 1.5
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 1.5   # warm cache
    word.Run("SK_ApplySetup", json.dumps(
        {"base": "umum", "presets": {}, "overrides": {"body": {"lineSpacing": 2}}}))
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 2
    word.Run("SK_SetDocSpec", json.dumps(
        {"base": "umum", "presets": {}, "overrides": {"body": {"lineSpacing": 1}}}))
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 1
    # a cached embedded profile must not be corrupted by overrides merged into a document profile
    assert word.Run("SK_ProfileValue", "umum", "body.lineSpacing") == 1.5
    pid = word.Run("SK_SaveCustomProfile", "Uji Cache", json.dumps(
        {"base": "umum", "presets": {}, "overrides": {"body": {"lineSpacing": 2}}}))
    word.Run("SK_SetDocSpec", json.dumps({"base": pid, "presets": {}, "overrides": {}}))
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 2
    word.Run("SK_SaveCustomProfile", "Uji Cache", json.dumps(
        {"base": "umum", "presets": {}, "overrides": {"body": {"lineSpacing": 1}}}))
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 1
    home = Path(word.Run("SK_HomeDir"))
    (home / "profiles" / "format" / f"{pid}.json").unlink()
    word.Run("SK_ReloadSettings")
    word.Run("SK_SetDocSpec", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))
