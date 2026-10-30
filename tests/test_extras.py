import json
from pathlib import Path

from conftest import cursor_in_para, run, select_para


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
    settings = home / "settings.json"
    # Task 29: the rebind after the reset stores its automatic Periksa EYD key pick (eyd.shortcutChosen),
    # which writes the default settings again; nothing of the old ones is left
    assert settings.exists()
    data = json.loads(settings.read_text(encoding="utf-8"))
    bound = word.Run("SK_EYD_BoundKey")
    assert bound and data["eyd"]["shortcutChosen"] == bound and data["eyd"]["shortcut"] == ""
    assert {k: v for k, v in data.items() if k != "eyd"} == {
        "keysProfile": "ctrl", "formatProfile": "umum", "enabled": True, "welcomed": False, "tocDepth": 3,
        "lastCustomLabel": "", "exportDir": "", "uiLanguage": "id"}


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


def test_export_pdf_never_overwrites(word, new_doc, tmp_path):
    doc = new_doc(["Pendahuluan", "isi"])
    doc.SaveAs2(str(tmp_path / "skripsi.docx"))
    setup(word)
    word.Run("SK_SetSetting", "exportDir", str(tmp_path / "out"))
    tmp_path = tmp_path / "out"
    try:
        run(word, "export.pdf")
        first = list(tmp_path.glob("*.pdf"))[0]
        first_bytes = first.read_bytes()
        msg = run(word, "export.pdf")
        pdfs = sorted(tmp_path.glob("*.pdf"))
        assert len(pdfs) == 2, (msg, pdfs)
        assert any(p.name.endswith("-2.pdf") for p in pdfs)
        assert first.read_bytes() == first_bytes
        assert "-2.pdf" in msg
    finally:
        word.Run("SK_SetSetting", "exportDir", "")


def test_proofing_language_all_stories(word, new_doc):
    doc = new_doc(["Penelitian ini mengkaji.", "isi"])
    setup(word)
    doc.Footnotes.Add(doc.Paragraphs(1).Range.Characters(5), Text="catatan kaki")
    doc.Sections(1).Headers(1).Range.Text = "kepala"
    doc.StoryRanges(2).LanguageID = 1033
    doc.Sections(1).Headers(1).Range.LanguageID = 1033
    cursor_in_para(doc, 1)
    run(word, "proofing.language")
    assert doc.Footnotes(1).Range.LanguageID == 1057
    assert doc.Sections(1).Headers(1).Range.LanguageID == 1057


def test_proofing_language_selection_only(word, new_doc):
    doc = new_doc(["satu", "dua", "tiga"])
    setup(word)
    doc.Content.LanguageID = 1033
    select_para(doc, 2)
    run(word, "proofing.language")
    assert doc.Paragraphs(1).Range.LanguageID == 1033
    assert doc.Paragraphs(2).Range.LanguageID == 1057
    assert doc.Paragraphs(3).Range.LanguageID == 1033


def test_chapter_label_validation(word, new_doc):
    doc = new_doc(["Pendahuluan"])
    setup(word)
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    before = doc.Paragraphs(1).Range.ListFormat.ListString
    for bad in ("A" * 21, "BA%B", 'BA"B', "BA\tB"):
        word.Run("SK_ChangeChapterFormat", bad, "arabic")
        assert doc.Paragraphs(1).Range.ListFormat.ListString == before
        assert word.Run("SK_LastMessage")
    assert word.Run("SK_ChapterLabelError", "CHAPTER") == ""


def test_two_documents_own_profiles(word, new_doc):
    a = new_doc(["isi a"])
    word.Run("SK_ApplySetup", json.dumps(
        {"base": "umum", "presets": {}, "overrides": {"body": {"lineSpacing": 2}}}))
    b = new_doc(["isi b"])
    word.Run("SK_ApplySetup", json.dumps(
        {"base": "umum", "presets": {}, "overrides": {"body": {"lineSpacing": 1}}}))
    for _ in range(2):
        a.Activate()
        assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 2
        b.Activate()
        assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 1
    cursor_in_para(a, 1)
    a.Activate()
    run(word, "body.1")
    assert a.Paragraphs(1).LineSpacingRule == 5 or a.Paragraphs(1).Range.ParagraphFormat.LineSpacing > 0


def test_export_folder_for_onedrive_documents(word, tmp_path):
    """I7: an https:// document path (OneDrive/SharePoint AutoSave) never becomes the PDF folder."""
    docs = word.Run("SK_ExportFolder", "", "")
    assert docs and not docs.lower().startswith("http") and Path(docs).is_absolute()
    for cloud in ("https://d.docs.live.net/abc123/Documents", "HTTPS://kampus.sharepoint.com/sites/x/Shared"):
        assert word.Run("SK_ExportFolder", cloud, "") == docs
        assert word.Run("SK_ExportFolder", cloud, str(tmp_path)) == str(tmp_path)
    assert word.Run("SK_ExportFolder", r"D:\Skripsi", "") == r"D:\Skripsi"
    assert word.Run("SK_ExportFolder", r"D:\Skripsi", str(tmp_path)) == str(tmp_path)


def test_chapter_label_accepts_high_unicode(word):
    assert word.Run("SK_ChapterLabelError", "\uac00\ubc95") == ""          # AscW < 0 for >= U+8000
    assert word.Run("SK_ChapterLabelError", "BA%B")
