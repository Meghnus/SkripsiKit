"""Final fix wave: first contact with a document (C1 Setup spec, I1 consent, I3 frozen profile).

C1/R24: Setup Dokumen with untouched controls must reproduce the chosen campus profile.
I1/R25: the first styling of a document with content asks once; No changes nothing.
I3/R27: the first styling freezes the document's spec; a later change of the default does not restyle.
"""
import json
from pathlib import Path

from conftest import cm, cursor_in_para, run


def approx(a, b, tol=0.6):
    return abs(a - b) <= tol


def apply_setup_for(word, pid):
    spec = word.Run("SK_SetupSpecFor", pid)
    word.Run("SK_ApplySetup", spec)
    return json.loads(spec)


def test_setup_spec_follows_its_profile(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi"])
    spec = apply_setup_for(word, "kampus-its")
    assert spec == {"base": "kampus-its", "presets": {}, "overrides": {}}
    assert doc.Styles(-1).ParagraphFormat.LineSpacingRule == 0          # single (ITS: spasi 1)
    ps = doc.Sections(1).PageSetup
    for got, want in ((ps.TopMargin, 3), (ps.BottomMargin, 2.5), (ps.LeftMargin, 3), (ps.RightMargin, 2)):
        assert approx(got, cm(want)), (got, want)
    assert word.Run("SK_DocProfileValue", "pageNumbers.body.position") == "bottomRight"


def test_setup_spec_keeps_ipb_numbering(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi"])
    apply_setup_for(word, "kampus-ipb")
    assert word.Run("SK_DocProfileValue", "numbering.preset") == "ipb"
    assert word.Run("SK_DocProfileValue", "headings.1.size") == 14
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    assert doc.Paragraphs(1).Range.ListFormat.ListString == "I"


def test_setup_keeps_chapter_number_override(word, new_doc):
    """M8: re-running Setup must not drop chapterNumber set through Ubah Format Bab."""
    new_doc(["Pendahuluan"])
    apply_setup_for(word, "umum")
    word.Run("SK_ChangeChapterFormat", "BAB", "arabic")
    spec = json.loads(word.Run("SK_SetupSpecFor", "umum"))
    assert spec["overrides"] == {"numbering": {"chapterNumber": "arabic"}}
    spec = json.loads(word.Run("SK_SetupSpecFor", "kampus-ui"))      # another base: no carry-over
    assert spec["overrides"] == {}


def test_profile_labels_show_names(word):
    assert word.Run("SK_ProfileLabelOf", "kampus-its").startswith("kampus-its - Institut Teknologi")


def test_first_styling_declined_changes_nothing(word, new_doc):
    doc = new_doc(["Pendahuluan", "isi"])
    st = doc.Styles(-1)
    before = (st.Font.Name, st.Font.Size, st.ParagraphFormat.LineSpacingRule, st.ParagraphFormat.FirstLineIndent)
    word.Run("SK_SetTestAnswer", False)
    try:
        cursor_in_para(doc, 1)
        msg = run(word, "heading.1")
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert "Dibatalkan" in msg
    st = doc.Styles(-1)
    assert (st.Font.Name, st.Font.Size, st.ParagraphFormat.LineSpacingRule,
            st.ParagraphFormat.FirstLineIndent) == before
    assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-1).NameLocal
    assert doc.Variables.Count == 0
    run(word, "heading.1")                                              # Yes (default answer)
    assert doc.Paragraphs(1).Range.ListFormat.ListString == "BAB I"
    assert word.Run("SK_StyleStamp")


def test_first_styling_in_hidden_word_defaults_to_yes(word, new_doc):
    """m1/R25: a hidden Word outside test mode (another program automating Word) answers Yes, even
    though Ask's own quiet answer starts out as No there."""
    doc = new_doc(["Pendahuluan", "isi"])
    word.Run("SK_SetTestMode", False)
    word.Run("SK_SetTestAnswer", False)
    try:
        cursor_in_para(doc, 1)
        msg = run(word, "heading.1")
    finally:
        word.Run("SK_SetTestMode", True)                 # also resets the test answer to Yes
    assert "Dibatalkan" not in msg
    assert doc.Paragraphs(1).Range.ListFormat.ListString == "BAB I"
    assert word.Run("SK_StyleStamp")


def test_empty_document_styled_without_asking(word, new_doc):
    new_doc()
    word.Run("SK_SetTestAnswer", False)
    try:
        run(word, "body.1")
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert word.Run("SK_StyleStamp")


def test_remap_preview_does_not_style(word, new_doc):
    doc = new_doc(["BAB I PENDAHULUAN", "1.1 Latar Belakang", "Isi."])
    font = doc.Styles(-1).Font.Name
    assert word.Run("SK_RemapPreviewText")
    word.Run("SK_SetTestAnswer", False)
    try:
        cursor_in_para(doc, 1)
        run(word, "remap.headings")
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert doc.Variables.Count == 0
    assert doc.Styles(-1).Font.Name == font
    assert doc.Paragraphs(1).Range.Text.startswith("BAB I PENDAHULUAN")


def test_document_keeps_profile_after_default_changes(word, new_doc):
    doc = new_doc(["isi"])
    cursor_in_para(doc, 1)
    run(word, "body.1")                                    # first styling with the default (umum)
    assert doc.Styles(-1).ParagraphFormat.LineSpacingRule == 1          # 1.5
    word.Run("SK_SetSetting", "formatProfile", "kampus-its")
    try:
        run(word, "body.1")
        assert doc.Styles(-1).ParagraphFormat.LineSpacingRule == 1
        assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 1.5
        assert word.Run("SK_DocProfileValue", "id") == "umum"
    finally:
        word.Run("SK_SetSetting", "formatProfile", "umum")


def test_custom_profile_survives_in_document(word, new_doc):
    doc = new_doc(["isi"])
    pid = word.Run("SK_SaveCustomProfile", "Profil Dokumen", json.dumps(
        {"base": "umum", "presets": {"spacing": "2"}, "overrides": {}}))
    path = Path(word.Run("SK_HomeDir")) / "profiles" / "format" / f"{pid}.json"
    try:
        word.Run("SK_ApplySetup", json.dumps({"base": pid, "presets": {}, "overrides": {}}))
    finally:
        path.unlink()
    word.Run("SK_ReloadSettings")
    word.Run("SK_ClearLastMessage")
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 2
    cursor_in_para(doc, 1)
    run(word, "body.1")
    assert doc.Styles(-1).ParagraphFormat.LineSpacingRule == 2
    assert "tidak ditemukan" not in (word.Run("SK_LastMessage") or "")


def test_custom_profile_name_clash_asks(word, new_doc):
    """M19: saving a profile whose name slugs to an existing one asks before overwriting."""
    new_doc(["x"])
    spec = lambda ls: json.dumps({"base": "umum", "presets": {}, "overrides": {"body": {"lineSpacing": ls}}})  # noqa: E731
    pid = word.Run("SK_SaveCustomProfile", "FEB Unpad", spec(2))
    path = Path(word.Run("SK_HomeDir")) / "profiles" / "format" / f"{pid}.json"
    try:
        word.Run("SK_SetTestAnswer", False)
        assert word.Run("SK_SaveCustomProfile", "feb-unpad", spec(1)) == ""
        assert json.loads(path.read_text(encoding="utf-8"))["body"]["lineSpacing"] == 2
        word.Run("SK_SetTestAnswer", True)
        assert word.Run("SK_SaveCustomProfile", "feb-unpad", spec(1)) == pid
        assert json.loads(path.read_text(encoding="utf-8"))["body"]["lineSpacing"] == 1
    finally:
        word.Run("SK_SetTestAnswer", True)
        path.unlink()
        word.Run("SK_ReloadSettings")
