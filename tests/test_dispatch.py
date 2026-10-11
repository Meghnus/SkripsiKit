from pathlib import Path

from conftest import run, vba_documents


def test_unknown_action(word, new_doc):
    new_doc(["x"])
    assert "tidak dikenal" in run(word, "nope.nope")


def test_ping(word, new_doc):
    new_doc(["x"])
    assert run(word, "sk.ping") == "pong"


def test_requires_document(word):
    """Order-independent: a key rebind with no document open used to leave Word's internal copy of
    SkripsiKit.dotm in VBA's Documents, so a later sk.ping ran on the add-in instead (R29)."""
    d = word.Documents.Add()
    d.Close(0)
    for d in list(word.Documents):
        d.Close(0)
    run(word, "settings.keysCtrl")
    names = vba_documents(word)
    assert not any(n.lower().endswith("skripsikit.dotm") for n in names), names
    assert "Buka" in run(word, "sk.ping")


def test_protected_document_rejected(word, new_doc):
    doc = new_doc(["x"])
    doc.Protect(3)  # wdAllowOnlyReading
    try:
        assert "terkunci" in run(word, "sk.ping")
    finally:
        doc.Unprotect()


def test_error_trapped_and_logged(word, new_doc):
    new_doc(["x"])
    msg = run(word, "sk.fail")
    assert "gagal" in msg
    assert "uji kegagalan" in msg
    log = Path(word.Run("SK_HomeDir")) / "log.txt"
    assert "sk.fail" in log.read_text(encoding="utf-8", errors="replace")


def test_header_story_rejected_for_body_actions(word, new_doc):
    doc = new_doc(["x"])
    doc.Sections(1).Headers(1).Range.Select()
    assert "isi dokumen" in run(word, "sk.bodyping")


def test_old_doc_format_converted(word, new_doc, tmp_path):
    doc = new_doc(["x"])
    path = tmp_path / "lama.doc"
    doc.SaveAs2(str(path), 0)  # wdFormatDocument (97-2003)
    doc.Close(0)
    old = word.Documents.Open(str(path))
    old.Activate()
    word.Run("SK_SetTestAnswer", True)
    run(word, "sk.ping")
    assert word.ActiveDocument.CompatibilityMode >= 14
    word.ActiveDocument.Close(0)
