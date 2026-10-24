"""Messages and questions through the Windows task dialog (modTaskDialog), MsgBox fallback,
"jangan tanya lagi" persistence; test mode (SK_SetTestAnswer / SK_LastMessage) unchanged."""
import json
import re
from pathlib import Path

import pytest

from conftest import ROOT, run

CODE = (ROOT / "src" / "vba" / "modTaskDialog.bas").read_text(encoding="ascii")
LOG = (ROOT / "src" / "vba" / "modLog.bas").read_text(encoding="ascii")


def lang(name):
    return json.loads((ROOT / "profiles" / "lang" / f"{name}.json").read_text(encoding="utf-8"))


@pytest.fixture
def td(word, new_doc):
    new_doc(["x"])
    word.Run("SK_SetTaskDialogMode", "auto")
    yield word
    word.Run("SK_SetTaskDialogMode", "auto")
    run(word, "settings.langId")


def test_declares_are_64bit_safe_and_icons_are_windows_own():
    vba7 = CODE.split("#If VBA7 Then", 1)[1].split("#End If", 1)[0]
    decls = re.findall(r"^Private Declare .*$", vba7, re.M)
    assert any("TaskDialogIndirect" in d and 'Lib "comctl32.dll"' in d for d in decls)
    assert decls and all("PtrSafe" in d for d in decls)
    for res in ("&HFFFF&", "&HFFFE&", "&HFFFD&"):             # TD_WARNING / TD_ERROR / TD_INFORMATION_ICON
        assert res in CODE
    assert "TDF_USE_HICON_MAIN" not in CODE and "LoadIcon" not in CODE   # no icon of our own
    assert "sz = 8 * 4 + 16 * ps" in CODE                   # packed TASKDIALOGCONFIG: 160 / 96 bytes


def test_message_helpers_keep_their_signatures():
    assert "Public Sub Notify(ByVal msg As String, Optional ByVal isError As Boolean = False)" in LOG
    assert "Public Function Ask(ByVal msg As String) As Boolean" in LOG
    for p in list((ROOT / "src" / "vba").glob("*.bas")) + list((ROOT / "src" / "forms").glob("*.vba")):
        if p.name == "modTaskDialog.bas":
            continue
        for line in p.read_text(encoding="ascii").splitlines():
            stmt = line.split("'", 1)[0]
            assert not re.search(r"\bMsgBox\b", stmt), f"{p.name}: {line.strip()}"
            assert not re.search(r'\b(Notify|Ask|ShowMessage)\s*\(?\s*"', stmt), f"{p.name}: {line.strip()}"
            assert not re.search(r'\bAskRemember\s*\(?\s*"[^"]*"\s*,\s*"', stmt), f"{p.name}: {line.strip()}"


def test_task_dialog_is_available_and_marshals(td):
    """The real TaskDialogIndirect call (off screen, answered by its own callback): button and
    check box come back."""
    assert td.Run("SK_TaskDialogAvailable") is True
    assert td.Run("SK_TaskDialogSelfTest", 6, True) == "6|1"
    assert td.Run("SK_TaskDialogSelfTest", 7, False) == "7|0"


def test_fallback_to_msgbox_when_task_dialog_is_off(td):
    td.Run("SK_SetTaskDialogMode", "off")
    assert td.Run("SK_TaskDialogAvailable") is False
    assert td.Run("SK_TaskDialogSelfTest", 6, True) == "fallback"
    plan = td.Run("SK_MessageDryRun", "ask", "Lanjutkan?").split("|")
    assert plan[:2] == ["msgbox", str(32 + 4)]                # vbQuestion + vbYesNo, as before
    assert td.Run("SK_MessageDryRun", "notify", "Selesai.").split("|")[:2] == ["msgbox", "64"]
    assert td.Run("SK_MessageDryRun", "error", "Gagal.").split("|")[:2] == ["msgbox", "48"]
    plan = td.Run("SK_MessageDryRun", "remember", "Judul\rIsi pesan.").split("|", 2)
    assert plan[1] == "36" and plan[2] == "Judul\r\rIsi pesan."    # no check box in MsgBox


def test_task_dialog_layout_of_messages(td):
    ids = lang("id")
    plan = td.Run("SK_MessageDryRun", "ask", "Matikan Lacak Perubahan?\rPerubahan gaya tidak dicatat.").split("|")
    assert plan == ["td", "Matikan Lacak Perubahan?", "Perubahan gaya tidak dicatat.",
                    f"6={ids['msg.td.yes']}", f"7={ids['msg.td.no']}", "0", ""]       # a question: no icon
    plan = td.Run("SK_MessageDryRun", "notify", "Setup Dokumen diterapkan.").split("|")
    assert plan[:3] == ["td", "Setup Dokumen diterapkan.", ""] and plan[-2:] == ["1", ""]   # information icon
    long_text = "kata " * 40
    plan = td.Run("SK_MessageDryRun", "error", long_text).split("|")
    assert plan[1] == "" and plan[2] == long_text and plan[-2] == "2"                    # warning icon
    plan = td.Run("SK_MessageDryRun", "remember", "Tanya?").split("|")
    assert plan[-1] == ids["msg.td.dontAsk"] == "Jangan tanya lagi"
    run(td, "settings.langEn")
    en = lang("en")
    plan = td.Run("SK_MessageDryRun", "remember", "Go on?").split("|")
    assert plan[3:5] == [f"6={en['msg.td.yes']}", f"7={en['msg.td.no']}"] and plan[-1] == en["msg.td.dontAsk"]


def test_dont_ask_again_is_kept(td):
    home = Path(td.Run("SK_HomeDir"))
    try:
        td.Run("SK_SetTestAnswer", False)
        td.Run("SK_SetTestVerify", False)
        assert td.Run("AskRemember", "uji", "Tanya?") is False          # not ticked: nothing kept
        td.Run("SK_SetTestAnswer", True)
        assert td.Run("AskRemember", "uji", "Tanya?") is True
        td.Run("SK_SetTestAnswer", False)
        td.Run("SK_SetTestVerify", True)                               # ticked: the answer is kept
        assert td.Run("AskRemember", "uji", "Tanya?") is False
        settings = json.loads((home / "settings.json").read_text(encoding="utf-8"))
        assert settings["askRemember.uji"] is False
        td.Run("SK_SetTestAnswer", True)
        td.Run("SK_SetTestVerify", False)
        assert td.Run("AskRemember", "uji", "Tanya?") is False          # given back without asking
        td.Run("LoadSettings")                                         # also after a restart
        assert td.Run("AskRemember", "uji", "Tanya?") is False
        td.Run("ForgetAnswer", "uji")
        assert td.Run("AskRemember", "uji", "Tanya?") is True           # asked again
    finally:
        td.Run("ForgetAnswer", "uji")
        td.Run("SK_SetTestMode", True)


def test_track_changes_question_offers_dont_ask_again():
    disp = (ROOT / "src" / "vba" / "modDispatch.bas").read_text(encoding="ascii")
    assert 'AskRemember("trackPause", T("msg.doc.track"))' in disp


def test_test_mode_is_unchanged(td):
    td.Run("SK_ClearLastMessage")
    td.Run("Notify", "pesan uji")
    assert td.Run("SK_LastMessage") == "pesan uji"
    td.Run("SK_SetTestAnswer", False)
    assert td.Run("Ask", "Tanya?") is False
    td.Run("SK_SetTestAnswer", True)
    assert td.Run("Ask", "Tanya?") is True
    td.Run("SK_SetTestMode", True)                                     # resets the answer and the box
    td.Run("SK_SetTestAnswer", False)
    assert td.Run("AskRemember", "uji2", "Tanya?") is False
    td.Run("SK_SetTestAnswer", True)
    assert td.Run("AskRemember", "uji2", "Tanya?") is True             # nothing was kept
