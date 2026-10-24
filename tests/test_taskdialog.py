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
                    f"6={ids['msg.td.yes']}", f"7={ids['msg.td.no']}", "0", "", "cancel=0"]   # a question: no icon
    plan = td.Run("SK_MessageDryRun", "notify", "Setup Dokumen diterapkan.").split("|")
    assert plan[:3] == ["td", "Setup Dokumen diterapkan.", ""] and plan[-3:] == ["1", "", "cancel=1"]
    long_text = "kata " * 40
    plan = td.Run("SK_MessageDryRun", "error", long_text).split("|")
    assert plan[1] == "" and plan[2] == long_text and plan[-3] == "2"                    # warning icon
    plan = td.Run("SK_MessageDryRun", "remember", "Tanya?").split("|")
    assert plan[-2] == ids["msg.td.dontAsk"] == "Jangan tanya lagi"
    run(td, "settings.langEn")
    en = lang("en")
    plan = td.Run("SK_MessageDryRun", "remember", "Go on?").split("|")
    assert plan[3:5] == [f"6={en['msg.td.yes']}", f"7={en['msg.td.no']}"] and plan[-2] == en["msg.td.dontAsk"]


def test_yes_no_question_cannot_be_cancelled(td):
    """Review fix 1: Esc / the close box must never answer No (e.g. Roman chapter numbers): only an
    OK-only message allows cancellation, as with MsgBox vbYesNo before."""
    assert td.Run("SK_MessageDryRun", "ask", "Pakai angka Romawi?").endswith("|cancel=0")
    assert td.Run("SK_MessageDryRun", "remember", "Tanya?").endswith("|cancel=0")
    assert td.Run("SK_MessageDryRun", "notify", "Selesai.").endswith("|cancel=1")
    code = CODE.split("Private Function ShowTaskDialog", 1)[1]
    assert "If n = 1 Then flags = flags Or TDF_ALLOW_DIALOG_CANCELLATION" in code


def test_main_instruction_is_a_short_headline(td):
    """Ruling 4: the main instruction is at most ~90 characters; a long statement goes to the text,
    a short question is taken as the headline."""
    for lng in ("id", "en"):
        run(td, "settings.langEn" if lng == "en" else "settings.langId")
        msg = lang(lng)["msg.doc.track"]
        plan = td.Run("SK_MessageDryRun", "remember", msg).split("|")
        assert 0 < len(plan[1]) <= 90 and plan[1].endswith("?"), plan[1]
        assert plan[2] and "Track Changes" in plan[2]
    msg = "Kalimat pernyataan yang panjang sekali " * 4 + ". Lanjutkan sekarang? Catatan penutup."
    plan = td.Run("SK_MessageDryRun", "ask", msg).split("|")
    assert plan[1] == "Lanjutkan sekarang?" and "Lanjutkan" not in plan[2] and "Catatan penutup." in plan[2]
    plan = td.Run("SK_MessageDryRun", "notify", "x" * 120).split("|")
    assert plan[1] == "" and plan[2] == "x" * 120


def test_no_button_name_mismatch_in_indonesian_texts():
    """Review fix 2: the buttons say Ya / Tidak, so no Indonesian text may tell the user to pick Yes/No."""
    for k, v in lang("id").items():
        assert not re.search(r"\bPilih (Yes|No)\b", v), k
        assert not re.search(r"\b(klik|tekan) (Yes|No|OK)\b", v, re.I) or k.startswith("ribbon."), k


def test_reset_remembered_answers_clears_only_those(td):
    """Ruling 5: Pengaturan > Reset jawaban "Jangan tanya lagi" clears askRemember.* and nothing else."""
    home = Path(td.Run("SK_HomeDir"))
    try:
        td.Run("SK_SetTestVerify", True)
        td.Run("SK_SetTestAnswer", False)
        td.Run("AskRemember", "uji-a", "Tanya?")
        td.Run("AskRemember", "uji-b", "Tanya?")
        td.Run("SK_SetSetting", "tocDepth", 4)
        before = json.loads((home / "settings.json").read_text(encoding="utf-8"))
        assert before["askRemember.uji-a"] is False and before["askRemember.uji-b"] is False
        msg = run(td, "settings.resetAnswers")
        after = json.loads((home / "settings.json").read_text(encoding="utf-8"))
        assert not [k for k in after if k.startswith("askRemember.")]
        assert {k: v for k, v in before.items() if not k.startswith("askRemember.")} == after
        assert "(2)" in msg or "(2)" in td.Run("SK_LastMessage")
        assert td.Run("ActionLabel", "settings.resetAnswers") == lang("id")["action.settings.resetAnswers"]
    finally:
        td.Run("SK_SetSetting", "tocDepth", 3)
        td.Run("SK_SetTestMode", True)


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


# ---- theme re-review 1 (round 3) -----------------------------------------------------------------

def test_reset_answers_works_without_a_document(word):
    """I1: Pengaturan > Reset jawaban works with no document open (NeedsDocument = False)."""
    open_docs = word.Documents.Count
    for d in list(word.Documents):
        d.Close(0)
    try:
        assert word.Documents.Count == 0
        word.Run("SK_ClearLastMessage")
        word.Run("SK_Run", "settings.resetAnswers")
        msg = word.Run("SK_LastMessage")
        assert msg != lang("id")["msg.doc.none"]
        assert msg.startswith(lang("id")["msg.settings.answersReset"].split("(")[0])
    finally:
        for _ in range(open_docs):
            word.Documents.Add()


def _ask_keys():
    keys = set()
    for p in list((ROOT / "src" / "vba").glob("*.bas")) + list((ROOT / "src" / "forms").glob("*.vba")):
        for m in re.finditer(r'\bAsk(?:Remember)?\((?:"[^"]*", )?T\("([^"]+)"', p.read_text(encoding="ascii")):
            keys.add(m.group(1))
    return sorted(keys)


@pytest.mark.parametrize("lng", ["id", "en"])
def test_yes_no_headline_is_the_question(td, lng):
    """Finding 4 ruling: for Yes/No the headline is the last sentence ending in "?" (<= 90 chars), the
    rest is the text; every Ask text has such a question that stands on its own."""
    run(td, "settings.langEn" if lng == "en" else "settings.langId")
    keys = _ask_keys()
    assert len(keys) >= 14
    for k in keys:
        msg = lang(lng)[k]
        plan = td.Run("SK_MessageDryRun", "ask", msg).split("|")
        head, body = plan[1], plan[2]
        assert head.endswith("?") and 0 < len(head) <= 90, (k, head)
        assert head not in body, k
        assert head.lower() not in ("lanjutkan?", "continue?", "terapkan sekarang?", "apply now?"), k
    plan = td.Run("SK_MessageDryRun", "ask", "Pernyataan pendek.\rUbah sekarang?").split("|")
    assert plan[1:3] == ["Ubah sekarang?", "Pernyataan pendek."]          # question over a short statement
    plan = td.Run("SK_MessageDryRun", "notify", "Pernyataan pendek.\rIsi.").split("|")
    assert plan[1:3] == ["Pernyataan pendek.", "Isi."]                    # OK messages keep the old rule
