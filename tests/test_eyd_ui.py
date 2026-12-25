"""Task 28: the EYD bubble (frmEydBubble, modEydUI).

The tests run in the hidden test Word, where SkripsiKit is quiet: EydShowBubble does all its bookkeeping
(the shown finding, bubbleShows / bubbleMoves, the keyboard hook) but never shows the form. What the form
would show comes from SK_FormProbe "eydbubble:<id>" (the form loaded, filled with the finding and unloaded).
The positioning, the caption strip and the focus return are Win32 mechanics measured in Spike 1; their
real-Word check is Task 39.
"""
import json
import re
import xml.etree.ElementTree as ET

import pytest

from conftest import ROOT, run
from eyd_util import code_lines, eyd_advanced
from test_eyd_live import Clock, counters, cursor, entry, live, live_doc, tick, warm  # noqa: F401

VBA = ROOT / "src" / "vba"
ARROW = "\u2192"
NE = "\u2197"


def lang(key, ui="id"):
    return json.loads((ROOT / "profiles" / "lang" / f"{ui}.json").read_text(encoding="utf-8"))[key]


def probe(w, fid):
    return w.Run("SK_FormProbe", "eydbubble:" + fid).split("|")


def finding(eyd, teks, aturan=None, found=None):
    """The finding with teks (and aturan) of a new check of the active document (ids are per check), or of
    found, the findings of one check already made."""
    hits = [f for f in (found if found is not None else eyd.doc_check()["findings"])
            if f["teks"] == teks and (aturan is None or f["aturan"] == aturan)]
    assert hits, (teks, aturan)
    return hits[0]


def set_baku(eyd, tidak_baku, kategori, kbbi):
    """The temp-home baku.tsv row of tidak_baku gets kategori and kbbi, then the data is reloaded."""
    path = eyd.dir / "baku.tsv"
    lines = path.read_text(encoding="utf-8").split("\n")
    hit = 0
    for i, line in enumerate(lines):
        c = line.split("\t")
        if len(c) > 6 and c[1] == tidak_baku:
            c[3], c[6] = kategori, kbbi
            lines[i] = "\t".join(c)
            hit += 1
    assert hit == 1, tidak_baku
    path.write_text("\n".join(lines), encoding="utf-8")
    eyd.reload()


def module(name):
    return (VBA / name).read_text(encoding="ascii")


def proc_body(text, name):
    m = re.search(rf"^(?:Public |Private )?(?:Sub|Function) {name}\(.*?^End (?:Sub|Function)", text, re.M | re.S)
    assert m, name
    return m.group(0)


# ---------- what the bubble shows ----------

def test_bubble_probe_for_resiko(eyd, word, new_doc):
    """F30: the KBBI wording only for a row checked against KBBI (kbbi = ya); otherwise the tanpaKbbi
    message of LX-B."""
    tail = ["Terapkan", "Abaikan", "Abaikan semua", f"Lihat di KBBI {NE}", f"Kaidah EYD {NE}"]
    run(word, "settings.langId")
    set_baku(eyd, "resiko", "A", "ya")
    new_doc(["Hasil resiko tinggi."])
    f = finding(eyd, "resiko")
    assert probe(word, f["id"]) == [f"resiko {ARROW} risiko", "Kata tidak baku",
                                    "Bentuk baku menurut KBBI: risiko."] + tail
    set_baku(eyd, "resiko", "A", "")
    new_doc(["Hasil resiko tinggi."])
    f = finding(eyd, "resiko")
    assert probe(word, f["id"]) == [f"resiko {ARROW} risiko", "Kata tidak baku",
                                    "Bentuk baku yang disarankan: risiko. Periksa dulu maknanya dalam kalimat."] + tail


def test_bubble_hides_apply_without_fix(eyd, word, new_doc):
    """A message-only finding (saran []) has no Terapkan; a non-word finding has no KBBI link."""
    run(word, "settings.langId")
    new_doc(["2020 merupakan tahun pertama penelitian."])
    f = finding(eyd, "2020", "AB-04")
    assert f["saran"] == []
    shown = probe(word, f["id"])
    assert shown[0] == "2020"                                    # no arrow without a suggestion
    assert shown[3] == "" and shown[4:6] == ["Abaikan", "Abaikan semua"]
    assert shown[6] == "" and shown[7] == f"Kaidah EYD {NE}"


def test_deletion_fix_shows_hapus(eyd, word, new_doc):
    """Task 13 ruling: saran [""] (delete the text) shows as "Hapus", never as an empty suggestion."""
    run(word, "settings.langId")
    new_doc(["Kegiatan ini meliputi: persiapan, pelaksanaan, dan evaluasi."])
    f = finding(eyd, ":", "TD-01")
    assert f["saran"] == [""]
    shown = probe(word, f["id"])
    assert shown[0] == f": {ARROW} {lang('eyd.saran.delete')}" and lang("eyd.saran.delete") == "Hapus"
    assert shown[3] == "Terapkan"


def test_saran_list_only_with_more_than_one_suggestion(eyd, word, new_doc):
    run(word, "settings.langId")
    with eyd_advanced(eyd):
        new_doc(["Iuran bulanan sebesar 15.000,- per anggota."])
        f = finding(eyd, "15.000,-", "AB-06")
        assert len(f["saran"]) == 2
        vis, count, items = word.Run("SK_FormProbe", "eydbubblesaran:" + f["id"]).split("|")
        assert (vis, count, items.split(";")) == ("1", "2", f["saran"])
    new_doc(["Hasil resiko tinggi."])
    f = finding(eyd, "resiko")
    assert word.Run("SK_FormProbe", "eydbubblesaran:" + f["id"]).split("|")[:2] == ["0", "1"]


def test_en_ui_translates_labels_keeps_message(eyd, word, new_doc):
    """Spec 7: in the English UI the buttons, links and group label are English; the rule message stays
    Indonesian."""
    run(word, "settings.langId")
    new_doc(["Hasil resiko tinggi."])
    f = finding(eyd, "resiko")
    ind = probe(word, f["id"])
    run(word, "settings.langEn")
    try:
        en = probe(word, f["id"])
    finally:
        run(word, "settings.langId")
    assert en[0] == ind[0] and en[2] == ind[2]
    assert en[1] == lang("eyd.group.tidakBaku", "en") != ind[1]
    assert en[3:] == [lang(f"form.frmEydBubble.{k}", "en") for k in ("btnApply", "btnIgnore", "btnIgnoreAll",
                                                                      "lblKbbi", "lblEyd")]
    assert en[3:6] == ["Apply", "Ignore", "Ignore all"]


def test_bubble_probe_json_follows_the_selection(eyd, word, new_doc):
    d = new_doc(["Hasil resiko tinggi."])
    f = finding(eyd, "resiko")
    d.Range(0, 0).Select()
    assert word.Run("SK_EYD_BubbleProbe") == "null"
    d.Range(8, 8).Select()                                       # inside "resiko"
    shows = counters(word)["bubbleShows"]
    got = json.loads(word.Run("SK_EYD_BubbleProbe"))
    assert got["id"] == f["id"] and got["teks"] == "resiko"
    assert counters(word)["bubbleShows"] == shows                # the probe itself shows nothing
    word.Run("EydHideBubble")


# ---------- links ----------

def test_kbbi_url(word):
    """F49: lower case unless the first letter is upper case; percent-encoded (UTF-8)."""
    base = "https://kbbi.kemendikdasmen.go.id/entri/"
    assert word.Run("EydKbbiUrl", "risiko") == base + "risiko"
    assert word.Run("EydKbbiUrl", "Ramadan") == base + "Ramadan"
    assert word.Run("EydKbbiUrl", "Islam") == base + "Islam"
    assert word.Run("EydKbbiUrl", "Al-Qur'an") == base + "Al-Qur%27an"
    assert word.Run("EydKbbiUrl", "rAMADAN") == base + "ramadan"
    assert word.Run("EydKbbiUrl", "akan tetapi") == base + "akan%20tetapi"
    assert word.Run("EydKbbiUrl", "Qur\u2019an") == base + "Qur%E2%80%99an"


def test_rule_url(eyd, word):
    assert word.Run("EydRuleUrl", "KD-01") == "https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/"
    assert word.Run("EydRuleUrl", "XX-99") == ""


def test_open_url_quiet_notifies_and_only_web_links(word):
    word.Run("SK_ClearLastMessage")
    word.Run("EydOpenUrl", "https://kbbi.kemendikdasmen.go.id/entri/risiko")
    assert word.Run("SK_LastMessage") == "https://kbbi.kemendikdasmen.go.id/entri/risiko"
    word.Run("SK_ClearLastMessage")
    word.Run("EydOpenUrl", "C:\\Windows\\System32\\calc.exe")    # a damaged kbbiUrl setting runs nothing
    assert word.Run("SK_LastMessage") == ""


# ---------- position ----------

def test_px_to_pt_conversion(word):
    """Spike 1 numbers at 144 DPI; the LOGPIXELSX fallback (Windows 7, no GetDpiForWindow) feeds the same
    conversion."""
    assert word.Run("SK_EYD_PxToPt", 495, 144) == 247.5
    assert word.Run("SK_EYD_PxToPt", 565, 144) == 282.5
    try:
        word.Run("SK_EYD_SetFakeDpi", True, 144)
        how, dpi = word.Run("SK_EYD_DpiProbe").split("|")
        assert (how, dpi) == ("LOGPIXELSX", "144")
        assert word.Run("SK_EYD_PxToPt", 495, int(dpi)) == 247.5
        word.Run("SK_EYD_SetFakeDpi", True, 0)                   # the real screen DC
        how, dpi = word.Run("SK_EYD_DpiProbe").split("|")
        assert how == "LOGPIXELSX" and int(dpi) >= 96
    finally:
        word.Run("SK_EYD_SetFakeDpi", False, 0)
    how, dpi = word.Run("SK_EYD_DpiProbe").split("|")
    assert how in ("GetDpiForWindow", "LOGPIXELSX") and int(dpi) >= 96


# ---------- showing, hiding and the keyboard hook ----------

@pytest.fixture
def shown(live, eyd, new_doc):
    """A live document with two findings, the cursor in "resiko" and the bubble on it."""
    warm(live)
    Clock(live)
    d = live_doc(new_doc, ["Hasil resiko tinggi dan analisa data."])
    found = eyd.doc_check()["findings"]
    a = finding(eyd, "resiko", found=found)
    b = finding(eyd, "analisa", found=found)
    d.Range(8, 8).Select()                                       # Word may raise the selection event too
    live.Run("EydHideBubble")
    live.Run("SK_EYD_ResetCounters")
    assert live.Run("SK_EYD_ShowBubbleFor", a["id"]) is True
    yield live, a, b, d
    live.Run("EydHideBubble")


def test_bubble_same_finding_not_shown_twice(shown):
    w, a, b, _ = shown
    assert w.Run("SK_EYD_ShowBubbleFor", a["id"]) is True
    c = counters(w)
    assert (c["bubbleShows"], c["bubbleMoves"], c["bubbleShown"]) == (1, 0, 1)
    w.Run("SK_EYD_FireSelection")                                # every Left inside "resiko"
    assert (counters(w)["bubbleShows"], counters(w)["bubbleMoves"]) == (1, 0)
    assert w.Run("SK_EYD_ShowBubbleFor", b["id"]) is True
    assert (counters(w)["bubbleShows"], counters(w)["bubbleMoves"]) == (2, 0)


def test_selection_off_the_finding_hides(shown):
    w, _, _, d = shown
    d.Range(0, 0).Select()
    w.Run("SK_EYD_FireSelection")
    c = counters(w)
    assert (c["bubbleShown"], c["hookInstalled"]) == (0, 0)


def test_hook_only_while_bubble_shows(shown):
    w, a, _, _ = shown
    assert counters(w)["hookInstalled"] == 1
    w.Run("EydHideBubble")
    assert (counters(w)["hookInstalled"], counters(w)["bubbleShown"]) == (0, 0)
    w.Run("SK_EYD_ShowBubbleFor", a["id"])
    assert counters(w)["hookInstalled"] == 1
    w.Run("EydShutdown")
    try:
        assert (counters(w)["hookInstalled"], counters(w)["bubbleShown"]) == (0, 0)
    finally:
        w.Run("EydInit")
    w.Run("SK_EYD_LiveReset")
    w.Run("SK_EYD_SetFakeIdleMs", 60000)
    w.Run("SK_EYD_ShowBubbleFor", a["id"])
    assert counters(w)["hookInstalled"] == 1
    w.Run("SK_EYD_FakeEsc")
    assert counters(w)["hookInstalled"] == 1                     # the hook never hides by itself
    tick(w)
    assert (counters(w)["hookInstalled"], counters(w)["bubbleShown"]) == (0, 0)


def test_full_check_removes_the_bubble_hook(shown, eyd):
    """bex fix: a full check replaces the model (the shown finding goes stale) and runs DoEvents; the bubble
    and its WH_KEYBOARD hook are gone before it, so no hook callback runs nested in the check."""
    w, _, _, _ = shown
    assert counters(w)["hookInstalled"] == 1
    eyd.doc_check()
    c = counters(w)
    assert (c["hookInstalled"], c["bubbleShown"]) == (0, 0)
    body = proc_body(module("modEyd.bas"), "EydCheckDocument")
    assert body.index("gEydBusy = True") < body.index("EydHideBubble") < body.index("ColdLoad")


def test_bubble_form_terminate_removes_the_hook(shown):
    """bex fix (review M1): the real frmEydBubble loaded and unloaded without EydReleaseBubble (as when Word
    ends the form) raises its UserForm_Terminate, which takes the keyboard hook and the bubble state along."""
    w, _, _, _ = shown
    assert counters(w)["hookInstalled"] == 1
    w.Run("SK_EYD_BubbleFormCycle")
    c = counters(w)
    assert (c["hookInstalled"], c["bubbleShown"]) == (0, 0)
    form = (ROOT / "src" / "forms" / "frmEydBubble.vba").read_text(encoding="ascii")
    assert "EydBubbleTerminated" in proc_body(form, "UserForm_Terminate")
    body = proc_body(module("modEydUI.bas"), "SK_EYD_BubbleFormCycle")
    assert "EydReleaseBubble" not in body and "Unload frmEydBubble" in body


def test_hook_lifetime_across_full_checks(shown, eyd):
    """bex fix: 3 rounds of bubble shown (hook on), the hook's key work (SK_EYD_FakeEsc: HookKey, as the
    callback calls it), a full check (hook off before its DoEvents) and the bubble again. (Posted WM_KEYDOWN
    messages do not reach the WH_KEYBOARD callback in the hidden Word, measured 2026-11-23: the real callback
    runs only in a real-Word run.)"""
    w, a, _, d = shown
    for i in range(3):
        before = counters(w)["armCalls"]
        w.Run("SK_EYD_FakeEsc")
        assert counters(w)["armCalls"] == before + 1, i
        found = eyd.doc_check()["findings"]
        c = counters(w)
        assert (c["hookInstalled"], c["bubbleShown"]) == (0, 0), i
        a = next(f for f in found if f["teks"] == "resiko")
        d.Range(8, 8).Select()
        w.Run("EydHideBubble")
        assert w.Run("SK_EYD_ShowBubbleFor", a["id"]) is True, i
        assert counters(w)["hookInstalled"] == 1, i
    w.Run("EydHideBubble")
    assert counters(w)["hookInstalled"] == 0


def test_esc_hook_arms_only_the_eyd_tick(shown):
    w, _, _, _ = shown
    before = counters(w)["armCalls"]
    w.Run("SK_EYD_FakeEsc")
    c = counters(w)
    assert c["armCalls"] == before + 1 and c["armNow"] >= 1
    # pendingTarget is a constant while a tick is pending; the real proof that only SK_EYD_LiveTick is ever
    # scheduled is the static single-OnTime scan (test_eyd_live.test_ontime_armed_only_by_eydarmtick)
    assert c["pending"] == 1 and c["pendingTarget"] == "SK_EYD_LiveTick"
    assert c["bubbleShown"] == 1                                 # only the tick hides it
    w.Run("SK_EYD_FakeEsc")
    assert counters(w)["armCalls"] == before + 1                 # one arm per hide
    assert tick(w)["ran"] is True
    assert counters(w)["bubbleShown"] == 0
    ui = list(code_lines(module("modEydUI.bas")))
    assert not [ln for ln in ui if "ontime" in ln.lower()]
    text = "\n".join(ui)
    for name in ("SK_EYD_KbProc", "HookKey"):
        body = proc_body(text, name)
        assert "OnTime" not in body and "Application.Run" not in body, name
    assert re.search(r"\bEydArmTick\(?\s*0\)?", proc_body(text, "HookKey"))
    assert "CallNextHookEx(mHook" in proc_body(text, "SK_EYD_KbProc")


def test_esc_dismissal_sticks_until_the_selection_leaves(shown):
    """Review M1: after Esc the caret moving inside the same finding does not bring the bubble back; it
    comes back once the selection left the finding and returned, and another finding shows at once."""
    w, a, b, d = shown
    w.Run("SK_EYD_FakeEsc")
    tick(w)
    assert counters(w)["bubbleShown"] == 0
    for pos in (7, 9, 10):                                       # Left / Right inside "resiko"
        d.Range(pos, pos).Select()
        w.Run("SK_EYD_FireSelection")
    c = counters(w)
    assert (c["bubbleShows"], c["bubbleShown"], c["hookInstalled"]) == (1, 0, 0)
    assert w.Run("SK_EYD_ShowBubbleFor", a["id"]) is False
    assert w.Run("SK_EYD_ShowBubbleFor", b["id"]) is True         # another finding: shown
    assert counters(w)["bubbleShows"] == 2
    w.Run("SK_EYD_FakeEsc")
    tick(w)
    d.Range(0, 0).Select()                                       # off every finding
    w.Run("SK_EYD_FireSelection")
    d.Range(8, 8).Select()
    w.Run("SK_EYD_FireSelection")
    c = counters(w)
    assert (c["bubbleShows"], c["bubbleShown"]) == (3, 1)


def test_form_hooks_release_the_bubble_state(shown):
    """Review M2: SK_FormSmokeTest and the eydbubble probe load the shared form, so modEydUI lets go of its
    bubble first (no stale loaded / window state)."""
    w, a, _, _ = shown
    assert counters(w)["bubbleShown"] == 1
    assert w.Run("SK_FormProbe", "eydbubble:" + a["id"]).split("|")[0].startswith("resiko")
    c = counters(w)
    assert (c["bubbleShown"], c["hookInstalled"]) == (0, 0)
    assert w.Run("SK_EYD_ShowBubbleFor", a["id"]) is True         # released, not dismissed: shows again
    assert w.Run("SK_FormSmokeTest") == "ok"
    assert counters(w)["bubbleShown"] == 0


def test_first_character_key_hides_bubble(shown):
    w, _, _, _ = shown
    before = counters(w)["armCalls"]
    for vk in (37, 38, 39, 40, 16, 17, 18, 33, 34, 35, 36, 112):   # arrows, Shift/Ctrl/Alt, Page, End/Home, F1
        w.Run("SK_EYD_FakeKey", vk)
    assert counters(w)["armCalls"] == before
    w.Run("SK_EYD_FakeKey", 67, True)                            # Ctrl+C types nothing
    assert counters(w)["armCalls"] == before
    w.Run("SK_EYD_FakeKey", 65)                                  # "a"
    assert counters(w)["armCalls"] == before + 1
    tick(w)
    assert counters(w)["bubbleShown"] == 0


def test_unicode_character_key_hides_bubble(shown):
    """RW1-2: a character typed as Unicode (VK_PACKET: the touch keyboard, dictation, SendInput) types too."""
    w, _, _, _ = shown
    before = counters(w)["armCalls"]
    w.Run("SK_EYD_FakeKey", 0xE7)
    assert counters(w)["armCalls"] == before + 1
    tick(w)
    assert counters(w)["bubbleShown"] == 0


def test_unicode_character_key_with_ctrl_held_hides_bubble(shown):
    """Review M3: VK_PACKET types whatever modifier state the hook reports (Ctrl alone would be a shortcut
    for a normal key, see test_first_character_key_hides_bubble)."""
    w, _, _, _ = shown
    before = counters(w)["armCalls"]
    w.Run("SK_EYD_FakeKey", 0xE7, True, False)
    assert counters(w)["armCalls"] == before + 1
    tick(w)
    assert counters(w)["bubbleShown"] == 0


def test_bubble_button_gives_word_the_focus_back():
    """RW1-2 (real-Word run: focus stayed on the bubble after a click): the bubble's own buttons (fromBubble)
    activate Word's window again before the bubble hides and after the action, then focus the text (_WwG);
    never in front of another application. Panel row buttons and right-click items call EydBubbleAction
    without fromBubble and keep the plain FocusDocument (the panel's focus rule, Task 31). Only the real-Word
    run (eyd_realword.py, A.apply_click / A.undo) sees the focus itself."""
    code = "\n".join(code_lines(module("modEydUI.bas")))
    act = proc_body(code, "EydBubbleAction")
    assert "Optional ByVal fromBubble As Boolean = False" in act
    assert act.index("If fromBubble Then FocusBackFromBubble") < act.index("EydHideBubble") < \
        act.index("Select Case")
    assert act.rindex("If fromBubble Then FocusBackFromBubble Else FocusDocument") > act.index("End Select")
    back = proc_body(code, "FocusBackFromBubble")
    assert "SK_IsQuiet()" in back and "EydFocusBackDecision(fg = 0, fg = main, OwnWindow(fg))" in back
    assert back.index("EydFocusBackDecision") < back.index("SetForegroundWindow main") < back.index("FocusDocument")
    assert code.count("SetForegroundWindow ") == 1 + 2                # one call, two Declares
    form = (ROOT / "src" / "forms" / "frmEydBubble.vba").read_text(encoding="ascii")
    for btn in ("btnApply", "btnIgnore", "btnIgnoreAll", "btnData"):
        body = proc_body(form, btn + "_Click")
        assert re.search(r"EydBubbleAction .*, True\s*$", body, re.M), btn
    panel = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    others = [ln.strip() for ln in code.splitlines() + list(code_lines(panel))
              if re.search(r"\bEydBubbleAction\b", ln) and "Sub EydBubbleAction" not in ln]
    assert len(others) == 4, others                                    # right-click x2, panel x2
    assert not [ln for ln in others if ln.rstrip().endswith("True")], others


def test_focus_back_decision(word):
    """Review M4: the pure decision of FocusBackFromBubble for the four foreground cases."""
    #           fg = 0  fg = main  fg own
    assert word.Run("EydFocusBackDecision", False, True, True) == "focus"      # Word's main window in front
    assert word.Run("EydFocusBackDecision", False, False, True) == "activate"  # the bubble (or a box) of ours
    assert word.Run("EydFocusBackDecision", False, False, False) == "skip"     # another application
    assert word.Run("EydFocusBackDecision", True, False, False) == "activate"  # nothing in front


def test_bubble_source_is_word2010_safe():
    text = module("modEydUI.bas")
    code = "\n".join(code_lines(text))
    assert not re.search(r"ActiveWindow\s*\.\s*Hwnd", code, re.I)
    assert 'CallByName(' in code and '"Hwnd"' in code
    stack, inside = [], []
    for line in code.splitlines():
        s = line.strip()
        if re.match(r"#If\b", s, re.I):
            stack.append(bool(re.match(r"#If\s+VBA7\s+Then", s, re.I)))
        elif re.match(r"#End If", s, re.I):
            stack.pop()
        if re.search(r"\bDeclare\b", s):
            inside.append((any(stack), s))
    assert stack == []
    assert inside and all(ok for ok, _ in inside), [s for ok, s in inside if not ok]


def test_no_temp_stub_for_bubble():
    for name in ("modEydUI.bas", "modEydRules.bas"):
        assert "TEMP stub" not in module(name), name
    assert "Function EydKbbiUrl(" not in module("modEydRules.bas")
    assert "Function EydKbbiUrl(" in module("modEydUI.bas")


# ---------- R3: the checker's own change ----------

def test_apply_does_not_trigger_bubble_or_tick(live, eyd, new_doc):
    """R3 (Task 24 -> 28): Apply shows no bubble, and the next ticks find the paragraph already re-checked."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah dan rencana kedepan disusun."])
    f = finding(eyd, "dimana")
    cursor(d, 1)
    live.Run("SK_EYD_ResetCounters")
    assert live.Run("SK_EYD_Apply", f["id"], 0) is True
    for _ in range(2):
        clock.advance()
        t = tick(live)
        assert t["ran"] is True and t["scanned"] == 0, t
    c = counters(live)
    assert (c["bubbleShows"], c["ticksScheduled"]) == (0, 1)


def test_no_bubble_after_apply_until_selection_change(live, eyd, new_doc):
    """R3 (the bubbleShows half of Task 27's test_no_tick_loop_after_apply): 5 ticks after Apply show no
    bubble; a selection change into another finding (Range.Select plus the synthetic SK_EYD_FireSelection:
    hidden Word need not raise WindowSelectionChange itself) shows it once."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah dan rencana kedepan disusun."])
    f = finding(eyd, "dimana")
    cursor(d, 1)
    live.Run("SK_EYD_ResetCounters")
    assert live.Run("SK_EYD_Apply", f["id"], 0) is True
    for _ in range(5):
        clock.advance()
        tick(live)
    assert counters(live)["bubbleShows"] == 0
    assert [g["teks"] for g in entry(live, 1)] == ["kedepan"]
    text = d.Paragraphs(1).Range.Text
    pos = text.index("kedepan") + 2
    d.Range(pos, pos).Select()
    live.Run("SK_EYD_FireSelection")
    c = counters(live)
    assert (c["bubbleShows"], c["bubbleShown"]) == (1, 1)
    live.Run("EydHideBubble")


def test_busy_selection_shows_no_bubble(live, eyd, new_doc):
    warm(live)
    d = live_doc(new_doc, ["Hasil resiko tinggi."])
    finding(eyd, "resiko")
    d.Range(8, 8).Select()
    live.Run("SK_EYD_ResetCounters")
    live.Run("SK_EYD_SetBusy", True)
    try:
        live.Run("SK_EYD_FireSelection")
    finally:
        live.Run("SK_EYD_SetBusy", False)
    assert counters(live)["bubbleShows"] == 0


# ---------- right-click items (Task 30, customUI14) ----------

CTX_TAGS = ["fix1", "fix2", "fix3", "ignore", "kbbi", "why", "data"]
CTX_CALLBACKS = ("SK_EydCtxGetLabel", "SK_EydCtxGetVisible", "SK_EydCtxOnAction")
CTX_RESIKO = "risiko (SkripsiKit)|Abaikan|Lihat di KBBI|Mengapa? (EYD)|Tandai sebagai kutipan data"


def ctx_items(w):
    """tag -> (visible, label) of every right-click item for the cached finding, via the real callbacks."""
    out = {}
    for tag in CTX_TAGS:
        vis, label = w.Run("SK_EYD_CtxItem", tag).split("|", 1)
        out[tag] = (vis == "1", label)
    return out


def right_click(w, d, pos):
    """The cursor at pos, then App_WindowBeforeRightClick's work (Word moves the caret there first, Spike 2)."""
    d.Range(pos, pos).Select()
    w.Run("SK_EYD_FireRightClick")


def ui_lang(ui):
    return "en" if ui.endswith("En") else "id"


def test_ctx_probe_for_resiko(eyd, word, new_doc):
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi."])
    finding(eyd, "resiko")
    right_click(word, d, 8)
    assert word.Run("SK_EYD_CtxProbe") == CTX_RESIKO
    items = ctx_items(word)
    assert all(items[t][0] for t in ("fix1", "ignore", "kbbi", "why", "data"))
    assert not any(items[t][0] for t in ("fix2", "fix3"))           # one suggestion
    assert items["fix2"][1] == "" and items["fix3"][1] == ""


def test_ctx_hidden_without_finding(eyd, word, new_doc):
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi."])
    finding(eyd, "resiko")
    right_click(word, d, 2)                                     # inside "Hasil": no finding
    assert word.Run("SK_EYD_CtxProbe") == ""
    assert ctx_items(word) == {t: (False, "") for t in CTX_TAGS}


def test_ctx_message_only_finding_has_no_fix_item(eyd, word, new_doc):
    """saran [] (AB-04): Abaikan and Mengapa? only, as the bubble has no Terapkan and no KBBI link there."""
    run(word, "settings.langId")
    d = new_doc(["2020 merupakan tahun pertama penelitian."])
    f = finding(eyd, "2020", "AB-04")
    assert f["saran"] == []
    right_click(word, d, 1)
    assert word.Run("SK_EYD_CtxProbe") == "Abaikan|Mengapa? (EYD)|Tandai sebagai kutipan data"


def test_ctx_labels_identical_to_bubble(eyd, word, new_doc):
    """The same finding gives the same texts in the bubble and in the menu, from the same lang keys: the
    suggestion (also "Hapus" for saran [""]), Abaikan and the KBBI link (the menu drops the link arrow). The
    " (SkripsiKit)" suffix on a suggestion item is the only other difference. Both UI languages."""
    for ui in ("settings.langId", "settings.langEn"):
        run(word, ui)
        try:
            d = new_doc(["Hasil resiko tinggi."])
            f = finding(eyd, "resiko")
            shown = probe(word, f["id"])
            saran = shown[0].split(f" {ARROW} ")[1]
            right_click(word, d, 8)
            assert json.loads(word.Run("SK_EYD_BubbleProbe"))["id"] == f["id"]   # the bubble's finding
            items = ctx_items(word)
            suffix = lang("ctx.eyd.fix", ui_lang(ui)).replace("{0}", "")
            assert suffix == " (SkripsiKit)"
            assert items["fix1"][1] == saran + suffix
            assert items["ignore"][1] == shown[4] == lang("form.frmEydBubble.btnIgnore", ui_lang(ui))
            assert items["kbbi"][1] + f" {NE}" == shown[6]
            assert items["why"][1] == lang("ctx.eyd.why", ui_lang(ui))
            d = new_doc(["Kegiatan ini meliputi: persiapan, pelaksanaan, dan evaluasi."])
            f = finding(eyd, ":", "TD-01")
            shown = probe(word, f["id"])
            right_click(word, d, d.Content.Text.index(":"))
            items = ctx_items(word)
            assert items["fix1"][1] == shown[0].split(f" {ARROW} ")[1] + suffix
            assert items["fix1"][1] == lang("eyd.saran.delete", ui_lang(ui)) + suffix
        finally:
            run(word, "settings.langId")
    assert lang("ctx.eyd.why") == "Mengapa? (EYD)"


def test_ctx_more_suggestions_give_more_items(eyd, word, new_doc):
    """Two suggestions: two items in the bubble's order (its cboSaran list)."""
    run(word, "settings.langId")
    with eyd_advanced(eyd):
        d = new_doc(["Iuran bulanan sebesar 15.000,- per anggota."])
        f = finding(eyd, "15.000,-", "AB-06")
        right_click(word, d, d.Content.Text.index("15.000") + 2)
        items = ctx_items(word)
        bubble = word.Run("SK_FormProbe", "eydbubblesaran:" + f["id"]).split("|")[2].split(";")
    assert [items["fix1"], items["fix2"], items["fix3"]] == [
        (True, bubble[0] + " (SkripsiKit)"), (True, bubble[1] + " (SkripsiKit)"), (False, "")]


def test_ctx_callbacks_do_not_raise(eyd, word, new_doc):
    """No cached finding, a stale one (a new check made new ids), another document and no document at all:
    every getLabel / getVisible gives "" / False and nothing raises; a click does nothing."""
    run(word, "settings.langId")
    hidden = {t: (False, "") for t in CTX_TAGS}
    d = new_doc(["Hasil resiko tinggi."])
    d.Range(8, 8).Select()
    word.Run("SK_EYD_FireRightClick")                           # before any check of this document
    assert ctx_items(word) == hidden
    finding(eyd, "resiko")
    right_click(word, d, 8)
    assert ctx_items(word)["fix1"][0] is True
    eyd.doc_check()                                             # the cached finding is no longer the model's
    assert ctx_items(word) == hidden
    word.Run("SK_EYD_CtxClick", "fix1")
    assert d.Content.Text.startswith("Hasil resiko")
    finding(eyd, "resiko")
    right_click(word, d, 8)
    other = new_doc(["Teks lain."])                             # another document is active
    assert ctx_items(word) == hidden
    other.Close(0)
    d.Activate()
    assert ctx_items(word)["fix1"][0] is True
    for doc in list(word.Documents):                            # review M2: really no document open
        doc.Close(0)
    assert word.Documents.Count == 0
    assert ctx_items(word) == hidden
    for t in CTX_TAGS:
        word.Run("SK_EYD_CtxClick", t)
    assert word.Run("SK_EYD_CtxProbe") == ""


def test_ctx_cache_belongs_to_the_click(eyd, word, new_doc):
    """Review I1: the cached finding counts only while the selection is the one the right-click left. A menu
    opened without that event (Shift+F10 after the caret moved) shows no EYD item, so no fix lands on a
    place the user did not pick."""
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi dan analisa data."])
    finding(eyd, "resiko")
    right_click(word, d, 8)
    assert word.Run("SK_EYD_CtxProbe") == CTX_RESIKO
    d.Range(2, 2).Select()                                      # caret moved, no new right-click event
    assert word.Run("SK_EYD_CtxProbe") == ""
    assert ctx_items(word) == {t: (False, "") for t in CTX_TAGS}
    word.Run("SK_EYD_CtxClick", "fix1")
    assert d.Content.Text.startswith("Hasil resiko tinggi")     # nothing applied
    d.Range(7, 9).Select()                                      # inside the same word, another selection
    assert word.Run("SK_EYD_CtxProbe") == ""
    right_click(word, d, 8)                                     # a new right-click at the finding
    assert word.Run("SK_EYD_CtxProbe") == CTX_RESIKO


def test_ctx_hidden_while_busy(eyd, word, new_doc):
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi."])
    finding(eyd, "resiko")
    right_click(word, d, 8)
    word.Run("SK_EYD_SetBusy", True)
    try:
        assert word.Run("SK_EYD_CtxProbe") == ""
    finally:
        word.Run("SK_EYD_SetBusy", False)
    assert word.Run("SK_EYD_CtxProbe") == CTX_RESIKO


def test_ctx_fix_item_applies(eyd, word, new_doc):
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi."])
    finding(eyd, "resiko")
    right_click(word, d, 8)
    word.Run("SK_EYD_CtxClick", "fix1")
    assert d.Content.Text.startswith("Hasil risiko tinggi.")
    assert word.Run("SK_EYD_CtxProbe") == ""                    # the finding left the model


def test_ctx_ignore_kbbi_and_why(eyd, word, new_doc):
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi."])
    f = finding(eyd, "resiko")
    right_click(word, d, 8)
    word.Run("SK_ClearLastMessage")
    word.Run("SK_EYD_CtxClick", "kbbi")                         # quiet mode: EydOpenUrl notifies the link
    assert word.Run("SK_LastMessage") == f["urlKbbi"]
    word.Run("EydHideBubble")
    word.Run("SK_EYD_ResetCounters")
    word.Run("SK_EYD_CtxClick", "why")                          # Mengapa? opens the bubble at the word
    c = counters(word)
    assert (c["bubbleShows"], c["bubbleShown"]) == (1, 1)
    word.Run("SK_EYD_CtxClick", "ignore")
    assert counters(word)["bubbleShown"] == 0
    assert word.Run("SK_EYD_BubbleProbe") == "null"
    assert word.Run("SK_EYD_CtxProbe") == ""
    assert d.Content.Text.startswith("Hasil resiko tinggi.")    # Abaikan never changes the text


def test_ctx_ids_unique_and_callbacks_prefixed():
    """Every control id of contextMenus14.xml is unique; every getLabel / getVisible / onAction value starts
    with SK_ and is defined exactly once in src/vba (Word finds a callback by macro name across all loaded
    templates, Spike 2 finding 1)."""
    root = ET.fromstring((ROOT / "src" / "ribbon" / "contextMenus14.xml").read_text(encoding="ascii"))
    ids = [el.get("id") for el in root.iter() if el.get("id")]
    eyd_ids = [i for i in ids if i.startswith("ctxEyd")]
    assert len(eyd_ids) == 6 * len(CTX_TAGS) and len(set(ids)) == len(ids)
    assert all(i.startswith(("ctxSame_", "ctxNum")) for i in ids if i not in eyd_ids)   # modSame, modChapterNum
    names = {el.get(a) for el in root.iter() for a in ("getLabel", "getVisible", "getPressed", "onAction") if el.get(a)}
    assert names == set(CTX_CALLBACKS) | {"SK_SameCtxGetLabel", "SK_SameCtxGetVisible", "SK_SameCtxOnAction"} | {
        "SK_NumCtxGetLabel", "SK_NumCtxGetVisible", "SK_NumCtxGetPressed", "SK_NumCtxOnAction"}
    src = [p.read_text(encoding="ascii") for p in sorted(VBA.glob("*.bas")) + sorted(VBA.glob("*.cls"))]
    for n in names:
        assert n.startswith("SK_")
        hits = sum(len(re.findall(rf"^Public Sub {n}\(", s, re.M)) for s in src)
        assert hits == 1, n


def test_ctx_callbacks_start_with_resume_next():
    """A run-time error in a ribbon callback opens a modal VBA dialog: each callback's first line is
    On Error Resume Next."""
    text = module("modEydUI.bas")
    for n in CTX_CALLBACKS:
        body = proc_body(text, n).splitlines()
        assert body[1].strip() == "On Error Resume Next", n


def test_wbrc_handler_never_invalidates(eyd, word, new_doc):
    """Spike 2 question 3: Word asks getVisible / getLabel at every menu open, so the right-click handler only
    caches the finding; no InvalidateControl there or in the callbacks. After a fake right-click event the
    callbacks read the cached finding."""
    ev = module("clsEydEvents.cls")
    m = re.search(r"Sub App_WindowBeforeRightClick\(.*?End Sub", ev, re.S)
    assert m and "Invalidate" not in m.group(0)
    assert "Invalidate" not in proc_body(module("modEydLive.bas"), "EydOnRightClick")
    ui = module("modEydUI.bas")
    for n in CTX_CALLBACKS + ("CtxFinding", "EydCtxLabel", "EydCtxVisible"):
        assert "Invalidate" not in proc_body(ui, n), n
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi."])
    finding(eyd, "resiko")
    before = word.Run("SK_RibbonCountInvalidations")
    right_click(word, d, 8)
    assert word.Run("SK_EYD_CtxProbe") == CTX_RESIKO
    assert word.Run("SK_RibbonCountInvalidations") == before


# ---------- findings panel (Task 31, frmEydPanel) ----------
# The panel is modeless; in the hidden test Word it is never shown (quiet mode). SK_FormProbe "eydpanel"
# loads the form, which fills itself from the active document's model, runs the probe operations after
# "eydpanel:" (";" separated: row=<i> = a click on row i, btn=<name> = a click on that button, safe =
# "Terapkan yang dipilih", track=<0|1>, confirm, cancel, live = a click on chkLiveDoc, group=<i>,
# tick=<id>:<0|1>, tickall=<0|1>, size=<w>,<h>) and returns what the form shows as JSON;
# "eydpanelconfirm" = "eydpanel:safe".

GROUP_ORDER = ["tidakBaku", "kataDepan", "penulisanKata", "tandaBaca", "hurufKapital", "angka", "hurufMiring"]
CAT_LABEL = {"A": "A aman", "B": "B saran", "C": "C lanjutan"}
ROW_BUTTONS = ["btnApply", "btnIgnore", "btnIgnoreAll", "btnKbbi", "btnRule", "btnDisable", "btnAddDict"]


def panel(w, which="eydpanel"):
    text = w.Run("SK_FormProbe", which)
    assert text, which
    return json.loads(text)


@pytest.fixture
def kept(word):
    """settings.json restored byte for byte (eyd.panel may store lexConsent, noIdNotice, spellOffAsked; the
    tests set eyd.live, disabledRules and the campus profile)."""
    from pathlib import Path
    home = Path(word.Run("SK_HomeDir"))
    path = home / "settings.json"
    old = path.read_bytes() if path.exists() else None
    prof = home / "profiles" / "format" / "uji-eyd-panel.json"
    yield home
    prof.unlink(missing_ok=True)
    if old is None:
        path.unlink(missing_ok=True)
    else:
        path.write_bytes(old)
    word.Run("SK_ReloadSettings")
    word.Run("SK_EYD_Reload")
    word.Run("SK_EYD_SetFakeVersion", 0)


def fill(t, *args):
    for i, a in enumerate(args):
        t = t.replace("{%d}" % i, str(a))
    return t


def test_panel_probe_lists_and_counts(eyd, word, new_doc):
    """Every finding of the model in document order: quote, suggestion (the bubble's text: "Hapus" for a
    deletion), category; the summary and the group filter count per group; the apply-safe button counts
    SK_EYD_SafeList."""
    run(word, "settings.langId")
    new_doc(["Data dimana diolah dengan analisa yang baik.", "2020 merupakan tahun pertama penelitian.",
             "Kegiatan ini meliputi: persiapan, pelaksanaan, dan evaluasi."])
    found = eyd.doc_check()["findings"]
    p = panel(word)
    assert p["confirm"] is False
    assert p["ids"] == [f["id"] for f in found]
    for row, f in zip(p["rows"], found):
        assert row[0] == f["teks"]
        assert row[1] == ((f["saran"][0] or lang("eyd.saran.delete")) if f["saran"] else "")
        assert row[2] == CAT_LABEL[f["kategori"]]
    assert [r[1] for r in p["rows"] if r[0] == ":"] == ["Hapus"]
    counts = {}
    for f in found:
        counts[f["kelompok"]] = counts.get(f["kelompok"], 0) + 1
    order = [g for g in GROUP_ORDER if g in counts]
    assert p["groups"] == [f"Semua ({len(found)})"] + [f"{lang('eyd.group.' + g)} ({counts[g]})" for g in order]
    assert p["group"] == 0
    assert p["summary"] == fill(lang("eyd.panel.summary"), len(found),
                                ", ".join(f"{lang('eyd.group.' + g)} {counts[g]}" for g in order))
    safe = json.loads(word.Run("SK_EYD_SafeList"))
    assert safe
    assert p["ticks"] == [i for i in p["ids"] if i in {f["id"] for f in safe}]   # the A rows, in row order
    assert p["applySafe"] == [True, True, fill(lang("eyd.panel.applyPicked"), len(safe))]
    assert not any(p["buttons"][b] for b in ROW_BUTTONS)            # no row chosen yet
    g = panel(word, "eydpanel:group=1")                              # the filter: one group only
    assert g["group"] == 1
    assert g["ids"] == [f["id"] for f in found if f["kelompok"] == order[0]]


def test_panel_quote_is_at_most_40_chars(word):
    assert word.Run("EydShortQuote", "a" * 40) == "a" * 40
    assert word.Run("EydShortQuote", "a" * 50) == "a" * 39 + "…"
    assert word.Run("EydShortQuote", "a\tb") == "a b"


def test_panel_empty_and_unchecked(eyd, word, new_doc):
    run(word, "settings.langId")
    new_doc(["Kalimat ini sudah baik."])
    assert panel(word)["summary"] == lang("eyd.panel.notChecked")
    eyd.doc_check()
    p = panel(word)
    assert p["summary"] == lang("eyd.panel.none") and p["rows"] == []
    assert p["applySafe"][:2] == [True, False]                       # nothing safe: shown, not clickable


def test_panel_live_doc_checkbox(eyd, word, new_doc, kept):
    """P1: chkLiveDoc shows EydLiveFor; its click runs eyd.toggleLiveDoc; disabled with the tEydLive
    screentip while the global toggle is off."""
    run(word, "settings.langId")
    word.Run("SK_EYD_SetSetting", "live", "true")
    d = new_doc(["Hasil resiko tinggi."])                           # no SkripsiKit.Profile
    assert panel(word)["live"] == [False, True, ""]
    p = panel(word, "eydpanel:live")
    assert d.Variables("SkripsiKit.EYD.Live").Value == "aktif"
    assert p["live"] == [True, True, ""]
    assert panel(word)["live"][0] is True
    word.Run("SK_EYD_SetSetting", "live", "false")
    assert panel(word)["live"] == [False, False, lang("ribbon.tEydLive.screentip")]
    code = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    assert "chkLiveDoc.Visible = Not confirm And chkLiveDoc.Enabled" in proc_body(code, "ShowMode")   # hidden, not etched


def test_panel_lists_profile_overrides(eyd, word, new_doc, kept):
    """P3: lblProfile lists the rules the campus profile lowered; hidden when there are none."""
    run(word, "settings.langId")
    new_doc(["x"])
    assert panel(word)["profile"] == [False, ""]
    prof = kept / "profiles" / "format"
    prof.mkdir(parents=True, exist_ok=True)
    (prof / "uji-eyd-panel.json").write_text(json.dumps(
        {"id": "uji-eyd-panel", "extends": "umum", "name": "Uji panel", "eyd": {"overrides": {"AB-06": "off"}}}),
        encoding="utf-8")
    (kept / "settings.json").write_text(json.dumps({"formatProfile": "uji-eyd-panel"}), encoding="utf-8")
    word.Run("SK_ReloadSettings")
    word.Run("SK_EYD_Reload")
    new_doc(["x"])
    vis, text = panel(word)["profile"]
    assert vis is True and "AB-06" in text
    assert text == fill(lang("eyd.panel.profile"), f"AB-06 (B{ARROW}{lang('eyd.cat.off')})")
    assert text.startswith("Diturunkan profil kampus: ")


def test_panel_hides_apply_safe_on_word2007(eyd, word, new_doc, kept):
    new_doc(["Data dimana diolah."])
    eyd.doc_check()
    assert panel(word)["applySafe"][0] is True
    word.Run("SK_EYD_SetFakeVersion", 12)
    assert panel(word)["applySafe"][0] is False
    assert panel(word)["buttons"]["btnApplySafe"] is False


def test_panel_apply_safe_blocked_message(eyd, word, new_doc):
    """R2: ApplySafeAllowed runs before the confirm mode; a block shows its message in lblSummary."""
    run(word, "settings.langId")
    d = new_doc(["Data dimana diolah."])
    eyd.doc_check()
    d.Protect(3)                                                    # wdAllowOnlyReading
    try:
        p = panel(word, "eydpanelconfirm")
    finally:
        d.Unprotect()
    assert p["summary"] == lang("msg.eyd.batchProtected")
    assert p["confirm"] is False and p["confirmBtn"][0] is False and p["track"][0] is False


def test_panel_apply_safe_confirm_lists_exactly_safe_findings(eyd, word, new_doc):
    run(word, "settings.langId")
    d = new_doc(["Data dimana diolah dan rencana kedepan disusun.", "2020 merupakan tahun pertama penelitian.",
                 "Hasil resiko tinggi."])
    found = eyd.doc_check()["findings"]
    safe = list(reversed(json.loads(word.Run("SK_EYD_SafeList"))))   # apply order is end to start
    assert safe and len(safe) < len(found)
    p = panel(word, "eydpanelconfirm")
    assert p["confirm"] is True
    assert p["ids"] == [s["id"] for s in safe]
    assert p["rows"] == [[s["teks"], s["saran"] or lang("eyd.saran.delete"), CAT_LABEL["A"]] for s in safe]
    assert p["track"] == [True, False]
    assert p["confirmBtn"] == [True, f"Terapkan ({len(safe)})"]
    assert p["summary"] == fill(lang("eyd.panel.confirmInfo"), len(safe))
    assert not any(p["buttons"][b] for b in ROW_BUTTONS + ["btnApplySafe", "btnRecheck"])
    assert p["buttons"]["btnCancel"] is True
    text = d.Content.Text
    p = panel(word, "eydpanel:safe;cancel")                         # Batal: back, nothing changed
    assert p["confirm"] is False and d.Content.Text == text and len(p["ids"]) == len(found)
    p = panel(word, "eydpanel:safe;confirm")                        # Terapkan: exactly that list
    assert p["confirm"] is False
    assert "di mana" in d.Content.Text and "ke depan" in d.Content.Text
    assert json.loads(word.Run("SK_EYD_SafeList")) == []
    assert d.Revisions.Count == 0
    assert p["summary"].startswith(fill(lang("eyd.panel.applied"), len(safe)))
    assert set(p["ids"]) == {f["id"] for f in found} - {s["id"] for s in safe}


def test_panel_apply_safe_as_tracked(eyd, word, new_doc):
    d = new_doc(["Data dimana diolah."])
    eyd.doc_check()
    user = word.UserName
    panel(word, "eydpanel:safe;track=1;confirm")
    assert d.Revisions.Count >= 1 and d.TrackRevisions is False and word.UserName == user


def test_panel_row_click_selects_range(eyd, word, new_doc):
    d = new_doc(["Data dimana diolah.", "Hasil resiko tinggi."])
    found = eyd.doc_check()["findings"]
    i = [f["teks"] for f in found].index("resiko")
    d.Range(0, 0).Select()
    word.Run("EydHideBubble")
    word.Run("SK_EYD_ResetCounters")
    p = panel(word, f"eydpanel:row={i}")
    start = d.Paragraphs(2).Range.Start + len("Hasil ")
    sel = word.Selection
    assert (sel.Start, sel.End, sel.Text) == (start, start + 6, "resiko")
    c = counters(word)
    assert c["bubbleShown"] == 1 and c["bubbleShows"] >= 1
    assert p["selected"] == i
    word.Run("EydHideBubble")


def test_panel_row_buttons(eyd, word, new_doc, kept):
    """Terapkan only with a suggestion, KBBI only for word findings, "Tambah ke kamus saya" only for word
    findings; Abaikan drops exactly that row; Terapkan applies; Matikan aturan ini drops the rule."""
    run(word, "settings.langId")
    d = new_doc(["Data dimana diolah.", "2020 merupakan tahun pertama penelitian.", "Hasil resiko tinggi."])
    found = eyd.doc_check()["findings"]
    at = {f["teks"]: i for i, f in enumerate(found)}
    b = panel(word, f"eydpanel:row={at['resiko']}")["buttons"]
    assert all(b[n] for n in ROW_BUTTONS)
    b = panel(word, f"eydpanel:row={at['2020']}")["buttons"]
    assert (b["btnApply"], b["btnKbbi"], b["btnAddDict"], b["btnRule"], b["btnIgnore"]) == (False, False, False, True, True)
    b = panel(word, f"eydpanel:row={at['dimana']}")["buttons"]
    assert (b["btnApply"], b["btnKbbi"], b["btnAddDict"]) == (True, False, False)
    word.Run("SK_ClearLastMessage")
    panel(word, f"eydpanel:row={at['resiko']};btn=btnKbbi")
    assert word.Run("SK_LastMessage") == found[at["resiko"]]["urlKbbi"]
    p = panel(word, f"eydpanel:row={at['dimana']};btn=btnIgnore")
    assert p["ids"] == [f["id"] for f in found if f["teks"] != "dimana"]
    assert p["selected"] == -1 and not any(p["buttons"][n] for n in ROW_BUTTONS)
    p = panel(word, f"eydpanel:row={p['ids'].index(found[at['resiko']]['id'])};btn=btnApply")
    assert "risiko" in d.Paragraphs(3).Range.Text
    p = panel(word, f"eydpanel:row={p['ids'].index(found[at['2020']]['id'])};btn=btnDisable")
    assert found[at["2020"]]["aturan"] in json.loads(word.Run("SK_EYD_Setting", "disabledRules"))
    assert p["ids"] == []


def test_panel_open_asks_consent_once(eyd, word, new_doc, kept):
    """F10: opening the panel is a click, so it asks the .lex question once (before the check)."""
    run(word, "settings.langId")
    new_doc(["Data dimana diolah."])
    word.Run("SK_EYD_SetLexConsent", "")
    word.Run("SK_EYD_SetFakeLexAvailable", True)
    word.Run("SK_SetTestAnswer", False)
    word.Run("SK_ClearLastAsk")
    run(word, "eyd.panel")
    flat = lambda s: s.replace("\r\n", "\n").replace("\r", "\n")  # noqa: E731  VBA vbCr / vbLf
    assert flat(lang("msg.eyd.lexConsent")) in flat(word.Run("SK_LastAsk"))
    assert json.loads(word.Run("SK_EYD_Setting", "lexConsent")) == "tidak"
    assert word.Run("SK_EYD_PanelOpen") is True
    word.Run("SK_ClearLastAsk")
    run(word, "eyd.panel")
    assert word.Run("SK_LastAsk") == ""
    word.Run("EydClosePanel")
    assert word.Run("SK_EYD_PanelOpen") is False


def test_panel_open_checks_without_closing_message(eyd, word, new_doc, kept):
    """The panel shows the counts itself: a complete check gives no extra message box."""
    run(word, "settings.langId")
    new_doc(["Data dimana diolah."])
    word.Run("SK_ClearLastMessage")
    run(word, "eyd.panel")
    assert lang("msg.eyd.checkDone").split("{0}")[0] not in word.Run("SK_LastMessage")
    assert [r[0] for r in panel(word)["rows"]] == ["dimana"]
    word.Run("EydClosePanel")


def test_panel_refreshes_after_clear_marks(eyd, word, new_doc, kept):
    """Task 25 M8: "Hapus tanda abaikan" while the panel is open re-checks the document, so the panel never
    lists a stale model."""
    run(word, "settings.langId")
    d = new_doc(["Data dimana diolah.", "Hasil resiko tinggi."])
    d.Paragraphs(1).Range.Select()
    run(word, "eyd.skipMark")
    run(word, "eyd.panel")
    assert "dimana" not in [r[0] for r in panel(word)["rows"]]
    run(word, "eyd.clearMarks")
    assert "dimana" in [r[0] for r in panel(word)["rows"]]
    word.Run("EydClosePanel")


def test_panel_form_hooks_release_the_panel_state(eyd, word, new_doc):
    """Like the bubble (review M2): the smoke test and the probes leave no loaded panel behind."""
    new_doc(["Data dimana diolah."])
    eyd.doc_check()
    assert word.Run("SK_FormSmokeTest") == "ok"
    panel(word)
    assert word.Run("SK_EYD_PanelLoaded") is False


def test_panel_source_rules():
    """The fill guards every change event; the panel never shows a dialog of its own (messages go to
    lblSummary or through the shared actions); btnApplySafe asks ApplySafeAllowed with 2 arguments, so the
    Track Changes question stays inside SK_EYD_ApplySafe (Task 24 carry)."""
    code = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    for h in ("lstFindings_Click", "cboGroup_Change", "chkLiveDoc_Click"):
        assert "If mFilling Then Exit Sub" in proc_body(code, h), h
    assert "MsgBox" not in code and "Notify " not in code
    body = proc_body(code, "btnApplySafe_Click")
    assert re.search(r"ApplySafeAllowed\(\s*\w+\s*,\s*\w+\s*\)", body)


# ---------- panel, review fix round 1 ----------

PANEL_HANDLERS = ["lstFindings_Click", "cboGroup_Change", "chkLiveDoc_Click", "chkAll_Click"] + [
    f"{b}_Click" for b in ROW_BUTTONS + ["btnApplySafe", "btnConfirm", "btnCancel", "btnRecheck", "btnClose", "btnData"]]


def safe_ids(w):
    return [s["id"] for s in reversed(json.loads(w.Run("SK_EYD_SafeList")))]


def test_panel_confirm_applies_only_the_shown_list(eyd, word, new_doc):
    """Review C1: Terapkan applies only while SK_EYD_SafeList is exactly the shown list (set and order). A
    model change while the confirm list is up (the bubble applied one of them; new text added and checked)
    applies nothing, shows the current list again with a note and stays in the confirm mode."""
    run(word, "settings.langId")
    d = new_doc(["Data dimana diolah dan rencana kedepan disusun."])
    found = eyd.doc_check()["findings"]
    kd = {f["teks"]: f["id"] for f in found}
    assert safe_ids(word) == [kd["dimana"], kd["kedepan"]]
    note = lang("eyd.panel.listChanged")
    p = panel(word, f"eydpanel:safe;bubble=apply:{kd['kedepan']};confirm")
    assert "ke depan" in d.Content.Text                               # the bubble's own Terapkan
    assert "dimana" in d.Content.Text                                 # nothing applied by the panel
    assert p["confirm"] is True and p["ids"] == safe_ids(word) and len(p["ids"]) == 1   # re-checked: new id
    assert p["summary"] == note + " " + fill(lang("eyd.panel.confirmInfo"), 1)
    assert p["confirmBtn"] == [True, "Terapkan (1)"]
    p = panel(word, "eydpanel:safe;add=Lalu dimana lagi.;confirm")    # a new safe finding meanwhile
    assert d.Content.Text.count("dimana") == 2 and d.Revisions.Count == 0
    assert p["confirm"] is True and p["ids"] == safe_ids(word) and len(p["ids"]) == 2
    assert p["summary"].startswith(note)
    p = panel(word, "eydpanel:safe;confirm")                          # unchanged list: applied
    assert p["confirm"] is False and "dimana" not in d.Content.Text
    assert p["summary"].startswith(fill(lang("eyd.panel.applied"), 2))


def test_panel_handlers_do_nothing_while_busy(eyd, word, new_doc):
    """Review I2: while the checker works (gEydBusy; a full check calls DoEvents) the panel's handlers return
    at once: no confirm mode, no selection, no action."""
    d = new_doc(["Data dimana diolah.", "Hasil resiko tinggi."])
    eyd.doc_check()
    d.Range(0, 0).Select()
    word.Run("EydHideBubble")
    word.Run("SK_EYD_ResetCounters")
    text = d.Content.Text
    word.Run("SK_EYD_SetBusy", True)
    try:
        assert panel(word, "eydpanel:safe")["confirm"] is False
        panel(word, "eydpanel:row=0;btn=btnApply;btn=btnIgnore")
    finally:
        word.Run("SK_EYD_SetBusy", False)
    assert word.Selection.Start == 0 and word.Selection.End == 0
    assert counters(word)["bubbleShown"] == 0 and d.Content.Text == text
    assert panel(word, "eydpanel:safe")["confirm"] is True              # idle again: it works
    code = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    for h in PANEL_HANDLERS:
        body = proc_body(code, h)
        first = [ln.strip() for ln in body.splitlines()[1:] if ln.strip() and not ln.strip().startswith(("Dim ", "'"))]
        assert first[0] == "If gEydBusy Then Exit Sub", h


def test_panel_confirm_mode_follows_a_document_switch(eyd, word, new_doc):
    """Review minor: the confirm list belongs to one document; when another becomes active the panel leaves
    the confirm mode with a note and lists the active document."""
    run(word, "settings.langId")
    a = new_doc(["Hasil resiko tinggi."])
    fa = eyd.doc_check()["findings"]
    new_doc(["Data dimana diolah."])
    eyd.doc_check()
    p = panel(word, "eydpanel:safe;other=" + a.Name)
    assert word.ActiveDocument.FullName == a.FullName
    assert p["confirm"] is False and p["ids"] == [f["id"] for f in fa]
    assert p["summary"].startswith(lang("eyd.panel.otherDoc"))


def test_panel_without_document(word):
    """Review minor: no document open shows a neutral text, not "belum diperiksa"."""
    run(word, "settings.langId")
    for d in list(word.Documents):
        d.Close(0)
    assert word.Documents.Count == 0
    p = panel(word)
    assert p["summary"] == lang("eyd.panel.noDoc") and p["rows"] == []


def test_panel_focus_and_single_refill_rules():
    """Review I1 (panel side): the list takes the focus after Show and after every fill; review minors: a
    failed fill still leaves the confirm mode, Periksa ulang refills once, a direct fill clears the pending
    refill, and the confirm list uses the list's own row builder."""
    code = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    refill = proc_body(code, "Refill")
    done = refill.split("Done:", 1)[1]
    assert "ShowMode False" in done and "FocusList" in done and "EydPanelFilled" in refill
    assert "Refill" not in proc_body(code, "btnRecheck_Click").replace("If Not EydPanelIsLoaded() Then Refill", "")
    assert "PutRow" in proc_body(code, "FillRows") and "PutRow" in proc_body(code, "ShowSafeList")
    ui = module("modEydUI.bas")
    assert "frmEydPanel.FocusList" in proc_body(ui, "EydOpenPanel")
    assert "SyncFromModel" in proc_body(ui, "EydPanelSync")


def test_panel_focus_only_on_user_actions(eyd, word, new_doc):
    """Fix round 2: a refill driven by the model (EydPanelChanged's sync: a live tick, the bubble, a document
    switch) never takes the focus while the panel is not the foreground window; a user action in the panel
    (a filter change, a button, the open action) gives the list the focus (counter panelFocus)."""
    new_doc(["Data dimana diolah dengan analisa yang baik."])
    eyd.doc_check()
    word.Run("SK_EYD_ResetCounters")
    panel(word, "eydpanel:sync;sync")                               # Initialize's fill + two model refills
    word.Run("SK_EydInvalidateCount")
    assert counters(word).get("panelFocus", 0) == 0
    panel(word, "eydpanel:group=1")                                  # the user picks a group
    assert counters(word)["panelFocus"] == 1
    panel(word, "eydpanel:safe;cancel")                              # Terapkan semua yang aman, then Batal
    assert counters(word)["panelFocus"] == 3
    code = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    done = proc_body(code, "Refill").split("Done:", 1)[1]
    assert re.search(r"^\s*FocusList\s*(?:'.*)?$", done, re.M)          # no userAction on the model path
    for h in ("cboGroup_Change", "btnConfirm_Click", "btnCancel_Click", "RowAction", "ShowSafeList"):
        assert "FocusList True" in proc_body(code, h), h
    assert "EydPanelIsForeground(Me)" in proc_body(code, "FocusList")
    fg = proc_body(module("modEydUI.bas"), "EydPanelIsForeground")
    assert "GetForegroundWindow() = h" in fg and "SK_IsQuiet()" in fg
    ssl = proc_body(code, "ShowSafeList")
    assert "On Error GoTo Fail" in ssl and "mFilling = False" in ssl.split("Fail:", 1)[1]


# ---------- panel, "Terapkan yang dipilih" (owner request) ----------
# Every row carries a tick box (its own first column, a plain single-select list): after every fill the A rows are
# ticked, the B rows are not, and C rows or rows that cannot be applied (no suggestion, mixed formatting,
# data-quote hint rows) are never tickable. "Pilih semua" ticks every tickable row. The confirm mode lists
# SK_EYD_PickedList of the ticked ids (chkTrack starts ticked when a B is picked) and Terapkan runs
# SK_EYD_ApplyPicked: the same pipeline as apply-safe, one undo record.


def test_panel_ticks_a_rows_by_default_and_never_c(eyd, word, new_doc):
    run(word, "settings.langId")
    set_baku(eyd, "resiko", "B", "")
    with eyd_advanced(eyd):                                   # TK-04b is C: it shows with Saran lanjutan only
        new_doc(["Data dimana diolah.", "Hasil resiko tinggi.", "Nilai meningkat, sehingga dapat diterima."])
        found = eyd.doc_check()["findings"]
        at = {f["teks"]: f for f in found}
        a, b = at["dimana"]["id"], at["resiko"]["id"]
        c = [f for f in found if f["aturan"] == "TK-04b"][0]["id"]
        assert (at["dimana"]["kategori"], at["resiko"]["kategori"]) == ("A", "B")
        p = panel(word)
        assert p["ticks"] == [a] and p["chkAll"] == [True, False]
        assert p["applySafe"][2] == fill(lang("eyd.panel.applyPicked"), 1)
        summary = p["summary"]
        p = panel(word, f"eydpanel:tick={c}:1")               # a C row: unticked again, nothing else shown
        assert p["ticks"] == [a] and p["summary"] == summary
        p = panel(word, f"eydpanel:tick={b}:1")               # a B row is tickable, just not by default
        assert p["ticks"] == [a, b] and p["chkAll"] == [True, True]
        p = panel(word, "eydpanel:tickall=1")                 # "Pilih semua": A and B only, never C
        assert p["ticks"] == [a, b] and p["chkAll"] == [True, True]
        assert p["applySafe"] == [True, True, fill(lang("eyd.panel.applyPicked"), 2)]


def test_tick_column_ticks_and_the_row_navigates(eyd, word, new_doc):
    """Owner report (real Word): with MSForms' MultiSelect ticks a row click raised no Click, so it neither
    selected the text nor showed the row buttons, and any click flipped the tick while the button count
    stayed. Now a click on the tick column flips the tick (and only that), a click on the row navigates and
    keeps the ticks; C rows draw no box."""
    run(word, "settings.langId")
    set_baku(eyd, "resiko", "B", "")
    with eyd_advanced(eyd):
        new_doc(["Data dimana diolah.", "Hasil resiko tinggi.", "Nilai meningkat, sehingga dapat diterima."])
        found = eyd.doc_check()["findings"]
        at = {f["teks"]: f for f in found}
        a, b = at["dimana"]["id"], at["resiko"]["id"]
        c = [f for f in found if f["aturan"] == "TK-04b"][0]["id"]
        p = panel(word)
        ia, ib, ic = p["ids"].index(a), p["ids"].index(b), p["ids"].index(c)
        assert p["rows"][ia][0] == "dimana"                     # the probe rows skip the tick column
        p = panel(word, f"eydpanel:row={ib}")                    # a row click: navigation, ticks unchanged
        assert p["ticks"] == [a] and p["selected"] == ib
        assert p["buttons"]["btnApply"] is True, p["buttons"]          # the row buttons show again
        p = panel(word, f"eydpanel:tickclick={ib}")              # the tick column: B ticked, count follows
        assert p["ticks"] == [a, b] and p["applySafe"][2] == fill(lang("eyd.panel.applyPicked"), 2)
        p = panel(word, f"eydpanel:tickclick={ib};tickclick={ia}")   # (each probe opens the panel afresh)
        assert p["ticks"] == [b]
        p = panel(word, f"eydpanel:tickclick={ic}")              # a C row has no box: nothing changes
        assert p["ticks"] == [a]
    code = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    assert "MultiSelect" not in json.dumps(json.loads((ROOT / "src" / "forms" / "frmEydPanel.json").read_text()))
    assert "mDownX < TICK_W Then Exit Sub" in proc_body(code, "lstFindings_Click")
    assert "ToggleTickAt" in proc_body(code, "lstFindings_MouseUp") and "KeyAscii = 32" in proc_body(code, "lstFindings_KeyPress")


def test_apply_picked_applies_a_and_b_in_one_undo(eyd, word, new_doc):
    run(word, "settings.langId")
    set_baku(eyd, "resiko", "B", "")
    d = new_doc(["Data dimana diolah.", "Hasil resiko tinggi."])
    before = d.Content.Text
    found = eyd.doc_check()["findings"]
    kd = {f["teks"]: f["id"] for f in found}
    assert word.Run("SK_EYD_ApplyPicked", kd["dimana"] + "|" + kd["resiko"], False) == 2
    assert "di mana" in d.Paragraphs(1).Range.Text and "risiko" in d.Paragraphs(2).Range.Text
    d.Undo(1)                                                 # one undo record: both edits gone at once
    assert d.Content.Text == before


def test_picked_list_refuses_c_and_unknown_ids(eyd, word, new_doc):
    run(word, "settings.langId")
    set_baku(eyd, "resiko", "B", "")
    with eyd_advanced(eyd):
        new_doc(["Data dimana diolah.", "Hasil resiko tinggi.", "Nilai meningkat, sehingga dapat diterima."])
        found = eyd.doc_check()["findings"]
        c = [f for f in found if f["aturan"] == "TK-04b"][0]["id"]
        a = [f for f in found if f["teks"] == "dimana"][0]["id"]
        assert json.loads(word.Run("SK_EYD_PickedList", c + "|fictitious-id")) == []
        lst = json.loads(word.Run("SK_EYD_PickedList", a))
        assert [x["id"] for x in lst] == [a] and lst[0]["kategori"] == "A"


def test_track_changes_ticked_for_b(eyd, word, new_doc):
    """A B is a suggestion, so the confirm mode starts with chkTrack ticked (every change rejectable
    later); an all-A pick starts unticked (the old behaviour)."""
    run(word, "settings.langId")
    set_baku(eyd, "resiko", "B", "")
    new_doc(["Hasil resiko tinggi."])
    b = [f for f in eyd.doc_check()["findings"] if f["teks"] == "resiko"][0]["id"]
    p = panel(word, f"eydpanel:tickall=0;tick={b}:1;safe")
    assert p["confirm"] is True and p["track"] == [True, True]
    assert p["confirmBtn"] == [True, "Terapkan (1)"]
    assert p["pick"] == b
    new_doc(["Data dimana diolah."])
    eyd.doc_check()
    assert panel(word, "eydpanel:safe")["track"] == [True, False]


def test_tracked_apply_says_the_marks_stay(eyd, word, new_doc):
    """Owner 2026-11-27: after "Terapkan yang dipilih" as tracked changes the text kept its revision marks
    (and the PDF showed them) with only "n perbaikan diterapkan" said; the panel now says they are tracked
    changes and how to accept them."""
    run(word, "settings.langId")
    set_baku(eyd, "resiko", "B", "")
    d = new_doc(["Hasil resiko tinggi."])
    b = [f for f in eyd.doc_check()["findings"] if f["teks"] == "resiko"][0]["id"]
    try:
        p = panel(word, f"eydpanel:tickall=0;tick={b}:1;safe;track=1;confirm")
        assert d.Revisions.Count > 0
        assert p["summary"].startswith(fill(lang("eyd.panel.appliedTracked"), 1))
        assert "Accept All Changes" in p["summary"]
    finally:
        d.Revisions.AcceptAll()


def test_apply_button_disabled_at_zero(eyd, word, new_doc):
    run(word, "settings.langId")
    new_doc(["Data dimana diolah."])
    eyd.doc_check()
    p = panel(word, "eydpanel:tickall=0")                     # nothing ticked: greyed, counted 0
    assert p["applySafe"] == [True, False, fill(lang("eyd.panel.applyPicked"), 0)]
    assert p["chkAll"] == [True, False]


# ---------- panel, resizable and remembered size ----------


def test_panel_size_is_remembered(eyd, word, new_doc):
    """The panel is resizable and remembers its size: a size set as a drag would (size=<w>,<h>) is stored
    on close (eyd.panelWidth / panelHeight) and restored on the next open, before PlacePanel; smaller than
    the design size gives the design size."""
    run(word, "settings.langId")
    new_doc(["Data dimana diolah."])
    eyd.doc_check()
    design = panel(word)["size"]
    assert design == [340, 420]                                  # the design size is the minimum
    try:
        assert panel(word, "eydpanel:size=460,540")["size"] == [460, 540]
        assert json.loads(word.Run("SK_EYD_Setting", "panelWidth")) == 460
        assert panel(word)["size"] == [460, 540]                 # closed and reopened: remembered
        assert panel(word, "eydpanel:size=200,100")["size"] == design   # the minimum holds
    finally:
        word.Run("SK_EYD_SetSetting", "panelWidth", "null")
        word.Run("SK_EYD_SetSetting", "panelHeight", "null")
    assert panel(word)["size"] == design


def test_panel_frame_reaches_the_real_window():
    """Owner report: the panel edge did not resize in real Word although the size hook passed. PanelHwnd
    found the window but never returned it (0), so EydPanelResizable and EydPanelIsForeground did
    nothing; and the theme's flat button faces stayed where the buttons had been. Quiet mode has no
    window, so this guards the code; the real-Word check is SK_EYD_PanelFrameInfo (hwnd|style|thick)."""
    ui = module("modEydUI.bas")
    assert re.search(r"^\s*PanelHwnd = h\s*$", proc_body(ui, "PanelHwnd"), re.M)
    res = proc_body(ui, "EydPanelResizable")
    assert "Or WS_THICKFRAME" in res and "SWP_FRAMECHANGED" in res and 'PanelLog "resizable"' in res
    assert "WS_THICKFRAME) <> 0" in proc_body(ui, "SK_EYD_PanelFrameInfo")
    code = (ROOT / "src" / "forms" / "frmEydPanel.vba").read_text(encoding="ascii")
    assert "EydPanelResizable Me" in proc_body(code, "UserForm_Activate")
    rs = proc_body(code, "UserForm_Resize")
    assert rs.index("ResizeLayout") < rs.index("ThemeRefit Me")


# ---------- data quotes (Task 32, spec 10.15, P7) ----------
# A paragraph with at least dataHintCount (3) ragam words, or whose findings cover at least dataHintRatio (0.3)
# of its words (and at least 3 of them) in a paragraph of at least dataHintMinWords (15) words, shows one hint
# instead of its findings: one panel row "Sepertinya ini kutipan data" and the same text in the bubble, each
# with the button "Tandai sebagai kutipan data".

SLANG = "gak tau sih tapi udah bagus bgt"
SHORT_DENSE = "Hasil resiko tinggi dan data di analisis ."          # RW1-1: 3 findings on 3 of 8 words
LONG_DENSE = ("analisa resiko dimana kedepan data hasil uji ini dan itu juga ada analisa resiko dimana "
              "kedepan")                                            # 16 words, 8 of them findings
DATA_LABEL = "Tandai sebagai kutipan data"
NOPROOF_VAR = "SkripsiKit.EYD.NoProof"


def data_kinds(d):
    for v in d.Variables:
        if v.Name == NOPROOF_VAR:
            return sorted(m["k"] for m in json.loads(v.Value)["marks"])
    return []


def hint_row():
    return [lang("eyd.hint.title"), SLANG, ""]


def test_data_hint_groups_slang_paragraph(eyd, word, new_doc):
    """The comment shows one hint row and none of its single findings; its button marks the paragraph."""
    run(word, "settings.langId")
    d = new_doc(["Data dimana diolah.", SLANG])
    found = eyd.doc_check()["findings"]
    assert {f["aturan"] for f in found if f["paraStart"] == d.Paragraphs(2).Range.Start} == {"LX-R"}
    assert word.Run("SK_EYD_EntryHint", 2) is True and word.Run("SK_EYD_EntryHint", 1) is False
    p = panel(word)
    assert p["rows"] == [["dimana", "di mana", CAT_LABEL["A"]], hint_row()]
    assert p["ids"][1].startswith("hint:")
    assert p["groups"][0] == "Semua (2)"
    assert p["summary"] == fill(lang("eyd.panel.summary"), 1, lang("eyd.group.kataDepan") + " 1") + " " + \
        fill(lang("eyd.panel.hints"), 1)
    assert panel(word, "eydpanel:group=1")["rows"] == [["dimana", "di mana", CAT_LABEL["A"]]]   # all rows only
    b = panel(word, "eydpanel:row=1")
    assert b["buttons"]["btnData"] is True and not any(b["buttons"][n] for n in ROW_BUTTONS)
    sel = word.Selection
    assert sel.Text == SLANG                                         # the paragraph's text is selected
    assert panel(word, "eydpanel:row=0")["buttons"]["btnData"] is False
    p = panel(word, "eydpanel:row=1;btn=btnData")
    assert data_kinds(d) == ["data"]
    assert d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.End - 1).NoProofing == -1
    assert d.Paragraphs(2).Range.Text.rstrip("\r") == SLANG                # ticks off: the text is unchanged
    assert p["rows"] == [["dimana", "di mana", CAT_LABEL["A"]]] and word.Run("SK_EYD_EntryZone", 2) == "skip|data"


def test_data_hint_not_for_normal_paragraph(eyd, word, new_doc):
    """Short sentences with one or two findings (33 % of 3 words) and long ones are no data quotes; their
    findings stay single rows and stay in "Terapkan semua yang aman". RW1-1: a short sentence whose three
    findings cover 3 of its 8 words is no data quote either (below dataHintMinWords)."""
    run(word, "settings.langId")
    texts = ["Data dimana diolah.", "Data dimana diolah dan dimana disimpan.",
             "Penelitian ini memakai analisa data dan resiko yang dihitung dengan cermat sekali.", "Ada tapi lain.",
             SHORT_DENSE]
    new_doc(texts)
    found = eyd.doc_check()["findings"]
    assert all(word.Run("SK_EYD_EntryHint", i) is False for i in range(1, len(texts) + 1))
    p = panel(word)
    assert p["ids"] == [f["id"] for f in found]
    assert lang("eyd.hint.title") not in [r[0] for r in p["rows"]]
    assert [s["teks"] for s in json.loads(word.Run("SK_EYD_SafeList"))].count("dimana") == 3


def test_data_hint_by_share_of_words(eyd, word, new_doc):
    """dataHintRatio: in a paragraph of at least dataHintMinWords (15) words, findings on 8 of 16 words make a
    hint without any ragam word; its A findings leave "Terapkan semua yang aman" (a likely data quote is never
    changed in bulk). RW1-1: the same share in a short paragraph (4 of 4 words) makes no hint."""
    run(word, "settings.langId")
    d = new_doc(["Data dimana diolah.", LONG_DENSE, "analisa resiko dimana kedepan", SHORT_DENSE])
    found = eyd.doc_check()["findings"]
    p2, p3 = d.Paragraphs(2).Range.Start, d.Paragraphs(3).Range.Start
    assert len([f for f in found if p2 <= f["paraStart"] < p3]) >= 8
    assert word.Run("SK_EYD_EntryHint", 2) is True
    assert word.Run("SK_EYD_EntryHint", 3) is False and word.Run("SK_EYD_EntryHint", 4) is False
    rows = [r[0] for r in panel(word)["rows"]]
    assert rows[:2] == ["dimana", lang("eyd.hint.title")] and rows.count(lang("eyd.hint.title")) == 1
    assert "kedepan" in rows and "resiko" in rows                 # the short paragraphs keep their single rows
    safe = json.loads(word.Run("SK_EYD_SafeList"))
    assert [x["teks"] for x in safe if x["mulai"] < p2] == ["dimana"]   # (the list runs from the end)
    assert not [x for x in safe if p2 <= x["mulai"] < p3]         # none from the hinted paragraph
    assert "dimana" in [x["teks"] for x in safe if x["mulai"] >= p3]   # the short dense one stays in bulk


# Review M2: 5 finding words (analisa, resiko, dimana, kedepan, analisa) and no ragam word, padded to 14 / 15
FIVE = "analisa resiko dimana kedepan analisa"
PAD14 = FIVE + " data hasil uji ini dan itu juga ada pula"            # 14 words: 5 >= 0.3 * 14
PAD15 = PAD14 + " sekali"                                            # 15 words: 5 >= 0.3 * 15


def test_data_hint_min_words_boundary(eyd, word, new_doc):
    """RW1-1 boundary: the same five findings make a hint by share in a 15-word paragraph and none in a 14-word
    one (dataHintMinWords 15 is "at least"); the 15-word one has no ragam word, so the share made it."""
    run(word, "settings.langId")
    for text, n in ((PAD14, 14), (PAD15, 15)):
        assert json.loads(word.Run("SK_EYD_LxCounts", text)) == {"words": n, "ragam": 0}, text
    assert json.loads(word.Run("SK_EYD_LxCounts", LONG_DENSE))["ragam"] < 3      # LONG_DENSE: share, not ragam
    d = new_doc([PAD14, PAD15])
    found = eyd.doc_check()["findings"]
    p2 = d.Paragraphs(2).Range.Start
    assert len([f for f in found if f["paraStart"] < p2]) >= 5 and len([f for f in found if f["paraStart"] >= p2]) >= 5
    assert word.Run("SK_EYD_EntryHint", 1) is False
    assert word.Run("SK_EYD_EntryHint", 2) is True


def test_data_hint_min_words_from_rules_json(eyd, word, new_doc):
    """RW1-1: rules.json settings.dataHintMinWords overrides the default 15: with 4, the 4-word paragraph of
    four findings is hinted again."""
    run(word, "settings.langId")
    doc = json.loads((eyd.dir / "rules.json").read_text(encoding="utf-8"))
    assert doc["settings"]["dataHintMinWords"] == 15
    doc["settings"]["dataHintMinWords"] = 4
    (eyd.dir / "rules.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    eyd.reload()
    new_doc(["Data dimana diolah.", "analisa resiko dimana kedepan"])
    eyd.doc_check()
    assert word.Run("SK_EYD_EntryHint", 1) is False                   # 1 of 3 words: below dataHintCount
    assert word.Run("SK_EYD_EntryHint", 2) is True


def test_data_hint_counts_ragam_when_lxr_off(eyd, word, new_doc):
    """P7: with defaultOff on LX-R the comment shows no LX-R finding, and still the one hint row."""
    run(word, "settings.langId")
    doc = json.loads((eyd.dir / "rules.json").read_text(encoding="utf-8"))
    for r in doc["rules"]:
        if r["id"] == "LX-R":
            r["defaultOff"] = True
    (eyd.dir / "rules.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    eyd.reload()
    new_doc([SLANG])
    found = eyd.doc_check()["findings"]
    assert not [f for f in found if f["aturan"] == "LX-R"]
    assert panel(word)["rows"] == [hint_row()]
    assert panel(word)["summary"] == fill(lang("eyd.panel.hints"), 1)


def test_data_hint_in_bubble(eyd, word, new_doc):
    """P7: the bubble on any finding of that paragraph shows the hint and its button; the button marks the
    paragraph. A finding elsewhere keeps the usual bubble."""
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi.", SLANG])
    found = eyd.doc_check()["findings"]
    mine = [f for f in found if f["paraStart"] == d.Paragraphs(2).Range.Start]
    assert len(mine) >= 3
    for f in mine:
        assert probe(word, f["id"]) == [lang("eyd.hint.title"), DATA_LABEL, lang("eyd.hint.msg")], f["teks"]
    other = finding(eyd, "resiko", found=found)
    assert probe(word, other["id"])[0] == f"resiko {ARROW} risiko"
    assert lang("ribbon.bEydData.label") == DATA_LABEL
    d.Range(0, 0).Select()
    word.Run("EydBubbleAction", "data", mine[0]["id"], 0)                    # the hint's button
    assert data_kinds(d) == ["data"]
    assert d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.End - 1).NoProofing == -1
    assert d.Paragraphs(1).Range.NoProofing == 0
    assert word.Run("SK_EYD_FindingJson", mine[0]["id"]) == "null"


def test_no_lxr_inside_balanced_quote(eyd, word, new_doc):
    """P7, P8: ragam words inside balanced quotes are never reported; outside them LX-R reports them."""
    new_doc(['ia menulis "gak tau sih" lalu pergi'])
    assert not [f for f in eyd.doc_check()["findings"] if f["aturan"] == "LX-R"]
    new_doc(["ia menulis gak tau"])
    assert [f["teks"] for f in eyd.doc_check()["findings"] if f["aturan"] == "LX-R"] == ["gak"]


def test_ctx_data_item_marks_paragraph(eyd, word, new_doc):
    """Task 30 carry: ctxEydData shows on a finding with the ribbon's label and runs eyd.markData on the
    paragraph at the click."""
    run(word, "settings.langId")
    d = new_doc(["Hasil resiko tinggi.", "Kalimat lain yang biasa."])
    finding(eyd, "resiko")
    right_click(word, d, 8)
    assert ctx_items(word)["data"] == (True, DATA_LABEL)
    text = d.Content.Text
    word.Run("SK_EYD_CtxClick", "data")
    assert d.Content.Text == text and data_kinds(d) == ["data"]
    assert d.Range(0, d.Paragraphs(1).Range.End - 1).NoProofing == -1
    assert d.Paragraphs(2).Range.NoProofing == 0
    assert word.Run("SK_EYD_CtxProbe") == ""                                 # the finding left the model


def test_no_temp_stub_remains():
    """F22, the final check of the UI tasks: no line of the VBA sources (comments included) holds a TEMP stub."""
    files = sorted(VBA.glob("*.bas")) + sorted(VBA.glob("*.cls")) + sorted((ROOT / "src" / "forms").glob("*.vba"))
    assert files
    hits = [f"{p.name}:{i}" for p in files
            for i, line in enumerate(p.read_text(encoding="ascii").splitlines(), 1) if "TEMP stub" in line]
    assert hits == []


# ---------- Task 32 review, fix round 1 ----------

def test_data_hint_stale_paragraph_is_never_selected_or_marked(eyd, word, new_doc):
    """Review I1: text typed above a hinted paragraph after the check (no re-check) makes the hint stale; its
    row click and its Tandai (panel and bubble) select nothing, mark nothing and quote nothing."""
    run(word, "settings.langId")
    d = new_doc(["Kalimat pembuka.", SLANG])
    found = eyd.doc_check()["findings"]
    mine = [f for f in found if f["paraStart"] == d.Paragraphs(2).Range.Start]
    hid = panel(word)["ids"][0]
    assert hid.startswith("hint:")
    d.Paragraphs(1).Range.InsertBefore("Tambahan teks di atas. ")    # no re-check
    text = d.Content.Text
    d.Range(0, 0).Select()
    p = panel(word, "eydpanel:row=0;btn=btnData")
    assert (word.Selection.Start, word.Selection.End) == (0, 0)
    assert p["summary"].startswith(lang("msg.eyd.hintStale"))
    assert word.Run("EydPanelHintMark", hid) is False                 # the row button on its own
    word.Run("SK_ClearLastMessage")
    word.Run("EydBubbleAction", "data", mine[0]["id"], 0)             # the bubble's button
    assert word.Run("SK_LastMessage") == lang("msg.eyd.hintStale")
    assert d.Content.Text == text and d.Content.NoProofing == 0 and data_kinds(d) == []
    assert d.Revisions.Count == 0
    eyd.doc_check()                                                    # checked again: the hint works
    hid = panel(word)["ids"][0]
    assert word.Run("EydPanelHintMark", hid) is True and data_kinds(d) == ["data"]


def test_ribbon_count_skips_hinted_paragraphs(eyd, word, new_doc):
    """Review minor 11: "Periksa EYD (n)" counts what the panel lists as findings, not the hidden ones."""
    run(word, "settings.langId")
    new_doc(["Data dimana diolah.", SLANG])
    found = eyd.doc_check()["findings"]
    assert len(found) >= 4
    base = lang("ribbon.bEyd.label")
    assert word.Run("SK_RibbonLabel", "bEyd") == f"{base} (1)"


def test_hint_message_names_the_ticks():
    """Review minor 12: the hint does not promise an unchanged text; the form's ticks may change it."""
    for ui in ("id", "en"):
        msg = lang("eyd.hint.msg", ui)
        assert lang("form.frmEydQuote.chkItalic", ui) in msg and lang("form.frmEydQuote.chkQuotes", ui) in msg
