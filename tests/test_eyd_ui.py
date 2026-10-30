"""Task 28: the EYD bubble (frmEydBubble, modEydUI).

The tests run in the hidden test Word, where SkripsiKit is quiet: EydShowBubble does all its bookkeeping
(the shown finding, bubbleShows / bubbleMoves, the keyboard hook) but never shows the form. What the form
would show comes from SK_FormProbe "eydbubble:<id>" (the form loaded, filled with the finding and unloaded).
The positioning, the caption strip and the focus return are Win32 mechanics measured in Spike 1; their
real-Word check is Task 39.
"""
import json
import re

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
