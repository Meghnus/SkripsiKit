"""Task 27: the live check (idle OnTime tick, clsEydEvents, startup / shutdown wiring).

The tick is driven synchronously: SK_EYD_Tick runs the same body as the OnTime target SK_EYD_LiveTick and
returns {ran, skippedTyping, scanned, ms}. In test mode the add-in never calls Application.OnTime itself
(SK_EYD_SetRealTimer True switches it on for one test), so no background tick runs in the hidden Word;
SK_EYD_Counters shows pending (0/1), events and armCalls either way. The tick clock (GetTickCount) and the
idle time (GetLastInputInfo) are faked: the owner may be typing on this PC while the tests run.
"""
import json
import re
import time

import pytest

from conftest import ROOT, run
from eyd_util import H1, NONBAB, DocBuilder, code_lines, eyd_setting

BASE = 1_000_000                       # fake GetTickCount at the start of every test (raw signed Long)
PROFILE = '{"base":"umum"}'
VBA = ROOT / "src" / "vba"


def lang(key, ui="id"):
    return json.loads((ROOT / "profiles" / "lang" / f"{ui}.json").read_text(encoding="utf-8"))[key]


def counters(w):
    return json.loads(w.Run("SK_EYD_Counters"))


def tick(w):
    return json.loads(w.Run("SK_EYD_Tick"))


class Clock:
    """The fake tick clock; every advance() also passes the 1.5 s scan gap unless told otherwise."""

    def __init__(self, w):
        self.w = w
        self.ms = BASE
        w.Run("SK_EYD_SetFakeTick", self.ms)

    def advance(self, ms=2000):
        self.ms += ms
        self.w.Run("SK_EYD_SetFakeTick", self.ms)


@pytest.fixture
def live(eyd):
    w = eyd.word
    settings = eyd.dir.parent / "settings.json"                   # restored byte for byte afterwards
    old = settings.read_bytes() if settings.exists() else None
    w.Run("SK_EYD_LiveReset")
    w.Run("SK_EYD_SetFakeDeferredPending", False)
    w.Run("SK_EYD_SetFakeIdleMs", 60000)
    w.Run("EydInit")                                  # events on, not stopped (the session started it)
    w.Run("SK_EYD_LiveReset")                         # nothing pending, whatever EydInit armed
    w.Run("SK_EYD_SetFakeIdleMs", 60000)
    w.Run("SK_EYD_ResetCounters")
    yield w
    w.Run("SK_EYD_SetBusy", False)
    w.Run("SK_EYD_SetFakeDeferredPending", False)
    w.Run("SK_EYD_LiveReset")
    if old is None:
        settings.unlink(missing_ok=True)
    else:
        settings.write_bytes(old)
    w.Run("SK_ReloadSettings")
    w.Run("EydInit")


def live_doc(new_doc, texts, profile=True):
    d = new_doc()
    b = DocBuilder(d)
    for t in texts:
        b.para(t)
    if profile:
        d.Variables.Add("SkripsiKit.Profile", PROFILE)
    return d


def cursor(doc, i, at_end=False):
    r = doc.Paragraphs(i).Range
    r.Collapse(0 if at_end else 1)
    if at_end:
        r.Move(1, -1)                                 # before the paragraph mark
    r.Select()


def entry(w, i):
    return json.loads(w.Run("SK_EYD_EntryFindings", i))


def warm(w):
    assert w.Run("SK_EYD_LiveWarm") is True


# ---------- P1: which documents are live ----------

def test_live_only_with_profile_docvar(live, eyd, new_doc):
    d = live_doc(new_doc, ["Data dimana diolah."], profile=False)
    assert live.Run("SK_EYD_LiveFor") is False
    d.Variables.Add("SkripsiKit.Profile", PROFILE)
    assert live.Run("SK_EYD_LiveFor") is True
    d.Variables.Add("SkripsiKit.EYD.Live", "mati")
    assert live.Run("SK_EYD_LiveFor") is False
    d.Variables("SkripsiKit.Profile").Delete()
    d.Variables("SkripsiKit.EYD.Live").Value = "aktif"
    assert live.Run("SK_EYD_LiveFor") is True
    with eyd_setting(eyd, "live", "false"):
        assert live.Run("SK_EYD_LiveFor") is False


def test_live_doc_toggle(live, eyd, new_doc):
    """P1: no profile -> no live check; eyd.toggleLiveDoc writes aktif and the tick checks it; a profile
    document with Live = mati is not checked; with eyd.live off neither is."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah."], profile=False)
    cursor(d, 1)
    assert tick(live)["scanned"] == 0
    assert counters(live)["pending"] == 0                         # not live: the chain stops
    run(live, "eyd.toggleLiveDoc")
    assert d.Variables("SkripsiKit.EYD.Live").Value == "aktif"
    assert live.Run("SK_EYD_LiveFor") is True
    assert counters(live)["pending"] == 1                         # the click starts the chain
    clock.advance()
    assert tick(live)["scanned"] == 1
    assert [f["aturan"] for f in entry(live, 1)] == ["KD-01"]
    run(live, "eyd.toggleLiveDoc")                                # and off again
    assert d.Variables("SkripsiKit.EYD.Live").Value == "mati"
    assert counters(live)["pending"] == 0
    e = live_doc(new_doc, ["Rencana kedepan disusun."])
    e.Variables.Add("SkripsiKit.EYD.Live", "mati")
    cursor(e, 1)
    clock.advance()
    assert tick(live)["scanned"] == 0 and entry(live, 1) is None
    e.Variables("SkripsiKit.EYD.Live").Value = "aktif"
    with eyd_setting(eyd, "live", "false"):
        assert live.Run("SK_EYD_LiveFor") is False
        d.Activate()
        assert live.Run("SK_EYD_LiveFor") is False
        clock.advance()
        assert tick(live)["scanned"] == 0


# ---------- the OnTime coexistence rule (Spike 1) ----------

def test_ontime_armed_only_by_eydarmtick():
    """Spike 1 coexistence rule, static: in the EYD modules and clsEydEvents exactly one code line calls
    Application.OnTime: inside EydArmTick, for SK_EYD_LiveTick. Word's OnTime has no Schedule argument (a
    "Schedule:=False" cancel does not compile in Word), so a cancel is logical: the dropped tick returns at
    once when it fires. EydArmTick is called only from the sanctioned places."""
    files = sorted(VBA.glob("modEyd*.bas")) + [VBA / "clsEydEvents.cls"]
    calls, other, callers = [], [], set()
    proc_re = re.compile(r"\s*(?:Public |Private )?(?:Sub|Function) (\w+)")
    for f in files:
        proc = None
        for line in code_lines(f.read_text(encoding="ascii")):
            m = proc_re.match(line)
            if m:
                proc = m.group(1)
            if "ontime" in line.lower():
                (calls if "Application.OnTime" in line else other).append((f.name, proc, line.strip()))
            assert "Schedule:=" not in line, (f.name, line)
            if re.search(r"(?<![\w.])EydArmTick\b", line) and not re.search(r"\bSub EydArmTick\(", line):
                callers.add(proc)
    assert len(calls) == 1, calls
    assert calls[0][:2] == ("modEydLive.bas", "EydArmTick"), calls
    assert 'Name:="SK_EYD_LiveTick"' in calls[0][2], calls
    assert other == [], other
    # the sanctioned arm sites: next tick, chain starts, lost tick, and (Task 28) the bubble's keyboard hook
    # (HookKey: Esc or a typed key while the bubble shows; the tick hides it)
    # and (final review I2) EydArmRefresh: a click wrote the .lex or asked for the underline refresh
    assert callers <= {"RunTick", "EydInit", "EydScheduleTick", "EydToggleLiveDoc", "EydOnSelection",
                       "EydOnDocumentChange", "HookKey", "EydArmRefresh"}, callers
    assert "EydForgetTick" in (VBA / "modMain.bas").read_text(encoding="ascii")   # ScheduleStartup takes the slot


def test_selection_change_does_not_arm_while_tick_pending(live, new_doc):
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    Clock(live)
    live.Run("EydArmTick", 1)
    c = counters(live)
    assert (c["pending"], c["armCalls"]) == (1, 1)
    for _ in range(10):
        live.Run("SK_EYD_FireSelection")
    c = counters(live)
    assert (c["pending"], c["armCalls"]) == (1, 1)


def test_selection_change_rearms_a_lost_tick(live, new_doc):
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    clock = Clock(live)
    live.Run("EydArmTick", 1)                                     # due at BASE + 1000
    clock.advance(1000 + 3500)
    assert live.Run("SK_EYD_TickLost") is True
    live.Run("SK_EYD_FireSelection")
    c = counters(live)
    assert (c["pending"], c["armCalls"]) == (1, 2)
    live.Run("SK_EYD_FireSelection")
    assert counters(live)["armCalls"] == 2


def test_no_arm_while_deferred_startup_pending(live, eyd, new_doc):
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("SK_EYD_SetFakeDeferredPending", True)
    live.Run("EydInit")
    with eyd_setting(eyd, "live", "false"):
        run(live, "eyd.toggleLive")
        assert json.loads(live.Run("SK_EYD_Setting", "live")) is True
        c = counters(live)
        assert (c["armCalls"], c["pending"]) == (0, 0)
        live.Run("SK_DeferredStartup")                            # its last line arms the first tick
        c = counters(live)
        assert (c["armCalls"], c["pending"]) == (1, 1)
        assert live.Run("SK_DeferredPending") is False


def test_chain_follows_the_active_live_document(live, new_doc):
    warm(live)
    Clock(live)
    a = live_doc(new_doc, ["Data dimana diolah."], profile=False)
    b = live_doc(new_doc, ["Rencana kedepan disusun."])
    a.Activate()
    live.Run("SK_EYD_LiveReset")
    live.Run("SK_EYD_SetFakeIdleMs", 60000)
    live.Run("SK_EYD_ResetCounters")
    assert tick(live)["ran"] is True
    c = counters(live)
    assert (c["pending"], c["armCalls"]) == (0, 0)                # not live: no re-arm
    b.Activate()
    live.Run("SK_EYD_FireDocumentChange")                         # (Word fired it too; same result)
    c = counters(live)
    assert (c["pending"], c["armCalls"]) == (1, 1)                # a live document starts the chain
    a.Activate()
    live.Run("SK_EYD_FireDocumentChange")
    assert counters(live)["armCalls"] == 1                        # a tick is pending: nothing armed
    tick(live)
    c = counters(live)
    assert (c["pending"], c["armCalls"]) == (0, 1)                # and the tick on a not-live document stops


def test_close_last_document_stops_tick(live, new_doc):
    """Fix round 1 (I2): closing the last document drops nothing in BeforeClose (the user may still cancel);
    the pending tick then finds no document and arms no next one."""
    d = live_doc(new_doc, ["Data dimana diolah."])
    live.Run("EydArmTick", 1)
    assert counters(live)["pending"] == 1
    d.Close(0)                                                    # App_DocumentBeforeClose, the last document
    assert live.Documents.Count == 0
    live.Run("SK_EYD_LiveTick")                                   # the pending tick fires
    c = counters(live)
    assert (c["ticksRun"], c["pending"], c["armCalls"]) == (1, 0, 1)


def test_cancelled_close_keeps_findings_and_chain(live, eyd, new_doc):
    """Fix round 1 (I2): BeforeClose comes before "save changes?"; after a cancel the document stays open
    with its findings and the chain goes on."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah.", "Rencana kedepan disusun."])
    eyd.doc_check()
    cursor(d, 2)
    live.Run("EydArmTick", 1)
    live.Run("SK_EYD_FireBeforeClose")                            # the close is then cancelled
    assert counters(live)["pending"] == 1
    assert [f["aturan"] for f in entry(live, 1)] == ["KD-01"]
    d.Paragraphs(2).Range.InsertBefore("Lalu ")
    cursor(d, 2)
    clock.advance()
    live.Run("SK_EYD_LiveTick")
    c = counters(live)
    assert c["pending"] == 1 and c["ticksRun"] == 1
    assert [f["aturan"] for f in entry(live, 2)] == ["KD-01"] and entry(live, 1)


def test_schedule_tick_only_for_live_document(live, eyd, new_doc):
    """Fix round 1 (M1): an Apply on a document that is not live arms no tick (Word's one OnTime slot)."""
    warm(live)
    live_doc(new_doc, ["Data dimana diolah."], profile=False)
    f = [g for g in eyd.doc_check()["findings"] if g["teks"] == "dimana"][0]
    live.Run("SK_EYD_ResetCounters")
    assert live.Run("SK_EYD_Apply", f["id"], 0) is True
    c = counters(live)
    assert (c["ticksScheduled"], c["armCalls"], c["pending"]) == (0, 0, 0)


# ---------- clocks ----------

def test_tickcount_converted_to_unsigned(live):
    assert live.Run("SK_EYD_TickUnsigned", -1000) == 4294966296
    assert live.Run("SK_EYD_TickUnsigned", 5) == 5
    assert live.Run("SK_EYD_IdleSpan", -100, 50) == 150
    assert live.Run("SK_EYD_IdleSpan", 50, 1050) == 1000
    # the lost-tick test across the wrap: armed just before it, 4 s later the count has wrapped
    live.Run("SK_EYD_SetFakeTick", -1500)                         # 4294965796 unsigned
    live.Run("EydArmTick", 1)
    live.Run("SK_EYD_SetFakeTick", 2600)                          # 4 s later, after the wrap
    assert live.Run("SK_EYD_TickLost") is True
    live.Run("SK_EYD_SetFakeTick", -400)                          # 1.1 s later: due, not lost
    assert live.Run("SK_EYD_TickLost") is False


def test_tick_ms_has_decimal(live, new_doc):
    """F35: ms comes from QueryPerformanceCounter with one decimal (Timer cannot show a 5 ms budget)."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Hasil penelitian ini baik."])
    cursor(d, 1)
    tick(live)
    clock.advance()
    raw = live.Run("SK_EYD_Tick")                                 # unchanged paragraph
    assert json.loads(raw)["scanned"] == 0
    assert re.search(r'"ms":\d+\.\d}', raw), raw


# ---------- the tick algorithm ----------

def test_scan_gap_1500ms(live, new_doc):
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    assert tick(live)["scanned"] == 1
    d.Paragraphs(1).Range.InsertBefore("Sungguh ")
    clock.advance(1000)
    assert tick(live)["scanned"] == 0                             # 1000 ms after the scan
    clock.advance(600)
    assert tick(live)["scanned"] == 1                             # 1600 ms after it


def test_tick_rechecks_changed_paragraph(live, new_doc):
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Hasil penelitian baik.", "Data ini diolah dengan cermat."])
    cursor(d, 2)
    assert tick(live)["scanned"] == 2                             # the paragraph and the one before it
    assert entry(live, 1) == [] and entry(live, 2) == []
    clock.advance()
    assert tick(live)["scanned"] == 0                             # nothing changed
    r = d.Paragraphs(2).Range
    r.SetRange(r.Start + len("Data ini"), r.Start + len("Data ini"))
    r.InsertAfter(" dimana")
    clock.advance()
    assert tick(live)["scanned"] == 1                             # only the changed one
    assert [f["aturan"] for f in entry(live, 2)] == ["KD-01"]
    # typing moved the paragraph after it: the model entries follow (Apply needs them in place)
    d.Paragraphs(1).Range.InsertBefore("Sangat ")
    cursor(d, 1)
    clock.advance()
    assert tick(live)["scanned"] == 1
    fid = entry(live, 2)[0]["id"]
    assert json.loads(live.Run("SK_EYD_ResolveJson", fid))["text"] == "dimana"


def test_tick_skipped_while_typing(live, new_doc):
    warm(live)
    Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("SK_EYD_SetFakeIdleMs", 100)
    t = tick(live)
    assert t["ran"] is True and t["skippedTyping"] is True and t["scanned"] == 0
    assert counters(live)["pending"] == 1                         # ticks go on while typing


def test_status_text(live, new_doc):
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah dan rencana kedepan disusun."])
    cursor(d, 1)
    tick(live)
    assert live.Run("SK_EYD_StatusText") == lang("msg.eyd.statusPara").replace("{0}", "2")
    d.Paragraphs(1).Range.Text = "Data diolah dengan cermat."
    cursor(d, 1)
    clock.advance()
    assert tick(live)["scanned"] == 1
    assert live.Run("SK_EYD_StatusText") == ""


def test_tick_never_changes_document(live, new_doc, tmp_path):
    """Review Focus 4: after a save and UndoClear, a tick leaves Saved True and nothing to undo."""
    warm(live)
    Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah.", "Rencana kedepan disusun."])
    cursor(d, 2)
    d.SaveAs2(str(tmp_path / "live.docx"), 16)
    d.UndoClear()
    assert d.Saved is True
    assert tick(live)["scanned"] == 2
    assert d.Saved is True
    assert d.Undo() is False


def test_tick_never_asks_consent(live, eyd, new_doc):
    """F10: the tick checks with lexConsent "" and the lexicon available, but never asks; F57: it writes no
    kandidat.tsv, also for a word an LX-K finding would list."""
    warm(live)
    Clock(live)
    live.Run("SK_EYD_SetLexConsent", "")
    live.Run("SK_EYD_SetFakeLexAvailable", True)
    d = live_doc(new_doc, ["Data dimana diolah dengan kata qwertyzz yang aneh."])
    cursor(d, 1)
    assert tick(live)["scanned"] == 1
    assert entry(live, 1)
    assert live.Run("SK_LastAsk") == ""
    assert json.loads(live.Run("SK_EYD_Setting", "lexConsent")) == ""
    assert not (eyd.dir / "kandidat.tsv").exists()


def test_tick_skips_bibliography_paragraph(live, new_doc):
    """F12: with no full check, an entry of DAFTAR PUSTAKA (Normal style, no SK Daftar Pustaka) gets no
    finding from the tick; the same word after LAMPIRAN gets KD-01."""
    warm(live)
    clock = Clock(live)
    d = new_doc()
    b = DocBuilder(d)
    b.para("DAFTAR PUSTAKA", H1)
    b.para("Ali, A. (2020). Analisa data dimana. Jakarta: Ilmu.")
    b.para("Budi, B. (2019). Kajian teori dimana. Bandung: Pustaka.")
    b.para("LAMPIRAN", NONBAB)
    b.para("Lampiran ini memuat data dimana diolah.")
    d.Variables.Add("SkripsiKit.Profile", PROFILE)
    live.Run("SK_EYD_SetWalkTimeCap", False)                      # the paragraph cap only: no flake under load
    try:
        cursor(d, 3)
        t = tick(live)
        assert t["ran"] is True and t["scanned"] == 0                 # read, but nothing for the engine
        assert entry(live, 3) == [] and entry(live, 2) == []
        assert live.Run("SK_EYD_EntryZone", 3) == "skip|pustaka"
        assert live.Run("SK_EYD_EntryZone", 2) == "skip|pustaka"
        cursor(d, 5)
        clock.advance()
        assert tick(live)["scanned"] >= 1
        assert [f["aturan"] for f in entry(live, 5)] == ["KD-01"]
    finally:
        live.Run("SK_EYD_SetWalkTimeCap", True)


def test_tick_skips_unknown_zone(live, new_doc):
    """F12: past the walk cap the zone is unknown (skip / peta): no engine run, no finding. (A paragraph
    whose neighbour already knows the zone reuses it, fix round 1; here neither the cursor paragraph nor
    the one before it can reach the top within the test cap of 1 paragraph.)"""
    warm(live)
    Clock(live)
    d = live_doc(new_doc, ["Pertama ditulis.", "Kedua ditulis.", "Ketiga ditulis.", "Data dimana diolah."])
    live.Run("SK_EYD_SetWalkCap", 1)
    try:
        cursor(d, 4)
        assert tick(live)["scanned"] == 0
        assert entry(live, 4) == []
        assert live.Run("SK_EYD_EntryZone", 4) == "skip|peta"
        assert live.Run("SK_EYD_EntryZone", 3) == "skip|peta"
    finally:
        live.Run("SK_EYD_SetWalkCap", 0)


def test_live_td03_follows_legend_block(live, eyd, new_doc):
    """Task 13 hand-off: the tick walks back to the previous heading and feeds the TD-03 state, so a legend
    line inside a Keterangan block gets no TD-03, as in the full check."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Keterangan:", "X1 : motivasi belajar", "Hasil uji : signifikan"])
    cursor(d, 3)
    tick(live)
    assert entry(live, 3) == []
    full = [f for f in eyd.doc_check()["findings"] if f["aturan"] == "TD-03"]
    assert full == []
    e = live_doc(new_doc, ["Paragraf pembuka.", "Hasil uji : signifikan"])
    cursor(e, 2)
    clock.advance()
    tick(live)
    assert [f["aturan"] for f in entry(live, 2)] == ["TD-03"]


# ---------- R3, F56, F10, Task 26 ----------

def test_ticks_return_while_busy(live, new_doc):
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("SK_EYD_SetBusy", True)
    try:
        t = tick(live)
        assert t["ran"] is False and t["scanned"] == 0
        c = counters(live)
        assert (c["pending"], c["armCalls"], c["ticksRun"]) == (0, 0, 0)
    finally:
        live.Run("SK_EYD_SetBusy", False)


def test_no_reschedule_when_live_off(live, eyd, new_doc):
    """F56: with eyd.live off a tick does not re-arm (no idle OnTime loop); eyd.toggleLive on arms one, off
    drops it."""
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("EydArmTick", 1)
    with eyd_setting(eyd, "live", "false"):
        live.Run("SK_EYD_LiveTick")                               # the pending tick fires with live off
        c = counters(live)
        assert (c["ticksRun"], c["pending"]) == (1, 0)
        run(live, "eyd.toggleLive")
        assert counters(live)["pending"] == 1
        run(live, "eyd.toggleLive")
        assert counters(live)["pending"] == 0
        live.Run("SK_EYD_LiveTick")                               # the dropped tick fires: nothing happens
        c = counters(live)
        assert (c["ticksRun"], c["pending"]) == (1, 0)


def test_apply_does_not_trigger_tick(live, eyd, new_doc):
    """R3 (moved from Task 24): the Apply re-checked the paragraph itself; the ticks after it scan nothing."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah dan rencana kedepan disusun."])
    f = [g for g in eyd.doc_check()["findings"] if g["teks"] == "dimana"][0]
    cursor(d, 1)
    live.Run("SK_EYD_ResetCounters")
    assert live.Run("SK_EYD_Apply", f["id"], 0) is True
    assert counters(live)["ticksScheduled"] == 1
    assert counters(live)["pending"] == 1
    clock.advance()
    assert tick(live)["scanned"] == 0
    clock.advance()
    assert tick(live)["scanned"] == 0


def test_no_tick_loop_after_apply(live, eyd, new_doc):
    """R3: after one Apply, 5 ticks keep one pending OnTime at most and leave the paragraph's findings
    (and their ids) as the Apply left them."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah dan rencana kedepan disusun."])
    f = [g for g in eyd.doc_check()["findings"] if g["teks"] == "dimana"][0]
    cursor(d, 1)
    live.Run("SK_EYD_ResetCounters")
    assert live.Run("SK_EYD_Apply", f["id"], 0) is True
    seen = []
    for _ in range(5):
        clock.advance()
        tick(live)
        c = counters(live)
        assert c["pending"] <= 1 and c["ticksScheduled"] == 1
        seen.append(entry(live, 1))
    assert seen[0] == seen[4] and [g["teks"] for g in seen[0]] == ["kedepan"]


def test_tick_runs_due_lex_recheck(live, eyd, new_doc):
    """Task 26: a due underline refresh runs on a tick (through EydSpellOk) and keeps doc.Saved; with the
    guard saying no, the tick does nothing to the document."""
    warm(live)
    Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah."])
    d.Content.LanguageID = 1057
    cursor(d, 1)
    live.Run("SK_EYD_SetLexConsent", "ya")
    live.Run("SK_EYD_SetFakeProofing", True)
    assert live.Run("SK_EYD_LexSync") > 0                         # a write arms lexRecheckAt (5 s)
    assert json.loads(live.Run("SK_EYD_LexRecheckInfo"))["due"] is True
    d.SpellingChecked = True
    d.Saved = True
    tick(live)                                                    # not due yet on the real clock
    assert d.SpellingChecked is True
    assert json.loads(live.Run("SK_EYD_LexRecheckInfo"))["due"] is True
    live.Run("SK_EYD_ResetCounters")
    live.Run("SK_EYD_SetClockAhead", 10)
    tick(live)
    assert json.loads(live.Run("SK_EYD_LexRecheckInfo"))["due"] is False
    assert counters(live)["spellCalls"] >= 1
    assert d.SpellingChecked is False                             # Word re-checks the document
    assert d.Saved is True
    # the guard says no: the refresh is used up without a speller call
    live.Run("SK_EYD_SetClockAhead", 0)
    assert live.Run("SK_EYD_LexRemoveOwned") > 0                  # a write arms it again
    live.Run("SK_EYD_SetFakeProofing", False)
    d.SpellingChecked = True
    d.Saved = True
    live.Run("SK_EYD_ResetCounters")
    live.Run("SK_EYD_SetClockAhead", 10)
    tick(live)
    c = counters(live)
    assert c["spellCalls"] == 0 and c["spellBlocked"] >= 1
    assert d.SpellingChecked is True                              # the guard said no: untouched
    assert d.Saved is True


# ---------- P14: the cold load in slices ----------

def test_live_cold_load_is_chunked(live, new_doc):
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("SK_EYD_Unload")
    assert live.Run("SK_EYD_LiveReady") is False
    live.Run("SK_EYD_SetFakeIdleMs", 100)                         # typing: a loading tick waits the 1 s
    tick(live)
    assert counters(live)["armNow"] == 0
    live.Run("SK_EYD_SetFakeIdleMs", 60000)
    clock.advance()
    live.Run("SK_EYD_ResetCounters")
    slow, n, top = [], 0, 0.0
    while not live.Run("SK_EYD_LiveReady"):
        n += 1
        assert n < 3000, "the live load never finished"
        step = live.Run("SK_EYD_LoadDebug")
        t = tick(live)
        assert t["scanned"] == 0
        top = max(top, t["ms"])
        if t["ms"] > 50:                                          # (step state before, after, ms)
            slow.append((n, step, live.Run("SK_EYD_LoadDebug"), t["ms"]))
        clock.advance()
    print(f"live cold load: {n} ticks, slowest {top} ms")
    assert 5 < n <= 250, n                                        # several ticks, each a slice
    assert slow == [], slow
    c = counters(live)
    assert c["armNow"] == n, c                                    # idle: every loading tick re-armed at once
    t = tick(live)
    assert t["scanned"] == 1                                      # the first tick after the load checks
    assert [f["aturan"] for f in entry(live, 1)] == ["KD-01"]


def test_live_load_matches_one_go_load(live, eyd):
    """The sliced load builds the same data as the one-go loaders."""
    eyd.reload()
    live.Run("SK_EYD_DataInfo")                                   # loads rules, lists and the lexicon
    one_go = (live.Run("SK_EYD_DataInfo"), live.Run("SK_EYD_ListJson", "@td03Pembuka"),
              live.Run("SK_EYD_CheckText", "Data dimana diolah dan hasil resiko tinggi.", "isi"))
    eyd.reload()
    warm(live)
    sliced = (live.Run("SK_EYD_DataInfo"), live.Run("SK_EYD_ListJson", "@td03Pembuka"),
              live.Run("SK_EYD_CheckText", "Data dimana diolah dan hasil resiko tinggi.", "isi"))
    a, b = json.loads(one_go[0]), json.loads(sliced[0])
    a.pop("lexMs"), b.pop("lexMs")
    assert a == b
    assert one_go[1:] == sliced[1:]


# ---------- start and stop ----------

def test_tick_after_shutdown_exits_silently(live, new_doc):
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("EydArmTick", 1)
    text, saved = d.Content.Text, d.Saved
    live.Run("SK_EYD_ResetCounters")
    try:
        live.Run("EydShutdown")
        assert counters(live)["pending"] == 0
        live.Run("SK_EYD_LiveTick")
        c = counters(live)
        assert (c["ticksRun"], c["pending"], c["events"]) == (0, 0, False)
        assert d.Content.Text == text and d.Saved == saved
    finally:
        live.Run("EydInit")


def test_shutdown_cancels_ontime(live, new_doc):
    """With the real OnTime: a scheduled tick runs within ~2 s; after EydShutdown none runs."""
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("SK_EYD_SetRealTimer", True)
    try:
        live.Run("EydArmTick", 1)
        deadline = time.monotonic() + 8
        while counters(live)["ticksRun"] == 0 and time.monotonic() < deadline:
            time.sleep(0.25)
        assert counters(live)["ticksRun"] >= 1                    # the real OnTime fires in this Word
        assert counters(live)["pending"] == 1                     # and the tick armed the next one
        live.Run("EydShutdown")
        assert counters(live)["pending"] == 0
        live.Run("SK_EYD_ResetCounters")
        time.sleep(3.5)
        assert counters(live)["ticksRun"] == 0
    finally:
        live.Run("EydInit")
        live.Run("SK_EYD_LiveReset")                              # cancels what EydInit armed (real timer)


def test_startup_disabled_starts_no_tick(live, eyd, new_doc):
    """F20: enabled = false -> SK_Startup sets no event object and arms nothing; ToggleAddin on sets both,
    off clears both."""
    settings = eyd.dir.parent / "settings.json"
    old = settings.read_bytes() if settings.exists() else None
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    try:
        live.Run("EydShutdown")
        live.Run("SK_SetSetting", "enabled", False)
        live.Run("SK_ResetStartedFlag")
        live.Run("SK_Startup")
        c = counters(live)
        assert (c["pending"], c["events"]) == (0, False)
        run(live, "addin.toggle")
        assert live.Run("SK_GetSetting", "enabled") is True
        c = counters(live)
        assert (c["pending"], c["events"]) == (1, True)
        run(live, "addin.toggle")
        c = counters(live)
        assert (c["pending"], c["events"]) == (0, False)
    finally:
        if live.Run("SK_GetSetting", "enabled") is False:
            run(live, "addin.toggle")
        if old is None:
            settings.unlink(missing_ok=True)
        else:
            settings.write_bytes(old)
        live.Run("SK_ReloadSettings")
        run(live, "settings.keysCtrl")
        assert live.Run("SK_GetSetting", "enabled") is True


def test_eyd_init_runs_restore_without_enabled(live, eyd):
    """Task 24 carry: the user name restore runs at every startup, also with the add-in switched off."""
    src = (VBA / "modMain.bas").read_text(encoding="ascii")
    body = src[src.index("Public Sub SK_Startup"):]
    body = body[:body.index("End Sub")]
    assert body.index("EydRestoreUserName") < body.index('If CBool(SK_GetSetting("enabled"))')
    orig = live.UserName
    settings = eyd.dir.parent / "settings.json"
    old = settings.read_bytes() if settings.exists() else None
    try:
        live.Run("EydShutdown")
        live.Run("SK_EYD_SetSetting", "pendingUserName", json.dumps(orig))
        live.Run("SK_SetSetting", "enabled", False)
        live.UserName = "Pengguna Sementara"
        live.Run("SK_ResetStartedFlag")
        live.Run("SK_Startup")
        assert live.UserName == orig
        assert counters(live)["events"] is False                  # EydInit did not run
    finally:
        if live.UserName != orig:
            live.UserName = orig
        live.Run("SK_SetSetting", "enabled", True)
        if old is None:
            settings.unlink(missing_ok=True)
        else:
            settings.write_bytes(old)
        live.Run("SK_ReloadSettings")
        live.Run("SK_ResetStartedFlag")
        live.Run("SK_Startup")


# ---------- fix round 1 ----------

def _long_chapter(new_doc, heading, n, last):
    """heading (Heading 1) then n body paragraphs; the last one holds `last`."""
    d = new_doc()
    body = [f"Paragraf isi nomor {i} menjelaskan hasil penelitian." for i in range(1, n)] + [last]
    d.Content.Text = "\r".join([heading] + body)
    d.Paragraphs(1).Style = d.Styles(H1)
    d.Variables.Add("SkripsiKit.Profile", PROFILE)
    return d


@pytest.mark.parametrize("n", [150, 250])
def test_live_reach_deep_in_chapter(live, new_doc, n):
    """Task 22 N2 carry, real walk caps (200 paragraphs, 20 ms): a paragraph n below its heading is checked
    live, and one n entries deep in DAFTAR PUSTAKA stays in the bibliography zone (no finding)."""
    warm(live)
    clock = Clock(live)
    d = _long_chapter(new_doc, "BAB II KAJIAN PUSTAKA", n, "Data dimana diolah oleh peneliti.")
    cursor(d, n + 1)
    t = tick(live)
    assert [f["aturan"] for f in entry(live, n + 1)] == ["KD-01"]
    d.Paragraphs(n + 1).Range.InsertBefore("Lalu ")                  # typing on: the zone is reused
    cursor(d, n + 1)
    clock.advance()
    t2 = tick(live)
    print(f"reach {n}: first tick {t['ms']} ms, next {t2['ms']} ms")
    assert t2["scanned"] == 1 and [f["aturan"] for f in entry(live, n + 1)] == ["KD-01"]
    b = _long_chapter(new_doc, "DAFTAR PUSTAKA", n, "Ali, A. (2020). Analisa data dimana. Jakarta: Ilmu.")
    cursor(b, n + 1)
    clock.advance()
    tick(live)
    assert entry(live, n + 1) == []
    assert live.Run("SK_EYD_EntryZone", n + 1) == "skip|pustaka"


# ---------- final review fix round ----------

def audit(w):
    return json.loads(w.Run("SK_EYD_ModelAudit"))


def assert_model_in_place(w):
    """Every finding the model holds (the panel rows, the ribbon count) sits in a fresh entry and its span
    reads its teks; the count is the number of rows."""
    a = audit(w)
    bad = [f for f in a["findings"] if not f["fresh"] or f["here"] != f["teks"]]
    assert bad == [], bad
    assert a["count"] == len(a["findings"])
    return a


def assert_safe_list_in_place(w, doc):
    for x in json.loads(w.Run("SK_EYD_SafeList")):
        assert doc.Range(x["mulai"], x["mulai"] + x["panjang"]).Text == x["teks"], x


def _revisit(w, clock, d, paras):
    for i in paras:
        cursor(d, i)
        clock.advance()
        tick(w)


def _texts(d):
    return [d.Paragraphs(i).Range.Text.rstrip("\r") for i in range(1, d.Paragraphs.Count + 1)]


SPLIT = ["Hasil penelitian ini sudah baik dan data diolah.", "Data dimana diolah.", "Rencana kedepan disusun."]


def test_live_enter_split_keeps_later_entries_aligned(live, eyd, new_doc):
    """Final review I1: Enter in the middle of a paragraph moves the later paragraphs by +1, not by the
    paragraph's length change. The tick drops the later entries instead of shifting them to wrong places:
    no panel row, count or safe-list row points at a stale place, and Terapkan / apply-safe edit only the
    right text once the cursor has visited the paragraphs again."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, SPLIT)
    found = eyd.doc_check()["findings"]
    assert sorted(f["teks"] for f in found if f["aturan"] == "KD-01") == ["dimana", "kedepan"]
    at = d.Paragraphs(1).Range.Start + len("Hasil penelitian ini")
    d.Range(at, at).Select()
    live.Selection.TypeParagraph()                                # Enter: the cursor is in the new paragraph 2
    assert d.Paragraphs.Count == 4
    clock.advance()
    assert tick(live)["scanned"] >= 1
    assert_model_in_place(live)
    assert_safe_list_in_place(live, d)
    _revisit(live, clock, d, (3, 4))                              # the tick finds them again, in place
    assert [f["teks"] for f in entry(live, 3)] == ["dimana"]
    assert [f["teks"] for f in entry(live, 4)] == ["kedepan"]
    assert_model_in_place(live)
    assert_safe_list_in_place(live, d)
    fid = entry(live, 3)[0]["id"]
    assert live.Run("SK_EYD_Apply", fid, 0) is True               # Terapkan (a panel row)
    assert live.Run("SK_EYD_ApplySafe", False) == 1
    assert _texts(d) == ["Hasil penelitian ini", " sudah baik dan data diolah.", "Data di mana diolah.",
                         "Rencana ke depan disusun."]


JOIN = ["Hasil penelitian ini sudah baik.", "Data diolah dengan cermat.", "Data dimana diolah.",
        "Rencana kedepan disusun."]


def test_live_backspace_join_keeps_later_entries_aligned(live, eyd, new_doc):
    """Final review I1: Backspace at a paragraph start joins two paragraphs; the later ones move by -1. The
    tick never shifts the later entries onto other paragraphs, and the writers stay on the right text."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, JOIN)
    eyd.doc_check()
    assert sorted(f["teks"] for f in audit(live)["findings"]) == ["dimana", "kedepan"]
    r = d.Paragraphs(2).Range
    d.Range(r.Start, r.Start).Select()
    live.Selection.TypeBackspace()                                # joins paragraphs 1 and 2
    assert d.Paragraphs.Count == 3
    clock.advance()
    assert tick(live)["scanned"] >= 1
    assert_model_in_place(live)
    assert_safe_list_in_place(live, d)
    _revisit(live, clock, d, (2, 3))
    assert [f["teks"] for f in entry(live, 2)] == ["dimana"]
    assert [f["teks"] for f in entry(live, 3)] == ["kedepan"]
    assert_model_in_place(live)
    assert_safe_list_in_place(live, d)
    safe = json.loads(live.Run("SK_EYD_SafeList"))
    assert {"dimana", "kedepan"} <= {x["teks"] for x in safe}      # (the join itself may add "baik.Data")
    assert live.Run("SK_EYD_ApplySafe", False) == len(safe)
    assert _texts(d)[1:] == ["Data di mana diolah.", "Rencana ke depan disusun."]
    assert _texts(d)[0].startswith("Hasil penelitian ini sudah baik.")


def test_live_typing_still_shifts_later_entries(live, eyd, new_doc):
    """Final review I1, the common case kept: typing inside a paragraph moves the later entries with it (the
    next entry, moved, still describes its paragraph), so their findings stay listed and in place."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, SPLIT)
    eyd.doc_check()
    d.Paragraphs(1).Range.InsertBefore("Sangat ")
    cursor(d, 1)
    clock.advance()
    assert tick(live)["scanned"] == 1
    a = assert_model_in_place(live)
    assert sorted(f["teks"] for f in a["findings"]) == ["dimana", "kedepan"]


def test_edit_back_to_the_same_text_keeps_the_entry_usable(live, new_doc):
    """RW1-3 (real-Word run 3): "x" typed inside "resiko", then Backspace, restores the paragraph's text. When
    no tick saw the "x", the entry is fresh as it is: the findings at the caret (the bubble's lookup) are back
    at once and the next tick has nothing to re-check. When a tick re-checked the "x" text, the entry is stale
    for the restored text (F52: nothing at the caret) only until the next tick re-checks it. Either way the
    paragraph never stays without its findings."""
    warm(live)
    clock = Clock(live)
    s = "Hasil resiko tinggi dan data di analisis ."
    d = live_doc(new_doc, [s])
    cursor(d, 1)
    assert tick(live)["scanned"] == 1
    inside = d.Paragraphs(1).Range.Start + s.index("resiko") + 3

    def at(pos):
        d.Range(pos, pos).Select()
        return [f["teks"] for f in json.loads(live.Run("SK_EYD_FindingsAtJson"))]

    assert "resiko" in at(inside)
    for seen in (False, True):
        d.Range(inside, inside).Select()
        live.Selection.TypeText("x")
        assert d.Paragraphs(1).Range.Text.startswith("Hasil resxiko")
        assert at(inside + 1) == []                                   # stale for the "x" text
        if seen:
            clock.advance()
            assert tick(live)["scanned"] == 1                         # the tick re-checked the "x" text
        d.Range(inside + 1, inside + 1).Select()
        live.Selection.TypeBackspace()
        assert d.Paragraphs(1).Range.Text == s + "\r"
        if seen:
            assert at(inside) == []                                   # stale until the next re-check
            clock.advance()
            assert tick(live)["scanned"] == 1
        else:
            assert "resiko" in at(inside)                             # identical text: fresh without a re-check
            clock.advance()
            assert tick(live)["scanned"] == 0
        assert "resiko" in at(inside), seen
        rows = assert_model_in_place(live)["findings"]
        assert "resiko" in [f["teks"] for f in rows]


def test_lex_refresh_runs_without_live_document(live, eyd, new_doc):
    """Final review I2: Periksa EYD on a document that is not live (no profile; also with eyd.live off) arms
    the tick that refreshes Word's underline, also when nothing new is written to the .lex; that tick runs
    the refresh through EydSpellOk, keeps doc.Saved and arms nothing after it."""
    warm(live)
    Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah."], profile=False)
    d.Content.LanguageID = 1057
    cursor(d, 1)
    live.Run("SK_EYD_SetLexConsent", "ya")
    live.Run("SK_EYD_SetFakeLexAvailable", True)
    live.Run("SK_EYD_SetFakeProofing", True)
    assert live.Run("SK_EYD_LiveFor") is False
    for live_on in ("true", "false"):
        with eyd_setting(eyd, "live", live_on):
            for _ in range(2):                                    # the second check has nothing to write
                live.Run("SK_EYD_SetClockAhead", 0)
                live.Run("SK_EYD_LiveReset")
                live.Run("SK_EYD_SetFakeIdleMs", 60000)
                live.Run("SK_EYD_ResetCounters")
                run(live, "eyd.check")
                assert json.loads(live.Run("SK_EYD_LexRecheckInfo"))["due"] is True
                c = counters(live)
                assert (c["pending"], c["armCalls"]) == (1, 1), (live_on, c)
                d.SpellingChecked = True
                d.Saved = True
                live.Run("SK_EYD_SetClockAhead", 7)
                live.Run("SK_EYD_LiveTick")                       # the armed tick fires
                c = counters(live)
                assert c["spellCalls"] >= 1, (live_on, c)
                assert d.SpellingChecked is False and d.Saved is True
                assert json.loads(live.Run("SK_EYD_LexRecheckInfo"))["due"] is False
                assert c["pending"] == 0, (live_on, c)            # not live: no further tick


def test_end_busy_resumes_skipped_tick(live, new_doc):
    """Final review M1: a tick that fires during any busy section (also under a modal question asked while
    busy) gives up; EydEndBusy, the one way a busy section ends, arms it again. Statically: no busy section
    clears gEydBusy any other way."""
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    live.Run("SK_EYD_SetBusy", True)
    assert tick(live)["ran"] is False
    assert counters(live)["pending"] == 0
    live.Run("EydEndBusy")
    c = counters(live)
    assert live.Run("SK_EYD_Busy") is False and c["pending"] == 1
    live.Run("EydEndBusy")                                        # nothing skipped: nothing more armed
    assert counters(live)["armCalls"] == c["armCalls"]
    clears = []
    files = sorted(VBA.glob("*.bas")) + sorted(VBA.glob("*.cls")) + sorted((ROOT / "src" / "forms").glob("*.vba"))
    for f in files:
        proc = None
        for line in code_lines(f.read_text(encoding="ascii")):
            m = re.match(r"\s*(?:Public |Private )?(?:Sub|Function) (\w+)", line)
            if m:
                proc = m.group(1)
            if re.search(r"\bgEydBusy\s*=\s*False\b", line):
                clears.append((f.name, proc))
    assert clears == [("modEydLive.bas", "EydEndBusy")], clears


def test_tick_counters_typing_scanned_max(live, new_doc):
    """Coordinator addition: ticksSkippedTyping, ticksScanned and tickMaxMs (read by the real-Word script)."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, ["Data dimana diolah."])
    cursor(d, 1)
    c = counters(live)
    assert (c["ticksSkippedTyping"], c["ticksScanned"], c["tickMaxMs"]) == (0, 0, 0)
    live.Run("SK_EYD_SetFakeIdleMs", 100)
    assert tick(live)["skippedTyping"] is True
    c = counters(live)
    assert (c["ticksSkippedTyping"], c["ticksScanned"]) == (1, 0)
    live.Run("SK_EYD_SetFakeIdleMs", 60000)
    clock.advance()
    t = tick(live)
    assert t["scanned"] == 1
    c = counters(live)
    assert (c["ticksSkippedTyping"], c["ticksScanned"]) == (1, 1)
    assert c["tickMaxMs"] >= 0 and c["tickMaxMs"] >= t["ms"] - 0.1
    clock.advance()
    assert tick(live)["scanned"] == 0                             # unchanged: neither count moves
    c2 = counters(live)
    assert (c2["ticksSkippedTyping"], c2["ticksScanned"]) == (1, 1)
    assert c2["tickMaxMs"] >= c["tickMaxMs"]
    live.Run("SK_EYD_ResetCounters")
    c = counters(live)
    assert (c["ticksSkippedTyping"], c["ticksScanned"], c["tickMaxMs"]) == (0, 0, 0)


def _digest(rows):
    return sorted((r["story"], r["mulai"], r["aturan"], r["teks"]) for r in rows)


def _recovery_doc(new_doc):
    words = ["Data dimana diolah oleh tim peneliti.", "Rencana kedepan disusun dengan cermat.",
             "Nilai diantara keduanya dicatat.", "Hasil penelitian ini sudah baik dan data diolah."]
    return live_doc(new_doc, [f"{words[i % 4][:-1]} pada bagian {'abcdefghijklmnopqrstuvwxyz'[i % 26]}."
                              for i in range(32)])


def test_live_recovers_dropped_entries_on_idle(live, eyd, new_doc):
    """Coordinator follow-up: after an Enter mid-document the tick drops the later entries (I1) and marks them
    dirty; idle ticks read them again in slices (EydArmTick 0 while work remains, the cold-load pattern), so the
    count returns to the full-check count within a few idle ticks and the findings equal a fresh full check
    (story, start, rule, teks). Typing pauses the work; the end refreshes the count once."""
    warm(live)
    clock = Clock(live)
    d = _recovery_doc(new_doc)
    full = eyd.doc_check()["findings"]
    assert len(full) >= 24
    at = d.Paragraphs(4).Range.Start + len("Hasil penelitian")
    d.Range(at, at).Select()
    live.Selection.TypeParagraph()
    live.Run("SK_EYD_SetRecoverBudget", 0.001)                    # one paragraph per slice: many slices
    clock.advance()
    assert tick(live)["scanned"] >= 1                             # the cursor's tick drops the later entries
    dropped = audit(live)["count"]
    assert dropped < len(full)
    live.Run("SK_EYD_SetFakeIdleMs", 100)                         # typing: no recovery
    live.Run("SK_EYD_ResetCounters")
    tick(live)
    c = counters(live)
    assert c.get("recoverSlices", 0) == 0 and audit(live)["count"] == dropped
    live.Run("SK_EYD_SetFakeIdleMs", 60000)
    live.Run("SK_EYD_SetBusy", True)                              # busy: the tick returns at once
    assert tick(live)["ran"] is False and audit(live)["count"] == dropped
    live.Run("SK_EYD_SetBusy", False)
    live.Run("SK_EYD_ResetCounters")
    inv0 = live.Run("SK_RibbonCountInvalidations")
    n = 0
    while live.Run("SK_RibbonCountInvalidations") == inv0:       # the end of the recovery refreshes the count
        n += 1
        assert n <= 60, (n, audit(live)["count"], len(full))
        tick(live)                                                # within the scan gap: a recovery slice
    c = counters(live)
    assert c["recoverSlices"] >= 5 and c["armNow"] >= 4, c        # sliced, re-armed at once while idle
    assert live.Run("SK_RibbonCountInvalidations") == inv0 + 1    # one refresh at the end
    got = assert_model_in_place(live)
    tick(live)
    assert counters(live)["recoverSlices"] == c["recoverSlices"]  # clean: nothing more to do
    fresh = eyd.doc_check()["findings"]
    assert got["count"] == len(fresh)
    assert _digest(got["findings"]) == _digest(fresh)


BLANK = ["Data dimana diolah.", "Hasil penelitian ini baik.", "", "Rencana kedepan disusun.",
         "Nilai diantara keduanya."]


@pytest.mark.parametrize("how", ["backspace", "delete"])
def test_live_blank_line_deletion_keeps_rows_in_place(live, eyd, new_doc, how):
    """Final re-review (new breakage 1): deleting a whole blank line (Backspace on it, or Delete at the end of
    the paragraph before it) moves the later text by -1 while the cursor's paragraph is unchanged. The cursor's
    tick checks the entry after it, drops the later entries and marks them dirty; the idle recovery brings them
    back, and every later panel row then selects exactly its text."""
    warm(live)
    clock = Clock(live)
    d = live_doc(new_doc, BLANK)
    full = eyd.doc_check()["findings"]
    assert d.Paragraphs.Count == 5 and d.Paragraphs(3).Range.Text == "\r"
    if how == "backspace":
        cursor(d, 3)                                              # the cursor on the blank line
    else:
        cursor(d, 2, at_end=True)                                 # the end of the paragraph before it
    clock.advance()
    tick(live)
    if how == "backspace":
        live.Selection.TypeBackspace()
    else:
        live.Selection.Delete()
    assert d.Paragraphs.Count == 4 and d.Paragraphs(2).Range.Text == BLANK[1] + "\r"
    live.Run("SK_EYD_ResetCounters")
    clock.advance()
    tick(live)                                                    # the cursor's tick: P2 unchanged, Q moved
    assert counters(live).get("recoverSlices", 0) >= 1             # dropped and marked dirty (this tick scanned
    n = 0                                                         # nothing, so its recovery slice ran at once)
    while audit(live)["count"] < len(full):
        n += 1
        assert n <= 60, (how, n, audit(live))
        clock.advance()
        tick(live)
    rows = assert_model_in_place(live)["findings"]
    later = [f for f in rows if f["teks"] in ("kedepan", "diantara")]
    assert sorted(f["teks"] for f in later) == ["diantara", "kedepan"]
    for f in later:                                               # a panel row click selects its range
        assert live.Run("SK_EYD_SelectFinding", f["id"]) is True
        assert live.Selection.Text == f["teks"], (how, f)
    fresh = eyd.doc_check()["findings"]
    assert _digest(fresh) == _digest(rows)                        # the recovered model equals a fresh check


def test_mutating_test_hooks_refuse_outside_test_mode(live, new_doc):
    """Final re-review (OOS 2): the SK_EYD_Set* / SK_EYD_Fake* hooks and the follow-up hooks that change state or
    the document refuse unless SK_SetTestMode is on: their first statement is the SK_IsTestMode gate. Only
    SK_EYD_SetLexConsent stays open (the real-Word scenario script sets the user's own consent with it, outside
    test mode). Live: outside test mode SK_EYD_SetBusy and SK_EYD_SetCheckEdit do nothing."""
    named = {"SK_EYD_SetCheckEdit", "SK_EYD_ApplySafeTimed", "SK_EYD_SetRecoverBudget", "SK_EYD_SafeCost"}
    sig = re.compile(r"^Public (Sub|Function) (SK_EYD_\w+)\(")
    seen, bad = set(), []
    for f in sorted(VBA.glob("*.bas")):
        lines = [ln for ln in code_lines(f.read_text(encoding="ascii")) if ln.strip()]
        for i, line in enumerate(lines):
            m = sig.match(line)
            if not m:
                continue
            name = m.group(2)
            if not (re.match(r"SK_EYD_(Set(?!ting)|Fake)", name) or name in named) or name == "SK_EYD_SetLexConsent":
                continue
            seen.add(name)
            j = i
            while lines[j].rstrip().endswith(" _"):
                j += 1
            body = [ln.strip() for ln in lines[j + 1:j + 4] if not ln.strip().startswith("Dim ")]
            if not body or body[0] != f"If Not SK_IsTestMode() Then Exit {m.group(1)}":
                bad.append((f.name, name, body[:1]))
    assert named <= seen and len(seen) >= 30, sorted(seen)
    assert bad == [], bad
    d = live_doc(new_doc, ["Data dimana diolah."])
    text = d.Content.Text
    live.Run("SK_SetTestMode", False)
    try:
        live.Run("SK_EYD_SetBusy", True)
        assert live.Run("SK_EYD_Busy") is False
        live.Run("SK_EYD_SetCheckEdit", "Ketikan. ")
    finally:
        live.Run("SK_SetTestMode", True)
    live.Run("SK_EYD_CheckDoc")
    assert d.Content.Text == text                                 # the refused hook typed nothing
