"""Task 25: NoProofing marks (P8), "Lewati pemeriksaan" (eyd.skipMark), "Hapus tanda abaikan" (eyd.clearMarks).

Marks are written by MarkNoProof (modEydLex) and recorded in the DocVar SkripsiKit.EYD.NoProof. Spike 5
(docs/research/eyd/spikes/spike-5-noproofing.md) is the source of the Word behaviour asserted here:
NoProofing is never a revision, one assignment is one undo step unless an UndoRecord groups them, any
assignment makes the document dirty, a mixed range reads 9999999, style actions keep the mark and
Ctrl+Space (Font.Reset) removes it.
"""
import gc
import json
import shutil
import uuid

import pytest
import pythoncom

from conftest import (DOTM, ROOT, _forget_addin, _quiet_word, _restore_vbom, _unload_third_party, _unquiet_word,
                      _vbom_value, cursor_in_para, para_text, run, spelling_errors)
from eyd_util import CSL, H1, KUTIPAN, DocBuilder
from vbadialog import DialogWatchdog
from vbom import wait_exit
from wordsession import RECOVERY_PREFIXES, WORD_DIR, start_word

WD_ALLOW_ONLY_COMMENTS = 1
WD_UNDEF = 9999999
WD_PRIMARY_HEADER_STORY = 7
NOPROOF_VAR = "SkripsiKit.EYD.NoProof"
UNDO_NAME = "SkripsiKit: tanda abaikan EYD"
BODY = "Data dimana diolah oleh peneliti."
ENTRIES = ["Ali, A. (2020). Analisa data dimana hasil diolah. Jakarta: Ilmu.",
           "Budi, B. (2019). Metode penelitian kualitatif. Bandung: Alfa."]


def lang(key, ui="id"):
    return json.loads((ROOT / "profiles" / "lang" / f"{ui}.json").read_text(encoding="utf-8"))[key]


def registry(doc):
    for v in doc.Variables:
        if v.Name == NOPROOF_VAR:
            return json.loads(v.Value)
    return None


def kinds(doc):
    reg = registry(doc)
    return sorted(m["k"] for m in reg["marks"]) if reg else []


def mark(word, a, b, kind="skip", story=1):
    """MarkNoProof on [a, b) of story (its own batch); the number of NoProofing assignments."""
    return word.Run("SK_EYD_MarkRange", story, a, b, kind)


def biblio(new_doc, entries=ENTRIES):
    """A body paragraph, then a DAFTAR PUSTAKA heading opening the bibliography zone with entries."""
    d = new_doc()
    b = DocBuilder(d)
    body = b.para(BODY)
    b.para("DAFTAR PUSTAKA", H1)
    starts = [b.para(e) for e in entries]
    return d, b, body, starts


def para_range(d, start):
    for i in range(1, d.Paragraphs.Count + 1):
        r = d.Paragraphs(i).Range
        if r.Start == start:
            return r
    raise AssertionError(f"no paragraph at {start}")


def word_at(d, needle, nth=0):
    """The main-story range of the nth occurrence of needle (Content.Text maps 1:1 in these fixtures)."""
    text, pos = d.Content.Text, -1
    for _ in range(nth + 1):
        pos = text.index(needle, pos + 1)
    return d.Range(pos, pos + len(needle))


def word_in(d, i, needle):
    """needle inside paragraph i, found with Find (a heading's hidden SEQ field shifts positions against Text)."""
    r = d.Paragraphs(i).Range
    r.Find.ClearFormatting()
    assert r.Find.Execute(FindText=needle, MatchCase=True, Forward=True, Wrap=0, Format=False), (i, needle)
    return r


def undo_names(word):
    """The legacy Undo control (Id 128) of CommandBars("Standard") lists the undo step names (Spike 5)."""
    for c in word.CommandBars("Standard").Controls:
        if c.Id == 128:
            return [str(c.List(i)) for i in range(1, min(int(c.ListCount), 5) + 1)]
    raise AssertionError("no Undo control")


def check_findings(eyd):
    return eyd.doc_check()["findings"]


def model_finding(word, fid):
    return json.loads(word.Run("SK_EYD_FindingJson", fid))


def split_msg(key):
    head, tail = lang(key).split("{0}")
    return head, tail


# ---------- eyd.check marks the bibliography zone (P8) ----------

def test_check_marks_bibliography_zone_noproof(eyd, new_doc):
    d, b, body, starts = biblio(new_doc)
    msg = run(eyd.word, "eyd.check")
    assert msg.startswith(split_msg("msg.eyd.checkDone")[0]), msg
    for s in starts:
        assert para_range(d, s).NoProofing == -1                       # the whole entry, mark included
    assert para_range(d, body).NoProofing == 0
    assert d.Paragraphs(2).Range.NoProofing == 0                       # the heading opens the zone, is checked
    reg = registry(d)
    assert reg["v"] == 1 and kinds(d) == ["zone", "zone"]
    assert {m["t"] for m in reg["marks"]} == {e[:40] for e in ENTRIES}
    before = d.Variables(NOPROOF_VAR).Value
    run(eyd.word, "eyd.check")                                          # already marked: nothing written
    assert eyd.word.Run("SK_EYD_LastMarkWrites") == 0
    assert d.Variables(NOPROOF_VAR).Value == before


def test_check_typing_during_check_marks_nothing_outside_zone(eyd, new_doc):
    """Final review I3: text typed above the bibliography during the check's DoEvents moves it. The zone
    marks follow only entries that still describe their paragraph, so no NoProofing lands on the body or
    the heading; the next Periksa EYD marks the zone."""
    d, b, body, starts = biblio(new_doc)
    typed = "Ketikan baru selama pemeriksaan berjalan. "
    eyd.word.Run("SK_EYD_SetCheckEdit", typed)
    try:
        run(eyd.word, "eyd.check")
    finally:
        eyd.word.Run("SK_EYD_SetCheckEdit", "")
    assert d.Content.Text.startswith(typed)                            # the hook typed during the check
    assert d.Paragraphs(1).Range.NoProofing == 0
    assert d.Paragraphs(2).Range.NoProofing == 0
    assert all(d.Paragraphs(i).Range.NoProofing in (0, -1) for i in (3, 4))   # never part of a paragraph
    run(eyd.word, "eyd.check")
    assert d.Paragraphs(3).Range.NoProofing == -1 and d.Paragraphs(4).Range.NoProofing == -1
    assert d.Paragraphs(1).Range.NoProofing == 0 and d.Paragraphs(2).Range.NoProofing == 0


def test_check_does_not_mark_quotes_or_fields(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para('Informan berkata "gak tau" saat ditanya dimana lokasinya.')
    q = b.para("Saya gak tau harus bagaimana lagi.", KUTIPAN)
    c = b.para("Hasil ini sesuai temuan sebelumnya dimana data diolah.")
    f = b.citation(b.find(c, "sebelumnya", end=True), code="ADDIN CSL_CITATION " + CSL)
    msg = run(eyd.word, "eyd.check")
    assert msg.startswith(split_msg("msg.eyd.checkDone")[0]), msg
    quote = word_at(d, '"gak tau"')
    assert quote.NoProofing == 0
    assert para_range(d, q).NoProofing == 0
    assert f.Result.NoProofing == 0 and f.Code.NoProofing == 0
    assert d.Content.NoProofing == 0
    assert registry(d) is None
    assert para_range(d, s).NoProofing == 0


def test_protected_doc_check_skips_mark_zones(eyd, new_doc):
    d, b, body, starts = biblio(new_doc)
    d.Protect(WD_ALLOW_ONLY_COMMENTS)
    try:
        assert check_findings(eyd)                                      # it still checks
        msg = run(eyd.word, "eyd.check")
        assert msg.startswith(split_msg("msg.eyd.checkDone")[0]), msg
        assert lang("msg.doc.locked") not in msg
        assert all(para_range(d, s).NoProofing == 0 for s in starts)
        cursor_in_para(d, 1)
        assert run(eyd.word, "eyd.skipMark") == lang("msg.eyd.markProtected")
        assert run(eyd.word, "eyd.clearMarks") == lang("msg.eyd.markProtected")
        assert eyd.word.Run("SK_EYD_MarkSelection", "skip") is False
        assert d.Content.NoProofing == 0 and registry(d) is None
    finally:
        d.Unprotect()


def test_mostly_noproofing_document_notice(eyd, new_doc):
    texts = [f"Kalimat ke-{i} menjelaskan data dimana hasil penelitian diolah." for i in range(1, 11)]
    d = new_doc(texts)
    d.Content.NoProofing = True                                         # the user's own marks, no registry
    msg = run(eyd.word, "eyd.check")
    assert lang("msg.eyd.mostlyNoProof") in msg, msg
    assert d.Content.NoProofing == -1 and registry(d) is None           # the check never clears them
    d2 = new_doc(texts)
    d2.Paragraphs(3).Range.NoProofing = True
    msg = run(eyd.word, "eyd.check")
    assert msg.startswith(split_msg("msg.eyd.checkDone")[0]), msg
    assert lang("msg.eyd.mostlyNoProof") not in msg


def test_mostly_noproofing_ignores_skripsikit_marks(eyd, new_doc):
    """F51: NoProofing that SkripsiKit set itself ("Lewati pemeriksaan") does not raise the notice."""
    texts = [f"Kalimat ke-{i} menjelaskan data hasil penelitian." for i in range(1, 5)]
    d = new_doc(texts)
    d.Range(d.Paragraphs(1).Range.Start, d.Paragraphs(3).Range.End).Select()
    run(eyd.word, "eyd.skipMark")
    assert kinds(d) == ["skip"] * 3                                     # one registry entry per paragraph
    msg = run(eyd.word, "eyd.check")
    assert lang("msg.eyd.mostlyNoProof") not in msg, msg


def test_check_reports_incomplete_extraction(eyd, new_doc):
    """Task 23 ruling M7: a partial extraction makes eyd.check say the check is incomplete."""
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Isi badan dimana teks utama.")
    b.note(d.Footnotes, b.find(s, "badan", end=True), "Catatan kaki dimana sumber.")
    eyd.word.Run("SK_EYD_SetRunFault", True)
    try:
        msg = run(eyd.word, "eyd.check")
    finally:
        eyd.word.Run("SK_EYD_SetRunFault", False)
    head, tail = split_msg("msg.eyd.incomplete")
    assert msg.startswith(head) and msg.endswith(tail), msg
    assert int(msg[len(head):len(msg) - len(tail)]) >= 1               # the main story's KD-01
    msg = run(eyd.word, "eyd.check")
    assert msg.startswith(split_msg("msg.eyd.checkDone")[0]), msg


# ---------- writing marks ----------

def test_marks_add_no_revision_under_track_changes(eyd, new_doc):
    d, b, body, starts = biblio(new_doc)
    d.TrackRevisions = True
    try:
        run(eyd.word, "eyd.check")
        word_at(d, "peneliti").Select()
        run(eyd.word, "eyd.skipMark")
        assert all(para_range(d, s).NoProofing == -1 for s in starts)
        assert word_at(d, "peneliti").NoProofing == -1
        assert d.Revisions.Count == 0 and d.TrackRevisions is True
        assert eyd.word.Run("SK_EYD_ClearMarks") == 3
        assert d.Revisions.Count == 0 and d.TrackRevisions is True
        assert d.Content.NoProofing == 0
    finally:
        d.TrackRevisions = False


def test_marks_one_named_undo_step(eyd, new_doc):
    d, b, body, starts = biblio(new_doc, ENTRIES + ["Citra, C. (2021). Statistika dasar. Bogor: Beta."])
    text = d.Content.Text
    run(eyd.word, "eyd.check")
    assert all(para_range(d, s).NoProofing == -1 for s in starts)
    assert undo_names(eyd.word)[0] == UNDO_NAME
    d.Undo(1)                                                           # one step takes all three marks
    assert all(para_range(d, s).NoProofing == 0 for s in starts)
    assert d.Content.Text == text
    word_at(d, "Data dimana").Select()
    run(eyd.word, "eyd.skipMark")
    assert undo_names(eyd.word)[0] == UNDO_NAME
    assert eyd.word.Run("SK_EYD_ClearMarks") >= 1
    assert undo_names(eyd.word)[0] == UNDO_NAME


def test_skip_mark_selection_then_not_checked(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s0 = b.para("Data dimana diolah.")
    s1 = b.para("Hasil dimana disimpan.")
    s2 = b.para("Nilai dimana dicatat.")
    kd = sorted([f for f in check_findings(eyd) if f["aturan"] == "KD-01"], key=lambda f: f["paraStart"])
    assert [f["paraStart"] for f in kd] == [s0, s1, s2]
    d.Range(s0, s0 + len("Data dimana diolah")).Select()
    assert run(eyd.word, "eyd.skipMark") == ""
    assert model_finding(eyd.word, kd[0]["id"]) is None                 # the model forgot it at once
    assert model_finding(eyd.word, kd[1]["id"]) is not None
    reg = registry(d)
    assert reg["marks"] == [{"k": "skip", "h": reg["marks"][0]["h"], "t": "Data dimana diolah"}]
    cursor_in_para(d, 3)                                                # collapsed: the whole paragraph
    run(eyd.word, "eyd.skipMark")
    assert para_range(d, s2).NoProofing == -1
    kd = [f for f in check_findings(eyd) if f["aturan"] == "KD-01"]
    assert [f["paraStart"] for f in kd] == [s1]
    assert kinds(d) == ["skip", "skip"]


def test_skip_mark_in_footnote_and_endnote(eyd, new_doc):
    """Review M9: R1 notes; the touched note entries (story f1 / e1) are re-checked in the model at once."""
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Isi badan teks utama yang baik.")
    fn = b.note(d.Footnotes, b.find(s, "badan", end=True), "Catatan kaki dimana sumber.")
    en = b.note(d.Endnotes, b.find(s, "utama", end=True), "Catatan akhir dimana sumber.")
    kd = {f["story"][0]: f for f in check_findings(eyd) if f["aturan"] == "KD-01"}
    assert set(kd) == {"f", "e"}
    fn.Range.Select()
    assert run(eyd.word, "eyd.skipMark") == ""
    assert fn.Range.NoProofing == -1
    assert model_finding(eyd.word, kd["f"]["id"]) is None
    assert model_finding(eyd.word, kd["e"]["id"]) is not None
    en.Range.Select()
    assert run(eyd.word, "eyd.skipMark") == ""
    assert en.Range.NoProofing == -1
    assert model_finding(eyd.word, kd["e"]["id"]) is None
    assert kinds(d) == ["skip", "skip"]
    assert not [f for f in check_findings(eyd) if f["aturan"] == "KD-01"]


def test_skip_mark_in_header_says_not_body(eyd, new_doc):
    """Review M9: headers are not checked (R1), so nothing is marked there."""
    d = new_doc(["Isi badan teks utama."])
    hdr = d.Sections(1).Headers(1).Range
    hdr.Text = "Kepala dimana halaman."
    d.Sections(1).Headers(1).Range.Select()
    assert eyd.word.Selection.StoryType == WD_PRIMARY_HEADER_STORY
    assert run(eyd.word, "eyd.skipMark") == lang("msg.doc.notBody")
    assert d.Sections(1).Headers(1).Range.NoProofing == 0
    assert registry(d) is None


def test_failed_mark_batch_restores_tracking_and_takes_marks_back(eyd, new_doc):
    """Review M3, M4, M5, M9: an error inside a batch (fail point after the first assignment) and a failed
    registry save both take the marks back, end the undo record, resume Track Changes and tell the user."""
    head = lang("msg.err.command").split("{0}")[0]
    for point in ("eyd.mark", "eyd.marks.save"):
        d = new_doc(["Data dimana diolah oleh peneliti."])
        d.TrackRevisions = True
        try:
            word_at(d, "dimana diolah").Select()
            eyd.word.Run("SK_SetFailPoint", point)
            msg = run(eyd.word, "eyd.skipMark")
            assert msg.startswith(head) and "eyd.skipMark" in msg, (point, msg)
            assert word_at(d, "dimana diolah").NoProofing == 0, point
            assert d.TrackRevisions is True, point
            assert eyd.word.UndoRecord.IsRecordingCustomRecord is False, point
            assert registry(d) is None and d.Revisions.Count == 0, point
            assert eyd.word.Run("SK_EYD_Busy") is False, point
            assert run(eyd.word, "eyd.skipMark") == ""                  # the next batch works again
            assert word_at(d, "dimana diolah").NoProofing == -1, point
        finally:
            d.TrackRevisions = False


def test_check_does_not_mark_read_only_document(eyd, new_doc, tmp_path):
    """Review M6 (ruling): a read-only document is checked, its bibliography zone gets no mark."""
    d, b, body, starts = biblio(new_doc)
    path = tmp_path / "hanya-baca.docx"
    d.SaveAs2(str(path), 16)
    d.Close(0)
    ro = eyd.word.Documents.Open(str(path), False, True)                # FileName, ConfirmConversions, ReadOnly
    try:
        ro.Activate()
        assert ro.ReadOnly
        msg = run(eyd.word, "eyd.check")
        assert msg.startswith(split_msg("msg.eyd.checkDone")[0]), msg
        assert all(para_range(ro, s).NoProofing == 0 for s in starts)
        assert registry(ro) is None and ro.Saved
    finally:
        ro.Close(0)


# ---------- "Hapus tanda abaikan" ----------

def test_clear_marks_removes_ours_keeps_users_own(eyd, new_doc):
    d = new_doc(["Kata satu milik pengguna dan kata dua milik SkripsiKit."])
    word_at(d, "satu").NoProofing = True                                # the user's own, no registry entry
    word_at(d, "dua").Select()
    run(eyd.word, "eyd.skipMark")
    assert word_at(d, "dua").NoProofing == -1 and kinds(d) == ["skip"]
    eyd.word.Run("SK_ClearLastAsk")
    assert run(eyd.word, "eyd.clearMarks") == lang("msg.eyd.marksCleared").replace("{0}", "1")
    assert eyd.word.Run("SK_LastAsk") == ""
    assert word_at(d, "dua").NoProofing == 0
    assert word_at(d, "satu").NoProofing == -1
    assert registry(d) is None


def test_clear_marks_without_registry_offers_all(eyd, new_doc):
    """Pasted text keeps its NoProofing without a registry (Spike 5 question 5). The paste is
    FormattedText (keep source formatting) so the test never touches the owner's clipboard."""
    src = new_doc(["Teks sumber dengan kata alfa dan kata beta di dalamnya."])
    word_at(src, "alfa").NoProofing = True
    word_at(src, "beta").NoProofing = True
    d = new_doc()
    d.Content.FormattedText = src.Content.FormattedText
    d.Activate()
    assert word_at(d, "alfa").NoProofing == -1 and word_at(d, "beta").NoProofing == -1
    assert registry(d) is None
    eyd.word.Run("SK_SetTestAnswer", False)
    eyd.word.Run("SK_ClearLastAsk")
    assert run(eyd.word, "eyd.clearMarks") == ""                        # No: nothing changes, no message
    assert eyd.word.Run("SK_LastAsk") == lang("msg.eyd.clearAllAsk").replace("{0}", "2")
    assert word_at(d, "alfa").NoProofing == -1 and word_at(d, "beta").NoProofing == -1
    eyd.word.Run("SK_SetTestAnswer", True)
    assert run(eyd.word, "eyd.clearMarks") == lang("msg.eyd.marksCleared").replace("{0}", "2")
    assert d.Content.NoProofing == 0


def test_clear_marks_clears_main_footnote_endnote(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Teks utama dengan kata alfa di sini.")
    fn = b.note(d.Footnotes, b.find(s, "utama", end=True), "Catatan kaki dengan kata beta.")
    en = b.note(d.Endnotes, b.find(s, "sini", end=True), "Catatan akhir dengan kata gamma.")
    hdr = d.Sections(1).Headers(1).Range
    hdr.Text = "Kepala dengan kata delta."
    a = word_at(d, "alfa")
    fr, er = fn.Range, en.Range
    fa = fr.Start + fr.Text.index("beta")
    ea = er.Start + er.Text.index("gamma")
    hr = d.StoryRanges(WD_PRIMARY_HEADER_STORY)
    ha = hr.Start + hr.Text.index("delta")
    assert mark(eyd.word, a.Start, a.End) == 1
    assert mark(eyd.word, fa, fa + 4, story=2) == 1
    assert mark(eyd.word, ea, ea + 5, story=3) == 1
    assert mark(eyd.word, ha, ha + 5, story=WD_PRIMARY_HEADER_STORY) == 1
    assert len(registry(d)["marks"]) == 4

    def np(story, x, n):
        r = d.StoryRanges(story).Duplicate
        r.SetRange(x, x + n)
        return r.NoProofing

    assert (np(2, fa, 4), np(3, ea, 5), np(WD_PRIMARY_HEADER_STORY, ha, 5)) == (-1, -1, -1)
    assert eyd.word.Run("SK_EYD_ClearMarks") == 3
    assert (a.NoProofing, np(2, fa, 4), np(3, ea, 5)) == (0, 0, 0)
    assert np(WD_PRIMARY_HEADER_STORY, ha, 5) == -1                      # R1: headers are left alone
    assert [m["t"] for m in registry(d)["marks"]] == ["delta"]          # review M7: only cleared entries go


def test_clear_marks_find_hits_are_bound_checked(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    b.para("Kata gamma di paragraf isi.")
    b.para("DAFTAR PUSTAKA", H1)
    e = b.para("Ali, A. (2020). Buku. Jakarta: Ilmu.")
    g = word_at(d, "gamma")
    zone = para_range(d, e)
    assert mark(eyd.word, g.Start, g.End) == 1
    assert mark(eyd.word, zone.Start, zone.End, "zone") == 1
    assert eyd.word.Run("SK_EYD_ClearMarksIn", zone.Start, zone.End) == 1
    assert para_range(d, e).NoProofing == 0
    assert word_at(d, "gamma").NoProofing == -1                         # Find returns it; the bound check keeps it
    assert [m["t"] for m in registry(d)["marks"]] == ["gamma"]          # only the cleared entry left it
    assert eyd.word.Run("SK_EYD_ClearMarks") == 1                       # the whole story: Find does return it
    assert word_at(d, "gamma").NoProofing == 0
    assert registry(d) is None


def test_clear_marks_keeps_entries_of_surviving_runs(eyd, new_doc):
    """Review M7: a Find hit that starts with the user's own mark ("satu " + our "dua") is not cleared, so
    the entry of "dua" stays in the registry; the entry of the cleared "tiga" goes."""
    d = new_doc(["Kata satu dua lalu tiga di sini."])
    for w in ("dua", "tiga"):
        r = word_at(d, w)
        assert mark(eyd.word, r.Start, r.End) == 1
    word_at(d, "satu ").NoProofing = True                              # the user's own, right before ours
    assert eyd.word.Run("SK_EYD_ClearMarks") == 1
    assert word_at(d, "tiga").NoProofing == 0
    assert word_at(d, "dua").NoProofing == -1 and word_at(d, "satu").NoProofing == -1
    assert [m["t"] for m in registry(d)["marks"]] == ["dua"]


# ---------- read before write (Spike 5 questions 1 and 8) ----------

def test_mark_mixed_range_counts_as_marked(eyd, new_doc):
    d = new_doc(["satu dua tiga."])
    word_at(d, "satu").NoProofing = True
    r = word_at(d, "satu dua")
    assert r.NoProofing == WD_UNDEF
    assert mark(eyd.word, r.Start, r.End) == 0                         # treated as marked: no second write
    assert word_at(d, "dua").NoProofing == 0
    assert registry(d) is None


def test_mark_assigns_only_on_change(eyd, new_doc, tmp_path):
    d = new_doc(["alfa beta gamma."])
    word_at(d, "alfa").NoProofing = True
    d.SaveAs2(str(tmp_path / "tanda.docx"), 16)
    assert d.Saved
    a = word_at(d, "alfa")
    assert mark(eyd.word, a.Start, a.End) == 0
    assert d.Saved                                                      # nothing assigned, nothing dirty
    bt = word_at(d, "beta")
    assert mark(eyd.word, bt.Start, bt.End) == 1
    assert not d.Saved
    assert word_at(d, "beta").NoProofing == -1


def test_noproof_removes_spelling_error_with_autospell_off(eyd, new_doc):
    d = new_doc(["Ini kata xqzvbkt yang salah eja."])
    d.Content.LanguageID = 1057
    assert eyd.word.Options.CheckSpellingAsYouType is False             # the session Word keeps it off
    assert "xqzvbkt" in spelling_errors(d.Content)
    w = word_at(d, "xqzvbkt")
    assert mark(eyd.word, w.Start, w.End) == 1
    assert "xqzvbkt" not in spelling_errors(d.Content)
    d.Undo(1)
    assert word_at(d, "xqzvbkt").NoProofing == 0
    assert "xqzvbkt" in spelling_errors(d.Content)


def test_spelling_errors_helper_refuses_other_language(eyd, new_doc):
    d = new_doc(["Ini kata xqzvbkt yang salah eja."])
    d.Content.LanguageID = 1033
    if eyd.word.Languages(1057).ActiveSpellingDictionary is None:
        pytest.skip("Word has no Indonesian proofing tools")
    with pytest.raises(AssertionError, match="speller guard"):
        spelling_errors(d.Content)


# ---------- style actions keep marks (Spike 5 question 7) ----------

def test_style_reapply_keeps_marks(eyd, new_doc):
    d = new_doc(["Paragraf pertama ditandai utuh.", "Kata analisa di paragraf kedua.", "Penulis. 2020. Buku."])
    p1 = d.Paragraphs(1).Range
    assert mark(eyd.word, p1.Start, p1.End) == 1
    w = word_at(d, "analisa")
    assert mark(eyd.word, w.Start, w.End) == 1

    def marks_kept(step):
        assert d.Paragraphs(1).Range.NoProofing == -1, step
        assert word_in(d, 2, "analisa").NoProofing == -1, step
        assert word_in(d, 2, "Kata").NoProofing == 0, step

    spec = eyd.word.Run("SK_SetupSpecFor", "umum")
    eyd.word.Run("SK_ApplySetup", spec)
    marks_kept("setup")
    eyd.word.Run("SK_ApplySetup", spec)
    marks_kept("setup twice")
    eyd.word.Run("SK_EnsureStylesActive")
    marks_kept("ensure styles")
    cursor_in_para(d, 1)
    run(eyd.word, "heading.1")
    marks_kept("heading.1 on the marked paragraph")
    for action in ("heading.1", "heading.2", "body.1", "style.normal"):
        cursor_in_para(d, 2)
        run(eyd.word, action)
        marks_kept(action + " on the marked word")
    for i in (3, 2):
        d.Paragraphs(i).Style = d.Styles("SK Daftar Pustaka")
        marks_kept(f"SK Daftar Pustaka on paragraph {i}")
    for name in ("SK Daftar Pustaka", "SK Kutipan"):
        assert d.Styles(name).NoProofing == 0, name
    assert d.Styles(-1).NoProofing == 0
    d.Paragraphs(2).Range.Font.Reset()                                  # Ctrl+Space: the user's own action
    assert word_in(d, 2, "analisa").NoProofing == 0
    cursor_in_para(d, 2)
    run(eyd.word, "style.normal")
    assert word_in(d, 2, "analisa").NoProofing == 0                        # nothing re-asserts it


# ---------- a saved document in Word without SkripsiKit (F47, Review Focus 5) ----------

LONG = ("Penelitian ini membahas pengolahan data kualitatif yang dikumpulkan melalui wawancara mendalam "
        "dengan para informan di beberapa sekolah dasar negeri, lalu dianalisis secara tematik untuk menemukan "
        "pola yang berulang dalam jawaban mereka mengenai kebiasaan membaca dan menulis di rumah.")
CORE_VARS = {"SkripsiKit.Profile", "SkripsiKit.EYD.Ignore", "SkripsiKit.EYD.NoProof", "SkripsiKit.EYD.Live"}


def _snapshot(doc):
    words = []
    for i in range(1, doc.Paragraphs.Count + 1):
        p = doc.Paragraphs(i).Range
        words.append([(p.Words(k).Text, p.Words(k).Font.Italic) for k in range(1, p.Words.Count + 1)])
    return {"text": doc.Content.Text, "revisions": doc.Revisions.Count, "underline": doc.Content.Font.Underline,
            "italic": words, "pages": doc.ComputeStatistics(2),
            "vars": sorted(v.Name for v in doc.Variables)}


def _own_leftovers(stem, folder):
    """Recovery files that belong to this test only: named after its document (in Word's folder) or in its
    own temp folder. The owner's Word may write its own .asd files meanwhile; those are not counted."""
    out = []
    try:
        for p in WORD_DIR.iterdir():
            n = p.name.lower()
            if stem in n and (n.endswith(".asd") or n.startswith(RECOVERY_PREFIXES)):
                out.append(p.name)
    except OSError:
        pass
    out += [p.name for p in folder.rglob("~*")]
    return out


def _quit(app, pids, guard):
    try:
        app.NormalTemplate.Saved = True
        app.Quit(0)                                                     # wdDoNotSaveChanges
    finally:
        app = None
        gc.collect()
        exited = wait_exit(pids, 60000)
        if guard is not None:
            guard.stop()
    return exited


@pytest.mark.foreign_word
def test_saved_doc_clean_without_skripsikit(tmp_path, no_session_word):
    pythoncom.CoInitialize()
    stem = "sk-noproof-" + uuid.uuid4().hex[:8]
    out = tmp_path / f"{stem}.docx"
    vbom_before = _vbom_value()
    exited = []
    # 1. a private Word with the add-in: build, mark, save
    w, pids, guard = start_word()
    dog = DialogWatchdog(pids).start()
    addin = tmp_path / "addin" / "SkripsiKit.dotm"
    addin.parent.mkdir()
    shutil.copy2(DOTM, addin)
    home = tmp_path / "skhome"
    (home / "eyd").mkdir(parents=True)
    for p in (ROOT / "data" / "eyd").iterdir():
        if p.is_file():
            shutil.copy2(p, home / "eyd" / p.name)
    try:
        w.Visible = False
        w.DisplayAlerts = 0
        _quiet_word(w)
        _unload_third_party(w)
        w.AddIns.Add(str(addin), True)
        w.Run("SK_SetTestMode", True)
        w.Run("SK_SetHome", str(home))
        w.Run("SK_ResetStartedFlag")
        w.Run("SK_Startup")
        doc = w.Documents.Add()
        b = DocBuilder(doc)
        s = b.para("Data dimana diolah oleh peneliti dengan cermat.")
        it = b.word_range(s, "cermat")
        it.Italic = True
        longs = [b.para(LONG) for _ in range(3)]
        for x in longs:
            doc.Range(x, x).Paragraphs(1).Alignment = 3                 # justified: a mark may shift glyphs
        b.para("DAFTAR PUSTAKA", H1)
        for e in ENTRIES:
            b.para(e)
        doc.Activate()
        w.Run("SK_Run", "eyd.check")                                    # the bibliography zone
        b.word_range(s, "peneliti").Select()
        w.Run("SK_Run", "eyd.skipMark")                                 # one word
        for x in longs:                                                 # single-word marks in justified text
            for needle in ("kualitatif", "tematik", "membaca"):
                r = b.word_range(x, needle)
                w.Run("SK_EYD_MarkRange", 1, r.Start, r.End, "skip")
        assert doc.Paragraphs(doc.Paragraphs.Count).Range.NoProofing == -1
        assert b.word_range(longs[1], "tematik").NoProofing == -1
        assert doc.Variables(NOPROOF_VAR).Value
        before = _snapshot(doc)
        doc.SaveAs2(str(out), 16)
        doc.Close(0)
        assert not dog.messages, dog.messages
    finally:
        dog.stop()
        doc = b = it = r = None
        try:
            _unquiet_word(w)
            _forget_addin(w, addin)
        finally:
            exited.append(_quit(w, pids, guard))
            w = None
            _restore_vbom(vbom_before, pids)
    # 2. a second private Word without the add-in opens the file
    p2, pids2, guard2 = start_word()
    try:
        p2.Visible = False
        p2.DisplayAlerts = 0
        _unload_third_party(p2)
        _quiet_word(p2)
        assert not [a for a in p2.AddIns if "skripsikit" in a.Name.lower() and a.Installed]
        assert not [t for t in p2.Templates if "skripsikit" in t.Name.lower()]
        d = p2.Documents.Open(str(out))
        after = _snapshot(d)
        d.Close(0)
        d = None
    finally:
        try:
            _unquiet_word(p2)
        finally:
            exited.append(_quit(p2, pids2, guard2))
            p2 = None
            _restore_vbom(vbom_before, pids2)
    # the leftover check counts only this test's own Words and files
    assert all(exited), "a private Word of this test did not exit"
    assert not _own_leftovers(stem.lower(), tmp_path)
    assert _vbom_value() == vbom_before
    assert after["text"] == before["text"]
    assert after["revisions"] == before["revisions"] == 0
    assert after["underline"] == before["underline"] == 0
    assert after["italic"] == before["italic"]
    assert after["pages"] == before["pages"]
    assert set(after["vars"]) <= CORE_VARS and NOPROOF_VAR in after["vars"]


# ---------- Task 25 re-review N1-N3 (folded into Task 26) ----------

def test_clear_marks_drops_registry_when_no_mark_left(eyd, new_doc):
    """N1: the user removed every mark by hand; ClearMarks finds no marked run and drops the stale registry."""
    d = new_doc(["Data dimana diolah oleh peneliti."])
    r = word_at(d, "dimana")
    assert mark(eyd.word, r.Start, r.End) == 1
    assert kinds(d) == ["skip"]
    word_at(d, "dimana").NoProofing = False
    assert d.Content.NoProofing == 0
    assert eyd.word.Run("SK_EYD_ClearMarks") == 0
    assert registry(d) is None


def test_mark_selection_keeps_mark_when_model_refresh_fails(eyd, new_doc):
    """N2: the mark batch is committed before the model refresh; a failed refresh is only logged."""
    d = new_doc(["Data dimana diolah oleh peneliti."])
    check_findings(eyd)
    word_at(d, "dimana diolah").Select()
    eyd.word.Run("SK_ClearLastMessage")
    eyd.word.Run("SK_SetFailPoint", "eyd.mark.recheck")
    assert eyd.word.Run("SK_EYD_MarkSelection", "skip") is True
    assert eyd.word.Run("SK_LastMessage") == ""
    assert word_at(d, "dimana diolah").NoProofing == -1
    assert kinds(d) == ["skip"]
    assert eyd.word.Run("SK_EYD_Busy") is False
    log = (eyd.dir.parent / "log.txt").read_text(encoding="latin-1")
    assert "model not refreshed after a mark" in log


def test_open_batch_refuses_then_stale_batch_self_heals(eyd, new_doc):
    """N3: a batch that is really open refuses a second one (vbObjectError + 625); a leaked one (older
    than 10 s, or its document closed) is closed with a WARN and the action goes on."""
    d = new_doc(["Data dimana diolah oleh peneliti.", "Hasil dimana disimpan."])
    r = word_at(d, "dimana")
    mark(eyd.word, r.Start, r.End)
    assert eyd.word.Run("SK_EYD_LeakBatch", 0) is True
    head = lang("msg.err.command").split("{0}")[0]
    try:
        msg = run(eyd.word, "eyd.clearMarks")                        # handled: msg.err.command, no VBA box
        assert msg.startswith(head) and "eyd.clearMarks" in msg and "already open" in msg, msg
        assert word_at(d, "dimana").NoProofing == -1
    finally:
        assert eyd.word.Run("SK_EYD_LeakBatch", 0, True) is False
    assert eyd.word.Run("SK_EYD_LeakBatch", 60) is True              # leaked a minute ago
    word_at(d, "dimana disimpan").Select()
    assert eyd.word.Run("SK_EYD_MarkSelection", "skip") is True
    assert eyd.word.Run("SK_EYD_LeakBatch", 0, True) is False         # nothing left open
    assert word_at(d, "dimana disimpan").NoProofing == -1
    log = (eyd.dir.parent / "log.txt").read_text(encoding="latin-1")
    assert "a stale batch of marks (eyd.test) was closed" in log
    d2 = new_doc(["Teks lain dimana saja."])
    d2.Activate()
    assert eyd.word.Run("SK_EYD_LeakBatch", 0) is True
    d2.Close(0)                                                      # its document is gone: stale
    d.Activate()
    word_at(d, "Data dimana").Select()
    assert eyd.word.Run("SK_EYD_MarkSelection", "skip") is True
    assert eyd.word.Run("SK_EYD_LeakBatch", 0, True) is False


def test_find_error_resets_find_formatting(eyd, new_doc):
    """N3: a Find error inside FindRuns still clears the formatting search (shared with the user's Find
    dialog) before the error goes on."""
    d = new_doc(["Data dimana diolah oleh peneliti."])
    r = word_at(d, "dimana")
    mark(eyd.word, r.Start, r.End)
    eyd.word.Run("SK_SetFailPoint", "eyd.marks.find")
    msg = run(eyd.word, "eyd.clearMarks")                            # handled: msg.err.command, no VBA box
    assert msg.startswith(lang("msg.err.command").split("{0}")[0]) and "eyd.clearMarks" in msg, msg
    f = eyd.word.Selection.Find
    assert f.Format is False
    assert d.Content.Find.Format is False
    assert word_at(d, "dimana").NoProofing == -1                     # nothing was cleared
    assert eyd.word.Run("SK_EYD_LeakBatch", 0, True) is False         # the batch was closed


# ---------- "Tandai sebagai kutipan data" (Task 32, spec 10.15) ----------

DATA_UNDO = "SkripsiKit: kutipan data"
SLANG = "gak tau sih tapi udah bagus bgt"


def mark_data(word, italic=False, quotes=False):
    return word.Run("SK_EYD_MarkData", italic, quotes)


def body(d, i):
    """Paragraph i without its paragraph mark."""
    r = d.Paragraphs(i).Range
    return d.Range(r.Start, r.End - 1)


def cell_body(t, row, col):
    r = t.Cell(row, col).Range
    r.MoveEnd(1, -1)                                                    # without the end-of-cell mark
    return r


def look(d, i):
    f = d.Paragraphs(i).Range.Font
    return f.Italic, f.Bold, f.Name, f.Size, f.Underline


def test_mark_data_default_changes_no_look(eyd, new_doc):
    """Without the ticks only NoProofing and a registry entry of kind data change; the model entry is skip /
    data at once. eyd.markData (ribbon bEydData) in quiet mode is the form with both ticks off."""
    d = new_doc(["Kalimat pembuka yang biasa.", SLANG, "Kalimat penutup yang biasa."])
    d.Paragraphs(1).Range.Font.Bold = True
    check_findings(eyd)
    text = d.Content.Text
    before = [look(d, i) for i in (1, 2, 3)]
    cursor_in_para(d, 2)
    assert run(eyd.word, "eyd.markData") == ""
    assert d.Content.Text == text and d.Revisions.Count == 0
    assert [look(d, i) for i in (1, 2, 3)] == before
    assert body(d, 2).NoProofing == -1
    assert d.Paragraphs(1).Range.NoProofing == 0 and d.Paragraphs(3).Range.NoProofing == 0
    assert kinds(d) == ["data"] and registry(d)["marks"][0]["t"] == SLANG
    assert eyd.word.Run("SK_EYD_EntryZone", 2) == "skip|data"          # the model entry, no tick needed
    assert eyd.word.Run("SK_EYD_Busy") is False
    assert not [f for f in check_findings(eyd) if f["paraStart"] == d.Paragraphs(2).Range.Start]
    assert eyd.word.Run("SK_EYD_EntryZone", 2) == "skip|data"          # a full check agrees
    d.Range(0, 0).Select()
    assert mark_data(eyd.word) is True                                  # SK_EYD_MarkData: the test entry
    assert body(d, 1).NoProofing == -1 and kinds(d) == ["data", "data"]


def test_mark_data_italic_and_quotes_only_when_ticked(eyd, new_doc):
    d = new_doc(["Kalimat pembuka.", "kata gak tau.", "kata udah tau.", "kata nggak ada."])
    check_findings(eyd)
    cursor_in_para(d, 2)
    assert mark_data(eyd.word, True, False) is True                     # Miringkan only
    assert para_text(d, 2) == "kata gak tau."
    assert body(d, 2).Font.Italic == -1 and body(d, 2).NoProofing == -1
    cursor_in_para(d, 3)
    assert mark_data(eyd.word, False, True) is True                     # Beri tanda petik only
    assert para_text(d, 3) == '"kata udah tau."'
    assert body(d, 3).Font.Italic == 0 and body(d, 3).NoProofing == -1
    word_at(d, "nggak").Select()                                         # a selection: only that text
    assert mark_data(eyd.word, True, True) is True
    assert para_text(d, 4) == 'kata "nggak" ada.'
    assert word_at(d, '"nggak"').Font.Italic == -1 and word_at(d, '"nggak"').NoProofing == -1
    assert word_at(d, "ada.").Font.Italic == 0 and word_at(d, "ada.").NoProofing == 0
    assert para_text(d, 1) == "Kalimat pembuka." and d.Paragraphs(1).Range.Font.Italic == 0
    assert kinds(d) == ["data", "data", "data"]
    assert registry(d)["marks"][1]["t"] == '"kata udah tau."'
    assert eyd.word.Run("SK_EYD_EntryZone", 3) == "skip|data"          # the model followed the inserted quotes
    assert eyd.word.Run("SK_EYD_EntryZone", 1) == "isi|"


def test_mark_data_table_cells(eyd, new_doc):
    """A selection over the table: every cell is one piece (quotes around the cell's text); the text around
    the table is left alone. A collapsed cursor in a cell marks that cell only."""
    d = new_doc(["Kalimat pembuka.", "", "Kalimat penutup."])
    t = d.Tables.Add(d.Paragraphs(2).Range, 2, 2)
    texts = {(1, 1): "gak tau", (1, 2): "udah bagus", (2, 1): "Data dimana", (2, 2): "nggak ada"}
    for (r, c), s in texts.items():
        t.Cell(r, c).Range.Text = s
    check_findings(eyd)
    t.Range.Select()
    assert mark_data(eyd.word, False, True) is True
    for (r, c), s in texts.items():
        assert cell_body(t, r, c).Text == f'"{s}"', (r, c)
        assert cell_body(t, r, c).NoProofing == -1, (r, c)
    assert para_text(d, 1) == "Kalimat pembuka." and d.Paragraphs(1).Range.NoProofing == 0
    last = d.Paragraphs(d.Paragraphs.Count).Range
    assert last.Text.rstrip("\r") == "Kalimat penutup." and last.NoProofing == 0
    assert kinds(d) == ["data"] * 4
    assert not [f for f in check_findings(eyd) if f["teks"] == "dimana"]
    d = new_doc(["Kalimat pembuka.", ""])                               # a table of its own (a table added
    t2 = d.Tables.Add(d.Paragraphs(2).Range, 1, 2)                     # next to t would join it)
    t2.Cell(1, 1).Range.Text = "satu dua"
    t2.Cell(1, 2).Range.Text = "tiga empat"
    c = cell_body(t2, 1, 2)
    d.Range(c.Start + 1, c.Start + 1).Select()
    assert mark_data(eyd.word, False, True) is True
    assert cell_body(t2, 1, 2).Text == '"tiga empat"' and cell_body(t2, 1, 1).Text == "satu dua"
    assert cell_body(t2, 1, 1).NoProofing == 0 and cell_body(t2, 1, 2).NoProofing == -1


def test_mark_data_one_undo_step(eyd, new_doc):
    """Italics, quotes (tracked changes while Track Changes is on) and the marks are one undo record."""
    d = new_doc(["Kalimat pembuka.", SLANG])
    check_findings(eyd)
    text = d.Content.Text
    d.TrackRevisions = True
    try:
        cursor_in_para(d, 2)
        assert mark_data(eyd.word, True, True) is True
        assert para_text(d, 2) == f'"{SLANG}"'
        assert d.Revisions.Count >= 2 and d.TrackRevisions is True       # the quotes and the italics are tracked
        assert body(d, 2).NoProofing == -1 and body(d, 2).Font.Italic == -1
        assert undo_names(eyd.word)[0] == DATA_UNDO
        assert eyd.word.UndoRecord.IsRecordingCustomRecord is False
        d.Undo(1)
        assert d.Content.Text == text and d.Revisions.Count == 0
        assert d.Content.NoProofing == 0 and d.Content.Font.Italic == 0
        assert d.TrackRevisions is True
    finally:
        d.TrackRevisions = False


def test_mark_data_failure_takes_everything_back(eyd, new_doc):
    """A failure after the quotes (fail point inside the marks, or a failed registry save) takes the quotes,
    the italics and the marks back and names eyd.markData."""
    head = lang("msg.err.command").split("{0}")[0]
    for point in ("eyd.mark", "eyd.marks.save"):
        d = new_doc(["Kalimat pembuka.", SLANG])
        text = d.Content.Text
        cursor_in_para(d, 2)
        eyd.word.Run("SK_ClearLastMessage")
        eyd.word.Run("SK_SetFailPoint", point)
        assert mark_data(eyd.word, True, True) is False, point
        msg = eyd.word.Run("SK_LastMessage")
        assert msg.startswith(head) and "eyd.markData" in msg, (point, msg)
        assert d.Content.Text == text, point
        assert d.Content.NoProofing == 0 and d.Content.Font.Italic == 0, point
        assert registry(d) is None, point
        assert eyd.word.UndoRecord.IsRecordingCustomRecord is False, point
        assert eyd.word.Run("SK_EYD_Busy") is False, point
        assert mark_data(eyd.word) is True, point                       # the next mark works
        assert body(d, 2).NoProofing == -1, point


def test_clear_marks_removes_data_marks(eyd, new_doc):
    """"Hapus tanda abaikan" removes kind data too, never the italics or quotes the user asked for."""
    d = new_doc(["Kalimat pembuka yang biasa.", SLANG])
    cursor_in_para(d, 2)
    assert mark_data(eyd.word, True, True) is True
    word_at(d, "pembuka").Select()
    run(eyd.word, "eyd.skipMark")
    assert kinds(d) == ["data", "skip"]
    assert run(eyd.word, "eyd.clearMarks") == lang("msg.eyd.marksCleared").replace("{0}", "2")
    assert d.Content.NoProofing == 0 and registry(d) is None
    assert para_text(d, 2) == f'"{SLANG}"' and body(d, 2).Font.Italic == -1


def test_mark_data_on_protected_doc_shows_message(eyd, new_doc):
    """F41: SK_EYD_MarkData and eyd.markData explain the protection; no NoProofing is set."""
    d = new_doc([SLANG])
    d.Range(0, 0).Select()
    d.Protect(WD_ALLOW_ONLY_COMMENTS)
    try:
        eyd.word.Run("SK_ClearLastMessage")
        assert mark_data(eyd.word) is False
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.markProtected")
        assert run(eyd.word, "eyd.markData") == lang("msg.eyd.markProtected")
        assert d.Content.NoProofing == 0 and registry(d) is None
    finally:
        d.Unprotect()


# ---------- Task 32 review, fix round 1 ----------

def test_mark_data_in_footnote_skips_the_reference_mark(eyd, new_doc):
    """Review minor 1: in a note the opening quote and the italics start after the note's reference mark."""
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Isi badan teks utama.")
    fn = b.note(d.Footnotes, b.find(s, "badan", end=True), SLANG)
    r = fn.Range
    r.Collapse(1)
    r.Select()
    assert mark_data(eyd.word, True, True) is True
    note = d.StoryRanges(2).Paragraphs(1).Range
    text = note.Text.rstrip("\r")
    assert text[0] == "\x02" and text.endswith(f'"{SLANG}"'), repr(text)
    assert text.index('"') > 0
    ref = d.StoryRanges(2).Characters(1)
    assert ref.Text == "\x02" and ref.Font.Italic == 0 and ref.NoProofing == 0
    assert kinds(d) == ["data"]


def test_mark_data_refuses_field_result(eyd, new_doc):
    """Review minor 2: a field result (Word rebuilds it) is never marked or quoted; a short message says why."""
    d = new_doc(["Awal teks biasa.", ""])
    a = d.Paragraphs(2).Range.Start
    f = d.Fields.Add(d.Range(a, a), -1, 'QUOTE "x"', False)
    f.Result.Text = "baris satu\rbaris dua tengah\rbaris tiga"
    text = d.Content.Text
    x = text.index("dua")
    d.Range(x, x).Select()
    eyd.word.Run("SK_ClearLastMessage")
    assert mark_data(eyd.word, False, True) is False
    assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.dataInField")
    assert d.Content.Text == text and d.Content.NoProofing == 0 and registry(d) is None


def test_mark_data_empty_paragraph_says_so(eyd, new_doc):
    """Review minor 5: an empty paragraph is no silent no-op."""
    d = new_doc(["Teks pertama.", "", "Teks ketiga."])
    cursor_in_para(d, 2)
    eyd.word.Run("SK_ClearLastMessage")
    assert mark_data(eyd.word) is False
    assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.dataEmpty")
    assert run(eyd.word, "eyd.markData") == lang("msg.eyd.dataEmpty")
    assert d.Content.NoProofing == 0 and registry(d) is None


def test_mark_data_failure_without_ticks_leaves_no_undo_entry(eyd, new_doc):
    """Review minor 6: marks alone are their own record "SkripsiKit: kutipan data"; a failed batch takes it
    back, so no empty undo entry is left."""
    d = new_doc(["Kalimat pembuka.", SLANG])
    cursor_in_para(d, 2)
    before = undo_names(eyd.word)
    for point in ("eyd.mark", "eyd.marks.save"):
        eyd.word.Run("SK_SetFailPoint", point)
        assert mark_data(eyd.word) is False, point
        assert undo_names(eyd.word) == before, point
        assert d.Content.NoProofing == 0 and registry(d) is None, point
    assert mark_data(eyd.word) is True
    assert undo_names(eyd.word)[0] == DATA_UNDO


def test_mark_data_table_cells_under_track_changes(eyd, new_doc):
    """Review minor 13: quotes per cell are tracked insertions; the marks are no revision; one undo step."""
    d = new_doc(["Kalimat pembuka.", ""])
    t = d.Tables.Add(d.Paragraphs(2).Range, 1, 2)
    t.Cell(1, 1).Range.Text = "gak tau"
    t.Cell(1, 2).Range.Text = "udah bagus"
    text = d.Content.Text
    d.TrackRevisions = True
    try:
        t.Range.Select()
        assert mark_data(eyd.word, False, True) is True
        assert cell_body(t, 1, 1).Text == '"gak tau"' and cell_body(t, 1, 2).Text == '"udah bagus"'
        assert d.Revisions.Count == 4 and all(d.Revisions(i).Type == 1 for i in range(1, 5))   # insertions
        assert cell_body(t, 1, 1).NoProofing == -1 and cell_body(t, 1, 2).NoProofing == -1
        d.Undo(1)
        assert d.Content.Text == text and d.Revisions.Count == 0 and d.Content.NoProofing == 0
        assert d.TrackRevisions is True
    finally:
        d.TrackRevisions = False


def test_mark_selection_no_longer_takes_data():
    """Review minor 9: eyd.markData is SK_EYD_MarkData only; SK_EYD_MarkSelection serves "skip"."""
    src = (ROOT / "src" / "vba" / "modEydLex.bas").read_text(encoding="ascii")
    body = src[src.index("Public Function SK_EYD_MarkSelection("):]
    body = body[:body.index("End Function")]
    assert 'If kind <> "skip" Then Exit Function' in body and '"data"' not in body
