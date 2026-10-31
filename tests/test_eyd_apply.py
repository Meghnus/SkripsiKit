"""Task 24: Terapkan, Abaikan / Abaikan semua, kamus saya, rule off / on and "Terapkan semua yang aman".

Findings come from the full-document check (SK_EYD_CheckDoc, Task 23); the edits go through
SK_EYD_Apply / SK_EYD_ApplySafe. Apply-safe fixtures take their A findings from KD-01 forms (dimana,
diantara, kedepan), which are A without KBBI (F30).
"""
import json

from conftest import ROOT, run
from eyd_util import DocBuilder, eyd_setting

WD_ALLOW_ONLY_COMMENTS = 1
EYD_AUTHOR = "SkripsiKit EYD"
REPEAT = "Sumber: data dimana diolah"
THREE = ["Data dimana diolah.", "Nilai diantara keduanya.", "Rencana kedepan disusun."]
THREE_FIXED = ["Data di mana diolah.", "Nilai di antara keduanya.", "Rencana ke depan disusun."]


def lang(key, ui="id"):
    return json.loads((ROOT / "profiles" / "lang" / f"{ui}.json").read_text(encoding="utf-8"))[key]


def check(eyd):
    return eyd.doc_check()["findings"]


def of_rule(findings, rule):
    return [f for f in findings if f["aturan"] == rule]


def with_text(findings, teks, rule=None):
    hits = [f for f in findings if f["teks"] == teks and (rule is None or f["aturan"] == rule)]
    assert hits, (teks, findings)
    return hits


def apply(word, fid, k=0):
    return word.Run("SK_EYD_Apply", fid, k)


def apply_safe(word, tracked=False):
    return word.Run("SK_EYD_ApplySafe", tracked)


def safe_list(word):
    return json.loads(word.Run("SK_EYD_SafeList"))


def model_finding(word, fid):
    return json.loads(word.Run("SK_EYD_FindingJson", fid))


def paras(doc):
    return [doc.Paragraphs(i).Range.Text.rstrip("\r") for i in range(1, doc.Paragraphs.Count + 1)]


def setting(word, name):
    return json.loads(word.Run("SK_EYD_Setting", name))


def build(new_doc, texts):
    d = new_doc()
    b = DocBuilder(d)
    starts = [b.para(t) for t in texts]
    return d, b, starts


def ignore_var(doc):
    for v in doc.Variables:
        if v.Name == "SkripsiKit.EYD.Ignore":
            return json.loads(v.Value)
    return None


# ---------- Terapkan ----------

def test_apply_replaces_and_keeps_formatting(eyd, new_doc):
    d, b, (s,) = build(new_doc, ["Hasil resiko tinggi sekali."])
    b.word_range(s, "resiko").Bold = True
    f = with_text(check(eyd), "resiko")[0]
    assert f["saran"][0] == "risiko"
    assert apply(eyd.word, f["id"]) is True
    assert paras(d) == ["Hasil risiko tinggi sekali."]
    assert b.word_range(s, "risiko").Bold == -1                     # bold kept on the whole word
    assert b.word_range(s, "Hasil").Bold == 0 and b.word_range(s, "tinggi").Bold == 0
    assert model_finding(eyd.word, f["id"]) is None                 # applied: it left the model


def test_apply_deletes_for_empty_suggestion(eyd, new_doc):
    """TD-01 hand-off (Task 13): saran [""] deletes the span; "" is never inserted as text."""
    d, b, _ = build(new_doc, ["Kegiatan ini meliputi: persiapan, pelaksanaan, dan evaluasi."])
    f = of_rule(check(eyd), "TD-01")[0]
    assert f["teks"] == ":" and f["saran"] == [""]
    assert apply(eyd.word, f["id"]) is True
    assert paras(d) == ["Kegiatan ini meliputi persiapan, pelaksanaan, dan evaluasi."]


def test_apply_is_one_undo_step(eyd, new_doc):
    d, b, _ = build(new_doc, ["Data dimana diolah.", "Hasil resiko tinggi."])
    before = d.Content.Text
    fs = check(eyd)
    kd = with_text(fs, "dimana", "KD-01")[0]
    assert apply(eyd.word, kd["id"]) is True                        # a pure insertion (minimal span)
    assert paras(d)[0] == "Data di mana diolah."
    d.Undo(1)
    assert d.Content.Text == before
    lx = with_text(check(eyd), "resiko")[0]
    assert apply(eyd.word, lx["id"]) is True
    d.Undo(1)
    assert d.Content.Text == before


def test_apply_under_track_changes_is_one_tracked_replacement(eyd, new_doc):
    d, b, _ = build(new_doc, ["Hasil resiko tinggi sekali."])
    f = with_text(check(eyd), "resiko")[0]
    d.TrackRevisions = True
    try:
        assert apply(eyd.word, f["id"]) is True
        revs = [d.Revisions(i) for i in range(1, d.Revisions.Count + 1)]
        assert len(revs) in (1, 2), [r.Range.Text for r in revs]    # minimal span: "e" -> "i"
        assert {r.Range.Text for r in revs} <= {"e", "i"}
        assert all(r.Author != EYD_AUTHOR for r in revs)            # the user's own identity
        assert d.TrackRevisions is True
    finally:
        d.TrackRevisions = False


def test_apply_changes_only_selected_repeated_line(eyd, new_doc):
    d, b, starts = build(new_doc, [REPEAT] * 3)
    fs = sorted(of_rule(check(eyd), "KD-01"), key=lambda f: f["paraStart"])
    assert [f["paraStart"] for f in fs] == starts
    assert apply(eyd.word, fs[1]["id"]) is True
    fixed = "Sumber: data di mana diolah"
    assert paras(d) == [REPEAT, fixed, REPEAT]
    assert apply(eyd.word, fs[2]["id"]) is True                     # the model moved the later paragraph
    assert paras(d) == [REPEAT, fixed, fixed]
    assert apply(eyd.word, fs[0]["id"]) is True
    assert paras(d) == [fixed] * 3


def test_apply_drops_finding_when_text_changed(eyd, new_doc):
    d, b, (s,) = build(new_doc, ["Hasil resiko tinggi."])
    f = with_text(check(eyd), "resiko")[0]
    o = b.find(s, "resiko") + 5
    d.Range(o, o + 1).Text = "a"                                    # "resika", no re-check
    assert apply(eyd.word, f["id"]) is False
    assert paras(d) == ["Hasil resika tinggi."]
    assert model_finding(eyd.word, f["id"]) is None


def test_apply_refuses_stale_entry_with_equal_teks(eyd, new_doc):
    """Final review I1: an edit before a finding leaves its old place holding an equal teks by chance (the
    later "dimana" moved onto it). The entry no longer describes its paragraph, so Terapkan refuses ("stale")
    and apply-safe lists and changes nothing; the text check alone would have let both through."""
    text = "Ini dimana kami tahu dimana itu."
    d, b, (s,) = build(new_doc, [text])
    kd = sorted(with_text(check(eyd), "dimana", "KD-01"), key=lambda f: f["mulai"])
    first, second = s + text.index("dimana"), s + text.index("dimana", text.index("dimana") + 1)
    assert [f["mulai"] for f in kd] == [first, second]
    cut = second - first
    d.Range(s, s + cut).Delete()                                    # no re-check: the model is stale
    assert d.Range(first, first + len("dimana")).Text == "dimana"   # the old place reads "dimana" again
    after = d.Content.Text
    assert safe_list(eyd.word) == []
    assert apply_safe(eyd.word) == 0
    assert apply(eyd.word, kd[0]["id"]) is False
    assert eyd.word.Run("SK_EYD_LastRefusal") == "stale"
    assert d.Content.Text == after
    assert model_finding(eyd.word, kd[0]["id"]) is None             # dropped, as any refused finding


def test_safe_count_is_approximate_list_and_apply_are_not(eyd, new_doc):
    """Controller ruling (panel refill cost): the "Terapkan semua yang aman (n)" count reads no freshness, so a
    stale paragraph may be counted; the confirm list (and so the C1 id comparison) and the apply exclude it.
    A fresh paragraph is counted, listed and applied alike."""
    text = "Ini dimana kami tahu dimana itu."
    d, b, (s0, s1) = build(new_doc, ["Rencana kedepan disusun.", text])   # the stale one last: nothing moves
    check(eyd)                                                              # the fresh one
    n = eyd.word.Run("SK_EYD_SafeCount")
    assert n >= 3 and len(safe_list(eyd.word)) == n
    first = text.index("dimana")
    cut = text.index("dimana", first + 1) - first
    d.Range(s1, s1 + cut).Delete()                                 # no re-check: paragraph 2 is stale
    assert d.Range(s1 + first, s1 + first + 6).Text == "dimana"    # an equal teks at the old place
    assert eyd.word.Run("SK_EYD_SafeCount") == n                   # approximate: still counted
    lst = safe_list(eyd.word)
    assert [x["teks"] for x in lst] == ["kedepan"]                 # the list holds the fresh one only
    stale = paras(d)[1]
    assert apply_safe(eyd.word) == 1
    assert paras(d) == ["Rencana ke depan disusun.", stale]        # the stale paragraph is untouched


def test_apply_refuses_range_with_field(eyd, new_doc):
    d, b, (s,) = build(new_doc, ["Data dimana diolah."])
    f = with_text(check(eyd), "dimana", "KD-01")[0]
    o = b.find(s, "dimana") + 2
    d.Fields.Add(d.Range(o, o), -1, 'QUOTE "x"', False)             # inside the finding's span
    text, nf = d.Content.Text, d.Fields.Count
    assert apply(eyd.word, f["id"]) is False
    assert (d.Content.Text, d.Fields.Count) == (text, nf)
    assert model_finding(eyd.word, f["id"]) is None


def test_apply_on_protected_doc_shows_message(eyd, new_doc):
    d, b, _ = build(new_doc, ["Hasil resiko tinggi."])
    f = with_text(check(eyd), "resiko")[0]
    d.Protect(WD_ALLOW_ONLY_COMMENTS)
    try:
        eyd.word.Run("SK_ClearLastMessage")
        assert apply(eyd.word, f["id"]) is False
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.applyProtected")
    finally:
        d.Unprotect()
    assert paras(d) == ["Hasil resiko tinggi."]
    assert model_finding(eyd.word, f["id"]) is not None             # nothing was verified or dropped


def test_selection_after_apply_stays_at_changed_text(eyd, new_doc):
    d, b, (s,) = build(new_doc, ["Hasil resiko tinggi"])
    f = with_text(check(eyd), "resiko")[0]
    d.Range(0, 0).Select()
    assert apply(eyd.word, f["id"]) is True
    end = b.find(s, "risiko", end=True)
    sel = eyd.word.Selection
    assert (sel.Start, sel.End) == (end, end)


def test_busy_flag_cleared_after_failure(eyd, new_doc):
    d, b, _ = build(new_doc, ["Hasil resiko tinggi.", "Data dimana diolah."])
    before = d.Content.Text
    fs = check(eyd)
    lx = with_text(fs, "resiko")[0]
    eyd.word.Run("SK_SetFailPoint", "eyd.apply")
    assert apply(eyd.word, lx["id"]) is False
    assert eyd.word.Run("SK_EYD_Busy") is False
    assert d.Content.Text == before
    eyd.word.Run("SK_SetFailPoint", "eyd.applysafe")
    assert apply_safe(eyd.word) == -1
    assert eyd.word.Run("SK_EYD_Busy") is False
    assert d.Content.Text == before
    eyd.word.Run("SK_EYD_SetBusy", True)                            # R3: refused while busy
    try:
        assert apply(eyd.word, with_text(fs, "dimana", "KD-01")[0]["id"]) is False
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.busy")
        assert apply_safe(eyd.word) == -1
    finally:
        eyd.word.Run("SK_EYD_SetBusy", False)
    assert d.Content.Text == before
    assert apply(eyd.word, with_text(fs, "dimana", "KD-01")[0]["id"]) is True


# ---------- Terapkan semua yang aman ----------

def test_apply_safe_skips_B_and_zones(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    b.para("BAB I PENDAHULUAN", -2)
    plain = b.para("Data dimana diolah oleh peneliti.")
    mixed = b.para("Nilai dimana disimpan oleh peneliti.")
    a = b.find(mixed, "dimana")
    b.rng(a, a + 2).Bold = True                                     # mixed runs: A lowered to B
    b.para("Informan berkata gak tau dimana tempatnya.", "SK Kutipan")
    b.para("DAFTAR PUSTAKA", -2)
    b.para("Ali, A. (2020). Analisa data dimana hasil diolah. Jakarta: Ilmu.")
    fs = check(eyd)
    kd = of_rule(fs, "KD-01")
    assert [(f["paraStart"], f["kategori"]) for f in kd] == [(plain, "A"), (mixed, "B")]
    lst = safe_list(eyd.word)
    a_ids = {f["id"] for f in fs if f["kategori"] == "A"}
    assert {x["id"] for x in lst} <= a_ids
    assert [x["teks"] for x in lst if x["aturan"] == "KD-01"] == ["dimana"]
    before = paras(d)
    assert apply_safe(eyd.word) == len(lst)
    after = paras(d)
    assert after[1] == "Data di mana diolah oleh peneliti."
    assert after[2:] == before[2:]                                  # B, quote and bibliography unchanged


def test_safe_list_excludes_mixed_format(eyd, new_doc):
    d, b, (s,) = build(new_doc, ["Data dimana diolah dan dimana disimpan."])
    a = b.find(s, "dimana")
    b.rng(a, a + 2).Bold = True
    check(eyd)
    lst = [x for x in safe_list(eyd.word) if x["teks"] == "dimana"]
    second = b.find(s, "dan dimana") + len("dan ")
    assert [(x["mulai"], x["saran"]) for x in lst] == [(second, "di mana")]


def test_apply_safe_runs_end_to_start(eyd, new_doc):
    text = "Data dimana diolah untuk rencana kedepan sekolah."
    d, b, _ = build(new_doc, [text])
    check(eyd)
    lst = safe_list(eyd.word)
    assert [x["teks"] for x in lst] == ["kedepan", "dimana"]        # end to start
    assert apply_safe(eyd.word) == 2
    assert paras(d) == ["Data di mana diolah untuk rencana ke depan sekolah."]
    d.Undo(1)                                                       # one undo record
    assert paras(d) == [text]


def test_apply_safe_reverifies_each_range(eyd, new_doc):
    d, b, starts = build(new_doc, THREE)
    check(eyd)
    assert len(safe_list(eyd.word)) == 3
    o = b.find(starts[2], "kedepan")
    d.Range(o, o + len("kedepan")).Text = "ke depan"                # the last one: the others do not move
    assert apply_safe(eyd.word) == 2
    assert paras(d) == THREE_FIXED


def test_apply_safe_blocked_when_protected(eyd, new_doc):
    d, b, _ = build(new_doc, THREE)
    check(eyd)
    before = d.Content.Text
    d.Protect(WD_ALLOW_ONLY_COMMENTS)
    try:
        assert apply_safe(eyd.word) == -1
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.batchProtected")
    finally:
        d.Unprotect()
    assert d.Content.Text == before


def test_apply_safe_blocked_when_coauthoring(eyd, new_doc):
    d, b, _ = build(new_doc, THREE)
    check(eyd)
    before = d.Content.Text
    eyd.word.Run("SK_EYD_SetFakeCoauthors", 2)
    try:
        assert apply_safe(eyd.word) == -1
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.batchCoauthor")
    finally:
        eyd.word.Run("SK_EYD_SetFakeCoauthors", -1)
    assert d.Content.Text == before


def test_apply_safe_blocked_on_word2007(eyd, new_doc):
    d, b, _ = build(new_doc, THREE)
    fs = check(eyd)
    before = d.Content.Text
    eyd.word.Run("SK_EYD_SetFakeVersion", 12)
    try:
        assert apply_safe(eyd.word) == -1
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.batch2007")
        assert d.Content.Text == before
        assert apply(eyd.word, with_text(fs, "dimana", "KD-01")[0]["id"]) is True   # single Terapkan still works
        assert paras(d)[0] == THREE_FIXED[0]
    finally:
        eyd.word.Run("SK_EYD_SetFakeVersion", 0)


def test_apply_safe_under_track_changes_asks_with_count(eyd, new_doc):
    d, b, _ = build(new_doc, THREE)
    check(eyd)
    before = d.Content.Text
    d.TrackRevisions = True
    try:
        eyd.word.Run("SK_ClearLastAsk")
        eyd.word.Run("SK_SetTestAnswer", False)
        assert apply_safe(eyd.word) == -1
        ask = eyd.word.Run("SK_LastAsk")
        assert ask == lang("msg.eyd.batchTracked").replace("{0}", "3")
        assert d.Revisions.Count == 0 and d.Content.Text == before
        eyd.word.Run("SK_SetTestAnswer", True)
        assert apply_safe(eyd.word) == 3
        assert d.Revisions.Count >= 3
        assert all(d.Revisions(i).Author != EYD_AUTHOR for i in range(1, d.Revisions.Count + 1))
        d.Revisions.AcceptAll()
        assert paras(d) == THREE_FIXED
    finally:
        d.TrackRevisions = False


def _local_user_info(word):
    """Options.UseLocalUserInfo (read only; Word 2013+), False when Word has no such option."""
    try:
        return bool(word.Options.UseLocalUserInfo)
    except Exception:
        return False


def test_apply_safe_as_tracked_author_and_username_restored(eyd, new_doc):
    """Controller ruling: UserName is set and restored; the author is best effort (a signed-in Office 2013+
    writes its account name unless "always use these values" is on), so it is asserted only where Word
    honours UserName."""
    orig = eyd.word.UserName
    try:
        with eyd_setting(eyd, "pendingUserName", '""'):
            d, b, _ = build(new_doc, THREE)
            check(eyd)
            before = d.Content.Text
            assert apply_safe(eyd.word, True) == 3
            authors = [d.Revisions(i).Author for i in range(1, d.Revisions.Count + 1)]
            assert len(authors) >= 3                                # tracked
            assert d.TrackRevisions is False                        # restored
            assert eyd.word.UserName == orig
            assert setting(eyd.word, "pendingUserName") == ""
            if EYD_AUTHOR in authors or _local_user_info(eyd.word):
                assert all(a == EYD_AUTHOR for a in authors), authors
            else:
                print("author not checked: a signed-in Office writes the account name %r, not UserName"
                      % authors[0])                                 # shown with pytest -rP
            d.Undo(1)                                               # one undo record
            assert d.Content.Text == before and d.Revisions.Count == 0
            # second case: a failure inside the run
            d2, b2, _ = build(new_doc, THREE)
            check(eyd)
            before = d2.Content.Text
            eyd.word.Run("SK_SetFailPoint", "eyd.applysafe")
            assert apply_safe(eyd.word, True) == -1
            assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.batchFailed").replace("{0}", "0")
            assert d2.Content.Text == before and d2.Revisions.Count == 0
            assert d2.TrackRevisions is False
            assert eyd.word.UserName == orig
            assert setting(eyd.word, "pendingUserName") == ""
    finally:
        if eyd.word.UserName != orig:
            eyd.word.UserName = orig


def test_apply_safe_failure_rolls_back(eyd, new_doc):
    orig = eyd.word.UserName
    try:
        with eyd_setting(eyd, "pendingUserName", '""'):
            d, b, _ = build(new_doc, THREE + ["Hasil dimana disimpan."])
            check(eyd)
            assert len(safe_list(eyd.word)) == 4
            before, revs = d.Content.Text, d.Revisions.Count
            eyd.word.Run("SK_SetFailPoint", "eyd.applysafe.after2")
            assert apply_safe(eyd.word, True) == -1
            assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.batchFailed").replace("{0}", "2")
            assert d.Content.Text == before
            assert d.Revisions.Count == revs
            assert eyd.word.UserName == orig and d.TrackRevisions is False
            assert setting(eyd.word, "pendingUserName") == ""
            assert eyd.word.Run("SK_EYD_Busy") is False
            assert len(safe_list(eyd.word)) == 4                    # the model was rebuilt after the undo
    finally:
        if eyd.word.UserName != orig:
            eyd.word.UserName = orig


def test_apply_safe_refused_without_undo_record(eyd, new_doc):
    """Review M3: no undo record means no run (a later failure could not be reverted in one step)."""
    d, b, _ = build(new_doc, THREE)
    check(eyd)
    before = d.Content.Text
    eyd.word.Run("SK_EYD_SetFakeNoUndo", True)
    try:
        assert apply_safe(eyd.word) == -1
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.batchFailed").replace("{0}", "0")
        assert eyd.word.UndoRecord.IsRecordingCustomRecord is False      # N1: no real record left open
    finally:
        eyd.word.Run("SK_EYD_SetFakeNoUndo", False)
    assert d.Content.Text == before and eyd.word.Run("SK_EYD_Busy") is False


def test_apply_safe_empty_list_asks_nothing(eyd, new_doc):
    """Review M2: Track Changes on and nothing safe to apply: 0, no question."""
    d, b, _ = build(new_doc, ["Kalimat ini sudah baik dan benar."])
    check(eyd)
    assert safe_list(eyd.word) == []
    d.TrackRevisions = True
    try:
        eyd.word.Run("SK_ClearLastAsk")
        assert apply_safe(eyd.word) == 0
        assert eyd.word.Run("SK_LastAsk") == ""
    finally:
        d.TrackRevisions = False


def test_eyd_init_restores_pending_user_name(eyd, new_doc):
    orig = eyd.word.UserName
    try:
        with eyd_setting(eyd, "pendingUserName", json.dumps(orig)):
            eyd.word.UserName = "Pengguna Sementara"
            eyd.word.Run("EydInit")
            assert eyd.word.UserName == orig
            assert setting(eyd.word, "pendingUserName") == ""
    finally:
        if eyd.word.UserName != orig:
            eyd.word.UserName = orig


# ---------- the Terapkan guards (review M4) ----------

def test_insertion_after_absent_gap_is_refused(eyd, new_doc):
    """A pure insertion at a seg start after hidden or deleted text (absent from the engine text) is refused;
    the same insertion after visible text is made."""
    for gap in ("hidden", "deleted", None):
        d = new_doc()
        b = DocBuilder(d)
        s = b.para("Kata AB" + ("ZZZ" if gap else "") + "CD ini.")
        z = b.find(s, "AB") + 2
        if gap == "hidden":
            d.Range(z, z + 3).Font.Hidden = True
        elif gap == "deleted":
            d.TrackRevisions = True
            d.Range(z, z + 3).Delete()
            d.TrackRevisions = False
        check(eyd)
        item = [p for p in json.loads(eyd.word.Run("SK_EYD_Paras")) if p["start"] == s][0]
        assert item["text"] == "Kata ABCD ini.", (gap, item["text"])
        off = item["text"].index("CD")
        fid = eyd.word.Run("SK_EYD_TestFinding", s, off, 2, " CD")      # insert " " before "CD"
        assert fid
        before = d.Content.Text
        if gap:
            assert apply(eyd.word, fid) is False, gap
            assert eyd.word.Run("SK_EYD_LastRefusal") == "insert", gap
            assert d.Content.Text == before, gap
        else:
            assert apply(eyd.word, fid) is True
            assert paras(d) == ["Kata AB CD ini."]


def _guard_doc(new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Awal teks biasa sebelum bagian uji di sini.")
    return d, b, s


def test_range_with_field_content_control_or_equation_is_refused(eyd, new_doc):
    """The text check passes (teks is the range's own text); the field / content control / OMath guard refuses."""
    for kind in ("field", "cc", "omath"):
        d, b, s = _guard_doc(new_doc)
        a = b.find(s, "bagian")
        lo, hi, end = b.find(s, "sebelum"), b.find(s, "uji", end=True), d.Content.End
        if kind == "field":
            d.Fields.Add(d.Range(a, a), -1, 'QUOTE "x"', False)
        elif kind == "cc":
            d.ContentControls.Add(1, d.Range(a, a + len("bagian")))    # wdContentControlText
        else:
            r = d.Range(a, a + len("bagian"))
            r.Text = "x+y"
            d.OMaths.Add(r)
        check(eyd)
        hi += d.Content.End - end                                       # the construct's own positions
        fid = eyd.word.Run("SK_EYD_TestSpan", lo, hi, "pengganti")
        text, nf = d.Content.Text, d.Fields.Count
        assert apply(eyd.word, fid) is False, kind
        assert eyd.word.Run("SK_EYD_LastRefusal") == "range", kind
        assert (d.Content.Text, d.Fields.Count) == (text, nf), kind


def test_edit_inside_field_result_is_refused(eyd, new_doc):
    """Review N2 (Task 25): the middle paragraph of a multi-paragraph field result holds no field of its
    own (Fields.Count 0, Task 22), so only the field-result guard can refuse a span there."""
    d, b, s = _guard_doc(new_doc)
    a = b.find(s, "bagian")
    f = d.Fields.Add(d.Range(a, a), -1, 'QUOTE "x"', False)
    f.Result.Text = "baris satu\rbaris dua tengah\rbaris tiga"
    check(eyd)
    mid = d.Paragraphs(2).Range
    x = mid.Start + mid.Text.index("dua")
    assert d.Range(x, x + 3).Fields.Count == 0                         # the range guard cannot see it
    assert d.Range(x, x).Information(45)                               # wdInFieldResult
    fid = eyd.word.Run("SK_EYD_TestSpan", x, x + 3, "DUA")
    text = d.Content.Text
    assert apply(eyd.word, fid) is False
    assert eyd.word.Run("SK_EYD_LastRefusal") == "fieldResult"
    assert d.Content.Text == text
    plain = b.find(s, "teks") - s                                      # control: plain text is applied (a real
    fid = eyd.word.Run("SK_EYD_TestFinding", s, plain, 4, "Teks")     # entry: final review I1 wants it fresh)
    assert apply(eyd.word, fid) is True
    assert "Awal Teks biasa" in d.Content.Text


# ---------- Abaikan, kamus saya, rules ----------

def test_ignore_one_survives_save_reopen(eyd, new_doc, tmp_path):
    d, b, starts = build(new_doc, ["Data dimana diolah.", "Hasil dimana disimpan."])
    kd = sorted(of_rule(check(eyd), "KD-01"), key=lambda f: f["paraStart"])
    assert eyd.word.Run("SK_EYD_Ignore", kd[0]["id"], False) is True
    assert model_finding(eyd.word, kd[0]["id"]) is None
    assert model_finding(eyd.word, kd[1]["id"]) is not None
    assert ignore_var(d) == {"v": 1, "one": [{"r": "KD-01", "t": "dimana", "c": "Data | diolah."}], "all": []}
    path = tmp_path / "abaikan.docx"
    d.SaveAs2(str(path), 16)
    d.Close(0)
    d = eyd.word.Documents.Open(str(path))
    try:
        d.Activate()
        kd = of_rule(check(eyd), "KD-01")
        assert [f["paraStart"] for f in kd] == [starts[1]]
    finally:
        d.Close(0)


def test_ignore_all_hides_every_occurrence(eyd, new_doc):
    d, b, _ = build(new_doc, ["Data dimana diolah.", "Hasil dimana disimpan.", "Nilai diantara keduanya.",
                              "Kami tahu Dimana letaknya."])
    kd = of_rule(check(eyd), "KD-01")
    dimana = [f for f in kd if f["teks"].lower() == "dimana"]
    assert len(dimana) == 3
    assert eyd.word.Run("SK_EYD_Ignore", dimana[0]["id"], True) is True
    assert all(model_finding(eyd.word, f["id"]) is None for f in dimana)
    assert ignore_var(d) == {"v": 1, "one": [], "all": [{"r": "KD-01", "t": "dimana"}]}
    kd = of_rule(check(eyd), "KD-01")
    assert [f["teks"] for f in kd] == ["diantara"]


def test_add_to_dict_and_disable_rule_persist(eyd, new_doc):
    d, b, _ = build(new_doc, ["Hasil resiko tinggi.", "Data dimana diolah."])
    fs = check(eyd)
    lx = with_text(fs, "resiko")[0]
    eyd.word.Run("SK_EYD_AddToDict", lx["id"])
    assert "resiko" in (eyd.dir / "kamus-saya.tsv").read_text(encoding="utf-8").split()
    assert model_finding(eyd.word, lx["id"]) is None
    eyd.reload()
    assert not [f for f in check(eyd) if f["teks"] == "resiko"]
    with eyd_setting(eyd, "disabledRules", "[]"):
        kd = with_text(check(eyd), "dimana", "KD-01")[0]
        eyd.word.Run("SK_EYD_DisableRule", "KD-01")
        assert setting(eyd.word, "disabledRules") == ["KD-01"]
        assert model_finding(eyd.word, kd["id"]) is None
        eyd.word.Run("SK_EYD_DisableRule", "kd-01")                 # once only
        eyd.word.Run("SK_ReloadSettings")
        assert setting(eyd.word, "disabledRules") == ["KD-01"]
        assert not of_rule(check(eyd), "KD-01")


def test_enable_rules_asks_and_clears(eyd, new_doc):
    second = lang("msg.eyd.enableRulesDefaultOff").split("{0}")[0]
    with eyd_setting(eyd, "disabledRules", '["SP-04"]'):
        eyd.word.Run("SK_SetTestAnswer", False)
        run(eyd.word, "eyd.enableRules")
        ask = eyd.word.Run("SK_LastAsk")
        assert "SP-04" in ask
        assert setting(eyd.word, "disabledRules") == ["SP-04"]      # No: unchanged
        eyd.word.Run("SK_SetTestAnswer", True)
        run(eyd.word, "eyd.enableRules")
        assert setting(eyd.word, "disabledRules") == []
        assert run(eyd.word, "eyd.enableRules") == lang("msg.eyd.nothingToEnable")
    doc = json.loads((eyd.dir / "rules.json").read_text(encoding="utf-8"))
    for r in doc["rules"]:
        if r["id"] == "KD-02":
            r["defaultOff"] = True
    (eyd.dir / "rules.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    eyd.reload()
    with eyd_setting(eyd, "disabledRules", '["SP-04"]'), eyd_setting(eyd, "enabledRules", "[]"):
        eyd.word.Run("SK_ClearLastAsk")
        run(eyd.word, "eyd.enableRules")
        ask = eyd.word.Run("SK_LastAsk")
        assert "SP-04" in ask and (second + "KD-02") in ask         # one question, the second line
        assert setting(eyd.word, "disabledRules") == []
        assert setting(eyd.word, "enabledRules") == ["KD-02"]
        assert run(eyd.word, "eyd.enableRules") == lang("msg.eyd.nothingToEnable")


def test_ignore_refuses_stale_finding_and_reports_write_failure(eyd, new_doc):
    """Review M6: a stale finding is dropped, never ignored; a failed DocVar write shows msg.eyd.ignoreFailed."""
    d, b, (s0, s1) = build(new_doc, ["Data dimana diolah.", "Hasil dimana disimpan."])
    kd = sorted(of_rule(check(eyd), "KD-01"), key=lambda f: f["paraStart"])
    o = b.find(s0, "dimana")
    d.Range(o, o + 1).Text = "D"                                       # "Dimana": the finding is stale
    assert eyd.word.Run("SK_EYD_Ignore", kd[0]["id"], False) is False
    assert ignore_var(d) is None and model_finding(eyd.word, kd[0]["id"]) is None
    eyd.word.Run("SK_SetFailPoint", "eyd.ignore.write")
    assert eyd.word.Run("SK_EYD_Ignore", kd[1]["id"], False) is False
    assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.ignoreFailed")
    assert ignore_var(d) is None and model_finding(eyd.word, kd[1]["id"]) is not None
    assert eyd.word.Run("SK_EYD_Busy") is False


def test_add_to_dict_only_for_word_rules_and_reports_failure(eyd, new_doc):
    """Review M5: kamus saya takes only a word-rule finding; a failed write shows msg.eyd.saveFailed."""
    d, b, _ = build(new_doc, ["Data dimana diolah.", "Hasil resiko tinggi."])
    fs = check(eyd)
    kd = with_text(fs, "dimana", "KD-01")[0]
    eyd.word.Run("SK_EYD_AddToDict", kd["id"])
    kamus = eyd.dir / "kamus-saya.tsv"
    assert not kamus.exists() and model_finding(eyd.word, kd["id"]) is not None
    lx = with_text(fs, "resiko")[0]
    eyd.word.Run("SK_SetFailPoint", "eyd.save")
    eyd.word.Run("SK_EYD_AddToDict", lx["id"])
    assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.saveFailed")
    assert not kamus.exists() and model_finding(eyd.word, lx["id"]) is not None
    with eyd_setting(eyd, "disabledRules", "[]"):
        eyd.word.Run("SK_SetFailPoint", "eyd.save")
        eyd.word.Run("SK_ClearLastMessage")
        eyd.word.Run("SK_EYD_DisableRule", "KD-01")
        assert eyd.word.Run("SK_LastMessage") == lang("msg.eyd.saveFailed")
        assert setting(eyd.word, "disabledRules") == []
