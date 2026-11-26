Attribute VB_Name = "modEydApply"
Option Explicit

' EYD checker, the actions that change a document or the user's lists (Task 24): Terapkan
' (SK_EYD_Apply), the bulk applies "Terapkan semua yang aman" (SK_EYD_SafeList, SK_EYD_ApplySafe) and
' "Terapkan yang dipilih" (SK_EYD_PickedList, SK_EYD_ApplyPicked, the panel's ticked A and B findings,
' one pipeline: ApplyBulk / SafeFindings), Abaikan / Abaikan semua (SK_EYD_Ignore, DocVar
' SkripsiKit.EYD.Ignore), kamus saya (SK_EYD_AddToDict), rule off / on
' (SK_EYD_DisableRule, eyd.enableRules). The findings model, the check and the model upkeep after an
' edit (EydUpdateModel) live in modEyd. Every edit re-verifies its finding first (EydResolve, one seg, no
' placeholder, no field / content control / OMath, no field-result edge) and replaces only the part of
' teks that differs from the suggestion. gEydBusy (modEyd) is set while any of them works (R3).
' Task 25: Abaikan / Abaikan semua also set NoProofing on the ignored range when its text is an
' EydLexWanted word (MarkIgnored, modEydLex marks).

Private Const IGNORE_VAR As String = "SkripsiKit.EYD.Ignore"
Private Const IGNORE_CTX As Long = 20         ' Abaikan: chars of context kept left and right of the finding
Private Const USER_EYD As String = "SkripsiKit EYD"   ' author of the revisions of a tracked apply-safe
Private Const UNDO_NAME As String = "perbaikan EYD"   ' Word shows "SkripsiKit: perbaikan EYD"
Private Const WD_IN_FIELD_RESULT As Long = 45
Private Const OBJ_CHAR As Long = &HFFFC&      ' engine-text placeholder of a skipped construct
Private Const SAFE_PASSES As Long = 3         ' apply-safe: passes for findings that overlapped an applied one

Private mFakeVer As Long        ' test hook: Word version for ApplySafeAllowed (0 = Application.Version)
Private mFakeCoauth As Long     ' test hook: co-authors for ApplySafeAllowed (used when mFakeCoauthOn)
Private mFakeCoauthOn As Boolean
Private mFakeNoUndo As Boolean  ' test hook: BeginUndo counts as failed (review M3)
Private mRefusal As String      ' why the last FixPlan refused ("" = it did not; SK_EYD_LastRefusal)

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

' ---------- Terapkan (Task 24) ----------

' Terapkan: applies suggestion saranIndex (0-based) of finding id as one undo record "SkripsiKit:
' perbaikan EYD". Track Changes stays as the user set it (a tracked replacement by the user). False when
' the finding is gone, stale (dropped, F8 final), has no such suggestion or may not be fixed (field,
' content control, OMath, placeholder, more than one seg). A protected document shows
' msg.eyd.applyProtected and changes nothing (F41). Afterwards the paragraph is re-checked directly,
' the selection sits collapsed at the end of the changed text, and EydScheduleTick runs once after
' gEydBusy is cleared (R3).
Public Function SK_EYD_Apply(ByVal id As String, Optional ByVal saranIndex As Long = 0) As Boolean
    Dim f As Object, doc As Document, it As Object, undoOpen As Boolean, changed As Boolean, ok As Boolean
    Dim story As String, x As Long, y As Long, rep As String, fEnd As Long, delta As Long
    Dim edits As Collection, touched As Object
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    Set doc = EydDocOf(f)
    If doc Is Nothing Then Exit Function
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.applyProtected")
        Exit Function
    End If
    gEydBusy = True
    On Error GoTo Fail
    story = CStr(f("story"))
    Set it = EydEntryOf(doc, f)
    If FixPlan(doc, f, saranIndex, x, y, rep, fEnd) Then
        undoOpen = BeginUndo(UNDO_NAME)
        FailPoint "eyd.apply"
        delta = DoFix(doc, story, x, y, rep)
        changed = True
        If undoOpen Then EndUndo
        undoOpen = False
        ok = True
        EydDropFinding doc, f
        Set edits = New Collection
        edits.Add Array(Left$(story, 1), x, delta)
        Set touched = NewDict()
        If Not it Is Nothing Then Set touched(CStr(ObjPtr(it))) = it
        EydUpdateModel doc, edits, touched
        SelectAt doc, story, fEnd + delta
    End If
Done:
    EydEndBusy
    SK_EYD_Apply = ok
    If ok Then EydScheduleTick
    Exit Function
Fail:
    WriteLog "ERROR EYD: Terapkan stopped (" & Err.Number & " " & Err.Description & ")"
    ok = False
    Resume Rollback
Rollback:
    On Error Resume Next
    If undoOpen Then EndUndo
    If changed Then doc.Undo 1
    GoTo Done
End Function

' The edit of finding f with suggestion k, checked right before it is made (F8 final, panel extra):
' f resolves (its range text equals teks), lies inside one seg of its paragraph with no placeholder,
' and its range holds no field, content control or OMath. Only the part between the common prefix and
' suffix of teks and the suggestion changes: story range [x, y) gets rep (y = x: a pure insertion,
' which must follow a visible char of the same seg; rep = "": a deletion, TD-01). Neither end may sit
' inside a field result. fEnd = the end of f's range. A finding that fails is dropped (no edit).
' Final review I1: last, f's entry must still describe its paragraph (EydEntryFresh): an equal teks at a
' place the model moved wrongly is not enough. fresh: apply-safe's per-pass cache (ObjPtr of the entry ->
' freshness read before the pass's first edit); Nothing reads it now (Terapkan, one edit).
Private Function FixPlan(ByVal doc As Document, ByVal f As Object, ByVal k As Long, ByRef x As Long, _
                         ByRef y As Long, ByRef rep As String, ByRef fEnd As Long, _
                         Optional ByVal fresh As Object = Nothing) As Boolean
    Dim it As Object, r As Range, s As String, p As Long, q As Long, story As String
    mRefusal = "saran"
    If Not SaranAt(f, k, s) Then Exit Function          ' no such suggestion: the finding stays
    On Error GoTo Fail
    mRefusal = "model"
    Set it = EydEntryOf(doc, f)
    If it Is Nothing Then GoTo Refuse
    mRefusal = "text"
    Set r = EydResolve(doc, f)                          ' drops f on a mismatch
    If r Is Nothing Then Exit Function
    mRefusal = "seg"
    If Not FixAllowed(it, f) Then GoTo Refuse
    mRefusal = "range"
    If r.Fields.Count > 0 Or r.ContentControls.Count > 0 Or r.OMaths.Count > 0 Then GoTo Refuse
    CommonEnds CStr(f("teks")), s, p, q
    x = r.Start + p
    y = r.End - q
    rep = Mid$(s, p + 1, Len(s) - p - q)
    If x = y Then
        mRefusal = "same"
        If Len(rep) = 0 Then GoTo Refuse                ' teks equals the suggestion: nothing to do
        mRefusal = "insert"
        If Not InsertAllowed(it, CLng(f("paraOffset")) + p, x) Then GoTo Refuse
    End If
    story = CStr(f("story"))
    mRefusal = "fieldResult"
    If InFieldResult(doc, story, x) Then GoTo Refuse
    If InFieldResult(doc, story, y) Then GoTo Refuse
    mRefusal = "stale"
    If fresh Is Nothing Then
        If Not EydEntryFresh(doc, it) Then GoTo Refuse
    ElseIf Not fresh.Exists(CStr(ObjPtr(it))) Then
        GoTo Refuse
    ElseIf Not fresh(CStr(ObjPtr(it))) Then
        GoTo Refuse
    End If
    fEnd = r.End
    mRefusal = ""
    FixPlan = True
    Exit Function
Fail:
    mRefusal = "error"
    Resume Refuse
Refuse:
    On Error Resume Next
    EydDropFinding doc, f
    FixPlan = False
End Function

' Sets story range [x, y) to rep; the story's length change (under Track Changes the deleted text stays).
Private Function DoFix(ByVal doc As Document, ByVal story As String, ByVal x As Long, ByVal y As Long, _
                       ByVal rep As String) As Long
    Dim r As Range, before As Long
    before = StoryEnd(doc, story)
    Set r = EydStoryRange(doc, story, x, y)
    If r Is Nothing Then Err.Raise 5, "DoFix", "range " & x & "-" & y & " not found"
    r.Text = rep
    DoFix = StoryEnd(doc, story) - before
End Function

' Suggestion k (0-based) of f as text; False when there is none (saran [] = message only).
Private Function SaranAt(ByVal f As Object, ByVal k As Long, ByRef s As String) As Boolean
    Dim c As Object
    If Not f.Exists("saran") Then Exit Function
    If Not IsObject(f("saran")) Then Exit Function
    Set c = f("saran")
    If TypeName(c) <> "Collection" Then Exit Function
    If k < 0 Or k >= c.Count Then Exit Function
    If IsObject(c(k + 1)) Then Exit Function
    s = CStr(c(k + 1))
    SaranAt = True
End Function

' Task 22 rule: the span of f lies inside ONE seg of its paragraph and its engine text holds no
' placeholder (U+FFFC). An empty span may also sit at the end of a seg.
Private Function FixAllowed(ByVal it As Object, ByVal f As Object) As Boolean
    Dim g() As String, h() As String, i As Long, off As Long, n As Long, t As Long, L As Long
    off = CLng(f("paraOffset"))
    n = CLng(f("panjang"))
    If off < 0 Or n < 0 Or off + n > Len(CStr(it("text"))) Then Exit Function
    If n > 0 Then
        If InStr(Mid$(CStr(it("text")), off + 1, n), ChrW$(OBJ_CHAR)) > 0 Then Exit Function
    End If
    g = Split(CStr(it("segs")), ";")
    For i = 0 To UBound(g)
        If Len(g(i)) > 0 Then
            h = Split(g(i), ":")
            t = CLng(h(0))
            L = CLng(h(2))
            If off >= t And off + n <= t + L Then
                FixAllowed = True
                Exit Function
            End If
        End If
    Next i
End Function

' A pure insertion at engine offset io (story position pos) lands right after the visible char before
' it, never inside deleted, hidden or skipped text that the engine text leaves out (Task 22 review note):
' io = 0 only at the paragraph start; otherwise char io - 1 must end exactly at pos.
Private Function InsertAllowed(ByVal it As Object, ByVal io As Long, ByVal pos As Long) As Boolean
    If io <= 0 Then
        InsertAllowed = (pos = CLng(it("start")))
    Else
        InsertAllowed = (EydDocPosEnd(it, io - 1) = pos)
    End If
End Function

' Lengths of the common prefix p and suffix q of a and b (p + q never exceeds the shorter one).
Private Sub CommonEnds(ByVal a As String, ByVal b As String, ByRef p As Long, ByRef q As Long)
    Dim m As Long
    m = Len(a)
    If Len(b) < m Then m = Len(b)
    p = 0
    Do While p < m
        If Mid$(a, p + 1, 1) <> Mid$(b, p + 1, 1) Then Exit Do
        p = p + 1
    Loop
    q = 0
    Do While q < m - p
        If Mid$(a, Len(a) - q, 1) <> Mid$(b, Len(b) - q, 1) Then Exit Do
        q = q + 1
    Loop
End Sub

' True when story position pos lies inside a field result (or cannot be read: refuse).
Private Function InFieldResult(ByVal doc As Document, ByVal story As String, ByVal pos As Long) As Boolean
    Dim r As Range
    InFieldResult = True
    On Error GoTo Fail
    Set r = EydStoryRange(doc, story, pos, pos)
    If r Is Nothing Then Exit Function
    InFieldResult = CBool(r.Information(WD_IN_FIELD_RESULT))
Fail:
End Function

Private Function StoryEnd(ByVal doc As Document, ByVal story As String) As Long
    Select Case Left$(story, 1)
    Case "f": StoryEnd = doc.StoryRanges(wdFootnotesStory).End
    Case "e": StoryEnd = doc.StoryRanges(wdEndnotesStory).End
    Case Else: StoryEnd = doc.StoryRanges(wdMainTextStory).End
    End Select
End Function

' R3: the cursor stays at the changed text (collapsed at pos).
Private Sub SelectAt(ByVal doc As Document, ByVal story As String, ByVal pos As Long)
    Dim r As Range
    On Error Resume Next
    Set r = EydStoryRange(doc, story, pos, pos)
    If Not r Is Nothing Then r.Select
End Sub

' The open document f was found in (its model key); Nothing when it is closed. Also the panel's (Task 31).
Public Function EydDocOf(ByVal f As Object) As Document
    Dim d As Document
    If Not f.Exists("docKey") Then Exit Function
    On Error Resume Next
    For Each d In Documents
        If d.FullName = CStr(f("docKey")) Then
            Set EydDocOf = d
            Exit Function
        End If
    Next d
End Function

' ---------- Terapkan semua yang aman (Task 24) ----------

' The findings of doc's model that a bulk apply would change, in apply order (end to start of each
' story): not lowered for mixed formatting, with a suggestion, fixable by the Task 22 rule. only =
' Nothing for every entry, else a Dictionary ObjPtr -> entry; want (later passes, review M1): only the
' re-checked findings of a deferred one (DeferredMatch), never a finding the shown list did not hold.
' pick (Nothing = apply-safe): the panel's ticked ids; a finding then needs category A or B (never C)
' and its id in pick on the first pass (BulkKat). Final review I1: only findings of entries that still
' describe their paragraph (EydEntryFresh, read once per entry), so the confirm list never shows a row
' the apply would skip; fresh (optional) receives that cache (ObjPtr of the entry -> True / False) for
' the pass that follows. approx (the button's count only, controller ruling): no freshness read, so a
' stale paragraph may still be counted; the confirm list and the apply always read it.
Private Function SafeFindings(ByVal doc As Document, ByVal only As Object, Optional ByVal want As Collection, _
                              Optional ByVal fresh As Object = Nothing, Optional ByVal approx As Boolean = False, _
                              Optional ByVal pick As Object = Nothing) As Collection
    Dim m As Object, it As Variant, f As Variant, s As String, a As Long, b As Long, n As Long
    Dim keys() As Double, objs() As Object, i As Long, j As Long, kv As Double, ov As Object
    Dim out As New Collection, began As Boolean, en As Long, es As String, ed As String
    Set SafeFindings = out
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    If fresh Is Nothing Then Set fresh = NewDict()
    ReDim keys(1 To 16)
    ReDim objs(1 To 16)
    On Error GoTo Fail
    If Not approx Then began = EydFreshBegin(doc)
    For Each it In m("entries")
        If only Is Nothing Then
        ElseIf Not only.Exists(CStr(ObjPtr(it))) Then
            GoTo NextEntry
        End If
        If DataHint(it) Then GoTo NextEntry             ' Task 32: a likely data quote is never changed in bulk
        For Each f In it("findings")
            If BulkKat(f, pick, only) And Not CBool(f("campur")) Then
                If SaranAt(f, 0, s) Then
                    If FixAllowed(it, f) Then
                        If Not EydSpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
                        ElseIf Not DeferredMatch(want, it, f, a, b) Then
                        ElseIf Not FreshOk(doc, it, fresh, approx) Then
                            GoTo NextEntry              ' a stale entry: none of its findings
                        Else
                            n = n + 1
                            If n > UBound(keys) Then
                                ReDim Preserve keys(1 To n * 2)
                                ReDim Preserve objs(1 To n * 2)
                            End If
                            keys(n) = StoryRank(CStr(f("story"))) * 10000000000# + a
                            Set objs(n) = f
                        End If
                    End If
                End If
            End If
        Next f
NextEntry:
    Next it
    If began Then EydScanTickEnd
    began = False
    On Error GoTo 0
    For i = 2 To n                                      ' insertion sort, descending
        kv = keys(i)
        Set ov = objs(i)
        j = i - 1
        Do While j >= 1
            If keys(j) >= kv Then Exit Do
            keys(j + 1) = keys(j)
            Set objs(j + 1) = objs(j)
            j = j - 1
        Loop
        keys(j + 1) = kv
        Set objs(j + 1) = ov
    Next i
    For i = 1 To n
        out.Add objs(i)
    Next i
    Exit Function
Fail:
    en = Err.Number
    es = Err.Source
    ed = Err.Description
    If began Then EydScanTickEnd
    Err.Raise en, es, ed
End Function

' The category gate of the bulk pipelines: A only for "Terapkan semua yang aman" (pick = Nothing); with
' pick (the panel's ticked ids) A or B, never C, and the id must be picked on the first pass. Later
' passes (only = the re-checked entries, want = the deferred windows) already narrow to what was picked,
' and the re-checked findings carry new ids, so the id is not read there.
Private Function BulkKat(ByVal f As Object, ByVal pick As Object, ByVal only As Object) As Boolean
    If pick Is Nothing Then
        BulkKat = (f("kategori") = "A")
    ElseIf only Is Nothing Then
        BulkKat = (f("kategori") = "A" Or f("kategori") = "B") And pick.Exists(CStr(f("id")))
    Else
        BulkKat = (f("kategori") = "A" Or f("kategori") = "B")
    End If
End Function

' FreshCached, or True without reading when approx (the button's count).
Private Function FreshOk(ByVal doc As Document, ByVal it As Object, ByVal cache As Object, ByVal approx As Boolean) As Boolean
    If approx Then
        FreshOk = True
    Else
        FreshOk = FreshCached(doc, it, cache)
    End If
End Function

' EydEntryFresh of entry it, read once per cache.
Private Function FreshCached(ByVal doc As Document, ByVal it As Object, ByVal cache As Object) As Boolean
    Dim k As String
    k = CStr(ObjPtr(it))
    If Not cache.Exists(k) Then cache(k) = EydEntryFresh(doc, it)
    FreshCached = cache(k)
End Function

' Review M1: True when want is Nothing, or when f (paragraph it, new story span [a, b)) has the rule of a
' deferred finding of the same paragraph and lies in that finding's window: its old span widened by every
' edit of the pass before it (Array(kind, aturan, entry ObjPtr, lo, hi)).
Private Function DeferredMatch(ByVal want As Collection, ByVal it As Object, ByVal f As Object, _
                               ByVal a As Long, ByVal b As Long) As Boolean
    Dim w As Variant
    If want Is Nothing Then DeferredMatch = True: Exit Function
    For Each w In want
        If w(2) = CStr(ObjPtr(it)) And w(1) = CStr(f("aturan")) Then
            If a = b Then
                If w(3) <= a And a <= w(4) Then DeferredMatch = True: Exit Function
            ElseIf a < w(4) And w(3) < b Then
                DeferredMatch = True: Exit Function
            End If
        End If
    Next w
End Function

' The deferred findings of one pass as windows in the new positions: lo moves by every shrinking edit
' before it, hi by every growing edit before it (edits: Array(kind, position, length change)).
Private Function DeferredWindows(ByVal deferred As Collection, ByVal edits As Collection) As Collection
    Dim out As New Collection, d As Variant, e As Variant, lo As Long, hi As Long
    For Each d In deferred
        lo = d(3)
        hi = d(4)
        For Each e In edits
            If e(0) = d(0) Then
                If e(1) < d(3) And e(2) < 0 Then lo = lo + e(2)
                If e(1) <= d(4) And e(2) > 0 Then hi = hi + e(2)
            End If
        Next e
        out.Add Array(d(0), d(1), d(2), lo, hi)
    Next d
    Set DeferredWindows = out
End Function

Private Function StoryRank(ByVal story As String) As Long
    Select Case Left$(story, 1)
    Case "f": StoryRank = 1
    Case "e": StoryRank = 2
    End Select
End Function

' R2, P13: may "Terapkan semua yang aman" run on doc? In this order: Word 2010 or newer (no UndoRecord
' before), not protected, not co-authored; with Track Changes on and asTracked False the user is asked
' (n = the number of findings in the list). False: why holds the message, or "" when the user said No.
' Called with two arguments (the panel, Task 31) the question is left out.
Public Function ApplySafeAllowed(ByVal doc As Document, ByRef why As String, _
                                 Optional ByVal asTracked As Boolean = True, Optional ByVal n As Long = 0) As Boolean
    why = ""
    If WordVersion() < 14 Then
        why = T("msg.eyd.batch2007")
        Exit Function
    End If
    If doc.ProtectionType <> wdNoProtection Then
        why = T("msg.eyd.batchProtected")
        Exit Function
    End If
    If CoAuthors(doc) > 1 Then
        why = T("msg.eyd.batchCoauthor")
        Exit Function
    End If
    If doc.TrackRevisions And Not asTracked Then
        If Not Ask(T("msg.eyd.batchTracked", n)) Then Exit Function
    End If
    ApplySafeAllowed = True
End Function

' The panel hides "Terapkan semua yang aman" below 14 (Word 2007, P13; Task 31), with the same fake.
Public Function EydWordVersion() As Long
    EydWordVersion = WordVersion()
End Function

' The number of findings SK_EYD_ApplySafe would change in doc now (the panel's button, Task 31). Controller
' ruling (refill cost): an approximate label, without the freshness read (about 0.45 s on a 30k thesis per
' panel refill); a stale paragraph may be counted. The confirm list (SK_EYD_SafeList, and so the C1 id
' comparison) and SK_EYD_ApplySafe keep the read and never show or change it.
Public Function EydSafeCount(ByVal doc As Document) As Long
    If doc Is Nothing Then Exit Function
    EydSafeCount = SafeFindings(doc, Nothing, Nothing, Nothing, True).Count
End Function

' Test hook: EydSafeCount of the active document.
Public Function SK_EYD_SafeCount() As Long
    If Documents.Count > 0 Then SK_EYD_SafeCount = EydSafeCount(ActiveDocument)
End Function

' The panel's tick rule: may this finding be ticked for "Terapkan yang dipilih"? Category A or B, not
' lowered for mixed formatting, a first suggestion, and fixable by the Task 22 rule (the same gates as
' SafeFindings, minus freshness and span, which the confirm list SK_EYD_PickedList reads itself). A
' finding whose document is gone is never tickable.
Public Function EydBulkEligible(ByVal f As Object) As Boolean
    Dim doc As Document, it As Object, s As String
    If f Is Nothing Then Exit Function
    If Not (f("kategori") = "A" Or f("kategori") = "B") Then Exit Function
    If CBool(f("campur")) Then Exit Function
    If Not SaranAt(f, 0, s) Then Exit Function
    Set doc = EydDocOf(f)
    If doc Is Nothing Then Exit Function
    Set it = EydEntryOf(doc, f)
    If it Is Nothing Then Exit Function
    EydBulkEligible = FixAllowed(it, f)
End Function

Private Function WordVersion() As Long
    If mFakeVer > 0 Then
        WordVersion = mFakeVer
    Else
        WordVersion = CLng(Val(Application.Version))
    End If
End Function

' Authors editing doc together (late bound, Word 2010+); an error means not co-authored.
Private Function CoAuthors(ByVal doc As Document) As Long
    Dim o As Object
    If mFakeCoauthOn Then
        CoAuthors = mFakeCoauth
        Exit Function
    End If
    On Error Resume Next
    Set o = doc
    CoAuthors = o.CoAuthoring.Authors.Count
    If Err.Number <> 0 Then CoAuthors = 0
End Function

' The bulk applies: SK_EYD_ApplySafe (every A finding, the SK_EYD_SafeList list) and SK_EYD_ApplyPicked
' (the panel's ticked ids, category A or B). ApplyBulk applies the SafeFindings(doc, ..., pick) findings
' of the active document end to start, each re-verified right before its replacement (a finding that
' fails is skipped and not counted). A finding that overlaps one already applied is taken again after
' its paragraph is re-checked (only its own re-checked form, M1), at most SAFE_PASSES passes. Everything
' is one undo record; without one (StartCustomRecord failed) the run is refused (M3). asTracked: Track
' Changes on and Application.UserName = "SkripsiKit EYD" while it runs (kept in eyd.pendingUserName
' until it is back, EydInit). The author is best effort: a signed-in Office 2013+ may write its account
' name instead (controller ruling; no Office option is touched). Returns the number applied, or -1 when
' blocked or cancelled (ApplySafeAllowed; the reason is in SK_LastMessage) or when it failed: then the
' undo record is reverted (the text is exactly as before), msg.eyd.batchFailed is shown, and the user
' name and Track Changes are restored.
Public Function SK_EYD_ApplySafe(ByVal asTracked As Boolean) As Long
    SK_EYD_ApplySafe = ApplyBulk(Nothing, asTracked)
End Function

' "Terapkan yang dipilih": the same pipeline with the panel's ticked findings (idsPipe = ids joined with
' "|", in any order; an empty pipe applies nothing, never everything).
Public Function SK_EYD_ApplyPicked(ByVal idsPipe As String, ByVal asTracked As Boolean) As Long
    SK_EYD_ApplyPicked = ApplyBulk(PickOf(idsPipe), asTracked)
End Function

' pick: Nothing = apply-safe; else a Dictionary of the ticked finding ids (possibly empty).
Private Function ApplyBulk(ByVal pick As Object, ByVal asTracked As Boolean) As Long
    Dim doc As Document, todo As Collection, why As String, applied As Long, pass As Long
    Dim undoOpen As Boolean, changed As Boolean, swapped As Boolean, oldUser As String, oldTrack As Boolean
    Dim trackSet As Boolean, edits As Collection, spans As Collection, redo As Object, touched As Object
    Dim f As Variant, it As Object, a As Long, b As Long, x As Long, y As Long, rep As String, fEnd As Long
    Dim story As String, delta As Long, failed As Boolean, deferred As Collection, want As Collection
    Dim fresh As Object
    ApplyBulk = -1
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    If Documents.Count = 0 Then Exit Function
    Set doc = ActiveDocument
    Set fresh = NewDict()                               ' I1: read before any edit of pass 1 (no typing under
    Set todo = SafeFindings(doc, Nothing, Nothing, fresh, False, pick)   ' the modal question in between)
    If Not ApplySafeAllowed(doc, why, asTracked Or todo.Count = 0, todo.Count) Then   ' M2: no question for 0
        If Len(why) > 0 Then Notify why
        Exit Function
    End If
    If todo.Count = 0 Then
        ApplyBulk = 0
        Exit Function
    End If
    gEydBusy = True
    On Error GoTo Fail
    oldTrack = doc.TrackRevisions
    If asTracked Then
        oldUser = Application.UserName
        SetEydSetting "pendingUserName", oldUser
        swapped = True
        Application.UserName = USER_EYD
        trackSet = True
        doc.TrackRevisions = True
    End If
    If mFakeNoUndo Then undoOpen = False Else undoOpen = BeginUndo(UNDO_NAME)   ' N1: no real record left open
    If Not undoOpen Then Err.Raise vbObjectError + 624, "ApplyBulk", "no undo record"   ' M3
    FailPoint "eyd.applysafe"
    For pass = 1 To SAFE_PASSES
        Set edits = New Collection
        Set spans = New Collection
        Set redo = NewDict()
        Set touched = NewDict()
        Set deferred = New Collection
        For Each f In todo
            Set it = EydEntryOf(doc, f)
            If Not it Is Nothing Then
                If EydSpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
                    story = CStr(f("story"))
                    If Overlaps(spans, Left$(story, 1), a, b) Then
                        Set redo(CStr(ObjPtr(it))) = it
                        deferred.Add Array(Left$(story, 1), CStr(f("aturan")), CStr(ObjPtr(it)), a, b)
                    ElseIf FixPlan(doc, f, 0, x, y, rep, fEnd, fresh) Then   ' I1: freshness as read before the pass
                        delta = DoFix(doc, story, x, y, rep)
                        changed = True
                        applied = applied + 1
                        spans.Add Array(Left$(story, 1), a, b)
                        edits.Add Array(Left$(story, 1), x, delta)
                        Set touched(CStr(ObjPtr(it))) = it
                        EydDropFinding doc, f
                        If applied = 2 Then FailPoint "eyd.applysafe.after2"
                    End If
                End If
            End If
        Next f
        Set want = DeferredWindows(deferred, edits)       ' before the model moves: old positions + edits
        EydUpdateModel doc, edits, touched
        If redo.Count = 0 Then Exit For
        Set fresh = NewDict()                           ' I1: the next pass reads it again, before its first edit
        Set todo = SafeFindings(doc, redo, want, fresh, False, pick)
        If todo.Count = 0 Then Exit For
    Next pass
    If undoOpen Then EndUndo
    undoOpen = False
    ApplyBulk = applied
    GoTo Restore
Fail:
    WriteLog "ERROR EYD: bulk apply stopped after " & applied & " (" & Err.Number & " " & _
             Err.Description & "); reverted"
    failed = True
    Resume Restore
Restore:
    On Error Resume Next
    If failed Then
        If undoOpen Then EndUndo
        If changed Then doc.Undo 1
    End If
    If trackSet Then doc.TrackRevisions = oldTrack
    If swapped Then
        Application.UserName = oldUser
        SetEydSetting "pendingUserName", ""
    End If
    EydEndBusy
    If failed Then
        ApplyBulk = -1
        Notify T("msg.eyd.batchFailed", applied), True
        If changed Then EydCheckDocument doc             ' the undo made the updated model stale: rebuild it
    ElseIf applied > 0 Then
        EydScheduleTick
    End If
End Function

Private Function Overlaps(ByVal spans As Collection, ByVal kind As String, ByVal a As Long, ByVal b As Long) As Boolean
    Dim s As Variant
    For Each s In spans
        If s(0) = kind Then
            If a < s(2) And s(1) < b Then Overlaps = True: Exit Function
        End If
    Next s
End Function

' Final review follow-up (concern 3), report only: JSON {safe, safeMs, listMs, entries, freshMs} on the active
' document: EydSafeCount (the panel button, approximate: no freshness read), SK_EYD_SafeList (the
' confirm list), and EydEntryFresh alone on every entry holding an A finding (one scan session).
Public Function SK_EYD_SafeCost() As String
    If Not SK_IsTestMode() Then Exit Function             ' test hook: refused outside test mode
    Dim doc As Document, d As Object, t As Double, m As Object, it As Variant, f As Variant, n As Long
    Dim began As Boolean
    Set doc = ActiveDocument
    Set d = NewDict()
    t = EydNowMs()
    d("safe") = EydSafeCount(doc)
    d("safeMs") = Round(EydNowMs() - t, 1)
    t = EydNowMs()
    SK_EYD_SafeList
    d("listMs") = Round(EydNowMs() - t, 1)
    Set m = EydModelOf(doc)
    t = EydNowMs()
    If Not m Is Nothing Then
        began = EydFreshBegin(doc)
        For Each it In m("entries")
            For Each f In it("findings")
                If f("kategori") = "A" Then
                    n = n + 1
                    EydEntryFresh doc, it
                    Exit For
                End If
            Next f
        Next it
        If began Then EydScanTickEnd
    End If
    d("entries") = n
    d("freshMs") = Round(EydNowMs() - t, 1)
    SK_EYD_SafeCost = JsonConverter.ConvertToJson(d)
End Function

' Report only: SK_EYD_ApplySafe(False) on the active document, timed: JSON {applied, ms}.
Public Function SK_EYD_ApplySafeTimed() As String
    If Not SK_IsTestMode() Then Exit Function             ' test hook: refused outside test mode
    Dim d As Object, t As Double
    Set d = NewDict()
    t = EydNowMs()
    d("applied") = SK_EYD_ApplySafe(False)
    d("ms") = Round(EydNowMs() - t, 1)
    SK_EYD_ApplySafeTimed = JsonConverter.ConvertToJson(d)
End Function

' JSON array of the findings SK_EYD_ApplySafe would change in the active document, in apply order:
' [{id, aturan, teks, saran, story, mulai, panjang}] (saran = the first suggestion; story positions).
Public Function SK_EYD_SafeList() As String
    SK_EYD_SafeList = SafeListJson(Nothing)
End Function

' The same list for "Terapkan yang dipilih": only the ticked findings (category A or B, never C, plus
' every other gate of SafeFindings), each with its kategori; an unknown or untickable id is simply not
' listed. Empty pipe -> "[]".
Public Function SK_EYD_PickedList(ByVal idsPipe As String) As String
    SK_EYD_PickedList = SafeListJson(PickOf(idsPipe))
End Function

' The ids of idsPipe ("|" joined) as a Dictionary; an empty pipe gives an empty Dictionary (not Nothing,
' so an empty pick never falls back to "every safe finding").
Private Function PickOf(ByVal idsPipe As String) As Object
    Dim out As Object, id As Variant
    Set out = NewDict()
    If Len(idsPipe) > 0 Then
        For Each id In Split(idsPipe, "|")
            If Len(id) > 0 Then out(CStr(id)) = True
        Next id
    End If
    Set PickOf = out
End Function

' The body of the two list hooks (pick Nothing = apply-safe). With pick, each entry also carries its
' kategori ("A" or "B"), which the panel reads to pre-tick Track Changes for a B.
Private Function SafeListJson(ByVal pick As Object) As String
    Dim out As New Collection, f As Variant, d As Object, it As Object, a As Long, b As Long, s As String
    If Documents.Count > 0 Then
        For Each f In SafeFindings(ActiveDocument, Nothing, Nothing, Nothing, False, pick)
            Set d = NewDict()
            d("id") = f("id")
            d("aturan") = f("aturan")
            d("teks") = f("teks")
            SaranAt f, 0, s
            d("saran") = s
            If Not pick Is Nothing Then d("kategori") = f("kategori")
            d("story") = f("story")
            Set it = EydEntryOf(ActiveDocument, f)
            If Not it Is Nothing Then
                If EydSpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
                    d("mulai") = a
                    d("panjang") = b - a
                End If
            End If
            out.Add d
        Next f
    End If
    SafeListJson = JsonConverter.ConvertToJson(out)
End Function

' ---------- Abaikan, kamus saya, rules (Task 24) ----------

' Abaikan (allInDoc False): this finding at this place, kept as {r, t, c} (c = 20 chars left | 20 chars
' right of it in the paragraph). Abaikan semua (True): the rule on this text everywhere, {r, t} with t
' lower case. The finding is re-verified first (EydResolve; a stale one is dropped, review M6). Both are
' written at once into the DocVar SkripsiKit.EYD.Ignore and leave the model; a failed write shows
' msg.eyd.ignoreFailed and changes nothing.
Public Function SK_EYD_Ignore(ByVal id As String, ByVal allInDoc As Boolean) As Boolean
    Dim f As Object, doc As Document, it As Object, st As Object, e As Object, lst As Collection
    Dim rule As String, tx As String, c As String, v As String
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    Set doc = EydDocOf(f)
    If doc Is Nothing Then Exit Function
    gEydBusy = True
    On Error GoTo Fail
    If EydResolve(doc, f) Is Nothing Then GoTo Done
    rule = UCase$(CStr(f("aturan")))
    tx = LCase$(Trim$(CStr(f("teks"))))
    Set st = IgnoreStore(doc)
    Set e = NewDict()
    e("r") = rule
    e("t") = tx
    If allInDoc Then
        Set lst = st("all")
        If Not HasIgnore(lst, rule, tx, "", False) Then lst.Add e
    Else
        Set it = EydEntryOf(doc, f)
        If it Is Nothing Then GoTo Done
        c = EydIgnoreContext(CStr(it("text")), CLng(f("paraOffset")), CLng(f("panjang")))
        e("c") = c
        Set lst = st("one")
        If Not HasIgnore(lst, rule, tx, c, True) Then lst.Add e
    End If
    v = JsonConverter.ConvertToJson(st)
    FailPoint "eyd.ignore.write"
    If Not WriteIgnore(doc, v) Then
        WriteLog "ERROR EYD: Abaikan not saved (" & IGNORE_VAR & ", " & Len(v) & " chars)"
        Notify T("msg.eyd.ignoreFailed"), True
        GoTo Done
    End If
    MarkIgnored doc, f, allInDoc, rule, tx               ' Task 25: NoProofing on EydLexWanted words only
    If allInDoc Then
        EydDropMatching doc.FullName, rule, True, tx, False
    Else
        EydDropFinding doc, f
    End If
    SK_EYD_Ignore = True
Done:
    EydEndBusy
    Exit Function
Fail:
    WriteLog "ERROR EYD: Abaikan stopped (" & Err.Number & " " & Err.Description & ")"
    Notify T("msg.eyd.ignoreFailed"), True
    Resume Done
End Function

' Task 25 (P8): the ignored finding's range (Abaikan semua: every finding of the rule on that text in the
' document's model) gets NoProofing, but only when its text is a word Word underlines from the exclusion
' dictionary (EydLexWanted; exact case, as the .lex holds it) and only with the .lex consent (Task 26
' ruling). A protected document shows
' msg.eyd.markProtected and gets no mark; the ignore entry itself is kept. One batch, one undo record.
Private Sub MarkIgnored(ByVal doc As Document, ByVal f As Object, ByVal allInDoc As Boolean, ByVal rule As String, _
                        ByVal tx As String)
    Dim wanted As Object, v As Variant, ranges As New Collection, g As Variant, r As Range, m As Object
    Dim it As Variant, en As Long, ed As String, began As Boolean
    If Not EydLexConsentOn() Then Exit Sub              ' ruling: no .lex, no underline, no mark
    Set wanted = NewDict()
    wanted.CompareMode = vbBinaryCompare
    For Each v In EydLexWanted()
        wanted(CStr(v)) = True
    Next v
    If wanted.Count = 0 Then Exit Sub
    If allInDoc Then
        Set m = EydModelOf(doc)
        If Not m Is Nothing Then
            For Each it In m("entries")
                For Each g In it("findings")
                    If UCase$(CStr(g("aturan"))) = rule And LCase$(Trim$(CStr(g("teks")))) = tx Then
                        If wanted.Exists(CStr(g("teks"))) Then ranges.Add g
                    End If
                Next g
            Next it
        End If
    ElseIf wanted.Exists(CStr(f("teks"))) Then
        ranges.Add f
    End If
    If ranges.Count = 0 Then Exit Sub
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.markProtected")
        Exit Sub
    End If
    On Error GoTo Fail
    EydBeginMarks doc, "eyd.ignore"
    began = True
    For Each g In ranges
        Set r = EydResolve(doc, g)                      ' a stale one is dropped, never marked
        If Not r Is Nothing Then MarkNoProof doc, r, "ignore"
    Next g
    began = False
    EydEndMarks                                         ' a failed registry save takes the marks back
    Exit Sub
Fail:
    en = Err.Number
    ed = Err.Description
    If began Then EydEndMarks True
    WriteLog "WARN  EYD: Abaikan mark not set (" & en & " " & ed & ")"
End Sub

' Writes the ignore DocVar; True only when it reads back equal (protection, size limit).
Private Function WriteIgnore(ByVal doc As Document, ByVal v As String) As Boolean
    On Error Resume Next
    doc.Variables(IGNORE_VAR).Value = v
    If Err.Number <> 0 Then
        Err.Clear
        doc.Variables.Add IGNORE_VAR, v
    End If
    If Err.Number <> 0 Then Exit Function
    WriteIgnore = (DocVar(doc, IGNORE_VAR) = v)
End Function

' The DocVar SkripsiKit.EYD.Ignore of doc as {"v":1,"one":[...],"all":[...]} (new when absent or broken).
Private Function IgnoreStore(ByVal doc As Document) As Object
    Dim s As String, d As Object
    s = DocVar(doc, IGNORE_VAR)
    If Len(s) > 0 Then
        On Error Resume Next
        Set d = JsonConverter.ParseJson(s)
        If Err.Number <> 0 Then Set d = Nothing
        On Error GoTo 0
    End If
    If d Is Nothing Then
        Set d = NewDict()
    ElseIf TypeName(d) <> "Dictionary" Then
        Set d = NewDict()
    End If
    d("v") = 1
    If Not d.Exists("one") Then Set d("one") = New Collection
    If TypeName(d("one")) <> "Collection" Then Set d("one") = New Collection
    If Not d.Exists("all") Then Set d("all") = New Collection
    If TypeName(d("all")) <> "Collection" Then Set d("all") = New Collection
    Set IgnoreStore = d
End Function

Private Function HasIgnore(ByVal lst As Collection, ByVal rule As String, ByVal tx As String, ByVal c As String, _
                           ByVal withCtx As Boolean) As Boolean
    Dim e As Variant
    For Each e In lst
        If withCtx Then
            If IgnoreKeyOf(e, True) = rule & "|" & tx & "|" & c Then HasIgnore = True: Exit Function
        ElseIf IgnoreKeyOf(e, False) = rule & "|" & tx Then
            HasIgnore = True: Exit Function
        End If
    Next e
End Function

' "RULE|text" of an all entry, "RULE|text|context" of a one entry; "" when the entry is malformed.
Private Function IgnoreKeyOf(ByVal e As Variant, ByVal withCtx As Boolean) As String
    If Not IsObject(e) Then Exit Function
    If TypeName(e) <> "Dictionary" Then Exit Function
    If Not (e.Exists("r") And e.Exists("t")) Then Exit Function
    If IsObject(e("r")) Or IsObject(e("t")) Then Exit Function
    IgnoreKeyOf = UCase$(CStr(e("r"))) & "|" & LCase$(Trim$(CStr(e("t"))))
    If withCtx Then
        If Not e.Exists("c") Then IgnoreKeyOf = "": Exit Function
        If IsObject(e("c")) Then IgnoreKeyOf = "": Exit Function
        IgnoreKeyOf = IgnoreKeyOf & "|" & CStr(e("c"))
    End If
End Function

' The ignore keys of doc for ctx("ignore"): "RULE|text" (Abaikan semua; the engine filter drops these)
' and "RULE|text|context" (Abaikan; TakeFindings drops these per occurrence).
Public Function IgnoreKeys(ByVal doc As Document) As Object
    Dim d As Object, st As Object, e As Variant, k As String
    Set d = NewDict()
    Set IgnoreKeys = d
    On Error GoTo Fail
    Set st = IgnoreStore(doc)
    For Each e In st("all")
        k = IgnoreKeyOf(e, False)
        If Len(k) > 0 Then d(k) = True
    Next e
    For Each e In st("one")
        k = IgnoreKeyOf(e, True)
        If Len(k) > 0 Then d(k) = True
    Next e
    Exit Function
Fail:
    WriteLog "WARN  EYD: ignore list unreadable (" & Err.Number & " " & Err.Description & ")"
End Function

' IGNORE_CTX chars left of the span, "|", IGNORE_CTX chars right of it, in the paragraph's engine text.
Public Function EydIgnoreContext(ByVal text As String, ByVal off As Long, ByVal n As Long) As String
    Dim a As Long
    a = off - IGNORE_CTX
    If a < 0 Then a = 0
    EydIgnoreContext = Mid$(text, a + 1, off - a) & "|" & Mid$(text, off + n + 1, IGNORE_CTX)
End Function

' Kamus saya: the finding's word is correct from now on (kamus-saya.tsv, every document); the word
' findings on it leave every model. Only for a word rule (EydIsWordRule): kamus saya hides nothing else
' (review M5). A failed write shows msg.eyd.saveFailed.
Public Sub SK_EYD_AddToDict(ByVal id As String)
    Dim f As Object, w As String
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Sub
    If Not EydIsWordRule(UCase$(CStr(f("aturan")))) Then Exit Sub
    w = LCase$(Trim$(CStr(f("teks"))))
    If Len(w) = 0 Then Exit Sub
    On Error GoTo Fail
    FailPoint "eyd.save"
    AddKamusSaya w
    EydDropMatching "", "", True, w, True
    EydLexRefresh "kamus saya"                          ' Task 26: a kamus saya word leaves the .lex
    Exit Sub
Fail:
    WriteLog "ERROR EYD: kamus saya not saved (" & Err.Number & " " & Err.Description & ")"
    Notify T("msg.eyd.saveFailed"), True
End Sub

' Rule off: ruleId joins eyd.disabledRules (once); its findings leave every model. eyd.enableRules
' turns it on again.
Public Sub SK_EYD_DisableRule(ByVal ruleId As String)
    Dim c As Collection, seen As Object, id As String
    id = Trim$(ruleId)
    If Len(id) = 0 Then Exit Sub
    On Error GoTo Fail
    FailPoint "eyd.save"
    Set seen = NewDict()
    Set c = IdList("disabledRules", seen)
    If Not seen.Exists(UCase$(id)) Then
        c.Add id
        SetEydSetting "disabledRules", c
    End If
    EydDropMatching "", UCase$(id), False, "", False
    Exit Sub
Fail:
    WriteLog "ERROR EYD: rule not turned off (" & Err.Number & " " & Err.Description & ")"
    Notify T("msg.eyd.saveFailed"), True
End Sub

' F48, eyd.enableRules: one question listing eyd.disabledRules, and on a second line the defaultOff
' rules that are not in eyd.enabledRules; Yes clears disabledRules and adds those to enabledRules.
Public Sub EydEnableRules()
    Dim dis As String, offIds As New Collection, offList As String, en As Object, v As Variant
    Dim c As Collection, msg As String
    On Error GoTo Fail
    Set c = IdList("disabledRules", Nothing)
    For Each v In c
        If Len(dis) > 0 Then dis = dis & ", "
        dis = dis & CStr(v)
    Next v
    Set en = NewDict()
    Set c = IdList("enabledRules", en)
    For Each v In EydDefaultOffRules()
        If Not en.Exists(UCase$(CStr(v))) Then
            offIds.Add CStr(v)
            If Len(offList) > 0 Then offList = offList & ", "
            offList = offList & CStr(v)
        End If
    Next v
    If Len(dis) = 0 And offIds.Count = 0 Then
        Notify T("msg.eyd.nothingToEnable")
        Exit Sub
    End If
    If Len(dis) = 0 Then dis = "-"
    msg = T("msg.eyd.enableRules", dis)
    If offIds.Count > 0 Then msg = msg & vbCr & T("msg.eyd.enableRulesDefaultOff", offList)
    If Not Ask(msg) Then Exit Sub
    SetEydSetting "disabledRules", New Collection
    If offIds.Count > 0 Then
        For Each v In offIds
            c.Add CStr(v)
        Next v
        SetEydSetting "enabledRules", c
    End If
    Exit Sub
Fail:
    WriteLog "ERROR EYD: rules not turned on (" & Err.Number & " " & Err.Description & ")"
    Notify T("msg.eyd.saveFailed"), True
End Sub

' A copy of the settings id list eyd.<name> (trimmed, non-empty strings); seen (when given) gets each
' id in upper case.
Private Function IdList(ByVal name As String, ByVal seen As Object) As Collection
    Dim c As New Collection, lst As Object, v As Variant
    Set IdList = c
    If Not IsObject(EydSetting(name)) Then Exit Function
    Set lst = EydSetting(name)
    If TypeName(lst) <> "Collection" Then Exit Function
    For Each v In lst
        If Not IsObject(v) Then
            If Len(Trim$(CStr(v))) > 0 Then
                c.Add Trim$(CStr(v))
                If Not seen Is Nothing Then seen(UCase$(Trim$(CStr(v)))) = True
            End If
        End If
    Next v
End Function

' P13: the Word version ApplySafeAllowed sees (0 = Application.Version)
Public Sub SK_EYD_SetFakeVersion(ByVal v As Long)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeVer = v
End Sub

' R2: the co-author count ApplySafeAllowed sees (-1 = the document's own)
Public Sub SK_EYD_SetFakeCoauthors(ByVal n As Long)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeCoauthOn = (n >= 0)
    mFakeCoauth = n
End Sub

' review M3: True makes apply-safe treat its undo record as not opened
Public Sub SK_EYD_SetFakeNoUndo(ByVal v As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeNoUndo = v
End Sub

' Why the last Terapkan check refused: "" (it did not), saran, model, text, seg, range, same, insert,
' fieldResult or error.
Public Function SK_EYD_LastRefusal() As String
    SK_EYD_LastRefusal = mRefusal
End Function
