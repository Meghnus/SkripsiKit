Attribute VB_Name = "modEydLex"
Option Explicit

' EYD checker, Word's "Do not check spelling or grammar" marks (Range.NoProofing) and, from Task 26, the
' exclusion dictionary writer. This part (Task 25) holds the marks:
'   MarkNoProof(doc, rng, kind)   one mark; kind zone (bibliography, eyd.check), ignore (Abaikan / Abaikan
'                                 semua on an EydLexWanted word), skip ("Lewati pemeriksaan"), data (Task 32)
'   MarkZones(doc)                the bibliography zone (skipWhy pustaka) of the last full check (P8)
'   ClearMarks(doc)               "Hapus tanda abaikan": every SkripsiKit mark in the R1 stories
'   SK_EYD_MarkSelection(kind)    "Lewati pemeriksaan" (skip) / "Tandai sebagai kutipan data" (data)
' Every mark written is recorded in the DocVar SkripsiKit.EYD.NoProof =
'   {"v":1,"marks":[{"k":kind,"h":TextHash(range text),"t":Left$(range text, 40)}]}
' Spike 5 rules: a mark is read as "<> False" (a mixed range reads wdUndefined 9999999); it is written
' only when the value changes (any assignment makes the document dirty); one batch of marks is one undo
' record "SkripsiKit: tanda abaikan EYD" (late-bound UndoRecord; single steps on Word 2007); Track
' Changes is paused while the marks are written (NoProofing never makes a revision; a cheap guard).
' Find.NoProofing never searches a range equal to or inside one marked run: it searches the whole story
' and every hit is bound-checked before its mark is removed. Checks and live ticks never write marks.

Private Const NOPROOF_VAR As String = "SkripsiKit.EYD.NoProof"
Private Const MARK_UNDO As String = "tanda abaikan EYD"   ' Word shows "SkripsiKit: tanda abaikan EYD"
Private Const T_LEN As Long = 40
Private Const WD_UNDEF As Long = 9999999

' the open batch of marks (one document at a time)
Private mDoc As Document
Private mReg As Object          ' the registry {"v":1,"marks":Collection}
Private mRegKeys As Object      ' kind|hash -> True
Private mRegDirty As Boolean
Private mRegDrop As Boolean     ' ClearMarks: the registry is deleted at the end of the batch
Private mClearing As Boolean    ' a ClearMarks batch: a failed registry save keeps the (stale) old registry
Private mHit As Object          ' ClearMarks: index of each registry entry a cleared run covered -> True
Private mWritten As Collection  ' Array(range, value before) of every assignment (review M3: taken back on failure)
Private mLabel As String        ' the action named in msg.err.command
Private mOpen As Boolean        ' the undo record is open and Track Changes paused
Private mUndoOpen As Boolean
Private mTrackSet As Boolean
Private mWrites As Long         ' NoProofing assignments of the batch
Private mLastWrites As Long     ' ... of the last batch (SK_EYD_LastMarkWrites)

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

' ---------- the exclusion dictionary (Task 26) ----------

' The words SkripsiKit writes into Word's exclusion dictionary (Word underlines them); Abaikan marks a
' finding only when its text is one of them.
Public Function EydLexWanted() As Collection
    ' TEMP stub: replaced by Task 26
    Set EydLexWanted = New Collection
End Function

' ---------- one batch of marks ----------

' Opens a batch of marks on doc; label names the action in msg.err.command. Raises when a batch is
' already open (review M5): a leaked batch would leave its undo record open and Track Changes paused.
Public Sub EydBeginMarks(ByVal doc As Document, Optional ByVal label As String = "eyd.marks")
    Dim e As Variant
    If Not mDoc Is Nothing Then Err.Raise vbObjectError + 625, "EydBeginMarks", "a batch of marks is already open"
    Set mReg = LoadReg(doc)
    Set mRegKeys = NewDict()
    For Each e In mReg("marks")
        If RegEntryOk(e) Then mRegKeys(CStr(e("k")) & "|" & CStr(e("h"))) = True
    Next e
    Set mHit = NewDict()
    Set mWritten = New Collection
    mLabel = label
    mRegDirty = False
    mRegDrop = False
    mClearing = False
    mOpen = False
    mUndoOpen = False
    mTrackSet = False
    mWrites = 0
    Set mDoc = doc                                      ' last: a failure above leaves no batch open
End Sub

' Ends the batch: the registry is saved (or deleted / trimmed after ClearMarks), the undo record closed
' and Track Changes resumed. failed (the caller's error), or a failed registry save of a marking batch
' (review M3: no mark may stay without its record), takes the batch's assignments back; a failed save
' also shows msg.err.command. Returns the number of assignments, or -1 when they were taken back.
Public Function EydEndMarks(Optional ByVal failed As Boolean = False) As Long
    Dim doc As Document, ok As Boolean, detail As String, label As String
    On Error Resume Next
    Set doc = mDoc
    ok = Not failed
    label = mLabel
    If Not doc Is Nothing Then
        If ok Then
            If mRegDrop Then
                If Len(DocVar(doc, NOPROOF_VAR)) > 0 Then doc.Variables(NOPROOF_VAR).Delete
            ElseIf mRegDirty Then
                If Not SaveReg(doc) Then
                    If Not mClearing And mWrites > 0 Then
                        ok = False
                        detail = NOPROOF_VAR & " could not be saved; the marks were taken back"
                    End If
                End If
            End If
        End If
        If Not ok Then RevertWrites doc
        If mUndoOpen Then EndUndo
        If mTrackSet Then doc.TrackRevisions = True
    End If
    If ok Then EydEndMarks = mWrites Else EydEndMarks = -1
    If ok Then mLastWrites = mWrites Else mLastWrites = 0
    Set mDoc = Nothing
    Set mReg = Nothing
    Set mRegKeys = Nothing
    Set mHit = Nothing
    Set mWritten = Nothing
    mOpen = False
    mUndoOpen = False
    mTrackSet = False
    mRegDirty = False
    mRegDrop = False
    mClearing = False
    If Len(detail) > 0 Then
        WriteLog "ERROR EYD: " & detail
        Notify T("msg.err.command", label, detail, SK_HomeDir()), True
    End If
End Function

' Takes the batch's assignments back: the batch is one undo record, so one Undo; then every piece that
' still differs (Word 2007: no record) gets its old value.
Private Sub RevertWrites(ByVal doc As Document)
    Dim x As Variant, r As Range
    On Error Resume Next
    If mWrites = 0 Then Exit Sub
    If mUndoOpen Then
        EndUndo
        mUndoOpen = False
        doc.Undo 1
    End If
    For Each x In mWritten
        Set r = x(0)
        If r.NoProofing <> x(1) Then r.NoProofing = x(1)
    Next x
End Sub

' Before the first assignment of a batch: Track Changes paused, one undo record opened.
Private Sub OpenWrite()
    If mOpen Then Exit Sub
    mOpen = True
    If mDoc.TrackRevisions Then
        mDoc.TrackRevisions = False
        mTrackSet = True
    End If
    mUndoOpen = BeginUndo(MARK_UNDO)
End Sub

' One mark of kind on rng (zone, ignore, skip, data); a range over several paragraphs is marked per
' paragraph, so each paragraph's piece has its own registry entry (ClearMarks and the F51 notice match
' runs by text). A piece that already reads marked, wholly or in part (wdUndefined), is left alone: no
' assignment, no registry entry. Opens its own batch when none is open. Errors go to the caller.
Public Sub MarkNoProof(ByVal doc As Document, ByVal rng As Range, ByVal kind As String)
    Dim own As Boolean, en As Long, ed As String, p As Paragraph, piece As Range, a As Long, b As Long
    If doc Is Nothing Or rng Is Nothing Then Exit Sub
    On Error GoTo Fail
    If mDoc Is Nothing Then
        EydBeginMarks doc, KindLabel(kind)
        own = True
    End If
    If rng.End > rng.Start Then
        If rng.Paragraphs.Count > 1 Then                ' one piece (and registry entry) per paragraph
            For Each p In rng.Paragraphs
                Set piece = p.Range
                a = piece.Start
                b = piece.End
                If a < rng.Start Then a = rng.Start
                If b > rng.End Then b = rng.End
                If b > a Then
                    piece.SetRange a, b
                    MarkPiece piece, kind
                End If
            Next p
        Else
            MarkPiece rng, kind
        End If
    End If
    If own Then EydEndMarks
    Exit Sub
Fail:
    en = Err.Number
    ed = Err.Description
    If own Then EydEndMarks True
    Err.Raise en, "MarkNoProof", ed
End Sub

Private Sub MarkPiece(ByVal r As Range, ByVal kind As String)
    If IsMarked(r) Then Exit Sub
    OpenWrite
    r.NoProofing = True
    mWritten.Add Array(r.Duplicate, 0)
    mWrites = mWrites + 1
    FailPoint "eyd.mark"
    AddReg kind, r.Text
End Sub

' The action a batch of kind belongs to (msg.err.command).
Private Function KindLabel(ByVal kind As String) As String
    Select Case kind
    Case "zone": KindLabel = "eyd.check"
    Case "skip": KindLabel = "eyd.skipMark"
    Case "data": KindLabel = "eyd.markData"
    Case Else: KindLabel = "eyd.ignore"
    End Select
End Function

' "Marked" is anything but False: True, or wdUndefined on a range with marked and unmarked text.
Private Function IsMarked(ByVal r As Range) As Boolean
    IsMarked = (r.NoProofing <> 0)
End Function

' ---------- the registry ----------

Private Function LoadReg(ByVal doc As Document) As Object
    Dim s As String, d As Object
    s = DocVar(doc, NOPROOF_VAR)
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
    If Not d.Exists("marks") Then Set d("marks") = New Collection
    If Not IsObject(d("marks")) Then Set d("marks") = New Collection
    If TypeName(d("marks")) <> "Collection" Then Set d("marks") = New Collection
    Set LoadReg = d
End Function

Private Function RegEntryOk(ByVal e As Variant) As Boolean
    If Not IsObject(e) Then Exit Function
    If TypeName(e) <> "Dictionary" Then Exit Function
    If Not (e.Exists("k") And e.Exists("h") And e.Exists("t")) Then Exit Function
    If IsObject(e("k")) Or IsObject(e("h")) Or IsObject(e("t")) Then Exit Function
    RegEntryOk = True
End Function

Private Sub AddReg(ByVal kind As String, ByVal text As String)
    Dim e As Object, key As String
    key = kind & "|" & TextHash(text)
    If mRegKeys.Exists(key) Then Exit Sub
    Set e = NewDict()
    e("k") = kind
    e("h") = TextHash(text)
    e("t") = Left$(text, T_LEN)
    mReg("marks").Add e
    mRegKeys(key) = True
    mRegDirty = True
End Sub

' Writes the registry; True only when it reads back equal (protection, the DocVar size limit).
Private Function SaveReg(ByVal doc As Document) As Boolean
    Dim v As String
    On Error GoTo Fail
    FailPoint "eyd.marks.save"
    v = JsonConverter.ConvertToJson(mReg)
    On Error Resume Next
    doc.Variables(NOPROOF_VAR).Value = v
    If Err.Number <> 0 Then
        Err.Clear
        doc.Variables.Add NOPROOF_VAR, v
    End If
    SaveReg = (Err.Number = 0)
    If SaveReg Then SaveReg = (DocVar(doc, NOPROOF_VAR) = v)
    If Not SaveReg Then WriteLog "WARN  EYD: " & NOPROOF_VAR & " not saved (" & Len(v) & " chars)"
    Exit Function
Fail:
    WriteLog "WARN  EYD: " & NOPROOF_VAR & " not saved (" & Err.Number & " " & Err.Description & ")"
    SaveReg = False
End Function

' A run of text is ours when its TextHash is in the registry or its text starts with a registry t.
' loose (the F51 notice): leading and trailing blanks and paragraph marks are ignored on both sides,
' because the extraction trims each NoProofing run.
Private Function RegHas(ByVal reg As Object, ByVal text As String, ByVal loose As Boolean) As Boolean
    Dim e As Variant, h As String, t As String, x As String
    h = TextHash(text)
    If loose Then x = TrimWs(text) Else x = text
    For Each e In reg("marks")
        If RegEntryOk(e) Then
            If CStr(e("h")) = h Then RegHas = True: Exit Function
            If loose Then t = TrimWs(CStr(e("t"))) Else t = CStr(e("t"))
            If Len(t) > 0 Then
                If Left$(x, Len(t)) = t Then RegHas = True: Exit Function
            End If
        End If
    Next e
End Function

Private Function TrimWs(ByVal s As String) As String
    Dim a As Long, b As Long, c As Long
    a = 1
    b = Len(s)
    Do While a <= b
        c = AscW(Mid$(s, a, 1))
        If c <> 32 And c <> 9 And c <> 13 And c <> 11 And c <> 160 Then Exit Do
        a = a + 1
    Loop
    Do While b >= a
        c = AscW(Mid$(s, b, 1))
        If c <> 32 And c <> 9 And c <> 13 And c <> 11 And c <> 160 Then Exit Do
        b = b - 1
    Loop
    If b >= a Then TrimWs = Mid$(s, a, b - a + 1)
End Function

' ---------- eyd.check: the bibliography zone (P8, owner decision 10.2) ----------

' Marks every main-story paragraph of the last full check of doc with skipWhy pustaka (the paragraph
' with its mark). Nothing on a protected document (F41: the check still runs, no mark, no message) and,
' silently, nothing on a read-only one (review M6: it could not be saved in place). Called by eyd.check
' only.
Public Sub MarkZones(ByVal doc As Document)
    Dim m As Object, it As Variant, r As Range, en As Long, ed As String, began As Boolean
    If doc Is Nothing Then Exit Sub
    On Error GoTo Fail
    If doc.ProtectionType <> wdNoProtection Then Exit Sub
    If doc.ReadOnly Then Exit Sub
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Sub
    EydBeginMarks doc, "eyd.check"
    began = True
    For Each it In m("entries")
        If it("story") = "m" And it("skipWhy") = "pustaka" Then
            Set r = EydStoryRange(doc, "m", CLng(it("start")), CLng(it("end")))
            If Not r Is Nothing Then MarkNoProof doc, r, "zone"
        End If
    Next it
    began = False
    EydEndMarks
    Exit Sub
Fail:
    en = Err.Number
    ed = Err.Description
    If began Then EydEndMarks True
    WriteLog "WARN  EYD: bibliography zone not marked (" & en & " " & ed & ")"
End Sub

' F51: True when the NoProofing placeholders of the last full check hold at least half of the checkable
' words (npWords over the checked paragraphs and the wholly marked ones, skipWhy data, divided by those
' npWords plus the engine's counted words) and those runs are not SkripsiKit's own (registry). The
' check never removes the user's marks itself (spec 10.8).
Public Function EydMostlyNoProof(ByVal doc As Document) As Boolean
    Dim m As Object, it As Variant, np As Long, w As Long, reg As Object, own As Long
    On Error GoTo Fail
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    For Each it In m("entries")
        If Counted(it) Then
            np = np + CLng(it("npWords"))
            w = w + CLng(it("words"))
        End If
    Next it
    If np = 0 Or np < w Then Exit Function
    Set reg = LoadReg(doc)
    If reg("marks").Count > 0 Then                      ' a paragraph with a run of ours does not count
        For Each it In m("entries")
            If Counted(it) Then
                If CLng(it("npWords")) > 0 Then
                    If HasOwnRun(doc, it, reg) Then own = own + CLng(it("npWords"))
                End If
            End If
        Next it
        np = np - own
        If np = 0 Or np < w Then Exit Function
    End If
    EydMostlyNoProof = True
    Exit Function
Fail:
    EydMostlyNoProof = False
End Function

Private Function Counted(ByVal it As Object) As Boolean
    If it("zone") <> "skip" Then
        Counted = True
    ElseIf it("skipWhy") = "data" Then
        Counted = True
    End If
End Function

' Any NoProofing placeholder (ph kind N) of entry it whose text is in the registry.
Private Function HasOwnRun(ByVal doc As Document, ByVal it As Object, ByVal reg As Object) As Boolean
    Dim g() As String, h() As String, i As Long, r As Range
    g = Split(CStr(it("ph")), ";")
    For i = 0 To UBound(g)
        If Len(g(i)) > 0 Then
            h = Split(g(i), ":")
            If h(3) = "N" Then
                Set r = EydStoryRange(doc, CStr(it("story")), CLng(h(1)), CLng(h(2)))
                If Not r Is Nothing Then
                    If RegHas(reg, r.Text, True) Then HasOwnRun = True: Exit Function
                End If
            End If
        End If
    Next i
End Function

' ---------- "Hapus tanda abaikan" ----------

' Removes every SkripsiKit mark (registry match) in the main text, footnotes and endnotes (R1; headers,
' footers and text boxes are left alone). Only the registry entries a cleared run covered leave the
' registry (review M7): an entry whose run survived (a Find hit that starts with the user's own mark)
' stays; an empty registry is deleted. Without a registry (pasted text) it asks once with the number of
' marked runs in the main text; Yes clears all of them. Returns the number of runs cleared, or -1 when
' the user said No.
Public Function ClearMarks(ByVal doc As Document) As Long
    Dim n As Long, runs As Collection, sr As Range, s2 As Range, en As Long, ed As String, began As Boolean
    If doc Is Nothing Then Exit Function
    On Error GoTo Fail
    If Len(DocVar(doc, NOPROOF_VAR)) = 0 Then
        Set sr = doc.StoryRanges(wdMainTextStory)
        Set runs = FindRuns(sr, sr.Start, sr.End)
        If runs.Count = 0 Then Exit Function
        If Not Ask(T("msg.eyd.clearAllAsk", runs.Count)) Then
            ClearMarks = -1
            Exit Function
        End If
        EydBeginMarks doc, "eyd.clearMarks"
        began = True
        mClearing = True
        n = ClearRuns(sr, runs, Nothing)
    Else
        EydBeginMarks doc, "eyd.clearMarks"
        began = True
        mClearing = True
        For Each sr In doc.StoryRanges
            Select Case sr.StoryType
            Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory
                Set s2 = sr
                Do While Not s2 Is Nothing
                    n = n + ClearRuns(s2, FindRuns(s2, s2.Start, s2.End), mReg)
                    Set s2 = s2.NextStoryRange
                Loop
            End Select
        Next sr
        DropHitEntries
    End If
    began = False
    EydEndMarks
    ClearMarks = n
    Exit Function
Fail:
    en = Err.Number
    ed = Err.Description
    If began Then EydEndMarks True
    Err.Raise en, "ClearMarks", ed
End Function

' The SkripsiKit marks wholly inside [lo, hi) of story sr; the entries they cover leave the registry.
' Opens its own batch.
Public Function EydClearMarksIn(ByVal doc As Document, ByVal sr As Range, ByVal lo As Long, ByVal hi As Long) As Long
    Dim en As Long, ed As String, began As Boolean
    On Error GoTo Fail
    EydBeginMarks doc, "eyd.clearMarks"
    began = True
    mClearing = True
    EydClearMarksIn = ClearRuns(sr, FindRuns(sr, lo, hi), mReg)
    DropHitEntries
    began = False
    EydEndMarks
    Exit Function
Fail:
    en = Err.Number
    ed = Err.Description
    If began Then EydEndMarks True
    Err.Raise en, "EydClearMarksIn", ed
End Function

' Review M7: keeps the registry entries no cleared run covered; none left deletes the registry.
Private Sub DropHitEntries()
    Dim kept As New Collection, e As Variant, i As Long
    If mHit.Count = 0 Then Exit Sub
    For Each e In mReg("marks")
        i = i + 1
        If RegEntryOk(e) And Not mHit.Exists(i) Then kept.Add e
    Next e
    If kept.Count = 0 Then
        mRegDrop = True
    Else
        Set mReg("marks") = kept
        mRegDirty = True
    End If
End Sub

' Notes (mHit) every registry entry the cleared run text covers: equal hash, or its t inside the text
' (adjacent marked runs come back as one hit).
Private Sub NoteHits(ByVal text As String)
    Dim e As Variant, i As Long, h As String
    h = TextHash(text)
    For Each e In mReg("marks")
        i = i + 1
        If RegEntryOk(e) Then
            If CStr(e("h")) = h Then
                mHit(i) = True
            ElseIf Len(CStr(e("t"))) > 0 Then
                If InStr(1, text, CStr(e("t")), vbBinaryCompare) > 0 Then mHit(i) = True
            End If
        End If
    Next e
End Sub

' The marked runs of story sr that lie wholly inside [lo, hi), as Array(start, end). Find.NoProofing
' searches the whole story (never a range inside one run) and every hit is bound-checked; adjacent
' marked runs may come back as one hit. A story that is marked as a whole is one run (Find cannot
' report a run equal to its search range).
Private Function FindRuns(ByVal sr As Range, ByVal lo As Long, ByVal hi As Long) As Collection
    Dim out As New Collection, r As Range, lastEnd As Long, v As Long, en As Long, ed As String
    Set FindRuns = out
    If sr.End <= sr.Start Then Exit Function
    v = sr.NoProofing
    If v <> 0 And v <> WD_UNDEF Then
        If sr.Start >= lo And sr.End <= hi Then out.Add Array(sr.Start, sr.End)
        Exit Function
    End If
    If v = 0 Then Exit Function                         ' nothing marked in the story
    Set r = sr.Duplicate
    On Error GoTo Fail
    With r.Find
        .ClearFormatting
        .Text = ""
        .Replacement.Text = ""
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        .NoProofing = True
    End With
    lastEnd = -1
    Do While r.Find.Execute
        If r.End <= r.Start Or r.End <= lastEnd Then Exit Do
        If r.Start >= lo And r.End <= hi Then out.Add Array(r.Start, r.End)
        If r.Start >= hi Then Exit Do
        lastEnd = r.End
        r.Collapse wdCollapseEnd
    Loop
    ResetFind r
    Exit Function
Fail:
    en = Err.Number
    ed = Err.Description
    ResetFind r                                         ' review M5: also when Execute raised
    Err.Raise en, "FindRuns", ed
End Function

' Find settings are shared with the user's Find dialog: the formatting search is cleared again.
Private Sub ResetFind(ByVal r As Range)
    On Error Resume Next
    r.Find.ClearFormatting
    r.Find.Format = False
End Sub

' Clears the runs of story sr whose text is in reg (reg Nothing: every run). The number cleared.
Private Function ClearRuns(ByVal sr As Range, ByVal runs As Collection, ByVal reg As Object) As Long
    Dim x As Variant, r As Range
    For Each x In runs
        Set r = sr.Duplicate
        r.SetRange x(0), x(1)
        If reg Is Nothing Then
            ClearOne r
            ClearRuns = ClearRuns + 1
        ElseIf RegHas(reg, r.Text, False) Then
            NoteHits r.Text
            ClearOne r
            ClearRuns = ClearRuns + 1
        End If
    Next x
End Function

Private Sub ClearOne(ByVal r As Range)
    If r.NoProofing = 0 Then Exit Sub
    OpenWrite
    r.NoProofing = False
    mWritten.Add Array(r.Duplicate, True)
    mWrites = mWrites + 1
End Sub

' ---------- actions ----------

' eyd.skipMark (kind skip, "Lewati pemeriksaan") and eyd.markData (kind data, Task 32): marks the
' selection, or the paragraph of a collapsed selection, in the main text, a footnote or an endnote.
' A protected document shows msg.eyd.markProtected and changes nothing (F41). The paragraphs it touches
' are re-checked in the model at once, so their findings go (no tick, R3).
Public Function SK_EYD_MarkSelection(ByVal kind As String) As Boolean
    Dim doc As Document, r As Range, st As Long, ed As String, began As Boolean
    If kind <> "skip" And kind <> "data" Then Exit Function
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    If Documents.Count = 0 Then Exit Function
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.markProtected")
        Exit Function
    End If
    Set r = Selection.Range.Duplicate
    st = r.StoryType
    If st <> wdMainTextStory And st <> wdFootnotesStory And st <> wdEndnotesStory Then
        Notify T("msg.doc.notBody")
        Exit Function
    End If
    If r.End <= r.Start Then Set r = r.Paragraphs(1).Range
    gEydBusy = True
    On Error GoTo Fail
    EydBeginMarks doc, KindLabel(kind)
    began = True
    MarkNoProof doc, r, kind
    began = False
    If EydEndMarks() < 0 Then GoTo Done                 ' taken back; msg.err.command was shown
    ReCheckTouched doc, r
    SK_EYD_MarkSelection = True
Done:
    gEydBusy = False
    Exit Function
Fail:
    ed = Err.Number & " " & Err.Description
    If began Then EydEndMarks True
    WriteLog "ERROR EYD: mark not set (" & ed & ")"
    Notify T("msg.err.command", KindLabel(kind), ed, SK_HomeDir()), True   ' review M4
    Resume Done
End Function

' eyd.clearMarks: ClearMarks on the active document, then the number cleared (nothing after No).
Public Sub EydClearMarksAction()
    Dim doc As Document, n As Long, ed As String
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Sub
    End If
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.markProtected")
        Exit Sub
    End If
    gEydBusy = True
    On Error GoTo Fail
    n = ClearMarks(doc)
    gEydBusy = False
    If n >= 0 Then Notify T("msg.eyd.marksCleared", n)
    Exit Sub
Fail:
    ed = Err.Number & " " & Err.Description
    gEydBusy = False
    WriteLog "ERROR EYD: marks not cleared (" & ed & ")"
    Notify T("msg.err.command", "eyd.clearMarks", ed, SK_HomeDir()), True
End Sub

' The model entries of r's story kind that overlap r are re-checked (EydUpdateModel, no length change).
Private Sub ReCheckTouched(ByVal doc As Document, ByVal r As Range)
    Dim m As Object, it As Variant, kind As String, touched As Object
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Sub
    Select Case r.StoryType
    Case wdFootnotesStory: kind = "f"
    Case wdEndnotesStory: kind = "e"
    Case Else: kind = "m"
    End Select
    Set touched = NewDict()
    For Each it In m("entries")
        If Left$(CStr(it("story")), 1) = kind Then
            If CLng(it("start")) < r.End And r.Start < CLng(it("end")) Then Set touched(CStr(ObjPtr(it))) = it
        End If
    Next it
    If touched.Count > 0 Then EydUpdateModel doc, New Collection, touched
End Sub

' ---------- test hooks ----------

' Marks [a, b) of story (1 main, 2 footnotes, 3 endnotes, 7 primary header ...) of the active document
' as kind through MarkNoProof (its own batch); the number of assignments.
Public Function SK_EYD_MarkRange(ByVal story As Long, ByVal a As Long, ByVal b As Long, ByVal kind As String) As Long
    Dim r As Range
    Set r = ActiveDocument.StoryRanges(story).Duplicate
    r.SetRange a, b
    MarkNoProof ActiveDocument, r, kind
    SK_EYD_MarkRange = mLastWrites
End Function

Public Function SK_EYD_ClearMarks() As Long
    SK_EYD_ClearMarks = ClearMarks(ActiveDocument)
End Function

' The registered marks wholly inside [lo, hi) of the main text of the active document.
Public Function SK_EYD_ClearMarksIn(ByVal lo As Long, ByVal hi As Long) As Long
    SK_EYD_ClearMarksIn = EydClearMarksIn(ActiveDocument, ActiveDocument.StoryRanges(wdMainTextStory), lo, hi)
End Function

Public Sub SK_EYD_MarkZones()
    MarkZones ActiveDocument
End Sub

' NoProofing assignments of the last batch of marks.
Public Function SK_EYD_LastMarkWrites() As Long
    SK_EYD_LastMarkWrites = mLastWrites
End Function

Public Function SK_EYD_MostlyNoProof() As Boolean
    SK_EYD_MostlyNoProof = EydMostlyNoProof(ActiveDocument)
End Function
