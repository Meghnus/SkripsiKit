Attribute VB_Name = "modCekHasil"
Option Explicit

' Cek Format, part 3: the list of differences, its texts, going to a place, and the panel (frmCekFormat).
' mRows holds one Dictionary per kind of difference: id, kind, unit, exp (expected text), arg (title level name),
' vals (found text -> count), pl (Collection of places Array(story, start, end, first characters)). A place is
' found again by those first characters (PlaceRange), so a document edited meanwhile never jumps to a wrong one.

Private Const KIND_ORDER As String = "blankPage paper mTop mBottom mLeft mRight mirror bodyFont bodySize bodyLines bodyAlign " & _
    "bodyIndent headSize headBold headItalic headAlign headCaps headTyped pageFrontStyle pageFrontPos pageFrontNone " & _
    "pageBodyStyle pageBodyPos pageChapter capTyped capTable capFigure capAlign bibHang bibLines bibGap " & _
    "noteSize noteRestart tocMissing tocError"

Private mKinds As Object                         ' id -> row, while checking
Private mRows As Collection                      ' the last check, Nothing = none
Private mNotes As Collection
Private mDoc As Document                         ' ... its document
Private mEnd As Long                             ' ... the length of its text then
Private mName As String
Private mChosen As Boolean
Private mNoChapter As Boolean
Private mBody As Long                            ' body paragraphs compared
Private mStages As Object                        ' stage -> milliseconds
Private mStage As String
Private mStageAt As Single
Private mLoaded As Boolean                       ' frmCekFormat is open (never in quiet mode)

' ---------- filled by the check ----------

Public Sub CekBegin(ByVal profileName As String, ByVal chosen As Boolean)
    Set mKinds = CreateObject("Scripting.Dictionary")
    Set mStages = CreateObject("Scripting.Dictionary")
    Set mRows = Nothing
    Set mNotes = New Collection
    Set mDoc = Nothing
    mName = profileName
    mChosen = chosen
    mBody = 0
    mStage = ""
End Sub

' The check goes on to stage nm: for the error log (gStep) and the time each stage took.
Public Sub CekStage(ByVal nm As String)
    Dim ms As Double
    gStep = "cek." & nm
    ms = (Timer - mStageAt) * 1000#
    If ms < 0 Then ms = ms + 86400000#               ' midnight
    If Len(mStage) > 0 Then mStages(mStage) = CLng(mStages(mStage) + ms)
    mStage = nm
    mStageAt = Timer
End Sub

' One place where kind differs. lv = title level (one row per level), 0 for the others.
Public Sub AddDev(ByVal kind As String, ByVal unit As String, ByVal found As String, ByVal expected As String, _
                  ByVal place As Variant, Optional ByVal lv As Long = 0)
    Dim d As Object, id As String
    id = kind
    If lv > 0 Then id = kind & "." & lv
    If Not mKinds.Exists(id) Then
        Set d = CreateObject("Scripting.Dictionary")
        d("id") = id
        d("kind") = kind
        d("unit") = unit
        d("exp") = expected
        d("arg") = ""
        If lv = 1 Then d("arg") = T("cek.level.1")
        If lv > 1 Then d("arg") = T("cek.level.n", lv)
        Set d("vals") = CreateObject("Scripting.Dictionary")
        Set d("pl") = New Collection
        Set mKinds(id) = d
    End If
    Set d = mKinds(id)
    d("vals")(found) = d("vals")(found) + 1
    d("pl").Add place
End Sub

Public Sub AddNote(ByVal text As String)
    mNotes.Add text
End Sub

Public Sub CekBodyCount(ByVal n As Long)
    mBody = n
End Sub

' The check is done: the rows in their fixed order, then the panel (quiet mode: a message).
Public Sub CekShow(ByVal doc As Document)
    Dim k As Variant, lv As Long
    CekStage ""
    Set mRows = New Collection
    For Each k In Split(KIND_ORDER, " ")
        If mKinds.Exists(k) Then mRows.Add mKinds(k)
        For lv = 1 To 9
            If mKinds.Exists(k & "." & lv) Then mRows.Add mKinds(k & "." & lv)
        Next lv
    Next k
    AddNote T("cek.note.fixed")
    mNoChapter = (gFirstChapter < 0)
    Set mDoc = doc
    mEnd = doc.Content.End
    If SK_IsQuiet() Then
        Notify CekText()
        Exit Sub
    End If
    NoteMessage CekText()
    If mLoaded Then
        frmCekFormat.Refill
    Else
        Load frmCekFormat                            ' UserForm_Initialize fills it
        mLoaded = True
        PlacePanel frmCekFormat
    End If
    If Not frmCekFormat.Visible Then frmCekFormat.Show vbModeless
    frmCekFormat.FocusList
End Sub

' The check stopped on an error: no half-made list stays.
Public Sub CekFailed()
    Set mRows = Nothing
    On Error Resume Next
    If mLoaded Then frmCekFormat.Refill
End Sub

' A layout Word finishes meanwhile may raise the changed flag by itself; reading and selecting change nothing.
Public Sub CekKeepSaved(ByVal doc As Document, ByVal wasSaved As Boolean)
    On Error Resume Next
    If wasSaved And Not doc.Saved Then doc.Saved = True
End Sub

' ---------- texts ----------

' "Spasi baris isi 1,5, seharusnya 2 (37 paragraf)"; up to three different values, the most frequent first.
Public Function CekRowText(ByVal row As Long) As String
    Dim d As Object, vals As Object, k As Variant, best As String, most As Long, found As String, n As Long, used As Object
    Set d = mRows(row)
    Set vals = d("vals")
    Set used = CreateObject("Scripting.Dictionary")
    For n = 1 To 3
        most = 0
        For Each k In vals.Keys
            If vals(k) > most And Not used.Exists(k) Then best = k: most = vals(k)
        Next k
        If most = 0 Then Exit For
        used(best) = True
        If n > 1 Then found = found & " / "
        found = found & best
    Next n
    If vals.Count > 3 Then found = found & " / ..."
    CekRowText = T("cek.k." & d("kind"), found, d("exp"), d("arg"))
    If d("unit") <> "doc" Then CekRowText = CekRowText & " (" & T("cek.n." & d("unit"), d("pl").Count) & ")"
End Function

' The one hint of a row: which button fixes it.
Public Function CekRowHint(ByVal row As Long) As String
    CekRowHint = T("cek.fix." & mRows(row)("kind"))
End Function

Public Function CekRowCount() As Long
    If Not mRows Is Nothing Then CekRowCount = mRows.Count
End Function

Public Function CekPlaceCount(ByVal row As Long) As Long
    CekPlaceCount = mRows(row)("pl").Count
End Function

Public Function CekNeedsSetup() As Boolean
    CekNeedsSetup = (Not mRows Is Nothing And Not mChosen)
End Function

' Which guideline and how many kinds; a clean result is never called more than "nothing found in what was checked".
Public Function CekSummary() As String
    If mRows Is Nothing Then Exit Function
    If mRows.Count = 0 Then CekSummary = T("cek.sum.none", mName) Else CekSummary = T("cek.sum.found", mRows.Count, mName)
    If Not mChosen Then CekSummary = CekSummary & " " & T("cek.sum.noProfile", mName)
    If mNoChapter Then CekSummary = CekSummary & " " & T("cek.sum.noChapter")
End Function

' What was not checked, one line each.
Public Function CekNotes() As String
    Dim v As Variant
    If mRows Is Nothing Then Exit Function
    For Each v In mNotes
        If Len(CekNotes) > 0 Then CekNotes = CekNotes & vbCr
        CekNotes = CekNotes & "- " & v
    Next v
End Function

Private Function CekText() As String
    Dim i As Long
    CekText = CekSummary()
    For i = 1 To CekRowCount()
        CekText = CekText & vbCr & "- " & CekRowText(i)
    Next i
    CekText = CekText & vbCr & T("cek.notChecked") & vbCr & CekNotes()
End Function

' ---------- going to a place ----------

' Selects place k of row; "" when done, else why not (the document closed or changed since the check).
Public Function CekGo(ByVal row As Long, ByVal k As Long) As String
    Dim r As Range, nm As String, wasSaved As Boolean
    On Error GoTo Gone
    CekGo = T("cek.panel.closed")
    nm = mDoc.FullName                               ' an error when the document is closed
    CekGo = T("cek.panel.changed")
    Set r = PlaceRange(mRows(row)("pl")(k))
    If r Is Nothing Then Exit Function
    wasSaved = mDoc.Saved
    If ActiveDocument.FullName <> nm Then mDoc.Activate
    r.Select
    ActiveWindow.ScrollIntoView r, True
    CekKeepSaved mDoc, wasSaved
    CekGo = ""
    Exit Function
Gone:
    WriteLog "WARN  Cek Format: place not shown (" & Err.Number & " " & Err.Description & ")"
End Function

' The place at its old position, or moved by the length the text gained or lost since; Nothing when neither
' starts with the same characters.
Private Function PlaceRange(ByVal a As Variant) As Range
    Dim r As Range, whole As Range, shift As Variant
    If a(0) = "f" Then Set whole = mDoc.StoryRanges(wdFootnotesStory) Else Set whole = mDoc.Content
    Set r = whole.Duplicate
    For Each shift In Array(0, mDoc.Content.End - mEnd)
        If a(1) + shift >= whole.Start And a(2) + shift <= whole.End Then
            r.SetRange a(1) + shift, a(2) + shift
            If Snippet(r) = a(3) Then
                If r.End - 1 > r.Start Then r.MoveEnd wdCharacter, -1        ' not the paragraph mark
                Set PlaceRange = r
                Exit Function
            End If
        End If
    Next shift
End Function

' ---------- the panel (frmCekFormat) ----------

' From the form's QueryClose; also lets go of the document.
Public Sub CekPanelClosed()
    If mLoaded Then Set mDoc = Nothing
    mLoaded = False
End Sub

Public Sub CekClosePanel()
    If mLoaded Then Unload frmCekFormat
End Sub

' "Cek ulang": the document of the list again when it is still open, else the active one. True when the open
' panel was refilled by the check (a test's own form is not the open panel).
Public Function CekAgain() As Boolean
    On Error Resume Next
    mDoc.Activate
    On Error GoTo 0
    SK_Run "format.check"
    CekAgain = mLoaded
End Function

' ---------- test hooks ----------

' JSON of the last check: {profile, chosen, summary, body, stages {name: ms}, notes, rows: [{id, text, hint,
' places: [[story, start, end, first characters]]}]}.
Public Function SK_CekJson() As String
    Dim d As Object, rows As New Collection, r As Object, i As Long
    If mRows Is Nothing Then Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    d("profile") = mName
    d("chosen") = mChosen
    d("summary") = CekSummary()
    d("body") = mBody
    Set d("stages") = mStages
    Set d("notes") = mNotes
    For i = 1 To mRows.Count
        Set r = CreateObject("Scripting.Dictionary")
        r("id") = mRows(i)("id")
        r("text") = CekRowText(i)
        r("hint") = CekRowHint(i)
        Set r("places") = mRows(i)("pl")
        rows.Add r
    Next i
    Set d("rows") = rows
    SK_CekJson = JsonConverter.ConvertToJson(d)
End Function

' CekGo on the last check: its message ("" = the place is selected).
Public Function SK_CekGo(ByVal row As Long, ByVal k As Long) As String
    SK_CekGo = CekGo(row, k)
End Function
