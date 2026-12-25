Attribute VB_Name = "modRemap"
Option Explicit

Public gRemapBusy As Boolean      ' a remap scan runs (its DoEvents): document commands wait
Private mKept As Collection       ' RemapKeep: one scan handed to the next step
Private mKeptDoc As String        ' ... of this document (FullName)
Private mKeptEnd As Long          ' ... while its text is this long
Private mKeptAt As Single         ' ... taken at this Timer (used within 120 s)
Private mScans As Long            ' test hook: full scans run (SK_RemapScanCount)
Private mSkipNames As Object      ' SkipNames during one scan
Private mPos As Object            ' paragraph index -> start position of every preview item of the last scan

Private Const MAX_LEN As Long = 200

Public Function IsNonChapterTitle(ByVal t As String) As Boolean
    Dim x As Variant
    t = UCase$(Trim$(t))
    If Right$(t, 1) = ":" Then t = Trim$(Left$(t, Len(t) - 1))
    For Each x In Array("KATA PENGANTAR", "PRAKATA", "ABSTRAK", "ABSTRACT", "INTISARI", "DAFTAR ISI", _
                        "DAFTAR TABEL", "DAFTAR GAMBAR", "DAFTAR LAMPIRAN", "DAFTAR SINGKATAN", _
                        "DAFTAR ISTILAH", "DAFTAR SIMBOL", "DAFTAR PUSTAKA", "REFERENSI", "LAMPIRAN", _
                        "LEMBAR PENGESAHAN", "HALAMAN PENGESAHAN", "LEMBAR PERSETUJUAN", _
                        "HALAMAN PERSETUJUAN", "PERNYATAAN", "PERNYATAAN KEASLIAN", "MOTTO", _
                        "PERSEMBAHAN", "RIWAYAT HIDUP", "DAFTAR RIWAYAT HIDUP", "HALAMAN JUDUL")
        If t = x Then IsNonChapterTitle = True: Exit Function
    Next x
End Function

' The styles a remap never touches (non-chapter title, cover, caption, TOC 1-9), read once per scan
' (owner 2026-11-27: eleven style lookups per paragraph).
Private Function SkipNames(ByVal doc As Document) As Object
    Dim d As Object, i As Long
    If Not mSkipNames Is Nothing Then Set SkipNames = mSkipNames: Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    d(ST_NONCHAPTER) = True
    d(ST_COVER) = True
    d(doc.Styles(wdStyleCaption).NameLocal) = True
    For i = 1 To 9
        d(doc.Styles(-19 - i).NameLocal) = True
    Next i
    Set SkipNames = d
End Function

' A table cell, without Range.Information: in a visible Word in Print Layout, Information made Word lay
' out the pages for every paragraph (owner 2026-11-27: a 350-page book, more than 4 minutes "Not
' Responding"; 7 s hidden).
Private Function InTable(ByVal para As Paragraph) As Boolean
    InTable = (para.Range.Tables.Count > 0)
End Function

Private Function ShouldSkip(ByVal doc As Document, ByVal para As Paragraph) As Boolean
    If para.Format.OutlineLevel <> wdOutlineLevelBodyText Then ShouldSkip = True: Exit Function   ' .Format: the
    ' Paragraph's own OutlineLevel is slow per call in a visible Word on a long document
    If SkipNames(doc).Exists(ParaStyleName(para)) Then ShouldSkip = True: Exit Function
    If InTable(para) Then ShouldSkip = True: Exit Function
    If para.Range.Fields.Count > 0 Then ShouldSkip = True
End Function

Private Function BlankText(ByVal t As String) As Boolean
    t = Replace(t, vbCr, "")
    t = Replace(t, Chr$(7), "")
    t = Replace(t, Chr$(11), "")
    t = Replace(t, Chr$(160), "")
    t = Replace(t, " ", "")
    t = Replace(t, vbTab, "")
    BlankText = (Len(t) = 0)
End Function

' Conservative "looks like a heading title" guard (Ruling R16).
Public Function TitleOk(ByVal t As String) As Boolean
    Dim c As String, i As Long
    t = Trim$(Replace(t, Chr$(11), " "))
    If Len(t) = 0 Or Len(t) > 100 Then Exit Function
    c = Left$(t, 1)
    If Not (c Like "[A-Z]") Then Exit Function
    c = Right$(t, 1)
    If c = "." Or c = "!" Or c = "?" Or c = ";" Or c = "," Then Exit Function
    For i = 1 To Len(t) - 2
        If Mid$(t, i, 2) = ". " Then
            If Mid$(t, i + 2, 1) Like "[A-Z]" Then Exit Function
        End If
    Next i
    TitleOk = True
End Function

Public Function MarkerOk(ByVal marker As String) As Boolean
    Dim segs() As String, k As Long
    marker = Trim$(marker)
    If Right$(marker, 1) = "." Then marker = Left$(marker, Len(marker) - 1)
    segs = Split(marker, ".")
    For k = 0 To UBound(segs)
        If Len(segs(k)) < 1 Or Len(segs(k)) > 2 Then Exit Function
    Next k
    MarkerOk = True
End Function

Public Function IsTimeUnit(ByVal title As String) As Boolean
    Dim w As String
    title = UCase$(Trim$(title))
    w = Split(title & " ", " ")(0)            ' whole first word: "Wibawa Guru" is a title, "WIB peserta" is not
    If Right$(w, 1) = "," Or Right$(w, 1) = "." Then w = Left$(w, Len(w) - 1)
    IsTimeUnit = (w = "WIB" Or w = "WITA" Or w = "WIT")
End Function

' Title level of a lettered/numbered marker; 0 = the preset has no such level (angka has no "A.").
Public Function LetterLevel(ByVal kind As String, ByVal preset As String) As Long
    If preset = "angka" Then
        Select Case kind
            Case "NUMDOT": LetterLevel = 2
            Case "LOWLETTER": LetterLevel = 3
            Case "NUMPAREN": LetterLevel = 4
            Case "LETPAREN": LetterLevel = 5
        End Select
        Exit Function
    End If
    Select Case kind
        Case "UPLETTER": LetterLevel = 2
        Case "NUMDOT": LetterLevel = 3
        Case "LOWLETTER": LetterLevel = 4
        Case "NUMPAREN": LetterLevel = 5
        Case "LETPAREN": LetterLevel = 6
    End Select
End Function

Private Function NextIsMergeable(ByVal doc As Document, ByVal para As Paragraph) As Boolean
    Dim nx As Paragraph, t As String
    Set nx = para.Next                                   ' Paragraphs(idx + 1) walks from the document start
    If nx Is Nothing Then Exit Function
    t = nx.Range.Text
    If BlankText(t) Then Exit Function
    If ShouldSkip(doc, nx) Then Exit Function
    t = Replace(Replace(t, vbCr, ""), Chr$(11), " ")
    If Len(t) >= MAX_LEN Then Exit Function
    If Split(ParseManualNumber(t), "|")(0) <> "NONE" Then Exit Function
    If IsNonChapterTitle(t) Then Exit Function
    NextIsMergeable = TitleOk(t)
End Function

' Heading level 1-9 when para has a built-in Heading style, else 0.
Private Function HeadingLevelOf(ByVal para As Paragraph, ByRef names() As String) As Long
    Dim nm As String, k As Long
    nm = ParaStyleName(para)
    For k = 1 To 9
        If nm = names(k) Then HeadingLevelOf = k: Exit Function
    Next k
End Function

' Ruling R26: a paragraph that already has a Heading style but starts with a typed number
' ("BAB I PENDAHULUAN" in Heading 1, "1.1 Latar" in Heading 2) shows a doubled number once the
' heading styles are numbered; a Heading 1 that is really a non-chapter title ("KATA PENGANTAR")
' would be numbered as a chapter. Returns the preview item, or "" when the paragraph is fine.
Private Function HeadingItem(ByVal doc As Document, ByVal para As Paragraph, ByVal idx As Long, _
                             ByVal level As Long, ByRef names() As String) As String
    Dim t As String, info() As String, rest As String, nx As Paragraph, nt As String
    If InTable(para) Then Exit Function
    t = Trim$(Replace(Replace(para.Range.Text, vbCr, ""), Chr$(11), " "))
    If BlankText(t) Or Len(t) >= MAX_LEN Then Exit Function
    If level = 1 And IsNonChapterTitle(t) Then
        HeadingItem = idx & "|0|NONBAB|" & t
        Exit Function
    End If
    info = Split(ParseManualNumber(t), "|")
    If info(0) = "NONE" Then Exit Function
    rest = Trim$(Mid$(t, CLng(info(1)) + 1))
    If Len(rest) = 0 Then
        ' "BAB I" alone in Heading 1, title in the next paragraph (heading-styled or not)
        If level <> 1 Or info(0) <> "BAB" Then Exit Function
        Set nx = para.Next
        If nx Is Nothing Then Exit Function
        nt = Trim$(Replace(Replace(nx.Range.Text, vbCr, ""), Chr$(11), " "))
        If HeadingLevelOf(nx, names) = 1 And nx.Range.Fields.Count = 0 Then
            If BlankText(nt) Or Len(nt) >= MAX_LEN Then Exit Function
            If Split(ParseManualNumber(nt), "|")(0) <> "NONE" Or IsNonChapterTitle(nt) Then Exit Function
            If Not TitleOk(nt) Then Exit Function
        ElseIf Not NextIsMergeable(doc, para) Then
            Exit Function
        End If
        HeadingItem = idx & "|1|BABMERGE|" & t
        Exit Function
    End If
    If Not TitleOk(rest) Then Exit Function
    HeadingItem = idx & "|" & level & "|HNUM|" & t
End Function

' Owner 2026-11-27: on a 1,900-paragraph book "Rapikan judul lama dulu" scanned the whole document three
' times in a row (RemapFromChoice, DoRemap, frmRemap), about 7 s each with no repaint, and Word showed
' "Not Responding". One scan is kept for the next step (RemapKeep / RemapTake), and the scan shows its
' progress on the status bar with DoEvents; gRemapBusy keeps the other document commands out meanwhile.
Public Sub RemapKeep(ByVal doc As Document, ByVal items As Collection)
    Set mKept = items
    mKeptDoc = doc.FullName
    mKeptEnd = doc.Content.End
    mKeptAt = Timer
End Sub

' The kept scan of doc (used once; only for the same document, unchanged in length, within 120 s), else
' a fresh scan: a kept scan never outlives the step it was taken for.
Public Function RemapTake(ByVal doc As Document) As Collection
    Dim age As Single
    If Not mKept Is Nothing Then
        age = Timer - mKeptAt
        If age < 0 Then age = age + 86400
        If mKeptDoc = doc.FullName And mKeptEnd = doc.Content.End And age < 120 Then
            Set RemapTake = mKept
            Set mKept = Nothing
            Exit Function
        End If
    End If
    Set mKept = Nothing
    Set RemapTake = RemapPreview(doc)
End Function

Public Function SK_RemapScanCount() As Long
    SK_RemapScanCount = mScans
End Function

Private Sub ScanProgress(ByVal i As Long, ByVal n As Long)
    If SK_IsQuiet() Or n < 200 Then Exit Sub
    If i Mod 100 <> 0 Then Exit Sub
    On Error Resume Next
    Application.StatusBar = T("msg.remap.scanning", CLng(100 * i / n))
    DoEvents                                            ' Word repaints: no "Not Responding" on a long document
End Sub

Public Function RemapPreview(ByVal doc As Document) As Collection
    Dim c As New Collection, para As Paragraph, i As Long, t As String, info() As String
    Dim preset As String, depth As Long, rest As String, marker As String, seenChapter As Boolean
    Dim h1 As String, names(1 To 9) As String, k As Long, lvl As Long, itm As String, n As Long
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String
    On Error GoTo Fail
    gRemapBusy = True
    mScans = mScans + 1
    Set mSkipNames = Nothing
    Set mSkipNames = SkipNames(doc)
    Set mPos = CreateObject("Scripting.Dictionary")
    n = doc.Paragraphs.Count
    preset = PStr(GetDocProfile(doc), "numbering.preset", "desimal")
    h1 = doc.Styles(-2).NameLocal
    For k = 1 To 9
        names(k) = doc.Styles(-1 - k).NameLocal
    Next k
    For Each para In doc.Paragraphs
        i = i + 1
        ScanProgress i, n
        lvl = HeadingLevelOf(para, names)
        If lvl > 0 Then
            itm = HeadingItem(doc, para, i, lvl, names)
            If Len(itm) > 0 Then c.Add itm: NotePos i, para
            If lvl = 1 And Split(itm & "|||", "|")(2) <> "NONBAB" Then seenChapter = True
            GoTo NextPara
        End If
        If ShouldSkip(doc, para) Then
            If ParaStyleName(para) = h1 Then seenChapter = True
            GoTo NextPara
        End If
        t = Replace(Replace(para.Range.Text, vbCr, ""), Chr$(11), " ")
        If BlankText(t) Or Len(t) >= MAX_LEN Then GoTo NextPara
        info = Split(ParseManualNumber(t), "|")
        If info(0) <> "NONE" Then
            marker = Left$(t, CLng(info(1)))
            rest = Trim$(Mid$(t, CLng(info(1)) + 1))
        End If
        Select Case info(0)
            Case "BAB"
                If Len(rest) = 0 Then
                    If NextIsMergeable(doc, para) Then
                        c.Add i & "|1|BABMERGE|" & Trim$(t)
                        NotePos i, para
                        seenChapter = True
                    End If
                ElseIf TitleOk(rest) Then
                    c.Add i & "|1|BAB|" & Trim$(t)
                    NotePos i, para
                    seenChapter = True
                End If
            Case "DEC"
                depth = CLng(info(2))
                If depth >= 2 And depth <= 4 And MarkerOk(marker) And TitleOk(rest) Then
                    If Not IsTimeUnit(rest) Then
                        c.Add i & "|" & depth & "|DEC|" & Trim$(t)
                        NotePos i, para
                    End If
                End If
            Case "UPLETTER", "NUMDOT", "LOWLETTER", "NUMPAREN", "LETPAREN"
                If (preset = "huruf" Or preset = "angka") And seenChapter Then
                    If para.Range.ListFormat.ListType = 0 And TitleOk(rest) _
                       And LetterLevel(info(0), preset) > 0 Then
                        c.Add i & "|" & LetterLevel(info(0), preset) & "|LETTER|" & Trim$(t)
                        NotePos i, para
                    End If
                End If
            Case "NONE"
                If IsNonChapterTitle(t) Then
                    c.Add i & "|0|NONBAB|" & Trim$(t)
                    NotePos i, para
                End If
        End Select
NextPara:
    Next para
    Set RemapPreview = c
    ScanDone
    Exit Function
Fail:
    lErrNum = Err.Number: sErrDesc = Err.Description: sErrSrc = Err.Source
    ScanDone
    Err.Raise lErrNum, sErrSrc, sErrDesc
End Function

' Where the paragraph of a preview item starts: RemapApply goes straight there. doc.Paragraphs(idx) walks
' from the document start (about 70 ms at paragraph 1,500 of a visible Word, a second and more once a
' Daftar Isi exists), once per title of an old document.
Private Sub NotePos(ByVal idx As Long, ByVal para As Paragraph)
    On Error Resume Next
    mPos(idx) = para.Range.Start
End Sub

' The paragraph of preview item itm (idx = its index): by the recorded start when that paragraph still
' reads as the item says, else by index as before.
Private Function ParaOfItem(ByVal doc As Document, ByVal idx As Long, ByVal itm As String) As Paragraph
    Dim pos As Long, para As Paragraph, k As Long, want As String, t As String
    On Error Resume Next
    If Not mPos Is Nothing Then
        If mPos.Exists(idx) Then
            pos = mPos(idx)
            Set para = doc.Range(pos, pos).Paragraphs(1)
            If Err.Number = 0 Then
                k = InStr(InStr(InStr(itm, "|") + 1, itm, "|") + 1, itm, "|")
                want = Mid$(itm, k + 1)
                t = Trim$(Replace(Replace(para.Range.Text, vbCr, ""), Chr$(11), " "))
                If para.Range.Start = pos And t = want Then
                    Set ParaOfItem = para
                    Exit Function
                End If
            End If
            Err.Clear
        End If
    End If
    On Error GoTo 0
    Set ParaOfItem = doc.Paragraphs(idx)
End Function

Private Sub ScanDone()
    gRemapBusy = False
    Set mSkipNames = Nothing
    If SK_IsQuiet() Then Exit Sub
    On Error Resume Next
    Application.StatusBar = ""
End Sub

Public Sub RemapApply(ByVal doc As Document, ByVal items As Collection)
    Dim k As Long, parts() As String, idx As Long, level As Long, p As Object, para As Paragraph
    Dim nx As Paragraph, st As Long
    Set p = GetDocProfile(doc)
    For k = items.Count To 1 Step -1
        BusyBreathe items.Count - k + 1                  ' every title applied: let Word repaint
        parts = Split(items(k), "|")
        idx = CLng(parts(0))
        level = CLng(parts(1))
        Set para = ParaOfItem(doc, idx, CStr(items(k)))
        Select Case parts(2)
            Case "BABMERGE"
                Set nx = para.Next
                If Not nx Is Nothing Then
                    If Not BlankText(nx.Range.Text) Then
                        st = para.Range.Start
                        para.Range.Delete
                        Set para = doc.Range(st, st).Paragraphs(1)     ' the next paragraph now holds this index
                    End If
                End If
                ApplyHeading para, 1, p
            Case "NONBAB"
                ApplyNonChapterTitle para
            Case Else
                ApplyHeading para, level, p
        End Select
    Next k
    TidyTitles doc
End Sub

Public Function SK_RemapPreviewText() As String
    Dim c As Collection, i As Long, out As String
    Set c = RemapPreview(ActiveDocument)
    For i = 1 To c.Count
        If i > 1 Then out = out & vbLf
        out = out & c(i)
    Next i
    SK_RemapPreviewText = out
End Function

Public Sub SK_RemapApplyAll()
    Dim codesHidden As Boolean
    On Error GoTo Fail
    codesHidden = HideFieldCodes()
    FailPoint "remapapplyall"
    RemapApply ActiveDocument, RemapPreview(ActiveDocument)
Done:
    RestoreFieldCodes codesHidden
    Exit Sub
Fail:
    WriteLog "ERROR SK_RemapApplyAll err=" & Err.Number & " " & Err.Description
    Resume Done
End Sub

' Apply the chosen preview items: first-styling consent and style setup, then one undo record
' around the remap (Rulings R9, R25). Returns False when the user declined the styling.
Public Function RemapCommit(ByVal doc As Document, ByVal items As Collection) As Boolean
    Dim undoOpen As Boolean, lErrNum As Long, sErrDesc As String, sErrSrc As String, codesHidden As Boolean, busyOn As Boolean
    Dim parked As Range
    On Error GoTo Fail
    If Not StyleConsent(doc) Then Exit Function
    codesHidden = HideFieldCodes()
    Set parked = ParkSelection()                        ' new chapters get sections (footnotes per chapter)
    FailPoint "remapcommit"
    BusyStart "msg.busy.remap"                          ' hourglass and status text while the titles are applied
    busyOn = True
    EnsureStyles doc
    undoOpen = BeginUndo("remap.headings")
    RemapApply doc, items
    ApplyFootnoteNumbering doc                          ' new chapters: their own footnote count
    If undoOpen Then EndUndo
    BusyEnd
    busyOn = False                                      ' the Fail path must not end it a second time
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    RemapCommit = True
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    sErrSrc = Err.Source
    If undoOpen Then EndUndo
    If busyOn Then BusyEnd
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    Err.Raise lErrNum, sErrSrc, sErrDesc
End Function

' test hook: commit every preview item; a RemapCommit error is returned as text "ERR:<number>"
Public Function SK_RemapCommitAll() As String
    On Error GoTo Fail
    SK_RemapCommitAll = IIf(RemapCommit(ActiveDocument, RemapPreview(ActiveDocument)), "ok", "declined")
    Exit Function
Fail:
    SK_RemapCommitAll = "ERR:" & Err.Number
End Function

Public Sub DoRemap()
    Dim c As Collection
    Set c = RemapTake(ActiveDocument)
    If c.Count = 0 Then
        Notify T("msg.remap.none")
        Exit Sub
    End If
    If SK_IsQuiet() Then
        If Ask(T("msg.remap.ask", c.Count)) Then
            If RemapCommit(ActiveDocument, c) Then
                Notify T("msg.remap.done", c.Count)
            End If
        End If
    Else
        RemapKeep ActiveDocument, c                     ' the form shows this scan (no second scan)
        frmRemap.Show
    End If
End Sub

