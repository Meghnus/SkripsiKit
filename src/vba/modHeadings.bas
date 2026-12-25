Attribute VB_Name = "modHeadings"
Option Explicit

Public Const SEQ_CHAPTER As String = "SKBab"

Public Function SelectedParagraphs() As Collection
    Dim c As New Collection, para As Paragraph
    For Each para In Selection.Paragraphs
        c.Add para
    Next para
    Set SelectedParagraphs = c
End Function

Public Function ParaStyleName(ByVal para As Paragraph) As String
    Dim st As Style
    Set st = para.Style
    ParaStyleName = st.NameLocal
End Function

Public Sub RemoveSeqFields(ByVal rng As Range, ByVal seqId As String)
    Dim i As Long, code As String
    For i = rng.Fields.Count To 1 Step -1
        code = UCase$(Trim$(rng.Fields(i).Code.Text))
        If code = "SEQ " & UCase$(seqId) Or Left$(code, Len(seqId) + 5) = "SEQ " & UCase$(seqId) & " " Then rng.Fields(i).Delete
    Next i
End Sub

Private Sub RemoveLeadingBreaks(ByVal para As Paragraph)
    Do While Len(para.Range.Text) > 1
        If para.Range.Characters(1).Text = Chr$(11) Then
            para.Range.Characters(1).Delete
        Else
            Exit Do
        End If
    Loop
End Sub

Public Sub CleanHeadingParagraph(ByVal para As Paragraph)
    RemoveSeqFields para.Range, SEQ_CHAPTER
    RemoveLeadingBreaks para
    ' a typed number is the only number in an "own numbering" document (task 8a): it stays
    If Not OwnNumbering(para.Range.Document) Then StripManualNumber para
    RemoveLeadingBreaks para
End Sub

Private Function HasChapterNumber(ByVal p As Object) As Boolean
    HasChapterNumber = (PStr(p, "numbering.preset", "desimal") <> "tanpa-nomor")
End Function

' Show a field's result, not its code (QA finding B1). In a visible Word that has shown field codes
' (the owner's Alt+F9 is persisted as ShowFieldValues) a new field reads ShowCodes=True, and
' formatting its code range (Font.AllCaps) keeps it there. Assigning False to the Field object that
' Fields.Add returned is silently ignored in that state; a Field fetched again from the document
' honours it. So the field is looked up again by the start of its code.
Public Sub ShowFieldResult(ByVal fld As Field)
    Dim codeStart As Long, f As Field, par As Range, found As Boolean
    On Error Resume Next
    codeStart = fld.Code.Start
    Set par = fld.Code.Paragraphs(1).Range
    If Err.Number <> 0 Or par Is Nothing Then        ' a failed lookup must not run the loop body (Resume Next)
        WriteLog "WARN ShowFieldResult: field could not be located again (err=" & Err.Number & ")"
        Err.Clear
        fld.ShowCodes = False
        Exit Sub
    End If
    For Each f In par.Fields
        If f.Code.Start = codeStart Then
            f.ShowCodes = True
            f.ShowCodes = False
            found = True
            Exit For
        End If
    Next f
    fld.ShowCodes = False
    If Not found Then WriteLog "WARN ShowFieldResult: field at " & codeStart & " not found again (err=" & Err.Number & ")"
End Sub

' test hook: ShowFieldResult on a field that no longer exists must leave a log line
Public Sub SK_ProbeShowFieldGone()
    Dim f As Field
    Set f = ActiveDocument.Fields.Add(ActiveDocument.Range(0, 0), wdFieldEmpty, "SEQ SKProbe", False)
    f.Delete
    ShowFieldResult f
End Sub

Public Sub ApplyHeading(ByVal para As Paragraph, ByVal level As Long, ByVal p As Object)
    Dim r As Range, fld As Field
    gStep = "heading.clean"
    CleanHeadingParagraph para
    gStep = "heading.style"
    para.Style = ActiveDocument.Styles(-1 - level)
    para.Reset
    If level = 1 Then
        gStep = "heading.break"
        If PBool(p, "numbering.chapterTitleOnNewLine", True) And HasChapterNumber(p) Then
            Set r = para.Range
            r.Collapse wdCollapseStart
            r.InsertBefore Chr$(11)
        End If
        gStep = "heading.field"
        Set fld = AddChapterField(para)
        ' Heading styles may be AllCaps; that would make the code text read back as "SKBAB".
        fld.Code.Font.AllCaps = False
        ShowFieldResult fld
    End If
End Sub

' The hidden chapter counter goes at the START of the title paragraph (task 8b). At the end it sat
' right after the caret where the title is typed: Enter there split the paragraph before the field,
' so the next line became another centred, numbered chapter title ("BAB II") instead of body text.
Public Function AddChapterField(ByVal para As Paragraph) As Field
    Dim r As Range
    Set r = para.Range
    r.Collapse wdCollapseStart
    Set AddChapterField = para.Range.Document.Fields.Add(r, wdFieldEmpty, "SEQ " & SEQ_CHAPTER & " \h", False)
End Function

' With a cover (SK_Cover = "1") a title that still lies on page 1 after taking the style (its page
' break before moves any title that is not at the top of the page) is the cover title: it gets
' ST_COVER, which the Daftar Isi does not list. coverCheck = False keeps ST_NONCHAPTER (page generator).
Public Sub ApplyNonChapterTitle(ByVal para As Paragraph, Optional ByVal coverCheck As Boolean = True)
    CleanHeadingParagraph para
    para.Style = ActiveDocument.Styles(ST_NONCHAPTER)
    para.Reset
    If coverCheck Then
        If OnCoverPage(para) Then
            EnsureCoverStyle ActiveDocument
            para.Style = ActiveDocument.Styles(ST_COVER)
            para.Reset
        End If
    End If
End Sub

Public Function IsBlankPara(ByVal para As Paragraph) As Boolean
    Dim t As String
    t = para.Range.Text
    t = Replace(t, vbCr, "")
    t = Replace(t, Chr$(7), "")
    t = Replace(t, Chr$(11), "")
    t = Replace(t, Chr$(12), "")           ' a Ctrl+Enter page-break paragraph
    t = Replace(t, Chr$(160), "")          ' non-breaking space
    t = Replace(t, " ", "")
    t = Replace(t, vbTab, "")
    IsBlankPara = (Len(t) = 0)
End Function

' Blank paragraphs inside a multi-paragraph selection are skipped (they are spacing, not titles).
' A single empty paragraph under the cursor is formatted too, so the user can press the shortcut
' first and type the title afterwards (as with Word's own Heading shortcuts). A Ctrl+Enter page
' break paragraph is never one to format.
Public Function FormatTarget(ByVal para As Paragraph, ByVal paraCount As Long) As Boolean
    If Not IsBlankPara(para) Then FormatTarget = True: Exit Function
    If paraCount <> 1 Then Exit Function
    FormatTarget = (InStr(para.Range.Text, Chr$(12)) = 0)
End Function

' After a heading on an empty paragraph the caret goes where the title is typed: the end of the
' paragraph, after the line break of "BAB I" (the chapter field is at the start, AddChapterField).
Private Sub CaretToTitle(ByVal para As Paragraph)
    Dim pos As Long
    pos = para.Range.End - 1
    ActiveDocument.Range(pos, pos).Select
End Sub

' A command that leaves the caret in an EMPTY title/caption/picture paragraph (a section break
' typed at the end of a centred title) continues in the style Enter would give there: body text,
' not another centred title (task 8b).
Public Sub ContinueAsBody(ByVal para As Paragraph)
    Dim st As Style, nxt As String
    If Not IsBlankPara(para) Then Exit Sub
    If InStr(para.Range.Text, Chr$(12)) > 0 Then Exit Sub
    On Error Resume Next
    Set st = para.Style
    nxt = st.NextParagraphStyle.NameLocal
    On Error GoTo 0
    If Len(nxt) = 0 Or st Is Nothing Then Exit Sub
    If nxt = st.NameLocal Then Exit Sub
    para.Range.ListFormat.RemoveNumbers
    para.Style = para.Range.Document.Styles(nxt)
    para.Reset
End Sub

' Caret at the end of a title made on a new paragraph (typed next).
Private Sub CaretToEnd(ByVal para As Paragraph)
    Dim pos As Long
    pos = para.Range.End - 1
    ActiveDocument.Range(pos, pos).Select
End Sub

' True when the selection is a caret at the end of a body-text paragraph (body style, and a sentence
' ending in . ! ? : ; or 8+ words). The shortcut then starts a new title below instead of converting it.
Private Function AtEndOfBodyText(ByVal para As Paragraph, ByVal paraCount As Long) As Boolean
    Dim t As String, nm As String, lastCh As String, words() As String, i As Long, n As Long
    If paraCount <> 1 Then Exit Function
    If Selection.Type <> wdSelectionIP Then Exit Function
    If IsBlankPara(para) Then Exit Function
    If Selection.Start <> para.Range.End - 1 Then Exit Function
    nm = ParaStyleName(para)
    If Not (nm Like ST_BODY_PREFIX & "[1-9]" Or nm = ActiveDocument.Styles(wdStyleNormal).NameLocal) Then Exit Function
    t = Trim$(Replace(Replace(para.Range.Text, vbCr, " "), Chr$(11), " "))
    lastCh = Right$(t, 1)
    If InStr(".!?:;", lastCh) > 0 Then AtEndOfBodyText = True: Exit Function
    words = Split(Replace(t, vbTab, " "), " ")
    For i = 0 To UBound(words)
        If Len(words(i)) > 0 Then n = n + 1
    Next i
    AtEndOfBodyText = (n >= 8)
End Function

' New empty paragraph after a body paragraph: plain Normal, no list numbering, no page break before.
Public Function NewParaAfter(ByVal para As Paragraph) As Paragraph
    Dim nxt As Paragraph, pos As Long
    pos = para.Range.End
    para.Range.InsertParagraphAfter
    Set nxt = ActiveDocument.Range(pos, pos).Paragraphs(1)
    nxt.Range.ListFormat.RemoveNumbers
    nxt.Style = ActiveDocument.Styles(wdStyleNormal)
    nxt.Reset
    nxt.Range.ParagraphFormat.PageBreakBefore = False
    Set NewParaAfter = nxt
End Function

Public Sub DoHeading(ByVal level As Long)
    Dim para As Variant, p As Object, c As Collection, wasBlank As Boolean
    Set p = GetDocProfile(ActiveDocument)
    Set c = SelectedParagraphs()
    For Each para In c
        If AtEndOfBodyText(para, c.Count) Then Set para = NewParaAfter(para)
        If FormatTarget(para, c.Count) Then
            wasBlank = IsBlankPara(para)
            ApplyHeading para, level, p
            If level > 1 Then SyncTitle ActiveDocument, para, level
            ReleaseTitlesAt ActiveDocument, para
            If wasBlank Then CaretToTitle para
        End If
    Next para
    If level = 1 Then SyncChapterNumbers ActiveDocument     ' the subheadings below belong to the new BAB
    ' footnote.restart "perChapter": a new BAB opens its own section (modFootnotes)
    If level = 1 Then ApplyFootnoteNumbering ActiveDocument
End Sub

Public Sub DoNonChapter()
    Dim para As Variant, c As Collection
    Set c = SelectedParagraphs()
    For Each para In c
        If AtEndOfBodyText(para, c.Count) Then
            Set para = NewParaAfter(para)
            ApplyNonChapterTitle para
            CaretToEnd para
        ElseIf FormatTarget(para, c.Count) Then
            ApplyNonChapterTitle para
        End If
    Next para
    SyncChapterNumbers ActiveDocument
End Sub

Public Sub DoSubtitle()
    Dim para As Variant, c As Collection
    Set c = SelectedParagraphs()
    For Each para In c
        If AtEndOfBodyText(para, c.Count) Then
            Set para = NewParaAfter(para)
            para.Style = ActiveDocument.Styles(ST_SUBTITLE)
            para.Reset
            CaretToEnd para
        ElseIf FormatTarget(para, c.Count) Then
            CleanHeadingParagraph para
            para.Style = ActiveDocument.Styles(ST_SUBTITLE)
            para.Reset
        End If
    Next para
End Sub

Public Sub DoNormal()
    Dim para As Variant
    For Each para In SelectedParagraphs()
        RemoveSeqFields para.Range, SEQ_CHAPTER
        RemoveLeadingBreaks para
        para.Style = ActiveDocument.Styles(wdStyleNormal)
        para.Reset
    Next para
End Sub

' Every paragraph of the main story in paragraph style st, in document order (a Find for the style: the
' other paragraphs are never visited; reading the style of every paragraph costs seconds on a long document).
' Word keeps the Find settings between callers (they are the Find dialog's too): every criterion that a
' formatting search could carry over (the EYD checker leaves "no proofing" behind) is set here, and the
' user's own settings (search text, direction, wrap, wildcards, case, whole word) are put back afterwards.
' A hit that does not move on ends the loop.
Public Function StyleParagraphs(ByVal doc As Document, ByVal st As Style) As Collection
    Dim c As New Collection, rng As Range, para As Paragraph, lastEnd As Long, guard As Long, prevEnd As Long
    Dim en As Long, ed As String, keep As Variant, hid As Long
    Set StyleParagraphs = c
    Set rng = doc.Content
    ' Find skips hidden text while the view hides it, the walk over every paragraph did not: a document
    ' with any hidden text (Font.Hidden is not False) is walked as before
    hid = 0
    On Error Resume Next
    hid = rng.Font.Hidden
    On Error GoTo 0
    If hid <> 0 Then
        For Each para In doc.Paragraphs
            guard = guard + 1
            BusyBreathe guard
            If ParaStyleName(para) = st.NameLocal Then c.Add para
        Next para
        Exit Function
    End If
    keep = SaveFind(rng)
    prevEnd = -1
    On Error GoTo Fail
    With rng.Find
        .ClearFormatting
        .Text = ""
        .Replacement.Text = ""
        .Style = st
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
    End With
    On Error Resume Next
    rng.Find.NoProofing = wdUndefined                  ' "don't care": the EYD checker's Find sets True
    On Error GoTo Fail
    Do While rng.Find.Execute
        guard = guard + 1
        BusyBreathe guard
        If guard > 200000 Then Exit Do
        If rng.End <= prevEnd Then Exit Do
        prevEnd = rng.End
        For Each para In rng.Paragraphs
            If para.Range.Start >= lastEnd Then
                c.Add para
                lastEnd = para.Range.End
            End If
        Next para
        If rng.End >= doc.Content.End - 1 Then Exit Do
        rng.Collapse wdCollapseEnd
    Loop
    RestoreStyleFind rng, keep
    Exit Function
Fail:
    en = Err.Number
    ed = Err.Description
    RestoreStyleFind rng, keep
    Err.Raise en, "StyleParagraphs", ed
End Function

' The Find settings the user (or another caller) had: text, direction, wrap, wildcards, case, whole word.
Public Function SaveFind(ByVal rng As Range) As Variant
    Dim a(0 To 5) As Variant
    On Error Resume Next
    With rng.Find
        a(0) = .Text
        a(1) = .Forward
        a(2) = .Wrap
        a(3) = .MatchWildcards
        a(4) = .MatchCase
        a(5) = .MatchWholeWord
    End With
    SaveFind = a
End Function

Public Sub RestoreStyleFind(ByVal rng As Range, ByVal keep As Variant)
    On Error Resume Next
    With rng.Find
        .ClearFormatting
        .Format = False
        .Text = keep(0)
        .Forward = keep(1)
        .Wrap = keep(2)
        .MatchWildcards = keep(3)
        .MatchCase = keep(4)
        .MatchWholeWord = keep(5)
    End With
End Sub
