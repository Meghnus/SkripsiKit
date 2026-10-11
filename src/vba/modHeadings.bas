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
    StripManualNumber para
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
    CleanHeadingParagraph para
    para.Style = ActiveDocument.Styles(-1 - level)
    para.Reset
    If level = 1 Then
        If PBool(p, "numbering.chapterTitleOnNewLine", True) And HasChapterNumber(p) Then
            Set r = para.Range
            r.Collapse wdCollapseStart
            r.InsertBefore Chr$(11)
        End If
        Set r = para.Range
        r.MoveEnd wdCharacter, -1
        r.Collapse wdCollapseEnd
        Set fld = ActiveDocument.Fields.Add(r, wdFieldEmpty, "SEQ " & SEQ_CHAPTER & " \h", False)
        ' Heading styles may be AllCaps; that would make the code text read back as "SKBAB".
        fld.Code.Font.AllCaps = False
        ShowFieldResult fld
    End If
End Sub

Public Sub ApplyNonChapterTitle(ByVal para As Paragraph)
    CleanHeadingParagraph para
    para.Style = ActiveDocument.Styles(ST_NONCHAPTER)
    para.Reset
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

Public Sub DoHeading(ByVal level As Long)
    Dim para As Variant, p As Object
    Set p = GetDocProfile(ActiveDocument)
    For Each para In SelectedParagraphs()
        If Not IsBlankPara(para) Then ApplyHeading para, level, p
    Next para
End Sub

Public Sub DoNonChapter()
    Dim para As Variant
    For Each para In SelectedParagraphs()
        If Not IsBlankPara(para) Then ApplyNonChapterTitle para
    Next para
End Sub

Public Sub DoSubtitle()
    Dim para As Variant
    For Each para In SelectedParagraphs()
        If Not IsBlankPara(para) Then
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
