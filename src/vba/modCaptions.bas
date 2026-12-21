Attribute VB_Name = "modCaptions"
Option Explicit

Private Const BM_CAP_END As String = "_SK_capEnd"

Public Function CaptionLabel(ByVal p As Object, ByVal kind As String) As String
    Select Case kind
        Case "figure": CaptionLabel = PStr(p, "captions.labels.figure", "Gambar")
        Case "table": CaptionLabel = PStr(p, "captions.labels.table", "Tabel")
        Case "appendix": CaptionLabel = PStr(p, "captions.labels.appendix", "Lampiran")
        Case Else: CaptionLabel = kind
    End Select
End Function

Public Function SeqId(ByVal label As String) As String
    Dim i As Long, c As String, s As String
    For i = 1 To Len(label)
        c = Mid$(label, i, 1)
        If c Like "[A-Za-z0-9]" Then s = s & c
    Next i
    If Len(s) = 0 Then s = "Label"
    If Not Left$(s, 1) Like "[A-Za-z]" Then s = "L" & s
    SeqId = s
End Function

Public Function ChooseCustomLabel(ByVal p As Object) As String
    Dim dflt As String, custom As Collection
    dflt = CStr(SK_GetSetting("lastCustomLabel"))
    If Len(dflt) = 0 Then
        Set custom = PList(p, "captions.custom")
        If Not custom Is Nothing Then
            If custom.Count > 0 Then dflt = CStr(custom(1))
        End If
    End If
    If Len(dflt) = 0 Then dflt = "Bagan"
    If SK_IsQuiet() Then
        ChooseCustomLabel = dflt
    Else
        frmCaptionLabel.Show
        ChooseCustomLabel = frmCaptionLabel.Chosen
        Unload frmCaptionLabel
    End If
    If Len(ChooseCustomLabel) > 0 Then SK_SetSetting "lastCustomLabel", ChooseCustomLabel
End Function

Private Function ChapterBefore(ByVal doc As Document, ByVal pos As Long) As Boolean
    Dim f As Field, c As String
    For Each f In doc.Range(0, pos).Fields
        c = UCase$(Trim$(f.Code.Text))
        If c = "SEQ " & UCase$(SEQ_CHAPTER) Or c = "SEQ " & UCase$(SEQ_CHAPTER) & " \H" Then
            ChapterBefore = True
            Exit Function
        End If
    Next f
End Function

Private Function NewParagraphBefore(ByVal doc As Document, ByVal pos As Long) As Paragraph
    doc.Range(pos, pos).InsertParagraphBefore
    Set NewParagraphBefore = doc.Range(pos, pos).Paragraphs(1)
End Function

Private Function NewParagraphAfter(ByVal doc As Document, ByVal para As Paragraph) As Paragraph
    Dim e As Long
    e = para.Range.End
    para.Range.InsertParagraphAfter
    Set NewParagraphAfter = doc.Range(e, e).Paragraphs(1)
End Function

Private Function PrepareCaptionParagraph(ByVal doc As Document, ByVal kind As String, ByVal p As Object, _
                                         ByRef keepNext As Boolean) As Paragraph
    Dim cur As Paragraph, tbl As Table, start As Long, hasPicture As Boolean, picStart As Long
    If Selection.Information(wdWithInTable) Then
        Set tbl = Selection.Tables(1)
        start = tbl.Range.Start
        tbl.Cell(1, 1).Range.Select
        Selection.Collapse wdCollapseStart
        Selection.SplitTable                       ' inserts an empty paragraph above the table
        Set cur = doc.Range(start, start).Paragraphs(1)
        keepNext = True
        If kind = "table" Then FormatTableCells tbl
        Set PrepareCaptionParagraph = cur
        Exit Function
    End If
    Set cur = Selection.Paragraphs(1)
    hasPicture = ParaHasPicture(cur)
    If hasPicture Then
        If PictureOnly(cur) Then                   ' a picture sits centred under/over its caption, B12
            cur.Style = doc.Styles(ST_PICTURE)     ' (not a text paragraph with a small inline icon, M3)
            cur.Reset                              ' style SK Gambar: Enter after it gives body text (8b)
        End If
        If kind = "figure" And PStr(p, "captions.figurePosition", "below") = "above" Then
            Set cur = NewParagraphBefore(doc, cur.Range.Start)
            keepNext = True
        Else
            picStart = cur.Range.Start
            Set cur = NewParagraphAfter(doc, cur)
            doc.Range(picStart, picStart).Paragraphs(1).KeepWithNext = True
        End If
    ElseIf kind = "table" Then
        keepNext = True
    End If
    Set PrepareCaptionParagraph = cur
End Function

' Cells that still hold body text styling (Normal / SK Isi n) get the table text style: left, single
' spacing, no first-line indent (B12). Cells with another deliberate style are left alone.
Private Sub FormatTableCells(ByVal tbl As Table)
    Dim para As Paragraph, nm As String
    On Error Resume Next
    For Each para In tbl.Range.Paragraphs
        nm = ParaStyleName(para)
        If nm = ActiveDocument.Styles(wdStyleNormal).NameLocal Or nm Like ST_BODY_PREFIX & "[1-9]" Then
            para.Style = ActiveDocument.Styles(ST_TABLE)
        End If
    Next para
End Sub

Private Sub ReplacePlaceholder(ByVal doc As Document, ByVal startPos As Long, ByVal endPos As Long, _
                               ByVal placeholder As String, ByVal code As String)
    Dim pos As Long, r As Range
    pos = InStr(1, doc.Range(startPos, endPos).Text, placeholder, vbBinaryCompare)
    If pos = 0 Then Exit Sub
    Set r = doc.Range(startPos + pos - 1, startPos + pos - 1 + Len(placeholder))
    ShowFieldResult doc.Fields.Add(r, wdFieldEmpty, code, False)
End Sub

Private Function ParaHasPicture(ByVal para As Paragraph) As Boolean
    ParaHasPicture = (para.Range.InlineShapes.Count > 0)
    If Not ParaHasPicture Then
        On Error Resume Next
        ParaHasPicture = (para.Range.ShapeRange.Count > 0)
        On Error GoTo 0
    End If
End Function

' True when the paragraph holds nothing but the picture (and blanks).
Private Function PictureOnly(ByVal para As Paragraph) As Boolean
    ' Range.Text stands in one character per inline picture (Chr(1), or another placeholder
    ' character depending on the field view); those characters do not count as text.
    Dim t As String, shapes As Long, marks As Long
    t = para.Range.Text
    shapes = para.Range.InlineShapes.Count
    marks = Len(t) - Len(Replace(t, Chr$(1), ""))
    t = Replace(t, Chr$(1), "")
    t = Replace(t, vbCr, "")
    t = Replace(t, " ", "")
    t = Replace(t, vbTab, "")
    t = Replace(t, ChrW$(160), "")
    shapes = shapes - marks
    If shapes < 0 Then shapes = 0
    PictureOnly = (Len(t) <= shapes)
End Function

Private Function HasSeq(ByVal rng As Range, ByVal id As String) As Boolean
    Dim f As Field, c As String, u As String
    u = UCase$(id)
    For Each f In rng.Fields
        c = UCase$(Trim$(f.Code.Text))
        If c = "SEQ " & u Or Left$(c, Len(u) + 5) = "SEQ " & u & " " Then
            HasSeq = True
            Exit Function
        End If
    Next f
End Function

Private Function IsHeadingLike(ByVal doc As Document, ByVal para As Paragraph) As Boolean
    Dim nm As String, i As Long
    nm = ParaStyleName(para)
    If nm = ST_NONCHAPTER Or nm = ST_SUBTITLE Or nm = ST_COVER Then IsHeadingLike = True: Exit Function
    For i = 1 To 9
        If nm = doc.Styles(-1 - i).NameLocal Then IsHeadingLike = True: Exit Function
    Next i
End Function

' A caption paragraph that already starts with another label ("Lampiran 1 ...") loses that label and number,
' so the new caption replaces it instead of stacking "Tabel 1.1 Lampiran 1 ..." (owner test, 2026-11-26).
' The prefix is a label word (at most 30 characters) then SEQ fields with at most one character between
' them ("Tabel 1.1": chapter field, ".", number field), and the space, tab or line break after them.
Private Sub StripCaptionPrefix(ByVal doc As Document, ByVal para As Paragraph)
    Dim f As Field, startPos As Long, lastEnd As Long, fStart As Long, n As Long, nxt As String
    If ParaStyleName(para) <> doc.Styles(wdStyleCaption).NameLocal Then Exit Sub
    startPos = para.Range.Start
    lastEnd = -1
    For Each f In para.Range.Fields
        If Left$(UCase$(Trim$(f.Code.Text)), 4) <> "SEQ " Then Exit For
        fStart = f.Code.Start - 1                              ' the field's begin mark
        If lastEnd < 0 Then
            If fStart - startPos > 30 Then Exit For
        ElseIf fStart - lastEnd > 1 Then
            Exit For
        End If
        lastEnd = f.Result.End + 1                             ' after the field's end mark
        n = n + 1
    Next f
    If n = 0 Then Exit Sub
    nxt = doc.Range(lastEnd, lastEnd + 1).Text
    If nxt = " " Or nxt = vbTab Or nxt = Chr$(11) Then lastEnd = lastEnd + 1
    doc.Range(startPos, lastEnd).Delete
End Sub

Private Function ExistingCaption(ByVal doc As Document, ByVal id As String, ByVal above As Boolean) As Paragraph
    Dim cur As Paragraph, tbl As Table, s As Long, nb As Paragraph
    If Selection.Information(wdWithInTable) Then
        Set tbl = Selection.Tables(1)
        s = tbl.Range.Start
        If s > 0 Then
            Set nb = doc.Range(s - 1, s - 1).Paragraphs(1)
            If HasSeq(nb.Range, id) Then Set ExistingCaption = nb
        End If
        Exit Function
    End If
    Set cur = Selection.Paragraphs(1)
    If HasSeq(cur.Range, id) Then Set ExistingCaption = cur: Exit Function
    If ParaHasPicture(cur) Then
        On Error Resume Next
        If above Then Set nb = cur.Previous Else Set nb = cur.Next
        If Not nb Is Nothing Then
            If HasSeq(nb.Range, id) Then Set ExistingCaption = nb
        End If
        On Error GoTo 0
    End If
End Function

Private Sub UpdateSeqFrom(ByVal doc As Document, ByVal startPos As Long)
    Dim f As Field, scr As Boolean
    scr = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Done
    For Each f In doc.Range(startPos, doc.Content.End).Fields
        If Left$(UCase$(Trim$(f.Code.Text)), 4) = "SEQ " Then f.Update
    Next f
Done:
    Application.ScreenUpdating = scr
End Sub

Public Sub InsertCaption(ByVal kind As String, Optional ByVal customLabel As String = "")
    Dim doc As Document, p As Object, label As String, mode As String, chapFmt As String
    Dim para As Paragraph, id As String, apa As Boolean, prefix As String
    Dim startPos As Long, endPos As Long, labelRange As Range, e As Range, keepNext As Boolean
    Dim ex As Paragraph, titleRange As Range
    Dim eNo As Long, eSrc As String, eDsc As String
    Set doc = ActiveDocument
    Set p = GetDocProfile(doc)
    If kind = "custom" Then label = customLabel Else label = CaptionLabel(p, kind)
    If Len(label) = 0 Then Exit Sub
    mode = PStr(p, "captions.numbering", "perChapter")
    ' appendices are Lampiran 1, 2, 3 whatever the chapter mode, unless a profile asks otherwise (R35)
    If kind = "appendix" And PStr(p, "captions.appendixNumbering", "sequential") <> "perChapter" Then mode = "sequential"
    ' "own numbering" document (task 8a): SkripsiKit does not count its chapters (typed "BAB 4" is not
    ' a chapter field), so captions are numbered 1, 2, 3 through the document
    If OwnNumbering(doc) Then mode = "sequential"
    chapFmt = IIf(PStr(p, "captions.chapterFormat", "arabic") = "roman", "ROMAN", "ARABIC")
    apa = (PStr(p, "captions.style", "plain") = "apa")
    id = SeqId(label)

    Set ex = ExistingCaption(doc, id, (kind = "figure" And PStr(p, "captions.figurePosition", "below") = "above"))
    If Not ex Is Nothing Then
        UpdateSeqFrom doc, ex.Range.Start
        Notify T("msg.caption.exists")
        Exit Sub
    End If
    If Not Selection.Information(wdWithInTable) Then
        If IsHeadingLike(doc, Selection.Paragraphs(1)) Then
            Notify T("msg.caption.onHeading")
            Exit Sub
        End If
    End If

    On Error GoTo Fail
    Set para = PrepareCaptionParagraph(doc, kind, p, keepNext)
    StripCaptionPrefix doc, para                 ' another label already there: replace it, never stack two
    If mode = "perChapter" And Not ChapterBefore(doc, para.Range.Start) Then
        mode = "sequential"
        Notify T("msg.caption.noChapter", label)
    End If

    para.Style = doc.Styles(wdStyleCaption)
    para.KeepWithNext = keepNext      ' set after the style (style clears direct formatting)
    If kind = "table" Then para.SpaceAfter = PNum(p, "captions.tableSpaceAfter", 6)
    If mode = "perChapter" Then prefix = label & " {{C}}.{{N}}" Else prefix = label & " {{N}}"
    If apa Then prefix = prefix & Chr$(11) Else prefix = prefix & " "

    startPos = para.Range.Start
    doc.Range(startPos, startPos).InsertBefore prefix
    endPos = startPos + Len(prefix)
    doc.Bookmarks.Add BM_CAP_END, doc.Range(endPos, endPos)
    If mode = "perChapter" Then
        ReplacePlaceholder doc, startPos, endPos, "{{N}}", "SEQ " & id & " \* ARABIC \s 1"
        ReplacePlaceholder doc, startPos, endPos, "{{C}}", "SEQ " & SEQ_CHAPTER & " \c \* " & chapFmt
    Else
        ReplacePlaceholder doc, startPos, endPos, "{{N}}", "SEQ " & id & " \* ARABIC"
    End If
    Set labelRange = doc.Range(startPos, doc.Bookmarks(BM_CAP_END).Range.Start)
    doc.Bookmarks(BM_CAP_END).Delete
    labelRange.Font.Bold = PBool(p, "captions.labelBold", False)
    UpdateSeqFrom doc, startPos
    If apa Then
        Set titleRange = doc.Range(labelRange.End, para.Range.End - 1)
        If titleRange.End > titleRange.Start Then titleRange.Font.Italic = True
    End If

    Set e = para.Range
    e.MoveEnd wdCharacter, -1
    e.Collapse wdCollapseEnd
    e.Select
    If apa Then Selection.Font.Italic = True
    Exit Sub
Fail:
    eNo = Err.Number: eSrc = Err.Source: eDsc = Err.Description
    On Error Resume Next
    doc.Bookmarks(BM_CAP_END).Delete
    On Error GoTo 0
    Err.Raise eNo, eSrc, eDsc
End Sub

Public Sub InsertCaptionList(ByVal kind As String, Optional ByVal customLabel As String = "")
    Dim doc As Document, p As Object, label As String, r As Range, f As Field, it As Variant
    Set doc = ActiveDocument
    Set p = GetDocProfile(doc)
    If kind = "custom" Then label = customLabel Else label = CaptionLabel(p, kind)
    If Len(label) = 0 Then Exit Sub
    For Each it In CaptionListFields(doc)
        Set f = it
        If InStr(1, f.Code.Text, "\c """ & SeqId(label) & """", vbTextCompare) > 0 Then
            f.Update
            FixTocBreaks doc
            Notify T("msg.caption.listExists", label)
            Exit Sub
        End If
    Next it
    Set r = Selection.Paragraphs(1).Range
    If Not IsBlankPara(Selection.Paragraphs(1)) Then
        If Right$(r.Text, 1) = Chr$(12) Then
            ' a title that ends its section ("DAFTAR GAMBAR" before a chapter section, footnotes per
            ' chapter or Otomatis per BAB): a paragraph added after it would open the next section, and
            ' the list would land on the chapter's first page. The new paragraph stays before the break.
            r.MoveEnd wdCharacter, -1
            r.Collapse wdCollapseEnd
            r.InsertParagraphAfter
            r.Collapse wdCollapseEnd
        Else
            r.InsertParagraphAfter
            Set r = Selection.Paragraphs(1).Next.Range
        End If
    End If
    ' like InsertToc: the paragraph that receives the list must not keep a title style (a blank
    ' paragraph typed after "DAFTAR GAMBAR" is still SK Judul Non-Bab with page-break-before: the list
    ' would start on its own page, an empty one stays behind, and Word can spin on the update, B2/B4)
    r.Paragraphs(1).Style = doc.Styles(wdStyleNormal)
    r.Paragraphs(1).PageBreakBefore = False
    r.Collapse wdCollapseStart
    Set f = doc.Fields.Add(r, wdFieldEmpty, "TOC \h \z \c """ & SeqId(label) & """", False)
    f.Update
    FixTocBreaks doc                  ' APA captions: one line per entry (M4)
    If Not HasCaptionOf(doc, SeqId(label)) Then
        Notify T("msg.caption.listEmpty", label)
    End If
End Sub

' True when the document holds at least one SEQ field of this caption label.
Public Function HasCaptionOf(ByVal doc As Document, ByVal id As String) As Boolean
    Dim fl As Field, seg As Variant
    For Each seg In FieldStretches(doc)          ' not the fields inside the lists: slow to read, never SEQ
        For Each fl In seg.Fields
            If fl.Type = wdFieldSequence Then
                If Left$(UCase$(Trim$(fl.Code.Text)), Len(id) + 4) = "SEQ " & UCase$(id) Then
                    HasCaptionOf = True
                    Exit Function
                End If
            End If
        Next fl
    Next seg
End Function
