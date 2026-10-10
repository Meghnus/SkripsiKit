Attribute VB_Name = "modCaptions"
Option Explicit

Private Const BM_CAP_END As String = "SK_capEnd"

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
        ChooseCustomLabel = Trim$(InputBox("Label caption (mis. Bagan, Rumus, Kode, Peta):", "SkripsiKit", dflt))
    End If
    If Len(ChooseCustomLabel) > 0 Then SK_SetSetting "lastCustomLabel", ChooseCustomLabel
End Function

Private Function ChapterBefore(ByVal doc As Document, ByVal pos As Long) As Boolean
    Dim f As Field
    For Each f In doc.Range(0, pos).Fields
        If UCase$(Trim$(f.Code.Text)) Like "SEQ " & UCase$(SEQ_CHAPTER) & "*" Then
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
    Dim cur As Paragraph, tbl As Table, start As Long, hasPicture As Boolean
    If Selection.Information(wdWithInTable) Then
        Set tbl = Selection.Tables(1)
        start = tbl.Range.Start
        tbl.Cell(1, 1).Range.Select
        Selection.Collapse wdCollapseStart
        Selection.SplitTable                       ' inserts an empty paragraph above the table
        Set cur = doc.Range(start, start).Paragraphs(1)
        keepNext = True
        Set PrepareCaptionParagraph = cur
        Exit Function
    End If
    Set cur = Selection.Paragraphs(1)
    hasPicture = (cur.Range.InlineShapes.Count > 0)
    If Not hasPicture Then
        On Error Resume Next
        hasPicture = (cur.Range.ShapeRange.Count > 0)
        On Error GoTo 0
    End If
    If hasPicture Then
        If kind = "figure" And PStr(p, "captions.figurePosition", "below") = "above" Then
            Set cur = NewParagraphBefore(doc, cur.Range.Start)
            keepNext = True
        Else
            cur.KeepWithNext = True
            Set cur = NewParagraphAfter(doc, cur)
        End If
    ElseIf kind = "table" Then
        keepNext = True
    End If
    Set PrepareCaptionParagraph = cur
End Function

Private Sub ReplacePlaceholder(ByVal doc As Document, ByVal startPos As Long, ByVal endPos As Long, _
                               ByVal placeholder As String, ByVal code As String)
    Dim pos As Long, r As Range
    pos = InStr(1, doc.Range(startPos, endPos).Text, placeholder, vbBinaryCompare)
    If pos = 0 Then Exit Sub
    Set r = doc.Range(startPos + pos - 1, startPos + pos - 1 + Len(placeholder))
    doc.Fields.Add r, wdFieldEmpty, code, False
End Sub

Public Sub InsertCaption(ByVal kind As String, Optional ByVal customLabel As String = "")
    Dim doc As Document, p As Object, label As String, mode As String, chapFmt As String
    Dim para As Paragraph, id As String, apa As Boolean, prefix As String
    Dim startPos As Long, endPos As Long, labelRange As Range, e As Range, keepNext As Boolean
    Set doc = ActiveDocument
    Set p = GetDocProfile(doc)
    If kind = "custom" Then label = customLabel Else label = CaptionLabel(p, kind)
    If Len(label) = 0 Then Exit Sub
    mode = PStr(p, "captions.numbering", "perChapter")
    chapFmt = IIf(PStr(p, "captions.chapterFormat", "arabic") = "roman", "ROMAN", "ARABIC")
    apa = (PStr(p, "captions.style", "plain") = "apa")
    id = SeqId(label)

    Set para = PrepareCaptionParagraph(doc, kind, p, keepNext)
    If mode = "perChapter" And Not ChapterBefore(doc, para.Range.Start) Then
        mode = "sequential"
        Notify "Belum ada BAB sebelum posisi ini, jadi caption memakai nomor berurutan (" & label & " 1, 2, ...)."
    End If

    para.Style = doc.Styles(wdStyleCaption)
    If keepNext Then para.KeepWithNext = True      ' set after the style (style clears direct formatting)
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
    labelRange.Fields.Update

    Set e = para.Range
    e.MoveEnd wdCharacter, -1
    e.Collapse wdCollapseEnd
    e.Select
    If apa Then Selection.Font.Italic = True
End Sub

Public Sub InsertCaptionList(ByVal kind As String, Optional ByVal customLabel As String = "")
    Dim doc As Document, p As Object, label As String, r As Range, f As Field
    Set doc = ActiveDocument
    Set p = GetDocProfile(doc)
    If kind = "custom" Then label = customLabel Else label = CaptionLabel(p, kind)
    If Len(label) = 0 Then Exit Sub
    Set r = Selection.Range
    r.Collapse wdCollapseStart
    Set f = doc.Fields.Add(r, wdFieldEmpty, "TOC \h \z \c """ & SeqId(label) & """", False)
    f.Update
End Sub
