Attribute VB_Name = "modTOC"
Option Explicit

Public Function TocCode(ByVal depth As Long) As String
    Dim sep As String
    sep = Application.International(wdListSeparator)
    TocCode = "TOC \o ""1-" & depth & """ \h \z \t """ & ST_NONCHAPTER & sep & "1"""
End Function

Public Function SK_TocCode(ByVal depth As Long) As String
    SK_TocCode = TocCode(depth)
End Function

Private Function AskTocDepth() As Long
    Dim d As Long, answer As String, v As Double
    d = 3
    On Error Resume Next
    d = CLng(SK_GetSetting("tocDepth"))
    On Error GoTo 0
    If d < 1 Or d > 9 Then d = 3
    If Not SK_IsQuiet() Then
        answer = InputBox(T("msg.toc.depthPrompt"), "SkripsiKit", CStr(d))
        If Len(answer) = 0 Then AskTocDepth = 0: Exit Function
        v = Val(answer)
        If v < 1 Or v > 9 Then
            Notify T("msg.toc.depthRange", d)
        Else
            d = CInt(v)
        End If
    End If
    AskTocDepth = d
End Function

Public Sub InsertToc()
    Dim depth As Long, r As Range, f As Field, doc As Document, toc As TableOfContents
    Dim para As Paragraph, pos As Long, target As Long
    Set doc = ActiveDocument
    If Selection.Information(wdWithInTable) Then
        Notify T("msg.toc.inTable")
        Exit Sub
    End If
    CoverTitlePass doc                          ' the cover title is never listed
    If doc.TablesOfContents.Count > 0 Then
        doc.TablesOfContents(1).Update
        FixTocBreaks doc
        Notify T("msg.toc.exists")
        Exit Sub
    End If
    depth = AskTocDepth()
    If depth = 0 Then Exit Sub
    Set para = Selection.Paragraphs(1)
    pos = Selection.Range.Start
    If IsBlankPara(para) Then
        target = para.Range.Start
    ElseIf pos <= para.Range.Start Then
        doc.Range(pos, pos).InsertAfter vbCr
        target = pos
    ElseIf pos >= para.Range.End - 1 Then
        doc.Range(pos, pos).InsertAfter vbCr
        target = pos + 1
    Else
        doc.Range(pos, pos).InsertAfter vbCr & vbCr
        target = pos + 1
    End If
    Set r = doc.Range(target, target)
    r.Paragraphs(1).Style = doc.Styles(wdStyleNormal)
    Set f = doc.Fields.Add(r, wdFieldEmpty, TocCode(depth), False)
    f.Update
    FixTocBreaks doc
End Sub

' Rebuilds every unlocked Daftar Isi (after a title changed style, e.g. the cover answer, SetCover).
Public Sub RefreshTocs(ByVal doc As Document)
    Dim toc As Object
    For Each toc In doc.TablesOfContents
        If Not TocLocked(doc, toc) Then toc.Update
    Next toc
    FixTocBreaks doc
End Sub

' Limitation: native F9 / print-time field update can restore the 2-line (Chr(11)) entries;
' running SkripsiKit Perbarui (fields.update) fixes them again.
Public Sub FixTocBreaks(ByVal doc As Document)
    Dim toc As Object
    For Each toc In doc.TablesOfContents
        JoinLineBreaks toc.Range
    Next toc
    For Each toc In doc.TablesOfFigures          ' APA captions hold Chr(11) too (M4)
        JoinLineBreaks toc.Range
    Next toc
    BlankEmptyCaptionLists doc
End Sub

' A list of figures/tables/appendices with no caption yet shows nothing, not Word's own English text
' ("No table of figures entries found."); SkripsiKit's message says why it is empty. It fills in on
' the next update once a caption exists.
Private Sub BlankEmptyCaptionLists(ByVal doc As Document)
    Dim f As Field, code As String, p As Long, q As Long, n As Long
    For Each f In doc.Fields
        n = n + 1
        BusyBreathe n                                ' a long document holds hundreds of fields
        If f.Type = wdFieldTOC Then
            code = f.Code.Text
            p = InStr(1, code, "\c """, vbTextCompare)
            If p > 0 Then q = InStr(p + 4, code, """") Else q = 0
            If q > p + 4 Then
                If Not HasCaptionOf(doc, Mid$(code, p + 4, q - p - 4)) Then
                    If Len(f.Result.Text) > 0 Then f.Result.Text = ""
                End If
            End If
        End If
    Next f
End Sub

Private Sub JoinLineBreaks(ByVal r As Range)
    With r.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = "^l"
        .Replacement.Text = " "
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = False
        .Execute Replace:=wdReplaceAll
    End With
End Sub

' I6: only the field types SkripsiKit relies on are updated. INCLUDEPICTURE, INCLUDETEXT, LINK, DDE,
' DDEAUTO, ADDIN (Mendeley/Zotero), FILLIN, ASK, MERGEFIELD and every other type keep their result:
' re-reading a missing source would replace a pasted picture or table by an error text.
' TOC fields are refreshed through TablesOfContents / TablesOfFigures below. CITATION, BIBLIOGRAPHY
' (Word's own References > Insert Citation) and NOTEREF read only the document's own sources and
' notes, so they are safe to refresh (m2).
Public Function UpdatableField(ByVal fieldType As Long) As Boolean
    Select Case fieldType
        Case wdFieldSequence, wdFieldPage, wdFieldNumPages, wdFieldSectionPages, wdFieldRef, _
             wdFieldPageRef, wdFieldStyleRef, wdFieldNoteRef, wdFieldCitation, wdFieldBibliography
            UpdatableField = True
    End Select
End Function

Public Function SK_UpdatableField(ByVal fieldType As Long) As Boolean
    SK_UpdatableField = UpdatableField(fieldType)
End Function

Private Function TocLocked(ByVal doc As Document, ByVal toc As Object) As Boolean
    Dim f As Field
    On Error Resume Next
    For Each f In doc.Fields
        If f.Type = wdFieldTOC Then
            If f.Locked Then
                If f.Result.Start >= toc.Range.Start - 1 And f.Result.Start <= toc.Range.End Then TocLocked = True
            End If
        End If
    Next f
End Function

Public Sub UpdateAllFields(ByVal doc As Document)
    Dim story As Range, cur As Range, f As Field, toc As Object, n As Long
    Dim skipped As Long, failed As Long, wasUpd As Boolean, ok As Boolean
    wasUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Cleanup
    CoverTitlePass doc                          ' the Daftar Isi below then drops the cover title
    For Each story In doc.StoryRanges
        Set cur = story
        Do While Not cur Is Nothing
            On Error Resume Next
            For Each f In cur.Fields
                n = n + 1
                BusyBreathe n                            ' every field updated: let Word repaint
                If f.Locked Then
                    skipped = skipped + 1
                ElseIf UpdatableField(f.Type) Then
                    ok = False
                    ok = f.Update                         ' m3: one failure counts once
                    If Err.Number <> 0 Or Not ok Then failed = failed + 1
                    Err.Clear
                End If
            Next f
            Set cur = cur.NextStoryRange
            If Err.Number <> 0 Then Err.Clear: Set cur = Nothing
            On Error GoTo Cleanup
        Loop
    Next story
    For Each toc In doc.TablesOfContents
        If Not TocLocked(doc, toc) Then toc.Update
    Next toc
    For Each toc In doc.TablesOfFigures
        If Not TocLocked(doc, toc) Then toc.Update
    Next toc
    FixTocBreaks doc
    On Error Resume Next
    For Each toc In doc.TablesOfContents
        If Not TocLocked(doc, toc) Then toc.UpdatePageNumbers
        Err.Clear
    Next toc
    For Each toc In doc.TablesOfFigures
        If Not TocLocked(doc, toc) Then toc.UpdatePageNumbers
        Err.Clear
    Next toc
    BlankEmptyCaptionLists doc                   ' page numbers above bring Word's text back
    On Error GoTo Cleanup
Cleanup:
    Application.ScreenUpdating = wasUpd
    If Err.Number <> 0 Then
        WriteLog "UpdateAllFields err=" & Err.Number & " " & Err.Description
        failed = failed + 1
        Err.Clear
    End If
    If skipped + failed > 0 Then
        Notify T("msg.toc.fieldsSkipped", skipped, failed)
    End If
End Sub

Public Sub SK_UpdateAllFields()
    UpdateAllFields ActiveDocument
End Sub

' M6: numbering.update also repairs Heading 1 paragraphs that lack the chapter SEQ field (style applied
' from Word's gallery or pasted), so caption chapter numbers count them.
Public Sub RepairChapterFields(ByVal doc As Document)
    Dim para As Paragraph, f As Field, has As Boolean, r As Range, fld As Field, h1 As String
    h1 = doc.Styles(wdStyleHeading1).NameLocal
    For Each para In doc.Paragraphs
        If ParaStyleName(para) = h1 Then
            has = False
            For Each f In para.Range.Fields
                If InStr(1, f.Code.Text, "SEQ " & SEQ_CHAPTER, vbTextCompare) > 0 Then has = True: Exit For
            Next f
            If Not has And Len(para.Range.Text) > 1 Then
                Set fld = AddChapterField(para)
                fld.Code.Font.AllCaps = False
                ShowFieldResult fld
            End If
        End If
    Next para
    MoveChapterFieldsToStart doc
End Sub

' Titles made before task 8b carry the chapter field at the END of the paragraph, where Enter after the
' typed title still split off a numbered "BAB" paragraph. Such a field is moved to the start
' (AddChapterField); the title text itself is not touched. Run by numbering.update and by the style
' upgrade of a document styled by an older version (EnsureStyles, final review #2).
Public Sub MoveChapterFieldsToStart(ByVal doc As Document)
    Dim para As Paragraph, f As Field, fld As Field, h1 As String
    h1 = doc.Styles(wdStyleHeading1).NameLocal
    For Each para In doc.Paragraphs
        If ParaStyleName(para) = h1 Then
            For Each f In para.Range.Fields
                If InStr(1, f.Code.Text, "SEQ " & SEQ_CHAPTER, vbTextCompare) > 0 Then
                    If f.Code.Start - 1 > para.Range.Start Then      ' the field's begin mark is not first
                        f.Delete
                        Set fld = AddChapterField(para)
                        fld.Code.Font.AllCaps = False
                        ShowFieldResult fld
                    End If
                    Exit For
                End If
            Next f
        End If
    Next para
End Sub
