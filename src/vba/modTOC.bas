Attribute VB_Name = "modTOC"
Option Explicit

' 0 = not known, 1 = no list is locked, 2 = some list is locked: read once per UpdateAllFields (the lock state
' does not change while it runs), so HasCaptionOf / FieldStretches do not read it list by list.
Private mLockState As Long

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
        AlignTocNumbers doc, toc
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
    Dim f As Field, it As Variant, code As String, p As Long, q As Long, n As Long
    For Each it In CaptionListFields(doc)
        Set f = it
        n = n + 1
        BusyBreathe n
        code = f.Code.Text
        p = InStr(1, code, "\c """, vbTextCompare)
        If p > 0 Then q = InStr(p + 4, code, """") Else q = 0
        If q > p + 4 Then
            If Not HasCaptionOf(doc, Mid$(code, p + 4, q - p - 4)) Then
                If Len(f.Result.Text) > 0 Then f.Result.Text = ""
            End If
        End If
    Next it
End Sub

' The TOC fields of the main story (Daftar Isi and the lists of figures / tables / appendices), found
' through TablesOfContents / TablesOfFigures: walking doc.Fields instead costs seconds on a long document
' (hundreds of PAGEREF / HYPERLINK fields inside the lists, and every read of one is slow).
Public Function CaptionListFields(ByVal doc As Document) As Collection
    Dim c As New Collection, toc As Object, f As Field
    On Error Resume Next
    For Each toc In doc.TablesOfFigures
        Set f = Nothing
        Set f = TocFieldOf(toc)
        If Not f Is Nothing Then c.Add f
    Next toc
    For Each toc In doc.TablesOfContents
        Set f = Nothing
        Set f = TocFieldOf(toc)
        If Not f Is Nothing Then c.Add f
    Next toc
    Set CaptionListFields = c
End Function

' The TOC field a TableOfContents / TableOfFigures object stands for. Its range normally starts at the field;
' when it does not, Fields(1) can be a nested PAGEREF / HYPERLINK, so the first TOC field of the range is
' taken, and as the last resort the TOC field of the document whose result starts there.
Private Function TocFieldOf(ByVal toc As Object) As Field
    Dim r As Range, f As Field, d As Document
    On Error Resume Next
    Set r = toc.Range
    If r Is Nothing Then Exit Function
    If r.Fields.Count > 0 Then
        Set f = r.Fields(1)
        If Err.Number = 0 Then
            If f.Type = wdFieldTOC Then
                Set TocFieldOf = f
                Exit Function
            End If
        End If
        Err.Clear
        For Each f In r.Fields
            If f.Type = wdFieldTOC Then
                Set TocFieldOf = f
                Exit Function
            End If
        Next f
    End If
    Set d = r.Document
    For Each f In d.Fields
        If f.Type = wdFieldTOC Then
            If f.Result.Start >= r.Start - 1 And f.Result.Start <= r.End Then
                Set TocFieldOf = f
                Exit Function
            End If
        End If
    Next f
End Function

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

Private Function AnyListLocked(ByVal doc As Document) As Boolean
    Dim f As Variant
    On Error Resume Next
    For Each f In CaptionListFields(doc)
        If f.Locked Then AnyListLocked = True: Exit Function
    Next f
End Function

Private Function TocLocked(ByVal doc As Document, ByVal toc As Object) As Boolean
    Dim f As Field
    If mLockState = 1 Then Exit Function
    On Error Resume Next
    Set f = TocFieldOf(toc)
    If Not f Is Nothing Then TocLocked = f.Locked
End Function

' The stretches of the main story that hold the fields to update one by one: everything except the
' Daftar Isi and the lists that are rebuilt below (toc.Update). Their PAGEREF / HYPERLINK fields are made
' again by that rebuild; updating them one by one first cost about a second EACH on a long document
' (350-page book: minutes) and changes nothing in the result. A locked list is not rebuilt, so its
' fields stay in a stretch and are updated as before.
Public Function FieldStretches(ByVal doc As Document) As Collection
    Dim c As New Collection, cuts As New Collection, toc As Object, i As Long, j As Long
    Dim a() As Long, b() As Long, n As Long, pos As Long, endPos As Long, t As Long
    On Error Resume Next
    For Each toc In doc.TablesOfContents
        If Not TocLocked(doc, toc) Then cuts.Add Array(toc.Range.Start, toc.Range.End)
    Next toc
    For Each toc In doc.TablesOfFigures
        If Not TocLocked(doc, toc) Then cuts.Add Array(toc.Range.Start, toc.Range.End)
    Next toc
    On Error GoTo 0
    n = cuts.Count
    endPos = doc.Content.End
    If n = 0 Then
        c.Add doc.Content
        Set FieldStretches = c
        Exit Function
    End If
    ReDim a(1 To n)
    ReDim b(1 To n)
    For i = 1 To n
        a(i) = cuts(i)(0)
        b(i) = cuts(i)(1)
    Next i
    For i = 2 To n                               ' a few lists: insertion sort by start
        For j = i To 2 Step -1
            If a(j) >= a(j - 1) Then Exit For
            t = a(j): a(j) = a(j - 1): a(j - 1) = t
            t = b(j): b(j) = b(j - 1): b(j - 1) = t
        Next j
    Next i
    pos = 0
    For i = 1 To n
        If a(i) > pos Then c.Add doc.Range(pos, a(i))
        If b(i) > pos Then pos = b(i)
    Next i
    If pos < endPos Then c.Add doc.Range(pos, endPos)
    Set FieldStretches = c
End Function

' Updates the whitelisted fields of rng one by one (UpdatableField) and counts them as UpdateAllFields does.
Private Sub UpdateFieldsIn(ByVal rng As Range, ByRef n As Long, ByRef skipped As Long, ByRef failed As Long)
    Dim f As Field, ok As Boolean
    On Error Resume Next                                 ' an error here must not end the loop (as before)
    For Each f In rng.Fields
        n = n + 1
        BusyBreathe n                                    ' every field updated: let Word repaint
        If f.Locked Then
            skipped = skipped + 1
        ElseIf UpdatableField(f.Type) Then
            ok = False
            ok = f.Update                                ' m3: one failure counts once
            If Err.Number <> 0 Or Not ok Then failed = failed + 1
            Err.Clear
        End If
    Next f
End Sub

Public Sub UpdateAllFields(ByVal doc As Document)
    Dim story As Range, cur As Range, seg As Variant, toc As Object, n As Long
    Dim skipped As Long, failed As Long, wasUpd As Boolean
    wasUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Cleanup
    If AnyListLocked(doc) Then mLockState = 2 Else mLockState = 1
    CoverTitlePass doc                          ' the Daftar Isi below then drops the cover title
    SyncFootnoteNumbers doc                     ' per-chapter footnote starts after notes were added
    If IsStyled(doc) Then TidyTitles doc        ' titles moved between chapters; before the pages are read
    For Each story In doc.StoryRanges
        If story.StoryType = wdMainTextStory Then
            On Error Resume Next
            For Each seg In FieldStretches(doc)
                UpdateFieldsIn seg, n, skipped, failed
            Next seg
            Err.Clear
            On Error GoTo Cleanup
        Else
            Set cur = story
            Do While Not cur Is Nothing
                On Error Resume Next
                UpdateFieldsIn cur, n, skipped, failed
                Set cur = cur.NextStoryRange
                If Err.Number <> 0 Then Err.Clear: Set cur = Nothing
                On Error GoTo Cleanup
            Loop
        End If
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
    mLockState = 0
    If Err.Number <> 0 Then
        WriteLog "UpdateAllFields err=" & Err.Number & " " & Err.Description
        failed = failed + 1
        Err.Clear
    End If
    If skipped + failed > 0 Then
        Notify T("msg.toc.fieldsSkipped", skipped, failed)
    End If
End Sub

' Test hook: "start-end;start-end" of the stretches of the active document that the field pass walks.
Public Function SK_FieldStretches() As String
    Dim seg As Variant, out As String
    For Each seg In FieldStretches(ActiveDocument)
        If Len(out) > 0 Then out = out & ";"
        out = out & seg.Start & "-" & seg.End
    Next seg
    SK_FieldStretches = out
End Function

Public Sub SK_UpdateAllFields()
    UpdateAllFields ActiveDocument
End Sub

' M6: numbering.update also repairs Heading 1 paragraphs that lack the chapter SEQ field (style applied
' from Word's gallery or pasted), so caption chapter numbers count them.
Public Sub RepairChapterFields(ByVal doc As Document)
    Dim para As Paragraph, it As Variant, f As Field, has As Boolean, r As Range, fld As Field
    For Each it In StyleParagraphs(doc, doc.Styles(wdStyleHeading1))       ' a Find, not a walk over every paragraph
        Set para = it
        has = False
        For Each f In para.Range.Fields
            If InStr(1, f.Code.Text, "SEQ " & SEQ_CHAPTER, vbTextCompare) > 0 Then has = True: Exit For
        Next f
        If Not has And Len(para.Range.Text) > 1 Then
            Set fld = AddChapterField(para)
            fld.Code.Font.AllCaps = False
            ShowFieldResult fld
        End If
    Next it
    MoveChapterFieldsToStart doc
End Sub

' Titles made before task 8b carry the chapter field at the END of the paragraph, where Enter after the
' typed title still split off a numbered "BAB" paragraph. Such a field is moved to the start
' (AddChapterField); the title text itself is not touched. Run by numbering.update and by the style
' upgrade of a document styled by an older version (EnsureStyles, final review #2).
Public Sub MoveChapterFieldsToStart(ByVal doc As Document)
    Dim para As Paragraph, it As Variant, f As Field, fld As Field
    For Each it In StyleParagraphs(doc, doc.Styles(wdStyleHeading1))       ' a Find, not a walk over every paragraph
        Set para = it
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
    Next it
End Sub
