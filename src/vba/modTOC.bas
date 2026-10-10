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
    Dim d As Long, answer As String
    d = 3
    On Error Resume Next
    d = CLng(SK_GetSetting("tocDepth"))
    On Error GoTo 0
    If Not SK_IsQuiet() Then
        answer = InputBox("Daftar isi ditampilkan sampai level berapa? (1-9)", "SkripsiKit", CStr(d))
        If Len(answer) = 0 Then AskTocDepth = 0: Exit Function
        If IsNumeric(answer) Then d = CLng(answer)
    End If
    If d < 1 Or d > 9 Then d = 3
    AskTocDepth = d
End Function

Public Sub InsertToc()
    Dim depth As Long, r As Range, f As Field
    For Each f In ActiveDocument.Fields
        If f.Type = wdFieldTOC Then
            If InStr(1, f.Code.Text, "\c """, vbTextCompare) = 0 Then
                f.Update
                FixTocBreaks ActiveDocument
                Notify "Daftar isi sudah ada, jadi hanya diperbarui."
                Exit Sub
            End If
        End If
    Next f
    depth = AskTocDepth()
    If depth = 0 Then Exit Sub
    Set r = Selection.Range
    r.Collapse wdCollapseStart
    Set f = ActiveDocument.Fields.Add(r, wdFieldEmpty, TocCode(depth), False)
    f.Update
    FixTocBreaks ActiveDocument
End Sub

Public Sub FixTocBreaks(ByVal doc As Document)
    Dim f As Field, r As Range
    For Each f In doc.Fields
        If f.Type = wdFieldTOC Then
            Set r = f.Result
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
        End If
    Next f
End Sub

Public Sub UpdateAllFields(ByVal doc As Document)
    Dim story As Range, cur As Range, toc As TableOfContents, tof As TableOfFigures
    For Each story In doc.StoryRanges
        Set cur = story
        Do
            cur.Fields.Update
            Set cur = cur.NextStoryRange
        Loop Until cur Is Nothing
    Next story
    For Each toc In doc.TablesOfContents
        toc.Update
    Next toc
    For Each tof In doc.TablesOfFigures
        tof.Update
    Next tof
    FixTocBreaks doc
End Sub

Public Sub SK_UpdateAllFields()
    UpdateAllFields ActiveDocument
End Sub
