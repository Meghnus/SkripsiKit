Attribute VB_Name = "modBody"
Option Explicit

Public Sub DoBody(ByVal level As Long)
    Dim para As Variant, c As Collection
    Set c = SelectedParagraphs()
    For Each para In c
        If FormatTarget(para, c.Count) Then
            para.Style = ActiveDocument.Styles(ST_BODY_PREFIX & level)
            para.Reset
        End If
    Next para
End Sub

Private Function IsPoinStyle(ByVal para As Paragraph) As Boolean
    IsPoinStyle = (Left$(ParaStyleName(para), Len(ST_LIST_PREFIX)) = ST_LIST_PREFIX)
End Function

' Numbered points (list.1-3) are numbered by their style (SK Poin n, linked to SK_Poin). A new list
' is started and a list is continued with Word's own commands ("Restart at 1" / "Continue
' Numbering", task 8c): they keep every point in the one list template the styles are linked to.
' Restarting with another copy of the template (as before) made a separate list that Word's
' right-click commands could not join, and the next point continued the first list instead.
'   - level 1 after a paragraph that is not a point (title, body text): a new list, 1.
'   - after a point: the point joins that point's list (also when that list was restarted).
Public Sub DoListItem(ByVal level As Long)
    Dim para As Variant, prev As Paragraph, c As Collection, keep As Range, isPoin As Boolean
    Set c = SelectedParagraphs()
    Set keep = Selection.Range.Duplicate
    For Each para In c
        If FormatTarget(para, c.Count) Then
            Set prev = para.Previous
            isPoin = False
            If Not prev Is Nothing Then isPoin = IsPoinStyle(prev)
            para.Style = ActiveDocument.Styles(ST_LIST_PREFIX & level)
            para.Reset
            If isPoin Then
                If Not SameList(para, prev) Then
                    ListCommand para, "NumberingContinue"
                    If Not SameList(para, prev) Then ApplyPoinList para, level, True
                End If
            ElseIf level = 1 Then
                If para.Range.ListFormat.ListValue <> 1 Then
                    ListCommand para, "NumberingRestart"
                    If para.Range.ListFormat.ListValue <> 1 Then ApplyPoinList para, 1, False
                End If
            End If
        End If
    Next para
    keep.Select
End Sub

Private Function SameList(ByVal a As Paragraph, ByVal b As Paragraph) As Boolean
    On Error Resume Next
    SameList = (a.Range.ListFormat.List.Range.Start = b.Range.ListFormat.List.Range.Start)
End Function

' Word's own list command on one paragraph (the commands work on the selection).
Private Sub ListCommand(ByVal para As Paragraph, ByVal idMso As String)
    Dim r As Range
    Set r = para.Range
    r.Collapse wdCollapseStart
    r.Select
    On Error Resume Next
    FailPoint "listcommand"                     ' test hook: the command fails
    If Err.Number = 0 Then Application.CommandBars.ExecuteMso idMso
    If Err.Number <> 0 Then WriteLog "WARN " & idMso & " err=" & Err.Number & " " & Err.Description
End Sub

' Fallback when Word's command failed or did nothing (disabled, protected view; final review #8): the
' template call used before task 8c. A list restarted this way is a list of its own, which Word's
' right-click commands may not join, but the points are numbered right.
Private Sub ApplyPoinList(ByVal para As Paragraph, ByVal level As Long, ByVal continuePrev As Boolean)
    Dim lt As ListTemplate
    Set lt = FindListTemplate(ActiveDocument, "SK_Poin")
    If lt Is Nothing Then Exit Sub
    WriteLog "WARN list fallback continue=" & continuePrev
    para.Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=lt, ContinuePreviousList:=continuePrev, _
        ApplyTo:=wdListApplyToThisPointForward, ApplyLevel:=level
End Sub

Public Sub DoSpacing(ByVal lines As Double)
    SetLineSpacing Selection.ParagraphFormat, lines
End Sub
