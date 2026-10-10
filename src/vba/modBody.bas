Attribute VB_Name = "modBody"
Option Explicit

Public Sub DoBody(ByVal level As Long)
    Dim para As Variant
    For Each para In SelectedParagraphs()
        If Not IsBlankPara(para) Then
            para.Style = ActiveDocument.Styles(ST_BODY_PREFIX & level)
            para.Reset
        End If
    Next para
End Sub

Private Function IsPoinStyle(ByVal para As Paragraph) As Boolean
    IsPoinStyle = (Left$(ParaStyleName(para), Len(ST_LIST_PREFIX)) = ST_LIST_PREFIX)
End Function

Public Sub DoListItem(ByVal level As Long)
    Dim para As Variant, prev As Paragraph, lt As ListTemplate, restart As Boolean
    Set lt = FindListTemplate(ActiveDocument, "SK_Poin")
    For Each para In SelectedParagraphs()
        If Not IsBlankPara(para) Then
            Set prev = para.Previous
            para.Style = ActiveDocument.Styles(ST_LIST_PREFIX & level)
            para.Reset
            If level = 1 Then
                restart = True
                If Not prev Is Nothing Then restart = Not IsPoinStyle(prev)
                If restart Then
                    para.Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=lt, _
                        ContinuePreviousList:=False, ApplyTo:=wdListApplyToThisPointForward, ApplyLevel:=1
                End If
            End If
        End If
    Next para
End Sub

Public Sub DoSpacing(ByVal lines As Double)
    SetLineSpacing Selection.ParagraphFormat, lines
End Sub
