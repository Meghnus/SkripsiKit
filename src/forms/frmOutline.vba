Option Explicit

' Kerangka Dokumen (mode Tugas): pick an outline; SK_InsertOutline inserts it at the caret.

Private Sub UserForm_Initialize()
    Dim ids As Collection, i As Long, dflt As String
    ApplyFormCaptions Me
    lblInfo.Caption = T("form.frmOutline.lblInfo")
    lblNote.Caption = T("form.frmOutline.lblNote")
    Set ids = OutlineIds()
    dflt = DefaultOutline(ActiveDocument)
    For i = 1 To ids.Count
        AddIdItem lstOutlines, CStr(ids(i)), OutlineName(CStr(ids(i)))
        If ids(i) = dflt Then lstOutlines.ListIndex = i - 1
    Next i
    If lstOutlines.ListIndex < 0 And lstOutlines.ListCount > 0 Then lstOutlines.ListIndex = 0
    chkCover.Value = True
    UpdateCover
End Sub

' PKM has no cover in its file (entered online): the check box follows the outline.
Private Sub UpdateCover()
    chkCover.Enabled = OutlineHasCover(ComboChoiceId(lstOutlines))
End Sub

Private Sub lstOutlines_Click()
    UpdateCover
End Sub

Private Sub btnInsert_Click()
    Dim id As String
    id = ComboChoiceId(lstOutlines)
    If Len(id) = 0 Then Exit Sub
    Me.Hide
    If SK_InsertOutline(id, CBool(chkCover.Value) And chkCover.Enabled) Then
        Notify T("msg.outline.done", OutlineName(id))
    End If
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

' Mouse wheel / touchpad scrolling while the form is shown (modWheel); every close path removes it.
Private Sub UserForm_Activate()
    WheelOn Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
