Option Explicit

' Two aligned columns (keys | function) in a ListBox; the Google Drive note sits under the list.
Private Sub UserForm_Initialize()
    Dim lines() As String, parts() As String, i As Long
    ApplyFormCaptions Me
    lstKeys.ColumnCount = 2
    lstKeys.ColumnWidths = "130 pt;270 pt"
    lines = Split(SK_ShortcutListText(), vbLf)
    For i = 0 To UBound(lines)
        If Len(lines(i)) > 0 Then
            parts = Split(lines(i), vbTab, 2)
            lstKeys.AddItem parts(0)
            If UBound(parts) >= 1 Then lstKeys.List(lstKeys.ListCount - 1, 1) = parts(1)
        End If
    Next i
    lblNote.Caption = SK_ShortcutNote()
End Sub

Private Sub btnClose_Click()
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
