Option Explicit

Private Sub UserForm_Initialize()
    txtList.Text = Replace(SK_ShortcutListText(), vbLf, vbCrLf)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
