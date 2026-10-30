Option Explicit

' Task 29 (P11): Ganti shortcut Periksa EYD. The list shows the candidates of profiles/keys/eyd-shortcut.json
' that are free on this PC (EydKeyChoices) plus "(tanpa shortcut)", the bound key selected. A hidden second
' column holds the value: the keys, or "-" for none. Simpan stores eyd.shortcut and binds again
' (EydSaveShortcut); Batal changes nothing.

Private Sub UserForm_Initialize()
    Dim c As Variant, cur As String, i As Long
    ApplyFormCaptions Me
    lstKeys.ColumnCount = 2
    lstKeys.ColumnWidths = "250 pt;0 pt"
    For Each c In EydKeyChoices()
        lstKeys.AddItem CStr(c)
        lstKeys.List(lstKeys.ListCount - 1, 1) = CStr(c)
    Next c
    lstKeys.AddItem T("msg.shortcuts.noKey")
    lstKeys.List(lstKeys.ListCount - 1, 1) = "-"
    cur = EydBoundKey()
    If Len(cur) = 0 Then cur = "-"
    For i = 0 To lstKeys.ListCount - 1
        If lstKeys.List(i, 1) = cur Then lstKeys.ListIndex = i
    Next i
End Sub

Public Sub btnSave_Click()
    Dim v As String
    If lstKeys.ListIndex < 0 Then
        Unload Me
        Exit Sub
    End If
    v = CStr(lstKeys.List(lstKeys.ListIndex, 1))
    Me.Hide
    EydSaveShortcut v
    Unload Me
End Sub

Public Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub lstKeys_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnSave_Click
End Sub

' Mouse wheel / touchpad scrolling of the list (modWheel); every close path removes it.
Private Sub UserForm_Activate()
    ThemeActivate Me
    WheelOn Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
