Option Explicit

' Two aligned columns (keys | function) in a ListBox; the Google Drive note sits under the list.
' The search box (owner round 4) keeps the rows whose keys or function contain the typed words; the
' ribbon box "Cari shortcut" opens the form with its text already in it.
' Every action is listed, the ones without a key marked "(tanpa shortcut)" (owner feedback round 3).
' A hidden third column holds the action id: double-click or Enter on a row runs it (RunSelected).

Private mRows As Collection             ' every row as "keys<Tab>function<Tab>action id"

Private Sub UserForm_Initialize()
    Dim lines() As String, i As Long
    ApplyFormCaptions Me
    lstKeys.ColumnCount = 3
    lstKeys.ColumnWidths = "130 pt;270 pt;0 pt"
    Set mRows = New Collection
    lines = Split(ShortcutRows(), vbLf)
    For i = 0 To UBound(lines)
        If Len(lines(i)) > 0 Then mRows.Add lines(i)
    Next i
    lblNote.Caption = T("msg.shortcuts.runHint") & vbLf & SK_ShortcutNote()
    txtSearch.Text = TakeShortcutFilter()
    FillList
End Sub

Public Sub FillList()
    Dim row As Variant, parts() As String
    lstKeys.Clear
    For Each row In mRows
        If ShortcutMatches(ShortcutRowText(CStr(row)), txtSearch.Text) Then
            parts = Split(CStr(row), vbTab)
            lstKeys.AddItem parts(0)
            If UBound(parts) >= 1 Then lstKeys.List(lstKeys.ListCount - 1, 1) = parts(1)
            If UBound(parts) >= 2 Then lstKeys.List(lstKeys.ListCount - 1, 2) = parts(2)
        End If
    Next row
End Sub

' The chosen row's action runs after the form is gone (ShowShortcuts), so it applies to the document.
Public Sub RunSelected()
    If lstKeys.ListIndex < 0 Then Exit Sub
    SetShortcutChoice CStr(lstKeys.List(lstKeys.ListIndex, 2))
    Unload Me
End Sub

Private Sub lstKeys_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RunSelected
End Sub

Private Sub lstKeys_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        RunSelected
    End If
End Sub

Private Sub txtSearch_Change()
    If Not mRows Is Nothing Then FillList
End Sub

Public Sub btnClose_Click()
    Unload Me
End Sub

' Mouse wheel / touchpad scrolling while the form is shown (modWheel); every close path removes it.
Private Sub UserForm_Activate()
    ThemeActivate Me
    WheelOn Me
    txtSearch.SetFocus
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
