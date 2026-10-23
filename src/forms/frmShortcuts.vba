Option Explicit

' Two aligned columns (keys | function) in a ListBox; the Google Drive note sits under the list.
' The search box (owner round 4) keeps the rows whose keys or function contain the typed words; the
' ribbon box "Cari shortcut" opens the form with its text already in it.

Private mRows As Collection             ' every row as "keys<Tab>function"

Private Sub UserForm_Initialize()
    Dim lines() As String, i As Long
    ApplyFormCaptions Me
    lstKeys.ColumnCount = 2
    lstKeys.ColumnWidths = "130 pt;270 pt"
    Set mRows = New Collection
    lines = Split(SK_ShortcutListText(), vbLf)
    For i = 0 To UBound(lines)
        If Len(lines(i)) > 0 Then mRows.Add lines(i)
    Next i
    lblNote.Caption = SK_ShortcutNote()
    txtSearch.Text = TakeShortcutFilter()
    FillList
End Sub

Public Sub FillList()
    Dim row As Variant, parts() As String
    lstKeys.Clear
    For Each row In mRows
        If ShortcutMatches(CStr(row), txtSearch.Text) Then
            parts = Split(CStr(row), vbTab, 2)
            lstKeys.AddItem parts(0)
            If UBound(parts) >= 1 Then lstKeys.List(lstKeys.ListCount - 1, 1) = parts(1)
        End If
    Next row
End Sub

Private Sub txtSearch_Change()
    If Not mRows Is Nothing Then FillList
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' Mouse wheel / touchpad scrolling while the form is shown (modWheel); every close path removes it.
Private Sub UserForm_Activate()
    WheelOn Me
    txtSearch.SetFocus
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
