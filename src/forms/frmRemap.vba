Option Explicit

Private mItems As Collection

Private Function LevelText(ByVal level As String, ByVal kind As String) As String
    If kind = "NONBAB" Then
        LevelText = "[Non-bab]"
    ElseIf level = "1" Then
        LevelText = "[BAB]"
    Else
        LevelText = "[Sub-bab " & level & "]"
    End If
End Function

Private Sub UserForm_Initialize()
    Dim i As Long, parts() As String
    Set mItems = RemapPreview(ActiveDocument)
    For i = 1 To mItems.Count
        parts = Split(mItems(i), "|", 4)
        lstItems.AddItem LevelText(parts(1), parts(2)) & IIf(parts(2) = "HNUM", " (hapus nomor ketikan)", "") & "  " & parts(3)
        lstItems.Selected(i - 1) = True
    Next i
    lblInfo.Caption = mItems.Count & " judul ditemukan. Hapus centang pada baris yang bukan judul, lalu klik Terapkan."
End Sub

Private Sub btnApply_Click()
    Dim sel As New Collection, i As Long
    Dim lErrNum As Long, sErrDesc As String
    For i = 0 To lstItems.ListCount - 1
        If lstItems.Selected(i) Then sel.Add mItems(i + 1)
    Next i
    Me.Hide
    If sel.Count > 0 Then
        On Error GoTo Fail
        If RemapCommit(ActiveDocument, sel) Then
            On Error GoTo 0
            Notify sel.Count & " judul sudah dirapikan. Ctrl+Z membatalkan."
        End If
    End If
    Unload Me
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR frmRemap err=" & lErrNum & " " & sErrDesc
    Notify "Maaf, judul gagal dirapikan." & vbCr & "Rincian: " & sErrDesc, True
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
