Option Explicit

Private mItems As Collection
Private mOn() As Boolean            ' the "checked" state of each row (list index - 0 based)
Private mReady As Boolean

Private Function RowText(ByVal i As Long) As String
    Dim parts() As String
    parts = Split(mItems(i + 1), "|", 4)
    RowText = IIf(mOn(i), "[x] ", "[ ] ") & LevelText(parts(1), parts(2)) & _
              IIf(parts(2) = "HNUM", " (hapus nomor ketikan)", "") & "  " & parts(3)
End Function

' Plain list (no blue full-row selection for rows that are only ticked, P2): a row is ticked or
' unticked by a click or the space bar; its state lives in mOn.
Private Sub Toggle(ByVal i As Long)
    If i < 0 Or i >= lstItems.ListCount Then Exit Sub
    mOn(i) = Not mOn(i)
    lstItems.List(i) = RowText(i)
End Sub

Private Sub lstItems_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mReady And Button = 1 Then
        Toggle lstItems.ListIndex
        lstItems.ListIndex = -1         ' a later click on the empty area must not toggle this row again
    End If
End Sub

Private Sub lstItems_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 32 Then Toggle lstItems.ListIndex: KeyCode = 0
End Sub

Private Function LevelText(ByVal level As String, ByVal kind As String) As String
    If kind = "NONBAB" Then
        LevelText = "[Non-bab]"
    ElseIf level = "1" Then
        LevelText = "[BAB]"
    Else
        LevelText = "[Sub-bab " & level & "]"
    End If
End Function

' List sized to its rows, buttons and form right under it (no big empty area, P2). Also run when
' the form is shown: Word re-applies the designed list size after Initialize.
Public Sub FitLayout()
    Dim h As Single
    On Error Resume Next
    h = mItems.Count * 12 + 8
    If h < 60 Then h = 60
    If h > 270 Then h = 270
    lstItems.Height = h
    btnApply.Top = lstItems.Top + h + 8
    btnCancel.Top = btnApply.Top
    Me.Height = btnApply.Top + btnApply.Height + 42
End Sub

Private Sub UserForm_Activate()
    FitLayout
End Sub

Private Sub UserForm_Initialize()
    Dim i As Long
    On Error GoTo Fail
    Set mItems = RemapPreview(ActiveDocument)
    If mItems.Count > 0 Then ReDim mOn(0 To mItems.Count - 1)
    For i = 0 To mItems.Count - 1
        mOn(i) = True
        lstItems.AddItem RowText(i)
    Next i
    lstItems.ListIndex = -1
    lblInfo.Caption = mItems.Count & " judul ditemukan. Baris bertanda [x] akan dirapikan. " & _
                      "Klik baris (atau tekan spasi) untuk menghapus tandanya bila bukan judul, lalu klik Terapkan."
    FitLayout
    mReady = True
    Exit Sub
Fail:
    WriteLog "ERROR frmRemap init err=" & Err.Number & " " & Err.Description
    mReady = True
End Sub

Private Sub btnApply_Click()
    Dim sel As New Collection, i As Long
    Dim lErrNum As Long, sErrDesc As String
    For i = 0 To lstItems.ListCount - 1
        If mOn(i) Then sel.Add mItems(i + 1)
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
