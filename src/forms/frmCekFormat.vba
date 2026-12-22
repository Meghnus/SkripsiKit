Option Explicit

' The result of Cek Format (modCekFormat), modeless like the EYD panel, at the right edge of Word's window.
'   lblSummary   which guideline, how many kinds of difference; "nothing found in what was checked"
'   lstRows      one row per kind; a click shows it in full (lblDetail), with the button that fixes it
'                (lblHint), and selects its first place in the document
'   btnPrev / btnNext   the places of that kind, in document order (they wrap around); lblPos "2 dari 37"
'   txtNotes     what was not checked, always filled
'   btnSetup     only while the document has no guideline of its own
' It shows modCekFormat's last result and never reads the document itself: CekGo finds a place again by its
' text and says so when the document was changed or closed since.

Private mFilling As Boolean     ' code fills the list: its Click does nothing
Private mPlace As Long          ' the place of the chosen row that is selected in the document

Private Sub UserForm_Initialize()
    ApplyFormCaptions Me
    Me.StartUpPosition = 0                              ' manual: PlacePanel puts it at Word's right edge
    Refill
End Sub

' The list from the last check; no row chosen.
Public Sub Refill()
    Dim i As Long
    mFilling = True
    lblSummary.Caption = CekSummary()
    lstRows.Clear
    For i = 1 To CekRowCount()
        lstRows.AddItem CekRowText(i)
    Next i
    lstRows.ListIndex = -1
    txtNotes.Text = Replace(CekNotes(), vbCr, vbCrLf)
    btnSetup.Visible = CekNeedsSetup()
    mFilling = False
    mPlace = 0
    ShowRow
    ThemeRefit Me
End Sub

Public Sub FocusList()
    On Error Resume Next
    If Me.Visible Then lstRows.SetFocus
End Sub

Private Function RowNo() As Long
    RowNo = lstRows.ListIndex + 1
End Function

' The texts and buttons of the chosen row.
Private Sub ShowRow()
    Dim n As Long
    If RowNo() < 1 Then
        lblDetail.Caption = ""
        lblHint.Caption = ""
        If lstRows.ListCount > 0 Then lblHint.Caption = T("cek.panel.pick")
        lblPos.Caption = ""
    Else
        lblDetail.Caption = CekRowText(RowNo())
        lblHint.Caption = CekRowHint(RowNo())
        n = CekPlaceCount(RowNo())
        lblPos.Caption = T("cek.panel.pos", mPlace, n)
    End If
    ThemeEnable Me, btnPrev, (n > 1)
    ThemeEnable Me, btnNext, (n > 1)
End Sub

Private Sub GoToPlace(ByVal k As Long)
    Dim n As Long, why As String
    If gSkBusy Or gEydBusy Or gRemapBusy Then Exit Sub  ' another command works (its DoEvents)
    If RowNo() < 1 Then Exit Sub
    n = CekPlaceCount(RowNo())
    If k < 1 Then k = n
    If k > n Then k = 1
    mPlace = k
    ShowRow
    why = CekGo(RowNo(), k)
    If Len(why) > 0 Then lblHint.Caption = why
End Sub

Public Sub lstRows_Click()
    If mFilling Then Exit Sub
    GoToPlace 1
End Sub

Public Sub btnPrev_Click()
    GoToPlace mPlace - 1
End Sub

Public Sub btnNext_Click()
    GoToPlace mPlace + 1
End Sub

Public Sub btnSetup_Click()
    SK_Run "setup.open"
End Sub

' An open panel is refilled by the check itself; a probe's form refills here.
Public Sub btnRecheck_Click()
    If Not CekAgain() Then Refill
End Sub

Public Sub btnClose_Click()
    Unload Me
End Sub

' Test hook (SK_FormProbe "cekformat:<ops>"): ";"-separated row=<i>, next, prev, recheck as the user would do
' them; then what the form shows, as JSON.
Public Function ProbeOps(ByVal ops As String) As String
    Dim op As Variant, d As Object, rows As New Collection, i As Long
    For Each op In Split(ops, ";")
        Select Case Split(op & "=", "=")(0)
            Case "row"
                mFilling = True
                lstRows.ListIndex = CLng(Split(op, "=")(1)) - 1
                mFilling = False
                lstRows_Click
            Case "next": btnNext_Click
            Case "prev": btnPrev_Click
            Case "recheck": btnRecheck_Click
        End Select
    Next op
    Set d = CreateObject("Scripting.Dictionary")
    d("summary") = lblSummary.Caption
    For i = 0 To lstRows.ListCount - 1
        rows.Add CStr(lstRows.List(i))
    Next i
    Set d("rows") = rows
    d("detail") = lblDetail.Caption
    d("hint") = lblHint.Caption
    d("pos") = lblPos.Caption
    d("notes") = txtNotes.Text
    d("setup") = btnSetup.Visible
    d("nav") = CBool(btnNext.Enabled)
    ProbeOps = JsonConverter.ConvertToJson(d)
End Function

Private Sub UserForm_Activate()
    ThemeActivate Me
    WheelOn Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
    CekPanelClosed
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
