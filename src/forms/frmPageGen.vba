Option Explicit

Private mProfileOutside As Boolean  ' the profile numbers the outer side: "follow the profile" is two-sided
Private mOddEven As Boolean         ' the user's own tick while the profile holds chkOddEven

Private Sub UserForm_Initialize()
    Dim lines() As String, i As Long, parts() As String, text As String, spec As Object, cur As String
    ApplyFormCaptions Me
    text = SK_TitleListText()
    If Len(text) > 0 Then
        lines = Split(text, vbLf)
        For i = 0 To UBound(lines)
            parts = Split(lines(i), "|", 3)
            lstTitles.AddItem parts(2)           ' BAB rows already start with their number (B11)
        Next i
    End If
    ' "" = the document profile's own positions (a campus guide's rule); a Setup Dokumen choice is preselected
    AddIdItem cboLayout, "", T("form.frmPageGen.layout.follow")
    AddIdItem cboLayout, "kananAtas", T("form.frmPageGen.layout.kananAtas")
    AddIdItem cboLayout, "bawahTengah", T("form.frmPageGen.layout.bawahTengah")
    AddIdItem cboLayout, "kananBawah", T("form.frmPageGen.layout.kananBawah")
    AddIdItem cboLayout, "kananBawahBab", T("form.frmPageGen.layout.kananBawahBab")
    cboLayout.ListIndex = 0
    Set spec = GetDocSpec(ActiveDocument)
    If spec.Exists("presets") Then
        If TypeName(spec("presets")) = "Dictionary" Then
            If spec("presets").Exists("pagenum") Then cur = CStr(spec("presets")("pagenum"))
        End If
    End If
    For i = 0 To cboLayout.ListCount - 1
        If Len(cur) > 0 And CStr(cboLayout.List(i, 0)) = cur Then cboLayout.ListIndex = i
    Next i
    mProfileOutside = ProfileNumbersOutside(ActiveDocument)
    cboLayout_Change
    chkBiblio.Value = True
    lblNote.Caption = T("form.frmPageGen.lblNote")
End Sub

' Following a profile with outer page numbers always makes odd/even pages: the tick shows it and is
' locked. Any other layout gives the tick back to the user.
Public Sub cboLayout_Change()
    If mProfileOutside And Len(ComboChoiceId(cboLayout)) = 0 Then
        If chkOddEven.Enabled Then mOddEven = CBool(chkOddEven.Value)
        chkOddEven.Enabled = False
        chkOddEven.Value = True
    ElseIf Not chkOddEven.Enabled Then
        chkOddEven.Enabled = True
        chkOddEven.Value = mOddEven
    End If
End Sub

Public Sub btnRun_Click()
    Dim startIdx As Long
    If lstTitles.ListIndex < 0 Then
        ShowMessage T("msg.pagegen.pickStartHint")
        Exit Sub
    End If
    startIdx = lstTitles.ListIndex + 1
    ' SK_PageGen supplies its own undo record and error report; the form stays open (selection kept)
    ' when the request is rejected or fails
    If SK_PageGen(startIdx, ComboChoiceId(cboLayout), CBool(chkBiblio.Value), _
                  chkOddEven.Enabled And CBool(chkOddEven.Value)) Then
        Me.Hide
        Notify T("msg.pagegen.done")
        Unload Me
    End If
End Sub

Public Sub btnReset_Click()
    Dim undoOpen As Boolean, lErrNum As Long, sErrDesc As String
    If Not Ask(T("msg.pagegen.resetAsk")) Then Exit Sub
    On Error GoTo Fail
    undoOpen = BeginUndo("pagegen.reset")
    PageReset ActiveDocument
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR frmPageGen.reset err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.pagereset", sErrDesc), True
    Resume Done
End Sub

Public Sub btnClose_Click()
    Unload Me
End Sub

' Mouse wheel / touchpad scrolling while the form is shown (modWheel); every close path removes it.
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
