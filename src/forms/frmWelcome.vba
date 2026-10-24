Option Explicit

Private Sub UserForm_Initialize()
    Dim ids As Collection, i As Long
    ApplyFormCaptions Me
    lblIntro.Caption = T("form.frmWelcome.lblIntro")
    optCtrl.Value = True
    Set ids = ListFormatProfiles()
    For i = 1 To ids.Count
        AddIdItem cboProfile, CStr(ids(i)), ProfileName(CStr(ids(i)))
        If ids(i) = "umum" Then cboProfile.ListIndex = i - 1
    Next i
End Sub

Public Sub btnOk_Click()
    Dim lErrNum As Long, sErrDesc As String
    On Error GoTo Fail
    SK_SetSetting "formatProfile", ComboChoiceId(cboProfile)
    Me.Hide
    ' the form itself was the confirmation: no second message box (B9)
    If optAlt.Value Then SwitchKeysProfile "alt", True Else SwitchKeysProfile "ctrl", True
    SK_SetSetting "welcomed", True          ' only after the choice really took effect
    Unload Me
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR frmWelcome err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.welcome", sErrDesc), True
    Unload Me
End Sub

' Title bar colours and the focus ring of the form theme (modTheme), once the form is shown.
Private Sub UserForm_Activate()
    ThemeActivate Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub
