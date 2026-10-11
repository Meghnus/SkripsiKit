Option Explicit

Private Sub UserForm_Initialize()
    Dim ids As Collection, i As Long
    lblIntro.Caption = "SkripsiKit membantu merapikan skripsi dengan shortcut. Pilih gaya shortcut di bawah; " & _
                       "bisa diganti kapan saja di tab SkripsiKit, menu Pengaturan."
    optCtrl.Value = True
    Set ids = ListFormatProfiles()
    For i = 1 To ids.Count
        AddIdItem cboProfile, CStr(ids(i)), ProfileName(CStr(ids(i)))
        If ids(i) = "umum" Then cboProfile.ListIndex = i - 1
    Next i
End Sub

Private Sub btnOk_Click()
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
    Notify "Maaf, pilihan awal gagal disimpan." & vbCr & "Rincian: " & sErrDesc, True
    Unload Me
End Sub
