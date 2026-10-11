Option Explicit

Private Sub UserForm_Initialize()
    Dim ids As Collection, i As Long
    lblIntro.Caption = "SkripsiKit membantu merapikan skripsi dengan shortcut. Pilih gaya shortcut di bawah; " & _
                       "bisa diganti kapan saja di tab SkripsiKit."
    optCtrl.Value = True
    Set ids = ListFormatProfiles()
    For i = 1 To ids.Count
        cboProfile.AddItem ids(i)
        If ids(i) = "umum" Then cboProfile.ListIndex = i - 1
    Next i
End Sub

Private Sub btnOk_Click()
    SK_SetSetting "formatProfile", cboProfile.Text
    SK_SetSetting "welcomed", True
    Me.Hide
    If optAlt.Value Then SwitchKeysProfile "alt" Else SwitchKeysProfile "ctrl"
    Unload Me
End Sub
