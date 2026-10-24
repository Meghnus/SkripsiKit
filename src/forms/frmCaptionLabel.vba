Option Explicit

Public Chosen As String

Private Sub UserForm_Initialize()
    Dim c As Collection, i As Long
    ApplyFormCaptions Me
    Set c = PList(GetDocProfile(ActiveDocument), "captions.custom")
    If Not c Is Nothing Then
        For i = 1 To c.Count
            cboLabel.AddItem CStr(c(i))
        Next i
    End If
    cboLabel.Text = CStr(SK_GetSetting("lastCustomLabel"))
    If Len(cboLabel.Text) = 0 And cboLabel.ListCount > 0 Then cboLabel.ListIndex = 0
End Sub

Public Sub btnOk_Click()
    Chosen = Trim$(cboLabel.Text)
    Me.Hide
End Sub

Public Sub btnCancel_Click()
    Chosen = ""
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Chosen = ""
        Me.Hide
    End If
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

' Title bar colours and the focus ring of the form theme (modTheme), once the form is shown.
Private Sub UserForm_Activate()
    ThemeActivate Me
End Sub
