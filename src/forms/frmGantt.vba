Option Explicit

' Tabel Jadwal (Bagan & Jadwal menu): number of activities, month or week, number of periods;
' SK_InsertGantt inserts the table with its caption at the caret.

Private Sub UserForm_Initialize()
    ApplyFormCaptions Me
    lblNote.Caption = T("form.frmGantt.lblNote")
    AddIdItem cboUnit, "month", T("form.frmGantt.unit.month")
    AddIdItem cboUnit, "week", T("form.frmGantt.unit.week")
    cboUnit.ListIndex = 0
    txtRows.Text = "5"
    txtPeriods.Text = "6"
End Sub

Public Sub btnInsert_Click()
    Dim msg As String
    msg = GanttInputError(txtRows.Text, txtPeriods.Text)
    If Len(msg) > 0 Then
        ShowMessage msg
        Exit Sub
    End If
    Me.Hide
    SK_InsertGantt CLng(Trim$(txtRows.Text)), ComboChoiceId(cboUnit), CLng(Trim$(txtPeriods.Text))
    Unload Me
End Sub

Public Sub btnCancel_Click()
    Unload Me
End Sub

' Title bar colours and the focus ring of the form theme (modTheme), once the form is shown.
Private Sub UserForm_Activate()
    ThemeActivate Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub
