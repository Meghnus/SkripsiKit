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

Private Sub btnInsert_Click()
    Dim msg As String
    msg = GanttInputError(txtRows.Text, txtPeriods.Text)
    If Len(msg) > 0 Then
        MsgBox msg, vbInformation, "SkripsiKit"
        Exit Sub
    End If
    Me.Hide
    SK_InsertGantt CLng(Trim$(txtRows.Text)), ComboChoiceId(cboUnit), CLng(Trim$(txtPeriods.Text))
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
