Option Explicit

' Task 8a: what to do with the titles of a document that has content but was never styled
' (FirstContact in modStyles). Choice: "a" remap preview, "b" own numbering, "c" cancel.

Public Choice As String

Private Sub UserForm_Initialize()
    ApplyFormCaptions Me
    Choice = "c"
End Sub

Private Sub btnRemap_Click()
    Choice = "a"
    Me.Hide
End Sub

Private Sub btnOwn_Click()
    Choice = "b"
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Choice = "c"
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Choice = "c"
        Me.Hide
    End If
End Sub
