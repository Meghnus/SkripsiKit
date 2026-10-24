Option Explicit

' Spike 1 bubble (probe only, not product code). Positioned by modSpike1 in points.

Private Sub UserForm_Initialize()
    Me.StartUpPosition = 0                       ' manual: modSpike1 sets Left/Top
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
    End If
End Sub
