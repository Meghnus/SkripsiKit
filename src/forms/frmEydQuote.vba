Option Explicit

' Task 32 (spec 10.15): "Tandai sebagai kutipan data". The selection (or the paragraph at the cursor, or the
' selected table's cells) gets NoProofing and a registry entry of kind data; the look stays the same unless
' the user ticks "Miringkan" (Font.Italic) or "Beri tanda petik" (a straight quote before and after each
' paragraph or cell). Both start unticked. Tandai runs SK_EYD_MarkData through EydQuoteMark (modEydUI);
' Batal changes nothing.

Private Sub UserForm_Initialize()
    ApplyFormCaptions Me
    chkItalic.Value = False
    chkQuotes.Value = False
End Sub

Public Sub btnMark_Click()
    Dim it As Boolean, qu As Boolean
    it = CBool(chkItalic.Value)
    qu = CBool(chkQuotes.Value)
    Me.Hide
    EydQuoteMark it, qu
    Unload Me
End Sub

Public Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub UserForm_Activate()
    ThemeActivate Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub
