VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsThemeButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Flat button of the form theme (modTheme.FlatButtons). MSForms draws a CommandButton with a 3D
' edge even when it is transparent, so the real button sits behind a flat face (Face: fill and
' border, Cap: its caption). The real button keeps Default / Cancel (Enter / Esc), Tab order, Space
' and accelerators; a click on the face runs the button's Public <name>_Click handler. Never raises.

Public WithEvents Face As MSForms.Label
Public WithEvents Cap As MSForms.Label
Public Btn As Object
Public Frm As Object

Private Sub Press()
    Dim nm As String, f As Object
    On Error Resume Next
    If Btn Is Nothing Or Frm Is Nothing Then Exit Sub
    If Not Btn.Enabled Then Exit Sub
    Set f = Frm
    nm = Btn.Name
    Btn.SetFocus
    ThemeFocusMoved f
    CallByName f, nm & "_Click", VbMethod
End Sub

Private Sub Face_Click()
    Press
End Sub

Private Sub Cap_Click()
    Press
End Sub
