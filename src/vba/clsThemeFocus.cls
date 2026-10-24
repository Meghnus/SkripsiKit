VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsThemeFocus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Focus ring of the flat buttons (modTheme): the real buttons sit behind their faces, so after every
' key or click on a focusable control the face of the focused button (if any) is outlined.
' One instance per control; only the variable of its type is set. Never raises.

Public WithEvents Btn As MSForms.CommandButton
Public WithEvents Txt As MSForms.TextBox
Public WithEvents Cbo As MSForms.ComboBox
Public WithEvents Lst As MSForms.ListBox
Public WithEvents Chk As MSForms.CheckBox
Public WithEvents Opt As MSForms.OptionButton
Public Frm As Object

Private Sub Moved()
    On Error Resume Next
    ThemeFocusMoved Frm
End Sub

Private Sub Btn_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Moved
End Sub

Private Sub Txt_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Moved
End Sub

Private Sub Txt_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Moved
End Sub

Private Sub Cbo_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Moved
End Sub

Private Sub Cbo_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Moved
End Sub

Private Sub Lst_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Moved
End Sub

Private Sub Lst_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Moved
End Sub

Private Sub Chk_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Moved
End Sub

Private Sub Chk_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Moved
End Sub

Private Sub Opt_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Moved
End Sub

Private Sub Opt_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Moved
End Sub
