VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsThemeDrop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Flat chevron of a themed combo box (modTheme.FlatCombos): the native drop button is hidden and a
' click on this label opens the list. Never raises.

Public WithEvents Glyph As MSForms.Label
Public Combo As Object

Private Sub Glyph_Click()
    On Error Resume Next
    If Combo Is Nothing Then Exit Sub
    If Not Combo.Enabled Then Exit Sub
    Combo.SetFocus
    Combo.DropDown
End Sub
