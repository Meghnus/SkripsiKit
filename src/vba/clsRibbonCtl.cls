VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRibbonCtl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Test stand-in for the ribbon's IRibbonControl (Task 29): the ribbon callbacks only read Id and Tag, so
' SK_RibbonPress / SK_RibbonPressed can call the real callbacks from a hidden test Word.

Public Id As String
Public Tag As String
