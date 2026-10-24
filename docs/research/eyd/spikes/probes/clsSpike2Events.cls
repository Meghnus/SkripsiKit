VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsSpike2Events"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Spike 2 (probe only): Application.WindowBeforeRightClick for modSpike2. WithEvents needs a class module.

Public WithEvents App As Word.Application
Attribute App.VB_VarHelpID = -1

Private Sub App_WindowBeforeRightClick(ByVal Sel As Selection, Cancel As Boolean)
    Spike2_OnRightClick Sel
End Sub
