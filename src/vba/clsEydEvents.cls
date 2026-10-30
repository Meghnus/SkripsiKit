VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsEydEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' EYD live check (Task 27): the Word application events. Application events need a class module with
' WithEvents; EydInit (modEydLive) makes one object and EydShutdown releases it. Every handler hands over
' to modEydLive at once, which returns while gEydBusy is set (R3) or after EydShutdown and never raises.
' No handler calls OnTime itself, and none invalidates a ribbon control (Spike 2 question 3).

Public WithEvents App As Word.Application
Attribute App.VB_VarHelpID = -1

' Model lookup only, then the bubble; OnTime only when the tick is lost (EydTickLost).
Private Sub App_WindowSelectionChange(ByVal Sel As Selection)
    EydOnSelection Sel
End Sub

' Caches the context finding only: Word asks the menu items for their state right after this event.
Private Sub App_WindowBeforeRightClick(ByVal Sel As Selection, Cancel As Boolean)
    EydOnRightClick Sel
End Sub

Private Sub App_DocumentChange()
    EydOnDocumentChange
End Sub

Private Sub App_DocumentBeforeSave(ByVal Doc As Document, SaveAsUI As Boolean, Cancel As Boolean)
    EydOnBeforeSave
End Sub

Private Sub App_DocumentBeforeClose(ByVal Doc As Document, Cancel As Boolean)
    EydOnBeforeClose Doc
End Sub
