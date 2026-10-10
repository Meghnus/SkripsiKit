Attribute VB_Name = "modMain"
Option Explicit

Public Const APP_VERSION As String = "0.1.0"
Private mStarted As Boolean

Public Function SK_Version() As String
    SK_Version = APP_VERSION
End Function

Public Sub AutoExec()
    SK_Startup
End Sub

Public Sub SK_Startup()
    If mStarted Then Exit Sub
    mStarted = True
    LoadSettings
End Sub

Public Sub SK_ResetStartedFlag()
    mStarted = False
End Sub
