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
    Dim conflicts As String
    If mStarted Then Exit Sub
    mStarted = True
    On Error GoTo Fail
    LoadSettings
    If CBool(SK_GetSetting("enabled")) Then
        BindProfile CStr(SK_GetSetting("keysProfile")), False
    Else
        BindToggleOnly False
    End If
    If Not SK_IsQuiet() Then
        If Not CBool(SK_GetSetting("welcomed")) Then
            On Error Resume Next
            Application.Run "SK_ShowWelcome"
            On Error GoTo Fail
        End If
        conflicts = NormalConflicts(CStr(SK_GetSetting("keysProfile")))
        If ConflictNoticeDue(conflicts) Then           ' once per distinct conflict set (M2)
            Notify "Beberapa shortcut SkripsiKit tidak aktif karena Anda sudah memakainya sendiri di Word:" & _
                   vbCr & conflicts & "Ganti profil shortcut atau hapus shortcut pribadi itu bila perlu."
        End If
    End If
    Exit Sub
Fail:
    WriteLog "ERROR startup " & Err.Number & " " & Err.Description
End Sub

Public Sub SK_ShowWelcome()
    If SK_IsQuiet() Then Exit Sub
    frmWelcome.Show
End Sub

Public Function SK_FormSmokeTest() As String
    Load frmShortcuts: Unload frmShortcuts
    Load frmCaptionLabel: Unload frmCaptionLabel
    Load frmRemap: Unload frmRemap
    Load frmPageGen: Unload frmPageGen
    Load frmSetup: Unload frmSetup
    Load frmWelcome: Unload frmWelcome
    SK_FormSmokeTest = "ok"
End Function

Public Sub SK_ResetStartedFlag()
    mStarted = False
End Sub
