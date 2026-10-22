Attribute VB_Name = "modRibbon"
Option Explicit

' Late-bound (As Object): an early-bound Office type library reference can show as MISSING on
' Word 2007-2013 and stop the whole project from compiling (final review I8).
Private mRibbon As Object
Private mInvalidations As Long

Public Sub SK_RibbonOnLoad(ByVal ribbon As Object)
    Set mRibbon = ribbon
    ScheduleStartup 0                    ' AutoExec may not run (see SK_DeferredStartup)
End Sub

Public Sub SK_OnAction(ByVal control As Object)
    On Error GoTo Fail
    SK_Run control.Tag
    Exit Sub
Fail:
    RibbonFail "SK_OnAction", Err.Number, Err.Description
End Sub

' m4: Office flips a toggle button's pressed state before the callback runs. Invalidate after the
' action whether it worked or not, so the button always shows the real setting again.
Public Sub SK_OnToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error GoTo Fail
    SK_Run "addin.toggle"
    SK_InvalidateRibbon
    Exit Sub
Fail:
    RibbonFail "SK_OnToggle", Err.Number, Err.Description
    SK_InvalidateRibbon
End Sub

Public Sub SK_GetEnabledPressed(ByVal control As Object, ByRef returnedVal)
    On Error GoTo Fail
    returnedVal = CBool(SK_GetSetting("enabled"))
    Exit Sub
Fail:
    returnedVal = False
End Sub

Public Sub SK_GetKeysPressed(ByVal control As Object, ByRef returnedVal)
    On Error GoTo Fail
    If control.Tag = "settings.keysAlt" Then
        returnedVal = (CStr(SK_GetSetting("keysProfile")) = "alt")
    Else
        returnedVal = (CStr(SK_GetSetting("keysProfile")) = "ctrl")
    End If
    Exit Sub
Fail:
    returnedVal = False
End Sub

Public Sub SK_OnKeysToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error GoTo Fail
    SK_Run control.Tag
    SK_InvalidateRibbon
    Exit Sub
Fail:
    RibbonFail "SK_OnKeysToggle", Err.Number, Err.Description
    SK_InvalidateRibbon
End Sub

Public Sub SK_InvalidateRibbon()
    On Error Resume Next
    mInvalidations = mInvalidations + 1
    If Not mRibbon Is Nothing Then mRibbon.Invalidate
End Sub

Public Function SK_RibbonInvalidations() As Long
    SK_RibbonInvalidations = mInvalidations
End Function

Private Sub RibbonFail(ByVal where As String, ByVal errNum As Long, ByVal errDesc As String)
    On Error Resume Next
    Notify "Maaf, tombol ini gagal dijalankan." & vbCr & "Rincian: " & errDesc, True
    WriteLog "ERROR ribbon " & where & " err=" & errNum & " " & errDesc
End Sub
