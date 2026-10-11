Attribute VB_Name = "modRibbon"
Option Explicit

' Late-bound (As Object): an early-bound Office type library reference can show as MISSING on
' Word 2007-2013 and stop the whole project from compiling (final review I8).
Private mRibbon As Object

Public Sub SK_RibbonOnLoad(ByVal ribbon As Object)
    Set mRibbon = ribbon
End Sub

Public Sub SK_OnAction(ByVal control As Object)
    On Error GoTo Fail
    SK_Run control.Tag
    Exit Sub
Fail:
    RibbonFail "SK_OnAction", Err.Number, Err.Description
End Sub

Public Sub SK_OnToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error GoTo Fail
    SK_Run "addin.toggle"             ' ToggleAddin / SwitchKeysProfile invalidate the ribbon themselves
    Exit Sub
Fail:
    RibbonFail "SK_OnToggle", Err.Number, Err.Description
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
    Exit Sub
Fail:
    RibbonFail "SK_OnKeysToggle", Err.Number, Err.Description
End Sub

Public Sub SK_InvalidateRibbon()
    On Error Resume Next
    If Not mRibbon Is Nothing Then mRibbon.Invalidate
End Sub

Private Sub RibbonFail(ByVal where As String, ByVal errNum As Long, ByVal errDesc As String)
    On Error Resume Next
    Notify "Maaf, tombol ini gagal dijalankan." & vbCr & "Rincian: " & errDesc, True
    WriteLog "ERROR ribbon " & where & " err=" & errNum & " " & errDesc
End Sub
