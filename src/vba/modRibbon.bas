Attribute VB_Name = "modRibbon"
Option Explicit

' Late-bound (As Object): an early-bound Office type library reference can show as MISSING on
' Word 2007-2013 and stop the whole project from compiling (final review I8).
Private mRibbon As Object
Private mInvalidations As Long
Private mCountInvalidations As Long     ' Task 29: SK_EydInvalidateCount calls (test hook)
Private mLastInvalidated As String      ' Task 29: the last control id InvalidateId refreshed (test hook)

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

' Task 29 (F18): the EYD toggles. SK_OnToggle hard-codes addin.toggle, so these run their own tag and
' then refresh only their own control (Office flips the pressed state before the callback runs, m4).
Public Sub SK_OnEydToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error GoTo Fail
    SK_Run control.Tag
    InvalidateId control
    Exit Sub
Fail:
    RibbonFail "SK_OnEydToggle", Err.Number, Err.Description
    InvalidateId control
End Sub

Public Sub SK_GetEydPressed(ByVal control As Object, ByRef returnedVal)
    On Error GoTo Fail
    returnedVal = EydPressed(CStr(control.Tag))
    Exit Sub
Fail:
    returnedVal = False
End Sub

' The setting behind an EYD toggle, by tag. tEydLex (R4) is pressed only while the user agreed to the
' .lex underline AND Word has the Indonesian proofing tools to show it.
Private Function EydPressed(ByVal tag As String) As Boolean
    Select Case tag
        Case "eyd.toggleLive": EydPressed = RibbonEydFlag("live")
        Case "eyd.toggleAdvanced": EydPressed = RibbonEydFlag("advanced")
        Case "eyd.toggleSkipItalic": EydPressed = RibbonEydFlag("skipItalic")
        Case "eyd.lexToggle"
            If CStr(EydSetting("lexConsent")) = "ya" Then EydPressed = LexAvailableSafe()
    End Select
End Function

Private Function RibbonEydFlag(ByVal name As String) As Boolean
    Dim v As Variant
    v = EydSetting(name)
    If VarType(v) = vbBoolean Then RibbonEydFlag = v
End Function

Private Function LexAvailableSafe() As Boolean
    On Error Resume Next
    LexAvailableSafe = EydLexAvailable()
End Function

Private Sub InvalidateId(ByVal control As Object)
    Dim id As String
    On Error Resume Next
    id = CStr(control.Id)
    If Len(id) = 0 Then Exit Sub
    mLastInvalidated = id
    If Not mRibbon Is Nothing Then mRibbon.InvalidateControl id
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

' The "Cari shortcut" box: Enter (or leaving the box) opens Daftar Shortcut filtered by the text;
' the box is emptied again afterwards.
Public Sub SK_OnFind(ByVal control As Object, ByVal text As String)
    On Error GoTo Fail
    If Len(Trim$(text)) > 0 Then
        EnsureStarted
        ShowShortcutsFiltered text
    End If
    If Not mRibbon Is Nothing Then mRibbon.InvalidateControl control.Id
    Exit Sub
Fail:
    RibbonFail "SK_OnFind", Err.Number, Err.Description
End Sub

Public Sub SK_GetFindText(ByVal control As Object, ByRef text)
    text = ""
End Sub

' Labels, screentips and separator titles come from the language tables (modI18n), keyed by the
' control id: ribbon.<id>.label / .screentip / .title. A missing key shows the key itself.
Public Sub SK_GetLabel(ByVal control As Object, ByRef label)
    label = RibbonLabelText(control.Id)
End Sub

Public Sub SK_GetScreentip(ByVal control As Object, ByRef screentip)
    screentip = RibbonScreentipText(control.Id)
End Sub

' Task 29: "Periksa EYD (n)" while the active document has n findings (its EYD model, Task 23).
Private Function RibbonLabelText(ByVal id As String) As String
    Dim n As Long
    RibbonLabelText = T("ribbon." & id & ".label")
    If id = "bUpdate" Then RibbonLabelText = T("ribbon.bUpdate.label", APP_VERSION)
    If id = "bEyd" Then
        n = ActiveFindingCount()
        If n > 0 Then RibbonLabelText = RibbonLabelText & T("eyd.countSuffix", n)
    End If
End Function

' Task 29: bEyd names the bound EYD key (P11, none: no key text); tEydLex without the Indonesian proofing
' tools explains why it stays off (R4).
Private Function RibbonScreentipText(ByVal id As String) As String
    Dim k As String
    Select Case id
        Case "bEyd"
            RibbonScreentipText = T("ribbon.bEyd.screentip")
            k = EydBoundKey()
            If Len(k) > 0 Then RibbonScreentipText = RibbonScreentipText & T("eyd.keySuffix", k)
        Case "tEydLex"
            If LexAvailableSafe() Then
                RibbonScreentipText = T("ribbon.tEydLex.screentip")
            Else
                RibbonScreentipText = T("msg.eyd.noIdProofing")
            End If
        Case Else
            RibbonScreentipText = T("ribbon." & id & ".screentip")
    End Select
End Function

Private Function ActiveFindingCount() As Long
    On Error GoTo Done
    If Documents.Count = 0 Then Exit Function
    ActiveFindingCount = EydFindingCount(ActiveDocument)
Done:
End Function

Public Sub SK_GetTitle(ByVal control As Object, ByRef title)
    title = T("ribbon." & control.Id & ".title")
End Sub

' Test hooks: ByRef callbacks cannot be called over COM, these return the same text.
Public Function SK_RibbonLabel(ByVal id As String) As String
    SK_RibbonLabel = RibbonLabelText(id)
End Function

Public Function SK_RibbonScreentip(ByVal id As String) As String
    SK_RibbonScreentip = RibbonScreentipText(id)
End Function

' Task 29 test hooks: a ribbon click / pressed query on a stand-in control (clsRibbonCtl: Id and Tag), so
' the real callbacks run in the hidden test Word. tEyd* ids go to the EYD toggle callback.
Public Sub SK_RibbonPress(ByVal id As String, ByVal tag As String, ByVal pressed As Boolean)
    Dim c As New clsRibbonCtl
    c.Id = id
    c.Tag = tag
    If Left$(id, 4) = "tEyd" Then SK_OnEydToggle c, pressed Else SK_OnAction c
End Sub

Public Function SK_RibbonPressed(ByVal id As String, ByVal tag As String) As Boolean
    Dim c As New clsRibbonCtl, v As Variant
    c.Id = id
    c.Tag = tag
    SK_GetEydPressed c, v
    SK_RibbonPressed = CBool(v)
End Function

Public Function SK_RibbonLastInvalidated() As String
    SK_RibbonLastInvalidated = mLastInvalidated
End Function

Public Function SK_RibbonCountInvalidations() As Long
    SK_RibbonCountInvalidations = mCountInvalidations
End Function

Public Function SK_RibbonTitle(ByVal id As String) As String
    SK_RibbonTitle = T("ribbon." & id & ".title")
End Function

' Test hook: saves a built-in ribbon picture as a bitmap file, so a test can see whether it draws
' anything (a valid imageMso id may still render empty on the ribbon). False = no picture.
Public Function SK_SaveImageMso(ByVal name As String, ByVal size As Long, ByVal path As String) As Boolean
    On Error GoTo Fail
    stdole.SavePicture Application.CommandBars.GetImageMso(name, size, size), path
    SK_SaveImageMso = True
Fail:
End Function

Public Sub SK_GetLangPressed(ByVal control As Object, ByRef returnedVal)
    On Error GoTo Fail
    If control.Tag = "settings.langEn" Then
        returnedVal = (SK_UiLanguage() = "en")
    Else
        returnedVal = (SK_UiLanguage() = "id")
    End If
    Exit Sub
Fail:
    returnedVal = False
End Sub

Public Sub SK_OnLangToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error GoTo Fail
    SK_Run control.Tag                     ' SetUiLanguage invalidates; again below in case the run failed
    SK_InvalidateRibbon
    Exit Sub
Fail:
    RibbonFail "SK_OnLangToggle", Err.Number, Err.Description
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

' The EYD finding count of the document changed (live tick, Periksa EYD, Apply / Abaikan, another
' document became active): bEyd asks for its label "Periksa EYD (n)" again (Task 29).
Public Sub SK_EydInvalidateCount()
    Dim c As New clsRibbonCtl
    mCountInvalidations = mCountInvalidations + 1
    c.Id = "bEyd"
    InvalidateId c
    EydPanelChanged                                     ' Task 31: the open panel follows the model
End Sub

Private Sub RibbonFail(ByVal where As String, ByVal errNum As Long, ByVal errDesc As String)
    On Error Resume Next
    Notify T("msg.err.ribbon", errDesc), True
    WriteLog "ERROR ribbon " & where & " err=" & errNum & " " & errDesc
End Sub
