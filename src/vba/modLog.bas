Attribute VB_Name = "modLog"
Option Explicit

Private mTestMode As Boolean
Private mTestAnswer As Boolean
Private mLastMessage As String
Private mLastAsk As String         ' F13: the text of the last question (Ask / AskRemember), test mode included
Private mTestVerify As Boolean     ' test mode: the "do not ask again" box of AskRemember is ticked

Public Sub SK_SetTestMode(ByVal enabled As Boolean)
    mTestMode = enabled
    mTestAnswer = True
    mTestVerify = False
    mLastAsk = ""
    SK_SetTestChoice ""
    EydLexTestReset                ' Task 26: .lex fakes and the consent flag back to real
    EydLiveTestReset               ' Task 27: tick fakes back to real, no real OnTime
    EydKeysTestReset               ' Task 29: AltGr / native-key fakes back to the real checks
End Sub

Public Sub SK_SetTestAnswer(ByVal answer As Boolean)
    mTestAnswer = answer
End Sub

Public Function SK_IsTestMode() As Boolean
    SK_IsTestMode = mTestMode
End Function

Public Function SK_IsQuiet() As Boolean
    SK_IsQuiet = mTestMode Or Not Application.Visible
End Function

Public Function SK_LastMessage() As String
    SK_LastMessage = mLastMessage
End Function

Public Sub SK_ClearLastMessage()
    mLastMessage = ""
End Sub

' F13: the text of the last Ask (also AskRemember when it asks); SK_LastMessage stays the last Notify.
Public Function SK_LastAsk() As String
    SK_LastAsk = mLastAsk
End Function

Public Sub SK_ClearLastAsk()
    mLastAsk = ""
End Sub

' The message is kept (SK_LastMessage) and logged, but no box is shown: the caller shows the result another
' way (Periksa EYD opens the panel instead of a box that does not say where the findings are).
Public Sub NoteMessage(ByVal msg As String)
    mLastMessage = msg
    WriteLog "INFO  " & Replace(msg, vbCr, " | ")
End Sub

Public Sub Notify(ByVal msg As String, Optional ByVal isError As Boolean = False)
    mLastMessage = msg
    WriteLog IIf(isError, "ERROR ", "INFO  ") & Replace(msg, vbCr, " | ")
    If SK_IsQuiet() Then Exit Sub
    ShowMessage msg, IIf(isError, TD_ICON_WARN, TD_ICON_INFO)
End Sub

' A message with an OK button in the task dialog (MsgBox when it is not available); no log, no
' quiet check: Notify does both. Also for the validation messages of an open form.
Public Sub ShowMessage(ByVal msg As String, Optional ByVal icon As Long = 1)
    Dim mainText As String, content As String, verify As Boolean
    SplitMessage msg, mainText, content
    TaskMessage mainText, content, TD_ID_OK & "=" & T("msg.td.ok"), TD_ID_OK, icon, "", verify, "", _
        IIf(icon = TD_ICON_WARN, vbExclamation, vbInformation)
End Sub

' A risky switch (owner 2026-11-27: Periksa saat mengetik can close Word): the risk is the headline, the
' warning icon shows, the buttons carry their own words and the safe one (No) is the default, so Enter does
' not switch it on. Test mode: the SK_SetTestAnswer answer.
Public Function AskRisk(ByVal msg As String, ByVal yesLabel As String, ByVal noLabel As String) As Boolean
    Dim mainText As String, content As String, verify As Boolean
    mLastAsk = msg
    WriteLog "ASK   " & Replace(msg, vbCr, " | ")
    If SK_IsQuiet() Then
        AskRisk = mTestAnswer
        Exit Function
    End If
    SplitMessage msg, mainText, content
    AskRisk = (TaskMessage(mainText, content, TD_ID_YES & "=" & yesLabel & "|" & TD_ID_NO & "=" & noLabel, _
        TD_ID_NO, TD_ICON_WARN, "", verify, "", vbExclamation + vbYesNo + vbDefaultButton2) = TD_ID_YES)
End Function

Public Function Ask(ByVal msg As String) As Boolean
    mLastAsk = msg
    WriteLog "ASK   " & Replace(msg, vbCr, " | ")
    If SK_IsQuiet() Then
        Ask = mTestAnswer
    Else
        Ask = (AskDialog(msg, "", False) = TD_ID_YES)
    End If
End Function

' Yes/No in the task dialog (no icon for a question); verifyText "" = no check box.
Private Function AskDialog(ByVal msg As String, ByVal verifyText As String, ByRef verifyChecked As Boolean) As Long
    Dim mainText As String, content As String
    SplitMessage msg, mainText, content, True                   ' Yes/No: the question is the headline
    AskDialog = TaskMessage(mainText, content, TD_ID_YES & "=" & T("msg.td.yes") & "|" & TD_ID_NO & "=" & _
        T("msg.td.no"), TD_ID_YES, TD_ICON_NONE, verifyText, verifyChecked, "", vbQuestion + vbYesNo)
End Function

' Ask with an optional check box (boxText "" = none, then plain Ask); ticked is its state afterwards (the
' MsgBox fallback has none: False). Test mode: the SK_SetTestAnswer answer, the box ticked when
' SK_SetTestVerify ticked it. Task 26: the .lex consent with "Nyalakan pemeriksaan ejaan saat mengetik".
Public Function AskWithBox(ByVal msg As String, ByVal boxText As String, ByRef ticked As Boolean) As Boolean
    Dim id As Long
    ticked = False
    If Len(boxText) = 0 Then
        AskWithBox = Ask(msg)
        Exit Function
    End If
    mLastAsk = msg
    WriteLog "ASK   " & Replace(Replace(msg, vbCr, " | "), vbLf, " | ")
    If SK_IsQuiet() Then
        AskWithBox = mTestAnswer
        ticked = mTestVerify
    Else
        id = AskDialog(msg, boxText, ticked)
        AskWithBox = (id = TD_ID_YES)
        If id <> TD_ID_YES And id <> TD_ID_NO Then ticked = False
    End If
End Function

' Ask with a "do not ask again" check box: a ticked answer is kept in the settings
' ("askRemember.<key>") and given back from then on without a question. The MsgBox fallback has no
' check box and keeps nothing. Test mode: the SK_SetTestAnswer answer, kept when SK_SetTestVerify
' ticked the box.
Public Function AskRemember(ByVal key As String, ByVal msg As String) As Boolean
    Dim v As Variant, ticked As Boolean, id As Long
    v = SK_GetSetting("askRemember." & key)
    If Not IsEmpty(v) And Not IsNull(v) Then
        WriteLog "ASK   (remembered " & key & "=" & CBool(v) & ") " & Replace(msg, vbCr, " | ")
        AskRemember = CBool(v)
        Exit Function
    End If
    If SK_IsQuiet() Then
        AskRemember = Ask(msg)
        ticked = mTestVerify
    Else
        mLastAsk = msg
        WriteLog "ASK   " & Replace(msg, vbCr, " | ")
        id = AskDialog(msg, T("msg.td.dontAsk"), ticked)
        AskRemember = (id = TD_ID_YES)
        If id <> TD_ID_YES And id <> TD_ID_NO Then ticked = False      ' Esc / close box: nothing kept
    End If
    If ticked Then SK_SetSetting "askRemember." & key, AskRemember
End Function

' Forgets a remembered answer (the question is asked again).
Public Sub ForgetAnswer(ByVal key As String)
    SK_SetSetting "askRemember." & key, Empty
End Sub

' Pengaturan > Reset jawaban "Jangan tanya lagi": every remembered answer is forgotten (only the
' askRemember.* settings; nothing else changes).
Public Sub ResetRememberedAnswers()
    Notify T("msg.settings.answersReset", RemoveSettingsWithPrefix("askRemember."))
End Sub

Public Sub SK_SetTestVerify(ByVal ticked As Boolean)
    mTestVerify = ticked
End Sub

' Test hook: how Notify ("notify", "error"), Ask ("ask") and AskRemember ("remember") would show msg
' outside test mode, without showing it (SK_LastMessagePlan).
Public Function SK_MessageDryRun(ByVal kind As String, ByVal msg As String) As String
    Dim v As Boolean
    SetTaskDryRun True
    Select Case kind
        Case "notify": ShowMessage msg, TD_ICON_INFO
        Case "error": ShowMessage msg, TD_ICON_WARN
        Case "ask": AskDialog msg, "", v
        Case "remember": AskDialog msg, T("msg.td.dontAsk"), v
    End Select
    SetTaskDryRun False
    SK_MessageDryRun = SK_LastMessagePlan()
End Function

Public Sub WriteLog(ByVal line As String)
    On Error Resume Next
    Dim path As String, f As Integer
    EnsureFolder SK_HomeDir()
    path = SK_HomeDir() & "\log.txt"
    If FileExists(path) Then
        If FileLen(path) > 1048576 Then
            If FileExists(path & ".1") Then Kill path & ".1"
            Name path As path & ".1"
        End If
    End If
    f = FreeFile
    Open path For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & line
    Close #f
End Sub
