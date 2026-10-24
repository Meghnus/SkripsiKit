Attribute VB_Name = "modTaskDialog"
Option Explicit

' Messages and questions in the Windows task dialog (TaskDialogIndirect, comctl32 v6 - the version
' Word's own manifest loads): window title SkripsiKit, a main instruction, the text, labelled
' buttons, an optional "do not ask again" check box and footer. Icons are Windows' own (information,
' warning, error); a question has no icon (owner, 2026-10-24). When the task dialog is not there
' (an old Windows/Office, VBA6, a failed call) the message goes to MsgBox as before.
' TASKDIALOGCONFIG and TASKDIALOG_BUTTON are byte-packed (pshpack1), so the structure is written
' into a Byte buffer field by field: 160 bytes on 64-bit, 96 on 32-bit.
' Notify / Ask / AskRemember (modLog) are the only callers that show something; test mode never
' shows a dialog.

Public Const TD_ICON_NONE As Long = 0
Public Const TD_ICON_INFO As Long = 1
Public Const TD_ICON_WARN As Long = 2
Public Const TD_ICON_ERROR As Long = 3
Public Const TD_ID_OK As Long = 1
Public Const TD_ID_CANCEL As Long = 2
Public Const TD_ID_YES As Long = 6
Public Const TD_ID_NO As Long = 7

Private Const TDF_ALLOW_DIALOG_CANCELLATION As Long = &H8
Private Const TDF_VERIFICATION_FLAG_CHECKED As Long = &H100
Private Const TDF_CALLBACK_TIMER As Long = &H800
Private Const TDF_POSITION_RELATIVE_TO_WINDOW As Long = &H1000
Private Const TDN_CREATED As Long = 0
Private Const TDN_TIMER As Long = 4
Private Const TDN_DIALOG_CONSTRUCTED As Long = 7
Private Const TDM_CLICK_BUTTON As Long = &H466             ' WM_USER + 102
Private Const TDM_CLICK_VERIFICATION As Long = &H471       ' WM_USER + 113
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_NOACTIVATE As Long = &H10

#If VBA7 Then
Private Declare PtrSafe Function TaskDialogIndirect Lib "comctl32.dll" (ByVal pTaskConfig As LongPtr, _
    ByVal pnButton As LongPtr, ByVal pnRadioButton As LongPtr, ByVal pfVerificationFlagChecked As LongPtr) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr
Private Declare PtrSafe Sub TdCopy Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, _
    ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
    ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function PostMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
#End If

Private mMode As String              ' test hook: "" / "auto" = task dialog when available, "off" = MsgBox
Private mSelfClick As Long           ' self-test: button the callback clicks (0 = not a self-test)
Private mSelfVerify As Boolean       ' self-test: tick the check box first
Private mLastPlan As String          ' how the last message was (or would be) shown, for tests
Private mDryRun As Boolean           ' test hook: record the plan, show nothing

' True when TaskDialogIndirect can be called in this Word (comctl32 v6 loaded).
Public Function TaskDialogAvailable() As Boolean
#If VBA7 Then
    Dim h As LongPtr
    On Error Resume Next
    If mMode = "off" Then Exit Function
    h = GetModuleHandleW(StrPtr("comctl32.dll"))
    If h = 0 Then Exit Function
    TaskDialogAvailable = (GetProcAddress(h, "TaskDialogIndirect") <> 0)
#End If
End Function

' Main instruction and text from one message. The main instruction is short (MAIN_MAX characters at
' most): the first paragraph when it is that short, else the first short question of the message
' (taken out of the text), else none; a short one-paragraph message is the main instruction alone.
Public Sub SplitMessage(ByVal msg As String, ByRef mainText As String, ByRef content As String, _
                        Optional ByVal question As Boolean = False)
    Const MAIN_MAX As Long = 90
    Dim p As Long, q As Long, st As Long, k As Long, c As String
    msg = Replace(Replace(msg, vbCrLf, vbLf), vbCr, vbLf)
    If question Then
        If QuestionHeadline(msg, mainText, content, MAIN_MAX) Then Exit Sub
    End If
    p = InStr(msg, vbLf)
    mainText = ""
    content = msg
    If p = 0 And Len(msg) <= MAIN_MAX Then
        mainText = msg: content = ""
    ElseIf p > 0 And p - 1 <= MAIN_MAX Then
        mainText = Left$(msg, p - 1)
        content = Mid$(msg, p + 1)
    Else
        q = InStr(msg, "?")
        Do While q > 0
            st = 1                                          ' start of the sentence that ends at q
            For k = q - 1 To 1 Step -1
                c = Mid$(msg, k, 1)
                If c = vbLf Or ((c = "." Or c = "!" Or c = "?") And Mid$(msg, k + 1, 1) = " ") Then st = k + 1: Exit For
            Next k
            If q - st + 1 <= MAIN_MAX + 1 Then
                mainText = Trim$(Mid$(msg, st, q - st + 1))
                content = Trim$(Left$(msg, st - 1)) & " " & Trim$(Mid$(msg, q + 1))
                content = Replace(Replace(Trim$(content), vbLf & " ", vbLf), " " & vbLf, vbLf)
                Exit Do
            End If
            q = InStr(q + 1, msg, "?")
        Loop
    End If
    Do While Left$(content, 1) = vbLf
        content = Mid$(content, 2)
    Loop
End Sub

' A Yes/No dialog (ruling, re-review 1): the headline is the LAST sentence ending in "?" that fits in
' maxLen characters; the rest of the message is the text. False when there is no such question.
Public Function QuestionHeadline(ByVal msg As String, ByRef mainText As String, ByRef content As String, _
                                 ByVal maxLen As Long) As Boolean
    Dim q As Long, st As Long, k As Long, c As String, bestSt As Long, bestQ As Long
    q = InStr(msg, "?")
    Do While q > 0
        st = 1
        For k = q - 1 To 1 Step -1
            c = Mid$(msg, k, 1)
            If c = vbLf Or ((c = "." Or c = "!" Or c = "?") And Mid$(msg, k + 1, 1) = " ") Then st = k + 1: Exit For
        Next k
        If Len(Trim$(Mid$(msg, st, q - st + 1))) <= maxLen Then bestSt = st: bestQ = q
        q = InStr(q + 1, msg, "?")
    Loop
    If bestQ = 0 Then Exit Function
    mainText = Trim$(Mid$(msg, bestSt, bestQ - bestSt + 1))
    content = Trim$(Left$(msg, bestSt - 1)) & " " & Trim$(Mid$(msg, bestQ + 1))
    content = Replace(Replace(Trim$(content), vbLf & " ", vbLf), " " & vbLf, vbLf)
    Do While Right$(content, 1) = vbLf
        content = Left$(content, Len(content) - 1)
    Loop
    Do While Left$(content, 1) = vbLf
        content = Mid$(content, 2)
    Loop
    QuestionHeadline = True
End Function

' Shows a message; returns the id of the button chosen (TD_ID_CANCEL for Esc / the close box).
' buttons: "id=label|id=label" (first = leftmost); verifyText "" = no check box; verifyChecked is
' its state in and out (the MsgBox fallback has no check box and leaves it False).
Public Function TaskMessage(ByVal mainText As String, ByVal content As String, ByVal buttons As String, _
                            ByVal defaultId As Long, ByVal icon As Long, ByVal verifyText As String, _
                            ByRef verifyChecked As Boolean, Optional ByVal footer As String = "", _
                            Optional ByVal fallbackStyle As Long = -1) As Long
    Dim id As Long
    mLastPlan = "td|" & mainText & "|" & content & "|" & buttons & "|" & icon & "|" & verifyText & "|cancel=" & _
        IIf(InStr(buttons, "|") = 0, "1", "0")
    If TaskDialogAvailable() Then
        If mDryRun Then TaskMessage = defaultId: Exit Function
        If ShowTaskDialog(mainText, content, buttons, defaultId, icon, verifyText, verifyChecked, footer, id) Then
            TaskMessage = id
            Exit Function
        End If
    End If
    verifyChecked = False
    TaskMessage = FallbackMsgBox(mainText, content, buttons, icon, footer, fallbackStyle)
End Function

' MsgBox as before the task dialog: OK, Yes/No or Yes/No/Cancel mapped back to the button ids.
Private Function FallbackMsgBox(ByVal mainText As String, ByVal content As String, ByVal buttons As String, _
                                ByVal icon As Long, ByVal footer As String, ByVal style As Long) As Long
    Dim ids() As String, text As String, r As VbMsgBoxResult, n As Long
    ids = Split(buttons, "|")
    n = UBound(ids) + 1
    If style < 0 Then
        Select Case icon
            Case TD_ICON_WARN: style = vbExclamation
            Case TD_ICON_ERROR: style = vbCritical
            Case TD_ICON_INFO: style = vbInformation
            Case Else: style = 0
        End Select
        If n = 2 Then style = style + vbYesNo
        If n >= 3 Then style = style + vbYesNoCancel
    End If
    text = mainText
    If Len(content) > 0 Then text = text & IIf(Len(text) > 0, vbCr & vbCr, "") & Replace(content, vbLf, vbCr)
    If Len(footer) > 0 Then text = text & vbCr & vbCr & footer
    mLastPlan = "msgbox|" & style & "|" & text
    If mDryRun Then FallbackMsgBox = ButtonId(ids, 0): Exit Function
    r = MsgBox(text, style, "SkripsiKit")
    Select Case r
        Case vbYes: FallbackMsgBox = ButtonId(ids, 0)
        Case vbNo: FallbackMsgBox = ButtonId(ids, 1)
        Case vbOK: FallbackMsgBox = ButtonId(ids, 0)
        Case Else: FallbackMsgBox = TD_ID_CANCEL
    End Select
End Function

Private Function ButtonId(ByRef ids() As String, ByVal i As Long) As Long
    ButtonId = TD_ID_CANCEL
    If i > UBound(ids) Then Exit Function
    ButtonId = CLng(Val(Split(ids(i), "=")(0)))
End Function

#If VBA7 Then
Private Function ShowTaskDialog(ByVal mainText As String, ByVal content As String, ByVal buttons As String, _
                                ByVal defaultId As Long, ByVal icon As Long, ByVal verifyText As String, _
                                ByRef verifyChecked As Boolean, ByVal footer As String, ByRef chosen As Long) As Boolean
    Dim cfg() As Byte, btn() As Byte, labels() As String, items() As String, i As Long, n As Long
    Dim ps As Long, sz As Long, off As Long, flags As Long, hr As Long, pressed As Long, checked As Long
    Dim title As String, iconRes As LongPtr, cb As LongPtr
    On Error GoTo Fail
    ps = LenB(iconRes)                                          ' 8 on 64-bit, 4 on 32-bit
    items = Split(buttons, "|")
    n = UBound(items) + 1
    If n < 1 Then Exit Function
    ReDim labels(0 To n - 1)
    ReDim btn(0 To n * (4 + ps) - 1)
    For i = 0 To n - 1
        labels(i) = Mid$(items(i), InStr(items(i), "=") + 1)
        PutLong btn, i * (4 + ps), CLng(Val(Split(items(i), "=")(0)))
        PutPtr btn, i * (4 + ps) + 4, StrPtr(labels(i)), ps
    Next i
    Select Case icon
        Case TD_ICON_WARN: iconRes = &HFFFF&                    ' TD_WARNING_ICON  MAKEINTRESOURCEW(-1)
        Case TD_ICON_ERROR: iconRes = &HFFFE&                   ' TD_ERROR_ICON    MAKEINTRESOURCEW(-2)
        Case TD_ICON_INFO: iconRes = &HFFFD&                    ' TD_INFORMATION_ICON MAKEINTRESOURCEW(-3)
    End Select
    title = "SkripsiKit"
    flags = TDF_POSITION_RELATIVE_TO_WINDOW
    ' Esc / the close box only for an OK-only message: a Yes/No question has no "cancel" answer (as
    ' MsgBox vbYesNo had none), so Esc can never be taken as No
    If n = 1 Then flags = flags Or TDF_ALLOW_DIALOG_CANCELLATION
    If verifyChecked Then flags = flags Or TDF_VERIFICATION_FLAG_CHECKED
    If mSelfClick <> 0 Then
        title = "SkripsiKit self-test"                          ' not a title the test watchdog closes
        flags = flags Or TDF_CALLBACK_TIMER
        cb = TdAddr(AddressOf SK_TdSelfTestProc)
    End If
    sz = 8 * 4 + 16 * ps                                        ' 160 / 96
    ReDim cfg(0 To sz - 1)
    off = 0
    PutLong cfg, off, sz: off = off + 4                         ' cbSize
    PutPtr cfg, off, OwnerWindow(), ps: off = off + ps           ' hwndParent
    off = off + ps                                              ' hInstance
    PutLong cfg, off, flags: off = off + 4                      ' dwFlags
    off = off + 4                                               ' dwCommonButtons
    PutPtr cfg, off, StrPtr(title), ps: off = off + ps          ' pszWindowTitle
    PutPtr cfg, off, iconRes, ps: off = off + ps                ' pszMainIcon
    PutPtr cfg, off, NzPtr(mainText), ps: off = off + ps        ' pszMainInstruction
    PutPtr cfg, off, NzPtr(content), ps: off = off + ps         ' pszContent
    PutLong cfg, off, n: off = off + 4                          ' cButtons
    PutPtr cfg, off, VarPtr(btn(0)), ps: off = off + ps         ' pButtons
    PutLong cfg, off, defaultId: off = off + 4                  ' nDefaultButton
    off = off + 4 + ps + 4                                      ' cRadioButtons, pRadioButtons, nDefaultRadioButton
    PutPtr cfg, off, NzPtr(verifyText), ps: off = off + ps      ' pszVerificationText
    off = off + 3 * ps                                          ' expanded information / control texts
    off = off + ps                                              ' pszFooterIcon
    PutPtr cfg, off, NzPtr(footer), ps: off = off + ps          ' pszFooter
    PutPtr cfg, off, cb, ps: off = off + ps                     ' pfCallback
    off = off + ps                                              ' lpCallbackData
    off = off + 4                                               ' cxWidth (0 = Windows decides)
    If off <> sz Then Exit Function
    hr = TaskDialogIndirect(VarPtr(cfg(0)), VarPtr(pressed), 0, VarPtr(checked))
    If hr <> 0 Then
        mLastPlan = mLastPlan & "|hr=" & hr
        Exit Function
    End If
    chosen = pressed
    verifyChecked = (checked <> 0)
    ShowTaskDialog = True
    Exit Function
Fail:
    mLastPlan = mLastPlan & "|err=" & Err.Number           ' 453: no TaskDialogIndirect -> MsgBox
End Function

Private Sub PutLong(ByRef buf() As Byte, ByVal off As Long, ByVal v As Long)
    TdCopy VarPtr(buf(off)), VarPtr(v), 4
End Sub

Private Sub PutPtr(ByRef buf() As Byte, ByVal off As Long, ByVal p As LongPtr, ByVal ps As Long)
    TdCopy VarPtr(buf(off)), VarPtr(p), ps
End Sub

Private Function NzPtr(ByRef s As String) As LongPtr
    If Len(s) > 0 Then NzPtr = StrPtr(s)
End Function

Private Function TdAddr(ByVal p As LongPtr) As LongPtr
    TdAddr = p
End Function

' The active window of Word's thread: the open SkripsiKit form, else Word's own window.
Private Function OwnerWindow() As LongPtr
    On Error Resume Next
    OwnerWindow = GetActiveWindow()
    If OwnerWindow = 0 Then OwnerWindow = Application.ActiveWindow.hwnd
End Function

' Self-test callback: the dialog is moved off screen before it is shown, the check box ticked and
' the button clicked; a dialog still open after 3 s is closed. Never raises.
Public Function SK_TdSelfTestProc(ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, _
                                  ByVal lParam As LongPtr, ByVal refData As LongPtr) As Long
    On Error Resume Next
    If msg = TDN_DIALOG_CONSTRUCTED Then
        SetWindowPos hwnd, 0, -32000, -32000, 0, 0, SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE
    ElseIf msg = TDN_CREATED Then
        If mSelfVerify Then SendMessageW hwnd, TDM_CLICK_VERIFICATION, 1, 0
        PostMessageW hwnd, TDM_CLICK_BUTTON, mSelfClick, 0
    ElseIf msg = TDN_TIMER Then
        If wParam > 3000 Then PostMessageW hwnd, TDM_CLICK_BUTTON, mSelfClick, 0
    End If
    SK_TdSelfTestProc = 0
End Function
#Else
Private Function ShowTaskDialog(ByVal mainText As String, ByVal content As String, ByVal buttons As String, _
                                ByVal defaultId As Long, ByVal icon As Long, ByVal verifyText As String, _
                                ByRef verifyChecked As Boolean, ByVal footer As String, ByRef chosen As Long) As Boolean
End Function
#End If

' ---- test hooks ------------------------------------------------------------------------------

' "auto" (task dialog when available) or "off" (always the MsgBox fallback).
Public Sub SK_SetTaskDialogMode(ByVal mode As String)
    mMode = LCase$(mode)
End Sub

Public Function SK_TaskDialogAvailable() As Boolean
    SK_TaskDialogAvailable = TaskDialogAvailable()
End Function

' How the last message was shown: "td|main|content|buttons|icon|verify" or "msgbox|style|text".
Public Function SK_LastMessagePlan() As String
    SK_LastMessagePlan = mLastPlan
End Function

' Dry run: TaskMessage records how it would show the message (SK_LastMessagePlan) and shows nothing.
Public Sub SetTaskDryRun(ByVal dry As Boolean)
    mDryRun = dry
End Sub

' The real TaskDialogIndirect call with every field of the structure in use, answered by the
' self-test callback (off screen, no user input): "<button>|<check box 1/0>|<plan>", or "fallback"
' when the task dialog is not available (nothing is shown then).
Public Function SK_TaskDialogSelfTest(ByVal clickId As Long, ByVal tickVerify As Boolean) As String
    Dim checked As Boolean, id As Long, okShown As Boolean
    If Not TaskDialogAvailable() Then SK_TaskDialogSelfTest = "fallback": Exit Function
    mSelfClick = clickId
    mSelfVerify = tickVerify
    mLastPlan = "td-selftest"
#If VBA7 Then
    okShown = ShowTaskDialog(T("msg.td.selfTestMain"), T("msg.td.selfTestText"), _
        TD_ID_YES & "=" & T("msg.td.yes") & "|" & TD_ID_NO & "=" & T("msg.td.no"), TD_ID_NO, TD_ICON_INFO, _
        T("msg.td.dontAsk"), checked, T("msg.td.selfTestText"), id)
#End If
    mSelfClick = 0
    mSelfVerify = False
    If Not okShown Then SK_TaskDialogSelfTest = "failed|" & mLastPlan: Exit Function
    SK_TaskDialogSelfTest = id & "|" & IIf(checked, "1", "0")
End Function
