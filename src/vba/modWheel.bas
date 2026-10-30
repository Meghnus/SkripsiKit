Attribute VB_Name = "modWheel"
Option Explicit

' Mouse wheel and touchpad scrolling in the SkripsiKit forms. MSForms 2.0 ignores WM_MOUSEWHEEL, so
' a form with something to scroll (a ListBox, a multi-line TextBox, a form with a vertical scroll
' bar) puts a mouse hook on Word's own thread while it is shown: UserForm_Activate calls WheelOn Me,
' UserForm_QueryClose and UserForm_Terminate call WheelOff Me, AutoExit calls WheelOff.
' Crash safety: the hook is thread-local (WH_MOUSE, no DLL, Word's UI thread only), never installed
' twice, removed by every close path; the callback never raises, never shows a dialog, does nothing
' while it is already running and always calls CallNextHookEx. A VBA reset with a hook in place can
' crash Word, so nothing in SkripsiKit may use End while a form is open.

Private Const WH_MOUSE As Long = 7
Private Const HC_ACTION As Long = 0
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WHEEL_DELTA As Long = 120
Private Const SPI_GETWHEELSCROLLLINES As Long = &H68
Private Const GA_ROOT As Long = 2

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

#If VBA7 Then
Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" ( _
    ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As LongPtr) As Long
Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hHook As LongPtr, ByVal nCode As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, _
    ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal lpClassName As LongPtr, _
    ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetAncestor Lib "user32" (ByVal hwnd As LongPtr, ByVal gaFlags As Long) As LongPtr
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetClassNameW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpClassName As LongPtr, _
    ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As RECT) As Long
Private Declare PtrSafe Function ClientToScreen Lib "user32" (ByVal hwnd As LongPtr, ByRef lpPoint As POINTAPI) As Long
Private Declare PtrSafe Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" ( _
    ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
Private mHook As LongPtr
Private mFormHwnd As LongPtr
#Else
Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" ( _
    ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, _
    ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, _
    ByVal Source As Long, ByVal Length As Long)
Private Declare Function FindWindowW Lib "user32" (ByVal lpClassName As Long, _
    ByVal lpWindowName As Long) As Long
Private Declare Function GetAncestor Lib "user32" (ByVal hwnd As Long, ByVal gaFlags As Long) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hwnd As Long, ByVal lpClassName As Long, _
    ByVal nMaxCount As Long) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hwnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hwnd As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" ( _
    ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
Private mHook As Long
Private mFormHwnd As Long
#End If

Private mForm As Object             ' the shown form the hook scrolls in
Private mBusy As Boolean            ' the callback is running (no re-entry)
Private mPending As Double          ' wheel delta not yet turned into rows (touchpads send small steps)
Private mLastTarget As String       ' name of the control the pending delta belongs to

' ---- install / remove ------------------------------------------------------------------------

' From UserForm_Activate. Installs the hook only for a form with something to scroll; a second call
' (Activate runs again) only switches the target form.
Public Sub WheelOn(ByVal frm As Object)
    On Error Resume Next
    If Not HasScrollable(frm) Then Exit Sub
    Set mForm = frm
    mFormHwnd = 0
    mFormHwnd = FormWindow(frm)
    mPending = 0
    mLastTarget = ""
    If mHook = 0 Then mHook = SetWindowsHookEx(WH_MOUSE, AddressOf SK_WheelProc, 0, GetCurrentThreadId())
    If mHook = 0 Then Set mForm = Nothing
End Sub

' From UserForm_QueryClose / UserForm_Terminate (with Me: only that form's hook is removed) and from
' AutoExit (no form: always removed). Safe to call any number of times.
Public Sub WheelOff(Optional ByVal frm As Object = Nothing)
    On Error Resume Next
    If Not frm Is Nothing And Not mForm Is Nothing Then
        If mForm.Name <> frm.Name Then Exit Sub                     ' another form holds the hook
    End If
    If mHook <> 0 Then UnhookWindowsHookEx mHook
    mHook = 0
    mFormHwnd = 0
    Set mForm = Nothing
    mLastTarget = ""
    mPending = 0
End Sub

' test hook: True while the wheel hook is installed
Public Function SK_WheelHookActive() As Boolean
    SK_WheelHookActive = (mHook <> 0)
End Function

' test hook: what WheelOn does for a form loaded as UserForm_Activate would see it, then what is left
' after Unload ("<hook installed>|<hook after unload>|<ListCount>|<TopIndex after scrolling rows>").
Public Function SK_WheelProbe(ByVal which As String, Optional ByVal rows As Long = 0) As String
    Dim frm As Object, s As String, lst As Object
    Select Case which
        Case "shortcuts": Set frm = frmShortcuts: Set lst = frmShortcuts.lstKeys
        Case "pagegen": Set frm = frmPageGen: Set lst = frmPageGen.lstTitles
        Case "remap": Set frm = frmRemap: Set lst = frmRemap.lstItems
        Case "pagenum": Set frm = frmPageNum
        Case "setup": Set frm = frmSetup
        Case Else: Exit Function
    End Select
    Dim installed As String
    WheelOn frm
    installed = IIf(mHook <> 0, "1", "0")
    If Not lst Is Nothing Then
        If rows <> 0 Then ScrollBy lst, rows
        s = "|" & lst.ListCount & "|" & lst.TopIndex
    End If
    Set lst = Nothing
    Unload frm
    Set frm = Nothing
    SK_WheelProbe = installed & "|" & IIf(mHook <> 0, "1", "0") & s
End Function

' ---- the hook --------------------------------------------------------------------------------

#If VBA7 Then
Public Function SK_WheelProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim hwnd As LongPtr
#Else
Public Function SK_WheelProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim hwnd As Long
#End If
    Dim pt As POINTAPI, mouseData As Long, handled As Boolean
    On Error Resume Next
    If nCode = HC_ACTION And wParam = WM_MOUSEWHEEL And Not mBusy And mHook <> 0 Then
        mBusy = True
        CopyMemory pt, lParam, 8                                    ' MOUSEHOOKSTRUCT.pt (screen)
        CopyMemory hwnd, lParam + 8, LenB(hwnd)                     ' .hwnd (the receiving window)
#If Win64 Then
        CopyMemory mouseData, lParam + 32, 4                        ' MOUSEHOOKSTRUCTEX.mouseData
#Else
        CopyMemory mouseData, lParam + 20, 4
#End If
        handled = OnWheel(hwnd, pt, WheelDelta(mouseData))
        Err.Clear
        mBusy = False
    End If
    SK_WheelProc = CallNextHookEx(mHook, nCode, wParam, lParam)
    If handled Then SK_WheelProc = 1                                ' scrolled here: the form gets no copy
End Function

' The drop-down branch of OnWheel acts only when the foreground window is the hooked form itself
' (Task 31 review I1). Pure, so the test can call it with fake handles.
#If VBA7 Then
Public Function WheelDropDownAllowed(ByVal fg As LongPtr, ByVal formHwnd As LongPtr) As Boolean
#Else
Public Function WheelDropDownAllowed(ByVal fg As Long, ByVal formHwnd As Long) As Boolean
#End If
    WheelDropDownAllowed = (fg <> 0 And fg = formHwnd)
End Function

' Signed wheel delta from the high word of MOUSEHOOKSTRUCTEX.mouseData (120 per notch, up > 0).
Public Function WheelDelta(ByVal mouseData As Long) As Long
    WheelDelta = (mouseData And &HFFFF0000) \ &H10000
End Function

' Rows to move for a pending delta (positive = towards the end of the list); a touchpad's small
' deltas add up until they make a whole row.
Public Function WheelRowsFor(ByVal pending As Double, ByVal linesPerNotch As Long) As Long
    If linesPerNotch <= 0 Then Exit Function
    WheelRowsFor = -Fix(pending * linesPerNotch / WHEEL_DELTA)
End Function

' New ListBox.TopIndex: top moved by rows, kept between 0 and the last full page.
Public Function NewTopIndex(ByVal top As Long, ByVal rows As Long, ByVal count As Long, _
                            ByVal visible As Long) As Long
    Dim maxTop As Long, t As Long
    If visible < 1 Then visible = 1
    maxTop = count - visible
    If maxTop < 0 Then maxTop = 0
    t = top + rows
    If t > maxTop Then t = maxTop
    If t < 0 Then t = 0
    NewTopIndex = t
End Function

#If VBA7 Then
Private Function OnWheel(ByVal hwnd As LongPtr, ByRef pt As POINTAPI, ByVal delta As Long) As Boolean
#Else
Private Function OnWheel(ByVal hwnd As Long, ByRef pt As POINTAPI, ByVal delta As Long) As Boolean
#End If
    Dim target As Object, xPt As Single, yPt As Single, lines As Long, rows As Long
    On Error GoTo Quit
    If mForm Is Nothing Or delta = 0 Then Exit Function
    If mFormHwnd = 0 Then mFormHwnd = FormWindow(mForm)
    If mFormHwnd = 0 Then Exit Function
    If IsWindowVisible(mFormHwnd) = 0 Then Exit Function            ' hidden: a message box is up
    If GetAncestor(hwnd, GA_ROOT) <> mFormHwnd Then
        ' An open drop-down list is a window of its own (owner round 4: the Setup lists); while the
        ' form is modal nothing else of Word's takes the wheel, except Word's own main window.
        If RootClass(hwnd) = "OpusApp" Then Exit Function
        ' Task 31 review I1: only while our form is the foreground window (its drop-down list open). A
        ' modeless form (the EYD panel) stays hooked while Word's own dialogs, the bubble or other windows
        ' of this thread are in front: their wheel is theirs.
        If Not WheelDropDownAllowed(GetForegroundWindow(), mFormHwnd) Then Exit Function
        If TypeName(mForm.ActiveControl) <> "ComboBox" Then Exit Function
        Set target = mForm.ActiveControl
    Else
        If Not FormPoint(pt, xPt, yPt) Then Exit Function            ' cursor is not over the form
        Set target = ControlAt(mForm, xPt, yPt)
        If target Is Nothing And FormScrolls(mForm) Then Set target = mForm
        If target Is Nothing Then
            If IsScrollable(mForm.ActiveControl) Then Set target = mForm.ActiveControl
        End If
    End If
    If target Is Nothing Then Exit Function
    If target.Name <> mLastTarget Then mPending = 0
    If (mPending > 0 And delta < 0) Or (mPending < 0 And delta > 0) Then mPending = 0
    mLastTarget = target.Name
    lines = 3
    If SystemParametersInfo(SPI_GETWHEELSCROLLLINES, 0, lines, 0) = 0 Then lines = 3
    If lines = 0 Then Exit Function                                  ' wheel scrolling switched off
    If lines < 0 Or lines > 100 Then lines = VisibleRows(target)     ' "one screen at a time"
    mPending = mPending + delta
    rows = WheelRowsFor(mPending, lines)
    If rows = 0 Then OnWheel = True: Exit Function
    mPending = mPending + rows * CDbl(WHEEL_DELTA) / lines
    ScrollBy target, rows
    OnWheel = True
Quit:
End Function

' Screen pixel -> form points (inside area, scroll offset included). Points per pixel come from the
' form's own client size, so the DPI of the screen does not matter.
Private Function FormPoint(ByRef pt As POINTAPI, ByRef xPt As Single, ByRef yPt As Single) As Boolean
    Dim r As RECT, origin As POINTAPI
    On Error GoTo Quit
    If GetClientRect(mFormHwnd, r) = 0 Then Exit Function
    If r.Right <= 0 Or r.Bottom <= 0 Then Exit Function
    If ClientToScreen(mFormHwnd, origin) = 0 Then Exit Function
    If pt.X < origin.X Or pt.Y < origin.Y Or pt.X >= origin.X + r.Right Or pt.Y >= origin.Y + r.Bottom Then
        Exit Function
    End If
    xPt = (pt.X - origin.X) * mForm.InsideWidth / r.Right + mForm.ScrollLeft
    yPt = (pt.Y - origin.Y) * mForm.InsideHeight / r.Bottom + mForm.ScrollTop
    FormPoint = True
Quit:
End Function

' The visible scrollable control placed directly on the form at (x, y) points, or Nothing.
Private Function ControlAt(ByVal frm As Object, ByVal x As Single, ByVal y As Single) As Object
    Dim ctl As Object
    On Error Resume Next
    For Each ctl In frm.Controls
        If OnFormItself(ctl) Then
            If ctl.Visible Then
                If x >= ctl.Left And x < ctl.Left + ctl.Width And y >= ctl.Top And y < ctl.Top + ctl.Height Then
                    If IsScrollable(ctl) Then Set ControlAt = ctl
                    Exit Function
                End If
            End If
        End If
    Next ctl
End Function

' A control inside a Frame or MultiPage has coordinates relative to that container (none in the forms
' today): only controls placed on the form itself are hit-tested.
Private Function OnFormItself(ByVal ctl As Object) As Boolean
    On Error GoTo Quit
    Select Case TypeName(ctl.Parent)
        Case "Frame", "Page", "MultiPage": OnFormItself = False
        Case Else: OnFormItself = True
    End Select
Quit:
End Function

#If VBA7 Then
Private Function FormWindow(ByVal frm As Object) As LongPtr
#Else
Private Function FormWindow(ByVal frm As Object) As Long
#End If
    Dim cls As String, cap As String
    On Error GoTo Quit
    cls = "ThunderDFrame"
    cap = CStr(frm.Caption)
    FormWindow = FindWindowW(StrPtr(cls), StrPtr(cap))
Quit:
End Function

Private Function IsScrollable(ByVal ctl As Object) As Boolean
    On Error GoTo Quit
    If ctl Is Nothing Then Exit Function
    Select Case TypeName(ctl)
        Case "ListBox": IsScrollable = True
        Case "TextBox": IsScrollable = CBool(ctl.MultiLine)
    End Select
Quit:
End Function

Private Function FormScrolls(ByVal frm As Object) As Boolean
    On Error GoTo Quit
    FormScrolls = (frm.ScrollBars And 2) <> 0 And frm.ScrollHeight > frm.InsideHeight   ' fmScrollBarsVertical
Quit:
End Function

Private Function HasScrollable(ByVal frm As Object) As Boolean
    Dim ctl As Object
    On Error Resume Next
    If frm Is Nothing Then Exit Function
    If (frm.ScrollBars And 2) <> 0 Then HasScrollable = True: Exit Function
    For Each ctl In frm.Controls
        If IsScrollable(ctl) Or TypeName(ctl) = "ComboBox" Then HasScrollable = True: Exit Function
    Next ctl
End Function

#If VBA7 Then
Private Function RootClass(ByVal hwnd As LongPtr) As String
#Else
Private Function RootClass(ByVal hwnd As Long) As String
#End If
    Dim buf As String, n As Long
    On Error GoTo Quit
    buf = String$(64, vbNullChar)
    n = GetClassNameW(GetAncestor(hwnd, GA_ROOT), StrPtr(buf), 64)
    If n > 0 Then RootClass = Left$(buf, n)
Quit:
End Function

' Rows a ListBox shows: the row height is taken on the large side (1.5 x font size), so the last
' page can always be reached even when the guess is off.
Private Function VisibleRows(ByVal target As Object) As Long
    Dim rowH As Single
    On Error Resume Next
    VisibleRows = 1
    If TypeName(target) <> "ListBox" Then VisibleRows = 3: Exit Function
    rowH = target.Font.Size * 1.5
    If rowH < 9 Then rowH = 9
    VisibleRows = Int((target.Height - 4) / rowH)
    If VisibleRows < 1 Then VisibleRows = 1
End Function

Private Sub ScrollBy(ByVal target As Object, ByVal rows As Long)
    Dim n As Long, t As Single
    On Error Resume Next
    Select Case TypeName(target)
        Case "ListBox"
            If target.ListCount > 0 Then
                target.TopIndex = NewTopIndex(target.TopIndex, rows, target.ListCount, VisibleRows(target))
            End If
        Case "ComboBox"                                             ' its open drop-down list
            If target.ListCount > 0 Then
                target.TopIndex = NewTopIndex(target.TopIndex, rows, target.ListCount, target.ListRows)
            End If
        Case "TextBox"
            ' MSForms has no "scroll the view" for a TextBox: move the caret line (needs focus)
            If target.Name = mForm.ActiveControl.Name Then
                n = target.CurLine + rows
                If n > target.LineCount - 1 Then n = target.LineCount - 1
                If n < 0 Then n = 0
                target.CurLine = n
            End If
        Case Else                                                   ' the form itself
            t = target.ScrollTop + rows * 12
            If t > target.ScrollHeight - target.InsideHeight Then t = target.ScrollHeight - target.InsideHeight
            If t < 0 Then t = 0
            target.ScrollTop = t
    End Select
End Sub
