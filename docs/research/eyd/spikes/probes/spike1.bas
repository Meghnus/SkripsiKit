Attribute VB_Name = "modSpike1"
Option Explicit

' EYD checker, Spike 1 probe (Task 1). NOT product code: the findings live in
' docs/research/eyd/spikes/spike-1-gelembung.md and the product modules are written later from them.
'
' Spike1_Start   hooks Application.WindowSelectionChange and an OnTime tick (Now + 1.5/86400). When the
'                selection lands in the word "resiko", frmSpike1 (260 x 90 pt, caption bar removed with
'                SetWindowLongPtr(GWL_STYLE)) is shown modeless under the word (Window.GetPoint, px -> pt
'                with GetDpiForWindow, fallback GetDeviceCaps(LOGPIXELSX)), focus goes back to the _WwG
'                document window (Win32 SetFocus) and a thread-local WH_KEYBOARD hook watches for Esc
'                while the bubble shows (same safety rules as modWheel: Word's UI thread only, never
'                installed twice, removed on hide/stop, no re-entry, always CallNextHookEx).
'                Every event, tick and hook hit goes to the log file with a GetTickCount timestamp.
' Spike1_Stop    removes everything (call before the add-in is unloaded; wait 3 s for a pending tick).
' Spike1_Shortcuts  questions 8-9: FindKey after ClearAll, Normal.dotm bindings, AltGr per layout.

Private Const GWL_STYLE As Long = -16
Private Const WS_CAPTION As Long = &HC00000
Private Const WS_SYSMENU As Long = &H80000
Private Const WS_THICKFRAME As Long = &H40000
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_NOACTIVATE As Long = &H10
Private Const SWP_FRAMECHANGED As Long = &H20
Private Const WH_KEYBOARD As Long = 2
Private Const HC_ACTION As Long = 0
Private Const LOGPIXELSX As Long = 88
Private Const KLF_NOTELLSHELL As Long = &H80
Private Const FORM_CAPTION As String = "SKSpike1Bubble"

Private Type LASTINPUTINFO
    cbSize As Long
    dwTime As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetLastInputInfo Lib "user32" (ByRef plii As LASTINPUTINFO) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetFocus Lib "user32" () As LongPtr
Private Declare PtrSafe Function apiSetFocus Lib "user32" Alias "SetFocus" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal lpClassName As LongPtr, _
    ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hParent As LongPtr, ByVal hAfter As LongPtr, _
    ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetClassNameW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpClassName As LongPtr, _
    ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As RECT) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As RECT) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
#If Win64 Then
Private Declare PtrSafe Function GetWindowLongPtrW Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long, _
    ByVal dwNewLong As LongPtr) As LongPtr
#Else
Private Declare PtrSafe Function GetWindowLongPtrW Lib "user32" Alias "GetWindowLongW" (ByVal hwnd As LongPtr, _
    ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" Alias "SetWindowLongW" (ByVal hwnd As LongPtr, _
    ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#End If
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
    ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" ( _
    ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As LongPtr) As Long
Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hHook As LongPtr, ByVal nCode As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetKeyboardLayoutList Lib "user32" (ByVal nBuff As Long, ByRef lpList As LongPtr) As Long
Private Declare PtrSafe Function GetKeyboardLayoutCount Lib "user32" Alias "GetKeyboardLayoutList" ( _
    ByVal nBuff As Long, ByVal lpList As LongPtr) As Long
Private Declare PtrSafe Function GetKeyboardLayout Lib "user32" (ByVal idThread As Long) As LongPtr
Private Declare PtrSafe Function LoadKeyboardLayoutW Lib "user32" (ByVal pwszKLID As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function UnloadKeyboardLayout Lib "user32" (ByVal hkl As LongPtr) As Long
Private Declare PtrSafe Function MapVirtualKeyExW Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long, _
    ByVal dwhkl As LongPtr) As Long
Private Declare PtrSafe Function ToUnicodeEx Lib "user32" (ByVal wVirtKey As Long, ByVal wScanCode As Long, _
    ByRef lpKeyState As Byte, ByVal pwszBuff As LongPtr, ByVal cchBuff As Long, ByVal wFlags As Long, _
    ByVal dwhkl As LongPtr) As Long
Private mMain As LongPtr            ' Word main window (OpusApp)
Private mWwg As LongPtr             ' the document window (_WwG) focus goes back to
Private mFormHwnd As LongPtr        ' frmSpike1's ThunderDFrame
Private mHook As LongPtr            ' WH_KEYBOARD hook while the bubble shows

Private mLog As String
Private mRunning As Boolean
Private mBusy As Boolean
Private mHookBusy As Boolean
Private mShown As Boolean
Private mLoaded As Boolean
Private mEvents As Long
Private mTicks As Long
Private mHookKeys As Long
Private mEscSeen As Long
Private mShows As Long
Private mApp As clsSpike1Events

' ---- helpers ---------------------------------------------------------------------------------

' GetTickCount as an unsigned value (VBA Long is signed: after 24.8 days of uptime it turns negative)
Private Function U32(ByVal v As Long) As Double
    If v < 0 Then U32 = v + 4294967296# Else U32 = v
End Function

Private Function Ticks() As Double
    Ticks = U32(GetTickCount())
End Function

Private Function LastInput() As Double
    Dim li As LASTINPUTINFO
    li.cbSize = LenB(li)
    If GetLastInputInfo(li) <> 0 Then LastInput = U32(li.dwTime) Else LastInput = -1
End Function

Private Sub LogLine(ByVal s As String)
    Dim f As Integer
    On Error Resume Next
    If Len(mLog) = 0 Then Exit Sub
    f = FreeFile
    Open mLog For Append As #f
    Print #f, Format$(Ticks(), "0") & " " & s
    Close #f
End Sub

Private Function ClassOf(ByVal hwnd As LongPtr) As String
    Dim buf As String, n As Long
    On Error Resume Next
    If hwnd = 0 Then ClassOf = "(0)": Exit Function
    buf = String$(64, vbNullChar)
    n = GetClassNameW(hwnd, StrPtr(buf), 64)
    If n > 0 Then ClassOf = Left$(buf, n) Else ClassOf = "(?)"
End Function

Private Function FindChild(ByVal parent As LongPtr, ByVal cls As String) As LongPtr
    FindChild = FindWindowExW(parent, 0, StrPtr(cls), 0)
End Function

Private Function DocWindowOf(ByVal main As LongPtr) As LongPtr
    Dim wwf As LongPtr, wwb As LongPtr
    wwf = FindChild(main, "_WwF")
    If wwf <> 0 Then wwb = FindChild(wwf, "_WwB")
    If wwb <> 0 Then DocWindowOf = FindChild(wwb, "_WwG")
End Function

' DPI for px -> pt: GetDpiForWindow (Windows 10 1607+), else the screen DC's LOGPIXELSX.
Private Function WindowDpi(ByVal hwnd As LongPtr, ByRef how As String) As Long
    Dim hdc As LongPtr
    On Error Resume Next
    WindowDpi = GetDpiForWindow(hwnd)
    If Err.Number = 0 And WindowDpi > 0 Then how = "GetDpiForWindow": Exit Function
    Err.Clear
    hdc = GetDC(0)
    WindowDpi = GetDeviceCaps(hdc, LOGPIXELSX)
    ReleaseDC 0, hdc
    how = "LOGPIXELSX"
    If WindowDpi <= 0 Then WindowDpi = 96: how = "default96"
End Function

Private Function RectText(ByRef r As RECT) As String
    RectText = r.Left & "," & r.Top & "," & r.Right & "," & r.Bottom
End Function

' ---- start / stop ----------------------------------------------------------------------------

' mainHwnd: the OpusApp window as text (from the driver); 0 = take ActiveWindow.Hwnd.
Public Function Spike1_Start(ByVal logPath As String, ByVal mainHwnd As String) As String
    Dim viaProp As LongPtr, s As String, aw As Object
    mLog = logPath
    On Error Resume Next
    ' Window.Hwnd exists from Word 2013 only: late-bound, so Word 2010 compiles the module and gets
    ' a run-time error 438 here (trapped) instead of a compile error.
    Set aw = ActiveWindow
    viaProp = aw.Hwnd
    If Err.Number <> 0 Then s = "hwndprop=err" & Err.Number: Err.Clear Else s = "hwndprop=" & viaProp & ":" & ClassOf(viaProp)
    On Error GoTo 0
    mMain = CLngPtr(CDbl(mainHwnd))
    If mMain = 0 Then mMain = viaProp
    mWwg = DocWindowOf(mMain)
    mEvents = 0: mTicks = 0: mHookKeys = 0: mEscSeen = 0: mShows = 0
    Set mApp = New clsSpike1Events
    Set mApp.App = Application
    mRunning = True
#If Win64 Then
    s = s & " bits=64"
#Else
    s = s & " bits=32"
#End If
    s = "start main=" & mMain & ":" & ClassOf(mMain) & " wwg=" & mWwg & ":" & ClassOf(mWwg) & " " & s & _
        " word=" & Application.Version & "." & Application.Build & " idle_ms=" & (Ticks() - LastInput())
    LogLine s
    ScheduleTick
    Spike1_Start = s
End Function

Public Sub Spike1_Stop()
    On Error Resume Next
    mRunning = False
    HideBubble "stop"
    HookOff
    If mLoaded Then Unload frmSpike1
    mLoaded = False
    mFormHwnd = 0
    If Not mApp Is Nothing Then Set mApp.App = Nothing
    Set mApp = Nothing
    LogLine "stop events=" & mEvents & " ticks=" & mTicks & " shows=" & mShows & " hookkeys=" & mHookKeys & _
            " esc=" & mEscSeen
End Sub

' Run in the hidden Word first: compiles this module, the class and the form, so a compile error
' shows there (closed by the dialog watchdog) and never as a modal dialog in the visible Word.
Public Function Spike1_CompileCheck() As String
    Dim c As clsSpike1Events
    Set c = New clsSpike1Events
    Set c = Nothing
    Load frmSpike1
    Spike1_CompileCheck = "ok " & frmSpike1.Width & "x" & frmSpike1.Height
    Unload frmSpike1
End Function

Public Function Spike1_State() As String
    Spike1_State = "running=" & mRunning & " shown=" & mShown & " events=" & mEvents & " ticks=" & mTicks & _
                   " shows=" & mShows & " hook=" & (mHook <> 0) & " hookkeys=" & mHookKeys & " esc=" & mEscSeen
End Function

' ---- events and tick -------------------------------------------------------------------------

Public Sub Spike1_OnSelectionChange(ByVal Sel As Selection)
    Dim t0 As Double, r As Range, w As String
    If Not mRunning Or mBusy Then Exit Sub
    mBusy = True
    On Error GoTo Done
    t0 = Ticks()
    mEvents = mEvents + 1
    Set r = Sel.Range.Duplicate
    r.Expand wdWord
    w = LCase$(Trim$(r.Text))
    LogLine "sel n=" & mEvents & " start=" & Sel.Start & " end=" & Sel.End & " word=" & w
    If w = "resiko" Then
        ShowBubble r, t0
    ElseIf mShown Then
        HideBubble "sel-left-word"
    End If
Done:
    If Err.Number <> 0 Then LogLine "ERR sel " & Err.Number & " " & Err.Description
    mBusy = False
End Sub

Private Sub ScheduleTick()
    Application.OnTime When:=Now + 1.5 / 86400, Name:="Spike1_Tick"
End Sub

Public Sub Spike1_Tick()
    Dim r As Range, w As String, chars As Long, selStart As Long
    If Not mRunning Then
        LogLine "tick-after-stop"
        Exit Sub
    End If
    mTicks = mTicks + 1
    On Error Resume Next
    selStart = Selection.Start
    chars = ActiveDocument.Content.End
    If mShown Then
        Set r = Selection.Range.Duplicate
        r.Expand wdWord
        w = LCase$(Trim$(r.Text))
    End If
    LogLine "tick n=" & mTicks & " idle_ms=" & (Ticks() - LastInput()) & " selStart=" & selStart & " chars=" & chars & _
            " events=" & mEvents & " hookkeys=" & mHookKeys & " shown=" & mShown & _
            " fg=" & ClassOf(GetForegroundWindow()) & " focus=" & ClassOf(GetFocus())
    If mShown And w <> "resiko" Then HideBubble "tick-word-changed"
    Err.Clear
    ScheduleTick
End Sub

' Word keeps ONE OnTime timer: scheduling this from the hook cancels the pending tick (run 1 of the
' spike lost every tick after Esc), so it re-arms the tick.
Public Sub Spike1_HideFromEsc()
    If mShown Then HideBubble "esc"
    If mRunning Then ScheduleTick
End Sub

' ---- bubble ----------------------------------------------------------------------------------

Private Sub StripCaption(ByVal when As String)
    Dim before As LongPtr, after As LongPtr, wr As RECT, cr As RECT
    mFormHwnd = FindWindowW(StrPtr("ThunderDFrame"), StrPtr(FORM_CAPTION))
    If mFormHwnd = 0 Then
        LogLine "strip " & when & " no ThunderDFrame"
        Exit Sub
    End If
    before = GetWindowLongPtrW(mFormHwnd, GWL_STYLE)
    SetWindowLongPtrW mFormHwnd, GWL_STYLE, before And Not (WS_CAPTION Or WS_SYSMENU Or WS_THICKFRAME)
    SetWindowPos mFormHwnd, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_FRAMECHANGED
    after = GetWindowLongPtrW(mFormHwnd, GWL_STYLE)
    GetWindowRect mFormHwnd, wr
    GetClientRect mFormHwnd, cr
    LogLine "strip " & when & " hwnd=" & mFormHwnd & " style_before=" & Hex$(before) & " style_after=" & Hex$(after) & _
            " caption_after=" & ((after And WS_CAPTION) <> 0) & " window=" & RectText(wr) & " client=" & RectText(cr)
End Sub

Private Sub ShowBubble(ByVal r As Range, ByVal t0 As Double)
    Dim l As Long, t As Long, w As Long, h As Long, dpi As Long, how As String
    Dim t1 As Double, t2 As Double, t3 As Double, prev As LongPtr, wr As RECT, wordR As Range, wasShown As Boolean
    Set wordR = r.Duplicate
    wordR.MoveEndWhile " ", wdBackward
    ActiveWindow.GetPoint l, t, w, h, wordR
    dpi = WindowDpi(mMain, how)
    If Not mLoaded Then
        Load frmSpike1
        mLoaded = True
        StripCaption "after-load"
    End If
    frmSpike1.Left = l * 72 / dpi
    frmSpike1.Top = (t + h) * 72 / dpi
    t1 = Ticks()
    wasShown = mShown
    If Not frmSpike1.Visible Then frmSpike1.Show vbModeless
    If mFormHwnd = 0 Then StripCaption "after-show"
    mShown = True
    mShows = mShows + 1
    t2 = Ticks()
    prev = apiSetFocus(mWwg)
    t3 = Ticks()
    HookOn
    GetWindowRect mFormHwnd, wr
    LogLine "show n=" & mShows & " again=" & wasShown & " getpoint=" & l & "," & t & "," & w & "," & h & _
            " dpi=" & dpi & " dpi_from=" & how & " form_pt=" & frmSpike1.Left & "," & frmSpike1.Top & "," & _
            frmSpike1.Width & "," & frmSpike1.Height & " form_px=" & RectText(wr) & _
            " gap_px=" & (wr.Top - (t + h)) & " line_px=" & h & _
            " t_event=" & Format$(t0, "0") & " t_shown=" & Format$(t2, "0") & " t_focus=" & Format$(t3, "0") & _
            " ms_event_to_shown=" & (t2 - t0) & " ms_event_to_focus=" & (t3 - t0) & _
            " setfocus_prev=" & ClassOf(prev) & " fg=" & ClassOf(GetForegroundWindow()) & _
            " focus=" & ClassOf(GetFocus()) & " visible=" & IsWindowVisible(mFormHwnd) & _
            " style_now=" & Hex$(GetWindowLongPtrW(mFormHwnd, GWL_STYLE))
End Sub

Private Sub HideBubble(ByVal why As String)
    On Error Resume Next
    If Not mShown Then Exit Sub
    frmSpike1.Hide
    mShown = False
    HookOff
    LogLine "hide why=" & why & " fg=" & ClassOf(GetForegroundWindow()) & " focus=" & ClassOf(GetFocus())
End Sub

' ---- keyboard hook (thread-local, only while the bubble shows) -------------------------------

Private Sub HookOn()
    On Error Resume Next
    If mHook <> 0 Then Exit Sub
    mHook = SetWindowsHookEx(WH_KEYBOARD, AddressOf Spike1_KbProc, 0, GetCurrentThreadId())
    LogLine "hook on=" & (mHook <> 0)
End Sub

Private Sub HookOff()
    On Error Resume Next
    If mHook = 0 Then Exit Sub
    UnhookWindowsHookEx mHook
    mHook = 0
    LogLine "hook off"
End Sub

Public Function Spike1_KbProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    On Error Resume Next
    If nCode = HC_ACTION And Not mHookBusy And mHook <> 0 Then
        mHookBusy = True
        If (lParam And &H80000000) = 0 Then                         ' key down (bit 31 = transition)
            mHookKeys = mHookKeys + 1
            If wParam = 27 Then
                mEscSeen = mEscSeen + 1
                LogLine "hook esc shown=" & mShown
                If mShown Then Application.OnTime When:=Now, Name:="Spike1_HideFromEsc"
            End If
        End If
        Err.Clear
        mHookBusy = False
    End If
    Spike1_KbProc = CallNextHookEx(mHook, nCode, wParam, lParam)    ' never swallowed: Word gets Esc too
End Function

' ---- questions 8-9: shortcut candidates ------------------------------------------------------

Private Function KeyCodeOf(ByVal keys As String) As Long
    Dim p() As String, i As Long, t As String, code As Long
    p = Split(keys, "+")
    For i = 0 To UBound(p)
        t = UCase$(Trim$(p(i)))
        Select Case t
            Case "CTRL": code = code + wdKeyControl
            Case "ALT": code = code + wdKeyAlt
            Case "SHIFT": code = code + wdKeyShift
            Case Else
                If Len(t) = 1 Then
                    code = code + Asc(t)
                ElseIf Left$(t, 1) = "F" Then
                    code = code + 111 + CLng(Mid$(t, 2))
                End If
        End Select
    Next i
    KeyCodeOf = code
End Function

Private Function NormalBinding(ByVal code As Long) As String
    Dim kb As KeyBinding, wasSaved As Boolean
    On Error GoTo Done
    wasSaved = NormalTemplate.Saved
    CustomizationContext = NormalTemplate
    For Each kb In KeyBindings
        If kb.KeyCode = code Then NormalBinding = kb.Command
    Next kb
Done:
    On Error Resume Next
    CustomizationContext = ThisDocument
    NormalTemplate.Saved = wasSaved
End Function

Private Function LayoutList() As Collection
    Dim n As Long, arr() As LongPtr, i As Long
    Set LayoutList = New Collection
    n = GetKeyboardLayoutCount(0, 0)
    If n <= 0 Then Exit Function
    ReDim arr(0 To n - 1)
    n = GetKeyboardLayoutList(n, arr(0))
    For i = 0 To n - 1
        LayoutList.Add arr(i)
    Next i
End Function

Private Function HasLayout(ByVal c As Collection, ByVal hkl As LongPtr) As Boolean
    Dim v As Variant
    For Each v In c
        If v = hkl Then HasLayout = True: Exit Function
    Next v
End Function

Private Function LayoutText(ByVal c As Collection) As String
    Dim v As Variant
    For Each v In c
        LayoutText = LayoutText & Hex$(v) & " "
    Next v
    LayoutText = Trim$(LayoutText)
End Function

' Ctrl+Alt+<vk> on one layout: "<hkl>=<ToUnicodeEx result>[:<char codes>]". A dead key (-1) is
' flushed with a second call so the next probe starts clean.
Private Function AltGrOn(ByVal vk As Long, ByVal hkl As LongPtr) As String
    Dim state(0 To 255) As Byte, buf As String, n As Long, scan As Long, i As Long, s As String
    state(&H11) = &H80                                              ' VK_CONTROL down
    state(&H12) = &H80                                              ' VK_MENU down
    scan = MapVirtualKeyExW(vk, 0, hkl)
    buf = String$(4, vbNullChar)
    n = ToUnicodeEx(vk, scan, state(0), StrPtr(buf), 4, 0, hkl)
    s = Hex$(hkl) & "=" & n
    If n > 0 Then
        s = s & ":"
        For i = 1 To n
            s = s & Hex$(AscW(Mid$(buf, i, 1))) & IIf(i < n, ".", "")
        Next i
    ElseIf n < 0 Then
        buf = String$(4, vbNullChar)
        ToUnicodeEx vk, scan, state(0), StrPtr(buf), 4, 0, hkl     ' flush the dead key
    End If
    AltGrOn = s
End Function

' extraKlids: comma-separated KLIDs loaded for the test (LoadKeyboardLayout KLF_NOTELLSHELL) and
' unloaded afterwards when they were not loaded before. One row per candidate:
'   keys|keycode|FindKey command|KeyCategory|Normal.dotm command|AltGr per layout (Ctrl+Alt+letter only)
Public Function Spike1_Shortcuts(ByVal candidates As String, ByVal extraKlids As String) As String
    Dim before As Collection, added As New Collection, all As Collection, k As Variant, hkl As LongPtr
    Dim cand As Variant, code As Long, cmd As String, cat As Long, rows As String, alt As String
    Dim v As Variant, vk As Long, keyPart As String, activeBefore As LongPtr, ctxErr As String, wasSaved As Boolean
    On Error Resume Next
    activeBefore = GetKeyboardLayout(0)
    Set before = LayoutList()
    If Len(extraKlids) > 0 Then
        For Each k In Split(extraKlids, ",")
            hkl = LoadKeyboardLayoutW(StrPtr(CStr(k)), KLF_NOTELLSHELL)
            If hkl <> 0 And Not HasLayout(before, hkl) Then added.Add hkl
        Next k
    End If
    Set all = LayoutList()
    wasSaved = ThisDocument.Saved
    CustomizationContext = ThisDocument
    KeyBindings.ClearAll                                            ' what SkripsiKit's ClearBindings does
    If Err.Number <> 0 Then ctxErr = " clearall_err=" & Err.Number: Err.Clear
    rows = "#layouts_before=" & LayoutText(before) & " layouts_tested=" & LayoutText(all) & _
           " active=" & Hex$(activeBefore) & ctxErr & vbLf
    For Each cand In Split(candidates, ";")
        code = KeyCodeOf(CStr(cand))
        cmd = "": cat = -99
        cmd = FindKey(code).Command
        If Err.Number <> 0 Then cmd = "ERR" & Err.Number: Err.Clear
        cat = FindKey(code).KeyCategory
        If Err.Number <> 0 Then cat = -98: Err.Clear
        alt = ""
        keyPart = UCase$(Mid$(CStr(cand), InStrRev(CStr(cand), "+") + 1))
        If InStr(1, CStr(cand), "Ctrl+Alt+", vbTextCompare) = 1 And InStr(1, CStr(cand), "Shift", vbTextCompare) = 0 _
           And Len(keyPart) = 1 Then
            vk = Asc(keyPart)
            For Each v In all
                alt = alt & AltGrOn(vk, v) & " "
            Next v
        End If
        rows = rows & cand & "|" & code & "|" & cmd & "|" & cat & "|" & NormalBinding(code) & "|" & Trim$(alt) & vbLf
    Next cand
    For Each v In added
        UnloadKeyboardLayout v
    Next v
    rows = rows & "#layouts_after=" & LayoutText(LayoutList()) & " active_after=" & Hex$(GetKeyboardLayout(0))
    ThisDocument.Saved = True
    Spike1_Shortcuts = rows
End Function
