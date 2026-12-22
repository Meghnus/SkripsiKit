Attribute VB_Name = "modEydUI"
Option Explicit

' EYD bubble (Task 28): frmEydBubble under the finding at the cursor, the KBBI and EYD links, and the
' keyboard hook that hides the bubble on Esc or on typing. Mechanics from Spike 1
' (docs/research/eyd/spikes/spike-1-gelembung.md):
'   - Caption: after Load and before Show, SetWindowLongPtr(GWL_STYLE) on the form's ThunderDFrame window
'     drops the caption and the system menu (SWP_FRAMECHANGED); a 3 px frame remains (Task 39 polish).
'   - Position: Window.GetPoint gives physical screen pixels; points = px * 72 / DPI, the DPI from
'     GetDpiForWindow on Word's main window (fallback GetDeviceCaps(LOGPIXELSX): Windows 7). The form's
'     top edge sits at the bottom of the finding (gap 0); above it when there is no room below.
'   - Focus: after Show vbModeless, Win32 SetFocus to the _WwG document window (OpusApp > _WwF > _WwB >
'     _WwG) gives the focus back to the text in 0 to 16 ms with no lost character. The OpusApp handle is
'     read late-bound (Window.Hwnd exists from Word 2013; an early-bound call does not compile on Word
'     2010); Word 2010 takes the foreground window or a FindWindow of this process.
'   - Esc and typing: a thread-local WH_KEYBOARD hook lives only while the bubble shows (removed on hide,
'     at the start of a full check (EydCheckDocument), on the form's Terminate and on EydShutdown).
'     Its callback never swallows a key (CallNextHookEx), is not re-entrant, shows no
'     dialog and touches no form: on Esc or a typed character key it sets a flag and calls EydArmTick 0,
'     so the EYD tick itself (SK_EYD_LiveTick, Word's one OnTime slot, Task 27 coexistence rule) hides
'     the bubble. Typing raises no selection event (Spike 1 finding 5), hence the hook.
'   - The same finding again (every Left inside "resiko") shows nothing new: no move, no refocus, no
'     bubbleShows.
'   - Dismissed stays dismissed (review M1): after Esc or typing hid it, the bubble does not come back for
'     that finding at that place until the selection has left it (another finding, or none).
' Quiet mode (tests, an invisible Word): the bookkeeping and the hook run, the form is never shown.
' Crash safety as modWheel: no End statement anywhere while the hook is in place.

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
Private Const VK_ESCAPE As Long = 27
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12
Private Const VK_PACKET As Long = &HE7              ' a character sent as Unicode (touch keyboard, dictation, SendInput)
Private Const ARROW As Long = &H2192&
Private Const CTX_FIXES As Long = 3                 ' fix1..fix3 in contextMenus14.xml
Private Const LINK_ARROW As Long = &H2197&           ' the bubble links end in " " & this arrow
Private mCtxCutLogged As Boolean                     ' review M5: the WARN about more suggestions than items, once
Private Const QUOTE_MAX As Long = 40                 ' panel (Task 31): a quote is at most this many chars
Private Const ELLIPSIS As Long = &H2026&
Private Const GROUP_ORDER As String = "tidakBaku kataDepan penulisanKata tandaBaca hurufKapital angka hurufMiring"
Private mPanelOpen As Boolean        ' the panel is open (in quiet mode: would be; never shown there)
Private mPanelLoaded As Boolean      ' frmEydPanel is loaded as the open panel (never in quiet mode)
Private mPanelDirty As Boolean       ' the model changed while the open panel could not refill
Private Const HINT_ID As String = "hint:"   ' Task 32: a panel row id of a data-quote hint (hint:<story>|<start>)
Private mQuoteResult As Boolean      ' Task 32: what the last Tandai of frmEydQuote returned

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
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, _
    ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function apiSetFocus Lib "user32" Alias "SetFocus" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hParent As LongPtr, ByVal hAfter As LongPtr, _
    ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetClassNameW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpClassName As LongPtr, _
    ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As RECT) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
    ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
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
Private mHook As LongPtr            ' the WH_KEYBOARD hook while the bubble shows
Private mFormHwnd As LongPtr        ' frmEydBubble's ThunderDFrame window
#Else
Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" ( _
    ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, _
    ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function apiSetFocus Lib "user32" Alias "SetFocus" (ByVal hwnd As Long) As Long
Private Declare Function FindWindowExW Lib "user32" (ByVal hParent As Long, ByVal hAfter As Long, _
    ByVal lpClassName As Long, ByVal lpWindowName As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hwnd As Long, ByVal lpClassName As Long, _
    ByVal nMaxCount As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function GetDpiForWindow Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, _
    ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function GetWindowLongPtrW Lib "user32" Alias "GetWindowLongW" (ByVal hwnd As Long, _
    ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongPtrW Lib "user32" Alias "SetWindowLongW" (ByVal hwnd As Long, _
    ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private mHook As Long
Private mFormHwnd As Long
#End If

Private mShown As Boolean           ' the bubble shows a finding (in quiet mode: would show it)
Private mShownId As String               ' ... this one
Private mStart As Long              ' ... at this document range
Private mEnd As Long
Private mStory As Long
Private mLoaded As Boolean          ' frmEydBubble is loaded (never in quiet mode)
Private mHideDue As Boolean         ' the hook saw Esc or a typed key: the next tick hides the bubble
Private mHookBusy As Boolean        ' the hook callback is running (no re-entry)
Private mGoneId As String           ' the finding Esc / typing dismissed ("" = none) ...
Private mGoneStart As Long          ' ... at this document range: not shown again until the selection left it
Private mGoneEnd As Long
Private mGoneStory As Long
Private mFailLogged As Long
' test hooks
Private mNoGetDpi As Boolean        ' act as if GetDpiForWindow did not exist (Windows 7)
Private mFakeLogPx As Long          ' > 0: the LOGPIXELSX value

' ---------- links ----------

' F49: the KBBI entry link of a word (setting kbbiUrl, {0} = the word, percent-encoded as UTF-8). The word
' keeps its case when its first letter is upper case (Islam, Ramadan, Senin) and is lower-cased otherwise.
Public Function EydKbbiUrl(ByVal word As String) As String
    Dim u As String, w As String, first As String
    u = CStr(EydSetting("kbbiUrl"))
    If Len(u) = 0 Then u = "https://kbbi.kemendikdasmen.go.id/entri/{0}"
    w = Trim$(word)
    first = Left$(w, 1)
    If Not (first = UCase$(first) And first <> LCase$(first)) Then w = LCase$(w)
    EydKbbiUrl = Replace(u, "{0}", UrlEncode(w))
End Function

' The rule's page in EYD V: eydBase & rule.eyd ("" for an unknown rule or one without a page).
Public Function EydRuleUrl(ByVal ruleId As String) As String
    Dim d As Object, r As Variant
    On Error GoTo Fail
    Set d = EydData()
    For Each r In d("rules")
        If UCase$(CStr(r("id"))) = UCase$(Trim$(ruleId)) Then
            If r.Exists("eyd") Then
                If Len(CStr(r("eyd"))) > 0 Then EydRuleUrl = CStr(d("eydBase")) & CStr(r("eyd"))
            End If
            Exit Function
        End If
    Next r
    Exit Function
Fail:
    EydRuleUrl = ""
End Function

' Opens a web link in the default browser (the user clicked it). Only http(s): the KBBI pattern is a
' setting, and a damaged one must not start a program. Quiet mode: Notify the URL instead.
Public Sub EydOpenUrl(ByVal url As String)
    Dim lo As String
    lo = LCase$(Trim$(url))
    If Left$(lo, 8) <> "https://" And Left$(lo, 7) <> "http://" Then
        WriteLog "WARN  EYD: link not opened (not a web address): " & url
        Exit Sub
    End If
    If SK_IsQuiet() Then
        Notify url
        Exit Sub
    End If
    On Error GoTo Fail
    CreateObject("Shell.Application").ShellExecute Trim$(url)
    Exit Sub
Fail:
    WriteLog "WARN  EYD: link not opened (" & Err.Number & " " & Err.Description & ")"
End Sub

' RFC 3986 percent-encoding of the UTF-8 bytes; A-Z a-z 0-9 - . _ ~ stay.
Private Function UrlEncode(ByVal s As String) As String
    Dim i As Long, c As Long, lo As Long, out As String
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or c = 45 Or c = 46 _
           Or c = 95 Or c = 126 Then
            out = out & ChrW(c)
        ElseIf c < &H80& Then
            out = out & Pct(c)
        ElseIf c < &H800& Then
            out = out & Pct(&HC0& Or (c \ &H40&)) & Pct(&H80& Or (c And &H3F&))
        ElseIf c >= &HD800& And c <= &HDBFF& And i < Len(s) Then
            lo = AscW(Mid$(s, i + 1, 1)) And &HFFFF&
            If lo >= &HDC00& And lo <= &HDFFF& Then
                c = &H10000 + (c - &HD800&) * &H400& + (lo - &HDC00&)
                out = out & Pct(&HF0& Or (c \ &H40000)) & Pct(&H80& Or ((c \ &H1000&) And &H3F&)) & _
                      Pct(&H80& Or ((c \ &H40&) And &H3F&)) & Pct(&H80& Or (c And &H3F&))
                i = i + 1
            Else
                out = out & "%EF%BF%BD"
            End If
        ElseIf c >= &HD800& And c <= &HDFFF& Then
            out = out & "%EF%BF%BD"                         ' a lone surrogate
        Else
            out = out & Pct(&HE0& Or (c \ &H1000&)) & Pct(&H80& Or ((c \ &H40&) And &H3F&)) & _
                  Pct(&H80& Or (c And &H3F&))
        End If
        i = i + 1
    Loop
    UrlEncode = out
End Function

Private Function Pct(ByVal b As Long) As String
    Pct = "%" & Right$("0" & Hex$(b), 2)
End Function

' ---------- what the bubble shows ----------

' The finding the bubble shows at sel (Nothing: none). F52: only a paragraph whose text did not change
' since it was checked has findings here.
Public Function BubbleFindingAt(ByVal doc As Document, ByVal sel As Range) As Object
    Dim fs As Collection
    If doc Is Nothing Or sel Is Nothing Then Exit Function
    Set fs = EydFindingsAt(doc, sel)
    If fs.Count > 0 Then Set BubbleFindingAt = fs(1)
End Function

' The suggestions of f as the user reads them: "" (delete the text, Task 13) shows as T("eyd.saran.delete").
Public Function EydSaranTexts(ByVal f As Object) As Collection
    Dim out As New Collection, c As Object, v As Variant
    Set EydSaranTexts = out
    If Not f.Exists("saran") Then Exit Function
    If Not IsObject(f("saran")) Then Exit Function
    Set c = f("saran")
    If TypeName(c) <> "Collection" Then Exit Function
    For Each v In c
        If Not IsObject(v) Then out.Add EydSaranText(CStr(v))
    Next v
End Function

Public Function EydSaranText(ByVal s As String) As String
    If Len(s) = 0 Then EydSaranText = T("eyd.saran.delete") Else EydSaranText = s
End Function

' "teks -> saran" (the arrow U+2192); just teks without a suggestion.
Public Function EydBubbleTitle(ByVal teks As String, ByVal saran As String, ByVal hasSaran As Boolean) As String
    If hasSaran Then EydBubbleTitle = teks & " " & ChrW(ARROW) & " " & saran Else EydBubbleTitle = teks
End Function

' The group label of f (eyd.group.<kelompok>; translated in the English UI, spec 7).
Public Function EydGroupLabel(ByVal f As Object) As String
    If Not f.Exists("kelompok") Then Exit Function
    EydGroupLabel = EydGroupName(CStr(f("kelompok")))
End Function

Public Function EydGroupName(ByVal kelompok As String) As String
    Dim s As String
    If TryT("eyd.group." & kelompok, s) Then EydGroupName = s
End Function

' The KBBI link of a word finding ("" for any other finding).
Public Function EydFindingKbbi(ByVal f As Object) As String
    If f.Exists("urlKbbi") Then EydFindingKbbi = CStr(f("urlKbbi"))
End Function

' The EYD page of f's rule: its urlEyd, else eydBase & rule.eyd.
Public Function EydFindingEydUrl(ByVal f As Object) As String
    If f.Exists("urlEyd") Then EydFindingEydUrl = CStr(f("urlEyd"))
    If Len(EydFindingEydUrl) = 0 And f.Exists("aturan") Then EydFindingEydUrl = EydRuleUrl(CStr(f("aturan")))
End Function

' ---------- show and hide ----------

' Shows the bubble for finding f under its text (rng: the selection the event came with; its document).
' The same finding at the same place again does nothing; the same finding moved only moves the bubble
' (bubbleMoves). Never while gEydBusy is set (R3) or after EydShutdown.
Public Sub EydShowBubble(ByVal f As Object, ByVal rng As Range)
    Dim doc As Document, wr As Range
    If f Is Nothing Or rng Is Nothing Then
        EydHideBubble
        Exit Sub
    End If
    If gEydBusy Or gEydStopped Then Exit Sub
    On Error GoTo Fail
    Set doc = rng.Document
    Set wr = EydResolve(doc, f)                         ' F8: the finding's own text, or Nothing (stale)
    If wr Is Nothing Then
        EydHideBubble
        Exit Sub
    End If
    If Len(mGoneId) > 0 Then                            ' review M1: a dismissed finding stays dismissed
        If mGoneId = CStr(f("id")) And wr.Start = mGoneStart And wr.End = mGoneEnd And _
           wr.StoryType = mGoneStory Then Exit Sub
        mGoneId = ""                                    ' the selection is on another finding now
    End If
    If mShown And mShownId = CStr(f("id")) Then
        If wr.Start = mStart And wr.End = mEnd And wr.StoryType = mStory Then Exit Sub
        mStart = wr.Start: mEnd = wr.End: mStory = wr.StoryType
        EydCount "bubbleMoves"
        If Not SK_IsQuiet() Then PlaceForm wr
        Exit Sub
    End If
    mShownId = CStr(f("id"))
    mStart = wr.Start: mEnd = wr.End: mStory = wr.StoryType
    mShown = True
    mHideDue = False
    EydCount "bubbleShows"
    If Not SK_IsQuiet() Then ShowForm f, wr
    HookOn
    Exit Sub
Fail:
    LogFail "show"
    On Error Resume Next
    EydHideBubble
End Sub

' Hides the bubble (the form stays loaded for the next show) and removes the keyboard hook.
Public Sub EydHideBubble()
    On Error Resume Next
    mHideDue = False
    HookOff
    If Not mShown Then Exit Sub
    mShown = False
    mShownId = ""
    If mLoaded Then
        If frmEydBubble.Visible Then frmEydBubble.Hide
    End If
End Sub

' EydShutdown (AutoExit, add-in off): hide, no hook, the form unloaded.
Public Sub EydReleaseBubble()
    On Error Resume Next
    mGoneId = ""
    EydHideBubble
    HookOff
    If mLoaded Then Unload frmEydBubble
    mLoaded = False
    mFormHwnd = 0
End Sub

' test hook (bex review M1): the real form loaded and unloaded behind modEydUI's back (no EydReleaseBubble),
' as when Word ends it; its UserForm_Terminate must take the keyboard hook along.
Public Sub SK_EYD_BubbleFormCycle()
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    Load frmEydBubble
    Unload frmEydBubble
End Sub

' frmEydBubble's UserForm_Terminate (also after our own Unload): no hook, no shown bubble, not loaded.
Public Sub EydBubbleTerminated()
    On Error Resume Next
    HookOff
    mShown = False
    mShownId = ""
    mHideDue = False
    mLoaded = False
    mFormHwnd = 0
End Sub

' The tick hides the bubble when the hook asked for it (Esc, a typed key).
Public Function EydBubbleHideDue() As Boolean
    EydBubbleHideDue = mHideDue
End Function

' The tick's hide after Esc / typing: the finding is remembered as dismissed (review M1), so moving the
' caret inside it does not bring the bubble back.
Public Sub EydDismissBubble()
    If mShown Then
        mGoneId = mShownId
        mGoneStart = mStart: mGoneEnd = mEnd: mGoneStory = mStory
    End If
    EydHideBubble
End Sub

' The selection holds no finding: a dismissed one may show again when the caret comes back.
Public Sub EydBubbleSelectionLeft()
    mGoneId = ""
End Sub

Public Function EydBubbleShown() As Boolean
    EydBubbleShown = mShown
End Function

Public Function EydBubbleHookOn() As Boolean
    EydBubbleHookOn = (mHook <> 0)
End Function

' A button of the bubble (frmEydBubble), a panel row button or a right-click item: hide, act, focus back
' to the text.
' Real-Word fix RW1-2 (fromBubble, only the bubble's own buttons): a mouse click activates the modeless form,
' so Word's window is activated again before the form hides (hiding the active form would let Windows
' activate any window) and after the action (it may have shown a message); then the focus goes to the text,
' so typing and one Ctrl+Z go to the document. The panel (its FocusList, Task 31) and the right-click menu
' keep the plain FocusDocument.
Public Sub EydBubbleAction(ByVal what As String, ByVal id As String, ByVal saranIndex As Long, _
                           Optional ByVal fromBubble As Boolean = False)
    On Error GoTo Fail
    If fromBubble Then FocusBackFromBubble
    EydHideBubble
    Select Case what
        Case "apply": SK_EYD_Apply id, saranIndex
        Case "ignore": SK_EYD_Ignore id, False
        Case "ignoreAll": SK_EYD_Ignore id, True
        Case "data": EydMarkHintOf id                   ' Task 32: the data-quote hint's button
    End Select
    If fromBubble Then FocusBackFromBubble Else FocusDocument
    EydPanelSync                                        ' Task 31: the open panel follows the model
    Exit Sub
Fail:
    LogFail "button " & what
    Resume Next
End Sub

' A link of the bubble: hide, then open it.
Public Sub EydBubbleLink(ByVal url As String)
    EydHideBubble
    If Len(url) > 0 Then EydOpenUrl url
End Sub

Private Sub ShowForm(ByVal f As Object, ByVal wr As Range)
    If Not mLoaded Then
        Load frmEydBubble
        mLoaded = True
        StripCaption
    End If
    frmEydBubble.ShowFinding f
    PlaceForm wr
    If Not frmEydBubble.Visible Then frmEydBubble.Show vbModeless
    If mFormHwnd = 0 Then StripCaption
    FocusDocument
End Sub

' The form's top edge at the bottom of the finding's first line (Spike 1); above it when the bottom of
' Word's window is too close. GetPoint fails on a range off screen: then the bottom right of the window.
Private Sub PlaceForm(ByVal wr As Range)
    Dim l As Long, t As Long, w As Long, h As Long, dpi As Long, how As String, ok As Boolean
    Dim wrc As RECT, topPt As Single
#If VBA7 Then
    Dim main As LongPtr
#Else
    Dim main As Long
#End If
    On Error Resume Next
    main = MainHwnd()
    dpi = WindowDpi(main, how)
    Err.Clear
    ActiveWindow.GetPoint l, t, w, h, wr
    ok = (Err.Number = 0 And (w > 0 Or h > 0))
    Err.Clear
    If main <> 0 Then GetWindowRect main, wrc
    If Not ok Then
        If main = 0 Then Exit Sub
        frmEydBubble.Left = EydPxToPt(wrc.Right, dpi) - frmEydBubble.Width - 24
        frmEydBubble.Top = EydPxToPt(wrc.Bottom, dpi) - frmEydBubble.Height - 48
        Exit Sub
    End If
    topPt = EydPxToPt(t + h, dpi)
    If main <> 0 Then
        If topPt + frmEydBubble.Height > EydPxToPt(wrc.Bottom, dpi) Then
            topPt = EydPxToPt(t, dpi) - frmEydBubble.Height
        End If
    End If
    frmEydBubble.Left = EydPxToPt(l, dpi)
    frmEydBubble.Top = topPt
End Sub

Public Function EydPxToPt(ByVal px As Double, ByVal dpi As Long) As Double
    If dpi <= 0 Then dpi = 96
    EydPxToPt = px * 72# / dpi
End Function

' DPI for px -> pt: GetDpiForWindow (Windows 10 1607+), else the screen DC's LOGPIXELSX; how names the path.
#If VBA7 Then
Private Function WindowDpi(ByVal hwnd As LongPtr, ByRef how As String) As Long
    Dim hdc As LongPtr
#Else
Private Function WindowDpi(ByVal hwnd As Long, ByRef how As String) As Long
    Dim hdc As Long
#End If
    Dim v As Long
    On Error Resume Next
    If Not mNoGetDpi And hwnd <> 0 Then
        v = GetDpiForWindow(hwnd)                       ' error 453 where the entry point does not exist
        If Err.Number <> 0 Then v = 0
        Err.Clear
        If v > 0 Then
            how = "GetDpiForWindow"
            WindowDpi = v
            Exit Function
        End If
    End If
    If mFakeLogPx > 0 Then
        v = mFakeLogPx
    Else
        hdc = GetDC(0)
        v = GetDeviceCaps(hdc, LOGPIXELSX)
        ReleaseDC 0, hdc
    End If
    how = "LOGPIXELSX"
    If v <= 0 Then
        v = 96
        how = "default"
    End If
    WindowDpi = v
End Function

' ---------- windows ----------

' Word's main window (OpusApp) of this process: Window.Hwnd late-bound (Word 2013+), else the foreground
' window when it is ours, else the first OpusApp of this process.
#If VBA7 Then
Private Function MainHwnd() As LongPtr
    Dim h As LongPtr
#Else
Private Function MainHwnd() As Long
    Dim h As Long
#End If
    Dim aw As Object, v As Variant
    On Error Resume Next
    Set aw = Application.ActiveWindow
    If Not aw Is Nothing Then
        v = CallByName(aw, "Hwnd", VbGet)
        If Err.Number = 0 Then h = v
        Err.Clear
    End If
    If h <> 0 Then
        If ClassOf(h) = "OpusApp" Then MainHwnd = h: Exit Function
    End If
    h = GetForegroundWindow()
    If ClassOf(h) = "OpusApp" And OwnWindow(h) Then MainHwnd = h: Exit Function
    h = FindWindowExW(0, 0, StrPtr("OpusApp"), 0)
    Do While h <> 0
        If OwnWindow(h) Then MainHwnd = h: Exit Function
        h = FindWindowExW(0, h, StrPtr("OpusApp"), 0)
    Loop
End Function

#If VBA7 Then
Private Function OwnWindow(ByVal h As LongPtr) As Boolean
#Else
Private Function OwnWindow(ByVal h As Long) As Boolean
#End If
    Dim pid As Long
    If h = 0 Then Exit Function
    GetWindowThreadProcessId h, pid
    OwnWindow = (pid = GetCurrentProcessId())
End Function

#If VBA7 Then
Private Function ClassOf(ByVal h As LongPtr) As String
#Else
Private Function ClassOf(ByVal h As Long) As String
#End If
    Dim buf As String, n As Long
    If h = 0 Then Exit Function
    buf = String$(64, vbNullChar)
    n = GetClassNameW(h, StrPtr(buf), 64)
    If n > 0 Then ClassOf = Left$(buf, n)
End Function

#If VBA7 Then
Private Function ChildOf(ByVal parent As LongPtr, ByVal cls As String) As LongPtr
#Else
Private Function ChildOf(ByVal parent As Long, ByVal cls As String) As Long
#End If
    If parent <> 0 Then ChildOf = FindWindowExW(parent, 0, StrPtr(cls), 0)
End Function

' The focus back to the text: SetFocus on _WwG (OpusApp > _WwF > _WwB > _WwG).
Private Sub FocusDocument()
#If VBA7 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
    On Error Resume Next
    If SK_IsQuiet() Then Exit Sub
    h = ChildOf(ChildOf(ChildOf(MainHwnd(), "_WwF"), "_WwB"), "_WwG")
    If h <> 0 Then apiSetFocus h
End Sub

' RW1-2: after a click on the bubble. When a window of this Word (the bubble the click activated, a message
' box) is in front, Word's main window becomes the active window again, then the focus goes to the text.
' Never pulls Word in front of another application (as the panel's FocusList, Task 31).
Private Sub FocusBackFromBubble()
#If VBA7 Then
    Dim main As LongPtr, fg As LongPtr
#Else
    Dim main As Long, fg As Long
#End If
    On Error Resume Next
    If SK_IsQuiet() Then Exit Sub
    main = MainHwnd()
    If main = 0 Then Exit Sub
    fg = GetForegroundWindow()
    Select Case EydFocusBackDecision(fg = 0, fg = main, OwnWindow(fg))
        Case "skip": Exit Sub                           ' another application is in front: leave it there
        Case "activate": SetForegroundWindow main
    End Select
    FocusDocument
End Sub

' The decision of FocusBackFromBubble (pure, review M4): "focus" when Word's main window is in front (only the
' text focus), "activate" when nothing or a window of this Word (the bubble, a message box) is, "skip" when
' another application is.
Public Function EydFocusBackDecision(ByVal fgNone As Boolean, ByVal fgMain As Boolean, _
                                     ByVal fgOwn As Boolean) As String
    If fgMain Then
        EydFocusBackDecision = "focus"
    ElseIf fgNone Or fgOwn Then
        EydFocusBackDecision = "activate"
    Else
        EydFocusBackDecision = "skip"
    End If
End Function

' The form window without its caption and system menu (after Load, before Show; Spike 1).
Private Sub StripCaption()
#If VBA7 Then
    Dim h As LongPtr, st As LongPtr
#Else
    Dim h As Long, st As Long
#End If
    Dim cap As String
    On Error Resume Next
    cap = frmEydBubble.Caption
    h = FindWindowExW(0, 0, StrPtr("ThunderDFrame"), StrPtr(cap))
    Do While h <> 0
        If OwnWindow(h) Then Exit Do
        h = FindWindowExW(0, h, StrPtr("ThunderDFrame"), StrPtr(cap))
    Loop
    If h = 0 Then Exit Sub
    mFormHwnd = h
    st = GetWindowLongPtrW(h, GWL_STYLE)
    SetWindowLongPtrW h, GWL_STYLE, st And Not (WS_CAPTION Or WS_SYSMENU Or WS_THICKFRAME)
    SetWindowPos h, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_FRAMECHANGED
End Sub

' ---------- the keyboard hook (thread-local, only while the bubble shows) ----------

Private Sub HookOn()
    On Error Resume Next
    If mHook <> 0 Then Exit Sub
    mHook = SetWindowsHookEx(WH_KEYBOARD, AddressOf SK_EYD_KbProc, 0, GetCurrentThreadId())
    If mHook = 0 Then LogFail "hook"                    ' Esc and typing then wait for the next selection / tick
End Sub

Private Sub HookOff()
    On Error Resume Next
    If mHook = 0 Then Exit Sub
    UnhookWindowsHookEx mHook
    mHook = 0
End Sub

' The hook callback: key downs go to HookKey; every key goes on to Word (never swallowed).
#If VBA7 Then
Public Function SK_EYD_KbProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
#Else
Public Function SK_EYD_KbProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#End If
    On Error Resume Next
    If nCode = HC_ACTION And Not mHookBusy And mHook <> 0 Then
        mHookBusy = True
        If (lParam And &H80000000) = 0 Then                         ' bit 31 clear: a key down
            HookKey CLng(wParam), KeyIsDown(VK_CONTROL), KeyIsDown(VK_MENU), InBubble()
        End If
        Err.Clear
        mHookBusy = False
    End If
    SK_EYD_KbProc = CallNextHookEx(mHook, nCode, wParam, lParam)
End Function

' Esc, or a key that types into the text (not while the bubble itself has the focus): the flag, and the
' EYD tick at once (EydArmTick 0, Word's one OnTime slot); the tick hides the bubble. Once per hide.
Private Sub HookKey(ByVal vk As Long, ByVal ctrl As Boolean, ByVal alt As Boolean, ByVal inForm As Boolean)
    If Not mShown Or mHideDue Then Exit Sub
    If vk <> VK_ESCAPE Then
        If inForm Then Exit Sub
        If Not TypingKey(vk, ctrl, alt) Then Exit Sub
    End If
    mHideDue = True
    EydArmTick 0
End Sub

' A key that changes the text: characters, space, Backspace, Delete, Enter, Tab. Not with Ctrl or Alt
' alone (shortcuts); Ctrl+Alt is AltGr, which types. RW1-2: VK_PACKET is a character typed as Unicode (the
' touch keyboard, dictation, SendInput Unicode; IME composition comes as VK_PROCESSKEY and is not counted):
' it types whatever modifier state is reported.
Private Function TypingKey(ByVal vk As Long, ByVal ctrl As Boolean, ByVal alt As Boolean) As Boolean
    If vk = VK_PACKET Then
        TypingKey = True
        Exit Function
    End If
    If ctrl Xor alt Then Exit Function
    Select Case vk
        Case 8, 9, 13, 32, &H2E: TypingKey = True               ' Back, Tab, Enter, Space, Delete
        Case &H30 To &H39, &H41 To &H5A: TypingKey = True       ' 0-9, A-Z
        Case &H60 To &H6F: TypingKey = True                     ' numeric keypad
        Case &HBA To &HC0, &HDB To &HDF, &HE2: TypingKey = True ' punctuation (OEM keys)
    End Select
End Function

Private Function KeyIsDown(ByVal vk As Long) As Boolean
    KeyIsDown = (GetKeyState(vk) And &H8000) <> 0
End Function

Private Function InBubble() As Boolean
    If mFormHwnd = 0 Then Exit Function
    InBubble = (GetForegroundWindow() = mFormHwnd)
End Function

Private Sub LogFail(ByVal what As String)
    If mFailLogged < 20 Then
        mFailLogged = mFailLogged + 1
        WriteLog "WARN  EYD: bubble " & what & " failed (" & Err.Number & " " & Err.Description & ")"
    End If
End Sub

' ---------- right-click items (Task 30, customUI14) ----------
' src/ribbon/contextMenus14.xml gives each tested context menu (Spike 2) the same items, told apart by tag:
' fix1..fix3, ignore, kbbi, why, data. Word calls getVisible and getLabel for every item each time a menu
' opens, right after App_WindowBeforeRightClick cached the finding under the click (EydContextFinding), and
' getLabel even for a hidden item. So the callbacks only read that cache, never invalidate, never raise (an
' error in a ribbon callback opens a modal VBA dialog) and give "" / False on any failure.
' The labels are the bubble's texts from the same keys and helpers: EydSaranTexts ("Hapus" for saran ""),
' btnIgnore, lblKbbi without its link arrow; only a suggestion item adds " (SkripsiKit)" (ctx.eyd.fix).

Public Sub SK_EydCtxGetLabel(ByVal control As Object, ByRef label)
    On Error Resume Next
    label = ""
    label = EydCtxLabel(CStr(control.Tag))
End Sub

Public Sub SK_EydCtxGetVisible(ByVal control As Object, ByRef visible)
    On Error Resume Next
    visible = False
    visible = EydCtxVisible(CStr(control.Tag))
End Sub

Public Sub SK_EydCtxOnAction(ByVal control As Object)
    On Error Resume Next
    CtxAct CStr(control.Tag)
End Sub

' The cached right-click finding while the selection is still the one that click left (EydContextFinding,
' review I1) and the finding is still in the active document's model (an Apply, Abaikan or a new check
' drops it; another document is not its own), with the checker idle; else Nothing. Cheap: a few selection
' reads and two Dictionary lookups, no document text read.
Private Function CtxFinding() As Object
    Dim f As Object
    If gEydBusy Or gEydStopped Then Exit Function
    If Documents.Count = 0 Then Exit Function
    Set f = EydContextFinding()
    If f Is Nothing Then Exit Function
    If EydEntryOf(ActiveDocument, f) Is Nothing Then Exit Function
    Set CtxFinding = f
End Function

' The suggestion number of a fixN tag (0: not a fix tag).
Private Function CtxFixNo(ByVal tag As String) As Long
    If Left$(tag, 3) = "fix" And Len(tag) = 4 Then
        If Mid$(tag, 4, 1) Like "#" Then CtxFixNo = CLng(Mid$(tag, 4, 1))
    End If
End Function

' The label of item tag for the cached finding ("" without one, or for a fix number past its suggestions).
Public Function EydCtxLabel(ByVal tag As String) As String
    Dim f As Object, sar As Collection, n As Long
    Set f = CtxFinding()
    If f Is Nothing Then Exit Function
    n = CtxFixNo(tag)
    If n > 0 Then
        Set sar = EydSaranTexts(f)
        If n <= sar.Count And n <= CTX_FIXES Then EydCtxLabel = T("ctx.eyd.fix", sar(n))
        Exit Function
    End If
    Select Case tag
        Case "ignore": EydCtxLabel = T("form.frmEydBubble.btnIgnore")
        Case "kbbi": EydCtxLabel = EydLinkText(T("form.frmEydBubble.lblKbbi"))
        Case "why": EydCtxLabel = T("ctx.eyd.why")
        Case "data": EydCtxLabel = T("ribbon.bEydData.label")
    End Select
End Function

' Whether item tag shows for the cached finding: a suggestion item per suggestion, Abaikan, Mengapa and
' "Tandai sebagai kutipan data" always, the KBBI link as in the bubble (word findings only).
Public Function EydCtxVisible(ByVal tag As String) As Boolean
    Dim f As Object, n As Long, cnt As Long
    Set f = CtxFinding()
    If f Is Nothing Then Exit Function
    n = CtxFixNo(tag)
    If n > 0 Then
        cnt = EydSaranTexts(f).Count
        EydCtxVisible = (n <= cnt And n <= CTX_FIXES)
        If n = CTX_FIXES And cnt > CTX_FIXES Then NoteCtxCut f, cnt
        Exit Function
    End If
    Select Case tag
        Case "ignore", "why", "data": EydCtxVisible = True     ' data: Task 32, eyd.markData on the paragraph
        Case "kbbi": EydCtxVisible = (Len(EydFindingKbbi(f)) > 0)
    End Select
End Function

' Review M5: a finding with more suggestions than fix items (the bubble lists them all, the menu only the
' first CTX_FIXES): one WARN per session, so the cut is not silent.
Private Sub NoteCtxCut(ByVal f As Object, ByVal cnt As Long)
    If mCtxCutLogged Then Exit Sub
    mCtxCutLogged = True
    WriteLog "WARN  EYD: right-click shows " & CTX_FIXES & " of " & cnt & " suggestions (" & CStr(f("aturan")) & ")"
End Sub

' A bubble link caption without its trailing link arrow ("Lihat di KBBI " & arrow -> "Lihat di KBBI").
Public Function EydLinkText(ByVal s As String) As String
    s = Trim$(s)
    If Right$(s, 1) = ChrW(LINK_ARROW) Then s = Trim$(Left$(s, Len(s) - 1))
    EydLinkText = s
End Function

' An item was clicked: the same actions as the bubble's buttons and links; Mengapa? opens the bubble.
Private Sub CtxAct(ByVal tag As String)
    Dim f As Object, n As Long
    On Error GoTo Fail
    Set f = CtxFinding()
    If f Is Nothing Then Exit Sub
    n = CtxFixNo(tag)
    If n > 0 Then
        EydBubbleAction "apply", CStr(f("id")), n - 1
        Exit Sub
    End If
    Select Case tag
        Case "ignore": EydBubbleAction "ignore", CStr(f("id")), 0
        Case "kbbi": EydBubbleLink EydFindingKbbi(f)
        Case "why"
            EydBubbleSelectionLeft                      ' asked for: a dismissed bubble shows again
            EydShowBubble f, Selection.Range
        Case "data": SK_Run "eyd.markData"
    End Select
    Exit Sub
Fail:
    LogFail "right-click " & tag
End Sub

' ---------- findings panel (Task 31, frmEydPanel) ----------
' Spec 3.2: modeless, at the right edge of Word's window, movable. eyd.panel (a click) asks the .lex question
' first (F10), checks the active document and opens the panel (EydOpenPanel); the panel lists that document's
' model and refills whenever it changes (SK_EydInvalidateCount -> EydPanelChanged; while the checker is busy
' it waits for EydPanelSync). Its texts and actions are the bubble's: EydSaranTexts ("Hapus" for saran ""),
' EydLinkText of the bubble's link captions, EydBubbleAction and EydBubbleLink.
' Quiet mode (tests): the panel is open only logically (mPanelOpen); SK_FormProbe "eydpanel" reads what the
' form would show without showing it.

' The document the panel shows: the active one (Nothing without a document).
Public Function EydPanelDoc() As Document
    On Error Resume Next
    If Documents.Count > 0 Then Set EydPanelDoc = ActiveDocument
End Function

' The findings of doc's model in document order (the check's own order); empty without a model.
Public Function EydPanelFindings(ByVal doc As Document) As Collection
    Dim out As New Collection, m As Object, it As Variant, f As Variant
    Set EydPanelFindings = out
    If doc Is Nothing Then Exit Function
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    For Each it In m("entries")
        For Each f In it("findings")
            out.Add f
        Next f
    Next it
End Function

' True when doc has a model (it was checked in this Word session).
Public Function EydPanelChecked(ByVal doc As Document) As Boolean
    If doc Is Nothing Then Exit Function
    EydPanelChecked = Not EydModelOf(doc) Is Nothing
End Function

' A finding's text for one list row: tabs and breaks as spaces, at most QUOTE_MAX chars (the last one an
' ellipsis).
Public Function EydShortQuote(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbTab, " "), vbCr, " "), vbLf, " ")
    If Len(s) > QUOTE_MAX Then s = Left$(s, QUOTE_MAX - 1) & ChrW(ELLIPSIS)
    EydShortQuote = s
End Function

' The first suggestion as the bubble shows it ("Hapus" for a deletion); "" without one.
Public Function EydPanelSaran(ByVal f As Object) As String
    Dim c As Collection
    Set c = EydSaranTexts(f)
    If c.Count > 0 Then EydPanelSaran = c(1)
End Function

' "A aman", "B saran", "C lanjutan" (eyd.cat.<k>).
Public Function EydCategoryLabel(ByVal kategori As String) As String
    Dim s As String
    If TryT("eyd.cat." & UCase$(kategori), s) Then EydCategoryLabel = s Else EydCategoryLabel = kategori
End Function

Public Function EydKelompokOf(ByVal f As Object) As String
    If f.Exists("kelompok") Then EydKelompokOf = CStr(f("kelompok"))
End Function

' The groups of counts (kelompok -> n) in the order of spec 3.2, then any other in first-seen order.
Public Function EydPanelGroups(ByVal counts As Object) As Collection
    Dim out As New Collection, g As Variant, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For Each g In Split(GROUP_ORDER, " ")
        If counts.Exists(CStr(g)) Then
            out.Add CStr(g)
            seen(CStr(g)) = True
        End If
    Next g
    For Each g In counts.Keys
        If Not seen.Exists(CStr(g)) Then out.Add CStr(g)
    Next g
    Set EydPanelGroups = out
End Function

' P3: "Diturunkan profil kampus: AB-06 (B -> mati), ..." from ProfileLowered (its arrow, F58); "" when the
' profile lowered nothing.
Public Function EydPanelProfileText(ByVal doc As Document) As String
    Dim lw As Object, k As Variant, ids() As String, n As Long, i As Long, j As Long, tmp As String
    Dim v As String, p As Long
    If doc Is Nothing Then Exit Function
    On Error GoTo Fail
    Set lw = ProfileLowered(doc)
    If lw.Count = 0 Then Exit Function
    ReDim ids(0 To lw.Count - 1)
    For Each k In lw.Keys
        ids(n) = CStr(k)
        n = n + 1
    Next k
    For i = 1 To n - 1                                  ' a few ids: insertion sort
        tmp = ids(i)
        j = i - 1
        Do While j >= 0
            If ids(j) <= tmp Then Exit Do
            ids(j + 1) = ids(j)
            j = j - 1
        Loop
        ids(j + 1) = tmp
    Next i
    For i = 0 To n - 1
        v = CStr(lw(ids(i)))
        p = InStr(v, ChrW(ARROW))
        If p > 0 Then
            If Mid$(v, p + 1) = "off" Then v = Left$(v, p) & T("eyd.cat.off")
        End If
        ids(i) = ids(i) & " (" & v & ")"
    Next i
    EydPanelProfileText = T("eyd.panel.profile", Join(ids, ", "))
    Exit Function
Fail:
    PanelLog "profile"
    EydPanelProfileText = ""
End Function

' The global "Periksa saat mengetik" toggle (eyd.live): chkLiveDoc is disabled while it is off.
Public Function EydLiveGlobalOn() As Boolean
    Dim v As Variant
    v = EydSetting("live")
    If VarType(v) = vbBoolean Then EydLiveGlobalOn = v
End Function

' eyd.panel, after its check (modEyd RunCheckAction, whose SK_EydInvalidateCount already refilled an open
' panel in its list mode): opens the panel, or brings the open one up to date (and out of its confirm mode).
' The list gets the focus (review I1: never cboGroup, whose drop-down branch in modWheel takes the wheel).
Public Sub EydOpenPanel()
    mPanelOpen = True
    If SK_IsQuiet() Then
        mPanelDirty = False
        Exit Sub
    End If
    On Error GoTo Fail
    If mPanelLoaded Then
        If frmEydPanel.InConfirm() Or mPanelDirty Then frmEydPanel.Refill
    Else
        Load frmEydPanel                                ' UserForm_Initialize fills it
        mPanelLoaded = True
        PlacePanel frmEydPanel
    End If
    If Not frmEydPanel.Visible Then frmEydPanel.Show vbModeless
    frmEydPanel.FocusList True                          ' the open action is the user's
    Exit Sub
Fail:
    PanelLog "open"
End Sub

' Tutup, EydShutdown: the panel closes (unloaded; the next open places it again).
Public Sub EydClosePanel()
    mPanelOpen = False
    mPanelDirty = False
    On Error Resume Next
    If mPanelLoaded Then Unload frmEydPanel             ' QueryClose -> EydPanelClosed
    mPanelLoaded = False
End Sub

' From frmEydPanel's QueryClose (Tutup, X, Unload): the open panel is gone. A probe's instance (in quiet
' mode none is loaded as the open panel) changes nothing.
Public Sub EydPanelClosed()
    If Not mPanelLoaded Then Exit Sub
    mPanelLoaded = False
    mPanelOpen = False
    mPanelDirty = False
End Sub

' The form hooks (SK_FormSmokeTest, SK_FormProbe) load the shared form instance: an open panel goes first.
Public Sub EydUnloadPanel()
    If mPanelLoaded Then EydClosePanel
End Sub

Public Function EydPanelOpen() As Boolean
    EydPanelOpen = mPanelOpen
End Function

' Fix round 2: True when frm (the panel) is the foreground window; never in quiet mode (nothing is shown).
Public Function EydPanelIsForeground(ByVal frm As Object) As Boolean
#If VBA7 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
    On Error GoTo Quit
    If SK_IsQuiet() Then Exit Function
    If Not frm.Visible Then Exit Function
    h = PanelHwnd(frm)
    If h = 0 Then Exit Function
    EydPanelIsForeground = (GetForegroundWindow() = h)
Quit:
End Function

' The ThunderDFrame window of frm (the panel) of this process; 0 when it does not exist (modTheme and
' modWheel look their forms up the same way).
#If VBA7 Then
Private Function PanelHwnd(ByVal frm As Object) As LongPtr
    Dim h As LongPtr
#Else
Private Function PanelHwnd(ByVal frm As Object) As Long
    Dim h As Long
#End If
    Dim cap As String
    On Error GoTo Quit
    cap = frm.Caption
    h = FindWindowExW(0, 0, StrPtr("ThunderDFrame"), StrPtr(cap))
    Do While h <> 0
        If OwnWindow(h) Then Exit Do
        h = FindWindowExW(0, h, StrPtr("ThunderDFrame"), StrPtr(cap))
    Loop
    PanelHwnd = h
Quit:
End Function

' The panel is resizable: a WS_THICKFRAME on its window, nothing else (no hook, no subclass, no timer -
' the 64-bit VBE7 crash comes from callbacks, and none is added). Called from frmEydPanel's
' UserForm_Activate, once the window exists; Word then sends the form UserForm_Resize while the user
' drags the frame. Logged when it fails (PanelLog); SK_EYD_PanelFrameInfo shows the result.
Public Sub EydPanelResizable(ByVal frm As Object)
#If VBA7 Then
    Dim h As LongPtr, st As LongPtr
#Else
    Dim h As Long, st As Long
#End If
    On Error GoTo Quit
    If SK_IsQuiet() Then Exit Sub
    h = PanelHwnd(frm)
    If h = 0 Then Exit Sub
    st = GetWindowLongPtrW(h, GWL_STYLE)
    SetWindowLongPtrW h, GWL_STYLE, st Or WS_THICKFRAME
    SetWindowPos h, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_FRAMECHANGED
    Exit Sub
Quit:
    PanelLog "resizable"
End Sub

' Diagnostics: the open panel's window and style as VBA sees them ("hwnd|style hex|thick 0/1").
Public Function SK_EYD_PanelFrameInfo() As String
#If VBA7 Then
    Dim h As LongPtr, st As LongPtr
#Else
    Dim h As Long, st As Long
#End If
    On Error GoTo Fail
    If Not mPanelLoaded Then Exit Function
    h = PanelHwnd(frmEydPanel)
    If h <> 0 Then st = GetWindowLongPtrW(h, GWL_STYLE)
    SK_EYD_PanelFrameInfo = CStr(h) & "|" & Hex$(st) & "|" & IIf((st And WS_THICKFRAME) <> 0, 1, 0)
    Exit Function
Fail:
    SK_EYD_PanelFrameInfo = "err " & Err.Number & " " & Err.Description
End Function

' True when frmEydPanel is loaded as the open panel (not in quiet mode).
Public Function EydPanelIsLoaded() As Boolean
    EydPanelIsLoaded = mPanelLoaded
End Function

' frmEydPanel.Refill: whatever was pending is now shown (review minor).
Public Sub EydPanelFilled()
    mPanelDirty = False
End Sub

' The model changed (SK_EydInvalidateCount: a check, a live tick, Apply, Abaikan, a drop, another document):
' the open panel refills at once, or at the next EydPanelSync while the checker is busy (R3).
Public Sub EydPanelChanged()
    If Not mPanelOpen Then Exit Sub
    mPanelDirty = True
    EydPanelSync
End Sub

' A pending refill of the open panel, once the checker is idle (frmEydPanel.SyncFromModel). The confirm mode
' keeps the list shown until Terapkan or Batal (Terapkan checks it is still the current one, review C1),
' unless another document became active: then the list mode of that document, with a note.
Public Sub EydPanelSync()
    If Not mPanelDirty Or Not mPanelLoaded Or gEydBusy Then Exit Sub
    On Error GoTo Fail
    mPanelDirty = False
    frmEydPanel.SyncFromModel
    Exit Sub
Fail:
    PanelLog "refresh"
End Sub

' Task 25 M8: after "Hapus tanda abaikan" the open panel must not list a stale model, so the document is
' checked again (findings in the unmarked text come back) and the panel refills.
Public Sub EydPanelRecheck(ByVal doc As Document)
    If Not mPanelOpen Or doc Is Nothing Then Exit Sub
    If EydCheckDocument(doc) Is Nothing Then Exit Sub
    SK_EydInvalidateCount                               ' the ribbon count, and the panel (EydPanelChanged)
End Sub

' A row click: the finding's text is selected (Word scrolls to it) and the bubble shows it. False when the
' finding is gone or its text changed (EydResolve drops it; the list then follows the model).
Public Function EydPanelSelect(ByVal id As String) As Boolean
    Dim f As Object, doc As Document, r As Range
    On Error GoTo Fail
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    Set doc = EydDocOf(f)
    If doc Is Nothing Then Exit Function
    Set r = EydResolve(doc, f)
    If r Is Nothing Then Exit Function
    r.Select
    On Error Resume Next
    ActiveWindow.ScrollIntoView Selection.Range, True
    On Error GoTo Fail
    EydBubbleSelectionLeft                              ' asked for: a dismissed bubble shows again
    EydShowBubble f, Selection.Range
    EydPanelSelect = True
    Exit Function
Fail:
    PanelLog "row"
End Function

' A row button: the bubble's own actions and links; the rule and kamus saya actions of Task 24.
Public Sub EydPanelAct(ByVal what As String, ByVal id As String)
    Dim f As Object
    If EydIsHintId(id) Then                             ' Task 32: the hint row's one button
        If what = "data" Then EydPanelHintMark id
        Exit Sub
    End If
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Sub
    On Error GoTo Fail
    Select Case what
        Case "apply", "ignore", "ignoreAll": EydBubbleAction what, id, 0
        Case "kbbi": EydBubbleLink EydFindingKbbi(f)
        Case "rule": EydBubbleLink EydFindingEydUrl(f)
        Case "disable"
            EydHideBubble
            SK_EYD_DisableRule CStr(f("aturan"))
        Case "dict"
            EydHideBubble
            SK_EYD_AddToDict id
    End Select
    Exit Sub
Fail:
    PanelLog "button " & what
End Sub

' Task 32: the hint row's button "Tandai sebagai kutipan data"; False when the hint is gone or stale (nothing
' marked). Review: its own error handler (a form event calls it).
Public Function EydPanelHintMark(ByVal id As String) As Boolean
    On Error GoTo Fail
    EydPanelHintMark = EydMarkHint(EydPanelDoc(), EydHintEntry(id))
    Exit Function
Fail:
    PanelLog "hint button"
End Function

' frm (a modeless panel) at the right edge of Word's window, below the ribbon (before the first Show; the
' user may move it).
Public Sub PlacePanel(ByVal frm As Object)
    Dim wrc As RECT, dpi As Long, how As String, l As Double, t As Double, lo As Double, hi As Double
#If VBA7 Then
    Dim main As LongPtr
#Else
    Dim main As Long
#End If
    On Error Resume Next
    main = MainHwnd()
    If main = 0 Then Exit Sub
    If GetWindowRect(main, wrc) = 0 Then Exit Sub
    dpi = WindowDpi(main, how)
    lo = EydPxToPt(wrc.Top, dpi)
    hi = EydPxToPt(wrc.Bottom, dpi)
    l = EydPxToPt(wrc.Right, dpi) - frm.Width - 24
    If l < EydPxToPt(wrc.Left, dpi) Then l = EydPxToPt(wrc.Left, dpi)
    t = lo + 160
    If t + frm.Height > hi - 24 Then t = hi - frm.Height - 24
    If t < lo Then t = lo
    frm.Left = l
    frm.Top = t
End Sub

Private Sub PanelLog(ByVal what As String)
    If mFailLogged < 20 Then
        mFailLogged = mFailLogged + 1
        WriteLog "WARN  EYD: panel " & what & " failed (" & Err.Number & " " & Err.Description & ")"
    End If
End Sub

Public Function SK_EYD_PanelOpen() As Boolean
    SK_EYD_PanelOpen = mPanelOpen
End Function

Public Function SK_EYD_PanelLoaded() As Boolean
    SK_EYD_PanelLoaded = mPanelLoaded
End Function

' ---------- data quotes (Task 32, spec 10.15) ----------
' eyd.markData (ribbon bEydData, right-click ctxEydData, the hint's button in the bubble and the panel) opens
' frmEydQuote ("Miringkan", "Beri tanda petik", both unticked); Tandai runs SK_EYD_MarkData (modEydLex). A
' paragraph that DataHint (modEyd) marks shows one hint instead of its findings: in the panel one row
' "Sepertinya ini kutipan data", in the bubble the same text, each with the button "Tandai sebagai kutipan
' data", which selects the paragraph's text and runs eyd.markData. Quiet mode (tests): no form, both
' ticks off.

' eyd.markData (modEyd EydRunAction; SK_Run's PreCheck already refused a protected or read-only document).
Public Sub EydMarkDataAction()
    Dim st As Long
    If Documents.Count = 0 Then Exit Sub
    st = Selection.StoryType
    If st <> wdMainTextStory And st <> wdFootnotesStory And st <> wdEndnotesStory Then
        Notify T("msg.doc.notBody")
        Exit Sub
    End If
    If SK_IsQuiet() Then
        mQuoteResult = SK_EYD_MarkData(False, False)
        Exit Sub
    End If
    EydHideBubble
    frmEydQuote.Show                                    ' modal; Tandai calls EydQuoteMark
End Sub

' frmEydQuote's Tandai: the ticks as the user left them.
Public Function EydQuoteMark(ByVal italic As Boolean, ByVal quotes As Boolean) As Boolean
    mQuoteResult = SK_EYD_MarkData(italic, quotes)
    EydQuoteMark = mQuoteResult
End Function

Public Function EydQuoteResult() As Boolean
    EydQuoteResult = mQuoteResult
End Function

' The hint's button: the text of entry it (without its paragraph mark) is selected, then eyd.markData runs.
' Review I1: only while the entry still describes its paragraph (EydEntryFresh); a stale one (text changed
' since the check) changes nothing and gives False.
Public Function EydMarkHint(ByVal doc As Document, ByVal it As Object) As Boolean
    Dim r As Range
    If Not HintRange(doc, it, r) Then Exit Function
    r.Select
    SK_Run "eyd.markData"
    EydMarkHint = True
End Function

' The range of the text of hinted entry it (without its paragraph mark), only while it is fresh.
Private Function HintRange(ByVal doc As Document, ByVal it As Object, ByRef r As Range) As Boolean
    Dim b As Long
    If doc Is Nothing Or it Is Nothing Then Exit Function
    If Not DataHint(it) Then Exit Function
    If Not EydEntryFresh(doc, it) Then Exit Function
    b = CLng(it("end")) - 1
    If b <= CLng(it("start")) Then b = CLng(it("end"))
    Set r = EydStoryRange(doc, CStr(it("story")), CLng(it("start")), b)
    HintRange = Not r Is Nothing
End Function

' The bubble's hint button for finding id: its paragraph (a stale one: msg.eyd.hintStale, nothing marked).
Public Sub EydMarkHintOf(ByVal id As String)
    Dim f As Object, doc As Document
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Sub
    Set doc = EydDocOf(f)
    If doc Is Nothing Then Exit Sub
    If Not EydMarkHint(doc, EydEntryOf(doc, f)) Then Notify T("msg.eyd.hintStale")
End Sub

' The panel's rows of doc in document order: per model entry either one hint item (DataHint) or its findings.
' A hint item is a Dictionary {hint: True, id: "hint:<story>|<start>", teks: the paragraph text, kelompok "",
' kategori ""}; an entry with no finding still gives its hint (LX-R hidden by defaultOff, P7).
Public Function EydPanelRows(ByVal doc As Document) As Collection
    Dim out As New Collection, m As Object, it As Variant, f As Variant, h As Object
    Set EydPanelRows = out
    If doc Is Nothing Then Exit Function
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    For Each it In m("entries")
        If DataHint(it) Then
            Set h = CreateObject("Scripting.Dictionary")
            h("hint") = True
            h("id") = HINT_ID & CStr(it("story")) & "|" & CStr(it("start"))
            h("teks") = CStr(it("text"))
            h("kelompok") = ""
            h("kategori") = ""
            out.Add h
        Else
            For Each f In it("findings")
                out.Add f
            Next f
        End If
    Next it
End Function

Public Function EydIsHintRow(ByVal row As Object) As Boolean
    If row Is Nothing Then Exit Function
    If row.Exists("hint") Then EydIsHintRow = CBool(row("hint"))
End Function

Public Function EydIsHintId(ByVal id As String) As Boolean
    EydIsHintId = (Left$(id, Len(HINT_ID)) = HINT_ID)
End Function

' The model entry of a hint row id of the active document, or Nothing.
Public Function EydHintEntry(ByVal id As String) As Object
    Dim p As Long, rest As String
    If Not EydIsHintId(id) Or EydPanelDoc() Is Nothing Then Exit Function
    rest = Mid$(id, Len(HINT_ID) + 1)
    p = InStr(rest, "|")
    If p <= 1 Then Exit Function
    Set EydHintEntry = EydEntryAt(EydPanelDoc(), Left$(rest, p - 1), CLng(Mid$(rest, p + 1)))
End Function

' A hint row click: the paragraph's text is selected (Word scrolls to it); no bubble. False when the entry
' is gone, no longer hinted, or stale (review I1: its text changed since the check; nothing is selected).
Public Function EydPanelSelectHint(ByVal id As String) As Boolean
    Dim it As Object, r As Range
    On Error GoTo Fail
    Set it = EydHintEntry(id)
    If Not HintRange(EydPanelDoc(), it, r) Then Exit Function
    EydHideBubble
    r.Select
    On Error Resume Next
    ActiveWindow.ScrollIntoView Selection.Range, True
    EydPanelSelectHint = True
    Exit Function
Fail:
    PanelLog "hint row"
End Function

' ---------- test hooks ----------

' The tags of one context menu in contextMenus14.xml order.
Private Function CtxTags() As Variant
    CtxTags = Array("fix1", "fix2", "fix3", "ignore", "kbbi", "why", "data")
End Function

' App_WindowBeforeRightClick's work at the selection (no real right-click needed).
Public Sub SK_EYD_FireRightClick()
    EydOnRightClick Selection
End Sub

' The labels of the visible items for the cached finding, in menu order, through the real callbacks
' ("" when none shows).
Public Function SK_EYD_CtxProbe() As String
    Dim tg As Variant, s As String, v As String
    For Each tg In CtxTags()
        v = SK_EYD_CtxItem(CStr(tg))
        If Left$(v, 2) = "1|" Then
            If Len(s) > 0 Then s = s & "|"
            s = s & Mid$(v, 3)
        End If
    Next tg
    SK_EYD_CtxProbe = s
End Function

' "<visible 1/0>|<label>" of one item through the real callbacks (a stand-in control).
Public Function SK_EYD_CtxItem(ByVal tag As String) As String
    Dim c As New clsRibbonCtl, vis As Variant, lb As Variant
    c.Id = "ctxEyd_" & tag
    c.Tag = tag
    vis = True
    lb = "?"
    SK_EydCtxGetVisible c, vis
    SK_EydCtxGetLabel c, lb
    If CBool(vis) Then SK_EYD_CtxItem = "1|" & CStr(lb) Else SK_EYD_CtxItem = "0|" & CStr(lb)
End Function

' A click on one item through the real callback.
Public Sub SK_EYD_CtxClick(ByVal tag As String)
    Dim c As New clsRibbonCtl
    c.Id = "ctxEyd_" & tag
    c.Tag = tag
    SK_EydCtxOnAction c
End Sub

' Test mode (SK_SetTestMode): fakes off, no bubble, no hook.
Public Sub EydBubbleTestReset()
    mNoGetDpi = False
    mFakeLogPx = 0
    mGoneId = ""
    EydHideBubble
    mPanelOpen = mPanelLoaded                           ' Task 31: no panel left open by another test
    mPanelDirty = False
End Sub

' EydShowBubble for model finding id at the selection; True when the bubble then shows it.
Public Function SK_EYD_ShowBubbleFor(ByVal id As String) As Boolean
    Dim f As Object
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    EydShowBubble f, Selection.Range
    SK_EYD_ShowBubbleFor = (mShown And mShownId = id)
End Function

' JSON of the finding the bubble would show at the selection ("null": none). Shows nothing.
Public Function SK_EYD_BubbleProbe() As String
    Dim f As Object
    If Documents.Count > 0 Then Set f = BubbleFindingAt(ActiveDocument, Selection.Range)
    If f Is Nothing Then SK_EYD_BubbleProbe = "null" Else SK_EYD_BubbleProbe = JsonConverter.ConvertToJson(f)
End Function

' The hook callback's work for Esc / for a key (no real key needed).
Public Sub SK_EYD_FakeEsc()
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    HookKey VK_ESCAPE, False, False, False
End Sub

Public Sub SK_EYD_FakeKey(ByVal vk As Long, Optional ByVal ctrl As Boolean = False, Optional ByVal alt As Boolean = False)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    HookKey vk, ctrl, alt, False
End Sub

Public Function SK_EYD_PxToPt(ByVal px As Double, ByVal dpi As Long) As Double
    SK_EYD_PxToPt = EydPxToPt(px, dpi)
End Function

' noGetDpi: act as if GetDpiForWindow did not exist; logPixels > 0: the LOGPIXELSX value.
Public Sub SK_EYD_SetFakeDpi(ByVal noGetDpi As Boolean, ByVal logPixels As Long)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mNoGetDpi = noGetDpi
    mFakeLogPx = logPixels
End Sub

' "<how>|<dpi>" for Word's main window.
Public Function SK_EYD_DpiProbe() As String
    Dim how As String, dpi As Long
    dpi = WindowDpi(MainHwnd(), how)
    SK_EYD_DpiProbe = how & "|" & dpi
End Function
