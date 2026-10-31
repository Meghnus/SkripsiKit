Attribute VB_Name = "modEydKeys"
Option Explicit

' Task 29 (P11, Spike 1): the Periksa EYD shortcut. No EYD key is hard-coded. At every BindProfile the key
' is picked from profiles/keys/eyd-shortcut.json ("candidates", in order; a user copy in
' <home>\profiles\keys\ wins) by a free-key check on this PC, after the profile's own bindings, in the same
' CustomizationContext (the add-in template, never Normal.dotm). EydBindShortcut, in this order:
'   1. eyd.shortcut = "-": no EYD key;
'   2. eyd.shortcut set by the user (frmEydKey): bound when usable here, else WARN and on to 3;
'   3. eyd.shortcutChosen (the earlier automatic pick) when still usable: stable across sessions;
'   4. the first usable candidate, stored in eyd.shortcutChosen; none usable: no key, WARN.
' EydKeyUsable: the keys parse; they match no "avoid" pattern (VBA Like; the P11 patterns below always
' apply, also when a user file drops them); they are not a key of the profile or TOGGLE_KEYS; FindKey shows
' no command on them (native or Normal.dotm); and a Ctrl+Alt key types no character (AltGr) on any
' installed keyboard layout (IsAltGrChar, ToUnicodeEx as in Spike 1). The ribbon and the right-click menu
' stay the main way in; the shortcut is optional.

#If VBA7 Then
Private Declare PtrSafe Function GetKeyboardLayoutList Lib "user32" (ByVal nBuff As Long, ByRef lpList As LongPtr) As Long
Private Declare PtrSafe Function GetKeyboardLayoutCount Lib "user32" Alias "GetKeyboardLayoutList" ( _
    ByVal nBuff As Long, ByVal lpList As LongPtr) As Long
Private Declare PtrSafe Function MapVirtualKeyExW Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long, _
    ByVal dwhkl As LongPtr) As Long
Private Declare PtrSafe Function ToUnicodeEx Lib "user32" (ByVal wVirtKey As Long, ByVal wScanCode As Long, _
    ByRef lpKeyState As Byte, ByVal pwszBuff As LongPtr, ByVal cchBuff As Long, ByVal wFlags As Long, _
    ByVal dwhkl As LongPtr) As Long
#Else
Private Declare Function GetKeyboardLayoutList Lib "user32" (ByVal nBuff As Long, ByRef lpList As Long) As Long
Private Declare Function GetKeyboardLayoutCount Lib "user32" Alias "GetKeyboardLayoutList" ( _
    ByVal nBuff As Long, ByVal lpList As Long) As Long
Private Declare Function MapVirtualKeyExW Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long, _
    ByVal dwhkl As Long) As Long
Private Declare Function ToUnicodeEx Lib "user32" (ByVal wVirtKey As Long, ByVal wScanCode As Long, _
    ByRef lpKeyState As Byte, ByVal pwszBuff As Long, ByVal cchBuff As Long, ByVal wFlags As Long, _
    ByVal dwhkl As Long) As Long
#End If

Private Const EYD_ACTION As String = "eyd.check"
Private Const P11_AVOID As String = "Alt+Shift+*|Ctrl+Alt+Shift+*|Ctrl+Alt+E"
Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12

Private mBound As String           ' the EYD key bound now, canonical ("" = none)
Private mFakeAltGr As String       ' test: letters / digits treated as AltGr ("" = the real check)
Private mFakeNative As String      ' test: "keys|keys" treated as taken by a native or Normal.dotm command
Private mSeen As Object            ' test: canonical keys -> FindKey command seen by the last EydBindShortcut
Private mFakeRefuse As String      ' test: "keys|keys" Word refuses to bind (as err 5346)

' ---------- binding ----------

' Runs inside BindProfile, after ClearBindings and the profile's own bindings, in the same context.
' Returns the bound keys or "". Never raises: a failure only costs the EYD key (logged).
' Review fixes: a key Word refuses to bind (err 5346) moves on to the next usable key (M3); the automatic
' pick is saved only after it is bound, and a failed save (read-only or locked settings.json) costs only
' the save (I1); while settings.json was damaged it is not saved at all (M7).
Public Function EydBindShortcut(ByVal profileId As String) As String
    Dim user As String, chosen As String, k As String, refused As Object
    On Error GoTo Fail
    mBound = ""
    Set mSeen = CreateObject("Scripting.Dictionary")
    Set refused = CreateObject("Scripting.Dictionary")
    user = Trim$(CStr(EydSetting("shortcut")))
    If user = "-" Then Exit Function
    If Len(user) > 0 Then
        If EydKeyUsable(user, profileId) Then
            If TryBind(CanonKeys(user), refused) Then GoTo Done
        Else
            WriteLog "WARN EYD shortcut: " & user & " not usable here (" & EydKeyProblem(user, profileId) & _
                     "), using the automatic pick"
        End If
    End If
    chosen = CanonKeys(Trim$(CStr(EydSetting("shortcutChosen"))))
    If Len(chosen) > 0 Then
        If Not refused.Exists(chosen) Then
            If EydKeyUsable(chosen, profileId) Then
                If TryBind(chosen, refused) Then GoTo Done
            End If
        End If
    End If
    Do
        k = FirstUsable(profileId, refused)
        If Len(k) = 0 Then
            WriteLog "WARN EYD shortcut: no free candidate, no key bound (the ribbon and the right-click menu still work)"
            GoTo Done
        End If
    Loop Until TryBind(k, refused)
    If k <> chosen Then SavePick k
Done:
    EydBindShortcut = mBound
    Exit Function
Fail:
    WriteLog "WARN EYD shortcut: bind failed err=" & Err.Number & " " & Err.Description
    mBound = ""
    EydBindShortcut = ""
End Function

' BindToggleOnly (add-in switched off): no EYD key.
Public Sub EydForgetBound()
    mBound = ""
End Sub

Public Function EydBoundKey() As String
    EydBoundKey = mBound
End Function

' The first usable candidate Word has not refused in this bind.
Private Function FirstUsable(ByVal profileId As String, ByVal refused As Object) As String
    Dim cfg As Object, c As Variant
    Set cfg = ShortcutConfig()
    If cfg Is Nothing Then Exit Function
    If Not cfg.Exists("candidates") Then Exit Function
    For Each c In cfg("candidates")
        If Not refused.Exists(CanonKeys(CStr(c))) Then
            If EydKeyUsable(CStr(c), profileId) Then
                FirstUsable = CanonKeys(CStr(c))
                Exit Function
            End If
        End If
    Next c
End Function

' Binds k to eyd.check; a key Word refuses (AddBinding logs it) goes into refused (review M3).
Private Function TryBind(ByVal k As String, ByVal refused As Object) As Boolean
    Dim ok As Boolean
    If InStr(1, "|" & mFakeRefuse & "|", "|" & k & "|", vbTextCompare) > 0 Then
        WriteLog "WARN key bind failed action=" & EYD_ACTION & " keys=" & k & " (test refusal)"
    Else
        ok = AddBinding(EYD_ACTION, ParseKeyCode(k))
    End If
    If ok Then
        mBound = k
        TryBind = True
    Else
        refused(k) = True
    End If
End Function

' Review I1 / M7: the automatic pick is kept for the next start; a failed save is only logged.
Private Sub SavePick(ByVal k As String)
    If SettingsLoadedBroken() Then
        WriteLog "WARN EYD shortcut: pick " & k & " not saved (settings.json damaged, defaults in use)"
        Exit Sub
    End If
    On Error Resume Next
    SetEydSetting "shortcutChosen", k
    If Err.Number <> 0 Then WriteLog "WARN EYD shortcut: pick " & k & " not saved err=" & Err.Number & " " & Err.Description
End Sub

Private Function ShortcutConfig() As Object
    On Error Resume Next
    Set ShortcutConfig = LoadJsonResource("keys/eyd-shortcut")
End Function

' ---------- the free-key check ----------

Public Function EydKeyUsable(ByVal keys As String, ByVal profileId As String) As Boolean
    EydKeyUsable = (Len(EydKeyProblem(keys, profileId)) = 0)
End Function

' Why keys cannot be the EYD key here, "" when they can: parse, avoid, toggle, profile, taken <cmd>, altgr.
Private Function EydKeyProblem(ByVal keys As String, ByVal profileId As String) As String
    Dim code As Long, nm As String, cmd As String, prof As Object, b As Variant, k As Long
    code = ParseKeyCode(keys)
    If code > 0 Then nm = KeyName(code)
    If Len(nm) = 0 Then EydKeyProblem = "parse": Exit Function
    If Avoided(nm) Then EydKeyProblem = "avoid": Exit Function
    If code = ParseKeyCode(TOGGLE_KEYS) Then EydKeyProblem = "toggle": Exit Function
    Set prof = KeysProfile(profileId)
    If Not prof Is Nothing Then
        For Each b In prof("bindings")
            If ParseKeyCode(CStr(b("keys"))) = code Then EydKeyProblem = "profile": Exit Function
        Next b
    End If
    cmd = NativeCommand(nm, code)
    If Len(cmd) > 0 Then EydKeyProblem = "taken " & cmd: Exit Function
    If (code And wdKeyControl) <> 0 And (code And wdKeyAlt) <> 0 Then
        k = code Mod 256
        If Not ((k >= 112 And k <= 135) Or k = 37 Or k = 39) Then        ' F-keys and arrows type nothing
            If IsAltGrChar(k, (code And wdKeyShift) <> 0) Then EydKeyProblem = "altgr": Exit Function
        End If
    End If
End Function

Private Function Avoided(ByVal nm As String) As Boolean
    Dim p As Variant, cfg As Object
    For Each p In Split(P11_AVOID, "|")
        If UCase$(nm) Like UCase$(CStr(p)) Then Avoided = True: Exit Function
    Next p
    Set cfg = ShortcutConfig()
    If cfg Is Nothing Then Exit Function
    If Not cfg.Exists("avoid") Then Exit Function
    For Each p In cfg("avoid")
        If UCase$(nm) Like UCase$(CStr(p)) Then Avoided = True: Exit Function
    Next p
End Function

' The command Word runs on the key now (FindKey: native commands and Normal.dotm). Our own eyd.check key
' counts as free: frmEydKey asks while it is bound. A FindKey error counts as taken.
Private Function NativeCommand(ByVal nm As String, ByVal code As Long) As String
    Dim cmd As String, stub As String
    If InStr(1, "|" & mFakeNative & "|", "|" & nm & "|", vbTextCompare) > 0 Then
        cmd = "(fake native)"
    Else
        On Error Resume Next
        cmd = FindKey(code).Command
        If Err.Number <> 0 Then cmd = "(FindKey err " & Err.Number & ")"
        On Error GoTo 0
        stub = StubName(EYD_ACTION)
        If Len(cmd) >= Len(stub) Then
            If StrComp(Right$(cmd, Len(stub)), stub, vbTextCompare) = 0 Then cmd = ""
        End If
    End If
    If Not mSeen Is Nothing Then mSeen(nm) = cmd
    NativeCommand = cmd
End Function

' Ctrl+Alt+<vk> (with Shift when asked) types a character or starts a dead key on an installed keyboard
' layout: that key is AltGr there and must not be a shortcut (Spike 1: US-International, German, Polish;
' Czech and Hungarian use AltGr+B/W/Q/X). A dead key is flushed with a second call. Unknown -> True.
Public Function IsAltGrChar(ByVal vk As Long, Optional ByVal withShift As Boolean = False) As Boolean
    Dim n As Long, i As Long, r As Long, scan As Long, buf As String
    Dim state(0 To 255) As Byte
#If VBA7 Then
    Dim hkls() As LongPtr
#Else
    Dim hkls() As Long
#End If
    If Len(mFakeAltGr) > 0 Then
        If vk >= 32 And vk < 127 Then IsAltGrChar = (InStr(1, mFakeAltGr, Chr$(vk), vbTextCompare) > 0)
        Exit Function
    End If
    On Error GoTo Fail
    n = GetKeyboardLayoutCount(0, 0)
    If n <= 0 Then Exit Function
    ReDim hkls(0 To n - 1)
    n = GetKeyboardLayoutList(n, hkls(0))
    state(VK_CONTROL) = &H80
    state(VK_MENU) = &H80
    If withShift Then state(VK_SHIFT) = &H80
    For i = 0 To n - 1
        scan = MapVirtualKeyExW(vk, 0, hkls(i))
        buf = String$(8, vbNullChar)
        r = ToUnicodeEx(vk, scan, state(0), StrPtr(buf), 8, 0, hkls(i))
        If r < 0 Then
            buf = String$(8, vbNullChar)
            ToUnicodeEx vk, scan, state(0), StrPtr(buf), 8, 0, hkls(i)
        End If
        If r <> 0 Then
            IsAltGrChar = True
            Exit Function
        End If
    Next i
    Exit Function
Fail:
    WriteLog "WARN EYD shortcut: AltGr check failed err=" & Err.Number & " " & Err.Description
    IsAltGrChar = True
End Function

' "Ctrl+Alt+Shift+<key>" for a Word key code (the inverse of ParseKeyCode); "" for an unknown key part.
Public Function KeyName(ByVal code As Long) As String
    Dim k As Long, s As String, kn As String
    If code <= 0 Then Exit Function
    k = code Mod 256
    Select Case k
        Case 48 To 57, 65 To 90: kn = Chr$(k)
        Case 112 To 135: kn = "F" & CStr(k - 111)
        Case 191: kn = "/"
        Case 219: kn = "["
        Case 221: kn = "]"
        Case 37: kn = "Left"
        Case 39: kn = "Right"
        Case Else: Exit Function
    End Select
    If (code And wdKeyControl) <> 0 Then s = s & "Ctrl+"
    If (code And wdKeyAlt) <> 0 Then s = s & "Alt+"
    If (code And wdKeyShift) <> 0 Then s = s & "Shift+"
    KeyName = s & kn
End Function

Private Function CanonKeys(ByVal keys As String) As String
    CanonKeys = KeyName(ParseKeyCode(keys))
End Function

' ---------- eyd.shortcut (frmEydKey) ----------

' The keys frmEydKey offers: the usable candidates for the active profile, in order, plus the bound key
' when it is not one of them (a hand-edited eyd.shortcut). The form adds "(tanpa shortcut)".
Public Function EydKeyChoices() As Collection
    Dim cfg As Object, c As Variant, prof As String, seen As Object, k As String
    Set EydKeyChoices = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    prof = CStr(SK_GetSetting("keysProfile"))
    Set cfg = ShortcutConfig()
    If Not cfg Is Nothing Then
        If cfg.Exists("candidates") Then
            For Each c In cfg("candidates")
                k = CanonKeys(CStr(c))
                If Len(k) > 0 And Not seen.Exists(k) Then
                    If EydKeyUsable(k, prof) Then
                        EydKeyChoices.Add k
                        seen(k) = True
                    End If
                End If
            Next c
        End If
    End If
    If Len(mBound) > 0 And Not seen.Exists(mBound) Then EydKeyChoices.Add mBound
End Function

' eyd.shortcut: the form; quiet mode (tests) says the current key and the choices instead.
Public Sub EydShortcutAction()
    Dim c As Variant, s As String, cur As String
    If SK_IsQuiet() Then
        For Each c In EydKeyChoices()
            If Len(s) > 0 Then s = s & ", "
            s = s & CStr(c)
        Next c
        cur = mBound
        If Len(cur) = 0 Then cur = T("msg.shortcuts.noKey")
        If Len(s) = 0 Then s = T("msg.shortcuts.noKey")
        Notify T("msg.eyd.keyQuiet", cur, s)
    Else
        frmEydKey.Show
    End If
End Sub

' Simpan in frmEydKey: stores eyd.shortcut (keys, or "-" for none) and binds the active profile again
' (only while the add-in is on; off, the choice applies when it is switched on). Returns the bound keys.
Public Function EydSaveShortcut(ByVal keys As String, Optional ByVal tell As Boolean = True) As String
    Dim v As String, isOn As Boolean
    v = Trim$(keys)
    If v <> "-" And Len(v) > 0 Then
        If Len(CanonKeys(v)) > 0 Then v = CanonKeys(v)
    End If
    SetEydSetting "shortcut", v
    isOn = CBool(SK_GetSetting("enabled"))
    If isOn Then BindProfile CStr(SK_GetSetting("keysProfile"))
    SK_InvalidateRibbon
    If tell Then
        If Not isOn And v <> "-" Then                    ' review M2: off, the key waits for the switch-on
            Notify T("msg.eyd.keyLater", v)
        ElseIf Len(mBound) > 0 Then
            Notify T("msg.eyd.keySaved", mBound)
        Else
            Notify T("msg.eyd.keyNone")
        End If
    End If
    EydSaveShortcut = mBound
End Function

' ---------- test hooks ----------

' SK_SetTestMode (before every test): the fakes go back to the real checks. The bound key stays.
Public Sub EydKeysTestReset()
    mFakeAltGr = ""
    mFakeNative = ""
    mFakeRefuse = ""
End Sub

Public Sub SK_EYD_SetFakeRefuse(ByVal keysList As String)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeRefuse = keysList
End Sub

Public Sub SK_EYD_SetFakeAltGr(ByVal letters As String)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeAltGr = letters
End Sub

Public Sub SK_EYD_SetFakeNative(ByVal keysList As String)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeNative = keysList
End Sub

' Skips the form: stores eyd.shortcut, rebinds, returns the bound keys.
Public Function SK_EYD_SetShortcut(ByVal keys As String) As String
    If Not SK_IsTestMode() Then Exit Function             ' test hook: refused outside test mode
    SK_EYD_SetShortcut = EydSaveShortcut(keys, False)
End Function

Public Function SK_EYD_BoundKey() As String
    SK_EYD_BoundKey = mBound
End Function

Public Function SK_EYD_KeyUsable(ByVal keys As String, ByVal profileId As String) As Boolean
    SK_EYD_KeyUsable = EydKeyUsable(keys, profileId)
End Function

Public Function SK_EYD_IsAltGrChar(ByVal vk As Long) As Boolean
    SK_EYD_IsAltGrChar = IsAltGrChar(vk)
End Function

' The FindKey command the last EydBindShortcut saw on keys ("?" when it did not look at them).
Public Function SK_EYD_SeenCommand(ByVal keys As String) As String
    Dim k As String
    k = CanonKeys(keys)
    SK_EYD_SeenCommand = "?"
    If mSeen Is Nothing Then Exit Function
    If mSeen.Exists(k) Then SK_EYD_SeenCommand = mSeen(k)
End Function
