Attribute VB_Name = "modKeys"
Option Explicit

Private mShortcutFilter As String         ' what the ribbon search box asked for (ShowShortcutsFiltered)
Private mShortcutChoice As String         ' action picked in Daftar Shortcut (double-click / Enter)

Public Const TOGGLE_KEYS As String = "Alt+Shift+0"

Private mHostUpdating As Boolean

Public Function StubName(ByVal action As String) As String
    StubName = "SK_K_" & Replace(action, ".", "_")
End Function

Public Function ParseKeyCode(ByVal keys As String) As Long
    Dim parts() As String, i As Long, t As String, mods As Long, key As Long, n As Long
    parts = Split(keys, "+")
    For i = 0 To UBound(parts)
        t = Trim$(parts(i))
        Select Case LCase$(t)
            Case "ctrl": mods = mods + wdKeyControl
            Case "alt": mods = mods + wdKeyAlt
            Case "shift": mods = mods + wdKeyShift
            Case "/": key = 191: n = n + 1
            Case "[": key = 219: n = n + 1
            Case "]": key = 221: n = n + 1
            Case "left": key = 37: n = n + 1
            Case "right": key = 39: n = n + 1
            Case Else
                If Len(t) = 1 And (t Like "[A-Za-z0-9]") Then
                    key = Asc(UCase$(t)): n = n + 1
                ElseIf (UCase$(t) Like "F#" Or UCase$(t) Like "F##") Then
                    key = 111 + CLng(Mid$(t, 2)): n = n + 1
                Else
                    ParseKeyCode = -1
                    Exit Function
                End If
        End Select
    Next i
    If n <> 1 Then ParseKeyCode = -1 Else ParseKeyCode = mods + key
End Function

Public Function SK_ParseKeyCode(ByVal keys As String) As Long
    SK_ParseKeyCode = ParseKeyCode(keys)
End Function

Public Function KeysProfile(ByVal id As String) As Object
    Set KeysProfile = LoadJsonResource("keys/" & id)
    If KeysProfile Is Nothing Then Set KeysProfile = LoadJsonResource("keys/ctrl")
End Function

' One key Word refuses (err 5346, seen in the owner's Word) must not cost every other key: it is
' logged with its action and key code, and the caller counts it.
Public Function AddBinding(ByVal action As String, ByVal code As Long) As Boolean
    On Error Resume Next
    KeyBindings.Add KeyCategory:=wdKeyCategoryMacro, Command:=StubName(action), KeyCode:=code
    If Err.Number <> 0 Then
        WriteLog "WARN key bind failed action=" & action & " code=" & code & " err=" & Err.Number & " " & Err.Description
        Err.Clear
    Else
        AddBinding = True
    End If
End Function

Private Sub ClearBindings()
    On Error Resume Next
    KeyBindings.ClearAll
    If Err.Number <> 0 Then WriteLog "WARN KeyBindings.ClearAll err=" & Err.Number & " " & Err.Description
End Sub

Private Sub CheckBound(ByVal okCount As Long, ByVal failCount As Long)
    If failCount = 0 Then Exit Sub
    WriteLog "WARN " & failCount & " key(s) not bound, " & okCount & " bound"
    If okCount = 0 Then Err.Raise 5346, "SkripsiKit", "Word menolak memasang shortcut SkripsiKit (lihat log)."
End Sub

' Follow-up R29, proven by a probe (followup-report.md): every KeyBindings.Add / ClearAll in the
' add-in context makes Word open the add-in template internally as a document. VBA counts it in
' Documents (FullName = the add-in) although Python and the window list do not. While a user
' document is open Word drops it again; with none open it stays, so Documents.Count = 1 and
' ActiveDocument is SkripsiKit.dotm and the next action would run on the add-in file.
' Fix: with no user document open, rebind inside a temporary host document and close it afterwards.
' Closing a document that has a window makes Word drop its internal template document too, as soon
' as Word is idle again (asynchronously, not within this macro). A hidden host (Visible:=False) does
' not, and DoEvents alone is not reliable: Word then keeps it until a real document closes.
' PreCheck (modDispatch) also never treats the add-in as the user's document, which covers the
' short moment before Word is idle.
Private Function OpenKeyHost(ByVal useHost As Boolean) As Document
    Dim d As Document
    If Not useHost Then Exit Function
    For Each d In Documents                       ' a user document is open: no host needed
        If StrComp(d.FullName, ThisDocument.FullName, vbTextCompare) <> 0 Then Exit Function
    Next d
    mHostUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error Resume Next                          ' no host: rebind anyway, never leave the screen frozen
    Set OpenKeyHost = Documents.Add
    If OpenKeyHost Is Nothing Then Application.ScreenUpdating = mHostUpdating
    On Error GoTo 0
End Function

Private Sub CloseKeyHost(ByVal host As Document)
    On Error Resume Next
    If host Is Nothing Then Exit Sub
    host.Close wdDoNotSaveChanges
    Application.ScreenUpdating = mHostUpdating
End Sub

Public Function SK_DocumentNames() As String
    Dim d As Document, s As String
    For Each d In Documents
        s = s & d.FullName & "|"
    Next d
    SK_DocumentNames = s
End Function

' useHost = False only from SK_Startup: at Word start a host would take the name "Document1" from
' the user's first blank document; the leftover internal document is harmless there (PreCheck in
' modDispatch never treats it as the user's document) and the next rebind clears it.
Public Sub BindProfile(ByVal id As String, Optional ByVal useHost As Boolean = True)
    Dim prof As Object, b As Variant, code As Long, ctx As Object, host As Document
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String, okCount As Long, failCount As Long
    Set prof = KeysProfile(id)
    Set host = OpenKeyHost(useHost)
    On Error GoTo Fail
    Set ctx = ThisDocument
    CustomizationContext = ctx
    ClearBindings
    For Each b In prof("bindings")
        code = ParseKeyCode(CStr(b("keys")))
        If code > 0 Then
            If AddBinding(CStr(b("action")), code) Then okCount = okCount + 1 Else failCount = failCount + 1
        Else
            WriteLog "WARN tombol tidak valid di profil " & id & ": " & CStr(b("keys"))
        End If
    Next b
    If AddBinding("addin.toggle", ParseKeyCode(TOGGLE_KEYS)) Then okCount = okCount + 1 Else failCount = failCount + 1
    EydBindShortcut id                            ' Task 29 (P11): the free Periksa EYD key, same context
    ctx.Saved = True
    CheckBound okCount, failCount
    CloseKeyHost host
    Exit Sub
Fail:
    lErrNum = Err.Number: sErrDesc = Err.Description: sErrSrc = Err.Source
    CloseKeyHost host
    Err.Raise lErrNum, sErrSrc, sErrDesc
End Sub

Public Sub BindToggleOnly(Optional ByVal useHost As Boolean = True)
    Dim ctx As Object, host As Document
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String
    Set host = OpenKeyHost(useHost)
    On Error GoTo Fail
    Set ctx = ThisDocument
    CustomizationContext = ctx
    ClearBindings
    EydForgetBound                                ' Task 29: switched off, no Periksa EYD key either
    If AddBinding("addin.toggle", ParseKeyCode(TOGGLE_KEYS)) Then
        ctx.Saved = True
    Else
        ctx.Saved = True
        CheckBound 0, 1
    End If
    CloseKeyHost host
    Exit Sub
Fail:
    lErrNum = Err.Number: sErrDesc = Err.Description: sErrSrc = Err.Source
    CloseKeyHost host
    Err.Raise lErrNum, sErrSrc, sErrDesc
End Sub

Private Sub InvalidateRibbonSafe()
    On Error Resume Next
    SK_InvalidateRibbon
End Sub

' m4: on an error the ribbon is resynced too (the setting may already have changed), then the error
' goes on to SK_Run's trap. Also covers the keyboard path (Alt+Shift+0), which has no ribbon callback.
Public Sub ToggleAddin()
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String, wasOn As Boolean, known As Boolean
    On Error GoTo Fail
    wasOn = CBool(SK_GetSetting("enabled"))
    known = True
    If wasOn Then
        SK_SetSetting "enabled", False
        FailPoint "togglebind"
        BindToggleOnly
        EydShutdown                                 ' Task 27 (F20): no live tick, no events while off
        Notify T("msg.keys.off")
    Else
        SK_SetSetting "enabled", True
        FailPoint "togglebind"
        BindProfile CStr(SK_GetSetting("keysProfile"))
        EydInit                                     ' Task 27 (F20)
        Notify T("msg.keys.on")
    End If
    InvalidateRibbonSafe
    Exit Sub
Fail:
    lErrNum = Err.Number: sErrDesc = Err.Description: sErrSrc = Err.Source
    On Error Resume Next
    If known Then SK_SetSetting "enabled", wasOn ' a failed rebind must not leave the switch flipped
    On Error GoTo 0
    InvalidateRibbonSafe
    Err.Raise lErrNum, sErrSrc, sErrDesc
End Sub

Public Sub SwitchKeysProfile(ByVal id As String, Optional ByVal silent As Boolean = False)
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String
    On Error GoTo Fail
    SK_SetSetting "keysProfile", id
    If CBool(SK_GetSetting("enabled")) Then BindProfile id
    If Not silent Then Notify T("msg.keys.profile", ShownName(KeysProfile(id), id))
    InvalidateRibbonSafe
    Exit Sub
Fail:
    lErrNum = Err.Number: sErrDesc = Err.Description: sErrSrc = Err.Source
    InvalidateRibbonSafe
    Err.Raise lErrNum, sErrSrc, sErrDesc
End Sub

Public Function NormalConflicts(ByVal id As String) As String
    Dim prof As Object, ours As Object, b As Variant, code As Long, kb As KeyBinding
    Dim out As String, wasSaved As Boolean
    Set prof = KeysProfile(id)
    Set ours = CreateObject("Scripting.Dictionary")
    For Each b In prof("bindings")
        code = ParseKeyCode(CStr(b("keys")))
        If code > 0 Then ours(CStr(code)) = CStr(b("keys"))
    Next b
    wasSaved = NormalTemplate.Saved
    On Error GoTo Done                             ' never leave the context on Normal.dotm
    CustomizationContext = NormalTemplate
    For Each kb In KeyBindings
        If ours.Exists(CStr(kb.KeyCode)) Then
            out = out & ours(CStr(kb.KeyCode)) & " (" & kb.Command & ")" & vbLf
        End If
    Next kb
Done:
    If Err.Number <> 0 Then WriteLog "WARN NormalConflicts " & Err.Number & " " & Err.Description
    On Error GoTo -1                               ' m8: leave the active handler so the next line traps
    On Error Resume Next
    CustomizationContext = ThisDocument
    NormalTemplate.Saved = wasSaved
    NormalConflicts = out
End Function

' M2: the conflict notice is shown once per distinct set of conflicts, not on every Word start.
Public Function ConflictNoticeDue(ByVal conflicts As String) As Boolean
    Dim h As String
    If Len(conflicts) = 0 Then Exit Function
    h = TextHash(conflicts)
    If CStr(SK_GetSetting("conflictNotice")) = h Then Exit Function
    SK_SetSetting "conflictNotice", h
    ConflictNoticeDue = True
End Function

Public Function SK_ConflictNoticeDue(ByVal conflicts As String) As Boolean
    SK_ConflictNoticeDue = ConflictNoticeDue(conflicts)
End Function

Public Function SK_NormalConflicts(ByVal id As String) As String
    SK_NormalConflicts = NormalConflicts(id)
End Function

Public Function ActionLabel(ByVal a As String) As String
    Select Case a
        Case "heading.1": ActionLabel = T("action.heading.1")
        Case "heading.2", "heading.3", "heading.4", "heading.5", "heading.6", "heading.7", "heading.8", "heading.9"
            ActionLabel = T("action.heading.sub", Mid$(a, 9))
        Case "title.nonchapter": ActionLabel = T("action.title.nonchapter")
        Case "title.subtitle": ActionLabel = T("action.title.subtitle")
        Case "style.normal": ActionLabel = T("action.style.normal")
        Case "body.1", "body.2", "body.3", "body.4", "body.5", "body.6", "body.7", "body.8", "body.9"
            ActionLabel = T("action.body.n", Mid$(a, 6))
        Case "list.1", "list.2", "list.3": ActionLabel = T("action.list.n", Mid$(a, 6))
        Case "spacing.1": ActionLabel = T("action.spacing.1")
        Case "spacing.15": ActionLabel = T("action.spacing.15")
        Case "spacing.2": ActionLabel = T("action.spacing.2")
        Case "toc.insert": ActionLabel = T("action.toc.insert")
        Case "caption.figure": ActionLabel = T("action.caption.figure")
        Case "caption.table": ActionLabel = T("action.caption.table")
        Case "caption.appendix": ActionLabel = T("action.caption.appendix")
        Case "caption.custom": ActionLabel = T("action.caption.custom")
        Case "list.figures": ActionLabel = T("action.list.figures")
        Case "list.tables": ActionLabel = T("action.list.tables")
        Case "list.appendices": ActionLabel = T("action.list.appendices")
        Case "list.custom": ActionLabel = T("action.list.custom")
        Case "biblio.format": ActionLabel = T("action.biblio.format")
        Case "format.check": ActionLabel = T("action.format.check")
        Case "fields.update": ActionLabel = T("action.fields.update")
        Case "numbering.update": ActionLabel = T("action.numbering.update")
        Case "section.break": ActionLabel = T("action.section.break")
        Case "page.roman": ActionLabel = T("action.page.roman")
        Case "page.romanUpper": ActionLabel = T("action.page.romanUpper")
        Case "page.arabicBottom": ActionLabel = T("action.page.arabicBottom")
        Case "page.arabicTopRight": ActionLabel = T("action.page.arabicTopRight")
        Case "page.arabicTopLeft": ActionLabel = T("action.page.arabicTopLeft")
        Case "page.arabicTopCenter": ActionLabel = T("action.page.arabicTopCenter")
        Case "page.arabicBottomLeft": ActionLabel = T("action.page.arabicBottomLeft")
        Case "page.arabicBottomRight": ActionLabel = T("action.page.arabicBottomRight")
        Case "page.arabicChapter": ActionLabel = T("action.page.arabicChapter")
        Case "page.arabicOutside": ActionLabel = T("action.page.arabicOutside")
        Case "page.romanBottomCenter": ActionLabel = T("action.page.romanBottomCenter")
        Case "page.romanBottomLeft": ActionLabel = T("action.page.romanBottomLeft")
        Case "page.romanBottomRight": ActionLabel = T("action.page.romanBottomRight")
        Case "page.romanTopLeft": ActionLabel = T("action.page.romanTopLeft")
        Case "page.romanTopCenter": ActionLabel = T("action.page.romanTopCenter")
        Case "page.romanTopRight": ActionLabel = T("action.page.romanTopRight")
        Case "page.romanOutside": ActionLabel = T("action.page.romanOutside")
        Case "page.romanUpperBottomCenter": ActionLabel = T("action.page.romanUpperBottomCenter")
        Case "page.romanUpperBottomLeft": ActionLabel = T("action.page.romanUpperBottomLeft")
        Case "page.romanUpperBottomRight": ActionLabel = T("action.page.romanUpperBottomRight")
        Case "page.romanUpperTopLeft": ActionLabel = T("action.page.romanUpperTopLeft")
        Case "page.romanUpperTopCenter": ActionLabel = T("action.page.romanUpperTopCenter")
        Case "page.romanUpperTopRight": ActionLabel = T("action.page.romanUpperTopRight")
        Case "page.romanUpperOutside": ActionLabel = T("action.page.romanUpperOutside")
        Case "page.togglePosition": ActionLabel = T("action.page.togglePosition")
        Case "page.autoChapter": ActionLabel = T("action.page.autoChapter")
        Case "pagenum.open": ActionLabel = T("action.pagenum.open")
        Case "page.clear": ActionLabel = T("action.page.clear")
        Case "page.continue": ActionLabel = T("action.page.continue")
        Case "page.restart": ActionLabel = T("action.page.restart")
        Case "page.landscape": ActionLabel = T("action.page.landscape")
        Case "page.portrait": ActionLabel = T("action.page.portrait")
        Case "page.removeBlank": ActionLabel = T("action.page.removeBlank")
        Case "chapnum.0": ActionLabel = T("action.chapnum.guide")
        Case "chapnum.1", "chapnum.2", "chapnum.3", "chapnum.4", "chapnum.5", "chapnum.6", "chapnum.7", _
             "chapnum.8", "chapnum.9", "chapnum.d"
            ActionLabel = T("action.chapnum.form", T("ctx." & a))
        Case "format.copy": ActionLabel = T("action.format.copy")
        Case "format.paste": ActionLabel = T("action.format.paste")
        Case "remap.headings": ActionLabel = T("action.remap.headings")
        Case "help.shortcuts": ActionLabel = T("action.help.shortcuts")
        Case "addin.toggle": ActionLabel = T("action.addin.toggle")
        Case "settings.langId": ActionLabel = T("action.settings.langId")
        Case "settings.langEn": ActionLabel = T("action.settings.langEn")
        Case Else
            Dim s As String
            If TryT("action." & a, s) Then ActionLabel = s Else ActionLabel = a
    End Select
End Function

' Daftar Shortcut lists every action (owner feedback round 3): first the keys of the active profile
' in profile order, then Alt+Shift+0, then the bound Periksa EYD key (Task 29, F17; none bound: eyd.check is
' keyless), then every other action of actions.txt (SK_ActionIds, generated
' by the build, ribbon-group order) marked "(tanpa shortcut)", so a command without a key can still
' be found and run from the list. One row per action: keys<Tab>function<Tab>action id.
Private Function ShortcutRow(ByVal keys As String, ByVal action As String) As String
    ShortcutRow = keys & vbTab & ActionLabel(action) & vbTab & action & vbLf
End Function

Public Function ShortcutRows() As String
    Dim prof As Object, b As Variant, a As Variant, out As String, seen As Object, noKey As String
    Set seen = CreateObject("Scripting.Dictionary")
    Set prof = KeysProfile(CStr(SK_GetSetting("keysProfile")))
    For Each b In prof("bindings")
        out = out & ShortcutRow(CStr(b("keys")), CStr(b("action")))
        seen(CStr(b("action"))) = True
    Next b
    out = out & ShortcutRow(TOGGLE_KEYS, "addin.toggle")
    seen("addin.toggle") = True
    If Len(EydBoundKey()) > 0 Then
        out = out & ShortcutRow(EydBoundKey(), "eyd.check")
        seen("eyd.check") = True
    End If
    noKey = T("msg.shortcuts.noKey")
    For Each a In Split(SK_ActionIds(), "|")
        If Len(a) > 0 Then
            If Not seen.Exists(CStr(a)) Then
                out = out & ShortcutRow(noKey, CStr(a))
                seen(CStr(a)) = True
            End If
        End If
    Next a
    ShortcutRows = out
End Function

' The visible part of a row (keys<Tab>function): what the list shows and what search looks in.
Public Function ShortcutRowText(ByVal row As String) As String
    Dim p() As String
    p = Split(row, vbTab)
    If UBound(p) >= 1 Then ShortcutRowText = p(0) & vbTab & p(1) Else ShortcutRowText = row
End Function

Public Function SK_ShortcutListText() As String
    Dim rows() As String, i As Long, out As String
    rows = Split(ShortcutRows(), vbLf)
    For i = 0 To UBound(rows)
        If Len(rows(i)) > 0 Then out = out & ShortcutRowText(rows(i)) & vbLf
    Next i
    SK_ShortcutListText = out
End Function

' Double-click / Enter on a row of Daftar Shortcut: the form stores the action and closes, and
' ShowShortcuts runs it through SK_Run once the form is gone, so it applies to the document.
Public Sub SetShortcutChoice(ByVal actionId As String)
    mShortcutChoice = actionId
End Sub

Public Sub RunShortcutChoice()
    Dim a As String
    a = mShortcutChoice
    mShortcutChoice = ""
    If Len(a) > 0 Then SK_Run a
End Sub

' Shown under the shortcut list (form and quiet-mode message). Ctrl+Alt+G is Google Drive for
' desktop's global "search" hotkey on many PCs; Word never receives it (QA B3, Ruling R32).
Public Function SK_ShortcutNote() As String
    SK_ShortcutNote = T("msg.shortcuts.note")
End Function

Public Sub ShowShortcuts()
    If SK_IsQuiet() Then
        Notify T("msg.shortcuts.quiet", CStr(SK_GetSetting("keysProfile")), _
                 FilterShortcutText(SK_ShortcutListText(), mShortcutFilter), SK_ShortcutNote())
        mShortcutFilter = ""
    Else
        mShortcutChoice = ""
        frmShortcuts.Show
        RunShortcutChoice
    End If
End Sub

' Search (owner round 4): the ribbon box "Cari shortcut" opens the list already filtered; the form
' has the same box. A row matches when its keys or its function contain the words, in any case.
Public Sub ShowShortcutsFiltered(ByVal text As String)
    mShortcutFilter = Trim$(text)
    ShowShortcuts
End Sub

Public Function TakeShortcutFilter() As String
    TakeShortcutFilter = mShortcutFilter
    mShortcutFilter = ""
End Function

Public Function ShortcutMatches(ByVal row As String, ByVal filter As String) As Boolean
    Dim words() As String, i As Long
    ShortcutMatches = True
    filter = Trim$(filter)
    If Len(filter) = 0 Then Exit Function
    words = Split(filter, " ")
    For i = 0 To UBound(words)
        If Len(words(i)) > 0 Then
            If InStr(1, row, words(i), vbTextCompare) = 0 Then ShortcutMatches = False: Exit Function
        End If
    Next i
End Function

Public Function FilterShortcutText(ByVal text As String, ByVal filter As String) As String
    Dim lines() As String, i As Long
    If Len(Trim$(filter)) = 0 Then FilterShortcutText = text: Exit Function
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        If Len(lines(i)) > 0 Then
            If ShortcutMatches(lines(i), filter) Then FilterShortcutText = FilterShortcutText & lines(i) & vbLf
        End If
    Next i
End Function

Public Function SK_ShortcutListFiltered(ByVal filter As String) As String
    SK_ShortcutListFiltered = FilterShortcutText(SK_ShortcutListText(), filter)
End Function
