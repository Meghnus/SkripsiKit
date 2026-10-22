Attribute VB_Name = "modKeys"
Option Explicit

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

Private Function KeysProfile(ByVal id As String) As Object
    Set KeysProfile = LoadJsonResource("keys/" & id)
    If KeysProfile Is Nothing Then Set KeysProfile = LoadJsonResource("keys/ctrl")
End Function

' One key Word refuses (err 5346, seen in the owner's Word) must not cost every other key: it is
' logged with its action and key code, and the caller counts it.
Private Function AddBinding(ByVal action As String, ByVal code As Long) As Boolean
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
        Notify "SkripsiKit dimatikan. Shortcut asli Word aktif kembali" & vbCr & _
               "(mis. Alt+1 = tombol Quick Access Toolbar, bukan judul BAB)." & vbCr & _
               "Tekan Alt+Shift+0 atau tombol di tab SkripsiKit untuk menyalakan lagi."
    Else
        SK_SetSetting "enabled", True
        FailPoint "togglebind"
        BindProfile CStr(SK_GetSetting("keysProfile"))
        Notify "SkripsiKit menyala lagi."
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
    If Not silent Then Notify "Profil shortcut sekarang: " & CStr(KeysProfile(id)("name"))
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
        Case "heading.1": ActionLabel = "BAB (judul bab)"
        Case "heading.2", "heading.3", "heading.4", "heading.5", "heading.6", "heading.7", "heading.8", "heading.9"
            ActionLabel = "Sub-bab level " & Mid$(a, 9)
        Case "title.nonchapter": ActionLabel = "Judul non-bab (Kata Pengantar, Daftar Pustaka, ...)"
        Case "title.subtitle": ActionLabel = "Subjudul"
        Case "style.normal": ActionLabel = "Kembali ke teks biasa"
        Case "body.1", "body.2", "body.3", "body.4", "body.5", "body.6", "body.7", "body.8", "body.9"
            ActionLabel = "Paragraf isi level " & Mid$(a, 6)
        Case "list.1", "list.2", "list.3": ActionLabel = "Poin bernomor level " & Mid$(a, 6)
        Case "spacing.1": ActionLabel = "Spasi 1"
        Case "spacing.15": ActionLabel = "Spasi 1,5"
        Case "spacing.2": ActionLabel = "Spasi 2"
        Case "toc.insert": ActionLabel = "Sisipkan daftar isi"
        Case "caption.figure": ActionLabel = "Caption gambar"
        Case "caption.table": ActionLabel = "Caption tabel"
        Case "caption.appendix": ActionLabel = "Caption lampiran"
        Case "caption.custom": ActionLabel = "Caption kustom (Bagan, Rumus, ...)"
        Case "list.figures": ActionLabel = "Daftar gambar"
        Case "list.tables": ActionLabel = "Daftar tabel"
        Case "list.appendices": ActionLabel = "Daftar lampiran"
        Case "list.custom": ActionLabel = "Daftar caption kustom"
        Case "fields.update": ActionLabel = "Perbarui daftar isi, caption, dan semua nomor"
        Case "numbering.update": ActionLabel = "Rapikan ulang penomoran bab"
        Case "section.break": ActionLabel = "Section baru (halaman baru)"
        Case "page.roman": ActionLabel = "Nomor halaman Romawi kecil (i, ii, iii) mulai halaman ini"
        Case "page.romanUpper": ActionLabel = "Nomor halaman Romawi besar (I, II, III) mulai halaman ini"
        Case "page.arabicBottom": ActionLabel = "Nomor halaman angka, tengah bawah, mulai halaman ini"
        Case "page.arabicTopRight": ActionLabel = "Nomor halaman angka, kanan atas, mulai halaman ini"
        Case "page.arabicTopLeft": ActionLabel = "Nomor halaman angka, kiri atas, mulai halaman ini"
        Case "page.arabicTopCenter": ActionLabel = "Nomor halaman angka, tengah atas, mulai halaman ini"
        Case "page.arabicBottomLeft": ActionLabel = "Nomor halaman angka, kiri bawah, mulai halaman ini"
        Case "page.arabicBottomRight": ActionLabel = "Nomor halaman angka, kanan bawah, mulai halaman ini"
        Case "page.arabicChapter": ActionLabel = "Nomor halaman angka, pola BAB, mulai halaman ini"
        Case "page.arabicOutside": ActionLabel = "Nomor halaman angka, sisi luar (ganjil kanan, genap kiri)"
        Case "page.togglePosition": ActionLabel = "Tukar posisi nomor halaman"
        Case "page.autoChapter": ActionLabel = "Nomor halaman otomatis per BAB"
        Case "pagenum.open": ActionLabel = "Atur No. Halaman (form)"
        Case "page.clear": ActionLabel = "Hapus nomor halaman mulai halaman ini"
        Case "page.continue": ActionLabel = "Lanjutkan nomor halaman"
        Case "page.restart": ActionLabel = "Mulai nomor halaman dari 1"
        Case "page.landscape": ActionLabel = "Jadikan halaman landscape (hanya halaman pilihan)"
        Case "page.portrait": ActionLabel = "Kembalikan halaman landscape ke portrait"
        Case "format.copy": ActionLabel = "Salin format"
        Case "format.paste": ActionLabel = "Tempel format"
        Case "remap.headings": ActionLabel = "Petakan ulang judul dokumen lama"
        Case "help.shortcuts": ActionLabel = "Tampilkan daftar shortcut"
        Case "addin.toggle": ActionLabel = "Matikan / nyalakan SkripsiKit"
        Case Else: ActionLabel = a
    End Select
End Function

Public Function SK_ShortcutListText() As String
    Dim prof As Object, b As Variant, out As String
    Set prof = KeysProfile(CStr(SK_GetSetting("keysProfile")))
    For Each b In prof("bindings")
        out = out & CStr(b("keys")) & vbTab & ActionLabel(CStr(b("action"))) & vbLf
    Next b
    out = out & TOGGLE_KEYS & vbTab & ActionLabel("addin.toggle") & vbLf
    SK_ShortcutListText = out
End Function

' Shown under the shortcut list (form and quiet-mode message). Ctrl+Alt+G is Google Drive for
' desktop's global "search" hotkey on many PCs; Word never receives it (QA B3, Ruling R32).
Public Function SK_ShortcutNote() As String
    SK_ShortcutNote = "Catatan: bila Google Drive untuk desktop terpasang, Ctrl+Alt+G dipakai Drive (pencarian) " & _
        "dan tidak sampai ke Word. Pakai tombol Gambar di tab SkripsiKit, atau pilih Gaya Alt (Alt+G) di menu Pengaturan, " & _
        "atau matikan hotkey itu di pengaturan Google Drive."
End Function

Public Sub ShowShortcuts()
    If SK_IsQuiet() Then
        Notify "Shortcut SkripsiKit (" & CStr(SK_GetSetting("keysProfile")) & "):" & vbCr & SK_ShortcutListText() & _
               vbCr & SK_ShortcutNote()
    Else
        frmShortcuts.Show
    End If
End Sub
