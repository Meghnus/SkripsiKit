Attribute VB_Name = "modEydLex"
Option Explicit

' EYD checker, Word's "Do not check spelling or grammar" marks (Range.NoProofing) and, from Task 26, the
' exclusion dictionary writer and the speller guard.
'
' Task 26 (Spike 3, panel batch 4): Word underlines every whole token listed in its exclusion dictionary
' %APPDATA%\Microsoft\UProof\ExcludeDictionaryID0421.lex (UTF-16 LE, one entry per line, re-read by Word
' within seconds, never locked or rewritten by Word).
'   EydLexWanted()            the entries SkripsiKit wants there (lowercase + Capitalised per word)
'   EydLexSync()              adds the wanted entries that are missing, removes the owned ones no longer
'                             wanted (eyd.lexOwned holds only entries SkripsiKit appended); temp file in
'                             the same folder + MoveFileEx, re-read before the replace
'   EydLexRemoveOwned()       removes every owned entry (consent off; the uninstall cleaner
'                             installer\eyd-lex-clean.ps1 follows the same rules)
'   EydLexEnsureConsent()     the one-time question, from a click only (eyd.check, eyd.lexToggle, panel)
'   EydSpellOk(langId)        the speller guard: the only gate before a Word speller call or a
'                             SpellingChecked write on text of language langId
'   EydLexRecheckDue()        the EYD tick (Task 27) refreshes Word's underline once, 5 s after a write;
'                             a click that wrote (or Periksa EYD) arms that tick itself when none is
'                             pending (EydArmRefresh, final review I2), so no live document is needed
' Test mode (F11): EydLexPath is "" unless SK_EYD_SetLexPath set it, and "" writes nothing.
'
' This part (Task 25) holds the marks:
'   MarkNoProof(doc, rng, kind)   one mark; kind zone (bibliography, eyd.check), ignore (Abaikan / Abaikan
'                                 semua on an EydLexWanted word), skip ("Lewati pemeriksaan"), data (Task 32)
'   MarkZones(doc)                the bibliography zone (skipWhy pustaka) of the last full check (P8)
'   ClearMarks(doc)               "Hapus tanda abaikan": every SkripsiKit mark in the R1 stories
'   SK_EYD_MarkSelection(kind)    "Lewati pemeriksaan" (skip)
'   SK_EYD_MarkData(italic, quotes)  "Tandai sebagai kutipan data" (kind data, Task 32): selection, paragraph
'                                 or table cells; optional italics and quotes in one undo record
' Every mark written is recorded in the DocVar SkripsiKit.EYD.NoProof =
'   {"v":1,"marks":[{"k":kind,"h":TextHash(range text),"t":Left$(range text, 40)}]}
' Spike 5 rules: a mark is read as "<> False" (a mixed range reads wdUndefined 9999999); it is written
' only when the value changes (any assignment makes the document dirty); one batch of marks is one undo
' record "SkripsiKit: tanda abaikan EYD" (late-bound UndoRecord; single steps on Word 2007); Track
' Changes is paused while the marks are written (NoProofing never makes a revision; a cheap guard).
' Find.NoProofing never searches a range equal to or inside one marked run: it searches the whole story
' and every hit is bound-checked before its mark is removed. Checks and live ticks never write marks.

Private Const NOPROOF_VAR As String = "SkripsiKit.EYD.NoProof"
Private Const MARK_UNDO As String = "tanda abaikan EYD"   ' Word shows "SkripsiKit: tanda abaikan EYD"
Private Const DATA_UNDO As String = "kutipan data"        ' Task 32: "SkripsiKit: kutipan data"
Private Const QUOTE_CHAR As Long = 34                     ' Task 32: the straight double quote
Private Const WD_IN_FIELD_RESULT As Long = 45             ' Range.Information: inside a field result
Private Const NOTE_REF_CHAR As Long = 2                   ' a footnote / endnote reference mark in its note's text
Private Const T_LEN As Long = 40
Private Const WD_UNDEF As Long = 9999999

' the open batch of marks (one document at a time)
Private mDoc As Document
Private mReg As Object          ' the registry {"v":1,"marks":Collection}
Private mRegKeys As Object      ' kind|hash -> True
Private mRegDirty As Boolean
Private mRegDrop As Boolean     ' ClearMarks: the registry is deleted at the end of the batch
Private mClearing As Boolean    ' a ClearMarks batch: a failed registry save keeps the (stale) old registry
Private mHit As Object          ' ClearMarks: index of each registry entry a cleared run covered -> True
Private mWritten As Collection  ' Array(range, value before) of every assignment (review M3: taken back on failure)
Private mLabel As String        ' the action named in msg.err.command
Private mOpen As Boolean        ' the undo record is open and Track Changes paused
Private mUndoOpen As Boolean
Private mTrackSet As Boolean
Private mWrites As Long         ' NoProofing assignments of the batch
Private mLastWrites As Long     ' ... of the last batch (SK_EYD_LastMarkWrites)
Private mBatchAt As Single      ' Timer when the open batch began (re-review N3: a stale batch self-heals)

' ---------- the exclusion dictionary (Task 26) ----------

Private Const LEX_CAP As Long = 50000          ' the tested ceiling (Spike 3: 50,000 entries, 900 KB)
Private Const LANG_ID As Long = 1057           ' id-ID
Private Const WD_LANG_UNDEF As Long = 9999999
Private Const RECHECK_SECONDS As Long = 5      ' Word re-reads the .lex about 3 s after a change
Private Const STALE_BATCH_SECONDS As Single = 10
Private Const MOVEFILE_REPLACE_EXISTING As Long = 1
Private Const MOVEFILE_WRITE_THROUGH As Long = 8

#If VBA7 Then
Private Declare PtrSafe Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, _
    ByVal lpNewFileName As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
#Else
Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As Long, _
    ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
#End If

Private mLexPath As String      ' SK_EYD_SetLexPath override
Private mLexPathSet As Boolean
Private mFakeLexAvail As Variant    ' test hooks; Empty = real
Private mFakeProofing As Variant
Private mFakeSpellType As Variant
Private mLexCap As Long         ' SK_EYD_SetLexCap (0 = LEX_CAP)
Private mConsentSet As Boolean  ' test mode: the test set lexConsent itself (SK_EYD_SetLexConsent)
Private mRecheckDue As Boolean  ' lexRecheckAt is armed
Private mRecheckAt As Date
Private mLexError As String     ' the last .lex write error (msg.err.command)
Private mTmp As String          ' the temp file of the write in progress (removed on failure)
Private mRandomized As Boolean
Private mWriteHook As String    ' test hook between the temp write and the replace
Private mHookRan As Boolean
Private mHookSeen As String
Private mConsentAsked As Long   ' SK_EYD_ConsentProbe
Private mConsentBox As String

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

' The file SkripsiKit writes. Test mode without a SK_EYD_SetLexPath override: "" (F11), and every writer
' does nothing on "".
Public Function EydLexPath() As String
    If mLexPathSet Then
        EydLexPath = mLexPath
    ElseIf SK_IsTestMode() Then
        EydLexPath = ""
    Else
        EydLexPath = Environ$("APPDATA") & "\Microsoft\UProof\ExcludeDictionaryID0421.lex"
    End If
End Function

' ---------- the speller guard (panel batch 4) ----------

' Spike 3 question 6: Languages(n).ActiveSpellingDictionary is Nothing when Word has no proofing tools
' for n. Reading it never calls the speller and never shows a dialog. The PROOF file is only a fallback
' when the property cannot be read (the PROOF path of old MSI installs is untested).
Private Function ProofingInstalled(ByVal langId As Long) As Boolean
    Dim d As Object
    If Not IsEmpty(mFakeProofing) And Not IsNull(mFakeProofing) Then
        ProofingInstalled = CBool(mFakeProofing)
        Exit Function
    End If
    On Error GoTo Fallback
    Set d = Languages(langId).ActiveSpellingDictionary
    ProofingInstalled = Not (d Is Nothing)
    Exit Function
Fallback:
    Resume UseFile
UseFile:
    On Error GoTo 0
    If langId = LANG_ID Then ProofingInstalled = FileExists(Application.Path & "\PROOF\MSSP7ID.LEX")
End Function

' The only gate before a Word speller call (SpellingErrors, CheckSpelling, GetSpellingSuggestions) or a
' SpellingChecked write on text of language langId: without proofing tools Word shows a modal dialog,
' even hidden and with alerts off (Spike 3). A caller that gets False does nothing.
Public Function EydSpellOk(ByVal langId As Long) As Boolean
    EydSpellOk = ProofingInstalled(langId)
    If EydSpellOk Then
        EydCount "spellCalls"
    Else
        EydCount "spellBlocked"
        WriteLog "INFO  EYD: spell skipped lang " & langId
    End If
End Function

' Word can underline the .lex words: Indonesian proofing tools are installed (R4).
Public Function EydLexAvailable() As Boolean
    If Not IsEmpty(mFakeLexAvail) And Not IsNull(mFakeLexAvail) Then
        EydLexAvailable = CBool(mFakeLexAvail)
    Else
        EydLexAvailable = ProofingInstalled(LANG_ID)
    End If
End Function

' ---------- the wanted entries ----------

' F9, F46, panel batch 4: the exact tidak_baku form of every category-A baku.tsv row whose jenis is not
' ragam, then the KD-01 serangkai forms (di / ke + each tertutup tail of kata-depan.tsv), minus the
' kata-depan.tsv kecuali words, minus forms that are themselves EydLexicon entries (a whole-token hit
' only) and minus kamus saya. The .lex matches whole tokens, so nothing is generated from a stem. Each
' word gives its lowercase form and its Capitalised form (the lowercase form with its first letter upper),
' next to each other, never ALLCAPS; a row that is not all lowercase is skipped (logged by EydLexSync). Forms with a space are never written (Word ignores them; the scanner finds
' them). Abaikan marks a finding only when its text is one of these entries (exact case).
Public Function EydLexWanted() As Collection
    Dim phrases As Long, upper As Long
    Set EydLexWanted = BuildWanted(phrases, upper)
End Function

' phrases / upper: the A rows skipped for a space, or for a form that is not all lowercase (review M2:
' its "Capitalised" form could be ALLCAPS or mixed; such a row is left to the scanner).
Private Function BuildWanted(ByRef phrases As Long, ByRef upper As Long) As Collection
    Dim out As New Collection, seen As Object, skip As Object, lex As Object, kamus As Object
    Dim rows As Collection, row As Variant, form As String, tails As Object, h As Variant, t As Variant
    phrases = 0
    upper = 0
    Set BuildWanted = out
    Set seen = NewDict()
    seen.CompareMode = vbBinaryCompare
    Set skip = EydList("@kata-depan:kata?jenis=kecuali")
    Set lex = EydLexicon()
    Set kamus = KamusSaya()
    Set rows = EydTsv("baku")
    If Not rows Is Nothing Then
        For Each row In rows
            If LCase$(RowCell(row, "kategori")) = "a" And LCase$(RowCell(row, "jenis")) <> "ragam" Then
                form = RowCell(row, "tidak_baku")
                If InStr(form, " ") > 0 Or InStr(form, ChrW(160)) > 0 Or InStr(form, vbTab) > 0 Then
                    phrases = phrases + 1
                ElseIf StrComp(form, LCase$(form), vbBinaryCompare) <> 0 Then
                    upper = upper + 1
                Else
                    AddWanted out, seen, form, skip, lex, kamus
                End If
            End If
        Next row
    End If
    Set tails = EydList("@kata-depan:kata?jenis=tertutup")
    For Each h In Array("di", "ke")
        For Each t In tails.Keys
            If InStr(CStr(t), " ") = 0 Then AddWanted out, seen, CStr(h) & CStr(t), skip, lex, kamus
        Next t
    Next h
End Function

Private Function RowCell(ByVal row As Object, ByVal col As String) As String
    If row.Exists(col) Then RowCell = Trim$(CStr(row(col)))
End Function

Private Sub AddWanted(ByVal out As Collection, ByVal seen As Object, ByVal form As String, ByVal skip As Object, _
                      ByVal lex As Object, ByVal kamus As Object)
    Dim low As String, cap As String
    If Len(form) = 0 Then Exit Sub
    low = LCase$(form)
    If seen.Exists(low) Then Exit Sub
    If skip.Exists(low) Or lex.Exists(low) Or kamus.Exists(low) Then Exit Sub
    seen(low) = True
    cap = UCase$(Left$(low, 1)) & Mid$(low, 2)          ' review M2: from the lowercase form
    out.Add low
    If cap <> low Then out.Add cap
End Sub

' The wanted entries cut at the cap (SK_EYD_SetLexCap; LEX_CAP): the forms of one word (same lowercase)
' stay together. A cut is logged once per write.
Private Function CapWanted(ByVal wanted As Collection) As Collection
    Dim out As New Collection, cap As Long, i As Long, j As Long, n As Long, k As Long, a() As String
    Dim x As Variant
    cap = mLexCap
    If cap <= 0 Then cap = LEX_CAP
    Set CapWanted = out
    n = wanted.Count
    If n = 0 Then Exit Function
    ReDim a(1 To n)
    For Each x In wanted                                ' an array: Collection(i) is slow at this size
        i = i + 1
        a(i) = CStr(x)
    Next x
    i = 1
    Do While i <= n
        j = i
        Do While j < n
            If LCase$(a(j + 1)) <> LCase$(a(i)) Then Exit Do
            j = j + 1
        Loop
        If out.Count + (j - i + 1) > cap Then
            WriteLog "WARN  EYD: lex truncated " & n & " -> " & cap
            Exit Do
        End If
        For k = i To j
            out.Add a(k)
        Next k
        i = j + 1
    Loop
End Function

' ---------- writing the .lex ----------

' Adds the wanted entries that are missing and removes the owned entries no longer wanted (an entry that
' was already in the file is the user's: never owned, never removed). Keeps the file's line ending (CRLF
' for a new or empty file), its order and its other lines; appends at the end; always writes the BOM.
' Creating the file sets eyd.lexCreated. Returns the number of entries added, -1 on a failed write
' (logged; EydLexError holds the reason). Nothing when the path is "" (test mode, F11).
Public Function EydLexSync() As Long
    Dim path As String, phrases As Long, upper As Long, wanted As Collection
    path = EydLexPath()
    If Len(path) = 0 Then Exit Function
    mLexError = ""
    mTmp = ""
    On Error GoTo Fail
    Set wanted = BuildWanted(phrases, upper)
    If phrases > 0 Then WriteLog "INFO  EYD: lex skipped phrase " & phrases
    If upper > 0 Then WriteLog "WARN  EYD: lex skipped not lowercase " & upper
    EydLexSync = WriteLex(path, CapWanted(wanted), False)
    Exit Function
Fail:
    mLexError = Err.Number & " " & Err.Description
    If Len(mTmp) > 0 Then KillQuiet mTmp                ' review M8: no temp file is left behind
    WriteLog "ERROR EYD: .lex not written (" & mLexError & ")"
    EydLexSync = -1
End Function

' Removes every owned entry (consent off). The file is deleted only when SkripsiKit created it and
' nothing but the BOM is left; a file without owned entries is not written at all. Returns the number
' removed, -1 on a failed write.
Public Function EydLexRemoveOwned() As Long
    Dim path As String
    path = EydLexPath()
    If Len(path) = 0 Then Exit Function
    mLexError = ""
    mTmp = ""
    On Error GoTo Fail
    EydLexRemoveOwned = WriteLex(path, New Collection, True)
    Exit Function
Fail:
    mLexError = Err.Number & " " & Err.Description
    If Len(mTmp) > 0 Then KillQuiet mTmp
    WriteLog "ERROR EYD: .lex entries not removed (" & mLexError & ")"
    EydLexRemoveOwned = -1
End Function

Public Function EydLexError() As String
    EydLexError = mLexError
End Function

' The merge: read, compute, write a temp file in the same folder, read the target again and replace it
' only when it is still the file the result was computed from (otherwise compute again from the new
' content, up to 3 times), so a reader never sees a half-written file and a change made meanwhile is
' kept. removing: every owned entry goes (wanted is empty).
Private Function WriteLex(ByVal path As String, ByVal wanted As Collection, ByVal removing As Boolean) As Long
    Dim attempt As Long, before As Variant, again As Variant, existed As Boolean, lines As Collection
    Dim eol As String, trail As Boolean, owned As Object, ownedList As Collection, wantSet As Object
    Dim outLines As Collection, newOwned As Collection, added As Long, removed As Long, tmp As String
    Dim w As Variant, ln As Variant, present As Object, created As Boolean, dllErr As Long
    Set ownedList = SettingList("lexOwned")
    Set owned = ToSet(ownedList)
    Set wantSet = ToSet(wanted)
    created = CBool(EydSetting("lexCreated"))
    For attempt = 1 To 3
        existed = ReadLexBytes(path, before)
        ParseLex before, lines, eol, trail
        Set outLines = New Collection
        Set newOwned = New Collection
        Set present = NewDict()
        present.CompareMode = vbBinaryCompare
        added = 0
        removed = 0
        For Each ln In lines
            If owned.Exists(CStr(ln)) And Not wantSet.Exists(CStr(ln)) Then
                removed = removed + 1
            Else
                outLines.Add CStr(ln)
                present(CStr(ln)) = True
            End If
        Next ln
        For Each w In wanted
            If Not present.Exists(CStr(w)) Then
                outLines.Add CStr(w)
                present(CStr(w)) = True
                newOwned.Add CStr(w)
                added = added + 1
            ElseIf owned.Exists(CStr(w)) Then
                newOwned.Add CStr(w)                    ' ours, still there
            End If
        Next w
        If added = 0 And removed = 0 Then               ' nothing to write: the file stays byte for byte
            If newOwned.Count <> ownedList.Count Then SetEydSetting "lexOwned", newOwned
            Exit Function
        End If
        If removing And created And NothingLeft(outLines) Then
            If attempt = 1 And Len(mWriteHook) > 0 Then RunWriteHook path
            ReadLexBytes path, again
            If SameBytes(before, again) Then
                Kill path
                SetEydSetting "lexCreated", False
                SetEydSetting "lexOwned", New Collection
                ArmRecheck
                WriteLex = removed
                Exit Function
            End If
        Else
            If Not existed And Len(ParentDir(path)) > 0 Then EnsureFolder ParentDir(path)   ' review M10
            tmp = TempName(path)
            mTmp = tmp                                  ' the callers' Fail paths remove it (review M8)
            SaveLexBytes tmp, outLines, eol, trail
            If attempt = 1 And Len(mWriteHook) > 0 Then RunWriteHook path
            ReadLexBytes path, again
            If SameBytes(before, again) Then
                ' review I1: ownership is recorded before the file changes. An owned entry that never
                ' reached the file is harmless (the next sync re-adds or trims it); an appended entry
                ' that is not recorded could never be removed again. A failed save leaves the file alone.
                FailPoint "eyd.lex.owned"
                If Not existed Then SetEydSetting "lexCreated", True      ' F40
                SetEydSetting "lexOwned", UnionList(ownedList, newOwned)
                If MoveFileExW(StrPtr(tmp), StrPtr(path), MOVEFILE_REPLACE_EXISTING Or MOVEFILE_WRITE_THROUGH) = 0 Then
                    dllErr = Err.LastDllError
                    KillQuiet tmp
                    Err.Raise vbObjectError + 626, "WriteLex", "the .lex file could not be replaced (" & dllErr & ")"
                End If
                mTmp = ""
                SetEydSetting "lexOwned", newOwned          ' trimmed to what the file holds now
                ArmRecheck
                If removing Then WriteLex = removed Else WriteLex = added
                Exit Function
            End If
            KillQuiet tmp
            mTmp = ""
        End If
    Next attempt
    Err.Raise vbObjectError + 627, "WriteLex", "the .lex file kept changing while it was written"
End Function

Private Function UnionList(ByVal a As Collection, ByVal b As Collection) As Collection
    Dim out As New Collection, seen As Object, x As Variant
    Set seen = NewDict()
    seen.CompareMode = vbBinaryCompare
    For Each x In a
        If Not seen.Exists(CStr(x)) Then seen(CStr(x)) = True: out.Add CStr(x)
    Next x
    For Each x In b
        If Not seen.Exists(CStr(x)) Then seen(CStr(x)) = True: out.Add CStr(x)
    Next x
    Set UnionList = out
End Function

Private Function ParentDir(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    If p > 1 Then ParentDir = Left$(path, p - 1)
End Function

' review M8: unique per process, time and draw, so two Words never share a temp file.
Private Function TempName(ByVal path As String) As String
    If Not mRandomized Then
        Randomize
        mRandomized = True
    End If
    TempName = path & ".skwrite" & Hex$(GetCurrentProcessId()) & "-" & Hex$(GetTickCount()) & "-" & _
               Hex$(Int(Rnd() * 16777216)) & ".tmp"
End Function

Private Function NothingLeft(ByVal lines As Collection) As Boolean
    Dim ln As Variant
    For Each ln In lines
        If Len(CStr(ln)) > 0 Then Exit Function
    Next ln
    NothingLeft = True
End Function

' eyd.<name> as a Collection of strings (an array setting; anything else gives an empty one).
Private Function SettingList(ByVal name As String) As Collection
    Dim v As Variant, out As New Collection, x As Variant
    Set SettingList = out
    On Error Resume Next
    If IsObject(EydSetting(name)) Then Set v = EydSetting(name) Else Exit Function
    If TypeName(v) <> "Collection" Then Exit Function
    For Each x In v
        If Not IsObject(x) Then out.Add CStr(x)
    Next x
End Function

Private Function ToSet(ByVal c As Collection) As Object
    Dim d As Object, x As Variant
    Set d = NewDict()
    d.CompareMode = vbBinaryCompare
    For Each x In c
        d(CStr(x)) = True
    Next x
    Set ToSet = d
End Function

' The bytes of path (Empty when the file is missing or empty); True when the file exists.
Private Function ReadLexBytes(ByVal path As String, ByRef b As Variant) As Boolean
    Dim st As Object
    b = Empty
    If Not FileExists(path) Then Exit Function
    ReadLexBytes = True
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile path
    If st.Size > 0 Then b = st.Read(-1)
    st.Close
    If Not LooksUtf16(b) Then                           ' review I2: never rewrite another encoding
        WriteLog "WARN  EYD: .lex is not UTF-16 LE, left unchanged: " & path
        Err.Raise vbObjectError + 628, "ReadLexBytes", "the .lex file is not UTF-16 LE; it was left unchanged"
    End If
End Function

' A UTF-16 LE BOM, or (no BOM) an even length, no UTF-8 BOM, and a zero high byte in at least half of the
' character pairs (exclusion entries are mostly ASCII letters). An ANSI or UTF-8 file fails.
Private Function LooksUtf16(ByVal b As Variant) As Boolean
    Dim n As Long, i As Long, zero As Long, pairs As Long
    If IsEmpty(b) Then LooksUtf16 = True: Exit Function
    n = UBound(b) - LBound(b) + 1
    If n >= 2 Then
        If b(0) = &HFF And b(1) = &HFE Then LooksUtf16 = True: Exit Function
    End If
    If n Mod 2 <> 0 Then Exit Function
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then Exit Function
    End If
    For i = 0 To n - 2 Step 2
        pairs = pairs + 1
        If b(i + 1) = 0 And b(i) <> 0 Then zero = zero + 1
    Next i
    LooksUtf16 = (zero * 2 >= pairs)
End Function

' UTF-16 LE, BOM optional on read. eol: the file's own line ending (CRLF when it has none); trail: the
' text ends with it (True for a new or empty file).
Private Sub ParseLex(ByVal b As Variant, ByRef lines As Collection, ByRef eol As String, ByRef trail As Boolean)
    Dim s As String, parts() As String, i As Long
    Set lines = New Collection
    eol = vbCrLf
    trail = True
    If IsEmpty(b) Then Exit Sub
    s = b
    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = &HFEFF Then s = Mid$(s, 2)
    End If
    If Len(s) = 0 Then Exit Sub
    If InStr(s, vbCrLf) > 0 Then
        eol = vbCrLf
    ElseIf InStr(s, vbLf) > 0 Then
        eol = vbLf
    End If
    trail = (Right$(s, Len(eol)) = eol)
    If trail Then s = Left$(s, Len(s) - Len(eol))
    If Len(s) = 0 And trail Then Exit Sub
    parts = Split(s, eol)
    For i = 0 To UBound(parts)
        lines.Add parts(i)
    Next i
End Sub

Private Sub SaveLexBytes(ByVal path As String, ByVal lines As Collection, ByVal eol As String, ByVal trail As Boolean)
    Dim s As String, ln As Variant, a() As String, i As Long, b() As Byte, st As Object
    If lines.Count > 0 Then                             ' review M7: one Join, not a growing string
        ReDim a(0 To lines.Count - 1)
        For Each ln In lines
            a(i) = CStr(ln)
            i = i + 1
        Next ln
        s = Join(a, eol)
        If trail Then s = s & eol
    End If
    b = ChrW(&HFEFF) & s
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write b
    st.SaveToFile path, 2                               ' adSaveCreateOverWrite
    st.Close
End Sub

Private Function SameBytes(ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim sa As String, sb As String
    If IsEmpty(a) Or IsEmpty(b) Then
        SameBytes = (IsEmpty(a) And IsEmpty(b))
        Exit Function
    End If
    sa = a
    sb = b
    SameBytes = (LenB(sa) = LenB(sb)) And (UBound(a) = UBound(b)) And (sa = sb)
End Function

Private Sub KillQuiet(ByVal path As String)
    On Error Resume Next
    If FileExists(path) Then Kill path
End Sub

Private Sub ArmRecheck()
    mRecheckAt = Now + TimeSerial(0, 0, RECHECK_SECONDS)
    mRecheckDue = True
End Sub

' Test hook between the temp write and the replace: records the target as it is then (it must still
' be the old file) and, for "append:<line>", adds a line as a user would (merged by the re-read).
Private Sub RunWriteHook(ByVal path As String)
    Dim spec As String, b As Variant, lines As Collection, eol As String, trail As Boolean
    spec = mWriteHook
    mWriteHook = ""
    mHookRan = True
    ReadLexBytes path, b
    If IsEmpty(b) Then mHookSeen = "" Else mHookSeen = b
    If Left$(spec, 7) = "append:" Then
        ParseLex b, lines, eol, trail
        lines.Add Mid$(spec, 8)
        SaveLexBytes path, lines, eol, True
    End If
End Sub

' ---------- the underline refresh (Spike 3 question 3) ----------

' Called by the EYD tick (Task 27; no OnTime of its own): once lexRecheckAt has passed, every open id-ID
' document gets SpellingChecked = False through the speller guard, once. doc.Saved is kept. Returns the
' number of documents refreshed. atTime: the tick's clock (0 = Now).
Public Function EydLexRecheckDue(Optional ByVal atTime As Date = 0) As Long
    Dim t As Date, d As Document, was As Boolean, n As Long
    If Not mRecheckDue Then Exit Function
    If atTime = 0 Then t = Now Else t = atTime
    If t < mRecheckAt Then Exit Function
    mRecheckDue = False
    On Error Resume Next
    For Each d In Documents
        If IsIdDocument(d) Then
            If EydSpellOk(LANG_ID) Then
                was = d.Saved
                Err.Clear
                d.SpellingChecked = False
                If Err.Number = 0 Then n = n + 1 Else Err.Clear     ' review M11: count only a success
                If was And Not d.Saved Then d.Saved = True
            End If
        End If
    Next d
    EydLexRecheckDue = n
End Function

' Task 27: True while an underline refresh is waiting for its time (the tick keeps running until it ran).
Public Function EydLexRecheckPending() As Boolean
    EydLexRecheckPending = mRecheckDue
End Function

' The main text is tagged id-ID, or mixed with an Indonesian majority (EydDocLanguage).
Private Function IsIdDocument(ByVal d As Document) As Boolean
    Dim lid As Long
    On Error GoTo Fail
    lid = d.StoryRanges(wdMainTextStory).LanguageID
    If lid = LANG_ID Then
        IsIdDocument = True
    ElseIf lid = WD_LANG_UNDEF Then
        IsIdDocument = (EydDocLanguage(d) = "id")
    End If
    Exit Function
Fail:
    IsIdDocument = False
End Function

' ---------- consent (F10, R4, panel 3 Q1) ----------

' eyd.lexConsent: "ya", "tidak" or "" (never asked). Test mode reads "" as "tidak" unless the test set the
' consent itself (SK_EYD_SetLexConsent), so Ask is never reached by accident (F11).
Private Function LexConsent() As String
    LexConsent = CStr(EydSetting("lexConsent"))
    If Len(LexConsent) = 0 And SK_IsTestMode() And Not mConsentSet Then LexConsent = "tidak"
End Function

Private Function SpellAsYouType() As Boolean
    If Not IsEmpty(mFakeSpellType) And Not IsNull(mFakeSpellType) Then
        SpellAsYouType = CBool(mFakeSpellType)
        Exit Function
    End If
    On Error Resume Next
    SpellAsYouType = Options.CheckSpellingAsYouType
End Function

' The one-time question; only from a click (eyd.check, eyd.lexToggle, panel open in Task 31), never
' from a tick. Without Indonesian proofing tools: no question, the msg.eyd.noIdProofing notice once (R4).
' When Word's "Check spelling as you type" is off, the dialog says the underline needs it and offers an
' unticked box that turns it on; a box left unticked is remembered (eyd.spellOffAsked) and not offered
' again. Yes writes the .lex and says the underline appears within seconds (no restart, Spike 3).
' label: the caller's action, named in msg.err.command when the write fails (review M9).
Public Sub EydLexEnsureConsent(Optional ByVal label As String = "eyd.check")
    Dim spellOff As Boolean, box As String, msg As String, yes As Boolean, ticked As Boolean
    If Not EydLexAvailable() Then
        NoIdNotice False
        Exit Sub
    End If
    If Len(LexConsent()) > 0 Then Exit Sub
    If Not SpellAsYouType() Then spellOff = Not CBool(EydSetting("spellOffAsked"))
    msg = T("msg.eyd.lexConsent")
    If spellOff Then
        msg = msg & vbLf & vbLf & T("msg.eyd.lexSpellOff")
        box = T("msg.eyd.lexSpellBox")
        mConsentBox = "unticked"
    Else
        mConsentBox = "absent"
    End If
    mConsentAsked = mConsentAsked + 1
    yes = AskWithBox(msg, box, ticked)
    If yes Then SetEydSetting "lexConsent", "ya" Else SetEydSetting "lexConsent", "tidak"
    If spellOff Then
        If yes And ticked Then
            TurnSpellOn
        Else
            SetEydSetting "spellOffAsked", True
        End If
    End If
    SK_InvalidateRibbon
    If yes Then LexWritten EydLexSync(), label
End Sub

Private Sub TurnSpellOn()
    If Not IsEmpty(mFakeSpellType) And Not IsNull(mFakeSpellType) Then mFakeSpellType = True
    On Error Resume Next
    Options.CheckSpellingAsYouType = True
    If Err.Number <> 0 Then WriteLog "WARN  EYD: check spelling as you type not switched on (" & Err.Description & ")"
End Sub

' The message after a write: msg.eyd.lexDone, or msg.err.command when it failed. Final review I2: a write
' arms the tick that refreshes Word's underline (EydArmRefresh), live document or not.
Private Sub LexWritten(ByVal n As Long, ByVal label As String)
    If n < 0 Then
        Notify T("msg.err.command", label, mLexError, SK_HomeDir()), True
    Else
        EydArmRefresh
        Notify T("msg.eyd.lexDone")
    End If
End Sub

' R4: once (eyd.noIdNotice); always when always is True (an explicit eyd.lexToggle click).
Private Sub NoIdNotice(ByVal always As Boolean)
    If Not always Then
        If CBool(EydSetting("noIdNotice")) Then Exit Sub
    End If
    SetEydSetting "noIdNotice", True
    Notify T("msg.eyd.noIdProofing")
End Sub

' eyd.check and kamus saya: with consent, the .lex follows the data (baku.tsv, kamus saya) quietly; only
' a failed write is reported (msg.err.command with label), e.g. a .lex that is not UTF-16 LE (review I2).
' Final review I2: with nothing to write the underline refresh is still asked for (the guide: "klik Periksa
' EYD; garis bawahnya diperbarui"), and the tick that runs it is armed (EydArmRefresh).
Public Sub EydLexRefresh(Optional ByVal label As String = "eyd.check")
    If LexConsent() <> "ya" Then Exit Sub
    If Not EydLexAvailable() Then Exit Sub
    If EydLexSync() < 0 Then
        Notify T("msg.err.command", label, mLexError, SK_HomeDir()), True
        Exit Sub
    End If
    If Not mRecheckDue Then ArmRecheck
    EydArmRefresh
End Sub

' Abaikan (ruling, fix round 1): the NoProofing mark of a .lex word is set only with consent; without it
' Word does not underline the word, and the mark would only clutter the document.
Public Function EydLexConsentOn() As Boolean
    EydLexConsentOn = (LexConsent() = "ya")
End Function

' eyd.lexToggle: consent on: off and the owned entries removed, also without proofing tools (review M1:
' removing needs none); never asked yet: the question; off: on and the .lex written. Without proofing
' tools only the switch-off works (msg.eyd.noIdProofing otherwise). The ribbon is refreshed (the tEydLex
' control is Task 29).
Public Sub EydLexToggle()
    Dim n As Long
    If LexConsent() = "ya" Then
        SetEydSetting "lexConsent", "tidak"
        n = EydLexRemoveOwned()
        If n < 0 Then Notify T("msg.err.command", "eyd.lexToggle", mLexError, SK_HomeDir()), True
        ' I2: the refresh is armed, but Word keeps excluding the removed words (underlined) until it is
        ' restarted: it does not re-read removals from the .lex in a session (real-Word run 3, RW1-2)
        If n > 0 Then EydArmRefresh
        SK_InvalidateRibbon
        Exit Sub
    End If
    If Not EydLexAvailable() Then
        NoIdNotice True
        Exit Sub
    End If
    If Len(LexConsent()) = 0 Then
        EydLexEnsureConsent "eyd.lexToggle"
        Exit Sub
    End If
    SetEydSetting "lexConsent", "ya"
    LexWritten EydLexSync(), "eyd.lexToggle"
    SK_InvalidateRibbon
End Sub

' ---------- test hooks (Task 26) ----------

' Test mode (SK_SetTestMode, before every test): fakes, cap, write hook and the consent flag go back to
' real; the lex path override stays (the session sets it once).
Public Sub EydLexTestReset()
    mFakeLexAvail = Empty
    mFakeProofing = Empty
    mFakeSpellType = Empty
    mLexCap = 0
    mConsentSet = False
    mWriteHook = ""
    mHookRan = False
    mHookSeen = ""
    mConsentAsked = 0
    mConsentBox = ""
    mRecheckDue = False                                 ' final review I2: no refresh left from another test
End Sub

Public Sub SK_EYD_SetLexPath(ByVal path As String)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mLexPath = path
    mLexPathSet = (Len(path) > 0)
End Sub

' JSON {path, override, testMode}
Public Function SK_EYD_LexPathInfo() As String
    Dim d As Object
    Set d = NewDict()
    d("path") = EydLexPath()
    d("override") = mLexPathSet
    d("testMode") = SK_IsTestMode()
    SK_EYD_LexPathInfo = JsonConverter.ConvertToJson(d)
End Function

Public Sub SK_EYD_SetFakeLexAvailable(ByVal v As Variant)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeLexAvail = v
End Sub

Public Sub SK_EYD_SetFakeProofing(ByVal v As Variant)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeProofing = v
End Sub

Public Sub SK_EYD_SetFakeSpellAsYouType(ByVal v As Variant)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mFakeSpellType = v
End Sub

Public Sub SK_EYD_SetLexCap(ByVal n As Long)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mLexCap = n
End Sub

' Sets eyd.lexConsent and lets test mode read "" as "" (the question can be asked).
Public Sub SK_EYD_SetLexConsent(ByVal v As String)
    SetEydSetting "lexConsent", v
    mConsentSet = True
End Sub

' The speller guard's answer without counting it (the conftest spelling_errors helper).
Public Function SK_EYD_SpellAllowed(ByVal langId As Long) As Boolean
    SK_EYD_SpellAllowed = ProofingInstalled(langId)
End Function

Public Function SK_EYD_SpellOk(ByVal langId As Long) As Boolean
    SK_EYD_SpellOk = EydSpellOk(langId)
End Function

Public Function SK_EYD_LexAvailable() As Boolean
    SK_EYD_LexAvailable = EydLexAvailable()
End Function

Public Function SK_EYD_LexWanted() As String
    SK_EYD_LexWanted = JsonConverter.ConvertToJson(EydLexWanted())
End Function

Public Function SK_EYD_LexSync() As Long
    SK_EYD_LexSync = EydLexSync()
End Function

Public Function SK_EYD_LexRemoveOwned() As Long
    SK_EYD_LexRemoveOwned = EydLexRemoveOwned()
End Function

Public Sub SK_EYD_EnsureConsent()
    EydLexEnsureConsent
End Sub

' "box=absent|unticked|none;asked=<n>" of the consent dialogs since the last test-mode reset
Public Function SK_EYD_ConsentProbe() As String
    Dim b As String
    b = mConsentBox
    If Len(b) = 0 Then b = "none"
    SK_EYD_ConsentProbe = "box=" & b & ";asked=" & mConsentAsked
End Function

' "" (none) or "seen" / "append:<line>": runs once, between the temp write and the replace.
Public Sub SK_EYD_SetLexWriteHook(ByVal spec As String)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mWriteHook = spec
    mHookRan = False
    mHookSeen = ""
End Sub

' JSON {ran, seen}: seen = the target's text (BOM included) when the hook ran
Public Function SK_EYD_LexHookInfo() As String
    Dim d As Object
    Set d = NewDict()
    d("ran") = mHookRan
    d("seen") = mHookSeen
    SK_EYD_LexHookInfo = JsonConverter.ConvertToJson(d)
End Function

' JSON {due, inSeconds}
Public Function SK_EYD_LexRecheckInfo() As String
    Dim d As Object
    Set d = NewDict()
    d("due") = mRecheckDue
    d("inSeconds") = 0
    If mRecheckDue Then d("inSeconds") = CLng((mRecheckAt - Now) * 86400#)
    SK_EYD_LexRecheckInfo = JsonConverter.ConvertToJson(d)
End Function

' EydLexRecheckDue on a clock aheadSeconds from now (the tick's fake clock).
Public Function SK_EYD_LexRecheckDue(ByVal aheadSeconds As Long) As Long
    SK_EYD_LexRecheckDue = EydLexRecheckDue(Now + aheadSeconds / 86400#)
End Function

' ---------- one batch of marks ----------

' Opens a batch of marks on doc; label names the action in msg.err.command. Raises when a batch is
' already open (review M5): a leaked batch would leave its undo record open and Track Changes paused.
Public Sub EydBeginMarks(ByVal doc As Document, Optional ByVal label As String = "eyd.marks")
    Dim e As Variant
    If Not mDoc Is Nothing Then
        If Not StaleBatch() Then Err.Raise vbObjectError + 625, "EydBeginMarks", "a batch of marks is already open"
        WriteLog "WARN  EYD: a stale batch of marks (" & mLabel & ") was closed"   ' re-review N3
        EydEndMarks
    End If
    Set mReg = LoadReg(doc)
    Set mRegKeys = NewDict()
    For Each e In mReg("marks")
        If RegEntryOk(e) Then mRegKeys(CStr(e("k")) & "|" & CStr(e("h"))) = True
    Next e
    Set mHit = NewDict()
    Set mWritten = New Collection
    mLabel = label
    mRegDirty = False
    mRegDrop = False
    mClearing = False
    mOpen = False
    mUndoOpen = False
    mTrackSet = False
    mWrites = 0
    mBatchAt = Timer
    Set mDoc = doc                                      ' last: a failure above leaves no batch open
End Sub

' Re-review N3: an open batch nobody runs any more (leaked by an earlier error) would refuse every later
' marking action until Word restarts. Batches never nest and every owner closes its own within one
' action, so a batch whose document is closed, or that began more than STALE_BATCH_SECONDS ago, is
' stale: it is closed normally (its marks keep their registry entries) and the new one opens.
Private Function StaleBatch() As Boolean
    Dim n As String, age As Single
    On Error Resume Next
    n = mDoc.FullName
    If Err.Number <> 0 Then StaleBatch = True: Exit Function
    On Error GoTo 0
    age = Timer - mBatchAt
    If age < 0 Then age = age + 86400!
    StaleBatch = (age > STALE_BATCH_SECONDS)
End Function

' Ends the batch: the registry is saved (or deleted / trimmed after ClearMarks), the undo record closed
' and Track Changes resumed. failed (the caller's error), or a failed registry save of a marking batch
' (review M3: no mark may stay without its record), takes the batch's assignments back; a failed save
' also shows msg.err.command. Returns the number of assignments, or -1 when they were taken back.
Public Function EydEndMarks(Optional ByVal failed As Boolean = False) As Long
    Dim doc As Document, ok As Boolean, detail As String, label As String
    On Error Resume Next
    Set doc = mDoc
    ok = Not failed
    label = mLabel
    If Not doc Is Nothing Then
        If ok Then
            If mRegDrop Then
                If Len(DocVar(doc, NOPROOF_VAR)) > 0 Then doc.Variables(NOPROOF_VAR).Delete
            ElseIf mRegDirty Then
                If Not SaveReg(doc) Then
                    If Not mClearing And mWrites > 0 Then
                        ok = False
                        detail = NOPROOF_VAR & " could not be saved; the marks were taken back"
                    End If
                End If
            End If
        End If
        If Not ok Then RevertWrites doc
        If mUndoOpen Then EndUndo
        If mTrackSet Then doc.TrackRevisions = True
    End If
    If ok Then EydEndMarks = mWrites Else EydEndMarks = -1
    If ok Then mLastWrites = mWrites Else mLastWrites = 0
    Set mDoc = Nothing
    Set mReg = Nothing
    Set mRegKeys = Nothing
    Set mHit = Nothing
    Set mWritten = Nothing
    mOpen = False
    mUndoOpen = False
    mTrackSet = False
    mRegDirty = False
    mRegDrop = False
    mClearing = False
    If Len(detail) > 0 Then
        WriteLog "ERROR EYD: " & detail
        Notify T("msg.err.command", label, detail, SK_HomeDir()), True
    End If
End Function

' Takes the batch's assignments back: the batch is one undo record, so one Undo; then every piece that
' still differs (Word 2007: no record) gets its old value.
Private Sub RevertWrites(ByVal doc As Document)
    Dim x As Variant, r As Range
    On Error Resume Next
    If mWrites = 0 Then Exit Sub
    If mUndoOpen Then
        EndUndo
        mUndoOpen = False
        doc.Undo 1
    End If
    For Each x In mWritten
        Set r = x(0)
        If r.NoProofing <> x(1) Then r.NoProofing = x(1)
    Next x
End Sub

' Before the first assignment of a batch: Track Changes paused, one undo record opened. Inside a record the
' caller already opened (Task 32: "SkripsiKit: kutipan data") the batch opens none: the marks join that
' record, and a failed batch takes its assignments back piece by piece (RevertWrites without Undo).
Private Sub OpenWrite()
    If mOpen Then Exit Sub
    mOpen = True
    If mDoc.TrackRevisions Then
        mDoc.TrackRevisions = False
        mTrackSet = True
    End If
    If UndoRecording() Then
        mUndoOpen = False
    ElseIf mLabel = "eyd.markData" Then
        mUndoOpen = BeginUndo(DATA_UNDO)                ' Task 32 review: data marks alone keep their own name
    Else
        mUndoOpen = BeginUndo(MARK_UNDO)
    End If
End Sub

' True while a custom undo record is being recorded (late bound; False on Word 2007 or on an error).
Private Function UndoRecording() As Boolean
    Dim app As Object
    On Error Resume Next
    Set app = Application
    UndoRecording = CBool(app.UndoRecord.IsRecordingCustomRecord)
    If Err.Number <> 0 Then UndoRecording = False
End Function

' One mark of kind on rng (zone, ignore, skip, data); a range over several paragraphs is marked per
' paragraph, so each paragraph's piece has its own registry entry (ClearMarks and the F51 notice match
' runs by text). A piece that already reads marked, wholly or in part (wdUndefined), is left alone: no
' assignment, no registry entry. Opens its own batch when none is open. Errors go to the caller.
Public Sub MarkNoProof(ByVal doc As Document, ByVal rng As Range, ByVal kind As String)
    Dim own As Boolean, en As Long, ed As String, p As Paragraph, piece As Range, a As Long, b As Long
    If doc Is Nothing Or rng Is Nothing Then Exit Sub
    On Error GoTo Fail
    If mDoc Is Nothing Then
        EydBeginMarks doc, KindLabel(kind)
        own = True
    End If
    If rng.End > rng.Start Then
        If rng.Paragraphs.Count > 1 Then                ' one piece (and registry entry) per paragraph
            For Each p In rng.Paragraphs
                Set piece = p.Range
                a = piece.Start
                b = piece.End
                If a < rng.Start Then a = rng.Start
                If b > rng.End Then b = rng.End
                If b > a Then
                    piece.SetRange a, b
                    MarkPiece piece, kind
                End If
            Next p
        Else
            MarkPiece rng, kind
        End If
    End If
    If own Then EydEndMarks
    Exit Sub
Fail:
    en = Err.Number
    ed = Err.Description
    If own Then EydEndMarks True
    Err.Raise en, "MarkNoProof", ed
End Sub

Private Sub MarkPiece(ByVal r As Range, ByVal kind As String)
    If IsMarked(r) Then Exit Sub
    OpenWrite
    r.NoProofing = True
    mWritten.Add Array(r.Duplicate, 0)
    mWrites = mWrites + 1
    FailPoint "eyd.mark"
    AddReg kind, r.Text
End Sub

' The action a batch of kind belongs to (msg.err.command).
Private Function KindLabel(ByVal kind As String) As String
    Select Case kind
    Case "zone": KindLabel = "eyd.check"
    Case "skip": KindLabel = "eyd.skipMark"
    Case "data": KindLabel = "eyd.markData"
    Case Else: KindLabel = "eyd.ignore"
    End Select
End Function

' "Marked" is anything but False: True, or wdUndefined on a range with marked and unmarked text.
Private Function IsMarked(ByVal r As Range) As Boolean
    IsMarked = (r.NoProofing <> 0)
End Function

' ---------- the registry ----------

Private Function LoadReg(ByVal doc As Document) As Object
    Dim s As String, d As Object
    s = DocVar(doc, NOPROOF_VAR)
    If Len(s) > 0 Then
        On Error Resume Next
        Set d = JsonConverter.ParseJson(s)
        If Err.Number <> 0 Then Set d = Nothing
        On Error GoTo 0
    End If
    If d Is Nothing Then
        Set d = NewDict()
    ElseIf TypeName(d) <> "Dictionary" Then
        Set d = NewDict()
    End If
    d("v") = 1
    If Not d.Exists("marks") Then Set d("marks") = New Collection
    If Not IsObject(d("marks")) Then Set d("marks") = New Collection
    If TypeName(d("marks")) <> "Collection" Then Set d("marks") = New Collection
    Set LoadReg = d
End Function

Private Function RegEntryOk(ByVal e As Variant) As Boolean
    If Not IsObject(e) Then Exit Function
    If TypeName(e) <> "Dictionary" Then Exit Function
    If Not (e.Exists("k") And e.Exists("h") And e.Exists("t")) Then Exit Function
    If IsObject(e("k")) Or IsObject(e("h")) Or IsObject(e("t")) Then Exit Function
    RegEntryOk = True
End Function

Private Sub AddReg(ByVal kind As String, ByVal text As String)
    Dim e As Object, key As String
    key = kind & "|" & TextHash(text)
    If mRegKeys.Exists(key) Then Exit Sub
    Set e = NewDict()
    e("k") = kind
    e("h") = TextHash(text)
    e("t") = Left$(text, T_LEN)
    mReg("marks").Add e
    mRegKeys(key) = True
    mRegDirty = True
End Sub

' Writes the registry; True only when it reads back equal (protection, the DocVar size limit).
Private Function SaveReg(ByVal doc As Document) As Boolean
    Dim v As String
    On Error GoTo Fail
    FailPoint "eyd.marks.save"
    v = JsonConverter.ConvertToJson(mReg)
    On Error Resume Next
    doc.Variables(NOPROOF_VAR).Value = v
    If Err.Number <> 0 Then
        Err.Clear
        doc.Variables.Add NOPROOF_VAR, v
    End If
    SaveReg = (Err.Number = 0)
    If SaveReg Then SaveReg = (DocVar(doc, NOPROOF_VAR) = v)
    If Not SaveReg Then WriteLog "WARN  EYD: " & NOPROOF_VAR & " not saved (" & Len(v) & " chars)"
    Exit Function
Fail:
    WriteLog "WARN  EYD: " & NOPROOF_VAR & " not saved (" & Err.Number & " " & Err.Description & ")"
    SaveReg = False
End Function

' A run of text is ours when its TextHash is in the registry or its text starts with a registry t.
' loose (the F51 notice): leading and trailing blanks and paragraph marks are ignored on both sides,
' because the extraction trims each NoProofing run.
Private Function RegHas(ByVal reg As Object, ByVal text As String, ByVal loose As Boolean) As Boolean
    Dim e As Variant, h As String, t As String, x As String
    h = TextHash(text)
    If loose Then x = TrimWs(text) Else x = text
    For Each e In reg("marks")
        If RegEntryOk(e) Then
            If CStr(e("h")) = h Then RegHas = True: Exit Function
            If loose Then t = TrimWs(CStr(e("t"))) Else t = CStr(e("t"))
            If Len(t) > 0 Then
                If Left$(x, Len(t)) = t Then RegHas = True: Exit Function
            End If
        End If
    Next e
End Function

Private Function TrimWs(ByVal s As String) As String
    Dim a As Long, b As Long, c As Long
    a = 1
    b = Len(s)
    Do While a <= b
        c = AscW(Mid$(s, a, 1))
        If c <> 32 And c <> 9 And c <> 13 And c <> 11 And c <> 160 Then Exit Do
        a = a + 1
    Loop
    Do While b >= a
        c = AscW(Mid$(s, b, 1))
        If c <> 32 And c <> 9 And c <> 13 And c <> 11 And c <> 160 Then Exit Do
        b = b - 1
    Loop
    If b >= a Then TrimWs = Mid$(s, a, b - a + 1)
End Function

' ---------- eyd.check: the bibliography zone (P8, owner decision 10.2) ----------

' Marks every main-story paragraph of the last full check of doc with skipWhy pustaka (the paragraph
' with its mark). Nothing on a protected document (F41: the check still runs, no mark, no message) and,
' silently, nothing on a read-only one (review M6: it could not be saved in place). Called by eyd.check
' only. Final review I3: text typed during the check's DoEvents moves the paragraphs, so only an entry that
' still describes its paragraph (EydEntryFresh) is marked; the next Periksa EYD marks the rest.
Public Sub MarkZones(ByVal doc As Document)
    Dim m As Object, it As Variant, r As Range, en As Long, ed As String, began As Boolean, scanOn As Boolean
    Dim stale As Long
    If doc Is Nothing Then Exit Sub
    On Error GoTo Fail
    If doc.ProtectionType <> wdNoProtection Then Exit Sub
    If doc.ReadOnly Then Exit Sub
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Sub
    scanOn = EydFreshBegin(doc)
    EydBeginMarks doc, "eyd.check"
    began = True
    For Each it In m("entries")
        If it("story") = "m" And it("skipWhy") = "pustaka" Then
            If EydEntryFresh(doc, it) Then
                Set r = EydStoryRange(doc, "m", CLng(it("start")), CLng(it("end")))
                If Not r Is Nothing Then MarkNoProof doc, r, "zone"
            Else
                stale = stale + 1
            End If
        End If
    Next it
    began = False
    EydEndMarks
    If scanOn Then EydScanTickEnd
    If stale > 0 Then WriteLog "INFO  EYD: bibliography zone: " & stale & " moved paragraph(s) not marked"
    Exit Sub
Fail:
    en = Err.Number
    ed = Err.Description
    If began Then EydEndMarks True
    If scanOn Then EydScanTickEnd
    WriteLog "WARN  EYD: bibliography zone not marked (" & en & " " & ed & ")"
End Sub

' F51: True when the NoProofing placeholders of the last full check hold at least half of the checkable
' words (npWords over the checked paragraphs and the wholly marked ones, skipWhy data, divided by those
' npWords plus the engine's counted words) and those runs are not SkripsiKit's own (registry). The
' check never removes the user's marks itself (spec 10.8).
Public Function EydMostlyNoProof(ByVal doc As Document) As Boolean
    Dim m As Object, it As Variant, np As Long, w As Long, reg As Object, own As Long
    On Error GoTo Fail
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    For Each it In m("entries")
        If Counted(it) Then
            np = np + CLng(it("npWords"))
            w = w + CLng(it("words"))
        End If
    Next it
    If np = 0 Or np < w Then Exit Function
    Set reg = LoadReg(doc)
    If reg("marks").Count > 0 Then                      ' a paragraph with a run of ours does not count
        For Each it In m("entries")
            If Counted(it) Then
                If CLng(it("npWords")) > 0 Then
                    If HasOwnRun(doc, it, reg) Then own = own + CLng(it("npWords"))
                End If
            End If
        Next it
        np = np - own
        If np = 0 Or np < w Then Exit Function
    End If
    EydMostlyNoProof = True
    Exit Function
Fail:
    EydMostlyNoProof = False
End Function

Private Function Counted(ByVal it As Object) As Boolean
    If it("zone") <> "skip" Then
        Counted = True
    ElseIf it("skipWhy") = "data" Then
        Counted = True
    End If
End Function

' Any NoProofing placeholder (ph kind N) of entry it whose text is in the registry.
Private Function HasOwnRun(ByVal doc As Document, ByVal it As Object, ByVal reg As Object) As Boolean
    Dim g() As String, h() As String, i As Long, r As Range
    g = Split(CStr(it("ph")), ";")
    For i = 0 To UBound(g)
        If Len(g(i)) > 0 Then
            h = Split(g(i), ":")
            If h(3) = "N" Then
                Set r = EydStoryRange(doc, CStr(it("story")), CLng(h(1)), CLng(h(2)))
                If Not r Is Nothing Then
                    If RegHas(reg, r.Text, True) Then HasOwnRun = True: Exit Function
                End If
            End If
        End If
    Next i
End Function

' ---------- "Hapus tanda abaikan" ----------

' Removes every SkripsiKit mark (registry match) in the main text, footnotes and endnotes (R1; headers,
' footers and text boxes are left alone). Only the registry entries a cleared run covered leave the
' registry (review M7): an entry whose run survived (a Find hit that starts with the user's own mark)
' stays; an empty registry is deleted, and so is a registry when no marked run is left at all (re-review
' N1: the user removed the marks, every entry is stale). Without a registry (pasted text) it asks once with the number of
' marked runs in the main text; Yes clears all of them. Returns the number of runs cleared, or -1 when
' the user said No.
Public Function ClearMarks(ByVal doc As Document) As Long
    Dim n As Long, runs As Collection, sr As Range, s2 As Range, en As Long, ed As String, began As Boolean
    Dim found As Long
    If doc Is Nothing Then Exit Function
    On Error GoTo Fail
    If Len(DocVar(doc, NOPROOF_VAR)) = 0 Then
        Set sr = doc.StoryRanges(wdMainTextStory)
        Set runs = FindRuns(sr, sr.Start, sr.End)
        If runs.Count = 0 Then Exit Function
        If Not Ask(T("msg.eyd.clearAllAsk", runs.Count)) Then
            ClearMarks = -1
            Exit Function
        End If
        EydBeginMarks doc, "eyd.clearMarks"
        began = True
        mClearing = True
        n = ClearRuns(sr, runs, Nothing)
    Else
        EydBeginMarks doc, "eyd.clearMarks"
        began = True
        mClearing = True
        For Each sr In doc.StoryRanges
            Select Case sr.StoryType
            Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory
                Set s2 = sr
                Do While Not s2 Is Nothing
                    Set runs = FindRuns(s2, s2.Start, s2.End)
                    found = found + runs.Count
                    n = n + ClearRuns(s2, runs, mReg)
                    Set s2 = s2.NextStoryRange
                Loop
            End Select
        Next sr
        If found = 0 Then                               ' re-review N1: no marked run at all, every
            mRegDrop = True                             ' entry is stale (the user removed the marks)
        Else
            DropHitEntries
        End If
    End If
    began = False
    EydEndMarks
    ClearMarks = n
    Exit Function
Fail:
    en = Err.Number
    ed = Err.Description
    If began Then EydEndMarks True
    Err.Raise en, "ClearMarks", ed
End Function

' The SkripsiKit marks wholly inside [lo, hi) of story sr; the entries they cover leave the registry.
' Opens its own batch.
Public Function EydClearMarksIn(ByVal doc As Document, ByVal sr As Range, ByVal lo As Long, ByVal hi As Long) As Long
    Dim en As Long, ed As String, began As Boolean
    On Error GoTo Fail
    EydBeginMarks doc, "eyd.clearMarks"
    began = True
    mClearing = True
    EydClearMarksIn = ClearRuns(sr, FindRuns(sr, lo, hi), mReg)
    DropHitEntries
    began = False
    EydEndMarks
    Exit Function
Fail:
    en = Err.Number
    ed = Err.Description
    If began Then EydEndMarks True
    Err.Raise en, "EydClearMarksIn", ed
End Function

' Review M7: keeps the registry entries no cleared run covered; none left deletes the registry.
Private Sub DropHitEntries()
    Dim kept As New Collection, e As Variant, i As Long
    If mHit.Count = 0 Then Exit Sub
    For Each e In mReg("marks")
        i = i + 1
        If RegEntryOk(e) And Not mHit.Exists(i) Then kept.Add e
    Next e
    If kept.Count = 0 Then
        mRegDrop = True
    Else
        Set mReg("marks") = kept
        mRegDirty = True
    End If
End Sub

' Notes (mHit) every registry entry the cleared run text covers: equal hash, or its t inside the text
' (adjacent marked runs come back as one hit).
Private Sub NoteHits(ByVal text As String)
    Dim e As Variant, i As Long, h As String
    h = TextHash(text)
    For Each e In mReg("marks")
        i = i + 1
        If RegEntryOk(e) Then
            If CStr(e("h")) = h Then
                mHit(i) = True
            ElseIf Len(CStr(e("t"))) > 0 Then
                If InStr(1, text, CStr(e("t")), vbBinaryCompare) > 0 Then mHit(i) = True
            End If
        End If
    Next e
End Sub

' The marked runs of story sr that lie wholly inside [lo, hi), as Array(start, end). Find.NoProofing
' searches the whole story (never a range inside one run) and every hit is bound-checked; adjacent
' marked runs may come back as one hit. A story that is marked as a whole is one run (Find cannot
' report a run equal to its search range).
Private Function FindRuns(ByVal sr As Range, ByVal lo As Long, ByVal hi As Long) As Collection
    Dim out As New Collection, r As Range, lastEnd As Long, v As Long, en As Long, ed As String
    Set FindRuns = out
    If sr.End <= sr.Start Then Exit Function
    v = sr.NoProofing
    If v <> 0 And v <> WD_UNDEF Then
        If sr.Start >= lo And sr.End <= hi Then out.Add Array(sr.Start, sr.End)
        Exit Function
    End If
    If v = 0 Then Exit Function                         ' nothing marked in the story
    Set r = sr.Duplicate
    On Error GoTo Fail
    With r.Find
        .ClearFormatting
        .Text = ""
        .Replacement.Text = ""
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        .NoProofing = True
    End With
    FailPoint "eyd.marks.find"                          ' test: a Find error leaves the settings reset
    lastEnd = -1
    Do While r.Find.Execute
        If r.End <= r.Start Or r.End <= lastEnd Then Exit Do
        If r.Start >= lo And r.End <= hi Then out.Add Array(r.Start, r.End)
        If r.Start >= hi Then Exit Do
        lastEnd = r.End
        r.Collapse wdCollapseEnd
    Loop
    ResetFind r
    Exit Function
Fail:
    en = Err.Number
    ed = Err.Description
    ResetFind r                                         ' review M5: also when Execute raised
    Err.Raise en, "FindRuns", ed
End Function

' Find settings are shared with the user's Find dialog: the formatting search is cleared again.
Private Sub ResetFind(ByVal r As Range)
    On Error Resume Next
    r.Find.ClearFormatting
    r.Find.Format = False
End Sub

' Clears the runs of story sr whose text is in reg (reg Nothing: every run). The number cleared.
Private Function ClearRuns(ByVal sr As Range, ByVal runs As Collection, ByVal reg As Object) As Long
    Dim x As Variant, r As Range
    For Each x In runs
        Set r = sr.Duplicate
        r.SetRange x(0), x(1)
        If reg Is Nothing Then
            ClearOne r
            ClearRuns = ClearRuns + 1
        ElseIf RegHas(reg, r.Text, False) Then
            NoteHits r.Text
            ClearOne r
            ClearRuns = ClearRuns + 1
        End If
    Next x
End Function

Private Sub ClearOne(ByVal r As Range)
    If r.NoProofing = 0 Then Exit Sub
    OpenWrite
    r.NoProofing = False
    mWritten.Add Array(r.Duplicate, True)
    mWrites = mWrites + 1
End Sub

' ---------- actions ----------

' eyd.skipMark (kind skip, "Lewati pemeriksaan"): marks the selection, or the paragraph of a collapsed
' selection, in the main text, a footnote or an endnote. (eyd.markData is SK_EYD_MarkData, Task 32.)
' A protected document shows msg.eyd.markProtected and changes nothing (F41). The paragraphs it touches
' are re-checked in the model at once, so their findings go (no tick, R3).
Public Function SK_EYD_MarkSelection(ByVal kind As String) As Boolean
    Dim doc As Document, r As Range, st As Long, ed As String, began As Boolean
    If kind <> "skip" Then Exit Function
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    If Documents.Count = 0 Then Exit Function
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.markProtected")
        Exit Function
    End If
    Set r = Selection.Range.Duplicate
    st = r.StoryType
    If st <> wdMainTextStory And st <> wdFootnotesStory And st <> wdEndnotesStory Then
        Notify T("msg.doc.notBody")
        Exit Function
    End If
    If r.End <= r.Start Then Set r = r.Paragraphs(1).Range
    gEydBusy = True
    On Error GoTo Fail
    EydBeginMarks doc, KindLabel(kind)
    began = True
    MarkNoProof doc, r, kind
    began = False
    If EydEndMarks() < 0 Then GoTo Done                 ' taken back; msg.err.command was shown
    SK_EYD_MarkSelection = True
    On Error Resume Next                                ' re-review N2: the mark is set and recorded;
    ReCheckTouched doc, r                               ' a failed model refresh is only logged
    If Err.Number <> 0 Then WriteLog "WARN  EYD: model not refreshed after a mark (" & Err.Number & " " & _
                                     Err.Description & ")"
    On Error GoTo 0
Done:
    EydEndBusy
    Exit Function
Fail:
    ed = Err.Number & " " & Err.Description
    If began Then EydEndMarks True
    WriteLog "ERROR EYD: mark not set (" & ed & ")"
    Notify T("msg.err.command", KindLabel(kind), ed, SK_HomeDir()), True   ' review M4
    Resume Done
End Function

' eyd.clearMarks: ClearMarks on the active document, then the number cleared (nothing after No).
Public Sub EydClearMarksAction()
    Dim doc As Document, n As Long, ed As String
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Sub
    End If
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.markProtected")
        Exit Sub
    End If
    gEydBusy = True
    On Error GoTo Fail
    n = ClearMarks(doc)
    EydEndBusy
    ' Task 25 M8 (Task 27, the cheapest way): a cleared paragraph's engine text changes, so its model entry is
    ' stale and the live tick re-checks it when the cursor reaches it; the tick also forgets what it last saw,
    ' so the paragraph at the cursor is re-checked on the next tick. "Periksa EYD" re-checks them all.
    If n > 0 Then EydLiveDirty
    If n > 0 Then EydPanelRecheck doc                   ' Task 31 (M8): an open panel never lists a stale model
    If n >= 0 Then Notify T("msg.eyd.marksCleared", n)
    Exit Sub
Fail:
    ed = Err.Number & " " & Err.Description
    EydEndBusy
    WriteLog "ERROR EYD: marks not cleared (" & ed & ")"
    Notify T("msg.err.command", "eyd.clearMarks", ed, SK_HomeDir()), True
End Sub

' The model entries of r's story kind that overlap r are re-checked (EydUpdateModel, no length change).
Private Sub ReCheckTouched(ByVal doc As Document, ByVal r As Range)
    ReCheckSpan doc, r.StoryType, r.Start, r.End, New Collection
End Sub

' The model entries of story type st that overlap [lo, hi) (positions before the edits) are re-checked;
' edits (Array(story kind, position before the edit, length change)) move the later entries first.
Private Sub ReCheckSpan(ByVal doc As Document, ByVal st As Long, ByVal lo As Long, ByVal hi As Long, _
                        ByVal edits As Collection)
    Dim m As Object, it As Variant, kind As String, touched As Object
    FailPoint "eyd.mark.recheck"
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Sub
    kind = StoryKind(st)
    Set touched = NewDict()
    For Each it In m("entries")
        If Left$(CStr(it("story")), 1) = kind Then
            If CLng(it("start")) < hi And lo < CLng(it("end")) Then Set touched(CStr(ObjPtr(it))) = it
        End If
    Next it
    If touched.Count > 0 Or edits.Count > 0 Then EydUpdateModel doc, edits, touched
End Sub

Private Function StoryKind(ByVal st As Long) As String
    Select Case st
    Case wdFootnotesStory: StoryKind = "f"
    Case wdEndnotesStory: StoryKind = "e"
    Case Else: StoryKind = "m"
    End Select
End Function

' ---------- "Tandai sebagai kutipan data" (Task 32, spec 10.15) ----------

' eyd.markData without its form (frmEydQuote's Tandai; the test entry). The pieces (DataPieces): the
' selection, the paragraph at a collapsed selection, or every cell of a selection that reaches past one
' table cell, in the main text, a footnote or an endnote. Each piece gets NoProofing and a registry entry of
' kind data; without the ticks nothing else changes (the look stays). italic sets Font.Italic and quotes puts
' a straight double quote before and after each piece, only when ticked, and as tracked changes when Track
' Changes is on (the marks themselves never make a revision, Spike 5). All of it is one undo record
' "SkripsiKit: kutipan data"; the marks batch adds no record of its own inside it (OpenWrite). A failure
' takes everything back (that record undone) and shows msg.err.command. A protected document shows
' msg.eyd.markProtected and changes nothing (F41). The touched model entries are re-checked at once (their
' findings and the data-quote hint go; no tick, R3). False when nothing was marked.
Public Function SK_EYD_MarkData(ByVal italic As Boolean, ByVal quotes As Boolean) As Boolean
    Dim doc As Document, r As Range, st As Long, pieces As Collection, pc As Variant, i As Long
    Dim undoOpen As Boolean, changed As Boolean, began As Boolean, ed As String
    Dim lo As Long, hi As Long, edits As New Collection, kind As String, x As Range
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    If Documents.Count = 0 Then Exit Function
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.markProtected")
        Exit Function
    End If
    Set r = Selection.Range.Duplicate
    st = r.StoryType
    If st <> wdMainTextStory And st <> wdFootnotesStory And st <> wdEndnotesStory Then
        Notify T("msg.doc.notBody")
        Exit Function
    End If
    If r.End <= r.Start Then Set r = r.Paragraphs(1).Range
    On Error GoTo Fail                                  ' review: from the first Word call on
    Set pieces = DataPieces(r)
    If pieces.Count = 0 Then
        Notify T("msg.eyd.dataEmpty")                   ' an empty paragraph: no silent no-op
        Exit Function
    End If
    For Each pc In pieces                               ' a field result (bibliography, TOC) is rebuilt by Word
        If InFieldResult(pc) Then
            Notify T("msg.eyd.dataInField")
            Exit Function
        End If
    Next pc
    lo = pieces(1).Start                                ' the model's positions are the ones before the edits
    hi = pieces(pieces.Count).End
    kind = StoryKind(st)
    If quotes Then
        For Each pc In pieces
            edits.Add Array(kind, CLng(pc.Start), 1)
            edits.Add Array(kind, CLng(pc.End), 1)
        Next pc
    End If
    gEydBusy = True
    ' Review: the record only when there are edits besides the marks; marks alone are the batch's own record
    ' (named "SkripsiKit: kutipan data" as well, OpenWrite), which a failed batch takes back itself.
    If italic Or quotes Then undoOpen = BeginUndo(DATA_UNDO)
    For i = pieces.Count To 1 Step -1                   ' end to start (the ranges follow the inserts anyway)
        Set x = pieces(i)
        If quotes Then
            x.InsertBefore ChrW(QUOTE_CHAR)             ' the range grows to hold the new text
            changed = True
            x.InsertAfter ChrW(QUOTE_CHAR)
        End If
        If italic Then
            x.Font.Italic = True
            changed = True
        End If
    Next i
    FailPoint "eyd.markData"
    EydBeginMarks doc, "eyd.markData"
    began = True
    For Each pc In pieces
        Set x = pc
        MarkNoProof doc, x, "data"
    Next pc
    began = False
    If EydEndMarks() < 0 Then GoTo Cleanup              ' taken back; msg.err.command was shown
    If undoOpen Then EndUndo
    undoOpen = False
    SK_EYD_MarkData = True
    On Error Resume Next                                ' the marks are set and recorded: a failed model
    ReCheckSpan doc, st, lo, hi, edits                  ' refresh is only logged (as SK_EYD_MarkSelection)
    If Err.Number <> 0 Then WriteLog "WARN  EYD: model not refreshed after a data mark (" & Err.Number & " " & _
                                     Err.Description & ")"
    On Error GoTo 0
    GoTo Done
Fail:
    ed = Err.Number & " " & Err.Description
    Resume Cleanup
Cleanup:
    On Error Resume Next
    If began Then EydEndMarks True
    If undoOpen Then
        EndUndo
        If changed Then doc.Undo 1                      ' the quotes and the italics go with the record
    End If
    If Len(ed) > 0 Then
        WriteLog "ERROR EYD: data quote not marked (" & ed & ")"
        Notify T("msg.err.command", "eyd.markData", ed, SK_HomeDir()), True
    End If
Done:
    EydEndBusy
    EydPanelSync                                        ' an open panel follows the model (Task 31)
End Function

' The pieces of a data mark as ranges, in document order: per paragraph of r, the part r covers, without its
' paragraph or cell mark; a paragraph in a table cell that r reaches past gives the whole cell's text
' instead (once per cell). Empty pieces, empty cells and end-of-row marks give nothing.
Private Function DataPieces(ByVal r As Range) As Collection
    Dim out As New Collection, seen As Object, p As Paragraph, pr As Range, c As Range, x As Range
    Set DataPieces = out
    Set seen = NewDict()
    For Each p In r.Paragraphs
        Set pr = p.Range
        Set x = Nothing
        If CBool(pr.Information(wdWithInTable)) Then
            Set c = CellText(pr)
            If Not c Is Nothing Then
                If r.Start >= c.Start And r.End <= c.End Then
                    Set x = Clipped(pr, r)
                Else
                    Set x = c                           ' the selection reaches past this cell: all of it
                End If
            End If
        Else
            Set x = Clipped(pr, r)
        End If
        If Not x Is Nothing Then
            If Not seen.Exists(CStr(x.Start)) Then
                seen(CStr(x.Start)) = True
                out.Add x
            End If
        End If
    Next p
End Function

' The text of the cell pr lies in, without the end-of-cell mark; Nothing for an empty cell or an end-of-row
' mark.
Private Function CellText(ByVal pr As Range) As Range
    Dim c As Range
    On Error GoTo Quit
    Set c = pr.Cells(1).Range.Duplicate
    c.MoveEnd wdCharacter, -1
    If c.End > c.Start Then Set CellText = c
Quit:
End Function

' True when either end of piece x lies inside a field result (or cannot be read: refuse).
Private Function InFieldResult(ByVal x As Range) As Boolean
    Dim e As Range
    InFieldResult = True
    On Error GoTo Quit
    Set e = x.Duplicate
    e.Collapse wdCollapseStart
    If CBool(e.Information(WD_IN_FIELD_RESULT)) Then Exit Function
    Set e = x.Duplicate
    e.Collapse wdCollapseEnd
    If CBool(e.Information(WD_IN_FIELD_RESULT)) Then Exit Function
    InFieldResult = False
Quit:
End Function

' pr clipped to r, without trailing paragraph or cell marks and, in a note, without the leading note reference
' mark and the blanks after it (review: the quote and the italics belong to the note's text); Nothing when
' nothing is left.
Private Function Clipped(ByVal pr As Range, ByVal r As Range) As Range
    Dim x As Range, a As Long, b As Long, c As Long
    a = pr.Start
    b = pr.End
    If a < r.Start Then a = r.Start
    If b > r.End Then b = r.End
    If b <= a Then Exit Function
    Set x = pr.Duplicate
    x.SetRange a, b
    Do While x.End > x.Start
        c = AscW(Right$(x.Text, 1))
        If c <> 13 And c <> 7 Then Exit Do
        If x.MoveEnd(wdCharacter, -1) = 0 Then Exit Do
    Loop
    If x.End > x.Start Then
        If AscW(Left$(x.Text, 1)) = NOTE_REF_CHAR Then
            x.MoveStart wdCharacter, 1
            Do While x.End > x.Start
                c = AscW(Left$(x.Text, 1))
                If c <> 32 And c <> 9 And c <> 160 Then Exit Do
                If x.MoveStart(wdCharacter, 1) = 0 Then Exit Do
            Loop
        End If
    End If
    If x.End > x.Start Then Set Clipped = x
End Function

' ---------- test hooks ----------

' Marks [a, b) of story (1 main, 2 footnotes, 3 endnotes, 7 primary header ...) of the active document
' as kind through MarkNoProof (its own batch); the number of assignments.
Public Function SK_EYD_MarkRange(ByVal story As Long, ByVal a As Long, ByVal b As Long, ByVal kind As String) As Long
    Dim r As Range
    Set r = ActiveDocument.StoryRanges(story).Duplicate
    r.SetRange a, b
    MarkNoProof ActiveDocument, r, kind
    SK_EYD_MarkRange = mLastWrites
End Function

Public Function SK_EYD_ClearMarks() As Long
    SK_EYD_ClearMarks = ClearMarks(ActiveDocument)
End Function

' The registered marks wholly inside [lo, hi) of the main text of the active document.
Public Function SK_EYD_ClearMarksIn(ByVal lo As Long, ByVal hi As Long) As Long
    SK_EYD_ClearMarksIn = EydClearMarksIn(ActiveDocument, ActiveDocument.StoryRanges(wdMainTextStory), lo, hi)
End Function

Public Sub SK_EYD_MarkZones()
    MarkZones ActiveDocument
End Sub

' NoProofing assignments of the last batch of marks.
Public Function SK_EYD_LastMarkWrites() As Long
    SK_EYD_LastMarkWrites = mLastWrites
End Function

' Re-review N3: opens a batch on the active document and leaves it open (a leaked batch), begun ageSeconds
' ago; closeIt True closes the open batch instead. True when a batch is open afterwards.
Public Function SK_EYD_LeakBatch(ByVal ageSeconds As Single, Optional ByVal closeIt As Boolean = False) As Boolean
    If closeIt Then
        If Not mDoc Is Nothing Then EydEndMarks
    Else
        EydBeginMarks ActiveDocument, "eyd.test"
        mBatchAt = Timer - ageSeconds
    End If
    SK_EYD_LeakBatch = Not (mDoc Is Nothing)
End Function

Public Function SK_EYD_MostlyNoProof() As Boolean
    SK_EYD_MostlyNoProof = EydMostlyNoProof(ActiveDocument)
End Function
