Attribute VB_Name = "modEydData"
Option Explicit

' EYD data loader (Task 7). rules.json and the closed-list TSVs are read from <SK_HomeDir()>\eyd;
' each file that is missing (or unreadable) there falls back to its embedded copy in the generated
' module modEmbeddedEyd (F44). The embedded data holds no lexicon (id_ID.dic, en_US.txt) and a slim
' baku.tsv (no catatan, no rujukan_eyd column).
'
' List refs (rules.json "lists" values and rule predicates):
'   "@name"              inline list of rules.json "lists", or the first column of name.tsv
'   "@file:col?k=v"      a filtered column (k=v1|v2 accepts either value; several filters joined by &)
'   "@file:a>b?k=v"      a map list: lower a -> b; "&categoryCol=<col>" keeps that column per entry
' Keys are trimmed, lowercased and have their inner whitespace collapsed to single spaces.

Private mData As Object          ' cached EydData()
Private mDir As String           ' EydDataDir() the cache was loaded from
Private mTsv As Object           ' stem -> Collection of row Dictionaries (this load)
Private mRefs As Object          ' list ref -> resolved Dictionary (refs that are not list names)
Private mCats As Object          ' CStr(ObjPtr(list)) -> Dictionary lowerKey -> category (categoryCol)
Private mMeta As Object          ' UCase rule id -> Dictionary(id, cat, defaultOff) of EydData()
Private mMetaDir As String
Private mKamus As Object         ' lower word -> True (kamus-saya.tsv)
Private mKamusStamp As String
Private mOvWarned As Object      ' profile override warnings already logged (this load)
Private mDepth As Long           ' list ref nesting guard
Private mLex As Object           ' stem -> True: id_ID.dic minus the tidak_baku forms (this load)
Private mEng As Object           ' lower word -> True: en_US.txt (this load)
Private mLexMs As Long           ' milliseconds the lexicon load took (0 = not loaded yet)
Private mKnown As Object         ' lower word -> Boolean: KnownWord memo (this load)
Private mTickA As Long           ' EydLoadTicks: the lexicon loops report mTickA..mTickB % (0, 0 = off)
Private mTickB As Long

' The live tick's chunked load (Task 27, P14; EydLoadStep). mStaging: mData is published but its lists and
' baku are not built yet (EydData then loads everything at once instead).
Private mStaging As Boolean
Private mLs As Long              ' next step (LS_*; 0 = not started)
Private mLsI As Long             ' position inside the step
Private mLsDir As String         ' the data dir the steps belong to
Private mLsSource As String      ' "file" or "embedded"
Private mLsDoc As Object         ' rules.json without its rules (parsed)
Private mLsEls As Collection     ' the rule texts of rules.json, in order
Private mLsRules As Collection   ' the rules parsed so far
Private mLsStems() As String     ' the shipped TSV stems to load
Private mLsTsv As Object         ' stem -> rows, loaded so far
Private mLsText As String        ' the text of the file being loaded
Private mLsPos As Long           ' the lexicon / English text: where the next line starts (1-based)
Private mLsLines() As String     ' the lines of the TSV being loaded
Private mLsHead() As String      ' TSV header of the file being loaded
Private mLsHave As Boolean
Private mLsRows As Collection
Private mLsDict As Object        ' the lexicon (or English list) being built
Private mLsMs As Double          ' work time of the lexicon load so far
Private mLsKeys As Variant       ' list names to resolve
Private mLsBaku As Object        ' the lower tidak_baku forms, left out of the lexicon
Private mLsRule As Object        ' a big rule whose patterns are being parsed
Private mLsPats As Collection    ' ... their texts
Private mLsPatOut As Collection  ' ... the patterns parsed so far
Private mLsStream As Object      ' the lexicon file being read (ADODB.Stream, utf-8)
Private mLsJ As Long             ' line index inside mLsLines / line number in mLsText

Private Const LS_SPLIT As Long = 1
Private Const LS_REST As Long = 2
Private Const LS_RULES As Long = 3
Private Const LS_TSV As Long = 4
Private Const LS_PUBLISH As Long = 5
Private Const LS_LISTS As Long = 6
Private Const LS_BAKU As Long = 7
Private Const LS_LEX_READ As Long = 8
Private Const LS_LEX_LOAD As Long = 9      ' the text converted in parts (ReadTextUtf8 of 450 KB: about 60 ms)
Private Const LS_LEX As Long = 10
Private Const LS_ENG_READ As Long = 11
Private Const LS_ENG_LOAD As Long = 12
Private Const LS_ENG As Long = 13
Private Const LS_MISC As Long = 14
Private Const LS_COMPILE As Long = 15
Private Const LS_DONE As Long = 16
Private Const RULE_HEAVY As Long = 1000   ' a longer rule text is parsed pattern by pattern (SP-04: 37 objects,
                                          ' about 60 ms in one parse)
' Task 35 (P14): the stage times of the last full check (SK_EYD_CheckInfo "stages"; reset when EydParagraphs
' starts): extraction (EydParagraphs), tokenize and match (EydCheckText), map (engine offset -> story position).
Public Const EYD_ST_EXTRACT As Long = 1
Public Const EYD_ST_TOKENIZE As Long = 2
Public Const EYD_ST_MATCH As Long = 3
Public Const EYD_ST_MAP As Long = 4
Private Const EYD_ST_N As Long = 4
Private Const LS_CHARS As Long = 60000    ' characters of a lexicon file converted per unit
Private Const LS_LINES As Long = 400  ' lexicon lines per unit (read with InStr: a Split of 60,000 lines,
                                      ' and freeing them, cost 50-100 ms in one go)

' The one place that names the affixes KnownWord strips. Suffixes: at most one of group 1, then at
' most one of group 2. Prefixes: at most two, any of the list.
Private Const AFX_SUF1 As String = "nya lah kah pun ku mu"
Private Const AFX_SUF2 As String = "kan an i"
Private Const AFX_PRE As String = "di ke se ter ber be bel per pe me mem men meng meny menge pem pen peng peny penge"
Private mSuf1() As String
Private mSuf2() As String
Private mPre() As String
Private mAffixOk As Boolean
Private mStMs(1 To EYD_ST_N) As Double   ' EydStageAdd: milliseconds per stage since EydStageReset

' True when rules, lists and both lexicons are loaded for the current data dir (a check is warm).
Public Function EydDataWarm() As Boolean
    If mData Is Nothing Or mStaging Then Exit Function
    If mDir <> EydDataDir() Then Exit Function
    If mLex Is Nothing Or mEng Is Nothing Then Exit Function
    EydDataWarm = True
End Function

' P14 (Task 23): while a cold check loads, EydLexicon and EydEnglish call EydLoadTick (modEyd) with a
' percentage from a to b about every 10 % of their lines; EydLoadTicks 0, 0 switches it off.
Public Sub EydLoadTicks(ByVal a As Long, ByVal b As Long)
    mTickA = a
    mTickB = b
End Sub

Private Sub LoadTick(ByVal i As Long, ByVal n As Long)
    If mTickB <= 0 Or n <= 0 Then Exit Sub
    If i Mod (n \ 10 + 1) <> 0 Then Exit Sub
    EydLoadTick mTickA + ((mTickB - mTickA) * i) \ n
End Sub

Public Function EydDataDir() As String
    EydDataDir = SK_HomeDir() & "\eyd"
End Function

Public Sub SK_EYD_Reload()
    Set mData = Nothing
    Set mTsv = Nothing
    Set mRefs = Nothing
    Set mCats = Nothing
    Set mLex = Nothing
    Set mEng = Nothing
    mLexMs = 0
    Set mKnown = Nothing
    Set mMeta = Nothing
    Set mKamus = Nothing
    Set mOvWarned = Nothing
    mDir = ""
    LiveLoadReset
End Sub

' Keys: "rules" (Collection, file order = priority), "lists" (name -> Dictionary), "baku" (lower
' tidak_baku -> row), "bakuPhrases" (first word -> Collection of rows), "settings", "source"
' ("file" or "embedded"), "version", "eydBase", "listDefs" (the raw rules.json "lists").
Public Function EydData() As Object
    If mStaging Then                    ' the live tick's chunked load is half way: load it all now
        LiveLoadReset
        Set mData = Nothing
    End If
    If Not mData Is Nothing Then
        If mDir = EydDataDir() Then
            Set EydData = mData
            Exit Function
        End If
    End If
    LoadEydData
    Set EydData = mData
End Function

Public Function EydList(ByVal ref As String) As Object
    Dim d As Object, key As String
    Set d = EydData()
    key = Trim$(ref)
    If Left$(key, 1) <> "@" Then key = "@" & key
    If d("lists").Exists(Mid$(key, 2)) Then
        Set EydList = d("lists")(Mid$(key, 2))
        Exit Function
    End If
    If mRefs.Exists(key) Then
        Set EydList = mRefs(key)
        Exit Function
    End If
    mDepth = 0
    Set EydList = ResolveList(key)
    Set mRefs(key) = EydList
End Function

' Category per entry of a map list declared with &categoryCol= (empty Dictionary otherwise).
Public Function EydListCategories(ByVal ref As String) As Object
    Dim lst As Object, k As String
    Set lst = EydList(ref)
    k = CStr(ObjPtr(lst))
    If mCats.Exists(k) Then
        Set EydListCategories = mCats(k)
    Else
        Set EydListCategories = NewDict()
    End If
End Function

' Rows of <EydDataDir()>\<stem>.tsv, or of the embedded copy; Nothing when neither exists.
Public Function EydTsv(ByVal stem As String) As Collection
    Dim path As String, text As String, ok As Boolean, j As Object
    If mData Is Nothing Then EydData
    If mTsv.Exists(stem) Then
        Set EydTsv = mTsv(stem)
        Exit Function
    End If
    path = mDir & "\" & stem & ".tsv"
    If FileExists(path) Then
        On Error Resume Next
        text = ReadTextUtf8(path)
        ok = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
        If ok Then
            Set EydTsv = ReadTsvText(text)
        Else
            WriteLog "WARN  EYD: unreadable, embedded copy used: " & path
        End If
    End If
    If EydTsv Is Nothing Then
        Set j = ParseJsonObject(EmbeddedEydJson("eyd/" & stem))
        If Not j Is Nothing Then
            If j.Exists("tsv") Then Set EydTsv = ReadTsvText(CStr(j("tsv")))
        End If
    End If
    If Not EydTsv Is Nothing Then Set mTsv(stem) = EydTsv
End Function

' TSV text -> Collection of Dictionaries keyed by the header. Lines starting with "#" and blank lines
' are skipped; the first other line is the header; CRLF and LF both work; cells are trimmed.
Public Function ReadTsvText(ByVal text As String) As Collection
    Dim out As New Collection, lines() As String, i As Long, head() As String, haveHead As Boolean
    Set ReadTsvText = out
    If Len(text) = 0 Then Exit Function
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        TsvLine lines(i), head, haveHead, out
    Next i
End Function

' One line of a TSV text (ReadTsvText and the live tick's chunked load): the header, or a row added to out.
Private Sub TsvLine(ByVal line As String, ByRef head() As String, ByRef haveHead As Boolean, ByVal out As Collection)
    Dim cells() As String, j As Long, row As Object
    If Right$(line, 1) = vbCr Then line = Left$(line, Len(line) - 1)
    If Len(Trim$(line)) = 0 Then Exit Sub
    If Left$(line, 1) = "#" Then Exit Sub
    cells = Split(line, vbTab)
    If Not haveHead Then
        head = cells
        For j = 0 To UBound(head)
            head(j) = Trim$(head(j))
        Next j
        haveHead = True
        Exit Sub
    End If
    Set row = NewDict()
    For j = 0 To UBound(head)
        If j <= UBound(cells) Then row(head(j)) = Trim$(cells(j)) Else row(head(j)) = ""
    Next j
    out.Add row
End Sub

Public Function SK_EYD_DataInfo() As String
    Dim d As Object, o As Object
    Set d = EydData()
    Set o = NewDict()
    o("source") = d("source")
    o("rules") = d("rules").Count
    o("baku") = d("baku").Count
    o("lists") = d("lists").Count
    o("lexicon") = 0
    If Not mLex Is Nothing Then o("lexicon") = mLex.Count
    o("lexMs") = mLexMs
    o("off") = LexOffIds(d)
    SK_EYD_DataInfo = JsonConverter.ConvertToJson(o)
End Function

' ---------- stage times (Task 35, P14) ----------

' Only while the checker works (gEydBusy: a full check, or Apply re-checking a paragraph): the stages
' describe the last full check (and what Apply re-checked after it), never the test hooks or the live tick.
Public Sub EydStageReset()
    Dim i As Long
    If Not gEydBusy Then Exit Sub
    For i = 1 To EYD_ST_N
        mStMs(i) = 0#
    Next i
End Sub

Public Sub EydStageAdd(ByVal stage As Long, ByVal ms As Double)
    If Not gEydBusy Then Exit Sub
    If stage >= 1 And stage <= EYD_ST_N Then mStMs(stage) = mStMs(stage) + ms
End Sub

Private Function StageDict() As Object
    Dim s As Object
    Set s = NewDict()
    s("extractMs") = Round(mStMs(EYD_ST_EXTRACT), 1)
    s("tokenizeMs") = Round(mStMs(EYD_ST_TOKENIZE), 1)
    s("matchMs") = Round(mStMs(EYD_ST_MATCH), 1)
    s("mapMs") = Round(mStMs(EYD_ST_MAP), 1)
    Set StageDict = s
End Function

' test hook (Task 35): one full check of the active document (EydCheckDocument, as SK_EYD_CheckDoc) without
' the findings JSON: {ms, complete, findings, stages}; "null" while a check is running.
Public Function SK_EYD_CheckInfo() As String
    Dim res As Object, o As Object
    Set res = EydCheckDocument(ActiveDocument)
    If res Is Nothing Then SK_EYD_CheckInfo = "null": Exit Function
    Set o = NewDict()
    o("ms") = res("ms")
    o("complete") = res("complete")
    o("findings") = res("findings").Count
    Set o("stages") = StageDict()
    SK_EYD_CheckInfo = JsonConverter.ConvertToJson(o)
End Function

' test hook (Task 35 review): {countMs, count, rowsMs, rows} of one ribbon count (EydFindingCount) and of the
' panel's rows (EydPanelRows, the model part of a refill) for the active document.
Public Function SK_EYD_HintCost() As String
    Dim o As Object, t As Double, n As Long, rows As Collection
    Set o = NewDict()
    t = EydNowMs()
    n = EydFindingCount(ActiveDocument)
    o("countMs") = Round(EydNowMs() - t, 1)
    o("count") = n
    t = EydNowMs()
    Set rows = EydPanelRows(ActiveDocument)
    o("rowsMs") = Round(EydNowMs() - t, 1)
    o("rows") = rows.Count
    SK_EYD_HintCost = JsonConverter.ConvertToJson(o)
End Function

' test hook: a resolved list (or its categories) as JSON
Public Function SK_EYD_ListJson(ByVal ref As String, Optional ByVal categories As Boolean = False) As String
    If categories Then
        SK_EYD_ListJson = JsonConverter.ConvertToJson(EydListCategories(ref))
    Else
        SK_EYD_ListJson = JsonConverter.ConvertToJson(EydList(ref))
    End If
End Function

' test hook: the rules.json "settings" block as loaded
Public Function SK_EYD_SettingsJson() As String
    SK_EYD_SettingsJson = JsonConverter.ConvertToJson(EydData()("settings"))
End Function

' ---------- lexicons (Task 10) ----------

' False when id_ID.dic is missing from the data dir (the lexicons are not embedded), unreadable or
' empty: the loaded lexicon holds no stems. Rules that need the lexicon (EydRuleNeedsLex) are then
' switched off and listed in SK_EYD_DataInfo "off". Loads the lexicon on the first call.
Public Function LexiconAvailable() As Boolean
    LexiconAvailable = (EydLexicon().Count > 0)
End Function

' A rule needs the lexicon when it says "lexical": true (a native) or any predicate of its patterns
' holds a "lex" key.
Public Function EydRuleNeedsLex(ByVal rule As Object) As Boolean
    Dim pj As Variant, key As Variant
    If rule.Exists("lexical") Then
        If CBool(rule("lexical")) Then EydRuleNeedsLex = True: Exit Function
    End If
    If Not rule.Exists("patterns") Then Exit Function
    If Not IsObject(rule("patterns")) Then Exit Function
    For Each pj In rule("patterns")
        If IsObject(pj) Then
            For Each key In Array("match", "before", "notBefore", "notAfter")
                If pj.Exists(key) Then
                    If IsObject(pj(key)) Then
                        If SeqHasLex(pj(key)) Then EydRuleNeedsLex = True: Exit Function
                    End If
                End If
            Next key
        End If
    Next pj
End Function

Private Function SeqHasLex(ByVal seq As Object) As Boolean
    Dim pr As Variant
    If Not IsObject(seq) Then Exit Function
    For Each pr In seq
        If IsObject(pr) Then
            If pr.Exists("lex") Then SeqHasLex = True: Exit Function
        End If
    Next pr
End Function

' comma-joined ids of the rules that are off for want of the lexicon ("" when none)
Private Function LexOffIds(ByVal d As Object) As String
    Dim r As Variant
    If LexiconAvailable() Then Exit Function
    For Each r In d("rules")
        If IsObject(r) Then
            If EydRuleNeedsLex(r) Then
                If Len(LexOffIds) > 0 Then LexOffIds = LexOffIds & ","
                LexOffIds = LexOffIds & CStr(r("id"))
            End If
        End If
    Next r
End Function

' stem -> True. id_ID.dic: first line is a count, the stem is the text before "/", lowercased;
' affix lines ("-an") are skipped; every lower tidak_baku of baku.tsv is removed.
Public Function EydLexicon() As Object
    Dim t0 As Single, path As String, text As String, lines() As String, i As Long, line As String
    Dim p As Long, d As Object, k As Variant
    EydData
    If Not mLex Is Nothing Then
        Set EydLexicon = mLex
        Exit Function
    End If
    t0 = Timer
    Set d = NewDict()
    d.CompareMode = vbBinaryCompare
    If FileExists(mDir & "\id_ID.dic") Then
        path = mDir & "\id_ID.dic"
        On Error Resume Next
        text = ReadTextUtf8(path)
        If Err.Number <> 0 Then text = "": WriteLog "WARN  EYD: id_ID.dic unreadable: " & path
        Err.Clear
        On Error GoTo 0
        lines = Split(text, vbLf)
        For i = 1 To UBound(lines)
            If mTickB > 0 Then LoadTick i, UBound(lines)
            line = DicStem(lines(i))
            If Len(line) > 0 Then d(line) = True
        Next i
        For Each k In mData("baku").Keys
            If d.Exists(k) Then d.Remove k
        Next k
    End If
    Set mLex = d
    mLexMs = CLng((Timer - t0) * 1000)
    If mLexMs < 0 Then mLexMs = mLexMs + 86400000
    WriteLog "INFO  EYD: lexicon " & d.Count & " stems in " & mLexMs & " ms"
    Set EydLexicon = mLex
End Function

' lower word -> True (en_US.txt); empty when the file is missing
Public Function EydEnglish() As Object
    Dim path As String, text As String, lines() As String, i As Long, line As String, d As Object
    EydData
    If Not mEng Is Nothing Then
        Set EydEnglish = mEng
        Exit Function
    End If
    Set d = NewDict()
    d.CompareMode = vbBinaryCompare
    path = mDir & "\en_US.txt"
    If FileExists(path) Then
        On Error Resume Next
        text = ReadTextUtf8(path)
        If Err.Number <> 0 Then text = "": WriteLog "WARN  EYD: en_US.txt unreadable: " & path
        Err.Clear
        On Error GoTo 0
        lines = Split(text, vbLf)
        For i = 0 To UBound(lines)
            If mTickB > 0 Then LoadTick i, UBound(lines)
            line = EngWord(lines(i))
            If Len(line) > 0 Then d(line) = True
        Next i
    End If
    Set mEng = d
    Set EydEnglish = mEng
End Function

' ---------- the live tick's chunked load (Task 27, P14) ----------

' The live check never blocks typing with a cold load: each tick runs one slice (EydLoadStep) and
' reschedules. The steps build what LoadEydData, EydLexicon, EydEnglish and the rule compile build, in this
' order: rules.json split into its rules (one text scan), the rules parsed one by one, the shipped TSVs
' line by line, the data published (mStaging while its lists and baku are built), the lexicon and the
' English lines in blocks, kamus saya, then the rules compiled one by one (EydCompileStep). A file read, a
' split or a compile slice is a unit of its own and ends the slice. Anything unusual (an unreadable file,
' malformed JSON) is left to the one-go loaders, which log it as they always do.

' True when a check needs no load: rules, lists, both lexicons and the compiled rule index are ready.
Public Function EydLiveReady() As Boolean
    If Not EydDataWarm() Then Exit Function
    EydLiveReady = EydRulesReady(mData)
End Function

' One slice of the cold load; True when everything is loaded. No unit starts after untilMs (EydNowMs).
Public Function EydLoadStep(ByVal untilMs As Double) As Boolean
    On Error GoTo Fail
    If mLs <> 0 And mLsDir <> EydDataDir() Then LiveLoadReset
    Do
        If mLs = 0 Then mLs = FirstLiveStep()
        If mLs = LS_DONE Then
            EydLoadStep = EydLiveReady()
            If Not EydLoadStep Then LiveLoadReset       ' unloaded meanwhile: start again on the next tick
            Exit Function
        End If
        If LiveUnit(untilMs) Then Exit Function
        If EydNowMs() >= untilMs Then Exit Function
        If HeavyStep(mLs) Then Exit Function            ' a heavy unit starts a slice, never ends one
    Loop
Fail:
    WriteLog "WARN  EYD: live load step " & mLs & " stopped (" & Err.Number & " " & Err.Description & _
             "); the rest is loaded in one go"
    LiveLoadAll
    EydLoadStep = EydLiveReady()
End Function

' Steps whose unit is a file read, a split, a JSON parse of the rest of rules.json or a compile slice: each
' runs first in its slice.
Private Function HeavyStep(ByVal st As Long) As Boolean
    Select Case st
    Case LS_SPLIT, LS_REST, LS_LEX_READ, LS_ENG_READ, LS_COMPILE
        HeavyStep = True
    Case LS_TSV
        HeavyStep = mLsRows Is Nothing                  ' opening the next TSV file
    End Select
End Function

' test hook: "step|i|j|pos|text length" of the live load (step 0 = not started)
Public Function SK_EYD_LoadDebug() As String
    SK_EYD_LoadDebug = mLs & "|" & mLsI & "|" & mLsJ & "|" & mLsPos & "|" & Len(mLsText)
End Function

' Forgets the steps; a published but half-built mData (mStaging) is dropped too.
Private Sub LiveLoadReset()
    If mStaging Then Set mData = Nothing
    mStaging = False
    mLs = 0
    mLsI = 0
    mLsJ = 0
    mLsDir = ""
    Set mLsDoc = Nothing
    Set mLsEls = Nothing
    Set mLsRules = Nothing
    Set mLsTsv = Nothing
    Set mLsRows = Nothing
    Set mLsDict = Nothing
    Set mLsBaku = Nothing
    Set mLsRule = Nothing
    Set mLsPats = Nothing
    Set mLsPatOut = Nothing
    If Not mLsStream Is Nothing Then
        On Error Resume Next
        mLsStream.Close
        On Error GoTo 0
        Set mLsStream = Nothing
    End If
    mLsText = ""
    Erase mLsLines
    mLsHave = False
End Sub

Private Function FirstLiveStep() As Long
    mLsDir = EydDataDir()
    If mData Is Nothing Or mDir <> mLsDir Then
        FirstLiveStep = LS_SPLIT
    ElseIf mLex Is Nothing Then
        FirstLiveStep = LS_LEX_READ
    ElseIf mEng Is Nothing Then
        FirstLiveStep = LS_ENG_READ
    Else
        FirstLiveStep = LS_MISC
    End If
End Function

' The one-go fallback: what ColdLoad loads, without progress.
Private Sub LiveLoadAll()
    Dim scratch As Object
    On Error Resume Next
    LiveLoadReset
    EydData
    EydLexicon
    EydEnglish
    KamusSaya
    EydList "@pustaka-judul"
    Set scratch = NewDict()
    EydCheckText "", scratch                            ' compiles the rule index
    mLsDir = EydDataDir()
    mLs = LS_DONE
End Sub

' One unit of the current step; True when it was heavy (a file read, a split, a compile slice) and the
' slice ends with it.
Private Function LiveUnit(ByVal untilMs As Double) As Boolean
    Dim path As String, txt As String, o As Object, t As Double
    Select Case mLs
    Case LS_SPLIT
        path = mLsDir & "\rules.json"
        If FileExists(path) Then
            mLsSource = "file"
            mLsText = ReadTextUtf8(path)                ' an error ends the steps: the one-go load logs it
        Else
            mLsSource = "embedded"
            mLsText = EmbeddedEydJson("eyd/rules")
        End If
        Set mLsEls = New Collection
        If Not ArraySplit(mLsText, "rules", mLsEls) Then Err.Raise vbObjectError + 640, "EydLoadStep", "rules.json has no rules array"
        mLs = LS_REST
        LiveUnit = True
    Case LS_REST
        Set mLsDoc = ValidRules(ParseJsonObject(mLsText))   ' the text without its rules ("rules": [])
        mLsText = ""
        If mLsDoc Is Nothing Then Err.Raise vbObjectError + 641, "EydLoadStep", "rules.json unreadable"
        Set mLsRules = New Collection
        mLsI = 0
        mLs = LS_RULES
    Case LS_RULES
        If Not mLsRule Is Nothing Then                  ' one pattern of a big rule
            Set o = ParseJsonObject(CStr(mLsPats(mLsPatOut.Count + 1)))
            If o Is Nothing Then Err.Raise vbObjectError + 643, "EydLoadStep", "rule " & mLsI & " pattern unreadable"
            mLsPatOut.Add o
            If mLsPatOut.Count >= mLsPats.Count Then RuleDone
        ElseIf mLsI < mLsEls.Count Then
            mLsI = mLsI + 1
            txt = CStr(mLsEls(mLsI))
            Set mLsPats = New Collection
            If Len(txt) > RULE_HEAVY Then
                If Not ArraySplit(txt, "patterns", mLsPats) Then Set mLsPats = New Collection
            End If
            Set o = ParseJsonObject(txt)               ' a big rule without its patterns (they follow one by one)
            If o Is Nothing Then Err.Raise vbObjectError + 642, "EydLoadStep", "rule " & mLsI & " unreadable"
            If mLsPats.Count > 0 Then
                Set mLsRule = o
                Set mLsPatOut = New Collection
            Else
                mLsRules.Add o
            End If
        Else
            Set mLsEls = Nothing
            mLsStems = TsvStems()
            Set mLsTsv = NewDict()
            Set mLsRows = Nothing
            mLsI = 0
            mLs = LS_TSV
        End If
    Case LS_TSV
        If mLsI > UBound(mLsStems) Then
            mLs = LS_PUBLISH
        ElseIf mLsRows Is Nothing Then
            If LiveTsvOpen(mLsStems(mLsI)) Then
                Set mLsRows = New Collection
                mLsHave = False
                mLsJ = 0
            Else
                mLsI = mLsI + 1                         ' neither a file nor an embedded copy
            End If
        Else
            TsvLine mLsLines(mLsJ), mLsHead, mLsHave, mLsRows
            mLsJ = mLsJ + 1
            If mLsJ > UBound(mLsLines) Then
                Set mLsTsv(mLsStems(mLsI)) = mLsRows
                Set mLsRows = Nothing
                Erase mLsLines
                mLsI = mLsI + 1
            End If
        End If
    Case LS_PUBLISH
        LivePublish
    Case LS_LISTS
        If mLsI > UBound(mLsKeys) Then
            mLs = LS_BAKU
        Else
            mDepth = 0
            Set mData("lists")(CStr(mLsKeys(mLsI))) = ResolveList("@" & CStr(mLsKeys(mLsI)))
            mLsI = mLsI + 1
        End If
    Case LS_BAKU
        BuildBaku mData
        mStaging = False
        mLs = LS_LEX_READ
    Case LS_LEX_READ, LS_ENG_READ
        If mLs = LS_LEX_READ And Not mLex Is Nothing Then
            mLs = LS_ENG_READ
        ElseIf mLs = LS_ENG_READ And Not mEng Is Nothing Then
            mLs = LS_MISC
        Else
            t = EydNowMs()
            If mLs = LS_LEX_READ Then path = mDir & "\id_ID.dic" Else path = mDir & "\en_US.txt"
            mLsText = ""
            Set mLsStream = Nothing
            If FileExists(path) Then                    ' as ReadTextUtf8, in parts (LS_*_LOAD)
                Set mLsStream = CreateObject("ADODB.Stream")
                mLsStream.Type = 2
                mLsStream.Charset = "utf-8"
                mLsStream.Open
                mLsStream.LoadFromFile path             ' an error ends the steps: the one-go load logs it
            End If
            Set mLsDict = NewDict()
            mLsDict.CompareMode = vbBinaryCompare
            mLsPos = 1
            mLsJ = 0                                    ' line number (id_ID.dic: line 0 is the count)
            Set mLsBaku = mData("baku")
            If mLs = LS_LEX_READ Then mLs = LS_LEX_LOAD Else mLs = LS_ENG_LOAD
            If mLs = LS_LEX_LOAD Then mLsMs = EydNowMs() - t
            LiveUnit = True
        End If
    Case LS_LEX_LOAD, LS_ENG_LOAD
        t = EydNowMs()
        If LoadPart() Then
            If mLs = LS_LEX_LOAD Then mLs = LS_LEX Else mLs = LS_ENG
        End If
        If mLs = LS_LEX_LOAD Or mLs = LS_LEX Then mLsMs = mLsMs + EydNowMs() - t
    Case LS_LEX
        If Not mLex Is Nothing Then                     ' a full check loaded it meanwhile
            mLsText = ""
            mLs = LS_ENG_READ
        Else
            t = EydNowMs()
            LexLines
            mLsMs = mLsMs + EydNowMs() - t
        End If
    Case LS_ENG
        If Not mEng Is Nothing Then
            mLsText = ""
            mLs = LS_MISC
        Else
            EngLines
        End If
    Case LS_MISC
        KamusSaya
        EydList "@pustaka-judul"
        mLs = LS_COMPILE
    Case LS_COMPILE
        If EydCompileStep(mData, untilMs) Then mLs = LS_DONE
        LiveUnit = True
    End Select
End Function

' The shipped TSV stems (the embedded copies; a file in the data dir overrides each one).
Private Function TsvStems() As String()
    Dim keys() As String, out() As String, i As Long, n As Long
    keys = Split(SK_EmbeddedEydKeys(), "|")
    ReDim out(0 To UBound(keys))
    n = -1
    For i = 0 To UBound(keys)
        If keys(i) <> "eyd/rules" And Left$(keys(i), 4) = "eyd/" Then
            n = n + 1
            out(n) = Mid$(keys(i), 5)
        End If
    Next i
    If n < 0 Then
        ReDim out(0 To 0)
        out(0) = "baku"
    Else
        ReDim Preserve out(0 To n)
    End If
    TsvStems = out
End Function

' The lines of stem's TSV into mLsLines, as EydTsv finds it (file first, then the embedded copy). False when
' there is neither.
Private Function LiveTsvOpen(ByVal stem As String) As Boolean
    Dim path As String, text As String, j As Object
    path = mLsDir & "\" & stem & ".tsv"
    If FileExists(path) Then
        text = ReadTextUtf8(path)                       ' an error ends the steps (EydTsv logs it later)
    Else
        Set j = ParseJsonObject(EmbeddedEydJson("eyd/" & stem))
        If j Is Nothing Then Exit Function
        If Not j.Exists("tsv") Then Exit Function
        text = CStr(j("tsv"))
    End If
    mLsLines = Split(text, vbLf)
    If UBound(mLsLines) < 0 Then Exit Function
    LiveTsvOpen = True
End Function

' The rules and TSVs become the loaded data (as LoadEydData leaves it); lists and baku follow in steps.
Private Sub LivePublish()
    Dim d As Object, doc As Object
    Set doc = mLsDoc
    Set mTsv = mLsTsv
    Set mLsTsv = Nothing
    Set mRefs = NewDict()
    Set mCats = NewDict()
    mDir = mLsDir
    Set mLex = Nothing
    Set mEng = Nothing
    mLexMs = 0
    Set mKnown = Nothing
    Set d = NewDict()
    d("source") = mLsSource
    Set d("rules") = mLsRules
    If doc.Exists("version") Then d("version") = doc("version") Else d("version") = 0
    If doc.Exists("eydBase") Then d("eydBase") = CStr(doc("eydBase")) Else d("eydBase") = ""
    Set d("settings") = ObjOr(doc, "settings")
    Set d("listDefs") = ObjOr(doc, "lists")
    Set d("lists") = NewDict()
    Set mLsDoc = Nothing
    Set mLsRules = Nothing
    Set mData = d
    mStaging = True
    mLsKeys = d("listDefs").Keys
    mLsI = 0
    mLs = LS_LISTS
End Sub

' One part of the open lexicon stream appended to mLsText; True when the file is read (BOM dropped, as
' ReadTextUtf8 does).
Private Function LoadPart() As Boolean
    Dim v As Variant
    If mLsStream Is Nothing Then LoadPart = True: Exit Function
    v = mLsStream.ReadText(LS_CHARS)
    If Not IsNull(v) Then
        If Len(mLsText) = 0 And Len(v) > 0 Then
            If AscW(Left$(v, 1)) = &HFEFF Then v = Mid$(v, 2)
        End If
        mLsText = mLsText & v
    End If
    If mLsStream.EOS Then
        mLsStream.Close
        Set mLsStream = Nothing
        LoadPart = True
    End If
End Function

' A big rule's patterns are all parsed: it joins the rules.
Private Sub RuleDone()
    Set mLsRule("patterns") = mLsPatOut
    mLsRules.Add mLsRule
    Set mLsRule = Nothing
    Set mLsPatOut = Nothing
    Set mLsPats = Nothing
End Sub

' The next line of mLsText (without its LF); False at the end.
Private Function NextLine(ByRef line As String) As Boolean
    Dim q As Long
    If mLsPos > Len(mLsText) Then Exit Function
    q = InStr(mLsPos, mLsText, vbLf)
    If q = 0 Then q = Len(mLsText) + 1
    line = Mid$(mLsText, mLsPos, q - mLsPos)
    mLsPos = q + 1
    mLsJ = mLsJ + 1
    NextLine = True
End Function

' One block of id_ID.dic lines (as EydLexicon reads them, the tidak_baku forms left out as it removes them:
' removing 300 keys from the finished 46,000-key Dictionary took about 100 ms); after the last, the lexicon
' is published.
Private Sub LexLines()
    Dim i As Long, line As String
    For i = 1 To LS_LINES
        If Not NextLine(line) Then Exit For
        If mLsJ > 1 Then                                ' line 1 is the count
            line = DicStem(line)
            If Len(line) > 0 Then
                If Not mLsBaku.Exists(line) Then mLsDict(line) = True
            End If
        End If
    Next i
    If mLsPos <= Len(mLsText) Then Exit Sub
    mLsText = ""
    Set mLsBaku = Nothing
    Set mLex = mLsDict
    Set mLsDict = Nothing
    mLexMs = CLng(mLsMs)
    WriteLog "INFO  EYD: lexicon " & mLex.Count & " stems in " & mLexMs & " ms (live, in steps)"
    mLs = LS_ENG_READ
End Sub

' One block of en_US.txt lines (as EydEnglish reads them); after the last, the list is published.
Private Sub EngLines()
    Dim i As Long, line As String
    For i = 1 To LS_LINES
        If Not NextLine(line) Then Exit For
        line = EngWord(line)
        If Len(line) > 0 Then mLsDict(line) = True
    Next i
    If mLsPos <= Len(mLsText) Then Exit Sub
    mLsText = ""
    Set mEng = mLsDict
    Set mLsDict = Nothing
    mLs = LS_MISC
End Sub

' JSON object text -> the texts of the elements of its top-level array member key (els, in order); text keeps
' everything else, with key: []. One scan over the UTF-16 code units: strings (with escapes) are skipped,
' brackets counted. False when there is no such top-level array (rules.json "rules", a rule's "patterns").
Private Function ArraySplit(ByRef text As String, ByVal key As String, ByVal els As Collection) As Boolean
    Dim b() As Byte, n As Long, i As Long, c As Long, depth As Long, inS As Boolean, esc As Boolean
    Dim sS As Long, sE As Long, curKey As String, arrS As Long, arrE As Long, elAt As Long, capt As Boolean
    If Len(text) = 0 Then Exit Function
    b = text
    n = (UBound(b) + 1) \ 2
    arrS = -1
    arrE = -1
    elAt = -1
    For i = 0 To n - 1
        c = b(2 * i) + 256& * b(2 * i + 1)
        If inS Then
            If esc Then
                esc = False
            ElseIf c = 92 Then                          ' \
                esc = True
            ElseIf c = 34 Then                          ' "
                inS = False
                sE = i
            End If
        Else
            Select Case c
            Case 34
                If capt And depth = 2 And elAt < 0 Then elAt = i
                inS = True
                sS = i
            Case 58                                     ' :
                If depth = 1 Then curKey = Mid$(text, sS + 2, sE - sS - 1)
            Case 44                                     ' ,
                If depth = 1 Then curKey = ""
                If capt And depth = 2 Then
                    If elAt >= 0 Then els.Add Mid$(text, elAt + 1, i - elAt)
                    elAt = -1
                End If
            Case 123, 91                                ' { [
                If capt And depth = 2 And elAt < 0 Then elAt = i
                depth = depth + 1
                If depth = 2 And c = 91 And arrS < 0 And curKey = key Then
                    capt = True
                    arrS = i
                    elAt = -1
                End If
            Case 125, 93                                ' } ]
                depth = depth - 1
                If capt And depth = 1 Then
                    If elAt >= 0 Then els.Add Mid$(text, elAt + 1, i - elAt)
                    elAt = -1
                    capt = False
                    arrE = i
                End If
            Case 32, 9, 10, 13
            Case Else
                If capt And depth = 2 And elAt < 0 Then elAt = i
            End Select
        End If
    Next i
    If arrS < 0 Or arrE < 0 Then Exit Function
    text = Left$(text, arrS + 1) & Mid$(text, arrE + 1)
    ArraySplit = True
End Function

' The lower-case stem of an id_ID.dic line (the text before "/"), or "" for an empty or affix ("-an") line.
Private Function DicStem(ByVal line As String) As String
    Dim p As Long
    p = InStr(line, "/")
    If p > 0 Then line = Left$(line, p - 1)
    If Right$(line, 1) = vbCr Then line = Left$(line, Len(line) - 1)
    If Len(line) = 0 Then Exit Function
    If Left$(line, 1) = "-" Then Exit Function
    DicStem = LCase$(line)
End Function

' The lower-case word of an en_US.txt line ("" for an empty one).
Private Function EngWord(ByVal line As String) As String
    If Right$(line, 1) = vbCr Then line = Left$(line, Len(line) - 1)
    EngWord = LCase$(line)
End Function

' A lower-case word is known when it, or a stem left after stripping affixes, is in EydLexicon.
' Stems are at least 3 chars. Suffixes first (one of group 1, then one of group 2), then up to two
' prefixes, restoring a melted initial (meny/peny -> s, mem/pem -> p, men/pen -> t, meng/peng -> k).
Public Function KnownWord(ByVal lower As String) As Boolean
    Dim lex As Object, forms As New Collection, f As Variant, g As String, h As String
    Dim a As Variant, b As Variant
    Set lex = EydLexicon()
    If lex.Count = 0 Then Exit Function
    If lex.Exists(lower) Then KnownWord = True: Exit Function
    If Len(lower) < 4 Then Exit Function              ' no stem of 3+ chars is left after a strip
    If mKnown Is Nothing Then Set mKnown = NewDict()
    If mKnown.Exists(lower) Then KnownWord = mKnown(lower): Exit Function
    AffixInit
    forms.Add lower
    For Each a In mSuf1
        g = StripSuffix(lower, CStr(a))
        If Len(g) > 0 Then
            forms.Add g
            For Each b In mSuf2
                h = StripSuffix(g, CStr(b))
                If Len(h) > 0 Then forms.Add h
            Next b
        End If
    Next a
    For Each b In mSuf2
        h = StripSuffix(lower, CStr(b))
        If Len(h) > 0 Then forms.Add h
    Next b
    For Each f In forms
        If PrefixHit(lex, CStr(f), 0) Then KnownWord = True: Exit For
    Next f
    mKnown(lower) = KnownWord
End Function

Public Function SK_EYD_Known(ByVal word As String) As Boolean
    SK_EYD_Known = KnownWord(LCase$(Trim$(word)))
End Function

Private Sub AffixInit()
    If mAffixOk Then Exit Sub
    mSuf1 = Split(AFX_SUF1, " ")
    mSuf2 = Split(AFX_SUF2, " ")
    mPre = Split(AFX_PRE, " ")
    mAffixOk = True
End Sub

' w without the trailing sfx, or "" when that would leave fewer than 3 chars
Private Function StripSuffix(ByVal w As String, ByVal sfx As String) As String
    If Len(w) >= Len(sfx) + 3 Then
        If Right$(w, Len(sfx)) = sfx Then StripSuffix = Left$(w, Len(w) - Len(sfx))
    End If
End Function

Private Function PrefixHit(ByVal lex As Object, ByVal w As String, ByVal depth As Long) As Boolean
    Dim pr As Variant, rest As String, c As String, v As String
    If lex.Exists(w) Then PrefixHit = True: Exit Function
    If depth >= 2 Then Exit Function
    For Each pr In mPre
        If Len(w) >= Len(pr) + 3 Then
            If Left$(w, Len(pr)) = pr Then
                rest = Mid$(w, Len(pr) + 1)
                If PrefixHit(lex, rest, depth + 1) Then PrefixHit = True: Exit Function
                v = Left$(rest, 1)
                c = ""
                Select Case pr
                Case "meny", "peny": c = "s" & rest
                Case "mem", "pem": If IsVowel(v) Then c = "p" & rest
                Case "men", "pen": If IsVowel(v) Then c = "t" & rest
                Case "meng", "peng": If IsVowel(v) Then c = "k" & rest
                End Select
                If Len(c) > 0 Then
                    If lex.Exists(c) Then PrefixHit = True: Exit Function
                End If
            End If
        End If
    Next pr
End Function

Private Function IsVowel(ByVal ch As String) As Boolean
    IsVowel = (InStr("aiueo", ch) > 0)
End Function

' ---------- loading ----------

Private Sub LoadEydData()
    Dim d As Object, doc As Object, path As String, text As String, ok As Boolean, k As Variant
    Set mTsv = NewDict()
    Set mRefs = NewDict()
    Set mCats = NewDict()
    mDir = EydDataDir()
    Set mLex = Nothing
    Set mEng = Nothing
    mLexMs = 0
    Set mKnown = Nothing
    path = mDir & "\rules.json"
    If FileExists(path) Then
        On Error Resume Next
        text = ReadTextUtf8(path)
        ok = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
        If ok Then Set doc = ValidRules(ParseJsonObject(text))
        If doc Is Nothing Then WriteLog "WARN  EYD: rules.json unreadable, embedded copy used: " & path
    End If
    Set d = NewDict()
    If doc Is Nothing Then
        Set doc = ValidRules(ParseJsonObject(EmbeddedEydJson("eyd/rules")))
        d("source") = "embedded"
    Else
        d("source") = "file"
    End If
    If doc Is Nothing Then
        WriteLog "ERROR EYD: no usable rules.json (file or embedded)"
        Set doc = NewDict()
    End If
    Set mData = d                      ' before the lists: ResolveList reads mData
    If doc.Exists("rules") Then Set d("rules") = doc("rules") Else Set d("rules") = New Collection
    If doc.Exists("version") Then d("version") = doc("version") Else d("version") = 0
    If doc.Exists("eydBase") Then d("eydBase") = CStr(doc("eydBase")) Else d("eydBase") = ""
    Set d("settings") = ObjOr(doc, "settings")
    Set d("listDefs") = ObjOr(doc, "lists")
    Set d("lists") = NewDict()
    For Each k In d("listDefs").Keys
        mDepth = 0
        Set d("lists")(CStr(k)) = ResolveList("@" & CStr(k))
    Next k
    BuildBaku d
End Sub

' d("baku") (lower tidak_baku -> row) and d("bakuPhrases") (first word -> rows) from baku.tsv.
Private Sub BuildBaku(ByVal d As Object)
    Dim row As Variant, key As String, first As String, baku As Object, phrases As Object, rows As Collection
    Set baku = NewDict()
    Set phrases = NewDict()
    Set rows = EydTsv("baku")
    If Not rows Is Nothing Then
        For Each row In rows
            key = NormKey(CStr(row("tidak_baku")))
            If Len(key) > 0 And Not baku.Exists(key) Then
                Set baku(key) = row
                If InStr(key, " ") > 0 Then
                    first = Left$(key, InStr(key, " ") - 1)
                    If Not phrases.Exists(first) Then Set phrases(first) = New Collection
                    phrases(first).Add row
                End If
            End If
        Next row
    End If
    Set d("baku") = baku
    Set d("bakuPhrases") = phrases
End Sub

Private Function ValidRules(ByVal doc As Object) As Object
    If doc Is Nothing Then Exit Function
    If doc.Exists("rules") Then
        If Not IsObject(doc("rules")) Then Exit Function
        If TypeName(doc("rules")) <> "Collection" Then Exit Function
    End If
    Set ValidRules = doc
End Function

Private Function ObjOr(ByVal d As Object, ByVal key As String) As Object
    If d.Exists(key) Then
        If IsObject(d(key)) Then
            If TypeName(d(key)) = "Dictionary" Then
                Set ObjOr = d(key)
                Exit Function
            End If
        End If
    End If
    Set ObjOr = NewDict()
End Function

Private Function ResolveList(ByVal ref As String) As Object
    Dim spec As String, q As String, name As String, colA As String, colB As String, catCol As String
    Dim p As Long, out As Object, cats As Object, defs As Object, rows As Collection, row As Variant
    Dim filters As Object, part As Variant, key As String, v As Variant
    Set out = NewDict()
    Set ResolveList = out
    mDepth = mDepth + 1
    If mDepth > 8 Then
        WriteLog "WARN  EYD: list ref nested too deep: " & ref
        GoTo Done
    End If
    spec = ref
    If Left$(spec, 1) = "@" Then spec = Mid$(spec, 2)
    p = InStr(spec, "?")
    If p > 0 Then q = Mid$(spec, p + 1): spec = Left$(spec, p - 1)
    p = InStr(spec, ":")
    If p > 0 Then colA = Mid$(spec, p + 1): name = Left$(spec, p - 1) Else name = spec
    p = InStr(colA, ">")
    If p > 0 Then colB = Mid$(colA, p + 1): colA = Left$(colA, p - 1)
    Set defs = mData("listDefs")
    If Len(colA) = 0 And Len(q) = 0 And defs.Exists(name) Then
        If IsObject(defs(name)) Then
            For Each v In defs(name)
                key = NormKey(CStr(v))
                If Len(key) > 0 Then out(key) = True
            Next v
        Else
            Set ResolveList = ResolveList(CStr(defs(name)))
        End If
        GoTo Done
    End If
    Set rows = EydTsv(name)
    If rows Is Nothing Then
        WriteLog "WARN  EYD: list ref names no list or TSV: " & ref
        GoTo Done
    End If
    Set filters = NewDict()
    If Len(q) > 0 Then
        For Each part In Split(q, "&")
            p = InStr(part, "=")
            If p > 1 Then
                If Left$(part, p - 1) = "categoryCol" Then
                    catCol = Mid$(part, p + 1)
                Else
                    filters(Left$(part, p - 1)) = LCase$(Trim$(Mid$(part, p + 1)))
                End If
            End If
        Next part
    End If
    If Len(catCol) > 0 Then Set cats = NewDict()
    For Each row In rows
        If RowMatches(row, filters) Then
            If Len(colA) > 0 Then
                key = NormKey(TsvCell(row, colA))
            ElseIf row.Count > 0 Then
                key = NormKey(CStr(row.Items()(0)))
            Else
                key = ""
            End If
            If Len(key) > 0 And Not out.Exists(key) Then
                If Len(colB) > 0 Then out(key) = TsvCell(row, colB) Else out(key) = True
                If Not cats Is Nothing Then cats(key) = TsvCell(row, catCol)
            End If
        End If
    Next row
    If Not cats Is Nothing Then Set mCats(CStr(ObjPtr(out))) = cats
Done:
    mDepth = mDepth - 1
End Function

Private Function RowMatches(ByVal row As Object, ByVal filters As Object) As Boolean
    Dim k As Variant, alt As Variant, cellV As String, hit As Boolean
    For Each k In filters.Keys
        cellV = LCase$(TsvCell(row, CStr(k)))
        hit = False
        For Each alt In Split(filters(k), "|")
            If cellV = alt Then hit = True: Exit For
        Next alt
        If Not hit Then Exit Function
    Next k
    RowMatches = True
End Function

Private Function TsvCell(ByVal row As Object, ByVal col As String) As String
    If row.Exists(col) Then TsvCell = Trim$(CStr(row(col)))
End Function

' trimmed, lowercased, tabs and runs of spaces collapsed to one space
Private Function NormKey(ByVal s As String) As String
    s = Trim$(Replace(Replace(s, vbTab, " "), vbCr, " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormKey = LCase$(s)
End Function

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

' ---------- settings, campus overrides, finding filters (Task 11) ----------

' The eyd.* defaults of settings.json (Task 11). Arrays are Collections.
Public Function EydDefaultSettings() As Object
    Dim d As Object
    Set d = NewDict()
    d("live") = False                       ' owner 2026-11-26: off by default (VBE7 crash risk on 64-bit Word)
    d("advanced") = False
    d("skipItalic") = False
    Set d("disabledRules") = New Collection
    d("lexConsent") = ""
    Set d("lexOwned") = New Collection
    d("lexCreated") = False                 ' True only when SkripsiKit created the .lex file (F40)
    d("lexDataVersion") = ""
    d("kbbiUrl") = "https://kbbi.kemendikdasmen.go.id/entri/{0}"
    d("tickSeconds") = 1
    d("pendingUserName") = ""
    Set d("enabledRules") = New Collection
    d("shortcut") = ""                      ' user choice (P11); "-" = none
    d("shortcutChosen") = ""                ' the auto pick (Task 29)
    d("noIdNotice") = False
    d("spellOffAsked") = False              ' Task 26: the "as you type" box of the .lex question was left unticked
    Set EydDefaultSettings = d
End Function

' UCase rule id -> Dictionary(id, cat, defaultOff) for the loaded rules.json.
Private Function EydRuleMeta() As Object
    Dim r As Variant, m As Object, id As String
    If Not mMeta Is Nothing Then
        If mMetaDir = EydDataDir() Then
            Set EydRuleMeta = mMeta
            Exit Function
        End If
    End If
    Set m = NewDict()
    For Each r In EydData()("rules")
        If r.Exists("id") Then
            id = UCase$(CStr(r("id")))
            Set m(id) = NewDict()
            m(id)("id") = CStr(r("id"))
            If r.Exists("category") Then m(id)("cat") = UCase$(CStr(r("category"))) Else m(id)("cat") = "B"
            m(id)("defaultOff") = False
            If r.Exists("defaultOff") Then
                If VarType(r("defaultOff")) = vbBoolean Then m(id)("defaultOff") = r("defaultOff")
            End If
        End If
    Next r
    Set mMeta = m
    mMetaDir = EydDataDir()
    Set EydRuleMeta = m
End Function

' Task 24 (eyd.enableRules): the ids (as written in rules.json) of the rules with defaultOff true.
Public Function EydDefaultOffRules() As Collection
    Dim c As New Collection, m As Object, k As Variant
    Set m = EydRuleMeta()
    For Each k In m.Keys
        If m(k)("defaultOff") Then c.Add CStr(m(k)("id"))
    Next k
    Set EydDefaultOffRules = c
End Function

Private Function IdSet(ByVal name As String) As Object
    Dim d As Object, v As Variant, c As Object
    Set d = NewDict()
    Set IdSet = d
    Set c = EydSetting(name)
    If TypeName(c) <> "Collection" Then Exit Function
    For Each v In c
        If Not IsObject(v) Then d(UCase$(Trim$(CStr(v)))) = True
    Next v
End Function

Private Function EydFlag(ByVal name As String) As Boolean
    Dim v As Variant
    v = EydSetting(name)
    If VarType(v) = vbBoolean Then EydFlag = v
End Function

' The campus profile's eyd.overrides (UCase id -> value as written); the profile of doc, or the
' global default profile when doc is Nothing.
Private Function ProfileOverrides(ByVal doc As Object) As Object
    Dim p As Object, e As Object, o As Object, k As Variant, out As Object
    Set out = NewDict()
    Set ProfileOverrides = out
    On Error GoTo Fail
    If doc Is Nothing Then
        Set p = ResolveFormatProfile(CStr(SK_GetSetting("formatProfile")))
    Else
        Set p = GetDocProfile(doc)
    End If
    If p Is Nothing Then Exit Function
    If Not p.Exists("eyd") Then Exit Function
    If TypeName(p("eyd")) <> "Dictionary" Then Exit Function
    Set e = p("eyd")
    If Not e.Exists("overrides") Then Exit Function
    If TypeName(e("overrides")) <> "Dictionary" Then Exit Function
    Set o = e("overrides")
    For Each k In o.Keys
        If Not IsObject(o(k)) Then out(UCase$(Trim$(CStr(k)))) = CStr(o(k))
    Next k
    Exit Function
Fail:
    WriteLog "WARN  EYD: campus profile overrides unreadable (" & Err.Description & ")"
End Function

' Settings snapshot for one filter pass: dis, en (UCase id sets), adv, ov, meta.
Private Function EydFilterState(ByVal doc As Object) As Object
    Dim st As Object
    Set st = NewDict()
    Set st("dis") = IdSet("disabledRules")
    Set st("en") = IdSet("enabledRules")
    st("adv") = EydFlag("advanced")
    Set st("ov") = ProfileOverrides(doc)
    Set st("meta") = EydRuleMeta()
    Set EydFilterState = st
End Function

Private Function CatRank(ByVal c As String) As Long
    Select Case c
    Case "A": CatRank = 3
    Case "B": CatRank = 2
    Case "C": CatRank = 1
    Case Else: CatRank = 0
    End Select
End Function

Private Sub WarnOverride(ByVal id As String, ByVal v As String, ByVal why As String)
    Dim k As String
    If mOvWarned Is Nothing Then Set mOvWarned = NewDict()
    k = id & "|" & v & "|" & why
    If mOvWarned.Exists(k) Then Exit Sub
    mOvWarned(k) = True
    WriteLog "WARN  EYD: campus profile override " & id & "=" & v & " ignored (" & why & ")"
End Sub

' The category after the campus profile's override for rule id. Overrides only lower (P3): off, B or
' C below base; an A, a raise or an unknown value is ignored and logged once.
Private Function ProfileCategory(ByVal st As Object, ByVal id As String, ByVal base As String) As String
    Dim v As String, nv As String
    ProfileCategory = base
    If Not st("ov").Exists(id) Then Exit Function
    v = Trim$(CStr(st("ov")(id)))
    Select Case UCase$(v)
    Case "OFF": nv = "off"
    Case "B": nv = "B"
    Case "C": nv = "C"
    Case "A"
        WarnOverride id, v, "a profile never sets A"
        Exit Function
    Case Else
        WarnOverride id, v, "unknown value"
        Exit Function
    End Select
    If CatRank(nv) < CatRank(base) Then
        ProfileCategory = nv
    ElseIf CatRank(nv) > CatRank(base) Then
        WarnOverride id, v, "a profile never raises the category"
    End If
End Function

Private Function EffectiveWith(ByVal st As Object, ByVal ruleId As String, ByVal base As String) As String
    Dim id As String
    id = UCase$(Trim$(ruleId))
    base = UCase$(Trim$(base))
    If base <> "A" And base <> "B" And base <> "C" Then base = "B"
    If st("dis").Exists(id) Then EffectiveWith = "off": Exit Function
    If st("meta").Exists(id) Then
        If st("meta")(id)("defaultOff") And Not st("en").Exists(id) Then EffectiveWith = "off": Exit Function
    End If
    EffectiveWith = ProfileCategory(st, id, base)
End Function

' A|B|C|off for rule ruleId whose own category is base: disabled -> off; defaultOff and not in
' enabledRules -> off; then the campus profile of doc (Nothing = the default profile) may lower it.
' "C" stays C here; the filter hides C unless eyd.advanced is on.
Public Function EffectiveCategory(ByVal ruleId As String, ByVal base As String, ByVal doc As Object) As String
    EffectiveCategory = EffectiveWith(EydFilterState(doc), ruleId, base)
End Function

' P3: rule id -> "<base><arrow><effective>" (arrow = ChrW(&H2192)) for every rule the profile lowered.
Public Function ProfileLowered(ByVal doc As Object) As Object
    Dim st As Object, out As Object, k As Variant, base As String, eff As String
    Set out = NewDict()
    Set ProfileLowered = out
    Set st = EydFilterState(doc)
    For Each k In st("ov").Keys
        If st("meta").Exists(CStr(k)) Then
            base = st("meta")(CStr(k))("cat")
            eff = ProfileCategory(st, CStr(k), base)
            If eff <> base Then out(st("meta")(CStr(k))("id")) = base & ChrW(&H2192) & eff
        End If
    Next k
End Function

Public Function SK_EYD_ProfileLowered() As String
    SK_EYD_ProfileLowered = JsonConverter.ConvertToJson(ProfileLowered(Nothing))
End Function

' ---------- kamus saya ----------

Private Function KamusPath() As String
    KamusPath = EydDataDir() & "\kamus-saya.tsv"
End Function

' Lower-case words of kamus-saya.tsv (column "kata"); re-read when the file changes.
Public Function KamusSaya() As Object
    Dim path As String, stamp As String, rows As Collection, r As Object, w As String
    path = KamusPath()
    If FileExists(path) Then
        stamp = path & "|" & Format$(FileDateTime(path), "yyyymmddhhnnss") & "|" & CStr(FileLen(path))
    Else
        stamp = path & "|none"
    End If
    If Not mKamus Is Nothing Then
        If mKamusStamp = stamp Then
            Set KamusSaya = mKamus
            Exit Function
        End If
    End If
    Set mKamus = NewDict()
    mKamusStamp = stamp
    If FileExists(path) Then
        On Error Resume Next
        Set rows = ReadTsvText(ReadTextUtf8(path))
        If Err.Number <> 0 Then
            Err.Clear
            WriteLog "WARN  EYD: kamus-saya.tsv unreadable"
        End If
        On Error GoTo 0
        If Not rows Is Nothing Then
            For Each r In rows
                If r.Exists("kata") Then
                    w = LCase$(Trim$(CStr(r("kata"))))
                    If Len(w) > 0 Then mKamus(w) = True
                End If
            Next r
        End If
    End If
    Set KamusSaya = mKamus
End Function

Public Sub AddKamusSaya(ByVal entry As String)
    Dim w As String, path As String, text As String
    w = LCase$(Trim$(entry))
    If Len(w) = 0 Then Exit Sub
    If InStr(w, vbTab) > 0 Or InStr(w, vbCr) > 0 Or InStr(w, vbLf) > 0 Then Exit Sub
    If KamusSaya().Exists(w) Then Exit Sub
    path = KamusPath()
    EnsureFolder EydDataDir()
    If FileExists(path) Then
        text = ReadTextUtf8(path)
        If Len(text) > 0 And Right$(text, 1) <> vbLf Then text = text & vbCrLf
    Else
        text = "# kamus saya SkripsiKit: kata yang dianggap benar di semua dokumen" & vbCrLf & "kata" & vbCrLf
    End If
    WriteTextUtf8 path, text & w & vbCrLf
    Set mKamus = Nothing
End Sub

' ---------- the filter pass at the end of EydCheckText ----------

' Rules whose finding is a word: LX-*, US-*, HM-03, MF-01 (kamus saya makes the word correct).
Public Function EydIsWordRule(ByVal id As String) As Boolean
    Select Case Left$(id, 3)
    Case "LX-", "US-"
        EydIsWordRule = True
    Case Else
        EydIsWordRule = (id = "HM-03" Or id = "MF-01")
    End Select
End Function

' Drops disabled, default-off, profile-off, C (unless advanced), kamus-saya and ignored findings and
' sets kategori to the effective category. ctx("doc") picks the campus profile; ctx("ignore") is a
' Dictionary whose keys are UCase(aturan) & "|" & LCase(teks) (Task 24 fills it). Ids are renumbered.
Public Function EydFilterFindings(ByVal found As Collection, ByVal ctx As Object) As Collection
    Dim st As Object, f As Variant, out As New Collection, cat As String, n As Long
    Set EydFilterFindings = out
    If found Is Nothing Then Exit Function
    If found.Count = 0 Then Exit Function
    Set st = EydFindingFilter(ctx)
    For Each f In found
        cat = EydFindingCategory(st, CStr(f("aturan")), CStr(f("kategori")), CStr(f("teks")))
        If Len(cat) > 0 Then
            n = n + 1
            f("kategori") = cat
            f("id") = "f" & n
            out.Add f
        End If
    Next f
End Function

' The filter state for one check (fix round 2, M2): EydFilterState of ctx("doc"), plus "km" (kamus
' saya) and "ign" (ctx("ignore") or Nothing). Built once per paragraph; the engine applies
' EydFindingCategory to every candidate BEFORE the overlap dedupe, so a hidden finding never wins
' a span over a visible one.
Public Function EydFindingFilter(ByVal ctx As Object) As Object
    Dim st As Object, doc As Object, ign As Object
    If Not ctx Is Nothing Then
        If ctx.Exists("doc") Then
            If IsObject(ctx("doc")) Then Set doc = ctx("doc")
        End If
        If ctx.Exists("ignore") Then
            If IsObject(ctx("ignore")) Then Set ign = ctx("ignore")
        End If
    End If
    Set st = EydFilterState(doc)
    Set st("km") = KamusSaya()
    Set st("ign") = ign
    Set EydFindingFilter = st
End Function

' The category a finding shows with, or "" when it is hidden: rule disabled, defaultOff and not
' enabled, profile "off", C without eyd.advanced, a word rule on a kamus-saya word, or ignored.
Public Function EydFindingCategory(ByVal st As Object, ByVal aturan As String, ByVal kategori As String, _
                                   ByVal teks As String) As String
    Dim id As String, cat As String, tx As String
    id = UCase$(aturan)
    tx = LCase$(Trim$(teks))
    cat = EffectiveWith(st, id, kategori)
    If cat = "off" Then Exit Function
    If cat = "C" And Not st("adv") Then Exit Function
    If st("km").Count > 0 Then
        If EydIsWordRule(id) Then
            If st("km").Exists(tx) Then Exit Function
        End If
    End If
    If Not st("ign") Is Nothing Then
        If st("ign").Exists(id & "|" & tx) Then Exit Function
    End If
    EydFindingCategory = cat
End Function

' test hooks
Public Sub SK_EYD_AddKamusSaya(ByVal entry As String)
    AddKamusSaya entry
End Sub

Public Function SK_EYD_KamusJson() As String
    Dim c As New Collection, k As Variant
    For Each k In KamusSaya().Keys
        c.Add CStr(k)
    Next k
    SK_EYD_KamusJson = JsonConverter.ConvertToJson(c)
End Function
