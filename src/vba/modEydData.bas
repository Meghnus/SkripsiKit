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

' The one place that names the affixes KnownWord strips. Suffixes: at most one of group 1, then at
' most one of group 2. Prefixes: at most two, any of the list.
Private Const AFX_SUF1 As String = "nya lah kah pun ku mu"
Private Const AFX_SUF2 As String = "kan an i"
Private Const AFX_PRE As String = "di ke se ter ber be bel per pe me mem men meng meny menge pem pen peng peny penge"
Private mSuf1() As String
Private mSuf2() As String
Private mPre() As String
Private mAffixOk As Boolean

' True when rules, lists and both lexicons are loaded for the current data dir (a check is warm).
Public Function EydDataWarm() As Boolean
    If mData Is Nothing Then Exit Function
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
End Sub

' Keys: "rules" (Collection, file order = priority), "lists" (name -> Dictionary), "baku" (lower
' tidak_baku -> row), "bakuPhrases" (first word -> Collection of rows), "settings", "source"
' ("file" or "embedded"), "version", "eydBase", "listDefs" (the raw rules.json "lists").
Public Function EydData() As Object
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
    Dim out As New Collection, lines() As String, i As Long, j As Long, line As String
    Dim head() As String, cells() As String, haveHead As Boolean, row As Object
    Set ReadTsvText = out
    If Len(text) = 0 Then Exit Function
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        line = lines(i)
        If Right$(line, 1) = vbCr Then line = Left$(line, Len(line) - 1)
        If Len(Trim$(line)) = 0 Then GoTo NextLine
        If Left$(line, 1) = "#" Then GoTo NextLine
        cells = Split(line, vbTab)
        If Not haveHead Then
            head = cells
            For j = 0 To UBound(head)
                head(j) = Trim$(head(j))
            Next j
            haveHead = True
            GoTo NextLine
        End If
        Set row = NewDict()
        For j = 0 To UBound(head)
            If j <= UBound(cells) Then row(head(j)) = Trim$(cells(j)) Else row(head(j)) = ""
        Next j
        out.Add row
NextLine:
    Next i
End Function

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
            line = lines(i)
            p = InStr(line, "/")
            If p > 0 Then line = Left$(line, p - 1)
            If Right$(line, 1) = vbCr Then line = Left$(line, Len(line) - 1)
            If Len(line) > 0 Then
                If Left$(line, 1) <> "-" Then d(LCase$(line)) = True
            End If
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
            line = lines(i)
            If Right$(line, 1) = vbCr Then line = Left$(line, Len(line) - 1)
            If Len(line) > 0 Then d(LCase$(line)) = True
        Next i
    End If
    Set mEng = d
    Set EydEnglish = mEng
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
    Dim row As Variant, key As String, first As String, baku As Object, phrases As Object
    Dim rows As Collection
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
    d("live") = True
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
