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
Private mDepth As Long           ' list ref nesting guard

Public Function EydDataDir() As String
    EydDataDir = SK_HomeDir() & "\eyd"
End Function

Public Sub SK_EYD_Reload()
    Set mData = Nothing
    Set mTsv = Nothing
    Set mRefs = Nothing
    Set mCats = Nothing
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

' ---------- loading ----------

Private Sub LoadEydData()
    Dim d As Object, doc As Object, path As String, text As String, ok As Boolean, k As Variant
    Dim row As Variant, key As String, first As String, baku As Object, phrases As Object
    Dim rows As Collection
    Set mTsv = NewDict()
    Set mRefs = NewDict()
    Set mCats = NewDict()
    mDir = EydDataDir()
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
