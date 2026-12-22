Attribute VB_Name = "modEydScan"
Option Explicit

' EYD text front end (Task 8): normaliser and tokenizer. Later tasks add the rule scan to this module.
'
' EydNormalize turns a raw paragraph into the text the rules see and records, per normalised char, the
' raw offset it came from. EydTokenize cuts the normalised text into tokens in one pass over a code
' array (no Mid$ per char; one Mid$ per token). SK_EYD_Tokens is the test hook: JSON with RAW offsets.
'
' Token kinds (EydTok.k) and flags (EydTok.f):
'   EK_W word  EK_N number  EK_P punctuation (one char)  EK_S space run  EK_X object char (U+FFFC)
'   EK_U URL/DOI/e-mail run  EK_A Arabic run
'   EF_UPPER1  first letter capital, no other capital (a single capital letter counts)
'   EF_ALLCAPS two or more letters, all capitals       EF_ABBR   dotted abbreviation (S.Pd., s.d, a.n)
'   EF_DIGIT   word ends in digits (anak2, S1)         EF_TAB    tab run (never merged with spaces)
'   EF_NBSP    space run holds a no-break space (U+00A0 / U+202F)

Public Const EK_W As Integer = 1
Public Const EK_N As Integer = 2
Public Const EK_P As Integer = 3
Public Const EK_S As Integer = 4
Public Const EK_X As Integer = 5
Public Const EK_U As Integer = 6
Public Const EK_A As Integer = 7

Public Const EF_UPPER1 As Long = 1
Public Const EF_ALLCAPS As Long = 2
Public Const EF_ABBR As Long = 4
Public Const EF_DIGIT As Long = 8
Public Const EF_TAB As Long = 16
Public Const EF_NBSP As Long = 32

Public Type EydTok
    k As Integer
    s As Long          ' 0-based start in the normalised text
    n As Long          ' length in the normalised text
    t As String        ' token text (normalised)
    lo As String       ' LCase$(t)
    f As Long          ' EF_ flags
End Type

' ---------- document extraction state (Task 22) ----------

#If VBA7 Then
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef f As Currency) As Long
#Else
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef f As Currency) As Long
#End If

Private Const OBJ_CHAR As Long = &HFFFC&
Private Const WD_UNDEF As Long = 9999999
Private Const WD_REV_DELETE As Long = 2
Private Const WD_REV_MOVED_FROM As Long = 14
Private Const WD_FIELD_SEQ As Long = 12
Private Const WD_FIELD_STYLEREF As Long = 10
Private Const WD_FIELD_EMPTY As Long = -1
Private Const OPENER_MAX As Long = 60     ' a body-level paragraph longer than this never opens the bibliography zone
Private Const WD_IN_FIELD_RESULT As Long = 45
Private Const WALK_CAP_DEFAULT As Long = 200
Private Const WALK_MS As Double = 20#
Private Const TD03_WALK As Long = 30      ' Task 27: paragraphs walked back for the live TD-03 state
Private Const HEADING_HOPS As Long = 60   ' Task 27: headings HeadingWalk passes at most
Private Const WD_GOTO_HEADING As Long = 11
Private Const WD_GOTO_PREVIOUS As Long = 3
Private Const CC_LET As Byte = 1
Private Const CC_BLANK As Byte = 2
Private Const CC_DIG As Byte = 4
Private Const CC_UP As Byte = 8

' story spans (sorted, merged). Kinds: placeholders F field, Q SEQ field, C content control, M OMath,
' S inline shape, R STYLEREF field, N NoProofing run, I italic run (skipItalic), P balanced quote; gap D (deleted text).
Private spS() As Long, spE() As Long, spK() As String, spN As Long
Private tbS() As Long, tbE() As Long, tbN As Long        ' top-level table spans of the story
Private ntS() As Long, ntE() As Long, ntN As Long        ' note ranges of a footnote / endnote story
Private mListAt As Object                               ' story: start of every list paragraph
' paragraph-local spans, segments, placeholders, attribute runs
Private lS() As Long, lE() As Long, lK() As String, lN As Long
Private sgT() As Long, sgD() As Long, sgL() As Long, segCnt As Long
Private phT() As Long, phS() As Long, phE() As Long, phK() As String, phN As Long
Private ruS() As Long, ruE() As Long, ruN As Long        ' runs found by SplitAttr
Private itS() As Long, itE() As Long, itN As Long        ' italic runs of the paragraph (doc positions)
' run settings and caches (InitRun)
Private mLvl As Object                                  ' style name -> outline level (10 = body)
Private mCaption As String
Private mShortWords As Long
Private mEnRatio As Double
Private mSkipItal As Boolean
Private mProf As Object
Private mProfDoc As Object                             ' document of the run (profile read lazily)
Private mCaseOf As Object                               ' heading level -> profile case
Private mWalkCap As Long                                ' SK_EYD_SetWalkCap (0 = default)
Private mMapFault As String                             ' SK_EYD_SetMapFault (test hook)
Private mLastMs As Double
Private mLastOk As Boolean                              ' the last EydParagraphs run read every story
Private mRunFault As Boolean                            ' SK_EYD_SetRunFault (test hook)
Private mAtFault As Boolean                             ' SK_EYD_SetAtFault (test hook)
Private mWalkNoTime As Boolean                          ' SK_EYD_SetWalkTimeCap False (test hook)
Private mLastMajority As String                         ' P2 majority of the last EydParagraphs run (EydLastMajority)
Private mTickDoc As Object                              ' Task 35: the document of the live tick in progress
Private mCC() As Byte                                   ' Task 35: char classes 0-65535 (CharClassInit)
Private mCCOk As Boolean

' ---------- normaliser ----------

' EydTokenizeRaw is the entry point for the rule scan: it normalises and tokenizes in one call and
' keeps the no-break-space positions local, so EF_NBSP is right whatever else was normalised before.
' EydNormalize alone is for callers that only need the text and the map.
Public Function EydNormalize(ByVal raw As String, ByRef map() As Long) As String
    Dim nb() As Boolean, hasNb As Boolean
    EydNormalize = NormalizeCore(raw, map, nb, hasNb)
End Function

Private Function NormalizeCore(ByVal raw As String, ByRef map() As Long, ByRef nbsp() As Boolean, _
                               ByRef anyNb As Boolean) As String
    Dim n As Long, i As Long, o As Long, c As Long, d As Long
    Dim ob() As Byte, m() As Long, b() As Byte, s As String
    n = Len(raw)
    anyNb = False
    If n = 0 Then
        ReDim map(0 To 0)
        ReDim nbsp(0 To 0)
        Exit Function
    End If
    ReDim ob(0 To 6 * n + 1)
    ReDim m(0 To n * 3)
    ReDim nbsp(0 To n * 3)
    b = raw
    For i = 0 To n - 1
        c = CLng(b(2 * i + 1)) * 256& + b(2 * i)
        Select Case c
        Case 8216, 8217
            d = 39
        Case 8220, 8221, 8222
            d = 34
        Case 160, 8239
            d = 32
            nbsp(o) = True: anyNb = True
        Case 173, 31
            d = -1                                  ' removed: leaves a gap in the map
        Case 30
            d = 45
        Case 8230
            d = -2                                  ' ellipsis: three dots
        Case Else
            d = c
        End Select
        If d >= 0 Then
            ob(2 * o) = d And 255: ob(2 * o + 1) = d \ 256
            m(o) = i
            o = o + 1
        ElseIf d = -2 Then
            ob(2 * o) = 46: ob(2 * o + 2) = 46: ob(2 * o + 4) = 46
            m(o) = i: m(o + 1) = i: m(o + 2) = i
            o = o + 3
        End If
    Next i
    m(o) = n
    ReDim map(0 To o)
    For i = 0 To o
        map(i) = m(i)
    Next i
    s = ob
    NormalizeCore = Left$(s, o)
End Function

' ---------- tokenizer ----------

Private Function IsLet(ByVal c As Long) As Boolean
    IsLet = (c >= 97 And c <= 122) Or (c >= 65 And c <= 90) Or (c >= 192 And c <= 591 And c <> 215 And c <> 247)
End Function

' Task 35 (P14): the char tests of the hot loops (tokenizer, language count) as one table lookup per UTF-16
' code unit instead of a function call: CC_LET = IsLet, CC_BLANK = IsBlankCode, CC_DIG = IsDig, CC_UP = IsUp.
Private Sub CharClassInit()
    Dim c As Long
    If mCCOk Then Exit Sub
    ReDim mCC(0 To 65535)                               ' dynamic: 64 KB of fixed module data is VBA's limit
    For c = 0 To 65535
        If IsLet(c) Then mCC(c) = mCC(c) Or CC_LET
        If IsBlankCode(c) Then mCC(c) = mCC(c) Or CC_BLANK
        If IsDig(c) Then mCC(c) = mCC(c) Or CC_DIG
        If IsUp(c) Then mCC(c) = mCC(c) Or CC_UP
    Next c
    mCCOk = True
End Sub

Private Function IsDig(ByVal c As Long) As Boolean
    IsDig = (c >= 48 And c <= 57)
End Function

Private Function IsUp(ByVal c As Long) As Boolean
    IsUp = (c >= 65 And c <= 90) Or (c >= 192 And c <= 222 And c <> 215)
End Function

Private Function CaseFlags(ByRef cd() As Long, ByVal s As Long, ByVal e As Long) As Long
    Dim j As Long, ups As Long, lets As Long, first As Boolean
    For j = s To e - 1
        If ((mCC(cd(j)) And CC_LET) <> 0) Then
            If lets = 0 Then first = ((mCC(cd(j)) And CC_UP) <> 0)
            lets = lets + 1
            If ((mCC(cd(j)) And CC_UP) <> 0) Then ups = ups + 1
        End If
    Next j
    If lets = 0 Then Exit Function
    If first And ups = 1 Then CaseFlags = EF_UPPER1
    If lets >= 2 And ups = lets Then CaseFlags = CaseFlags Or EF_ALLCAPS
End Function

Private Sub Emit(ByRef toks() As EydTok, ByRef cnt As Long, ByVal norm As String, ByVal kind As Integer, _
                 ByVal s As Long, ByVal e As Long, ByVal flags As Long)
    With toks(cnt)
        .k = kind
        .s = s
        .n = e - s
        .t = Mid$(norm, s + 1, e - s)
        .lo = LCase$(.t)
        .f = flags
    End With
    cnt = cnt + 1
End Sub

' End (exclusive) of a dotted abbreviation starting at i, or -1. One group plus final letters
' ("s.d", "a.n") counts only when the group is one lowercase letter and 1-2 letters follow; this
' keeps a missing space after a period ("ini.Itu", "data.Kemudian") as word, ".", word.
Private Function AbbrEnd(ByRef cd() As Long, ByVal i As Long) As Long
    Dim j As Long, groups As Long, L As Long, F As Long, L1 As Long
    j = i
    Do
        L = 0
        Do While ((mCC(cd(j + L)) And CC_LET) <> 0)
            L = L + 1
        Loop
        If L >= 1 And L <= 4 And cd(j + L) = 46 Then
            groups = groups + 1
            If groups = 1 Then L1 = L
            j = j + L + 1
        Else
            Exit Do
        End If
    Loop
    F = 0
    Do While ((mCC(cd(j + F)) And CC_LET) <> 0)
        F = F + 1
    Loop
    AbbrEnd = -1
    If groups >= 2 Then
        If F <= 3 Then AbbrEnd = j + F Else AbbrEnd = j
    ElseIf groups = 1 And L1 = 1 And F >= 1 And F <= 2 And cd(i) >= 97 And cd(i) <= 122 Then
        AbbrEnd = j + F
    End If
End Function

' True when the non-space run cd(i..r-1) is a URL, DOI or e-mail address.
Private Function IsUrlRun(ByRef cd() As Long, ByVal norm As String, ByVal i As Long, ByVal r As Long) As Boolean
    Dim p As Long, at As Long, c0 As Long, c1 As Long, c2 As Long, c3 As Long
    If r - i < 3 Then Exit Function
    c0 = cd(i) Or 32: c1 = cd(i + 1) Or 32: c2 = cd(i + 2) Or 32: c3 = cd(i + 3)
    If c0 = 119 And c1 = 119 And c2 = 119 And c3 = 46 Then IsUrlRun = True: Exit Function     ' www.
    If c0 = 100 And c1 = 111 And c2 = 105 And c3 = 58 Then IsUrlRun = True: Exit Function     ' doi:
    For p = i To r - 1
        Select Case cd(p)
        Case 58
            If cd(p + 1) = 47 And cd(p + 2) = 47 Then IsUrlRun = True: Exit Function
        Case 64
            If at = 0 Then at = p
        Case 46
            If at > 0 Then IsUrlRun = True: Exit Function
        End Select
    Next p
    If cd(i) = 49 And cd(i + 1) = 48 And cd(i + 2) = 46 Then
        IsUrlRun = (Mid$(norm, i + 1, r - i) Like "10.####*/*")
    End If
End Function

' Norm-only entry: never sets EF_NBSP (a normalised string no longer shows which spaces were
' no-break). Use EydTokenizeRaw when the flag matters.
Public Function EydTokenize(ByVal norm As String, ByRef toks() As EydTok) As Long
    Dim nb() As Boolean
    EydTokenize = TokenizeCore(norm, toks, nb, False)
End Function

Public Function EydTokenizeRaw(ByVal raw As String, ByRef map() As Long, ByRef toks() As EydTok) As Long
    Dim nb() As Boolean, hasNb As Boolean, norm As String
    norm = NormalizeCore(raw, map, nb, hasNb)
    EydTokenizeRaw = TokenizeCore(norm, toks, nb, hasNb)
End Function

Private Function TokenizeCore(ByVal norm As String, ByRef toks() As EydTok, ByRef nbsp() As Boolean, _
                              ByVal useNb As Boolean) As Long
    Dim n As Long, i As Long, j As Long, r As Long, e As Long, cnt As Long, c As Long
    Dim b() As Byte, cd() As Long, nb As Boolean, fl As Long, atRunStart As Boolean
    If Not mCCOk Then CharClassInit
    n = Len(norm)
    If n = 0 Then
        ReDim toks(0 To 0)
        Exit Function
    End If
    ReDim cd(0 To n + 3)
    b = norm
    For i = 0 To n - 1
        cd(i) = CLng(b(2 * i + 1)) * 256& + b(2 * i)
    Next i
    ReDim toks(0 To n - 1)
    i = 0
    Do While i < n
        c = cd(i)
        If c = 32 Then
            j = i: nb = False
            Do While j < n
                If cd(j) <> 32 Then Exit Do
                If useNb Then If nbsp(j) Then nb = True
                j = j + 1
            Loop
            fl = 0
            If nb Then fl = EF_NBSP
            Emit toks, cnt, norm, EK_S, i, j, fl
            i = j
        ElseIf c = 9 Then
            j = i
            Do While j < n
                If cd(j) <> 9 Then Exit Do
                j = j + 1
            Loop
            Emit toks, cnt, norm, EK_S, i, j, EF_TAB
            i = j
        Else
            ' a non-space run that is a URL / DOI / e-mail address is one token
            atRunStart = (i = 0)
            If i > 0 Then atRunStart = (cd(i - 1) = 32 Or cd(i - 1) = 9)
            If atRunStart Then
                r = i
                Do While r < n
                    If cd(r) = 32 Or cd(r) = 9 Then Exit Do
                    r = r + 1
                Loop
                If IsUrlRun(cd, norm, i, r) Then
                    Emit toks, cnt, norm, EK_U, i, r, 0
                    i = r
                    GoTo NextTok
                End If
            End If
            If ((mCC(c) And CC_LET) <> 0) Then
                e = AbbrEnd(cd, i)
                If e > 0 Then
                    Emit toks, cnt, norm, EK_W, i, e, EF_ABBR Or CaseFlags(cd, i, e)
                    i = e
                Else
                    j = i
                    Do
                        Do While ((mCC(cd(j)) And CC_LET) <> 0)
                            j = j + 1
                        Loop
                        If (cd(j) = 45 Or cd(j) = 39) And ((mCC(cd(j + 1)) And CC_LET) <> 0) Then j = j + 1 Else Exit Do
                    Loop
                    fl = CaseFlags(cd, i, j)
                    If ((mCC(cd(j)) And CC_DIG) <> 0) Then
                        fl = fl Or EF_DIGIT
                        Do While ((mCC(cd(j)) And CC_DIG) <> 0)
                            j = j + 1
                        Loop
                    End If
                    Emit toks, cnt, norm, EK_W, i, j, fl
                    i = j
                End If
            ElseIf ((mCC(c) And CC_DIG) <> 0) Then
                j = i
                Do
                    Do While ((mCC(cd(j)) And CC_DIG) <> 0)
                        j = j + 1
                    Loop
                    If (cd(j) = 46 Or cd(j) = 44 Or cd(j) = 58) And ((mCC(cd(j + 1)) And CC_DIG) <> 0) Then j = j + 1 Else Exit Do
                Loop
                Emit toks, cnt, norm, EK_N, i, j, 0
                i = j
            ElseIf c >= 1536 And c <= 1791 Then
                j = i
                Do While j < n
                    If cd(j) < 1536 Or cd(j) > 1791 Then Exit Do
                    j = j + 1
                Loop
                Emit toks, cnt, norm, EK_A, i, j, 0
                i = j
            ElseIf c = 65532 Then
                Emit toks, cnt, norm, EK_X, i, i + 1, 0
                i = i + 1
            Else
                Emit toks, cnt, norm, EK_P, i, i + 1, 0
                i = i + 1
            End If
        End If
NextTok:
    Loop
    If cnt = 0 Then
        ReDim toks(0 To 0)
    Else
        ReDim Preserve toks(0 To cnt - 1)
    End If
    TokenizeCore = cnt
End Function

' ---------- sentence start ----------

' True when token i begins a sentence: the first non-space token of the paragraph, or the first one
' after a "." "?" "!" token. A "." does not end a sentence after a dotted abbreviation (EF_ABBR), a
' single capital letter ("A. Rahman") or a word that with the dot is in singkatan-titik.tsv ("dkk.").
Public Function IsSentenceStart(ByRef toks() As EydTok, ByVal i As Long) As Boolean
    Dim j As Long, k As Long, lo As Long
    lo = LBound(toks)
    If i < lo Or i > UBound(toks) Then Exit Function
    j = i - 1
    Do While j >= lo
        If toks(j).k <> EK_S Then Exit Do
        j = j - 1
    Loop
    If j < lo Then
        IsSentenceStart = (toks(i).k <> EK_S)
        Exit Function
    End If
    If toks(j).k <> EK_P Then Exit Function
    If toks(j).t = "?" Or toks(j).t = "!" Then
        IsSentenceStart = True
    ElseIf toks(j).t = "." Then
        k = j - 1
        IsSentenceStart = True
        If k >= lo Then
            If toks(k).k = EK_W And toks(k).s + toks(k).n = toks(j).s Then
                If (toks(k).f And EF_ABBR) <> 0 Then
                    IsSentenceStart = False
                ElseIf toks(k).n = 1 And (toks(k).f And EF_UPPER1) <> 0 Then
                    IsSentenceStart = False
                ElseIf EydList("@singkatan-titik").Exists(toks(k).lo & ".") Then
                    IsSentenceStart = False
                End If
            End If
        End If
    End If
End Function

' ---------- test hook ----------

' JSON [{k,t,s,n,f,b}] with RAW offsets: s = raw start, n = raw length (the count for space tokens),
' b = 1 when the token is a sentence start. k is one of w n p s x u a.
Public Function SK_EYD_Tokens(ByVal text As String) As String
    Dim map() As Long, toks() As EydTok, cnt As Long, i As Long, e As Long
    Dim out As New Collection, d As Object
    cnt = EydTokenizeRaw(text, map, toks)
    For i = 0 To cnt - 1
        Set d = CreateObject("Scripting.Dictionary")
        d("k") = Mid$("wnpsxua", toks(i).k, 1)
        d("t") = toks(i).t
        d("s") = map(toks(i).s)
        If toks(i).k = EK_S Then
            d("n") = toks(i).n
        Else
            e = map(toks(i).s + toks(i).n - 1) + 1
            d("n") = e - map(toks(i).s)
        End If
        d("f") = toks(i).f
        d("b") = IIf(IsSentenceStart(toks, i), 1, 0)
        out.Add d
    Next i
    SK_EYD_Tokens = JsonConverter.ConvertToJson(out)
End Function

' test hook: normalises `prior` first, then tokenizes `text` (no state may leak from the first call)
Public Function SK_EYD_TokensAfter(ByVal prior As String, ByVal text As String) As String
    Dim map() As Long
    EydNormalize prior, map
    SK_EYD_TokensAfter = SK_EYD_Tokens(text)
End Function

' ---------- document extraction, skip zones, offset map (Task 22) ----------
'
' EydParagraphs turns a document into engine paragraphs: the main story (body and table cells), then
' the footnotes, then the endnotes (R1). Headers, footers, text boxes and shapes are never read.
' Reading follows Spike 4 ("segment walk", docs/research/eyd/spikes/spike-4-ekstraksi.md):
'   1. Per story, once: the spans of fields (code + result, nested ones merged), content controls (with
'      their invisible marker positions), OMath zones, inline shapes and deleted / moved-from
'      revisions; the top-level table spans; the note ranges; the start of every list paragraph.
'   2. Per paragraph: the plain pieces between those spans are read through ONE story Range whose
'      TextRetrievalMode excludes hidden text. A piece whose text is as long as its positions maps
'      1:1; a shorter one is bisected by text length and positions without text (hidden text,
'      invisible markers) become absent; text longer than its positions cannot be mapped (peta).
'   3. NoProofing runs and italic runs are found by bisection on Range.NoProofing / Font.Italic
'      (never Find, never per character), only in a story that holds any. Word ignores white space
'      when it reports such an attribute, so every run is trimmed of white space at both ends.
'   4. F7: absent text (deleted revisions, hidden text) is removed and the map only jumps; skipped
'      text (fields, content controls, OMath, shapes, NoProofing runs, italic runs with skipItalic,
'      balanced quotes of QuoteGaps) becomes ONE U+FFFC per span. Chr(1) (shape), Chr(2) (note mark),
'      Chr(5) (comment mark), Chr(11) (line break), Chr(12) and Chr(14) (breaks) are replaced in place
'      by U+FFFC (1:1, inside a seg).
' Item (Scripting.Dictionary): story ("m" / "f<i>" / "e<i>"), start, end (paragraph range, mark
' included), text, segs ("textStart:docStart:len;..."), ph ("textPos:docStart:docEnd:kind;..."),
' ital ("textStart:len;..."), npWords, lang (id / en / ?), langWords (counted words, P2), zone,
' skipWhy, headingLevel (0 = body), headingCase (profile headings.<lvl>.case, "" if none).
' A fix may only touch a span that lies inside one seg and holds no U+FFFC (Spike 4).
' Task 35 (ruling R2, measured): the item stays a Dictionary. A VBA class item (clsEydPara) saved about 0.4 s
' of the 30k-word extraction (no first-call cost per new object) but every late-bound read or write of a
' class item cost about three times a Dictionary's, so the full check came out even and the live tick's
' model shift went from about 15 to about 50 ms (docs/research/eyd/kinerja.md).

Private Function NowMs() As Double
    Static f As Currency
    Dim c As Currency
    If f = 0 Then QueryPerformanceFrequency f
    QueryPerformanceCounter c
    If f = 0 Then NowMs = Timer * 1000# Else NowMs = CDbl(c) * 1000# / CDbl(f)
End Function

Private Sub InitRun(ByVal doc As Document)
    Dim st As Object
    Set mLvl = CreateObject("Scripting.Dictionary")
    Set mCaseOf = Nothing
    mShortWords = 8
    mEnRatio = 0.6
    mSkipItal = False
    mCaption = ""
    Set mProf = Nothing
    On Error Resume Next
    mCaption = doc.Styles(-35).NameLocal                ' wdStyleCaption
    Set st = EydData()("settings")
    If Not st Is Nothing Then
        If st.Exists("shortParaWords") Then mShortWords = CLng(st("shortParaWords"))
        If st.Exists("englishRatio") Then mEnRatio = CDbl(st("englishRatio"))
    End If
    mSkipItal = CBool(EydSetting("skipItalic"))
    EydList "@pustaka-judul"                            ' loaded before any walk timer starts
    On Error GoTo 0
    Set mProfDoc = doc                                  ' the profile is read only when a heading needs it
    ReDim lS(1 To 16): ReDim lE(1 To 16): ReDim lK(1 To 16)
    ReDim sgT(1 To 16): ReDim sgD(1 To 16): ReDim sgL(1 To 16)
    ReDim phT(1 To 8): ReDim phS(1 To 8): ReDim phE(1 To 8): ReDim phK(1 To 8)
    ReDim ruS(1 To 8): ReDim ruE(1 To 8)
    ReDim itS(1 To 8): ReDim itE(1 To 8)
End Sub

' Task 35 (live tick, P14): one tick walks back and reads two paragraphs (EydScanBefore, EydParagraphAt twice).
' Between EydScanTickBegin and EydScanTickEnd the run settings and the style-level cache of InitRun are made
' once for the tick's document instead of once per call; nothing they hold can change inside one tick.
' modEydLive ends the tick on every path (also after an error).
Public Sub EydScanTickBegin(ByVal doc As Document)
    InitRun doc
    Set mTickDoc = doc
End Sub

Public Sub EydScanTickEnd()
    Set mTickDoc = Nothing
End Sub

' Final review I1: a tick (or EydFreshBegin) holds the run settings now.
Public Function EydScanTickOn() As Boolean
    EydScanTickOn = Not mTickDoc Is Nothing
End Function

Private Function InTick(ByVal doc As Document) As Boolean
    If mTickDoc Is Nothing Then Exit Function
    InTick = (mTickDoc Is doc)
End Function

Private Function StyleLevel(ByVal doc As Document, ByVal sn As String) As Long
    Dim v As Long
    If Len(sn) = 0 Then StyleLevel = 10: Exit Function
    If mLvl.Exists(sn) Then StyleLevel = mLvl(sn): Exit Function
    v = 10
    On Error Resume Next
    v = doc.Styles(sn).ParagraphFormat.OutlineLevel
    On Error GoTo 0
    mLvl(sn) = v
    StyleLevel = v
End Function

Private Function ParaStyle(ByVal p As Paragraph) As String
    On Error Resume Next
    ParaStyle = p.Style
End Function

Private Function HeadingCaseOf(ByVal lvl As Long) As String
    Dim v As Variant
    If lvl < 1 Or lvl > 9 Then Exit Function
    If mCaseOf Is Nothing Then
        Set mCaseOf = CreateObject("Scripting.Dictionary")
        On Error Resume Next
        Set mProf = GetDocProfile(mProfDoc)
        On Error GoTo 0
    End If
    If mCaseOf.Exists(lvl) Then HeadingCaseOf = mCaseOf(lvl): Exit Function
    If Not mProf Is Nothing Then
        On Error Resume Next
        v = ProfileGet(mProf, "headings." & lvl & ".case")
        On Error GoTo 0
        If Not IsObject(v) Then
            If Not IsEmpty(v) And Not IsNull(v) Then HeadingCaseOf = LCase$(Trim$(CStr(v)))
        End If
    End If
    mCaseOf(lvl) = HeadingCaseOf
End Function

Public Function IsCodeFont(ByVal fontName As String) As Boolean
    Select Case LCase$(Trim$(fontName))
    Case "courier new", "consolas", "lucida console", "courier"
        IsCodeFont = True
    End Select
End Function

' ---------- span lists ----------

Private Sub AddSpan(ByVal s As Long, ByVal e As Long, ByVal k As String)
    If e <= s Then Exit Sub
    spN = spN + 1
    If spN > UBound(spS) Then
        ReDim Preserve spS(1 To spN * 2): ReDim Preserve spE(1 To spN * 2): ReDim Preserve spK(1 To spN * 2)
    End If
    spS(spN) = s: spE(spN) = e: spK(spN) = k
End Sub

Private Sub LAdd(ByVal s As Long, ByVal e As Long, ByVal k As String)
    If e <= s Then Exit Sub
    lN = lN + 1
    If lN > UBound(lS) Then
        ReDim Preserve lS(1 To lN * 2): ReDim Preserve lE(1 To lN * 2): ReDim Preserve lK(1 To lN * 2)
    End If
    lS(lN) = s: lE(lN) = e: lK(lN) = k
End Sub

' local span clipped to the body [lo, hi)
Private Sub LAddClip(ByVal s As Long, ByVal e As Long, ByVal k As String, ByVal lo As Long, ByVal hi As Long)
    If s < lo Then s = lo
    If e > hi Then e = hi
    LAdd s, e, k
End Sub

' The n inline shapes inside [a, b) of q's story as "S" spans (story spans; local ones clipped to [lo, hi)
' when toLocal), found by bisection on Range.InlineShapes.Count. Never InlineShape.Range: once anything
' has read one, Word makes every later header/footer change of the session several times slower (page
' numbering after Periksa EYD, 2026-12-21: section loop 0.7 s -> 5.9 s on 391 pages). q is moved.
Private Sub ShapeSpans(ByVal q As Range, ByVal a As Long, ByVal b As Long, ByVal n As Long, _
                       ByVal toLocal As Boolean, ByVal lo As Long, ByVal hi As Long)
    Dim m As Long, nl As Long, nr As Long
    If n <= 0 Or b <= a Then Exit Sub
    If b - a = 1 Then
        If toLocal Then LAddClip a, b, "S", lo, hi Else AddSpan a, b, "S"
        Exit Sub
    End If
    m = (a + b) \ 2
    q.SetRange a, m
    nl = q.InlineShapes.Count
    q.SetRange m, b
    nr = q.InlineShapes.Count
    If nl + nr < n Then                                 ' a shape longer than one position lies across m
        If toLocal Then LAddClip m - 1, m + 1, "S", lo, hi Else AddSpan m - 1, m + 1, "S"
    End If
    ShapeSpans q, a, m, nl, toLocal, lo, hi
    ShapeSpans q, m, b, nr, toLocal, lo, hi
End Sub

' Sort by start, then union overlapping spans. Union rules (Spike 4): two gaps stay a gap; a gap that
' contains a placeholder stays a gap; a placeholder that contains anything stays a placeholder; a gap
' partly overlapped by a later placeholder becomes that placeholder.
Private Sub SortMerge(ByRef a() As Long, ByRef b() As Long, ByRef k() As String, ByRef n As Long)
    Dim i As Long, j As Long, s As Long, e As Long, kk As String, m As Long
    For i = 2 To n
        s = a(i): e = b(i): kk = k(i): j = i - 1
        Do While j >= 1
            If a(j) <= s Then Exit Do
            a(j + 1) = a(j): b(j + 1) = b(j): k(j + 1) = k(j)
            j = j - 1
        Loop
        a(j + 1) = s: b(j + 1) = e: k(j + 1) = kk
    Next i
    If n < 2 Then Exit Sub
    m = 1
    For i = 2 To n
        If a(i) < b(m) Then
            If k(m) = "D" And k(i) <> "D" And b(i) > b(m) Then k(m) = k(i)
            If b(i) > b(m) Then b(m) = b(i)
        Else
            m = m + 1
            a(m) = a(i): b(m) = b(i): k(m) = k(i)
        End If
    Next i
    n = m
End Sub

Private Sub AppendSeg(ByVal tpos As Long, ByVal dpos As Long, ByVal n As Long)
    If n <= 0 Then Exit Sub
    If segCnt > 0 Then
        If sgT(segCnt) + sgL(segCnt) = tpos And sgD(segCnt) + sgL(segCnt) = dpos Then
            sgL(segCnt) = sgL(segCnt) + n
            Exit Sub
        End If
    End If
    segCnt = segCnt + 1
    If segCnt > UBound(sgT) Then
        ReDim Preserve sgT(1 To segCnt * 2): ReDim Preserve sgD(1 To segCnt * 2): ReDim Preserve sgL(1 To segCnt * 2)
    End If
    sgT(segCnt) = tpos: sgD(segCnt) = dpos: sgL(segCnt) = n
End Sub

Private Sub AddPh(ByVal tpos As Long, ByVal s As Long, ByVal e As Long, ByVal k As String)
    phN = phN + 1
    If phN > UBound(phT) Then
        ReDim Preserve phT(1 To phN * 2): ReDim Preserve phS(1 To phN * 2)
        ReDim Preserve phE(1 To phN * 2): ReDim Preserve phK(1 To phN * 2)
    End If
    phT(phN) = tpos: phS(phN) = s: phE(phN) = e: phK(phN) = k
End Sub

Private Sub AddRun(ByVal a As Long, ByVal b As Long)
    If b <= a Then Exit Sub
    If ruN > 0 Then
        If ruE(ruN) = a Then ruE(ruN) = b: Exit Sub
    End If
    ruN = ruN + 1
    If ruN > UBound(ruS) Then
        ReDim Preserve ruS(1 To ruN * 2): ReDim Preserve ruE(1 To ruN * 2)
    End If
    ruS(ruN) = a: ruE(ruN) = b
End Sub

Private Sub AddItal(ByVal a As Long, ByVal b As Long)
    itN = itN + 1
    If itN > UBound(itS) Then
        ReDim Preserve itS(1 To itN * 2): ReDim Preserve itE(1 To itN * 2)
    End If
    itS(itN) = a: itE(itN) = b
End Sub

Private Function FieldEnd(ByVal f As Field) As Long
    ' Word drops the separator of an empty result (Spike 4): no result -> the field ends after its code
    On Error GoTo NoResult
    If f.Result.End > f.Result.Start Then
        FieldEnd = f.Result.End + 1
        Exit Function
    End If
NoResult:
    FieldEnd = f.Code.End + 1
End Function

Private Function FieldKind(ByVal f As Field) As String
    Dim cr As Range
    FieldKind = "F"
    On Error Resume Next
    Select Case f.Type
    Case WD_FIELD_SEQ: FieldKind = "Q"
    Case WD_FIELD_STYLEREF: FieldKind = "R"
    Case WD_FIELD_EMPTY
        ' an unknown type: the first 12 chars of the code only (a citation code can be long)
        Set cr = f.Code.Duplicate
        If cr.End > cr.Start + 12 Then cr.End = cr.Start + 12
        If UCase$(Left$(LTrim$(cr.Text), 8)) = "STYLEREF" Then FieldKind = "R"
    End Select
End Function

' ---------- per story ----------

Private Sub CollectStory(ByVal doc As Document, ByVal sr As Range)
    Dim f As Field, cc As ContentControl, om As OMath, rv As Revision, t As Table
    Dim lp As Paragraph, i As Long, n As Long
    spN = 0
    ReDim spS(1 To 16): ReDim spE(1 To 16): ReDim spK(1 To 16)
    If sr.Fields.Count > 0 Then
        For Each f In sr.Fields
            AddSpan f.Code.Start - 1, FieldEnd(f), FieldKind(f)
        Next f
    End If
    If sr.ContentControls.Count > 0 Then
        For Each cc In sr.ContentControls
            AddSpan cc.Range.Start - 1, cc.Range.End + 1, "C"   ' one invisible marker position each side
        Next cc
    End If
    If sr.OMaths.Count > 0 Then
        For Each om In sr.OMaths
            AddSpan om.Range.Start, om.Range.End, "M"
        Next om
    End If
    n = sr.InlineShapes.Count
    If n > 0 Then ShapeSpans sr.Duplicate, sr.Start, sr.End, n, False, 0, 0
    If sr.Revisions.Count > 0 Then
        For Each rv In sr.Revisions
            If rv.Type = WD_REV_DELETE Or rv.Type = WD_REV_MOVED_FROM Then AddSpan rv.Range.Start, rv.Range.End, "D"
        Next rv
    End If
    SortMerge spS, spE, spK, spN
    tbN = 0
    ReDim tbS(1 To sr.Tables.Count + 1): ReDim tbE(1 To sr.Tables.Count + 1)
    If sr.Tables.Count > 0 Then
        For Each t In sr.Tables
            tbN = tbN + 1: tbS(tbN) = t.Range.Start: tbE(tbN) = t.Range.End
        Next t
    End If
    ntN = 0
    If sr.StoryType = wdFootnotesStory Then
        ntN = doc.Footnotes.Count
        ReDim ntS(1 To ntN + 1): ReDim ntE(1 To ntN + 1)
        For i = 1 To ntN
            ntS(i) = doc.Footnotes(i).Range.Start: ntE(i) = doc.Footnotes(i).Range.End
        Next i
    ElseIf sr.StoryType = wdEndnotesStory Then
        ntN = doc.Endnotes.Count
        ReDim ntS(1 To ntN + 1): ReDim ntE(1 To ntN + 1)
        For i = 1 To ntN
            ntS(i) = doc.Endnotes(i).Range.Start: ntE(i) = doc.Endnotes(i).Range.End
        Next i
    End If
    Set mListAt = Nothing
    If sr.ListParagraphs.Count > 0 Then
        Set mListAt = CreateObject("Scripting.Dictionary")
        For Each lp In sr.ListParagraphs
            mListAt(lp.Range.Start) = True
        Next lp
    End If
End Sub

' A copy of src whose Text is what the reader sees: no hidden text, field results instead of codes.
Public Function NewReader(ByVal src As Range) As Range
    Dim q As Range
    Set q = src.Duplicate
    q.TextRetrievalMode.IncludeHiddenText = False
    q.TextRetrievalMode.IncludeFieldCodes = False
    Set NewReader = q
End Function

Private Sub WalkStory(ByVal doc As Document, ByVal sr As Range, ByVal prefix As String, ByVal out As Collection)
    Dim p As Paragraph, r As Range, q As Range, it As Object
    Dim ps As Long, pe As Long, be As Long, k As Long, j As Long, tk As Long, nk As Long
    Dim inTab As Boolean, isList As Boolean, italOn As Boolean, npOn As Boolean, fontOn As Boolean
    Dim key As String, bib As Long, isCode As Boolean, stFont As String
    CollectStory doc, sr
    italOn = (sr.Font.Italic <> 0)                      ' one read per story; per paragraph only when needed
    npOn = (sr.NoProofing <> 0)
    stFont = sr.Font.Name
    fontOn = (Len(stFont) = 0)
    If Not fontOn Then fontOn = IsCodeFont(stFont)
    Set q = NewReader(sr)
    k = 1: tk = 1: nk = 1
    For Each p In sr.Paragraphs
        Set r = p.Range
        ps = r.Start: pe = r.End: be = pe - 1           ' the paragraph / cell mark is one position
        If be > ps Then
            Do While k <= spN
                If spE(k) > ps Then Exit Do
                k = k + 1
            Loop
            lN = 0
            j = k
            Do While j <= spN
                If spS(j) >= be Then Exit Do
                LAddClip spS(j), spE(j), spK(j), ps, be
                j = j + 1
            Loop
            Set it = BuildItem(q, r, ps, pe, italOn, npOn)
            Do While tk <= tbN
                If tbE(tk) > ps Then Exit Do
                tk = tk + 1
            Loop
            inTab = False
            If tk <= tbN Then inTab = (tbS(tk) <= ps)
            key = prefix
            If ntN > 0 Then
                Do While nk < ntN
                    If ps < ntE(nk) Then Exit Do
                    nk = nk + 1
                Loop
                key = prefix & nk
            End If
            isList = False
            If Not mListAt Is Nothing Then isList = mListAt.Exists(ps)
            isCode = False
            If fontOn And Len(it("text")) > 0 Then isCode = IsCodeFont(r.Font.Name)
            Finish doc, p, it, key, ParaStyle(p), inTab, isList, isCode, bib, True
            out.Add it
        End If
    Next p
End Sub

' ---------- per paragraph ----------

Private Function IsBlankCode(ByVal c As Long) As Boolean
    IsBlankCode = (c = 32 Or c = 9 Or c = 11 Or c = 160 Or c = 8239)
End Function

' Trims white space off both ends of the run [a, b); False when only white space is left. A run whose
' text is not as long as its positions (hidden text, fields inside) is kept as it is.
Private Function TrimRun(ByVal q As Range, ByRef a As Long, ByRef b As Long, ByRef t As String) As Boolean
    Dim i As Long, j As Long, a0 As Long
    q.SetRange a, b
    t = q.Text
    If Len(t) <> b - a Then TrimRun = True: Exit Function
    i = 1
    Do While i <= Len(t)
        If Not IsBlankCode(AscW(Mid$(t, i, 1)) And &HFFFF&) Then Exit Do
        i = i + 1
    Loop
    If i > Len(t) Then Exit Function
    j = Len(t)
    Do While IsBlankCode(AscW(Mid$(t, j, 1)) And &HFFFF&)
        j = j - 1
    Loop
    a0 = a
    a = a0 + i - 1
    b = a0 + j
    t = Mid$(t, i, j - i + 1)
    TrimRun = True
End Function

' Runs of [a, b) with Font.Italic (ital) or NoProofing set, by bisection: both return wdUndefined for a
' mixed range. About 2 * log2(length) reads per run boundary.
Private Sub SplitAttr(ByVal q As Range, ByVal a As Long, ByVal b As Long, ByVal ital As Boolean)
    Dim v As Long, m As Long
    If b <= a Then Exit Sub
    q.SetRange a, b
    If ital Then v = q.Font.Italic Else v = q.NoProofing
    If v = 0 Then Exit Sub
    If v <> WD_UNDEF Then
        AddRun a, b
        Exit Sub
    End If
    If b - a = 1 Then Exit Sub                          ' an undefined single position (field char, marker)
    m = (a + b) \ 2
    SplitAttr q, a, m, ital
    SplitAttr q, m, b, ital
End Sub

Private Function Inplace(ByVal t As String) As String
    Dim c As Variant
    For Each c In Array(1, 2, 5, 11, 12, 14)
        If InStr(t, Chr$(c)) > 0 Then t = Replace(t, Chr$(c), ChrW$(OBJ_CHAR))
    Next c
    Inplace = t
End Function

Private Sub ReadPiece(ByVal q As Range, ByVal a As Long, ByVal b As Long, ByRef txt As String, ByRef bad As Boolean)
    Dim t As String, m As Long
    If b <= a Or bad Then Exit Sub
    q.SetRange a, b
    t = q.Text
    If Len(mMapFault) > 0 Then
        If InStr(t, mMapFault) > 0 Then bad = True: Exit Sub
    End If
    If Len(t) = b - a Then
        AppendSeg Len(txt), a, b - a
        txt = txt & Inplace(t)
    ElseIf Len(t) = 0 Then
        ' nothing visible in the whole piece (hidden text, invisible markers): absent
    ElseIf Len(t) < b - a Then
        m = (a + b) \ 2
        ReadPiece q, a, m, txt, bad
        ReadPiece q, m, b, txt, bad
    Else
        bad = True                                       ' more text than positions: cannot be mapped
    End If
End Sub

Private Function WordCount(ByVal t As String) As Long
    Dim map() As Long, toks() As EydTok, n As Long, i As Long
    n = EydTokenizeRaw(t, map, toks)
    For i = 0 To n - 1
        If toks(i).k = EK_W Then WordCount = WordCount + 1
    Next i
End Function

' M8: True when the NoProofing runs (ruS/ruE) together with the local spans already in lS/lE (fields,
' controls, OMath, shapes, deleted text) cover every position of [ps, be): a marked paragraph that holds
' a field is still wholly marked (SplitAttr leaves out the undefined field characters).
Private Function CoveredWhole(ByVal ps As Long, ByVal be As Long) As Boolean
    Dim m() As Byte, j As Long, x As Long, a As Long, b As Long
    ReDim m(0 To be - ps - 1)
    For j = 1 To ruN
        For x = ruS(j) To ruE(j) - 1
            m(x - ps) = 1
        Next x
    Next j
    For j = 1 To lN
        a = lS(j): If a < ps Then a = ps
        b = lE(j): If b > be Then b = be
        For x = a To b - 1
            m(x - ps) = 1
        Next x
    Next j
    For x = 0 To be - ps - 1
        If m(x) = 0 Then Exit Function
    Next x
    CoveredWhole = True
End Function

' The paragraph [ps, pe) with its local spans already in lS/lE/lK. Fills text, segs, ph, ital,
' npWords, and the internal keys bad (peta) and npWhole.
Private Function BuildItem(ByVal q As Range, ByVal r As Range, ByVal ps As Long, ByVal pe As Long, _
                           ByVal italOn As Boolean, ByVal npOn As Boolean) As Object
    Dim it As Object, be As Long, v As Long, j As Long, x As Long, a As Long, b As Long, cur As Long
    Dim txt As String, bad As Boolean, npWords As Long, npWhole As Boolean, cov As Long, t As String
    Dim segs As String, ph As String, ital As String, gaps As String
    On Error GoTo Fail
    be = pe - 1
    Set it = CreateObject("Scripting.Dictionary")
    segCnt = 0: phN = 0: itN = 0
    ' NoProofing runs: one placeholder each, also when the whole paragraph is marked (F7, F51)
    If npOn Then
        ruN = 0
        v = r.NoProofing
        If v = WD_UNDEF Then
            SplitAttr q, ps, be, False
        ElseIf v <> 0 Then
            AddRun ps, be
        End If
        For j = 1 To ruN
            cov = cov + ruE(j) - ruS(j)
        Next j
        npWhole = (ruN > 0 And cov >= be - ps)
        If ruN > 0 And Not npWhole Then npWhole = CoveredWhole(ps, be)
        For j = 1 To ruN
            a = ruS(j): b = ruE(j)
            If TrimRun(q, a, b, t) Then
                LAdd a, b, "N"
                npWords = npWords + WordCount(t)
            End If
        Next j
    End If
    ' italic runs (P2, HM-03); with skipItalic each run is a placeholder (F7)
    If italOn Then
        ruN = 0
        v = r.Font.Italic
        If v = WD_UNDEF Then
            SplitAttr q, ps, be, True
        ElseIf v <> 0 Then
            AddRun ps, be
        End If
        For j = 1 To ruN
            a = ruS(j): b = ruE(j)
            If TrimRun(q, a, b, t) Then
                AddItal a, b
                If mSkipItal Then LAdd a, b, "I"
            End If
        Next j
    End If
    If lN > 1 Then SortMerge lS, lE, lK, lN
    cur = ps
    For j = 1 To lN
        a = lS(j): b = lE(j)
        If a > cur Then ReadPiece q, cur, a, txt, bad
        If lK(j) <> "D" Then
            AddPh Len(txt), a, b, lK(j)
            txt = txt & ChrW$(OBJ_CHAR)
        End If
        If b > cur Then cur = b
    Next j
    If cur < be Then ReadPiece q, cur, be, txt, bad    ' the common case: one read for the whole body
Fin:
    If bad Then
        txt = "": segCnt = 0: phN = 0: itN = 0
    Else
        gaps = QuoteGaps(txt)
        If Len(gaps) > 0 Then CollapseSpans txt, gaps
    End If
    For j = 1 To segCnt
        segs = segs & sgT(j) & ":" & sgD(j) & ":" & sgL(j) & ";"
    Next j
    For j = 1 To phN
        ph = ph & phT(j) & ":" & phS(j) & ":" & phE(j) & ":" & phK(j) & ";"
    Next j
    For x = 1 To itN
        For j = 1 To segCnt
            a = itS(x): If a < sgD(j) Then a = sgD(j)
            b = itE(x): If b > sgD(j) + sgL(j) Then b = sgD(j) + sgL(j)
            If b > a Then ital = ital & (sgT(j) + a - sgD(j)) & ":" & (b - a) & ";"
        Next j
    Next x
    it("story") = ""
    it("start") = ps
    it("end") = pe
    it("text") = txt
    it("segs") = segs
    it("ph") = ph
    it("ital") = ital
    it("npWords") = npWords
    it("bad") = bad
    it("npWhole") = npWhole
    Set BuildItem = it
    Exit Function
Fail:
    WriteLog "WARN  EYD: paragraph at " & ps & " not mapped (" & Err.Number & " " & Err.Description & ")"
    bad = True
    If it Is Nothing Then Set it = CreateObject("Scripting.Dictionary")
    Resume Fin
End Function

' Replaces each "start:len;" text span of gaps (balanced quotes, P8) by one U+FFFC whose document
' span runs from the first to the last character of the span; segs and ph are rebuilt.
Private Sub CollapseSpans(ByRef txt As String, ByVal gaps As String)
    Dim n As Long, i As Long, j As Long, qs As Long, ql As Long, pos As Long, nt As String
    Dim cS() As Long, cE() As Long, cK() As String, g() As String, f() As String
    n = Len(txt)
    If n = 0 Then Exit Sub
    ReDim cS(0 To n - 1): ReDim cE(0 To n - 1): ReDim cK(0 To n - 1)
    For j = 1 To segCnt
        For i = 0 To sgL(j) - 1
            cS(sgT(j) + i) = sgD(j) + i
            cE(sgT(j) + i) = sgD(j) + i + 1
        Next i
    Next j
    For j = 1 To phN
        cS(phT(j)) = phS(j): cE(phT(j)) = phE(j): cK(phT(j)) = phK(j)
    Next j
    segCnt = 0: phN = 0
    g = Split(gaps, ";")
    For j = 0 To UBound(g)
        If Len(g(j)) > 0 Then
            f = Split(g(j), ":")
            qs = CLng(f(0)): ql = CLng(f(1))
            If qs >= pos And ql > 0 And qs + ql <= n Then
                CopyChars txt, cS, cE, cK, pos, qs, nt
                AddPh Len(nt), cS(qs), cE(qs + ql - 1), "P"
                nt = nt & ChrW$(OBJ_CHAR)
                pos = qs + ql
            End If
        End If
    Next j
    CopyChars txt, cS, cE, cK, pos, n, nt
    txt = nt
End Sub

Private Sub CopyChars(ByVal txt As String, ByRef cS() As Long, ByRef cE() As Long, ByRef cK() As String, _
                      ByVal a As Long, ByVal b As Long, ByRef nt As String)
    Dim i As Long, bOff As Long
    If b <= a Then Exit Sub
    bOff = Len(nt)
    For i = a To b - 1
        If Len(cK(i)) = 0 Then
            AppendSeg bOff + i - a, cS(i), 1
        Else
            AddPh bOff + i - a, cS(i), cE(i), cK(i)
        End If
    Next i
    nt = nt & Mid$(txt, a + 1, b - a)
End Sub

' P8: "start:len;..." raw offsets of the balanced-quote spans of one paragraph, quotes included.
' Outside a quote, " or U+201C opens; inside, the next " or U+201D closes. A U+201D outside a quote
' is ignored; an opener left open at the end skips nothing; quotes never pair across paragraphs.
Public Function QuoteGaps(ByVal raw As String) As String
    Dim i As Long, c As Long, op As Long, out As String, b() As Byte
    If InStr(raw, """") = 0 And InStr(raw, ChrW$(8220)) = 0 Then Exit Function
    b = raw
    op = -1
    For i = 0 To Len(raw) - 1
        c = CLng(b(2 * i + 1)) * 256& + b(2 * i)
        If op < 0 Then
            If c = 34 Or c = 8220 Then op = i
        ElseIf c = 34 Or c = 8221 Then
            out = out & op & ":" & (i - op + 1) & ";"
            op = -1
        End If
    Next i
    QuoteGaps = out
End Function

' Owner decision 10.13: a heading whose text (lower case, trimmed, spaces collapsed, trailing . : ;
' and spaces stripped) is a variant of pustaka-judul.tsv.
Public Function IsBiblioHeading(ByVal text As String) As Boolean
    Dim s As String, c As Variant
    s = text
    For Each c In Array(13, 7, 11, 9, 160, 8239, OBJ_CHAR)
        s = Replace(s, ChrW$(c), " ")
    Next c
    s = LCase$(Trim$(s))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Do While Len(s) > 0
        Select Case Right$(s, 1)
        Case ".", ":", ";", " "
            s = Left$(s, Len(s) - 1)
        Case Else
            Exit Do
        End Select
    Loop
    If Len(s) = 0 Then Exit Function
    IsBiblioHeading = EydList("@pustaka-judul").Exists(s)
End Function

Private Function IsArabicCode(ByVal c As Long) As Boolean
    IsArabicCode = (c >= &H600& And c <= &H6FF&) Or (c >= &H750& And c <= &H77F&) Or _
                   (c >= &H8A0& And c <= &H8FF&) Or (c >= &HFB50& And c <= &HFDFF&) Or _
                   (c >= &HFE70& And c <= &HFEFF&)
End Function

' P2: counted words = words outside placeholders and outside italic runs; enW = those for which
' IsEnglishToken holds (F64). A light scan, not EydTokenizeRaw (which the engine runs again per
' paragraph): a word is a run of letters with inner "-", "'" or U+2019, soft hyphens (U+00AD, Chr(31))
' dropped, as the normaliser and tokenizer do; a non-space run
' that looks like a URL, DOI or e-mail address holds no word. Also the Arabic share: Arabic chars
' and all non-blank, non-placeholder chars.
Private Sub LangCount(ByVal txt As String, ByVal ital As String, ByRef counted As Long, ByRef enW As Long, _
                      ByRef arab As Long, ByRef chars As Long)
    Dim n As Long, i As Long, j As Long, k As Long, r As Long, c As Long, inIt As Boolean
    Dim iA() As Long, iL() As Long, itCnt As Long, g() As String, f() As String, b() As Byte, cd() As Long
    Dim lo As String, w As String, en As Object, runLo As String, odd As Boolean
    n = Len(txt)
    If n = 0 Then Exit Sub
    If Not mCCOk Then CharClassInit
    If Len(ital) > 0 Then
        g = Split(ital, ";")
        ReDim iA(0 To UBound(g)): ReDim iL(0 To UBound(g))
        For j = 0 To UBound(g)
            If Len(g(j)) > 0 Then
                f = Split(g(j), ":")
                iA(itCnt) = CLng(f(0)): iL(itCnt) = CLng(f(1)): itCnt = itCnt + 1
            End If
        Next j
    End If
    b = txt
    ReDim cd(0 To n + 1)
    For i = 0 To n - 1
        c = CLng(b(2 * i + 1)) * 256& + b(2 * i)
        cd(i) = c
        If Not ((mCC(c) And CC_BLANK) <> 0) And c <> OBJ_CHAR Then
            chars = chars + 1
            If IsArabicCode(c) Then arab = arab + 1
        End If
    Next i
    cd(n) = 32
    lo = LCase$(txt)
    Set en = EydEnglish()
    i = 0
    Do While i < n
        If ((mCC(cd(i)) And CC_BLANK) <> 0) Then
            i = i + 1
        Else
            r = i
            Do While r < n
                If ((mCC(cd(r)) And CC_BLANK) <> 0) Then Exit Do
                r = r + 1
            Loop
            runLo = Mid$(lo, i + 1, r - i)
            If InStr(runLo, "://") = 0 And InStr(runLo, "@") = 0 And Left$(runLo, 4) <> "www." _
               And Left$(runLo, 4) <> "doi:" Then
                j = i
                Do While j < r
                    If ((mCC(cd(j)) And CC_LET) <> 0) Then
                        k = j
                        odd = False
                        Do
                            Do While ((mCC(cd(k)) And CC_LET) <> 0)
                                k = k + 1
                            Loop
                            c = cd(k)
                            If (c = 45 Or c = 39 Or c = 8217 Or c = 173 Or c = 31) And ((mCC(cd(k + 1)) And CC_LET) <> 0) Then
                                If c <> 45 And c <> 39 Then odd = True
                                k = k + 1
                            Else
                                Exit Do
                            End If
                        Loop
                        inIt = False
                        For c = 0 To itCnt - 1
                            If j >= iA(c) And j < iA(c) + iL(c) Then inIt = True: Exit For
                        Next c
                        If Not inIt Then
                            counted = counted + 1
                            w = Mid$(lo, j + 1, k - j)
                            If odd Then                 ' as the normaliser: U+2019 -> ', soft hyphens dropped
                                w = Replace(Replace(Replace(w, ChrW$(8217), "'"), ChrW$(173), ""), Chr$(31), "")
                            End If
                            If en.Exists(w) Then
                                If IsEnglishToken(w) Then enW = enW + 1
                            End If
                        End If
                        j = k
                    Else
                        j = j + 1
                    End If
                Loop
            End If
            i = r
        End If
    Loop
End Sub

' caption: the built-in Caption style; or at most one word (the label), then a SEQ field as the first
' placeholder, or a STYLEREF field (chapter number) first and the SEQ field second
Private Function IsCaption(ByVal sn As String, ByVal txt As String) As Boolean
    Dim pre As String
    If Len(mCaption) > 0 And sn = mCaption Then IsCaption = True: Exit Function
    If phN = 0 Then Exit Function
    pre = Trim$(Left$(txt, phT(1)))
    If InStr(pre, " ") > 0 Then Exit Function
    If phK(1) = "Q" Then
        IsCaption = True
    ElseIf phK(1) = "R" And phN >= 2 Then
        IsCaption = (phK(2) = "Q")
    End If
End Function

' Zone, skip reason, language and story key. bib: 0 outside the bibliography zone, 1 inside, 2 unknown
' (EydParagraphAt walk cap). fullRun: headings update bib (the document walk); EydParagraphAt passes
' the walk result instead.
Private Sub Finish(ByVal doc As Document, ByVal p As Paragraph, ByVal it As Object, ByVal key As String, _
                   ByVal sn As String, ByVal inTab As Boolean, ByVal isList As Boolean, ByVal isCode As Boolean, _
                   ByRef bib As Long, ByVal fullRun As Boolean)
    Dim lvl As Long, txt As String, why As String, zone As String, opener As Boolean, closer As Boolean
    Dim counted As Long, enW As Long, arab As Long, chars As Long, lang As String, inZone As Boolean
    txt = it("text")
    it("story") = key
    lvl = StyleLevel(doc, sn)
    If lvl < 1 Or lvl > 9 Then lvl = 0
    If sn = ST_NONCHAPTER And lvl = 0 Then lvl = 1
    If key = "m" And lvl = 0 Then lvl = DirectOpenerLevel(p, txt)
    If key = "m" And lvl > 0 Then
        If IsBiblioHeading(txt) Then
            opener = True
        ElseIf sn = ST_NONCHAPTER Or lvl = 1 Then
            closer = True
        End If
    End If
    If key = "m" Then it("zoneIn") = bib Else it("zoneIn") = 2      ' Task 27: the walk the live tick saves
    If fullRun Then
        If opener Then bib = 1
        If closer Then bib = 0
    End If
    If key <> "m" Then
        it("zoneOut") = 2
    ElseIf opener Then
        it("zoneOut") = 1
    ElseIf closer Then
        it("zoneOut") = 0
    Else
        it("zoneOut") = bib
    End If
    If key = "m" And Not opener And Not closer Then inZone = (bib = 1)
    LangCount txt, CStr(it("ital")), counted, enW, arab, chars
    If counted < mShortWords Then
        lang = "?"
    ElseIf enW >= mEnRatio * counted Then
        lang = "en"
    Else
        lang = "id"
    End If
    If it("bad") Then
        why = "peta"
    ElseIf Len(txt) = 0 Then
        why = "tersembunyi"
    ElseIf sn = ST_BIBLIO Or inZone Then
        why = "pustaka"
    ElseIf key = "m" And bib = 2 And Not opener And Not closer Then
        why = "peta"
    ElseIf sn = ST_QUOTE Then
        why = "kutipan"
    ElseIf it("npWhole") Then
        why = "data"
    ElseIf isCode Then
        why = "kode"
    ElseIf chars > 0 And arab * 10 >= chars * 3 Then
        why = "arab"
    ElseIf lang = "en" Then
        why = "asing"
    End If
    If Len(why) > 0 Then
        zone = "skip"
    ElseIf lvl > 0 Or sn = ST_COVER Or sn = ST_SUBTITLE Then
        zone = "judul"
    ElseIf IsCaption(sn, txt) Then
        zone = "keterangan"
    ElseIf inTab Then
        zone = "tabel"
    ElseIf key <> "m" Then
        zone = "catatan"
    ElseIf isList Then
        zone = "poin"
    Else
        zone = "isi"
    End If
    it.Remove "bad"
    it.Remove "npWhole"
    it("lang") = lang
    it("langWords") = counted
    it("zone") = zone
    it("skipWhy") = why
    it("headingLevel") = lvl
    it("headingCase") = HeadingCaseOf(lvl)
End Sub

' P2: the majority language of one run (en when en paragraphs hold more counted words than id ones,
' over paragraphs not skipped for another reason); "?" paragraphs follow it.
Private Sub ApplyMajority(ByVal out As Collection)
    Dim it As Object, enS As Long, idS As Long, maj As String
    For Each it In out
        If it("skipWhy") = "" Or it("skipWhy") = "asing" Then
            If it("lang") = "en" Then enS = enS + it("langWords")
            If it("lang") = "id" Then idS = idS + it("langWords")
        End If
    Next it
    maj = "id"
    If enS > idS Then maj = "en"
    mLastMajority = maj
    If maj <> "en" Then Exit Sub
    For Each it In out
        If it("lang") = "?" And it("zone") <> "skip" Then
            it("zone") = "skip"
            it("skipWhy") = "asing"
        End If
    Next it
End Sub

Public Function EydParagraphs(ByVal doc As Document) As Collection
    Dim out As New Collection, t0 As Double
    On Error GoTo Fail
    t0 = NowMs()
    EydStageReset                                       ' Task 35: the stage times of this check
    mLastOk = False
    mLastMajority = "id"
    InitRun doc
    WalkStory doc, doc.StoryRanges(wdMainTextStory), "m", out
    If mRunFault Then Err.Raise vbObjectError + 621, "EydParagraphs", "test fault"
    If doc.Footnotes.Count > 0 Then WalkStory doc, doc.StoryRanges(wdFootnotesStory), "f", out
    If doc.Endnotes.Count > 0 Then WalkStory doc, doc.StoryRanges(wdEndnotesStory), "e", out
    ApplyMajority out
    mLastOk = True
    mLastMs = NowMs() - t0
    EydStageAdd EYD_ST_EXTRACT, mLastMs
    Set EydParagraphs = out
    Exit Function
Fail:
    WriteLog "ERROR EYD: extraction stopped (" & Err.Number & " " & Err.Description & ")"
    mLastOk = False
    On Error Resume Next
    ApplyMajority out                                   ' the paragraphs read so far still follow P2
    On Error GoTo 0
    mLastMs = NowMs() - t0
    EydStageAdd EYD_ST_EXTRACT, mLastMs
    Set EydParagraphs = out
End Function

' P2 (ruling, Task 23 fix round): "id" or "en", the majority language ApplyMajority found in the last
' EydParagraphs run (also after a partial run); EydDocLanguage keeps it per document.
Public Function EydLastMajority() As String
    If Len(mLastMajority) = 0 Then EydLastMajority = "id" Else EydLastMajority = mLastMajority
End Function

' M1: False when the last EydParagraphs run stopped on an error and returned only the paragraphs read
' so far (Tasks 23 and 25 tell the user that the check was incomplete).
Public Function EydLastRunComplete() As Boolean
    EydLastRunComplete = mLastOk
End Function

Private Function NoteIndex(ByVal notes As Object, ByVal ps As Long) As Long
    Dim i As Long
    For i = 1 To notes.Count
        If ps < notes(i).Range.End Then NoteIndex = i: Exit Function
    Next i
    NoteIndex = notes.Count
End Function

' I1: a paragraph whose style is body text but whose own (direct) outline level is 1-9 is a heading. Only
' a short text that is a pustaka-judul variant can open the zone, so only such a paragraph pays for the
' Paragraph.OutlineLevel read (slow in a loop, Spike 4). 0 when it is not such an opener. A direct level-1
' closer is not looked for: missing one only makes the zone longer (misses, never false positives).
Private Function DirectOpenerLevel(ByVal p As Paragraph, ByVal txt As String) As Long
    Dim v As Long
    If p Is Nothing Then Exit Function
    If Len(txt) = 0 Or Len(txt) > OPENER_MAX Then Exit Function
    If Not IsBiblioHeading(txt) Then Exit Function
    v = 10
    On Error Resume Next
    v = p.OutlineLevel
    On Error GoTo 0
    If v >= 1 And v <= 9 Then DirectOpenerLevel = v
End Function

' M3: the text of a paragraph for IsBiblioHeading in WalkBack, as the full walk sees it: hidden text left
' out (NewReader) and deleted / moved-from revisions left out. Field results stay as text (the full walk
' has a placeholder there, which IsBiblioHeading reads as a space); a heading made only of a field result
' is the one case where the two paths can differ.
Public Function HeadingText(ByVal r As Range, Optional ByVal reader As Range = Nothing) As String
    Dim q As Range, rv As Revision, cur As Long, t As String, e As Long
    If reader Is Nothing Then                           ' Task 35: a walk passes one reader for all its
        Set q = NewReader(r)                            ' paragraphs (NewReader is three COM calls)
    Else
        Set q = reader
        q.SetRange r.Start, r.End
    End If
    e = r.End
    If r.Revisions.Count = 0 Then
        HeadingText = q.Text
        Exit Function
    End If
    cur = r.Start
    For Each rv In r.Revisions
        If rv.Type = WD_REV_DELETE Or rv.Type = WD_REV_MOVED_FROM Then
            If rv.Range.Start > cur Then
                q.SetRange cur, rv.Range.Start
                t = t & q.Text
            End If
            If rv.Range.End > cur Then cur = rv.Range.End
        End If
    Next rv
    If cur < e Then
        q.SetRange cur, e
        t = t & q.Text
    End If
    HeadingText = t
End Function

' F12: the bibliography zone of the paragraph p, found by walking back over Paragraph.Previous and
' reading only the style name (outline level through the style cache: Paragraph.OutlineLevel is slow,
' Spike 4) and, for headings and short body-level paragraphs (I1), the text. 1 inside, 0 outside,
' 2 unknown. Task 27 (N2): the walk reached about 60 body paragraphs in its 20 ms, so a paragraph deep in a
' chapter was never checked live; past the cap (200 paragraphs or 20 ms) the walk now goes on from heading
' to heading (HeadingWalk), unless a test set the cap (SK_EYD_SetWalkCap: unknown, as before).
Private Function WalkBack(ByVal doc As Document, ByVal p As Paragraph) As Long
    Dim pp As Paragraph, cnt As Long, cap As Long, t0 As Double, sn As String, lvl As Long, r As Range
    cap = mWalkCap
    If cap <= 0 Then cap = WALK_CAP_DEFAULT
    t0 = NowMs()
    Set pp = p.Previous
    Do While Not pp Is Nothing
        cnt = cnt + 1
        If cnt > cap Then WalkBack = PastCap(doc, pp): Exit Function
        If Not mWalkNoTime Then
            If NowMs() - t0 > WALK_MS Then WalkBack = PastCap(doc, pp): Exit Function
        End If
        sn = ParaStyle(pp)
        lvl = StyleLevel(doc, sn)
        If sn = ST_NONCHAPTER Then lvl = 1
        If lvl >= 1 And lvl <= 9 Then
            If IsBiblioHeading(HeadingText(pp.Range)) Then WalkBack = 1: Exit Function
            If lvl = 1 Then WalkBack = 0: Exit Function
        Else
            Set r = pp.Range                            ' I1: a short body-level paragraph may be a direct-level opener
            If r.End - r.Start <= OPENER_MAX + 1 Then
                If DirectOpenerLevel(pp, HeadingText(r)) > 0 Then WalkBack = 1: Exit Function
            End If
        End If
        Set pp = pp.Previous
    Loop
    WalkBack = 0
End Function

' WalkBack past its cap at paragraph pp (not read yet): unknown under a test cap, else HeadingWalk.
Private Function PastCap(ByVal doc As Document, ByVal pp As Paragraph) As Long
    If mWalkCap > 0 Then PastCap = 2 Else PastCap = HeadingWalk(doc, pp)
End Function

' Task 27 (N2): WalkBack's answer for the paragraphs up to and including pp, read from heading to heading:
' Range.GoTo(wdGoToHeading, wdGoToPrevious) jumps to the previous paragraph with an outline level, so the
' body paragraphs WalkBack would only step over are not read. Each paragraph it lands on is judged as WalkBack
' judges it (style level, SK Judul Non-Bab, a direct-level opener). 2 when it runs past WALK_MS or
' HEADING_HOPS, or GoTo fails.
Private Function HeadingWalk(ByVal doc As Document, ByVal pp As Paragraph) As Long
    Dim r As Range, h As Range, hp As Paragraph, t0 As Double, hops As Long, last As Long, sn As String
    Dim lvl As Long
    On Error GoTo Fail
    t0 = NowMs()
    Set r = pp.Range.Duplicate
    r.Collapse 0                                        ' pp's end: pp itself counts when it is a heading
    Do
        hops = hops + 1
        If hops > HEADING_HOPS Then HeadingWalk = 2: Exit Function
        If NowMs() - t0 > WALK_MS And Not mWalkNoTime Then HeadingWalk = 2: Exit Function
        last = r.Start
        Set h = r.GoTo(WD_GOTO_HEADING, WD_GOTO_PREVIOUS)
        If h Is Nothing Then HeadingWalk = 0: Exit Function
        If h.Start >= last Then HeadingWalk = 0: Exit Function    ' no heading above: outside
        Set hp = h.Paragraphs(1)
        sn = ParaStyle(hp)
        lvl = StyleLevel(doc, sn)
        If sn = ST_NONCHAPTER Then lvl = 1
        If lvl >= 1 And lvl <= 9 Then
            If IsBiblioHeading(HeadingText(hp.Range)) Then HeadingWalk = 1: Exit Function
            If lvl = 1 Then HeadingWalk = 0: Exit Function
        ElseIf hp.Range.End - hp.Range.Start <= OPENER_MAX + 1 Then
            If DirectOpenerLevel(hp, HeadingText(hp.Range)) > 0 Then HeadingWalk = 1: Exit Function
        End If
        Set r = hp.Range.Duplicate
        r.Collapse 1                                    ' on from its start
    Loop
Fail:
    HeadingWalk = 2
End Function

' Task 27 (Task 13 hand-off): the TD-03 scan state before paragraph p, as the full check has it there. The
' walk goes back over Paragraph.Previous to the previous heading (style level 1-9 or SK Judul Non-Bab, which
' closes any legend block), at most TD03_WALK paragraphs, and never before story position lo (the start of
' p's note); the paragraphs after that point are fed forward (EydScanFeed) from a closed block. Their text
' is HeadingText (hidden and deleted text left out), so a field result counts as words here where the full
' check has a placeholder (rare in a short legend line). A closed block when anything fails. Task 35: the walk
' also stops before a paragraph of more than 12 words (EydScanResets): feeding it would close any block, so
' the paragraphs after it, fed from a closed block, give the same state.
Public Function EydScanBefore(ByVal doc As Document, ByVal p As Paragraph, ByVal lo As Long) As Object
    Dim scan As Object, pp As Paragraph, texts As New Collection, n As Long, sn As String, lvl As Long
    Dim i As Long, t As String, pr As Range, q As Range
    On Error GoTo Fail
    Set scan = EydNewScanState()
    If p Is Nothing Then GoTo Done
    If Not InTick(doc) Then Set mLvl = CreateObject("Scripting.Dictionary")
    Set pp = p.Previous
    Do While Not pp Is Nothing
        Set pr = pp.Range
        If lo > 0 Then                                  ' lo = 0 (main text): no paragraph starts before it
            If pr.Start < lo Then Exit Do
        End If
        n = n + 1
        If n > TD03_WALK Then Exit Do
        sn = ParaStyle(pp)
        lvl = StyleLevel(doc, sn)
        If sn = ST_NONCHAPTER Then lvl = 1
        If lvl >= 1 And lvl <= 9 Then Exit Do
        If q Is Nothing Then Set q = NewReader(pr)
        t = HeadingText(pr, q)
        Do While Len(t) > 0
            If AscW(Right$(t, 1)) <> 13 And AscW(Right$(t, 1)) <> 7 Then Exit Do
            t = Left$(t, Len(t) - 1)
        Loop
        If EydScanResets(t) Then Exit Do                ' Task 35: a long paragraph closes any block: the
        texts.Add t                                     ' state after it is the fresh one, so stop there
        Set pp = pp.Previous
    Loop
    For i = texts.Count To 1 Step -1
        EydScanFeed scan, CStr(texts(i)), "isi"
    Next i
Done:
    Set EydScanBefore = scan
    Exit Function
Fail:
    Set EydScanBefore = EydNewScanState()
End Function

' M2: the item EydParagraphAt returns when reading the paragraph failed: nothing to check (skip / peta).
Private Function PetaItem(ByVal key As String, ByVal ps As Long, ByVal pe As Long) As Object
    Dim it As Object
    Set it = CreateObject("Scripting.Dictionary")
    it("story") = key
    it("start") = ps
    it("end") = pe
    it("text") = ""
    it("segs") = ""
    it("ph") = ""
    it("ital") = ""
    it("npWords") = 0
    it("lang") = "?"
    it("langWords") = 0
    it("zone") = "skip"
    it("skipWhy") = "peta"
    it("headingLevel") = 0
    it("headingCase") = ""
    Set PetaItem = it
End Function

' F12: the item of the one paragraph at rng, built statelessly from that paragraph's own collections
' (Spike 4: no story-wide collection for the live tick). Nothing for an empty paragraph or a story
' outside R1. lang "?" follows docLang. Task 27 (N2): knownBib 0 / 1 is the bibliography state the caller
' already knows for this paragraph (the live tick: from the paragraph before it, or its own model entry);
' it replaces the walk back. Any other value walks. The item carries zoneIn (the state the paragraph lies in;
' 2 = not known) and zoneOut (the state after it, for the next paragraph; 2 = not known).
Public Function EydParagraphAt(ByVal doc As Document, ByVal rng As Range, Optional ByVal docLang As String = "id", _
                               Optional ByVal knownBib As Long = -1) As Object
    Dim p As Paragraph, r As Range, q As Range, it As Object, f As Field, cc As ContentControl
    Dim om As OMath, rv As Revision, pcc As Object, nSh As Long
    Dim ps As Long, pe As Long, be As Long, st As Long, key As String, sn As String, lvl As Long
    Dim bib As Long, inTab As Boolean, isList As Boolean, inRes As Boolean, isCode As Boolean, walked As Boolean
    If rng Is Nothing Then Exit Function
    On Error GoTo Fail                                  ' M2: the live tick must never see a VBA error
    Set p = rng.Paragraphs(1)
    Set r = p.Range
    st = r.StoryType
    ps = r.Start: pe = r.End: be = pe - 1
    If be <= ps Then Exit Function
    Select Case st
    Case wdMainTextStory: key = "m"
    Case wdFootnotesStory: key = "f" & NoteIndex(doc.Footnotes, ps)
    Case wdEndnotesStory: key = "e" & NoteIndex(doc.Endnotes, ps)
    Case Else: Exit Function
    End Select
    If Not InTick(doc) Then InitRun doc
    lN = 0
    For Each f In r.Fields
        LAddClip f.Code.Start - 1, FieldEnd(f), FieldKind(f), ps, be
    Next f
    For Each cc In r.ContentControls
        LAddClip cc.Range.Start - 1, cc.Range.End + 1, "C", ps, be
    Next cc
    On Error Resume Next
    Set pcc = Nothing
    Set pcc = r.ParentContentControl                    ' a block content control around the paragraph
    inRes = False
    inRes = r.Information(WD_IN_FIELD_RESULT)           ' inside a multi-paragraph field result (TOC, bibliography)
    On Error GoTo Fail
    If Not pcc Is Nothing Then LAddClip pcc.Range.Start - 1, pcc.Range.End + 1, "C", ps, be
    If inRes Then LAddClip ps, be, "F", ps, be
    If r.OMaths.Count > 0 Then
        For Each om In r.OMaths
            LAddClip om.Range.Start, om.Range.End, "M", ps, be
        Next om
    End If
    nSh = r.InlineShapes.Count
    If nSh > 0 Then ShapeSpans r.Duplicate, ps, pe, nSh, True, ps, be
    If r.Revisions.Count > 0 Then
        For Each rv In r.Revisions
            If rv.Type = WD_REV_DELETE Or rv.Type = WD_REV_MOVED_FROM Then LAddClip rv.Range.Start, rv.Range.End, "D", ps, be
        Next rv
    End If
    If mAtFault Then Err.Raise vbObjectError + 622, "EydParagraphAt", "test fault"
    Set q = NewReader(r)
    Set it = BuildItem(q, r, ps, pe, r.Font.Italic <> 0, r.NoProofing <> 0)
    sn = ParaStyle(p)
    On Error Resume Next
    inTab = (r.Tables.Count > 0)
    isList = (r.ListFormat.ListType <> 0)
    If Len(it("text")) > 0 Then isCode = IsCodeFont(r.Font.Name)
    On Error GoTo Fail
    bib = 0
    If key = "m" And sn <> ST_BIBLIO Then
        lvl = StyleLevel(doc, sn)
        If sn = ST_NONCHAPTER Then lvl = 1
        If lvl <> 1 Then
            If lvl < 2 Or lvl > 9 Then
                walked = True
            ElseIf Not IsBiblioHeading(CStr(it("text"))) Then
                walked = True
            End If
        End If
    End If
    If walked Then
        If knownBib = 0 Or knownBib = 1 Then bib = knownBib Else bib = WalkBack(doc, p)
    End If
    Finish doc, p, it, key, sn, inTab, isList, isCode, bib, False
    If Not walked Then
        it("zoneIn") = 2                                ' not walked: this paragraph does not say
        If sn = ST_BIBLIO And it("zoneOut") = bib Then it("zoneOut") = 2
    End If
    If it("lang") = "?" And it("zone") <> "skip" And LCase$(docLang) = "en" Then
        it("zone") = "skip"
        it("skipWhy") = "asing"
    End If
    Set EydParagraphAt = it
    Exit Function
Fail:
    WriteLog "WARN  EYD: paragraph at " & ps & " not read for the live check (" & Err.Number & " " & _
             Err.Description & ")"
    Set EydParagraphAt = PetaItem(key, ps, pe)
End Function

' ---------- offset map ----------

Private Function MapOff(ByVal para As Object, ByVal off As Long, ByVal wantEnd As Boolean) As Long
    Dim g() As String, f() As String, i As Long, t As Long, d As Long, L As Long, n As Long
    MapOff = -1
    If para Is Nothing Then Exit Function
    n = Len(para("text"))
    If off < 0 Or off > n Then Exit Function
    If off = n Then
        If n > 0 And Not wantEnd Then MapOff = MapOff(para, n - 1, True)
        Exit Function
    End If
    g = Split(CStr(para("segs")), ";")
    For i = 0 To UBound(g)
        If Len(g(i)) > 0 Then
            f = Split(g(i), ":")
            t = CLng(f(0)): d = CLng(f(1)): L = CLng(f(2))
            If off >= t And off < t + L Then
                MapOff = d + off - t
                If wantEnd Then MapOff = MapOff + 1
                Exit Function
            End If
        End If
    Next i
    g = Split(CStr(para("ph")), ";")
    For i = 0 To UBound(g)
        If Len(g(i)) > 0 Then
            f = Split(g(i), ":")
            If CLng(f(0)) = off Then
                If wantEnd Then MapOff = CLng(f(2)) Else MapOff = CLng(f(1))
                Exit Function
            End If
        End If
    Next i
End Function

' Story position of the engine-text offset of para; offset = Len(text) gives the end of the last
' char. A placeholder offset gives the start of its construct. -1 = not mappable.
Public Function EydDocPos(ByVal para As Object, ByVal offset As Long) As Long
    Dim t0 As Double
    t0 = NowMs()
    EydDocPos = MapOff(para, offset, False)
    EydStageAdd EYD_ST_MAP, NowMs() - t0
End Function

' The end (exclusive) of the char at offset: a span [o, o + n) maps to EydDocPos(o) .. EydDocPosEnd(o + n - 1).
Public Function EydDocPosEnd(ByVal para As Object, ByVal offset As Long) As Long
    Dim t0 As Double
    t0 = NowMs()
    EydDocPosEnd = MapOff(para, offset, True)
    EydStageAdd EYD_ST_MAP, NowMs() - t0
End Function

' ---------- test hooks ----------

Public Sub SK_EYD_SetWalkCap(ByVal n As Long)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mWalkCap = n
End Sub

' test hook (N4): True makes EydParagraphs fail after the main story (the notes are not read)
Public Sub SK_EYD_SetRunFault(ByVal enabled As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mRunFault = enabled
End Sub

' test hook (M2): True makes EydParagraphAt raise an error after reading the paragraph's collections
Public Sub SK_EYD_SetAtFault(ByVal enabled As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mAtFault = enabled
End Sub

' test hook (M5): False leaves the 20 ms time cap of the walk out (the paragraph cap stays); True = default
Public Sub SK_EYD_SetWalkTimeCap(ByVal enabled As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mWalkNoTime = Not enabled
End Sub

' test hook: a piece whose text holds marker counts as unmappable (peta); "" = off
Public Sub SK_EYD_SetMapFault(ByVal marker As String)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mMapFault = marker
End Sub

' JSON [{i, story, zone, skipWhy}] of EydParagraphs(ActiveDocument)
Public Function SK_EYD_Zones() As String
    Dim out As New Collection, it As Object, d As Object, i As Long
    For Each it In EydParagraphs(ActiveDocument)
        i = i + 1
        Set d = CreateObject("Scripting.Dictionary")
        d("i") = i
        d("story") = it("story")
        d("zone") = it("zone")
        d("skipWhy") = it("skipWhy")
        out.Add d
    Next it
    SK_EYD_Zones = JsonConverter.ConvertToJson(out)
End Function

' JSON of every item of EydParagraphs(ActiveDocument), each with "i"
Public Function SK_EYD_Paras() As String
    Dim out As New Collection, it As Object, i As Long
    For Each it In EydParagraphs(ActiveDocument)
        i = i + 1
        it("i") = i
        out.Add it
    Next it
    SK_EYD_Paras = JsonConverter.ConvertToJson(out)
End Function

' Task 37 (P2 report): JSON {counted, en, arab, chars} of the language scan of one paragraph text;
' ital = "start:length;..." italic runs (0-based), as the paragraph walk stores them. Read only.
Public Function SK_EYD_LangProbe(ByVal text As String, Optional ByVal ital As String = "") As String
    Dim counted As Long, enW As Long, arab As Long, chars As Long
    LangCount text, ital, counted, enW, arab, chars
    SK_EYD_LangProbe = "{""counted"":" & counted & ",""en"":" & enW & ",""arab"":" & arab & _
                       ",""chars"":" & chars & "}"
End Function

' "true" / "false" as JSON literals (CStr of a Boolean is locale-dependent)
Private Function CompleteJson() As String
    If mLastOk Then CompleteJson = "true" Else CompleteJson = "false"
End Function

' JSON {ms, complete} of the last EydParagraphs run
Public Function SK_EYD_ExtractInfo() As String
    SK_EYD_ExtractInfo = "{""ms"":" & Replace(Format$(mLastMs, "0.0"), ",", ".") & ",""complete"":" & _
                         CompleteJson() & "}"
End Function

Private Function StoryText(ByVal doc As Document, ByVal story As String, ByVal a As Long, ByVal b As Long) As String
    Dim r As Range
    Select Case Left$(story, 1)
    Case "f": Set r = doc.StoryRanges(wdFootnotesStory).Duplicate
    Case "e": Set r = doc.StoryRanges(wdEndnotesStory).Duplicate
    Case Else: Set r = doc.StoryRanges(wdMainTextStory).Duplicate
    End Select
    r.SetRange a, b
    StoryText = r.Text
End Function

' JSON {ok, start, end, story, text}: the story span of the engine-text span [offset, offset + length)
' of item paraIndex (1-based, as SK_EYD_Zones "i") and the text Word holds there
Public Function SK_EYD_MapProbe(ByVal paraIndex As Long, ByVal offset As Long, ByVal length As Long) As String
    Dim items As Collection, it As Object, a As Long, b As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("ok") = False
    Set items = EydParagraphs(ActiveDocument)
    If paraIndex >= 1 And paraIndex <= items.Count And length >= 1 Then
        Set it = items(paraIndex)
        a = EydDocPos(it, offset)
        b = EydDocPosEnd(it, offset + length - 1)
        If a >= 0 And b >= a Then
            d("ok") = True
            d("start") = a
            d("end") = b
            d("story") = it("story")
            d("text") = StoryText(ActiveDocument, CStr(it("story")), a, b)
        End If
    End If
    SK_EYD_MapProbe = JsonConverter.ConvertToJson(d)
End Function

' test hook (Task 27/35 budget): milliseconds of one EydParagraphAt call on main-story paragraph paraIndex
Public Function SK_EYD_ParagraphAtMs(ByVal paraIndex As Long, Optional ByVal docLang As String = "id") As Double
    Dim r As Range, t0 As Double, it As Object
    Set r = ActiveDocument.Paragraphs(paraIndex).Range
    t0 = NowMs()
    Set it = EydParagraphAt(ActiveDocument, r, docLang)
    SK_EYD_ParagraphAtMs = NowMs() - t0
End Function

' JSON of EydParagraphAt for paragraph paraIndex (1-based) of footnote ("f") or endnote ("e") noteIndex
Public Function SK_EYD_NoteParagraphAt(ByVal kind As String, ByVal noteIndex As Long, _
                                       Optional ByVal paraIndex As Long = 1) As String
    Dim r As Range, it As Object
    If LCase$(kind) = "e" Then
        Set r = ActiveDocument.Endnotes(noteIndex).Range.Paragraphs(paraIndex).Range
    Else
        Set r = ActiveDocument.Footnotes(noteIndex).Range.Paragraphs(paraIndex).Range
    End If
    Set it = EydParagraphAt(ActiveDocument, r, "id")
    If it Is Nothing Then
        SK_EYD_NoteParagraphAt = "null"
    Else
        SK_EYD_NoteParagraphAt = JsonConverter.ConvertToJson(it)
    End If
End Function

' JSON of EydParagraphAt for main-story paragraph paraIndex ("null" when Nothing)
Public Function SK_EYD_ParagraphAt(ByVal paraIndex As Long, Optional ByVal docLang As String = "id") As String
    Dim it As Object
    Set it = EydParagraphAt(ActiveDocument, ActiveDocument.Paragraphs(paraIndex).Range, docLang)
    If it Is Nothing Then
        SK_EYD_ParagraphAt = "null"
    Else
        SK_EYD_ParagraphAt = JsonConverter.ConvertToJson(it)
    End If
End Function
