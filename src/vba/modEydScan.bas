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

Private Function IsDig(ByVal c As Long) As Boolean
    IsDig = (c >= 48 And c <= 57)
End Function

Private Function IsUp(ByVal c As Long) As Boolean
    IsUp = (c >= 65 And c <= 90) Or (c >= 192 And c <= 222 And c <> 215)
End Function

Private Function CaseFlags(ByRef cd() As Long, ByVal s As Long, ByVal e As Long) As Long
    Dim j As Long, ups As Long, lets As Long, first As Boolean
    For j = s To e - 1
        If IsLet(cd(j)) Then
            If lets = 0 Then first = IsUp(cd(j))
            lets = lets + 1
            If IsUp(cd(j)) Then ups = ups + 1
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
        Do While IsLet(cd(j + L))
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
    Do While IsLet(cd(j + F))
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
            If IsLet(c) Then
                e = AbbrEnd(cd, i)
                If e > 0 Then
                    Emit toks, cnt, norm, EK_W, i, e, EF_ABBR Or CaseFlags(cd, i, e)
                    i = e
                Else
                    j = i
                    Do
                        Do While IsLet(cd(j))
                            j = j + 1
                        Loop
                        If (cd(j) = 45 Or cd(j) = 39) And IsLet(cd(j + 1)) Then j = j + 1 Else Exit Do
                    Loop
                    fl = CaseFlags(cd, i, j)
                    If IsDig(cd(j)) Then
                        fl = fl Or EF_DIGIT
                        Do While IsDig(cd(j))
                            j = j + 1
                        Loop
                    End If
                    Emit toks, cnt, norm, EK_W, i, j, fl
                    i = j
                End If
            ElseIf IsDig(c) Then
                j = i
                Do
                    Do While IsDig(cd(j))
                        j = j + 1
                    Loop
                    If (cd(j) = 46 Or cd(j) = 44 Or cd(j) = 58) And IsDig(cd(j + 1)) Then j = j + 1 Else Exit Do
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
