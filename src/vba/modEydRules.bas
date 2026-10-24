Attribute VB_Name = "modEydRules"
Option Explicit

' EYD rule engine (Task 9). Interprets the "rules" of rules.json over the tokens of one paragraph
' string. It never touches the Word object model and does no file I/O (P14, F57): data comes from
' EydData()/EydList() (modEydData), tokens from EydTokenizeRaw (modEydScan).
'
' Compiled once per data load (the EydData() Dictionary the index was built for is kept in mFor):
'   mR()  rules in file order (= priority, P12)
'   mPt() patterns; each holds index ranges into mP() for match / before / notBefore / notAfter
'   mP()  predicates (one token each; a phrase takes 1-4 words)
'   mIdx  first-predicate index: "w:<lower>" (eq, in, phrase first word), "h:<head>" (split head)
'   mKB() the kind buckets (everything else), by EK_* kind; mKB(0) = "*", also for an optional first
'         predicate
'
' Predicate semantics (keys of the Task 7 schema):
'   k        kind w n p s x u a, or * (any kind except the hard boundaries x and u). Default w.
'   eq       lower text equals one value (k = p: the exact character)
'   in/notIn lower text is / is not a key of the list
'   like/notLike  VBA Like on the lower text; an array matches when any item matches
'   case     lower (no capital), upper1 (EF_UPPER1), upper (no small letter, at least one capital),
'            notLower (at least one capital)
'   minLen/maxLen  normalised length (for s: the number of spaces)
'   tab/nbsp true = the s token has EF_TAB / EF_NBSP, false = it has not
'   bos/notBos  true = the token is / is not a sentence start (IsSentenceStart); false = no condition
'   lex      true = KnownWord(lower text), false = not KnownWord. A rule with a lex predicate, or with
'            "lexical": true (a native), is off while id_ID.dic is missing (LexiconAvailable)
'   split    head+sep+tail inside one word; captures {h}, {t}; pun: true also takes tail+"pun"
'   phrase   1-4 words joined by single plain spaces (U+0020 or nbsp, no tab); captures {ph}
'   opt      1 = the predicate may take no token
' Pattern keys: match; before (must match ending right before the match); notBefore / notAfter
' (must not match right before / after it); span [from, to] (1-based predicates, default all);
' fix (template string or array; "" = message only); category; categoryFrom "row"; confirmLexicon
' (an A finding stays A only when the first suggestion is confirmed, else B: true = every word of
' it is KnownWord; a list ref = it is in that list or KnownWord).
'
' Hard boundaries (F7): an x or u token is matched only by a predicate whose k names that kind.
' So no match, phrase or before window runs through one. A notBefore / notAfter window that meets
' one vetoes the match (the context there is unknown; a miss is better than a false positive).
' A pattern whose span covers a predicate of kind x or u, or whose fix names one ({n}), is refused
' when rules.json is compiled. A finding (pattern or native) whose span holds an x or u token is
' dropped, never trimmed.
'
' Robustness: a rule that fails to compile (bad keys, span outside the match, an invalid Like
' pattern, ...) is logged once per data load and skipped; the other rules still run. An error while
' checking is logged and the findings collected so far are returned.
'
' Templates: {1}..{9} (raw text of that match predicate), {h} {t} (split head / tail, normalised
' text), {ph} (raw text of the phrase), natives' own captures (e.g. {stem}, {digits}); modifiers
' :lower :upper1 :nodot :replace:<a>:<b>; {map:<list>:<capture>} looks the lower capture up in a
' map list. Messages also take {teks} and {saran}. A non-empty fix template that renders to ""
' or to the finding's own text gives no suggestion; a pattern whose fixes all vanish gives no
' finding.
'
' Dedupe (P12): two findings that share a raw character (or are both empty at one offset, or an
' empty one sits strictly inside the other) overlap; the one of the earlier rule in rules.json
' stays. Inside one rule, pattern findings come before native ones, then the earlier start wins.
'
' Natives: rule key "native": "<NAME>" runs, after all patterns and in rule order, as
'   Private Sub Native_<NAME>(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, _
'                             ByVal out As Collection)
' toks/n are the paragraph tokens (normalised offsets), out is the candidate list. A native adds a
' finding only through NativeFinding(t0, t1, fixes, cat, msgName, extra), which appends to out with
' raw offsets and the rule of the running native. It must not walk through an x or u token.

Private Type EPred
    k As Integer                 ' EK_* kind; 0 = any kind ("*")
    eqs As Object                ' Dictionary of values, or Nothing
    inL As Object                ' in: the list, or Nothing
    inRef As String
    ctxIn As Boolean             ' in: "@captionLabels" is read from ctx("captionLabels") when it has labels
    notInL As Object
    likes As Variant             ' Empty, or an array of Like patterns
    notLikes As Variant
    cas As Integer               ' 0 none, 1 lower, 2 upper1, 3 upper, 4 notLower
    minLen As Long               ' -1 = no limit
    maxLen As Long
    tabF As Integer              ' -1 no condition, 0 must not, 1 must
    nbspF As Integer
    bosF As Integer
    lexF As Integer
    opt As Boolean
    isSplit As Boolean
    heads As Object
    headMax As Long
    sep As String
    tailAny As Boolean
    tails As Object
    pun As Boolean
    phr As Object                ' phrase list, or Nothing
    phrRef As String
    phrWords As Long
    wid As Long                  ' most tokens the predicate can take
End Type

Private Type EPat
    rule As Long                 ' index into mR
    m0 As Long                   ' first match predicate in mP
    mN As Long                   ' number of match predicates
    b0 As Long                   ' before window
    bN As Long
    bW As Long                   ' most tokens the window can take
    nb0 As Long                  ' notBefore window
    nbN As Long
    nbW As Long
    na0 As Long                  ' notAfter window
    naN As Long
    span1 As Long                ' 0 = the whole match
    span2 As Long
    nFix As Long
    fixes() As String
    cat As String                ' "" = the rule's category
    catRow As Boolean
    confirm As Integer           ' 0 none, 1 lexicon, 2 lexicon or list
    confirmL As Object
    splitP As Long               ' match predicate (mP index) holding a split, 0 = none
    phrP As Long                 ' match predicate holding a phrase, 0 = none
End Type

Private Type ERule
    id As String
    cat As String
    grp As String
    url As String
    msg As String
    zones As Object
    native As String
    msgs As Object
End Type

Private mFor As Object           ' the EydData() Dictionary the index below was built for
Private mR() As ERule
Private mRN As Long
Private mPt() As EPat
Private mPtN As Long
Private mP() As EPred
Private mPN As Long
Private mIdx As Object
Private mKB(0 To 7) As Collection
Private mHeadMax As Long         ' longest indexed split head (0 = no split index)
Private mStamp() As Long         ' per pattern: the token pass it was last tried in
Private mDead() As Boolean       ' per pattern: raised an error while checking; not tried again
Private mDeadNat As Object       ' native names that raised an error; not run again
Private mStampV As Long
Private mWarned As Object        ' native names already logged as unknown
Private mErrLogged As Long       ' check errors logged since the last compile (capped)
Private mFaultAt As Long         ' test hook: raise at token index mFaultAt - 1 (0 = off)
Private mKeyPri As Variant       ' dedupe priority: rule, phase, start, pattern, seq
Private mKeyOut As Variant       ' output order: start, rule, pattern, seq

' the check in progress
Private mRaw As String
Private mT() As EydTok
Private mTN As Long
Private mMap() As Long
Private mOn() As Boolean         ' per rule: on in this zone
Private mCS() As Long            ' per predicate: first token of its capture
Private mCE() As Long            ' per predicate: token after its capture
Private mCH() As String          ' per predicate: split head
Private mCT() As String          ' per predicate: split tail
Private mCK() As String          ' per predicate: lower key its list matched
Private mCR() As String          ' per predicate: ref of that list
Private mEdge As Boolean         ' a predicate met an x/u token it does not name
Private mCand As Collection      ' candidates: Array(rule, phase, start, pattern, seq, end, teks, saran, kategori, pesan)
Private mSeq As Long
Private mNatRule As Long         ' rule of the native running now
Private mCapLabels As Object     ' ctx("captionLabels") of the check in progress, or Nothing
Private mUmumLabels As Object    ' labels of the umum profile (SK_EYD_CheckText has no document)

' ---------- entry points ----------

' Findings for one paragraph. ctx keys: zone (default "isi"), headingCase, captionLabels, doc and
' ignore (optional; read by later tasks).
Public Function EydCheckText(ByVal raw As String, ByVal ctx As Object) As Collection
    Dim zone As String, i As Long, r As Long, L As Long, lo As String, top As Long
    On Error GoTo Fail
    Set mCand = New Collection
    mSeq = 0
    EnsureCompiled
    If mStampV > 2000000000 Then
        ReDim mStamp(1 To UBound(mStamp))
        mStampV = 0
    End If
    If ctx Is Nothing Then Set ctx = NewDict()
    Set mCapLabels = Nothing
    If ctx.Exists("captionLabels") Then
        If IsObject(ctx("captionLabels")) Then
            If ctx("captionLabels").Count > 0 Then Set mCapLabels = ctx("captionLabels")
        End If
    End If
    zone = "isi"
    If ctx.Exists("zone") Then
        If Len(CStr(ctx("zone"))) > 0 Then zone = LCase$(CStr(ctx("zone")))
    End If
    mRaw = raw
    mTN = EydTokenizeRaw(raw, mMap, mT)
    If mRN > 0 Then
        ReDim mOn(1 To mRN)
        For r = 1 To mRN
            mOn(r) = mR(r).zones.Exists(zone)
        Next r
    End If
    For i = 0 To mTN - 1
        If i + 1 = mFaultAt Then
            mFaultAt = 0
            Err.Raise vbObjectError + 600, "EydCheckText", "test fault"
        End If
        mStampV = mStampV + 1
        TryKey "w:" & mT(i).lo, i
        If Not mKB(mT(i).k) Is Nothing Then TryList mKB(mT(i).k), i
        If Not mKB(0) Is Nothing Then TryList mKB(0), i
        If mHeadMax > 0 And mT(i).k = EK_W Then
            lo = mT(i).lo
            top = Len(lo)
            If top > mHeadMax Then top = mHeadMax
            For L = 1 To top
                TryKey "h:" & Left$(lo, L), i
            Next L
        End If
    Next i
    For r = 1 To mRN
        If mOn(r) And Len(mR(r).native) > 0 Then RunNative r, ctx
    Next r
    Set EydCheckText = EydFilterFindings(Resolve(), ctx)       ' Task 11: settings, campus profile, kamus saya, ignore
    Set mCand = Nothing
    Exit Function
Fail:
    If mErrLogged < 20 Then
        mErrLogged = mErrLogged + 1
        WriteLog "ERROR EYD: check stopped (" & Err.Number & " " & Err.Description & "); findings so far kept"
    End If
    Set EydCheckText = SafeResolve()
    On Error Resume Next
    Set EydCheckText = EydFilterFindings(EydCheckText, ctx)
    On Error GoTo 0
    Set mCand = Nothing
End Function

Private Function SafeResolve() As Collection
    On Error GoTo Fail
    Set SafeResolve = New Collection
    If Not mCand Is Nothing Then Set SafeResolve = Resolve()
    Exit Function
Fail:
    Set SafeResolve = New Collection
End Function

' test hook: the next check raises an error when it reaches token index n (-1 = off)
Public Sub SK_EYD_TestFault(ByVal n As Long)
    mFaultAt = n + 1
End Sub

' JSON array of findings. zone may be "judul:title": the part after the colon is ctx("headingCase").
Public Function SK_EYD_CheckText(ByVal text As String, Optional ByVal zone As String = "isi") As String
    SK_EYD_CheckText = JsonConverter.ConvertToJson(EydCheckText(text, ZoneCtx(zone)))
End Function

' texts separated by vbLf -> JSON array with one findings array per text.
Public Function SK_EYD_CheckBatch(ByVal texts As String, Optional ByVal zone As String = "isi") As String
    Dim out As New Collection, parts() As String, i As Long
    parts = Split(texts, vbLf)
    If UBound(parts) < 0 Then ReDim parts(0 To 0)
    For i = 0 To UBound(parts)
        out.Add EydCheckText(parts(i), ZoneCtx(zone))
    Next i
    SK_EYD_CheckBatch = JsonConverter.ConvertToJson(out)
End Function

Private Function ZoneCtx(ByVal zone As String) As Object
    Dim ctx As Object, c As Long
    Set ctx = NewDict()
    c = InStr(zone, ":")
    If c > 0 Then
        ctx("headingCase") = LCase$(Trim$(Mid$(zone, c + 1)))
        zone = Left$(zone, c - 1)
    Else
        ctx("headingCase") = ""
    End If
    zone = LCase$(Trim$(zone))
    If Len(zone) = 0 Then zone = "isi"
    ctx("zone") = zone
    Set ctx("captionLabels") = UmumLabels()
    Set ZoneCtx = ctx
End Function

' ---------- natives ----------

' Native rules run after all patterns, in rule order, as Native_<NAME>(toks, n, ctx, out). They add
' findings through NativeFinding (mNatRule is their rule) and must stop every token walk at an
' x or u token (IsEdgeTok), as the patterns do.
Private Sub RunNative(ByVal r As Long, ByVal ctx As Object)
    If mDeadNat.Exists(mR(r).native) Then Exit Sub
    On Error GoTo Fail
    mNatRule = r
    Select Case mR(r).native
    Case "TKR01": Native_TKR01 mT, mTN, ctx, mCand
    Case "TT10": Native_TT10 mT, mTN, ctx, mCand
    Case "HK21": Native_HK21 mT, mTN, ctx, mCand
    Case Else
        If Not mWarned.Exists(mR(r).native) Then
            mWarned(mR(r).native) = True
            WriteLog "WARN  EYD: rule " & mR(r).id & " names an unknown native: " & mR(r).native
        End If
    End Select
    Exit Sub
Fail:
    mDeadNat(mR(r).native) = True
    WriteLog "WARN  EYD: rule " & mR(r).id & " native switched off (" & Err.Description & ")"
End Sub

' A native's finding over tokens [t0, t1) of rule mNatRule. fixes: a template or an array of them
' ("" = message only); extra: the native's captures ({stem}, {digits}, ...); msgName: a key of the
' rule's "messages" (default: its "message").
Private Sub NativeFinding(ByVal t0 As Long, ByVal t1 As Long, ByVal fixes As Variant, _
                          Optional ByVal cat As String = "", Optional ByVal msgName As String = "", _
                          Optional ByVal extra As Object = Nothing)
    Dim f() As String, n As Long, v As Variant, msg As String
    ReDim f(1 To 1)
    For Each v In StrItems(fixes)
        If Len(v) > 0 Then
            n = n + 1
            ReDim Preserve f(1 To n)
            f(n) = v
        End If
    Next v
    If Len(cat) = 0 Then cat = mR(mNatRule).cat
    msg = mR(mNatRule).msg
    If Len(msgName) > 0 Then
        If mR(mNatRule).msgs.Exists(msgName) Then msg = CStr(mR(mNatRule).msgs(msgName))
    End If
    AddFinding mNatRule, 0, 1, t0, t1, f, n, cat, 0, Nothing, msg, extra
End Sub

' ---------- caption labels (TT-06) ----------

' Lower-case caption labels of a format profile: captions.labels values, captions.custom and "grafik".
Public Function EydCaptionLabels(ByVal prof As Object) As Object
    Dim d As Object, v As Variant, lb As Object
    Set d = NewDict()
    On Error Resume Next
    If Not prof Is Nothing Then
        If prof.Exists("captions") Then
            If prof("captions").Exists("labels") Then
                Set lb = prof("captions")("labels")
                For Each v In lb.Items
                    If Len(Trim$(CStr(v))) > 0 Then d(LCase$(Trim$(CStr(v)))) = True
                Next v
            End If
            If prof("captions").Exists("custom") Then
                For Each v In prof("captions")("custom")
                    If Len(Trim$(CStr(v))) > 0 Then d(LCase$(Trim$(CStr(v)))) = True
                Next v
            End If
        End If
    End If
    On Error GoTo 0
    d("grafik") = True
    Set EydCaptionLabels = d
End Function

Private Function UmumLabels() As Object
    If mUmumLabels Is Nothing Then
        On Error Resume Next
        Set mUmumLabels = EydCaptionLabels(ResolveFormatProfile("umum"))
        On Error GoTo 0
        If mUmumLabels Is Nothing Then Set mUmumLabels = EydCaptionLabels(Nothing)
    End If
    Set UmumLabels = mUmumLabels
End Function

' TT-10: a heading, caption or table title does not end with ".". Not after a dotted abbreviation
' (dkk., S.Pd.), a word that with the dot is in singkatan-titik, a single capital letter (an
' initial), an ellipsis or a placeholder / URL. The finding covers the word and the dot.
Private Sub Native_TT10(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim L As Long, j As Long, ex As Object
    L = n - 1
    Do While L >= 0
        If toks(L).k <> EK_S Then Exit Do
        L = L - 1
    Loop
    If L < 1 Then Exit Sub
    If toks(L).k <> EK_P Then Exit Sub
    If toks(L).t <> "." Then Exit Sub
    j = L - 1
    If toks(j).k = EK_S Then j = j - 1
    If j < 0 Then Exit Sub
    Select Case toks(j).k
    Case EK_W
        If (toks(j).f And EF_ABBR) <> 0 Then Exit Sub
        If toks(j).n = 1 And (toks(j).f And EF_UPPER1) <> 0 Then Exit Sub
        If toks(j).s + toks(j).n = toks(L).s Then
            If EydList("@singkatan-titik").Exists(toks(j).lo & ".") Then Exit Sub
        End If
    Case EK_N
    Case Else
        Exit Sub
    End Select
    Set ex = NewDict()
    ex("1") = RawTokens(j, j + 1)
    NativeFinding j, L + 1, "{1}", , , ex
End Sub

' HK-21 (contested, B): in a Title Case heading (ctx headingCase = "title") a function word of
' @fungsi that is not first is written small, any other word starts with a capital. Skipped: an
' all-capitals heading, the first word, the first word after ":" or a sentence end, a word with a
' digit, hyphen, apostrophe or inner capital, a dotted abbreviation and one-letter words.
Private Sub Native_HK21(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, j As Long, anyLow As Boolean, first As Boolean, afterColon As Boolean
    Dim fn As Object, ex As Object, isFn As Boolean, t As String
    If Not ctx.Exists("headingCase") Then Exit Sub
    If CStr(ctx("headingCase")) <> "title" Then Exit Sub
    For i = 0 To n - 1
        If toks(i).k = EK_W Then
            If toks(i).t <> UCase$(toks(i).t) Then
                anyLow = True
                Exit For
            End If
        End If
    Next i
    If Not anyLow Then Exit Sub
    Set fn = EydList("@fungsi")
    first = True
    For i = 0 To n - 1
        Select Case toks(i).k
        Case EK_X, EK_U, EK_A
            first = False
            afterColon = False
        Case EK_P
            If toks(i).t = ":" Or toks(i).t = "?" Or toks(i).t = "!" Then afterColon = True
        Case EK_W
            t = toks(i).t
            If first Or afterColon Then
                first = False
                afterColon = False
            ElseIf (toks(i).f And (EF_ABBR Or EF_DIGIT Or EF_ALLCAPS)) = 0 And Len(t) >= 2 Then
                If InStr(t, "-") = 0 And InStr(t, "'") = 0 And Not HasInnerCap(t) Then
                    isFn = fn.Exists(toks(i).lo)
                    If isFn And (toks(i).f And EF_UPPER1) <> 0 Then
                        Set ex = NewDict()
                        ex("1") = RawTokens(i, i + 1)
                        NativeFinding i, i + 1, "{1:lower}", , "kecil", ex
                    ElseIf Not isFn And t = toks(i).lo Then
                        Set ex = NewDict()
                        ex("1") = RawTokens(i, i + 1)
                        NativeFinding i, i + 1, "{1:upper1}", , "kapital", ex
                    End If
                End If
            End If
        End Select
    Next i
End Sub

' TKR-01: a word glued to "(" gets a space (Kemahiran(UKBI) -> Kemahiran (UKBI)). The word has
' letters only, length 2 or more, no inner capital; the bracket closes in the paragraph with no x/u
' token inside. Skipped as formula or code (catalogue Kecuali, F28): an empty bracket; only 1-3
' lower-case letters, one letter or one digit inside (siswa(i), exp(x), Var(X)); a comma glued to
' the next item (Cov(X,Y)); an operator inside; a word with an inner capital or digits inside
' (A1:A10); ")" glued to a following word or number (Ca(OH)2).
Private Sub Native_TKR01(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, j As Long, depth As Long, cl As Long, ex As Object
    For i = 0 To n - 4
        If toks(i).k = EK_W And toks(i + 1).k = EK_P Then
            If toks(i + 1).t = "(" And HeadWordOk(toks(i)) Then
                cl = -1
                depth = 0
                For j = i + 1 To n - 1
                    If toks(j).k = EK_X Or toks(j).k = EK_U Then Exit For
                    If toks(j).k = EK_P Then
                        If toks(j).t = "(" Then depth = depth + 1
                        If toks(j).t = ")" Then
                            depth = depth - 1
                            If depth = 0 Then
                                cl = j
                                Exit For
                            End If
                        End If
                    End If
                Next j
                If cl > i + 2 Then
                    If Not BracketIsCode(toks, n, i + 2, cl) Then
                        Set ex = NewDict()
                        ex("1") = RawTokens(i, i + 1)
                        NativeFinding i, i + 2, "{1} (", , , ex
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Function HeadWordOk(ByRef tk As EydTok) As Boolean
    If Len(tk.t) < 2 Then Exit Function
    If (tk.f And (EF_DIGIT Or EF_ABBR)) <> 0 Then Exit Function
    If InStr(tk.t, "-") > 0 Or InStr(tk.t, "'") > 0 Then Exit Function
    HeadWordOk = Not HasInnerCap(tk.t)
End Function

' Content tokens a..cl-1 of a bracket that closes at cl: True when it reads as a formula or code.
Private Function BracketIsCode(ByRef toks() As EydTok, ByVal n As Long, ByVal a As Long, ByVal cl As Long) As Boolean
    Dim k As Long, tx As String
    BracketIsCode = True
    If a = cl - 1 Then
        tx = toks(a).t
        If toks(a).k = EK_W And (Len(tx) = 1 Or (Len(tx) <= 3 And tx = toks(a).lo)) Then Exit Function
        If toks(a).k = EK_N And Len(tx) = 1 Then Exit Function
    End If
    For k = a To cl - 1
        Select Case toks(k).k
        Case EK_P
            If toks(k).t = "," Then
                If toks(k + 1).k <> EK_S Then Exit Function
            ElseIf InStr("=+*/^<>_[]{}|\~&", toks(k).t) > 0 Then
                Exit Function
            End If
        Case EK_W
            If (toks(k).f And EF_DIGIT) <> 0 Or HasInnerCap(toks(k).t) Then Exit Function
        End Select
    Next k
    If cl + 1 < n Then
        If toks(cl + 1).k = EK_W Or toks(cl + 1).k = EK_N Then Exit Function
    End If
    BracketIsCode = False
End Function

' A capital letter right after a small letter (getData, iPhone).
Private Function HasInnerCap(ByVal s As String) As Boolean
    Dim i As Long, c As Long, prevLow As Boolean
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If (c >= 65 And c <= 90) Or (c >= 192 And c <= 222 And c <> 215) Then
            If prevLow Then
                HasInnerCap = True
                Exit Function
            End If
            prevLow = False
        Else
            prevLow = (c >= 97 And c <= 122) Or (c >= 223 And c <= 591 And c <> 247)
        End If
    Next i
End Function

Private Function IsEdgeTok(ByVal t As Long) As Boolean
    IsEdgeTok = (mT(t).k = EK_X Or mT(t).k = EK_U)
End Function

' ---------- matching ----------

Private Sub TryKey(ByVal key As String, ByVal i As Long)
    If mIdx.Exists(key) Then TryList mIdx(key), i
End Sub

Private Sub TryList(ByVal c As Collection, ByVal i As Long)
    Dim v As Variant, pi As Long
    For Each v In c
        pi = v
        If mStamp(pi) <> mStampV Then
            mStamp(pi) = mStampV
            If mOn(mPt(pi).rule) And Not mDead(pi) Then TryPattern pi, i
        End If
    Next v
End Sub

' One pattern at token i. An error inside switches the pattern off until the next data load
' (logged once); the other patterns go on.
Private Sub TryPattern(ByVal pi As Long, ByVal i As Long)
    Dim e As Long, d As Long, t0 As Long, t1 As Long, m0 As Long, cat As String, rc As String
    On Error GoTo Fail
    m0 = mPt(pi).m0
    If Not MatchSeq(m0, m0 + mPt(pi).mN, i, -1, e) Then Exit Sub
    If e <= i Then Exit Sub                                   ' an empty match makes no finding
    If mPt(pi).bN > 0 Then
        If Not WindowBefore(mPt(pi).b0, mPt(pi).bN, mPt(pi).bW, i) Then Exit Sub
    End If
    If mPt(pi).nbN > 0 Then
        If WindowBefore(mPt(pi).nb0, mPt(pi).nbN, mPt(pi).nbW, i) Then Exit Sub
        If mEdge Then Exit Sub                                ' the window met a hard boundary
    End If
    If mPt(pi).naN > 0 Then
        mEdge = False
        If MatchSeq(mPt(pi).na0, mPt(pi).na0 + mPt(pi).naN, e, -1, d) Then Exit Sub
        If mEdge Then Exit Sub
    End If
    If mPt(pi).span1 > 0 Then
        t0 = mCS(m0 + mPt(pi).span1 - 1)
        t1 = mCE(m0 + mPt(pi).span2 - 1)
    Else
        t0 = i
        t1 = e
    End If
    cat = mPt(pi).cat
    If Len(cat) = 0 Then cat = mR(mPt(pi).rule).cat
    If mPt(pi).catRow Then
        rc = RowCategory(pi)
        If Len(rc) > 0 Then cat = rc
    End If
    AddFinding mPt(pi).rule, pi, 0, t0, t1, mPt(pi).fixes, mPt(pi).nFix, cat, mPt(pi).confirm, _
               mPt(pi).confirmL, mR(mPt(pi).rule).msg, Nothing
    Exit Sub
Fail:
    mDead(pi) = True
    WriteLog "WARN  EYD: rule " & mR(mPt(pi).rule).id & " pattern switched off (" & Err.Description & ")"
End Sub

' Matches predicates p..pEnd-1 from token t. needEnd >= 0: the sequence must end right before that
' token (and never looks at it). On success tEnd is the token after the last one taken.
Private Function MatchSeq(ByVal p As Long, ByVal pEnd As Long, ByVal t As Long, ByVal needEnd As Long, _
                          ByRef tEnd As Long) As Boolean
    Dim c As Long
    If p >= pEnd Then
        If needEnd < 0 Or t = needEnd Then
            tEnd = t
            MatchSeq = True
        End If
        Exit Function
    End If
    If needEnd < 0 Or t < needEnd Then
        c = PredAt(p, t)
        If c > 0 Then
            If needEnd < 0 Or t + c <= needEnd Then
                mCS(p) = t
                mCE(p) = t + c
                If MatchSeq(p + 1, pEnd, t + c, needEnd, tEnd) Then
                    MatchSeq = True
                    Exit Function
                End If
            End If
        End If
    End If
    If mP(p).opt Then
        mCS(p) = t
        mCE(p) = t
        mCK(p) = ""
        mCH(p) = ""
        mCT(p) = ""
        MatchSeq = MatchSeq(p + 1, pEnd, t, needEnd, tEnd)
    End If
End Function

' True when the window w0..w0+wN-1 matches ending right before token i. mEdge tells whether it met
' a hard boundary on the way (a notBefore window then vetoes).
Private Function WindowBefore(ByVal w0 As Long, ByVal wN As Long, ByVal wW As Long, ByVal i As Long) As Boolean
    Dim s As Long, e As Long
    mEdge = False
    For s = i To i - wW Step -1
        If s < 0 Then Exit For
        If MatchSeq(w0, w0 + wN, s, i, e) Then
            WindowBefore = True
            Exit Function
        End If
    Next s
End Function

' Number of tokens predicate p takes at token t (0 = no match).
Private Function PredAt(ByVal p As Long, ByVal t As Long) As Long
    Dim tk As Integer
    If t < 0 Or t >= mTN Then Exit Function
    tk = mT(t).k
    If tk = EK_X Or tk = EK_U Then
        If mP(p).k <> tk Then
            mEdge = True
            Exit Function
        End If
    ElseIf mP(p).k <> 0 And mP(p).k <> tk Then
        Exit Function
    End If
    If Not TokenOk(p, t) Then Exit Function
    If mP(p).isSplit Then
        If Not SplitAt(p, t) Then Exit Function
    End If
    If mP(p).phr Is Nothing Then
        PredAt = 1
    Else
        PredAt = PhraseAt(p, t)
    End If
End Function

Private Function TokenOk(ByVal p As Long, ByVal t As Long) As Boolean
    Dim lo As String, v As Variant, hit As Boolean, L As Long
    lo = mT(t).lo
    If Not mP(p).eqs Is Nothing Then
        If mP(p).k = EK_P Then
            If Not mP(p).eqs.Exists(mT(t).t) Then Exit Function
        ElseIf Not mP(p).eqs.Exists(lo) Then
            Exit Function
        End If
    End If
    If Not mP(p).inL Is Nothing Then
        If mP(p).ctxIn And Not mCapLabels Is Nothing Then
            If Not mCapLabels.Exists(lo) Then Exit Function
        ElseIf Not mP(p).inL.Exists(lo) Then
            Exit Function
        End If
        mCK(p) = lo
        mCR(p) = mP(p).inRef
    End If
    If Not mP(p).notInL Is Nothing Then
        If mP(p).notInL.Exists(lo) Then Exit Function
    End If
    If Not IsEmpty(mP(p).likes) Then
        For Each v In mP(p).likes
            If lo Like v Then
                hit = True
                Exit For
            End If
        Next v
        If Not hit Then Exit Function
    End If
    If Not IsEmpty(mP(p).notLikes) Then
        For Each v In mP(p).notLikes
            If lo Like v Then Exit Function
        Next v
    End If
    If mP(p).cas > 0 Then
        If Not CaseOk(mP(p).cas, t) Then Exit Function
    End If
    L = mT(t).n
    If mP(p).minLen >= 0 And L < mP(p).minLen Then Exit Function
    If mP(p).maxLen >= 0 And L > mP(p).maxLen Then Exit Function
    If mP(p).tabF >= 0 Then
        If ((mT(t).f And EF_TAB) <> 0) <> (mP(p).tabF = 1) Then Exit Function
    End If
    If mP(p).nbspF >= 0 Then
        If ((mT(t).f And EF_NBSP) <> 0) <> (mP(p).nbspF = 1) Then Exit Function
    End If
    If mP(p).bosF >= 0 Then
        If IsSentenceStart(mT, t) <> (mP(p).bosF = 1) Then Exit Function
    End If
    If mP(p).lexF >= 0 Then
        If KnownWord(lo) <> (mP(p).lexF = 1) Then Exit Function
    End If
    TokenOk = True
End Function

Private Function CaseOk(ByVal cas As Integer, ByVal t As Long) As Boolean
    Dim tx As String
    tx = mT(t).t
    Select Case cas
    Case 1: CaseOk = (tx = mT(t).lo)
    Case 2: CaseOk = ((mT(t).f And EF_UPPER1) <> 0)
    Case 3: CaseOk = (tx = UCase$(tx) And tx <> mT(t).lo)
    Case 4: CaseOk = (tx <> mT(t).lo)
    End Select
End Function

' head + sep + tail inside word t; longest head first. Sets the {h} / {t} captures.
Private Function SplitAt(ByVal p As Long, ByVal t As Long) As Boolean
    Dim lo As String, L As Long, rest As String, tl As String, key As String, sp As String
    lo = mT(t).lo
    sp = mP(p).sep
    For L = mP(p).headMax To 1 Step -1
        If L < Len(lo) Then
            If mP(p).heads.Exists(Left$(lo, L)) Then
                rest = Mid$(lo, L + 1)
                If Len(sp) > 0 Then
                    If Left$(rest, Len(sp)) = sp Then rest = Mid$(rest, Len(sp) + 1) Else rest = ""
                End If
                tl = ""
                If Len(rest) > 0 Then
                    If TailOk(p, rest) Then
                        key = rest
                        tl = Right$(mT(t).t, Len(rest))
                    ElseIf mP(p).pun And Len(rest) > 3 And Right$(rest, 3) = "pun" Then
                        key = Left$(rest, Len(rest) - 3)
                        If TailOk(p, key) Then tl = Left$(Right$(mT(t).t, Len(rest)), Len(key)) & " pun"
                    End If
                End If
                If Len(tl) > 0 Then
                    mCH(p) = Left$(mT(t).t, L)
                    mCT(p) = tl
                    mCK(p) = key
                    SplitAt = True
                    Exit Function
                End If
            End If
        End If
    Next L
End Function

Private Function TailOk(ByVal p As Long, ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If mP(p).tailAny Then
        For i = 1 To Len(s)
            c = AscW(Mid$(s, i, 1))
            If Not ((c >= 97 And c <= 122) Or (c >= 223 And c <= 591 And c <> 247)) Then Exit Function
        Next i
        TailOk = (Len(s) > 0)
    ElseIf Not mP(p).tails Is Nothing Then
        TailOk = mP(p).tails.Exists(s)
    End If
End Function

' Longest list phrase starting at word t: words joined by one plain space (no tab). 0 = none.
Private Function PhraseAt(ByVal p As Long, ByVal t As Long) As Long
    Dim key As String, j As Long, words As Long, best As Long, bestKey As String
    If mT(t).k <> EK_W Then Exit Function
    key = mT(t).lo
    j = t
    words = 1
    If mP(p).phr.Exists(key) Then
        best = 1
        bestKey = key
    End If
    Do While words < mP(p).phrWords
        If j + 2 >= mTN Then Exit Do
        If mT(j + 1).k <> EK_S Or mT(j + 1).n <> 1 Or (mT(j + 1).f And EF_TAB) <> 0 Then Exit Do
        If mT(j + 2).k <> EK_W Then Exit Do
        j = j + 2
        words = words + 1
        key = key & " " & mT(j).lo
        If mP(p).phr.Exists(key) Then
            best = j - t + 1
            bestKey = key
        End If
    Loop
    If best > 0 Then
        mCK(p) = bestKey
        mCR(p) = mP(p).phrRef
        PhraseAt = best
    End If
End Function

' categoryFrom "row": the category of the first map-list row a match predicate hit.
Private Function RowCategory(ByVal pi As Long) As String
    Dim p As Long, cats As Object, c As String
    For p = mPt(pi).m0 To mPt(pi).m0 + mPt(pi).mN - 1
        If Len(mCR(p)) > 0 And Len(mCK(p)) > 0 Then
            Set cats = EydListCategories(mCR(p))
            If cats.Exists(mCK(p)) Then
                c = UCase$(Trim$(CStr(cats(mCK(p)))))
                If c = "A" Or c = "B" Or c = "C" Then
                    RowCategory = c
                    Exit Function
                End If
            End If
        End If
    Next p
End Function

' ---------- findings ----------

' A candidate over tokens [t0, t1). pi > 0: a pattern (its captures feed the templates); phase 0 =
' pattern, 1 = native (patterns of a rule win over its native on the same span).
Private Sub AddFinding(ByVal ri As Long, ByVal pi As Long, ByVal phase As Long, ByVal t0 As Long, _
                       ByVal t1 As Long, ByRef fixes() As String, ByVal nFix As Long, ByVal cat As String, _
                       ByVal confirm As Integer, ByVal confirmL As Object, ByVal msgTpl As String, _
                       ByVal extra As Object)
    Dim j As Long, ns As Long, ne As Long, a As Long, b As Long, teks As String, s As String
    Dim sar As New Collection, first As String, v As Variant, dup As Boolean
    For j = t0 To t1 - 1
        If IsEdgeTok(j) Then Exit Sub                   ' F7: never a finding over x/u (no trimming)
    Next j
    If t1 > t0 Then
        ns = mT(t0).s
        ne = mT(t1 - 1).s + mT(t1 - 1).n
        a = mMap(ns)
        b = mMap(ne - 1) + 1
    Else
        If t0 < mTN Then
            ns = mT(t0).s
        ElseIf mTN > 0 Then
            ns = mT(mTN - 1).s + mT(mTN - 1).n
        End If
        a = mMap(ns)
        b = a
    End If
    teks = Mid$(mRaw, a + 1, b - a)
    For j = 1 To nFix
        s = Render(fixes(j), pi, teks, "", extra)
        If Len(s) > 0 And s <> teks Then
            dup = False
            For Each v In sar
                If v = s Then dup = True
            Next v
            If Not dup Then sar.Add s
        End If
    Next j
    If nFix > 0 And sar.Count = 0 Then Exit Sub
    If sar.Count > 0 Then first = sar(1)
    If confirm > 0 And cat = "A" Then
        ' F4: A only when the suggestion is confirmed: by the lexicon (every word of it is known) or,
        ' for a list ref, by that list
        If sar.Count = 0 Then
            cat = "B"
        ElseIf confirm = 1 Then
            If Not AllKnown(LCase$(first)) Then cat = "B"
        ElseIf Not confirmL.Exists(LCase$(first)) Then
            If Not AllKnown(LCase$(first)) Then cat = "B"
        End If
    End If
    mSeq = mSeq + 1
    mCand.Add Array(ri, phase, a, pi, mSeq, b, teks, sar, cat, Render(msgTpl, pi, teks, first, extra))
End Sub

' The finding Dictionary (spec 5.4 keys, then kelompok and cekMiring) of a kept candidate.
Private Function FindingOf(ByRef c As Variant, ByVal n As Long) As Object
    Dim f As Object, ri As Long
    ri = c(0)
    Set f = NewDict()
    f("id") = "f" & n
    f("aturan") = mR(ri).id
    f("kategori") = c(8)
    f("mulai") = c(2)
    f("panjang") = c(5) - c(2)
    f("teks") = c(6)
    Set f("saran") = c(7)
    f("pesan") = c(9)
    f("urlEyd") = mR(ri).url
    f("urlKbbi") = ""
    f("kelompok") = mR(ri).grp
    f("cekMiring") = False
    Set FindingOf = f
End Function

' True when every space-separated word of a lower-case suggestion is KnownWord.
Private Function AllKnown(ByVal lo As String) As Boolean
    Dim w As Variant
    If Len(Trim$(lo)) = 0 Then Exit Function
    For Each w In Split(Trim$(lo), " ")
        If Len(w) > 0 Then
            If Not KnownWord(CStr(w)) Then Exit Function
        End If
    Next w
    AllKnown = True
End Function

' Keeps one finding per span (P12) and returns them by start.
Private Function Resolve() As Collection
    Dim n As Long, i As Long, j As Long, k As Long, tmp As Long, ok As Boolean
    Dim cv() As Variant, ord() As Long, acc() As Long, nAcc As Long, v As Variant
    Dim out As New Collection
    Set Resolve = out
    n = mCand.Count
    If n = 0 Then Exit Function
    ReDim cv(1 To n)
    For Each v In mCand
        k = k + 1
        cv(k) = v
    Next v
    ReDim ord(1 To n)
    For i = 1 To n
        ord(i) = i
    Next i
    For i = 2 To n                                      ' priority: rule, phase, start, pattern, seq
        tmp = ord(i)
        j = i - 1
        Do While j >= 1
            If Not Ahead(cv(tmp), cv(ord(j)), mKeyPri) Then Exit Do
            ord(j + 1) = ord(j)
            j = j - 1
        Loop
        ord(j + 1) = tmp
    Next i
    ReDim acc(1 To n)
    For i = 1 To n
        ok = True
        For j = 1 To nAcc
            If Overlap(cv(ord(i))(2), cv(ord(i))(5), cv(acc(j))(2), cv(acc(j))(5)) Then
                ok = False
                Exit For
            End If
        Next j
        If ok Then
            nAcc = nAcc + 1
            acc(nAcc) = ord(i)
        End If
    Next i
    For i = 2 To nAcc                                   ' output order: start, rule
        tmp = acc(i)
        j = i - 1
        Do While j >= 1
            If Not Ahead(cv(tmp), cv(acc(j)), mKeyOut) Then Exit Do
            acc(j + 1) = acc(j)
            j = j - 1
        Loop
        acc(j + 1) = tmp
    Next i
    For i = 1 To nAcc
        out.Add FindingOf(cv(acc(i)), i)
    Next i
End Function

' True when candidate x sorts before y by the given key positions.
Private Function Ahead(ByRef x As Variant, ByRef y As Variant, ByVal keys As Variant) As Boolean
    Dim k As Variant
    For Each k In keys
        If x(k) < y(k) Then
            Ahead = True
            Exit Function
        ElseIf x(k) > y(k) Then
            Exit Function
        End If
    Next k
End Function

Private Function Overlap(ByVal a0 As Long, ByVal a1 As Long, ByVal b0 As Long, ByVal b1 As Long) As Boolean
    If a1 > a0 And b1 > b0 Then
        Overlap = (a0 < b1 And b0 < a1)
    ElseIf a1 = a0 And b1 = b0 Then
        Overlap = (a0 = b0)
    ElseIf a1 = a0 Then
        Overlap = (b0 < a0 And a0 < b1)
    Else
        Overlap = (a0 < b0 And b0 < a1)
    End If
End Function

' ---------- templates ----------

Private Function Render(ByVal tpl As String, ByVal pi As Long, ByVal teks As String, ByVal saran As String, _
                        ByVal extra As Object) As String
    Dim pos As Long, a As Long, b As Long, out As String
    pos = 1
    Do
        a = InStr(pos, tpl, "{")
        If a = 0 Then Exit Do
        b = InStr(a + 1, tpl, "}")
        If b = 0 Then Exit Do
        out = out & Mid$(tpl, pos, a - pos) & TokenValue(Mid$(tpl, a + 1, b - a - 1), pi, teks, saran, extra)
        pos = b + 1
    Loop
    Render = out & Mid$(tpl, pos)
End Function

Private Function TokenValue(ByVal tok As String, ByVal pi As Long, ByVal teks As String, ByVal saran As String, _
                            ByVal extra As Object) As String
    Dim parts() As String, c As Long, nm As String, md As String, v As String, lst As Object, key As String
    If Left$(tok, 4) = "map:" Then
        parts = Split(tok, ":")
        If UBound(parts) <> 2 Then Exit Function
        key = CaptureText(parts(2), pi, extra, True)
        Set lst = EydList("@" & parts(1))
        If lst.Exists(key) Then
            If VarType(lst(key)) = vbString Then TokenValue = lst(key)
        End If
        Exit Function
    End If
    c = InStr(tok, ":")
    If c > 0 Then
        nm = Left$(tok, c - 1)
        md = Mid$(tok, c + 1)
    Else
        nm = tok
    End If
    Select Case nm
    Case "teks": v = teks
    Case "saran": v = saran
    Case Else: v = CaptureText(nm, pi, extra, False)
    End Select
    TokenValue = ApplyMod(v, md)
End Function

' A capture's text: raw text of the tokens, or (asKey) the lower key used for list lookups.
Private Function CaptureText(ByVal nm As String, ByVal pi As Long, ByVal extra As Object, _
                             ByVal asKey As Boolean) As String
    Dim p As Long, j As Long, s As String
    If Not extra Is Nothing Then
        If extra.Exists(nm) Then
            CaptureText = CStr(extra(nm))
            If asKey Then CaptureText = LCase$(CaptureText)
            Exit Function
        End If
    End If
    If pi = 0 Then Exit Function
    Select Case nm
    Case "h", "t"
        p = mPt(pi).splitP
        If p = 0 Then Exit Function
        If nm = "h" Then s = mCH(p) Else s = mCT(p)
        If asKey Then s = LCase$(s)
        CaptureText = s
        Exit Function
    Case "ph"
        p = mPt(pi).phrP
    Case "1", "2", "3", "4", "5", "6", "7", "8", "9"
        If CLng(nm) > mPt(pi).mN Then Exit Function
        p = mPt(pi).m0 + CLng(nm) - 1
    End Select
    If p = 0 Then Exit Function
    If asKey Then
        If Len(mCK(p)) > 0 Then
            CaptureText = mCK(p)
        Else
            For j = mCS(p) To mCE(p) - 1
                s = s & mT(j).lo
            Next j
            CaptureText = s
        End If
    Else
        CaptureText = RawTokens(mCS(p), mCE(p))
    End If
End Function

' Raw text of tokens [t0, t1).
Private Function RawTokens(ByVal t0 As Long, ByVal t1 As Long) As String
    Dim a As Long
    If t1 <= t0 Then Exit Function
    a = mMap(mT(t0).s)
    RawTokens = Mid$(mRaw, a + 1, mMap(mT(t1 - 1).s + mT(t1 - 1).n - 1) + 1 - a)
End Function

Private Function ApplyMod(ByVal v As String, ByVal md As String) As String
    Dim parts() As String, p As Long
    ApplyMod = v
    If Len(md) = 0 Then Exit Function
    If md = "lower" Then
        ApplyMod = LCase$(v)
    ElseIf md = "upper1" Then
        ApplyMod = UCase$(Left$(v, 1)) & Mid$(v, 2)
    ElseIf md = "nodot" Then
        ApplyMod = Replace(v, ".", "")
    ElseIf Left$(md, 8) = "replace:" Then
        parts = Split(md, ":")
        If UBound(parts) < 1 Then Exit Function
        If Len(parts(1)) = 0 Then Exit Function
        p = InStr(v, parts(1))
        If p > 0 Then
            If UBound(parts) >= 2 Then
                ApplyMod = Left$(v, p - 1) & parts(2) & Mid$(v, p + Len(parts(1)))
            Else
                ApplyMod = Left$(v, p - 1) & Mid$(v, p + Len(parts(1)))
            End If
        End If
    End If
End Function

' ---------- compiling rules.json ----------

Private Sub EnsureCompiled()
    Dim d As Object
    Set d = EydData()
    If d Is mFor Then Exit Sub
    Compile d
    Set mFor = d
End Sub

Private Sub Compile(ByVal d As Object)
    Dim r As Variant, base As String, n As Long
    On Error GoTo Fail
    mErrLogged = 0
    mKeyPri = Array(0, 1, 2, 3, 4)
    mKeyOut = Array(2, 0, 3, 4)
    mRN = 0
    mPtN = 0
    mPN = 0
    mHeadMax = 0
    mStampV = 0
    ReDim mR(1 To 8)
    ReDim mPt(1 To 16)
    ReDim mP(1 To 64)
    Set mIdx = NewDict()
    For n = 0 To 7
        Set mKB(n) = Nothing
    Next n
    Set mWarned = NewDict()
    Set mDeadNat = NewDict()
    If d.Exists("eydBase") Then base = CStr(d("eydBase"))
    For Each r In d("rules")
        If IsObject(r) Then
            CompileRule r, base
        Else
            WriteLog "WARN  EYD: rules.json holds a rule that is not an object; skipped"
        End If
    Next r
Sized:
    On Error GoTo 0
    n = mPtN
    If n < 1 Then n = 1
    ReDim mStamp(1 To n)
    ReDim mDead(1 To n)
    n = mPN
    If n < 1 Then n = 1
    ReDim mCS(1 To n)
    ReDim mCE(1 To n)
    ReDim mCH(1 To n)
    ReDim mCT(1 To n)
    ReDim mCK(1 To n)
    ReDim mCR(1 To n)
    Exit Sub
Fail:
    WriteLog "ERROR EYD: rules.json not fully compiled (" & Err.Description & ")"
    Resume Sized
End Sub

' One rule. On any error the rule is rolled back, logged once (this load) and skipped.
Private Sub CompileRule(ByVal j As Object, ByVal base As String)
    Dim ri As Long, z As Variant, pj As Variant, zs As Object, r0 As Long, pt0 As Long, p0 As Long
    Dim id As String, k As Long, indexing As Boolean
    r0 = mRN
    pt0 = mPtN
    p0 = mPN
    On Error GoTo Fail
    id = Str0(j, "id")
    If EydRuleNeedsLex(j) Then
        If Not LexiconAvailable() Then
            WriteLog "WARN  EYD: rule " & id & " off (no id_ID.dic)"
            Exit Sub
        End If
    End If
    mRN = mRN + 1
    If mRN > UBound(mR) Then ReDim Preserve mR(1 To 2 * mRN)
    ri = mRN
    mR(ri).id = Str0(j, "id")
    mR(ri).cat = UCase$(Str0(j, "category"))
    mR(ri).grp = Str0(j, "group")
    mR(ri).url = base & Str0(j, "eyd")
    mR(ri).msg = Str0(j, "message")
    mR(ri).native = Str0(j, "native")
    Set zs = NewDict()
    If j.Exists("zones") Then
        For Each z In j("zones")
            zs(LCase$(CStr(z))) = True
        Next z
    Else
        zs("isi") = True
        zs("poin") = True
        zs("catatan") = True
        zs("tabel") = True
    End If
    Set mR(ri).zones = zs
    If j.Exists("messages") Then Set mR(ri).msgs = j("messages") Else Set mR(ri).msgs = NewDict()
    If j.Exists("patterns") Then
        If Not IsObject(j("patterns")) Then Err.Raise vbObjectError + 601, , "patterns is not an array"
        For Each pj In j("patterns")
            CompilePattern pj, ri
        Next pj
    End If
    indexing = True
    For k = pt0 + 1 To mPtN
        IndexPattern k
    Next k
    Exit Sub
Fail:
    mRN = r0
    mPtN = pt0
    mPN = p0
    If indexing Then PurgeIndex pt0
    WriteLog "WARN  EYD: rule " & id & " skipped (" & Err.Description & ")"
End Sub

' Removes index entries of patterns above pt0 (a rule that failed while being indexed).
Private Sub PurgeIndex(ByVal pt0 As Long)
    Dim key As Variant, k As Long
    For Each key In mIdx.Keys
        Set mIdx(key) = Below(mIdx(key), pt0)
    Next key
    For k = 0 To 7
        If Not mKB(k) Is Nothing Then Set mKB(k) = Below(mKB(k), pt0)
    Next k
End Sub

Private Function Below(ByVal c As Collection, ByVal pt0 As Long) As Collection
    Dim v As Variant
    Set Below = New Collection
    For Each v In c
        If v <= pt0 Then Below.Add v
    Next v
End Function

' Raises on a malformed pattern (CompileRule logs and skips the rule).
Private Sub CompilePattern(ByVal j As Object, ByVal ri As Long)
    Dim pt As EPat, v As Variant, n As Long, p As Long, w As Long, a As Long, b As Long
    pt.rule = ri
    If Not j.Exists("match") Then Err.Raise vbObjectError + 602, , "pattern without match"
    If Not IsObject(j("match")) Then Err.Raise vbObjectError + 602, , "match is not an array"
    CompileSeq j("match"), pt.m0, pt.mN, w
    If pt.mN = 0 Then Err.Raise vbObjectError + 602, , "empty match"
    If j.Exists("before") Then CompileSeq j("before"), pt.b0, pt.bN, pt.bW
    If j.Exists("notBefore") Then CompileSeq j("notBefore"), pt.nb0, pt.nbN, pt.nbW
    If j.Exists("notAfter") Then CompileSeq j("notAfter"), pt.na0, pt.naN, w
    If j.Exists("span") Then
        If j("span").Count <> 2 Then Err.Raise vbObjectError + 603, , "span needs [from, to]"
        pt.span1 = CLng(j("span")(1))
        pt.span2 = CLng(j("span")(2))
        If pt.span1 < 1 Or pt.span1 > pt.span2 Or pt.span2 > pt.mN Then
            Err.Raise vbObjectError + 603, , "span outside the match"
        End If
        a = pt.span1
        b = pt.span2
    Else
        a = 1
        b = pt.mN
    End If
    For p = a To b
        If IsEdgeKind(mP(pt.m0 + p - 1).k) Then Err.Raise vbObjectError + 604, , "span covers an x/u predicate"
    Next p
    ReDim pt.fixes(1 To 1)
    If j.Exists("fix") Then
        For Each v In StrItems(j("fix"))
            If Len(v) > 0 Then
                CheckTemplate CStr(v), pt.m0, pt.mN
                n = n + 1
                ReDim Preserve pt.fixes(1 To n)
                pt.fixes(n) = v
            End If
        Next v
    End If
    pt.nFix = n
    If j.Exists("category") Then pt.cat = UCase$(CStr(j("category")))
    If j.Exists("categoryFrom") Then pt.catRow = (CStr(j("categoryFrom")) = "row")
    If j.Exists("confirmLexicon") Then
        If IsObject(j("confirmLexicon")) Then
            pt.confirm = 0
        ElseIf VarType(j("confirmLexicon")) = vbString Then
            pt.confirm = 2
            Set pt.confirmL = EydList(CStr(j("confirmLexicon")))
        ElseIf CBool(j("confirmLexicon")) Then
            pt.confirm = 1
        End If
    End If
    For p = pt.m0 To pt.m0 + pt.mN - 1
        If mP(p).isSplit And pt.splitP = 0 Then pt.splitP = p
        If Not mP(p).phr Is Nothing And pt.phrP = 0 Then pt.phrP = p
    Next p
    mPtN = mPtN + 1
    If mPtN > UBound(mPt) Then ReDim Preserve mPt(1 To 2 * mPtN)
    mPt(mPtN) = pt
End Sub

Private Function IsEdgeKind(ByVal k As Integer) As Boolean
    IsEdgeKind = (k = EK_X Or k = EK_U)
End Function

' A fix template may name only match predicates that exist and are not of kind x or u (F7).
Private Sub CheckTemplate(ByVal tpl As String, ByVal m0 As Long, ByVal mN As Long)
    Dim pos As Long, a As Long, b As Long, tok As String, parts() As String, nm As String
    pos = 1
    Do
        a = InStr(pos, tpl, "{")
        If a = 0 Then Exit Do
        b = InStr(a + 1, tpl, "}")
        If b = 0 Then Exit Do
        tok = Mid$(tpl, a + 1, b - a - 1)
        parts = Split(tok, ":")
        nm = parts(0)
        If nm = "map" And UBound(parts) >= 2 Then nm = parts(2)
        If Len(nm) = 1 And nm Like "#" Then
            If CLng(nm) < 1 Or CLng(nm) > mN Then Err.Raise vbObjectError + 605, , "fix names {" & nm & "} outside the match"
            If IsEdgeKind(mP(m0 + CLng(nm) - 1).k) Then Err.Raise vbObjectError + 605, , "fix names an x/u predicate"
        End If
        pos = b + 1
    Loop
End Sub

' Compiles a predicate array into consecutive mP entries.
Private Sub CompileSeq(ByVal seq As Object, ByRef first As Long, ByRef cnt As Long, ByRef wid As Long)
    Dim v As Variant, p As Long
    first = mPN + 1
    cnt = 0
    wid = 0
    For Each v In seq
        p = CompilePred(v)
        cnt = cnt + 1
        wid = wid + mP(p).wid
    Next v
End Sub

Private Function CompilePred(ByVal j As Object) As Long
    Dim p As EPred, v As Variant, s As Object, key As Variant, n As Long
    p.k = KindOf(Str0(j, "k", "w"))
    p.minLen = -1
    p.maxLen = -1
    p.tabF = -1
    p.nbspF = -1
    p.bosF = -1
    p.lexF = -1
    p.wid = 1
    If j.Exists("eq") Then
        Set p.eqs = NewDict()
        For Each v In StrItems(j("eq"))
            If p.k = EK_P Then p.eqs(CStr(v)) = True Else p.eqs(LCase$(CStr(v))) = True
        Next v
    End If
    If j.Exists("in") Then
        p.inRef = CStr(j("in"))
        Set p.inL = EydList(p.inRef)
        p.ctxIn = (LCase$(Trim$(p.inRef)) = "@captionlabels")
    End If
    If j.Exists("notIn") Then Set p.notInL = EydList(CStr(j("notIn")))
    If j.Exists("like") Then p.likes = StrArr(j("like"))
    If j.Exists("notLike") Then p.notLikes = StrArr(j("notLike"))
    CheckLikes p.likes
    CheckLikes p.notLikes
    If j.Exists("case") Then
        Select Case CStr(j("case"))
        Case "lower": p.cas = 1
        Case "upper1": p.cas = 2
        Case "upper": p.cas = 3
        Case "notLower": p.cas = 4
        End Select
    End If
    If j.Exists("minLen") Then p.minLen = CLng(j("minLen"))
    If j.Exists("maxLen") Then p.maxLen = CLng(j("maxLen"))
    If j.Exists("tab") Then p.tabF = IIf(CBool(j("tab")), 1, 0)
    If j.Exists("nbsp") Then p.nbspF = IIf(CBool(j("nbsp")), 1, 0)
    If j.Exists("bos") Then
        If CBool(j("bos")) Then p.bosF = 1
    End If
    If j.Exists("notBos") Then
        If CBool(j("notBos")) Then p.bosF = 0
    End If
    If j.Exists("lex") Then p.lexF = IIf(CBool(j("lex")), 1, 0)
    If j.Exists("opt") Then p.opt = (CLng(j("opt")) = 1)
    If j.Exists("split") Then
        Set s = j("split")
        p.isSplit = True
        Set p.heads = ListOf(s("head"))
        For Each key In p.heads.Keys
            If Len(key) > p.headMax Then p.headMax = Len(key)
        Next key
        p.sep = Str0(s, "sep")
        If Not IsObject(s("tail")) Then
            If CStr(s("tail")) = "*" Then p.tailAny = True
        End If
        If Not p.tailAny Then Set p.tails = ListOf(s("tail"))
        If s.Exists("pun") Then p.pun = CBool(s("pun"))
    End If
    If j.Exists("phrase") Then
        p.phrRef = CStr(j("phrase"))
        Set p.phr = EydList(p.phrRef)
        p.phrWords = 1
        For Each key In p.phr.Keys
            n = UBound(Split(CStr(key), " ")) + 1
            If n > p.phrWords Then p.phrWords = n
        Next key
        If p.phrWords > 8 Then p.phrWords = 8
        p.wid = 2 * p.phrWords - 1
    End If
    mPN = mPN + 1
    If mPN > UBound(mP) Then ReDim Preserve mP(1 To 2 * mPN)
    mP(mPN) = p
    CompilePred = mPN
End Function

' Indexes a pattern by its first match predicate (engine step 1).
Private Sub IndexPattern(ByVal pi As Long)
    Dim f As Long, key As Variant, w As String, c As Long, longHead As Boolean
    f = mPt(pi).m0
    If mP(f).opt Then
        AddKind 0, pi
    ElseIf Not mP(f).eqs Is Nothing Then
        For Each key In mP(f).eqs.Keys
            AddIdx "w:" & LCase$(CStr(key)), pi
        Next key
    ElseIf Not mP(f).inL Is Nothing And Not mP(f).ctxIn Then
        For Each key In mP(f).inL.Keys
            AddIdx "w:" & CStr(key), pi
        Next key
    ElseIf Not mP(f).phr Is Nothing Then
        For Each key In mP(f).phr.Keys
            w = CStr(key)
            c = InStr(w, " ")
            If c > 0 Then w = Left$(w, c - 1)
            AddIdx "w:" & w, pi
        Next key
    ElseIf mP(f).isSplit Then
        For Each key In mP(f).heads.Keys
            If Len(key) > 8 Then longHead = True
        Next key
        If longHead Then
            AddKind mP(f).k, pi
        Else
            For Each key In mP(f).heads.Keys
                AddIdx "h:" & CStr(key), pi
                If Len(key) > mHeadMax Then mHeadMax = Len(key)
            Next key
        End If
    Else
        AddKind mP(f).k, pi
    End If
End Sub

Private Sub AddIdx(ByVal key As String, ByVal pi As Long)
    Dim c As Collection
    If Not mIdx.Exists(key) Then mIdx.Add key, New Collection
    Set c = mIdx(key)
    If c.Count > 0 Then
        If c(c.Count) = pi Then Exit Sub
    End If
    c.Add pi
End Sub

Private Sub AddKind(ByVal k As Integer, ByVal pi As Long)
    If mKB(k) Is Nothing Then Set mKB(k) = New Collection
    mKB(k).Add pi
End Sub

' ---------- small helpers ----------

Private Function KindOf(ByVal s As String) As Integer
    Select Case s
    Case "n": KindOf = EK_N
    Case "p": KindOf = EK_P
    Case "s": KindOf = EK_S
    Case "x": KindOf = EK_X
    Case "u": KindOf = EK_U
    Case "a": KindOf = EK_A
    Case "*": KindOf = 0
    Case Else: KindOf = EK_W
    End Select
End Function

' A list ref ("@...") or an inline array -> Dictionary of lower keys.
Private Function ListOf(ByVal v As Variant) As Object
    Dim d As Object, x As Variant
    If Not IsObject(v) Then
        If Left$(CStr(v), 1) = "@" Then
            Set ListOf = EydList(CStr(v))
            Exit Function
        End If
    End If
    Set d = NewDict()
    For Each x In StrItems(v)
        d(LCase$(Trim$(CStr(x)))) = True
    Next x
    Set ListOf = d
End Function

Private Function StrItems(ByVal v As Variant) As Collection
    Dim c As New Collection, x As Variant
    If IsObject(v) Or IsArray(v) Then
        For Each x In v
            c.Add CStr(x)
        Next x
    Else
        c.Add CStr(v)
    End If
    Set StrItems = c
End Function

' Raises on an invalid Like pattern now, not on every paragraph later: every "[" needs its "]",
' and a range inside must not run backwards.
Private Sub CheckLikes(ByVal pats As Variant)
    Dim v As Variant, s As String, i As Long, j As Long, k As Long
    If IsEmpty(pats) Then Exit Sub
    For Each v In pats
        s = CStr(v)
        i = InStr(s, "[")
        Do While i > 0
            j = InStr(i + 1, s, "]")
            If j = 0 Then Err.Raise vbObjectError + 606, , "invalid Like pattern " & s
            For k = i + 2 To j - 2
                If Mid$(s, k, 1) = "-" Then
                    If AscW(Mid$(s, k - 1, 1)) > AscW(Mid$(s, k + 1, 1)) Then
                        Err.Raise vbObjectError + 606, , "invalid Like pattern " & s
                    End If
                End If
            Next k
            i = InStr(j + 1, s, "[")
        Loop
    Next v
End Sub

Private Function StrArr(ByVal v As Variant) As Variant
    Dim c As Collection, a() As String, i As Long
    Set c = StrItems(v)
    ReDim a(0 To c.Count - 1)
    For i = 1 To c.Count
        a(i - 1) = c(i)
    Next i
    StrArr = a
End Function

Private Function Str0(ByVal d As Object, ByVal key As String, Optional ByVal dflt As String = "") As String
    Str0 = dflt
    If d.Exists(key) Then
        If Not IsObject(d(key)) Then Str0 = CStr(d(key))
    End If
End Function

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function
