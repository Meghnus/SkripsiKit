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
'   eng      true = the lower text is in the English list (EydEnglish), false = it is not
'   lex      true = KnownWord(lower text), false = not KnownWord. A rule with a lex predicate, or with
'            "lexical": true (a native), is off while id_ID.dic is missing (LexiconAvailable)
'   split    head+sep+tail inside one word; captures {h}, {t}; pun: true also takes tail+"pun"; nya: true also takes tail+"nya"
'   phrase   1-4 words joined by single plain spaces (U+0020 or nbsp, no tab); captures {ph}
'   opt      1 = the predicate may take no token
' Pattern keys: match; before (must match ending right before the match); notBefore / notAfter
' (must not match right before / after it); message (name of one of the rule's messages; default = message); span [from, to] (1-based predicates, default all);
' fix (template string or array; "" = message only); category; categoryFrom "row"; confirmLexicon
' (an A finding stays A only when the first suggestion is confirmed, else B: true = every word of
' it is KnownWord; a list ref = it is in that list or KnownWord); requireConfirm true (with
' confirmLexicon): an unconfirmed suggestion gives no finding at all, whatever the category.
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
' map list; the mapped value carries the capital of the matched text (a leading capital stays a
' leading capital, an all-capital match gives an all-capital value). Messages also take {teks} and {saran}. A non-empty fix template that renders to ""
' or to the finding's own text gives no suggestion; a pattern whose fixes all vanish gives no
' finding. Deletion (M4): the fix "{del}" (the whole template, patterns and natives alike) is the
' suggestion "" = remove the span; it needs a non-empty span. So in the finding JSON "saran": [""]
' means delete, "saran": [] means message only.
'
' Index anchor: a pattern whose first predicate has no eq / in / phrase is indexed by its first
' later predicate that has eq or in, when every predicate before that one takes exactly one token
' (not opt, no phrase); the match then starts that many tokens before the anchor token. Same
' matches as trying every token, without trying every token.
'
' Scan state (TD-03, Q6): ctx("scan") is an optional Dictionary that lives for one batch or one
' document scan (EydNewScanState) and is fed every paragraph in document order, before the rules
' run (ScanAdvance; EydScanFeed for a paragraph that is not checked). Key "td03Block": the previous
' paragraphs opened a Keterangan / dengan legend block that no longer paragraph or heading closed.
'
' Dedupe (P12): two findings that share a raw character (or are both empty at one offset, or an
' empty one sits strictly inside the other) overlap; the one of the earlier rule in rules.json
' stays. Only findings that will show take part: the settings / profile / kamus saya / ignore
' filter runs on the candidates first (FilterCandidates). Inside one rule, pattern findings come before native ones, then the earlier start wins.
'
' Lexical (Task 19): LX-A / LX-B / LX-R are one native pass (LX) that serves the first of the three rules
' that is on in the zone; it looks tokens (and 2-4 word phrases) up in the "baku" / "bakuPhrases" tables of
' EydData() and writes ctx("words") / ctx("ragam") for the data-quote hint. US-08 and HM-03 are natives too.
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
    engF As Integer              ' eng: -1 no condition, 0 = not in the English list, 1 = in it
    opt As Boolean
    isSplit As Boolean
    heads As Object
    headMax As Long
    sep As String
    tailAny As Boolean
    tails As Object
    pun As Boolean
    nya As Boolean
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
    confirmReq As Boolean        ' requireConfirm: no finding unless the suggestion is confirmed
    confirmL As Object
    msgKey As String             ' "message": key of the rule's messages ("" = the rule's message)
    splitP As Long               ' match predicate (mP index) holding a split, 0 = none
    phrP As Long                 ' match predicate holding a phrase, 0 = none
    anc As Long                  ' index anchor: match predicates before the indexed one (0 = first)
    quick As Boolean             ' Task 35: in a kind bucket; QuickOk may reject a token before TryPattern
End Type

Private Const DEL_FIX As String = "{del}"      ' fix template: delete the span (suggestion "")
Private Const FILTER_KEY As String = "~filter"  ' ctx key: the run's finding filter (RunFilter, Task 35)
Private Const KAMUS_KEY As String = "~kamus"    ' ctx key: the run's kamus saya (RunKamus, Task 35)
Private Const TK03_MIN_WORDS As Long = 6       ' TK-03: shorter sentences need no comma advice
Private Const TD03_SHORT_WORDS As Long = 12    ' TD-03: a legend line has at most this many words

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
Private mCmpFor As Object        ' Task 27: the data a chunked compile (EydCompileStep) is working on
Private mCmpI As Long            ' ... the rules compiled so far
Private mCmpBase As String       ' eydBase of the data being compiled
Private mR() As ERule
Private mRN As Long
Private mPt() As EPat
Private mPtN As Long
Private mP() As EPred
Private mPN As Long
Private mIdx As Object
Private mKB(0 To 7) As Collection
Private mHeadMax As Long         ' longest indexed split head (0 = no split index)
Private mHeadsOf(1 To 8) As String   ' Task 35: the indexed split heads by length, "|" & head & "|" & ...: a word
                                     ' prefix not in it has no "h:" key (pure VBA InStr instead of a lookup)
Private mHeadPre(1 To 8) As String   ' Task 35: every length-L prefix of those heads: none = no longer head either
Private mIdxSpace As Boolean     ' Task 35: some "w:" key starts with a space or tab (a space token can hit)
Private mOnZone As String        ' Task 35: the zone mOn was made for (vbNullChar = none)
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
Private mTd03Block As Boolean    ' this paragraph follows an open Keterangan / dengan block (scan state)
Private mNoAnchor As Boolean     ' test hook: index every pattern by its first predicate (SK_EYD_SetAnchor)
Private mAb01Src As Object       ' the @bilangan list mAb01Map was built from
Private mAb01Map As Object       ' AB-01: digits -> number word ("3" -> "tiga")
Private mLxFor As Object         ' the EydData() the rule indexes below were found for
Private mLxA As Long             ' rule index of LX-A, LX-B, LX-R (0 = not in rules.json)
Private mLxB As Long
Private mLxR As Long
Private mNatEx As Object         ' Task 35: NatEx
Private mEngNow As Object        ' Task 35: EydEnglish() for the HM-03 pass in progress
Private mKonFrom As Object       ' Task 35: the konsonan.tsv rows mKonF / mKonT were read from (LX-K)
Private mKonF() As String
Private mKonT() As String
Private mKonN As Long

' ---------- entry points ----------

' Findings for one paragraph. ctx keys: zone (default "isi"), headingCase, captionLabels, doc and
' ignore (optional; read by later tasks).
Public Function EydCheckText(ByVal raw As String, ByVal ctx As Object) As Collection
    Dim zone As String, i As Long, r As Long, L As Long, lo As String, top As Long, t0 As Double, t1 As Double
    Dim pre As String
    On Error GoTo Fail
    t0 = EydNowMs()                                     ' Task 35: stage times (tokenize, match)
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
    t1 = EydNowMs()
    mTN = EydTokenizeRaw(raw, mMap, mT)
    t1 = EydNowMs() - t1                                ' the tokenize time
    EydStageAdd EYD_ST_TOKENIZE, t1
    mTd03Block = False
    If ctx.Exists("scan") Then
        If IsObject(ctx("scan")) Then
            If Not ctx("scan") Is Nothing Then
                If ctx("scan").Exists("td03Block") Then mTd03Block = CBool(ctx("scan")("td03Block"))
                ScanAdvance ctx("scan"), mT, mTN, zone      ' before the rules: an error later keeps the order
            End If
        End If
    End If
    If mRN > 0 And zone <> mOnZone Then                 ' Task 35: once per zone, not per paragraph (the
        mOnZone = vbNullChar                            ' rules' zones change only with a new compile); a fill
        ReDim mOn(1 To mRN)                             ' that stops half way is made again next time
        For r = 1 To mRN
            mOn(r) = mR(r).zones.Exists(zone)
        Next r
        mOnZone = zone
    End If
    For i = 0 To mTN - 1
        If i + 1 = mFaultAt Then
            mFaultAt = 0
            Err.Raise vbObjectError + 600, "EydCheckText", "test fault"
        End If
        mStampV = mStampV + 1
        If mT(i).k <> EK_S Or mIdxSpace Then TryKey "w:" & mT(i).lo, i   ' Task 35: no space key, no lookup
        If Not mKB(mT(i).k) Is Nothing Then TryList mKB(mT(i).k), i
        If Not mKB(0) Is Nothing Then TryList mKB(0), i
        If mHeadMax > 0 And mT(i).k = EK_W Then
            lo = mT(i).lo
            top = Len(lo)
            If top > mHeadMax Then top = mHeadMax
            For L = 1 To top                            ' Task 35: string tests before the lookup; no head
                pre = "|" & Left$(lo, L) & "|"           ' starts with this prefix: no longer head matches
                If InStr(1, mHeadPre(L), pre, vbBinaryCompare) = 0 Then Exit For
                If InStr(1, mHeadsOf(L), pre, vbBinaryCompare) > 0 Then TryKey "h:" & Left$(lo, L), i
            Next L
        End If
    Next i
    For r = 1 To mRN
        If mOn(r) And Len(mR(r).native) > 0 Then RunNative r, ctx
    Next r
    FilterCandidates ctx                ' Task 11 filters BEFORE the dedupe (fix round 2, M2)
    Set EydCheckText = Resolve()
    Set mCand = Nothing
    EydStageAdd EYD_ST_MATCH, EydNowMs() - t0 - t1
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

' Drops every candidate that would not show (disabled, defaultOff, profile off, C without
' eyd.advanced, kamus saya, ignored) and sets the category it shows with, before Resolve: a hidden
' finding must never win a span over a visible one. mCand is replaced only at the end, so an error
' here leaves the unfiltered candidates for the error path (SafeResolve + EydFilterFindings).
Private Sub FilterCandidates(ByVal ctx As Object)
    Dim st As Object, keep As Collection, v As Variant, cat As String
    If mCand.Count = 0 Then Exit Sub
    Set st = RunFilter(ctx)
    Set keep = New Collection
    For Each v In mCand
        cat = EydFindingCategory(st, mR(v(0)).id, CStr(v(8)), CStr(v(6)))
        If Len(cat) > 0 Then
            v(8) = cat
            keep.Add v
        End If
    Next v
    Set mCand = keep
End Sub

' Task 35 (P14): EydFindingFilter of ctx, built once per ctx. A full check passes one ctx for every
' paragraph of the run (panel ruling), and the filter (settings, campus profile, kamus saya, the run's ignore
' keys) cannot change while it runs (gEydBusy); building it per paragraph cost several new Dictionaries, a
' document-variable read and a file stat each time. Kept in ctx under FILTER_KEY with the doc and ignore
' objects it was made for, and made again when either is another object. Every other caller (the live
' tick, a re-check, the test hooks) passes a new ctx per paragraph and gets a new filter, as before.
Private Function RunFilter(ByVal ctx As Object) As Object
    Dim c As Variant, doc As Object, ign As Object, st As Object
    If ctx Is Nothing Then Set RunFilter = EydFindingFilter(ctx): Exit Function
    Set doc = CtxObj(ctx, "doc")
    Set ign = CtxObj(ctx, "ignore")
    If ctx.Exists(FILTER_KEY) Then
        c = ctx(FILTER_KEY)
        If SameObj(c(0), doc) And SameObj(c(1), ign) Then
            Set RunFilter = c(2)
            Exit Function
        End If
    End If
    Set st = EydFindingFilter(ctx)
    ctx(FILTER_KEY) = Array(doc, ign, st)
    Set RunFilter = st
End Function

' Task 35: KamusSaya() once per ctx (one paragraph, or a whole full check: see RunFilter). KamusSaya checks the
' file's date and size on every call (a file stat each), and LX-K and HM-03 asked for it on every paragraph.
Private Function RunKamus(ByVal ctx As Object) As Object
    Dim km As Object
    If Not ctx Is Nothing Then
        If ctx.Exists(KAMUS_KEY) Then
            If IsObject(ctx(KAMUS_KEY)) Then Set RunKamus = ctx(KAMUS_KEY): Exit Function
        End If
    End If
    Set km = KamusSaya()
    If Not ctx Is Nothing Then Set ctx(KAMUS_KEY) = km
    Set RunKamus = km
End Function

' Task 35: the captures Dictionary of a native's finding. AddFinding renders every template at once and keeps
' no reference to it, so one Dictionary, emptied for each finding, serves them all (a new late-bound
' Dictionary cost about 0.4 ms on its first call: 0.2 s for the title-case headings of a thesis).
Private Function NatEx() As Object
    If mNatEx Is Nothing Then Set mNatEx = NewDict() Else mNatEx.RemoveAll
    Set NatEx = mNatEx
End Function

' ctx(key) when it holds an object, else Nothing.
Private Function CtxObj(ByVal ctx As Object, ByVal key As String) As Object
    If Not ctx.Exists(key) Then Exit Function
    If IsObject(ctx(key)) Then Set CtxObj = ctx(key)
End Function

Private Function SameObj(ByVal a As Object, ByVal b As Object) As Boolean
    If a Is Nothing Then SameObj = (b Is Nothing) Else SameObj = (a Is b)
End Function

Private Function SafeResolve() As Collection
    On Error GoTo Fail
    Set SafeResolve = New Collection
    If Not mCand Is Nothing Then Set SafeResolve = Resolve()
    Exit Function
Fail:
    Set SafeResolve = New Collection
End Function

' test hook (M3): enabled = False indexes every pattern by its first predicate (no anchor); recompiles.
Public Sub SK_EYD_SetAnchor(ByVal enabled As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mNoAnchor = Not enabled
    Set mFor = Nothing
End Sub

' test hook: the next check raises an error when it reaches token index n (-1 = off)
Public Sub SK_EYD_TestFault(ByVal n As Long)
    mFaultAt = n + 1
End Sub

' JSON array of findings. zone may be "judul:title": the part after the colon is ctx("headingCase").
Public Function SK_EYD_CheckText(ByVal text As String, Optional ByVal zone As String = "isi") As String
    SK_EYD_CheckText = JsonConverter.ConvertToJson(EydCheckText(text, ZoneCtx(zone)))
End Function

' test hook (Task 19): the counts LX writes into ctx for the data-quote hint (Task 32), as JSON
Public Function SK_EYD_LxCounts(ByVal text As String, Optional ByVal zone As String = "isi") As String
    Dim ctx As Object
    Set ctx = ZoneCtx(zone)
    EydCheckText text, ctx
    SK_EYD_LxCounts = "{""words"":" & CLng(ctx("words")) & ",""ragam"":" & CLng(ctx("ragam")) & "}"
End Function

' texts separated by vbLf -> JSON array with one findings array per text. The texts are paragraphs
' in document order: they share one scan state (TD-03 legend blocks), made new for each call.
' zones (optional): one zone per text, separated by vbLf; an empty item takes zone. alone = True
' checks every text with a fresh scan state, as separate SK_EYD_CheckText calls would (the corpus).
Public Function SK_EYD_CheckBatch(ByVal texts As String, Optional ByVal zone As String = "isi", _
                                  Optional ByVal zones As String = "", _
                                  Optional ByVal alone As Boolean = False) As String
    Dim out As New Collection, parts() As String, zs() As String, i As Long, z As String
    Dim ctx As Object, scan As Object
    parts = Split(texts, vbLf)
    If UBound(parts) < 0 Then ReDim parts(0 To 0)
    If Len(zones) > 0 Then zs = Split(zones, vbLf)
    Set scan = EydNewScanState()
    For i = 0 To UBound(parts)
        z = zone
        If Len(zones) > 0 Then
            If i <= UBound(zs) Then
                If Len(zs(i)) > 0 Then z = zs(i)
            End If
        End If
        Set ctx = ZoneCtx(z)
        If alone Then Set scan = EydNewScanState()
        Set ctx("scan") = scan
        out.Add EydCheckText(parts(i), ctx)
    Next i
    SK_EYD_CheckBatch = JsonConverter.ConvertToJson(out)
End Function

' ---------- scan state (paragraphs in document order) ----------

' A new state for one batch or one document scan. The document scanner (Task 23+) makes one per
' scan and puts it in ctx("scan") of every paragraph it checks, in document order.
Public Function EydNewScanState() As Object
    Dim d As Object
    Set d = NewDict()
    d("td03Block") = False
    Set EydNewScanState = d
End Function

' Feeds one paragraph that is not checked (another zone the scanner skips, or the paragraphs before a
' one-paragraph re-check) into the state. zone as for SK_EYD_CheckText ("judul" closes a block).
Public Sub EydScanFeed(ByVal scan As Object, ByVal raw As String, ByVal zone As String)
    Dim map() As Long, toks() As EydTok, n As Long, c As Long
    If scan Is Nothing Then Exit Sub
    c = InStr(zone, ":")
    If c > 0 Then zone = Left$(zone, c - 1)
    zone = LCase$(Trim$(zone))
    n = EydTokenizeRaw(raw, map, toks)
    ScanAdvance scan, toks, n, zone
End Sub

' Task 35 (live tick): True when feeding raw as a body paragraph (zone isi) leaves the state closed whatever
' it was before: more than TD03_SHORT_WORDS words (ScanAdvance). A walk back for the TD-03 state may stop
' there: the paragraphs before it no longer matter.
Public Function EydScanResets(ByVal raw As String) As Boolean
    Dim map() As Long, toks() As EydTok, n As Long, i As Long, words As Long
    n = EydTokenizeRaw(raw, map, toks)
    For i = 0 To n - 1
        If toks(i).k = EK_W Or toks(i).k = EK_N Then words = words + 1
    Next i
    EydScanResets = (words > TD03_SHORT_WORDS)
End Function

' A copy of a scan state. EydCheckText advances the ctx("scan") it gets, so a one-paragraph re-check
' passes a copy of the document's state (or a state rebuilt with EydScanFeed), never the original.
Public Function EydScanCopy(ByVal scan As Object) As Object
    Dim d As Object, k As Variant
    Set d = EydNewScanState()
    If Not scan Is Nothing Then
        For Each k In scan.Keys
            d(k) = scan(k)
        Next k
    End If
    Set EydScanCopy = d
End Function

' TD-03 block (Q6): a paragraph of at most TD03_SHORT_WORDS words that begins with a word of
' @td03Pembuka (Keterangan, dengan) and holds a ":" opens a block; a longer paragraph or a heading
' closes it; other short paragraphs (and empty ones) leave it as it is.
Private Sub ScanAdvance(ByVal scan As Object, ByRef toks() As EydTok, ByVal n As Long, ByVal zone As String)
    Dim i As Long, words As Long, first As String, seen As Boolean, colon As Boolean
    If zone = "judul" Then
        scan("td03Block") = False
        Exit Sub
    End If
    For i = 0 To n - 1
        If toks(i).k <> EK_S Then
            If Not seen Then
                seen = True
                If toks(i).k = EK_W Then first = toks(i).lo
            End If
            If toks(i).k = EK_W Or toks(i).k = EK_N Then words = words + 1
            If toks(i).k = EK_P Then
                If toks(i).t = ":" Then colon = True
            End If
        End If
    Next i
    If words = 0 Then Exit Sub
    If words <= TD03_SHORT_WORDS And Len(first) > 0 And colon Then
        If EydList("@td03Pembuka").Exists(first) Then
            scan("td03Block") = True
            Exit Sub
        End If
    End If
    If words > TD03_SHORT_WORDS Then scan("td03Block") = False
End Sub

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
    Case "TK01": Native_TK01 mT, mTN, ctx, mCand
    Case "TK02": Native_TK02 mT, mTN, ctx, mCand
    Case "TK03": Native_TK03 mT, mTN, ctx, mCand
    Case "TD03": Native_TD03 mT, mTN, ctx, mCand
    Case "KT01": Native_KT01 mT, mTN, ctx, mCand
    Case "KT06": Native_KT06 mT, mTN, ctx, mCand
    Case "AB01": Native_AB01 mT, mTN, ctx, mCand
    Case "AB04": Native_AB04 mT, mTN, ctx, mCand
    Case "AB11": Native_AB11 mT, mTN, ctx, mCand
    Case "LX": Native_LX mT, mTN, ctx, mCand
    Case "US08": Native_US08 mT, mTN, ctx, mCand
    Case "MF01": Native_MF01 mT, mTN, ctx, mCand
    Case "LXK": Native_LXK mT, mTN, ctx, mCand
    Case "HM03": Native_HM03 mT, mTN, ctx, mCand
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
    AddFinding mNatRule, 0, 1, t0, t1, f, n, cat, 0, False, Nothing, msg, extra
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
    Set ex = NatEx()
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
                        Set ex = NatEx()
                        ex("1") = RawTokens(i, i + 1)
                        NativeFinding i, i + 1, "{1:lower}", , "kecil", ex
                    ElseIf Not isFn And t = toks(i).lo Then
                        Set ex = NatEx()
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
                        Set ex = NatEx()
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

' TK-01 (B): a list of three or more items needs a comma before its last dan / atau / serta
' (@tk01Hubung): "observasi, wawancara dan dokumentasi". In one sentence: a lower-case word glued
' to ",", then 1-3 lower-case words (X) joined by spaces, then the conjunction, then a lower-case
' word. Skipped (a miss is better than a false positive): a capital anywhere in those words (official
' names); a tab; a list inside brackets that hold a year (a citation); a comma that closes an opening
' phrase or clause: the segment before it (from the previous comma or the sentence start) begins
' with a word of @tk01Pembuka or @tk03Awal ("Selain itu, guru dan siswa"). A word or two-word phrase
' of @tk01Henti (kemudian, untuk, seperti, yang, antara lain, a conjunction, ...) RESETS the start of
' the list: items count only after it. So one in X, or as the word before the comma, leaves fewer
' than three items ("Data dikumpulkan, kemudian diolah dan dianalisis"), while one before the first
' item does not matter ("seperti A, B dan C"). The finding is the last word of X; fix: word plus ",".
Private Sub Native_TK01(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, c As Long, conj As Object, stopW As Object, ex As Object, found As Boolean
    For i = 0 To n - 1
        If toks(i).k = EK_P Then
            If toks(i).t = "," Then
                found = True
                Exit For
            End If
        End If
    Next i
    If Not found Then Exit Sub
    Set conj = EydList("@tk01Hubung")
    Set stopW = EydList("@tk01Henti")
    For c = i + 4 To n - 3
        If toks(c).k = EK_W Then
            If conj.Exists(toks(c).lo) Then
                If Tk01List(toks, n, c, stopW) Then
                    Set ex = NatEx()
                    ex("1") = RawTokens(c - 2, c - 1)
                    NativeFinding c - 2, c - 1, "{1},", , , ex
                End If
            End If
        End If
    Next c
End Sub

' True when the conjunction at token c ends a list as Native_TK01 describes.
Private Function Tk01List(ByRef toks() As EydTok, ByVal n As Long, ByVal c As Long, ByVal stopW As Object) As Boolean
    Dim k As Long, words As Long, cm As Long, j As Long, opener As Boolean, sg As Long
    If Not IsGap(toks(c + 1)) Or Not IsGap(toks(c - 1)) Then Exit Function
    If Not LowerWord(toks(c + 2)) Then Exit Function
    k = c - 2
    Do
        If Not LowerWord(toks(k)) Then Exit Function
        If IsStopAt(toks, n, k, stopW) Then Exit Function      ' the list restarts after it: < 3 items
        words = words + 1
        If k < 3 Then Exit Function
        If Not IsGap(toks(k - 1)) Then Exit Function
        If toks(k - 2).k = EK_P Then
            If toks(k - 2).t <> "," Then Exit Function
            cm = k - 2
            Exit Do
        End If
        If words = 3 Then Exit Function
        k = k - 2
    Loop
    If Not LowerWord(toks(cm - 1)) Then Exit Function
    If toks(cm - 1).s + toks(cm - 1).n <> toks(cm).s Then Exit Function
    If IsStopAt(toks, n, cm - 1, stopW) Then Exit Function
    If InYearBracket(toks, n, c) Then Exit Function
    ' the segment that ends at this comma starts after an earlier comma or at the sentence start; when
    ' its first word opens a phrase or clause (Selain itu, ...; Pada tahun 2020, di kota itu, ...)
    ' the comma closes that phrase, not a list item
    sg = -1
    For j = cm - 1 To 0 Step -1
        Select Case toks(j).k
        Case EK_X, EK_U
            Exit Function                               ' unknown context
        Case EK_P
            If toks(j).t = "," Then Exit For            ' an earlier comma: the segment starts after it
        Case EK_W
            sg = j
            If IsSentenceStart(toks, j) Then Exit For
        End Select
    Next j
    If sg >= 0 Then
        opener = EydList("@tk01Pembuka").Exists(toks(sg).lo) Or EydList("@tk03Awal").Exists(toks(sg).lo)
    End If
    Tk01List = Not opener
End Function

' Word k is a @tk01Henti word, or starts a two-word @tk01Henti phrase with the next word.
Private Function IsStopAt(ByRef toks() As EydTok, ByVal n As Long, ByVal k As Long, ByVal stopW As Object) As Boolean
    If stopW.Exists(toks(k).lo) Then
        IsStopAt = True
    ElseIf k + 2 < n Then
        If IsGap(toks(k + 1)) And toks(k + 2).k = EK_W Then
            IsStopAt = stopW.Exists(toks(k).lo & " " & toks(k + 2).lo)
        End If
    End If
End Function

' Token c sits inside a bracket that holds a 4-digit year 1900-2099 (a citation such as
' "(Putri, 2019, dan Dewi, 2020)").
Private Function InYearBracket(ByRef toks() As EydTok, ByVal n As Long, ByVal c As Long) As Boolean
    Dim j As Long, depth As Long, ob As Long, t As String
    ob = -1
    For j = c - 1 To 0 Step -1
        If toks(j).k = EK_P Then
            If toks(j).t = ")" Then depth = depth + 1
            If toks(j).t = "(" Then
                If depth = 0 Then
                    ob = j
                    Exit For
                End If
                depth = depth - 1
            End If
        End If
    Next j
    If ob < 0 Then Exit Function
    For j = ob + 1 To n - 1
        If toks(j).k = EK_P Then
            If toks(j).t = ")" Then Exit For
        ElseIf toks(j).k = EK_N Then
            t = toks(j).t
            If Len(t) = 4 And (t Like "19##" Or t Like "20##") Then
                InYearBracket = True
                Exit Function
            End If
        End If
    Next j
End Function

' TK-02 (I1, panel ruling): a comma before tetapi / sedangkan / melainkan inside a sentence.
' - Not at a sentence start (TK-02b), not after "," ";" ":" "(" or a dash (the token before the word
'   must be a word and one space), not after a word of @tk02Kecuali (akan tetapi).
' - melainkan (@tk02Koreksi): a finding only after a negation of @tk02Negasi (bukan, tidak, ...)
'   earlier in the sentence, always B; none in the "kecuali" sense (@tk02Eksklusif earlier: tiada,
'   tidak ada, seorang pun, ...: "Tiada Tuhan melainkan Allah").
' - tetapi / sedangkan (@tk02Setara): none inside tidak hanya / bukan hanya ... tetapi
'   (@tk02Korelatif); none when either side has fewer than 2 words (a phrase: "murah tetapi bagus").
'   A only with >= 3 words on both sides in the sentence and no @tk02Lanjut word (juga) right after;
'   otherwise B.
' Fix: "<word>, <conjunction>".
Private Sub Native_TK02(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim c As Long, setara As Object, koreksi As Object, ex As Object, cat As String
    Set setara = EydList("@tk02Setara")
    Set koreksi = EydList("@tk02Koreksi")
    For c = 2 To n - 1
        If toks(c).k = EK_W Then
            If setara.Exists(toks(c).lo) Or koreksi.Exists(toks(c).lo) Then
                cat = Tk02Category(toks, n, c, koreksi.Exists(toks(c).lo))
                If Len(cat) > 0 Then
                    Set ex = NatEx()
                    ex("1") = RawTokens(c - 2, c - 1)
                    ex("3") = RawTokens(c, c + 1)
                    NativeFinding c - 2, c + 1, "{1}, {3}", cat, , ex
                End If
            End If
        End If
    Next c
End Sub

' "A", "B", or "" (no finding) for the conjunction at token c.
Private Function Tk02Category(ByRef toks() As EydTok, ByVal n As Long, ByVal c As Long, _
                              ByVal isKoreksi As Boolean) As String
    Dim j As Long, L As Long, R As Long, sentStart As Long, nx As Long
    If IsSentenceStart(toks, c) Then Exit Function
    If Not IsGap(toks(c - 1)) Or toks(c - 2).k <> EK_W Then Exit Function
    If EydList("@tk02Kecuali").Exists(toks(c - 2).lo) Then Exit Function
    sentStart = c - 2
    For j = c - 2 To 0 Step -1
        Select Case toks(j).k
        Case EK_X, EK_U
            Exit Function
        Case EK_W, EK_N
            L = L + 1
            sentStart = j
            If IsSentenceStart(toks, j) Then Exit For
        Case Else
            If IsSentenceStart(toks, j) Then Exit For
        End Select
    Next j
    If isKoreksi Then
        If WordsHave(toks, sentStart, c, EydList("@tk02Eksklusif")) Then Exit Function
        If WordsHave(toks, sentStart, c, EydList("@tk02Negasi")) Then Tk02Category = "B"
        Exit Function
    End If
    If WordsHave(toks, sentStart, c, EydList("@tk02Korelatif")) Then Exit Function
    nx = -1
    For j = c + 1 To n - 1
        If toks(j).k = EK_W Or toks(j).k = EK_N Then
            If IsSentenceStart(toks, j) Then Exit For
            If nx < 0 Then nx = j
            R = R + 1
        ElseIf toks(j).k = EK_P Then
            If IsSentenceStart(toks, j) Then Exit For
        End If
    Next j
    If L < 2 Or R < 2 Then Exit Function
    Tk02Category = "B"
    If L >= 3 And R >= 3 Then
        Tk02Category = "A"
        If nx = c + 2 Then
            If EydList("@tk02Lanjut").Exists(toks(nx).lo) Then Tk02Category = "B"
        End If
    End If
End Function

' A word in tokens [a, b) is in lst, or two words joined by one space form a key of lst.
Private Function WordsHave(ByRef toks() As EydTok, ByVal a As Long, ByVal b As Long, ByVal lst As Object) As Boolean
    Dim j As Long
    For j = a To b - 1
        If toks(j).k = EK_W Then
            If lst.Exists(toks(j).lo) Then
                WordsHave = True
                Exit Function
            End If
            If j + 2 < b Then
                If IsGap(toks(j + 1)) And toks(j + 2).k = EK_W Then
                    If lst.Exists(toks(j).lo & " " & toks(j + 2).lo) Then
                        WordsHave = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next j
End Function

' TK-03 (B): a sentence that begins with a word of @tk03Awal (jika, karena, setelah, ...) and has
' at least TK03_MIN_WORDS words but no "," ";" or ":" before its end: the clause in front needs a
' comma. Not when the next word is in @tk03Lanjut (Setelah itu, Karena itu, Meskipun demikian) or the
' sentence meets a placeholder or URL. Message only: where the comma goes needs a reader.
Private Sub Native_TK03(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, lead As Object
    Set lead = EydList("@tk03Awal")
    If lead.Count = 0 Then Exit Sub
    For i = 0 To n - 1
        If toks(i).k = EK_W Then
            If lead.Exists(toks(i).lo) Then
                If IsSentenceStart(toks, i) Then
                    If Tk03Clause(toks, n, i) Then NativeFinding i, i + 1, ""
                End If
            End If
        End If
    Next i
End Sub

Private Function Tk03Clause(ByRef toks() As EydTok, ByVal n As Long, ByVal i As Long) As Boolean
    Dim j As Long, words As Long
    If i + 2 >= n Then Exit Function
    If toks(i + 1).k <> EK_S Or toks(i + 2).k <> EK_W Then Exit Function
    If EydList("@tk03Lanjut").Exists(toks(i + 2).lo) Then Exit Function
    words = 1
    For j = i + 1 To n - 1
        Select Case toks(j).k
        Case EK_W, EK_N
            If IsSentenceStart(toks, j) Then Exit For
            words = words + 1
        Case EK_P
            If InStr(",;:", toks(j).t) > 0 Then Exit Function
        Case EK_X, EK_U
            Exit Function
        End Select
    Next j
    Tk03Clause = (words >= TK03_MIN_WORDS)
End Function

' TD-03 (B, Q6): a space right after a word and before ":" ("Tujuan : menguji"). Message only, no
' fix. One plain space (not a tab; a run of spaces is SP-04's and a tab is alignment). Skipped:
' - a formula or hypothesis legend: the paragraph's first token run is at most 3 letters, digits
'   or sub/superscripts (Ho, H1, Y, X1, X2) and is followed by spaces and ":";
' - a short paragraph (at most TD03_SHORT_WORDS words) inside an open Keterangan / dengan block of
'   the scan state (ctx("scan"); not in a heading);
' - in a paragraph that itself begins with a word of @td03Pembuka, every colon but the one right
'   after that word ("Keterangan :" is reported, "dengan Y : nilai" is legend).
Private Sub Native_TD03(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, first As Long, words As Long, onlyFirst As Boolean, hit As Boolean
    For i = 2 To n - 1
        If toks(i).k = EK_P Then
            If toks(i).t = ":" And toks(i - 1).k = EK_S And toks(i - 2).k = EK_W Then
                hit = True
                Exit For
            End If
        End If
    Next i
    If Not hit Then Exit Sub
    first = -1
    For i = 0 To n - 1
        If toks(i).k <> EK_S Then
            If first < 0 Then first = i
            If toks(i).k = EK_W Or toks(i).k = EK_N Then words = words + 1
        End If
    Next i
    If mTd03Block And words <= TD03_SHORT_WORDS Then
        If ctx.Exists("zone") Then
            If CStr(ctx("zone")) <> "judul" Then Exit Sub
        Else
            Exit Sub
        End If
    End If
    If LegendHead(toks, n, first) Then Exit Sub
    If toks(first).k = EK_W Then onlyFirst = EydList("@td03Pembuka").Exists(toks(first).lo)
    For i = first + 2 To n - 1
        If toks(i).k = EK_P Then
            If toks(i).t = ":" And toks(i - 2).k = EK_W And toks(i - 1).k = EK_S Then
                If toks(i - 1).n = 1 And (toks(i - 1).f And EF_TAB) = 0 Then
                    If Not onlyFirst Or i - 2 = first Then NativeFinding i - 1, i + 1, ""
                End If
            End If
        End If
    Next i
End Sub

' True when tokens from first up to the first space token are at most 3 chars of letters, digits or
' sub/superscripts, and that space is followed by ":".
Private Function LegendHead(ByRef toks() As EydTok, ByVal n As Long, ByVal first As Long) As Boolean
    Dim j As Long, L As Long, c As Long
    If first < 0 Then Exit Function
    j = first
    Do While j < n
        If toks(j).k = EK_S Then Exit Do
        Select Case toks(j).k
        Case EK_W
            If InStr(toks(j).t, "-") > 0 Or InStr(toks(j).t, "'") > 0 Then Exit Function
            If (toks(j).f And EF_ABBR) <> 0 Then Exit Function
        Case EK_N
            If Not toks(j).t Like "#*" Or InStr(toks(j).t, ",") > 0 Or InStr(toks(j).t, ".") > 0 Then Exit Function
        Case EK_P
            c = AscW(toks(j).t)
            If Not ((c >= &H2070 And c <= &H209C) Or c = &HB2 Or c = &HB3 Or c = &HB9) Then Exit Function
        Case Else
            Exit Function
        End Select
        L = L + toks(j).n
        If L > 3 Then Exit Function
        j = j + 1
    Loop
    If j = first Or j + 1 >= n Then Exit Function
    If toks(j + 1).k <> EK_P Then Exit Function
    LegendHead = (toks(j + 1).t = ":")
End Function

' KT-01 (B, lexical): "di" + one plain space + a lower-case verb form is one word (di analisis ->
' dianalisis). The verb form X (letters a-z only) is either in @kt01Dasar (bare verb stems), or ends in
' "kan" / "i", has 5+ letters and its stem (X minus the suffix) is KnownWord. Never when X is in
' @kt01Bukan (nouns that look like verbs: kursi, psikologi), ends in a @kt01Akhiran suffix (-logi,
' -grafi, -asi, ...), has a stem under 3 letters, is in @kata-depan (tertutup or terbuka), or
' ends in "kan" while X minus "an" is itself known (pertunjukan = pertunjuk + an, a noun).
Private Sub Native_KT01(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, ex As Object
    For i = 0 To n - 3
        If toks(i).k = EK_W And toks(i).n = 2 Then
            If toks(i).t = "di" And toks(i + 1).k = EK_S And toks(i + 2).k = EK_W Then
                If toks(i + 1).n = 1 And (toks(i + 1).f And (EF_TAB Or EF_NBSP)) = 0 Then
                    If Kt01Verb(toks(i + 2)) Then
                        Set ex = NatEx()
                        ex("1") = RawTokens(i + 2, i + 3)
                        NativeFinding i, i + 3, "di{1}", , , ex
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Function Kt01Verb(ByRef tk As EydTok) As Boolean
    Dim x As String, L As Long, i As Long, c As Long, stem As String, isKan As Boolean, sfx As Variant
    x = tk.t
    If x <> tk.lo Then Exit Function
    L = Len(x)
    If L < 3 Then Exit Function
    For i = 1 To L
        c = AscW(Mid$(x, i, 1))
        If c < 97 Or c > 122 Then Exit Function
    Next i
    If EydList("@kt01Dasar").Exists(x) Then
        Kt01Verb = True
        Exit Function
    End If
    If L < 5 Then Exit Function
    If Right$(x, 3) = "kan" Then
        isKan = True
        stem = Left$(x, L - 3)
    ElseIf Right$(x, 1) = "i" Then
        stem = Left$(x, L - 1)
    Else
        Exit Function
    End If
    If Len(stem) < 3 Then Exit Function
    If EydList("@kt01Bukan").Exists(x) Then Exit Function
    For Each sfx In EydList("@kt01Akhiran").Keys
        If Len(x) > Len(sfx) Then
            If Right$(x, Len(sfx)) = sfx Then Exit Function
        End If
    Next sfx
    If EydList("@kdTempat").Exists(x) Then Exit Function
    If EydList("@kata-depan:kata?jenis=terbuka").Exists(x) Then Exit Function
    If isKan Then
        If KnownWord(Left$(x, L - 2)) Then Exit Function
    End If
    Kt01Verb = KnownWord(stem)
End Function

' KT-06 (A): a reduplication written with the digit 2 ("anak2" -> "anak-anak"). A word token that
' ends in a lower-case letter and "2", is at least 4 characters long (so not units such as cm2, mm2),
' has no capital (not Ibu2, not CO2) and whose stem (the letters before the 2, 3 or more of them,
' a-z only) is KnownWord. Without the lexicon nothing is known, so nothing is reported.
Private Sub Native_KT06(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, j As Long, c As Long, x As String, stem As String, ok As Boolean, ex As Object
    For i = 0 To n - 1
        If toks(i).k = EK_W Then
            If (toks(i).f And EF_DIGIT) <> 0 And (toks(i).f And (EF_UPPER1 Or EF_ALLCAPS)) = 0 Then
                x = toks(i).t
                If Len(x) >= 4 And x = toks(i).lo And Right$(x, 1) = "2" Then
                    stem = Left$(x, Len(x) - 1)
                    ok = True
                    For j = 1 To Len(stem)
                        c = AscW(Mid$(stem, j, 1))
                        If c < 97 Or c > 122 Then ok = False: Exit For
                    Next j
                    If ok Then
                        If KnownWord(stem) Then
                            Set ex = NatEx()
                            ex("stem") = stem
                            NativeFinding i, i + 1, "{stem}-{stem}", , , ex
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Sub

' AB-01 (B, P9): a single cardinal in prose that one word can write is written in letters
' ("terdapat 3 kelas" -> "tiga kelas"). The number token is plain digits and a key of @bilangan
' (entries "<digits> <word>": 1-9, 10, 11, 100, 1000); then one space (no tab) and a lower-case word
' of 2+ letters that is not a unit (@satuan), a day or month (@hari-bulan: a date), a time unit or
' large-number word (@angkaSesudah: hari, bulan, tahun, ribu, juta, ...), a dotted abbreviation or
' a word with digits. Skipped (catalogue Kecuali; a miss is better than a false
' positive):
' - the previous word is a number label (@angkaNomor: bab, halaman, tabel, ke, pukul, ...), also with
'   a dot (No. 3, hlm. 5);
' - the previous non-space token is Rp, $, an operator (= < > + - / * ^, times, plus-minus, minus, en
'   dash, <=, >=), a statistics symbol (@angkaStatistik: n, p, r, ...), a placeholder or a URL;
' - the number sits inside ( ) or [ ] that also hold a 4-digit number or a placeholder (a citation);
' - the sentence holds another number token (a series or list; x/u tokens are stepped over);
' - the number starts the sentence (AB-04 owns it);
' - the number is glued to the token before it, except an opening bracket or quote (Ca(OH)2, .5).
' Fix: the number word.
Private Sub Native_AB01(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, i0 As Long, words As Object
    i0 = -1
    For i = 0 To n - 3
        If toks(i).k = EK_N Then
            i0 = i
            Exit For
        End If
    Next i
    If i0 < 0 Then Exit Sub
    Set words = Ab01Words()
    For i = i0 To n - 3
        If toks(i).k = EK_N Then
            If words.Exists(toks(i).t) Then
                If Ab01Single(toks, n, i) Then NativeFinding i, i + 1, CStr(words(toks(i).t))
            End If
        End If
    Next i
End Sub

' digits -> number word from the entries of @bilangan ("3 tiga"); rebuilt after a data reload.
Private Function Ab01Words() As Object
    Dim src As Object, k As Variant, sp As Long
    Set src = EydList("@bilangan")
    If mAb01Map Is Nothing Or Not (src Is mAb01Src) Then
        Set mAb01Map = NewDict()
        For Each k In src.Keys
            sp = InStr(CStr(k), " ")
            If sp > 1 Then mAb01Map(Left$(CStr(k), sp - 1)) = Mid$(CStr(k), sp + 1)
        Next k
        Set mAb01Src = src
    End If
    Set Ab01Words = mAb01Map
End Function

' True when number token i (i + 2 < n) is a single cardinal that AB-01 reports.
Private Function Ab01Single(ByRef toks() As EydTok, ByVal n As Long, ByVal i As Long) As Boolean
    Dim w As Long, pv As Long, lo As String
    If Not IsGap(toks(i + 1)) Then Exit Function
    w = i + 2
    If Not LowerWord(toks(w)) Then Exit Function
    If (toks(w).f And (EF_ABBR Or EF_DIGIT)) <> 0 Or toks(w).n < 2 Then Exit Function
    lo = toks(w).lo
    If EydList("@satuan").Exists(lo) Then Exit Function
    If EydList("@hari-bulan").Exists(lo) Then Exit Function
    If EydList("@angkaSesudah").Exists(lo) Then Exit Function      ' time, ribu/juta (EYD V butir 3)
    If IsSentenceStart(toks, i) Then Exit Function                ' AB-04 owns it
    If i > 0 Then                                                  ' glued: Ca(OH)2, .5, x2
        If toks(i - 1).k <> EK_S Then
            If toks(i - 1).k <> EK_P Then Exit Function
            If InStr("([""'", toks(i - 1).t) = 0 Then Exit Function
        End If
    End If
    pv = PrevSolid(toks, i)
    If pv >= 0 Then
        Select Case toks(pv).k
        Case EK_X, EK_U
            Exit Function
        Case EK_W
            If toks(pv).lo = "rp" Then Exit Function
            If EydList("@angkaStatistik").Exists(toks(pv).lo) Then Exit Function
        Case EK_P
            If InStr("$=<>+-/*^", toks(pv).t) > 0 Then Exit Function
            Select Case AscW(toks(pv).t)
            Case &HD7, &HB1, &H2212, &H2013, &H2264, &H2265
                Exit Function
            End Select
        End Select
        If LabelBefore(toks, pv, EydList("@angkaNomor")) Then Exit Function
    End If
    If InCitationBracket(toks, n, i) Then Exit Function
    If OtherNumberInSentence(toks, n, i) Then Exit Function
    Ab01Single = True
End Function

' Token pv (the one before a number) is a word of lst, or a "." glued to such a word (No. 3).
Private Function LabelBefore(ByRef toks() As EydTok, ByVal pv As Long, ByVal lst As Object) As Boolean
    If toks(pv).k = EK_W Then
        LabelBefore = lst.Exists(toks(pv).lo)
    ElseIf toks(pv).k = EK_P And pv > 0 Then
        If toks(pv).t = "." And toks(pv - 1).k = EK_W Then
            If toks(pv - 1).s + toks(pv - 1).n = toks(pv).s Then LabelBefore = lst.Exists(toks(pv - 1).lo)
        End If
    End If
End Function

' Token i sits inside ( ) or [ ] that also hold a 4-digit number or a placeholder (a citation such
' as "(Wijaya, 2020, 5 hlm.)"). An unclosed bracket counts up to the paragraph end. The 4-digit
' branch is mostly a backstop: a year in the same bracket is normally in the same sentence, so
' OtherNumberInSentence already vetoes; the placeholder branch is the one that decides alone.
Private Function InCitationBracket(ByRef toks() As EydTok, ByVal n As Long, ByVal i As Long) As Boolean
    Dim j As Long, depth As Long, ob As Long, hit As Boolean
    ob = -1
    For j = i - 1 To 0 Step -1
        Select Case toks(j).k
        Case EK_X
            hit = True
        Case EK_N
            If toks(j).t Like "####" Then hit = True
        Case EK_P
            If toks(j).t = ")" Or toks(j).t = "]" Then
                depth = depth + 1
            ElseIf toks(j).t = "(" Or toks(j).t = "[" Then
                If depth = 0 Then
                    ob = j
                    Exit For
                End If
                depth = depth - 1
            End If
        End Select
    Next j
    If ob < 0 Then Exit Function
    If hit Then
        InCitationBracket = True
        Exit Function
    End If
    depth = 0
    For j = i + 1 To n - 1
        Select Case toks(j).k
        Case EK_X
            InCitationBracket = True
            Exit Function
        Case EK_N
            If toks(j).t Like "####" Then
                InCitationBracket = True
                Exit Function
            End If
        Case EK_P
            If toks(j).t = "(" Or toks(j).t = "[" Then
                depth = depth + 1
            ElseIf toks(j).t = ")" Or toks(j).t = "]" Then
                If depth = 0 Then Exit Function
                depth = depth - 1
            End If
        End Select
    Next j
End Function

' The sentence of token i holds another number token. The walk stops only at a sentence boundary;
' an x/u token (a citation field, an equation, a URL) is not a number and is stepped over, so
' "3 kelompok <field> dan ... 12 kelompok" is still a series.
Private Function OtherNumberInSentence(ByRef toks() As EydTok, ByVal n As Long, ByVal i As Long) As Boolean
    Dim j As Long
    For j = i - 1 To 0 Step -1
        Select Case toks(j).k
        Case EK_N
            OtherNumberInSentence = True
            Exit Function
        Case EK_S, EK_X, EK_U
        Case Else
            If IsSentenceStart(toks, j) Then Exit For
        End Select
    Next j
    For j = i + 1 To n - 1
        Select Case toks(j).k
        Case EK_S, EK_X, EK_U
        Case Else
            If IsSentenceStart(toks, j) Then Exit For
            If toks(j).k = EK_N Then
                OtherNumberInSentence = True
                Exit Function
            End If
        End Select
    Next j
End Function

' AB-04 (B): a sentence starts with a number token ("25 siswa menjawab" -> "Sebanyak 25 siswa").
' Skipped: a number with a dot (a typed section number 1.1, F29); the next non-space token is "." or
' ")" (typed numbering 1. / 1)), a placeholder or URL, a word glued to the number (1990an, AB-08),
' or missing; a number glued to the token before it or after "Rp." (Ab04Opens). A year (19xx, 20xx)
' gets the message "tahun" only: "Sebanyak 2020" would be wrong.
Private Sub Native_AB04(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, j As Long, t As String, ok As Boolean, ex As Object
    For i = 0 To n - 1
        If toks(i).k = EK_N Then
            t = toks(i).t
            If InStr(t, ".") = 0 Then
                If IsSentenceStart(toks, i) Then
                    j = NextSolid(toks, n, i)
                    ok = (j >= 0)
                    If ok And i > 0 Then ok = Ab04Opens(toks, i)
                    If ok Then
                        Select Case toks(j).k
                        Case EK_X, EK_U
                            ok = False
                        Case EK_P
                            ok = (toks(j).t <> "." And toks(j).t <> ")")
                        Case EK_W
                            ok = (j > i + 1)                ' 1990an: AB-08's
                        End Select
                    End If
                    If ok Then
                        If t Like "19##" Or t Like "20##" Then
                            NativeFinding i, i + 1, "", , "tahun"
                        Else
                            Set ex = NatEx()
                            ex("1") = RawTokens(i, i + 1)
                            NativeFinding i, i + 1, "Sebanyak {1}", , , ex
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Sub

' AB-04: number token i (i > 0) that IsSentenceStart calls a sentence start really opens one: it is
' not glued to the token before (Rp5.000, .5) and the "." before it does not follow a unit or
' currency word (Rp. 500, RP. 5, kg.).
Private Function Ab04Opens(ByRef toks() As EydTok, ByVal i As Long) As Boolean
    Dim pv As Long
    If toks(i - 1).k <> EK_S Then Exit Function
    pv = PrevSolid(toks, i)
    If pv >= 1 Then
        If toks(pv).k = EK_P And toks(pv).t = "." And toks(pv - 1).k = EK_W Then
            If toks(pv - 1).s + toks(pv - 1).n = toks(pv).s Then
                If EydList("@satuan").Exists(toks(pv - 1).lo) Then Exit Function
            End If
        End If
    End If
    Ab04Opens = True
End Function

' AB-11 (B, message only, F5): a decimal written with a point ("rata-rata 3.45"). The number token
' has no comma or colon, exactly one "." and 1-2 digits after it (3 digits is a thousands separator:
' 13.000). Skipped: a dotted series (1.2.3, or a "." glued before the token, or "." + digits glued
' after it), the paragraph's first token (a section number), a labelled number (Ab11Labelled: Rp, $,
' a placeholder or URL, a label word such as tabel, versi, pukul, a product name such as SPSS 25.0,
' or a continued labelled series such as Tabel 4.1 dan 4.2) and a time zone word after it
' (@ab11Sesudah: WIB).
Private Sub Native_AB11(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, t As String, d As Long, first As Long
    first = NextSolid(toks, n, -1)
    If first < 0 Then Exit Sub
    For i = first + 1 To n - 1
        If toks(i).k = EK_N Then
            t = toks(i).t
            d = InStr(t, ".")
            If d > 1 And InStr(t, ",") = 0 And InStr(t, ":") = 0 Then
                If InStr(d + 1, t, ".") = 0 And Len(t) - d >= 1 And Len(t) - d <= 2 Then
                    If Ab11Decimal(toks, n, i) Then NativeFinding i, i + 1, ""
                End If
            End If
        End If
    Next i
End Sub

Private Function Ab11Decimal(ByRef toks() As EydTok, ByVal n As Long, ByVal i As Long) As Boolean
    Dim nx As Long
    If toks(i - 1).k = EK_P Then
        If toks(i - 1).t = "." And toks(i - 1).s + 1 = toks(i).s Then Exit Function
    End If
    If i + 2 < n Then
        If toks(i + 1).k = EK_P And toks(i + 2).k = EK_N Then
            If toks(i + 1).t = "." And toks(i + 1).s = toks(i).s + toks(i).n _
               And toks(i + 2).s = toks(i + 1).s + 1 Then Exit Function
        End If
    End If
    If Ab11Labelled(toks, i) Then Exit Function
    nx = NextSolid(toks, n, i)
    If nx >= 0 Then
        If toks(nx).k = EK_W Then
            If EydList("@ab11Sesudah").Exists(toks(nx).lo) Then Exit Function
        End If
    End If
    Ab11Decimal = True
End Function

' AB-11: what stands before number token i marks it as a number that is not a decimal:
' - Rp, $, a placeholder or URL;
' - a label word (@ab11Nomor, also with a dot: hlm. 1.30);
' - a product name: a word in capitals (SPSS), with a digit (Python3), or with a capital in the middle
'   of a sentence (SmartPLS 3.0, Lisrel 8.80);
' - a continued series: going back over spaces, ",", "-", en dash and @ab11Sambung words (dan, atau,
'   sampai, hingga) only, the nearest token is a dotted number that is itself labelled
'   (Tabel 4.1 dan 4.2, Gambar 2.1 sampai 2.3).
Private Function Ab11Labelled(ByRef toks() As EydTok, ByVal i As Long) As Boolean
    Dim pv As Long, j As Long, sambung As Object
    pv = PrevSolid(toks, i)
    If pv < 0 Then Exit Function
    Ab11Labelled = True
    Select Case toks(pv).k
    Case EK_X, EK_U
        Exit Function
    Case EK_W
        If toks(pv).lo = "rp" Then Exit Function
        If (toks(pv).f And (EF_ALLCAPS Or EF_DIGIT)) <> 0 Then Exit Function
        If toks(pv).t <> toks(pv).lo Then
            If Not IsSentenceStart(toks, pv) Then Exit Function
        End If
    Case EK_P
        If toks(pv).t = "$" Then Exit Function
    End Select
    If LabelBefore(toks, pv, EydList("@ab11Nomor")) Then Exit Function
    Ab11Labelled = False
    Set sambung = EydList("@ab11Sambung")
    For j = i - 1 To 0 Step -1
        Select Case toks(j).k
        Case EK_S
        Case EK_P
            If toks(j).t <> "," And toks(j).t <> "-" And AscW(toks(j).t) <> &H2013 Then Exit Function
        Case EK_W
            If Not sambung.Exists(toks(j).lo) Then Exit Function
        Case EK_N
            If InStr(toks(j).t, ".") > 0 Then Ab11Labelled = Ab11Labelled(toks, j)
            Exit Function
        Case Else
            Exit Function
        End Select
    Next j
End Function

' ---------- lexical rules (Task 19) ----------

' A lower-case word that is in the English list (en_US.txt) and is not Indonesian (KnownWord). HM-03 and
' the document language detection (Task 22) both use this one predicate.
Public Function IsEnglishToken(ByVal lower As String) As Boolean
    If Len(lower) = 0 Then Exit Function
    If Not EydEnglish().Exists(lower) Then Exit Function
    IsEnglishToken = Not KnownWord(lower)
End Function

' The rule indexes of LX-A, LX-B and LX-R in the loaded rules.json (0 = absent).
Private Sub LxRules()
    Dim r As Long
    If mLxFor Is mFor Then Exit Sub
    mLxA = 0: mLxB = 0: mLxR = 0
    For r = 1 To mRN
        Select Case mR(r).id
        Case "LX-A": mLxA = r
        Case "LX-B": mLxB = r
        Case "LX-R": mLxR = r
        End Select
    Next r
    Set mLxFor = mFor
End Sub

' LX-A / LX-B / LX-R. One pass serves the three rules: it runs when mNatRule is the first of them that is
' on in this zone. Single words are looked up in baku (lower text); a phrase row (tidak_baku with a space)
' matches only consecutive word tokens joined by exactly one plain space, the longest phrase wins. Rule:
' jenis=ragam gives LX-R (category B); kategori A with kbbi=ya gives LX-A; everything else LX-B, with the
' tanpaKbbi message when kbbi is empty (F30). The suggestion copies the case of the token (Analisa ->
' Analisis, ANALISA -> ANALISIS); a capitalised token that is not at a sentence start is a name and is
' skipped, unless the row itself is capitalised (Nopember, Ramadhan, Al Qur'an), which keeps the data's
' form. Writes ctx("words") and ctx("ragam") (word tokens that hit a ragam row) before the filters run,
' whatever the category or defaultOff of LX-R.
Private Sub Native_LX(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim d As Object, baku As Object, phr As Object, i As Long, e As Long, words As Long, rag As Long
    Dim lead As Long, row As Object
    LxRules
    If mLxA > 0 Then
        If mOn(mLxA) Then lead = mLxA
    End If
    If lead = 0 And mLxB > 0 Then
        If mOn(mLxB) Then lead = mLxB
    End If
    If lead = 0 And mLxR > 0 Then
        If mOn(mLxR) Then lead = mLxR
    End If
    If lead <> mNatRule Then Exit Sub
    Set d = EydData()
    Set baku = d("baku")
    Set phr = d("bakuPhrases")
    For i = 0 To n - 1
        If toks(i).k = EK_W Then words = words + 1
    Next i
    i = 0
    Do While i < n
        e = i + 1
        If toks(i).k = EK_W Then
            Set row = Nothing
            If phr.Exists(toks(i).lo) Then
                e = LxPhrase(toks, n, i, phr(toks(i).lo), row)
                If e = 0 Then e = i + 1
            End If
            If row Is Nothing Then
                If baku.Exists(toks(i).lo) Then Set row = baku(toks(i).lo)
            End If
            If Not row Is Nothing Then
                If LxEmit(toks, i, e, row) Then rag = rag + LxWords(toks, i, e)
            End If
        End If
        i = e
    Loop
    If Not ctx Is Nothing Then
        ctx("words") = words
        ctx("ragam") = rag
    End If
End Sub

' Longest phrase of rows (first word = token i) that matches from token i; returns the token after it
' (0 = none) and the row in hit.
Private Function LxPhrase(ByRef toks() As EydTok, ByVal n As Long, ByVal i As Long, ByVal rows As Collection, _
                          ByRef hit As Object) As Long
    Dim row As Object, kw() As String, w As Long, j As Long, ok As Boolean, nw As Long, best As Long
    For Each row In rows
        kw = Split(LCase$(Trim$(CStr(row("tidak_baku")))), " ")
        nw = UBound(kw) + 1
        If nw > best Then
            ok = True
            j = i
            For w = 0 To UBound(kw)
                If w > 0 Then
                    If j >= n Then ok = False: Exit For
                    If toks(j).k <> EK_S Or toks(j).n <> 1 Or (toks(j).f And EF_TAB) <> 0 Then ok = False: Exit For
                    j = j + 1
                End If
                If j >= n Then ok = False: Exit For
                If toks(j).k <> EK_W Or toks(j).lo <> kw(w) Then ok = False: Exit For
                j = j + 1
            Next w
            If ok Then
                best = nw
                LxPhrase = j
                Set hit = row
            End If
        End If
    Next row
End Function

Private Function LxWords(ByRef toks() As EydTok, ByVal t0 As Long, ByVal t1 As Long) As Long
    Dim j As Long
    For j = t0 To t1 - 1
        If toks(j).k = EK_W Then LxWords = LxWords + 1
    Next j
End Function

' A capitalised baku row hit by a capitalised token is a proper name (a person, an institute, a citation)
' when a neighbouring word is capitalised, or when a year follows it (", 2019" or "(2019") or it sits in
' parentheses that hold a year. "bulan Ramadhan" (lower-case word before) is not a name.
Private Function LxNameLike(ByRef toks() As EydTok, ByVal t0 As Long, ByVal t1 As Long) As Boolean
    Dim j As Long, k As Long, a As Long, b As Long
    j = t0 - 1
    Do While j >= 0
        If toks(j).k <> EK_S Then Exit Do
        j = j - 1
    Loop
    If j >= 0 Then
        If toks(j).k = EK_W And (toks(j).f And (EF_UPPER1 Or EF_ALLCAPS)) <> 0 Then
            ' an ordinary word capitalised only because it starts the sentence ("Bulan Nopember") is no name
            If (toks(j).f And EF_ALLCAPS) = 0 And IsSentenceStart(toks, j) And KnownWord(toks(j).lo) Then
            Else
                LxNameLike = True: Exit Function
            End If
        End If
    End If
    k = t1
    Do While k < mTN
        If toks(k).k <> EK_S Then Exit Do
        k = k + 1
    Loop
    If k < mTN Then
        If toks(k).k = EK_W And (toks(k).f And (EF_UPPER1 Or EF_ALLCAPS)) <> 0 Then LxNameLike = True: Exit Function
        If toks(k).k = EK_P And (toks(k).t = "," Or toks(k).t = "(") Then
            a = k + 1
            Do While a < mTN
                If toks(a).k <> EK_S Then Exit Do
                a = a + 1
            Loop
            If a < mTN Then
                If LxYear(toks(a)) Then LxNameLike = True: Exit Function
            End If
        End If
    End If
    a = -1
    For j = t0 - 1 To 0 Step -1
        If toks(j).k = EK_P Then
            If toks(j).t = ")" Then Exit For
            If toks(j).t = "(" Then a = j: Exit For
        End If
    Next j
    If a >= 0 Then
        For j = t1 To mTN - 1
            If toks(j).k = EK_P Then
                If toks(j).t = "(" Then Exit For
                If toks(j).t = ")" Then b = j: Exit For
            End If
        Next j
        If b > 0 Then
            For j = a + 1 To b - 1
                If LxYear(toks(j)) Then LxNameLike = True: Exit Function
            Next j
        End If
    End If
End Function

Private Function LxYear(ByRef tk As EydTok) As Boolean
    LxYear = (tk.k = EK_N And Len(tk.t) = 4)
End Function

Private Function RowCell(ByVal row As Object, ByVal col As String) As String
    If row.Exists(col) Then RowCell = Trim$(CStr(row(col)))
End Function

' One LX finding over tokens [t0, t1) for baku row `row`. Returns True when the token(s) hit a ragam row
' (counted in ctx("ragam") whether or not LX-R shows).
Private Function LxEmit(ByRef toks() As EydTok, ByVal t0 As Long, ByVal t1 As Long, ByVal row As Object) As Boolean
    Dim tidak As String, bk As String, saran As String, cap As Boolean, cls As Long, j As Long
    Dim rule As Long, cat As String, msg As String, save As Long, ragam As Boolean, kb As Boolean
    tidak = RowCell(row, "tidak_baku")
    bk = RowCell(row, "baku")
    If Len(tidak) = 0 Or Len(bk) = 0 Then Exit Function
    cap = (Left$(tidak, 1) <> LCase$(Left$(tidak, 1)))
    If toks(t0).t = toks(t0).lo Then
        cls = 1
    ElseIf (toks(t0).f And EF_UPPER1) <> 0 Then
        cls = 2
    ElseIf (toks(t0).f And EF_ALLCAPS) <> 0 Then
        cls = 3
    Else
        Exit Function                                   ' mixed case (iPhone, aNalisa): not a plain word
    End If
    If t1 > t0 + 1 And Not cap Then
        For j = t0 + 1 To t1 - 1
            If toks(j).k = EK_W Then
                If toks(j).t <> toks(j).lo Then Exit Function
            End If
        Next j
    End If
    If cls = 2 And Not cap Then
        If Not IsSentenceStart(toks, t0) Then Exit Function     ' a name in mid-sentence
    End If
    If cls = 2 And cap Then
        If LxNameLike(toks, t0, t1) Then Exit Function          ' Rizky Ramadhan, (Ramadhan, 2019)
    End If
    saran = bk
    If cls = 3 Then
        saran = UCase$(bk)
    ElseIf cls = 2 And Not cap Then
        saran = UCase$(Left$(bk, 1)) & Mid$(bk, 2)
    End If
    ragam = (LCase$(RowCell(row, "jenis")) = "ragam")
    kb = (LCase$(RowCell(row, "kbbi")) = "ya")
    If ragam Then
        rule = mLxR: cat = "B"
        LxEmit = True
    ElseIf UCase$(RowCell(row, "kategori")) = "A" And kb Then
        rule = mLxA: cat = "A"
    Else
        rule = mLxB: cat = "B"
        If Not kb Then msg = "tanpaKbbi"
    End If
    If rule = 0 Then Exit Function
    If Not mOn(rule) Then Exit Function
    save = mNatRule
    mNatRule = rule
    NativeFinding t0, t1, saran, cat, msg
    mNatRule = save
End Function

' US-08 (B, contested): Arabic transliteration letters that EYD V does not have (dh dz ts sh) in a word that
' is not Indonesian: replace the pair once (dh->d, dz->z, ts->s, sh->s, each on its own) and report only
' when the result is KnownWord and the word is not. Plain letters a-z, 5 or more of them, lower case (or a
' capital at a sentence start); not an English word. LX outranks it on every word of baku.tsv.
Private Sub Native_US08(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, lo As String, p As Long, up As Boolean, sar As Collection, s As String
    Dim pairs As Variant, reps As Variant, k As Long, dup As Boolean, v As Variant
    pairs = Array("dh", "dz", "ts", "sh")
    reps = Array("d", "z", "s", "s")
    For i = 0 To n - 1
        If toks(i).k = EK_W And Len(toks(i).t) >= 5 Then
            lo = toks(i).lo
            up = False
            If toks(i).t <> lo Then
                If (toks(i).f And EF_UPPER1) <> 0 Then
                    up = IsSentenceStart(toks, i)
                    If Not up Then lo = ""
                Else
                    lo = ""
                End If
            End If
            If Len(lo) > 0 Then
                If Us08Letters(lo) Then
                    Set sar = Nothing
                    For k = 0 To 3
                        p = InStr(lo, pairs(k))
                        If p > 0 Then
                            If sar Is Nothing Then
                                If KnownWord(lo) Then Exit For
                                If EydEnglish().Exists(lo) Then Exit For
                                Set sar = New Collection
                            End If
                            s = Left$(lo, p - 1) & reps(k) & Mid$(lo, p + 2)
                            If Len(s) >= 4 Then
                                If KnownWord(s) Then
                                    If up Then s = UCase$(Left$(s, 1)) & Mid$(s, 2)
                                    dup = False
                                    For Each v In sar
                                        If v = s Then dup = True
                                    Next v
                                    If Not dup Then sar.Add s
                                End If
                            End If
                        End If
                    Next k
                    If Not sar Is Nothing Then
                        If sar.Count > 0 Then NativeFinding i, i + 1, sar
                    End If
                End If
            End If
        End If
    Next i
End Sub

' True when s holds only the letters a-z.
Private Function Us08Letters(ByVal s As String) As Boolean
    Us08Letters = Not (s Like "*[!a-z]*")               ' Task 35: one Like (binary compare: a-z = 97-122)
End Function

' MF-01 (B, F60): meN-/peN- with a stem that melts its first letter (k p t s) but is written unmelted.
' A word of letters a-z (lower case, or a capital at a sentence start) that begins mengk, pengk, memp,
' pemp, ment, pent, mens or pens and then a vowel (so a consonant cluster after the initial - kr kl pr
' pl tr sk sp st sl sw sy - never matches). memper-/pemper- are skipped. Stem = initial letter + rest;
' it needs 5 or more letters and must be KnownWord. Skipped: a word that is itself a lexicon entry
' (menteri, mentega, pentas) and a word that starts with an entry of @mf01Kecuali (mengkaji,
' pengkaji(an), mempunyai, mentari, penting, pensiun, ...). Fix: mengk -> meng, memp -> mem,
' ment -> men, mens -> meny (peN- alike). LX-A comes first in rules.json and wins on the same span.
Private Sub Native_MF01(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, k As Long, lo As String, up As Boolean, rest As String, stem As String, fx As String
    Dim pres As Variant, reps As Variant, inits As Variant, lex As Object, kec As Object, e As Variant, skip As Boolean
    pres = Array("mengk", "pengk", "memp", "pemp", "ment", "pent", "mens", "pens")
    reps = Array("meng", "peng", "mem", "pem", "men", "pen", "meny", "peny")
    inits = Array("k", "k", "p", "p", "t", "t", "s", "s")
    Set lex = EydLexicon()
    If lex.Count = 0 Then Exit Sub
    Set kec = EydList("@mf01Kecuali")
    For i = 0 To n - 1
        If toks(i).k = EK_W And Len(toks(i).t) >= 7 Then
            lo = toks(i).lo
            up = False
            If toks(i).t <> lo Then
                If (toks(i).f And EF_UPPER1) <> 0 Then
                    up = IsSentenceStart(toks, i)
                    If Not up Then lo = ""
                Else
                    lo = ""
                End If
            End If
            If Len(lo) > 0 Then                         ' Task 35: every prefix starts with m or p (cheap test first)
                If Left$(lo, 1) <> "m" And Left$(lo, 1) <> "p" Then lo = ""
            End If
            If Len(lo) > 0 Then
                If Us08Letters(lo) Then
                    For k = 0 To 7
                        If Left$(lo, Len(pres(k))) = pres(k) Then
                            rest = Mid$(lo, Len(pres(k)) + 1)
                            If Len(rest) > 0 Then
                                If InStr("aiueo", Left$(rest, 1)) > 0 Then
                                    stem = inits(k) & rest
                                    skip = (Len(stem) < 5)
                                    If Not skip And (k = 2 Or k = 3) Then skip = (Left$(rest, 2) = "er")
                                    If Not skip Then skip = lex.Exists(lo)
                                    If Not skip Then
                                        For Each e In kec.Keys
                                            If Left$(lo, Len(e)) = e Then skip = True: Exit For
                                        Next e
                                    End If
                                    If Not skip Then
                                        If KnownWord(stem) Then
                                            fx = reps(k) & rest
                                            If up Then fx = UCase$(Left$(fx, 1)) & Mid$(fx, 2)
                                            NativeFinding i, i + 1, fx
                                        End If
                                    End If
                                End If
                            End If
                            Exit For
                        End If
                    Next k
                End If
            End If
        End If
    Next i
End Sub

' LX-K (B, Task 21): a similar-consonant slip. A lower-case word token of 4+ letters (a-z) that is not in
' baku (LX owns it), not in kamus saya, not KnownWord and not an English word (HM-03 owns it). For every
' pair of konsonan.tsv (dari -> ke) and every place where `dari` occurs, the swapped word that is KnownWord
' (4+ letters) is a suggestion; at most 3, no duplicates. Each hit adds one item "kata<TAB>saran1,saran2" to the
' Collection ctx("kandidat") (Task 23 writes kandidat.tsv from it; the engine writes no file, F57).
Private Sub Native_LXK(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim pf() As String, pt() As String, np As Long, rows As Collection, r As Object, k As Long
    Dim i As Long, lo As String, baku As Object, km As Object, p As Long, s As String
    Dim sar As Collection, v As Variant, dup As Boolean, hit As Boolean, items() As String, m As Long
    For i = 0 To n - 1
        If toks(i).k = EK_W Then
            If Len(toks(i).t) >= 4 Then hit = True: Exit For
        End If
    Next i
    If Not hit Then Exit Sub
    Set rows = EydTsv("konsonan")
    If rows Is Nothing Then Exit Sub
    If rows.Count = 0 Then Exit Sub
    If Not rows Is mKonFrom Then                        ' Task 35: the pairs once per data load, not per paragraph
        ReDim mKonF(1 To rows.Count)
        ReDim mKonT(1 To rows.Count)
        mKonN = 0
        For Each r In rows
            If Len(CStr(r("dari"))) > 0 Then
                mKonN = mKonN + 1
                mKonF(mKonN) = CStr(r("dari"))
                mKonT(mKonN) = CStr(r("ke"))
            End If
        Next r
        Set mKonFrom = rows
    End If
    np = mKonN
    If np = 0 Then Exit Sub
    pf = mKonF
    pt = mKonT
    Set baku = EydData()("baku")
    Set km = RunKamus(ctx)
    For i = 0 To n - 1
        If toks(i).k = EK_W And Len(toks(i).t) >= 4 Then
            lo = toks(i).lo
            If toks(i).t = lo Then
                If Us08Letters(lo) Then
                    hit = False
                    For k = 1 To np
                        If InStr(lo, pf(k)) > 0 Then hit = True: Exit For
                    Next k
                    If hit Then hit = Not KnownWord(lo)         ' Task 35: most words are known: that test
                    If hit Then hit = Not (baku.Exists(lo) Or km.Exists(lo))    ' first (the same conjunction)
                    If hit Then hit = Not EydEnglish().Exists(lo)
                    If hit Then
                        Set sar = New Collection
                        For k = 1 To np
                            p = InStr(lo, pf(k))
                            Do While p > 0 And sar.Count < 3
                                s = Left$(lo, p - 1) & pt(k) & Mid$(lo, p + Len(pf(k)))
                                If Len(s) >= 4 Then
                                    If KnownWord(s) Then
                                        dup = False
                                        For Each v In sar
                                            If v = s Then dup = True
                                        Next v
                                        If Not dup Then sar.Add s
                                    End If
                                End If
                                p = InStr(p + 1, lo, pf(k))
                            Loop
                            If sar.Count >= 3 Then Exit For
                        Next k
                        If sar.Count > 0 Then
                            NativeFinding i, i + 1, sar
                            If Not ctx Is Nothing Then
                                If Not ctx.Exists("kandidat") Then Set ctx("kandidat") = New Collection
                                ReDim items(1 To sar.Count)
                                m = 0
                                For Each v In sar
                                    m = m + 1
                                    items(m) = CStr(v)
                                Next v
                                ctx("kandidat").Add lo & vbTab & Join(items, ",")
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Sub

' test hook (Task 21): ctx("kandidat") of a text as a JSON array of "kata<TAB>saran1,saran2"
Public Function SK_EYD_Kandidat(ByVal text As String, Optional ByVal zone As String = "isi") As String
    Dim ctx As Object, c As New Collection
    Set ctx = ZoneCtx(zone)
    EydCheckText text, ctx
    If ctx.Exists("kandidat") Then Set c = ctx("kandidat")
    SK_EYD_Kandidat = JsonConverter.ConvertToJson(c)
End Function

' HM-03 (B): a foreign word that is not in italics. A lower-case word token of 4+ letters (a-z) that
' IsEnglishToken and is neither in baku (LX owns it) nor in kamus saya. Adjacent hits (one plain space
' between) are one finding. The finding only says "write it in italics" (no fix); cekMiring = True: the
' document layer (Task 23) drops it where the paragraph's italic string says the text is already italic.
Private Sub Native_HM03(ByRef toks() As EydTok, ByVal n As Long, ByVal ctx As Object, ByVal out As Collection)
    Dim i As Long, e As Long, baku As Object, km As Object, found As Boolean
    For i = 0 To n - 1
        If toks(i).k = EK_W Then
            If Len(toks(i).t) >= 4 Then found = True: Exit For
        End If
    Next i
    If Not found Then Exit Sub
    Set baku = EydData()("baku")
    Set km = RunKamus(ctx)
    Set mEngNow = EydEnglish()
    i = 0
    Do While i < n
        If Hm03Hit(toks, i, baku, km) Then
            e = i + 1
            Do While e + 1 < n
                If toks(e).k <> EK_S Or toks(e).n <> 1 Or (toks(e).f And EF_TAB) <> 0 Then Exit Do
                If Not Hm03Hit(toks, e + 1, baku, km) Then Exit Do
                e = e + 2
            Loop
            NativeFinding i, e, ""
            i = e
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Function Hm03Hit(ByRef toks() As EydTok, ByVal i As Long, ByVal baku As Object, ByVal km As Object) As Boolean
    If toks(i).k <> EK_W Then Exit Function
    If Len(toks(i).t) < 4 Then Exit Function
    If toks(i).t <> toks(i).lo Then Exit Function
    If Not Us08Letters(toks(i).lo) Then Exit Function
    If Not mEngNow.Exists(toks(i).lo) Then Exit Function    ' Task 35: the rarest condition first (same result)
    If baku.Exists(toks(i).lo) Then Exit Function
    If km.Exists(toks(i).lo) Then Exit Function
    Hm03Hit = IsEnglishToken(toks(i).lo)
End Function

' Index of the last non-space token before i (-1 = none).
Private Function PrevSolid(ByRef toks() As EydTok, ByVal i As Long) As Long
    Dim j As Long
    For j = i - 1 To 0 Step -1
        If toks(j).k <> EK_S Then Exit For
    Next j
    PrevSolid = j
End Function

' Index of the first non-space token after i (-1 = none); i = -1 gives the paragraph's first one.
Private Function NextSolid(ByRef toks() As EydTok, ByVal n As Long, ByVal i As Long) As Long
    Dim j As Long
    For j = i + 1 To n - 1
        If toks(j).k <> EK_S Then
            NextSolid = j
            Exit Function
        End If
    Next j
    NextSolid = -1
End Function

' A space token that is not a tab run.
Private Function IsGap(ByRef tk As EydTok) As Boolean
    IsGap = (tk.k = EK_S And (tk.f And EF_TAB) = 0)
End Function

' A word token without a capital letter.
Private Function LowerWord(ByRef tk As EydTok) As Boolean
    LowerWord = (tk.k = EK_W And tk.t = tk.lo)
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
            If mOn(mPt(pi).rule) And Not mDead(pi) Then
                If mPt(pi).quick Then
                    If QuickOk(mPt(pi).m0, i) Then TryPattern pi, i
                Else
                    TryPattern pi, i
                End If
            End If
        End If
    Next v
End Sub

' One pattern at token i. An error inside switches the pattern off until the next data load
' (logged once); the other patterns go on.
Private Sub TryPattern(ByVal pi As Long, ByVal i As Long)
    Dim e As Long, d As Long, t0 As Long, t1 As Long, m0 As Long, cat As String, rc As String, msgT As String
    On Error GoTo Fail
    i = i - mPt(pi).anc                                       ' indexed by a later predicate
    If i < 0 Then Exit Sub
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
    msgT = mR(mPt(pi).rule).msg
    If Len(mPt(pi).msgKey) > 0 Then
        If mR(mPt(pi).rule).msgs.Exists(mPt(pi).msgKey) Then msgT = CStr(mR(mPt(pi).rule).msgs(mPt(pi).msgKey))
    End If
    AddFinding mPt(pi).rule, pi, 0, t0, t1, mPt(pi).fixes, mPt(pi).nFix, cat, mPt(pi).confirm, _
               mPt(pi).confirmReq, mPt(pi).confirmL, msgT, Nothing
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
    If mP(p).engF >= 0 Then
        If EydEnglish().Exists(lo) <> (mP(p).engF = 1) Then Exit Function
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
                    If Len(tl) = 0 And mP(p).nya And Len(rest) > 3 And Right$(rest, 3) = "nya" Then
                        key = Left$(rest, Len(rest) - 3)
                        If TailOk(p, key) Then tl = Right$(mT(t).t, Len(rest))
                    End If
                End If
                If Len(tl) > 0 And Not mP(p).notInL Is Nothing Then
                    If mP(p).notInL.Exists(Left$(lo, L) & sp & key) Then tl = ""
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
                       ByVal confirm As Integer, ByVal confirmReq As Boolean, ByVal confirmL As Object, _
                       ByVal msgTpl As String, _
                       ByVal extra As Object)
    Dim j As Long, ns As Long, ne As Long, a As Long, b As Long, teks As String, s As String
    Dim sar As New Collection, first As String, v As Variant, dup As Boolean, ok As Boolean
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
        If fixes(j) = DEL_FIX Then
            s = ""                                      ' M4: deletion; only of a non-empty span
            ok = (Len(teks) > 0)
        Else
            s = Render(fixes(j), pi, teks, "", extra)
            ok = (Len(s) > 0 And s <> teks)
        End If
        If ok Then
            dup = False
            For Each v In sar
                If v = s Then dup = True
            Next v
            If Not dup Then sar.Add s
        End If
    Next j
    If nFix > 0 And sar.Count = 0 Then Exit Sub
    If sar.Count > 0 Then first = sar(1)
    If confirm > 0 And (cat = "A" Or confirmReq) Then
        ' F4: A only when the suggestion is confirmed: by the lexicon (every word of it is known) or,
        ' for a list ref, by that list. requireConfirm: not confirmed = no finding.
        ok = True
        If sar.Count = 0 Then
            ok = False
        ElseIf confirm = 1 Then
            ok = AllKnown(LCase$(first))
        ElseIf Not confirmL.Exists(LCase$(first)) Then
            ok = AllKnown(LCase$(first))
        End If
        If Not ok Then
            If confirmReq Then Exit Sub
            cat = "B"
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
    If Left$(mR(ri).id, 3) = "LX-" Then
        If c(7).Count > 0 Then f("urlKbbi") = EydKbbiUrl(CStr(c(7)(1)))
    End If
    f("kelompok") = mR(ri).grp
    f("cekMiring") = (mR(ri).id = "HM-03")      ' the document layer drops it inside an italic run (Task 23)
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
            If VarType(lst(key)) = vbString Then
                TokenValue = CarryCase(CaptureText(parts(2), pi, extra, False), CStr(lst(key)))
            End If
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

' The mapped value v takes the capital of the matched raw text: all capitals (two or more letters)
' give an all-capital value; a leading capital gives a leading capital; anything else keeps v.
Private Function CarryCase(ByVal raw As String, ByVal v As String) As String
    Dim i As Long, lets As Long, ups As Long, ch As String
    CarryCase = v
    If Len(raw) = 0 Or Len(v) = 0 Then Exit Function
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If UCase$(ch) <> LCase$(ch) Then
            lets = lets + 1
            If ch = UCase$(ch) Then ups = ups + 1
        End If
    Next i
    If lets >= 2 And ups = lets Then
        CarryCase = UCase$(v)
    ElseIf UCase$(Left$(raw, 1)) <> LCase$(Left$(raw, 1)) And Left$(raw, 1) = UCase$(Left$(raw, 1)) Then
        CarryCase = UCase$(Left$(v, 1)) & Mid$(v, 2)
    End If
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

' Task 27 (P14): True when the rule index is compiled for the data d.
Public Function EydRulesReady(ByVal d As Object) As Boolean
    If d Is Nothing Then Exit Function
    EydRulesReady = (d Is mFor)
End Function

' Task 27 (P14): the live tick compiles the rules of d one by one; no rule starts after untilMs (EydNowMs).
' True when the index is compiled. A sync compile meanwhile (EnsureCompiled) simply finishes it.
Public Function EydCompileStep(ByVal d As Object, ByVal untilMs As Double) As Boolean
    Dim r As Variant
    If d Is Nothing Then Exit Function
    If d Is mFor Then EydCompileStep = True: Exit Function
    If Not mCmpFor Is d Then
        CompileBegin d
        Set mCmpFor = d
        mCmpI = 0
    End If
    On Error GoTo Fail
    Do While mCmpI < d("rules").Count
        mCmpI = mCmpI + 1
        If IsObject(d("rules")(mCmpI)) Then
            Set r = d("rules")(mCmpI)
            CompileRule r, mCmpBase
        Else
            WriteLog "WARN  EYD: rules.json holds a rule that is not an object; skipped"
        End If
        If EydNowMs() >= untilMs Then Exit Do
    Loop
    If mCmpI < d("rules").Count Then Exit Function
Finish:
    On Error GoTo 0
    CompileEnd
    Set mFor = d
    Set mCmpFor = Nothing
    EydCompileStep = True
    Exit Function
Fail:
    WriteLog "ERROR EYD: rules.json not fully compiled (" & Err.Description & ")"
    Resume Finish
End Function

Private Sub Compile(ByVal d As Object)
    Dim r As Variant
    Set mCmpFor = Nothing
    CompileBegin d
    On Error GoTo Fail
    For Each r In d("rules")
        If IsObject(r) Then
            CompileRule r, mCmpBase
        Else
            WriteLog "WARN  EYD: rules.json holds a rule that is not an object; skipped"
        End If
    Next r
Sized:
    On Error GoTo 0
    CompileEnd
    Exit Sub
Fail:
    WriteLog "ERROR EYD: rules.json not fully compiled (" & Err.Description & ")"
    Resume Sized
End Sub

' The empty index for d (Compile and EydCompileStep).
Private Sub CompileBegin(ByVal d As Object)
    Dim n As Long
    mErrLogged = 0
    mKeyPri = Array(0, 1, 2, 3, 4)
    mKeyOut = Array(2, 0, 3, 4)
    mRN = 0
    mPtN = 0
    mPN = 0
    mHeadMax = 0
    Erase mHeadsOf
    Erase mHeadPre
    mIdxSpace = False
    mOnZone = vbNullChar                                ' Task 35: mOn is made again for the new rules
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
    mCmpBase = ""
    If d.Exists("eydBase") Then mCmpBase = CStr(d("eydBase"))
End Sub

' Sizes the per-check arrays after the last rule (Compile and EydCompileStep).
Private Sub CompileEnd()
    Dim n As Long
    mOnZone = vbNullChar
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
    If j.Exists("message") Then pt.msgKey = CStr(j("message"))
    If j.Exists("requireConfirm") Then pt.confirmReq = CBool(j("requireConfirm"))
    If pt.confirmReq And pt.confirm = 0 Then Err.Raise vbObjectError + 606, , "requireConfirm needs confirmLexicon"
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
    p.engF = -1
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
    If j.Exists("eng") Then p.engF = IIf(CBool(j("eng")), 1, 0)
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
        If s.Exists("nya") Then p.nya = CBool(s("nya"))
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
    mPt(pi).quick = False
    mPt(pi).anc = AnchorOf(pi)
    f = f + mPt(pi).anc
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
                AddHead CStr(key)
            Next key
        End If
    Else
        AddKind mP(f).k, pi
        mPt(pi).quick = (f = mPt(pi).m0)                ' a plain first predicate (no eq / in / phrase / split)
    End If
End Sub

' Task 35: the split head index as strings (mHeadsOf, mHeadPre), for a pure-VBA test before a lookup.
Private Sub AddHead(ByVal h As String)
    Dim L As Long
    If Len(h) < 1 Or Len(h) > 8 Then Exit Sub
    mHeadsOf(Len(h)) = mHeadsOf(Len(h)) & "|" & h & "|"
    For L = 1 To Len(h)
        mHeadPre(L) = mHeadPre(L) & "|" & Left$(h, L) & "|"
    Next L
End Sub

' Task 35: False when token t certainly fails predicate p (a kind-bucket pattern's first predicate, which has
' no eq, in, phrase or split): the kind, length, tab / nbsp, case and like tests of PredAt / TokenOk, in
' their order and with their results. True = not rejected (TryPattern then runs the full match).
Private Function QuickOk(ByVal p As Long, ByVal t As Long) As Boolean
    Dim tk As Integer, L As Long, v As Variant, hit As Boolean
    On Error GoTo Fail                                  ' anything odd: let TryPattern (and its handler) decide
    tk = mT(t).k
    If tk = EK_X Or tk = EK_U Then
        If mP(p).k <> tk Then Exit Function
    ElseIf mP(p).k <> 0 And mP(p).k <> tk Then
        Exit Function
    End If
    If Not IsEmpty(mP(p).likes) Then
        For Each v In mP(p).likes
            If mT(t).lo Like v Then
                hit = True
                Exit For
            End If
        Next v
        If Not hit Then Exit Function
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
    QuickOk = True
    Exit Function
Fail:
    QuickOk = True
End Function

' Index anchor of pattern pi: 0 = its first predicate; q = the first later match predicate with eq or
' in (not @captionLabels) when the first one has neither, and every predicate before it takes
' exactly one token. TryPattern then starts the match q tokens before the anchor token.
Private Function AnchorOf(ByVal pi As Long) As Long
    Dim m0 As Long, q As Long, p As Long
    If mNoAnchor Then Exit Function
    m0 = mPt(pi).m0
    If Indexable(m0) Or mP(m0).opt Or mP(m0).isSplit Or Not mP(m0).phr Is Nothing Then Exit Function
    For q = 1 To mPt(pi).mN - 1
        p = m0 + q - 1
        If mP(p).opt Or Not mP(p).phr Is Nothing Or mP(p).wid <> 1 Then Exit Function
        If mP(p + 1).opt Then Exit Function
        If Indexable(p + 1) Then
            AnchorOf = q
            Exit Function
        End If
    Next q
End Function

Private Function Indexable(ByVal p As Long) As Boolean
    If Not mP(p).eqs Is Nothing Then
        Indexable = True
    ElseIf Not mP(p).inL Is Nothing Then
        Indexable = Not mP(p).ctxIn
    End If
End Function

Private Sub AddIdx(ByVal key As String, ByVal pi As Long)
    Dim c As Collection
    If Left$(key, 2) = "w:" Then
        If Mid$(key, 3, 1) = " " Or Mid$(key, 3, 1) = vbTab Then mIdxSpace = True
    End If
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
