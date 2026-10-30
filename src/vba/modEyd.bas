Attribute VB_Name = "modEyd"
Option Explicit

' EYD checker: the findings model, the full-document check and the eyd.* actions (Task 23).
'
' EydCheckDocument(doc) extracts every R1 paragraph (EydParagraphs, modEydScan), runs the engine
' (EydCheckText, modEydRules) on each paragraph that is not in a skip zone, in document order, and
' keeps the result as the document's model (one per doc.FullName, rebuilt on every full check):
'   model: "entries" (Collection of the Task 22 items, document order), "idx" (story|start -> item),
'          "lang" (majority language, P2), "complete" (False after a partial extraction)
'   entry: the Task 22 item itself, extended with paraKey (TextHash of the engine text), ragam and
'          words (copied by value from the engine ctx, F33), findings (Collection keyed by id)
'   finding: the engine Dictionary (aturan, kategori, mulai, panjang, teks, saran, pesan, ...; mulai /
'          panjang stay engine-text offsets) plus id ("f" & counter), story, paraStart, paraKey,
'          paraOffset (= mulai) and campur (True when an A finding was lowered to B because its range
'          spans differently formatted runs). EydResolve maps it to a document Range.
' Panel ruling (item type): one ctx Dictionary per run, reset before every paragraph; engine
' outputs are copied out by value; items are read only through it("k") and .Exists.
' Identical paragraphs (same paraKey, zone, heading case and TD-03 state) share one engine call in a
' run, never one entry: each occurrence gets its own finding Dictionaries.
' The check only reads the document (F41): no text, no mark, no Document Variable is written. It
' writes <EydDataDir()>\kandidat.tsv (LX-K candidates, F57) and the Word status bar.
'
' Task 24: Terapkan (SK_EYD_Apply), Abaikan / Abaikan semua (SK_EYD_Ignore, DocVar SkripsiKit.EYD.Ignore),
' kamus saya (SK_EYD_AddToDict), rule off / on (SK_EYD_DisableRule, eyd.enableRules) and "Terapkan semua
' yang aman" (SK_EYD_SafeList, SK_EYD_ApplySafe). Every edit re-verifies its finding first (EydResolve,
' one seg, no placeholder, no field / content control / OMath) and replaces only the part of teks that
' differs from the suggestion. After an edit the model is kept valid: later paragraphs of the same story
' are shifted by the length change and the edited paragraph is re-checked directly (no tick, R3).

Private Const WD_UNDEF As Long = 9999999
Private Const LANG_EN_US As Long = 1033
Private Const OFFER_MIN As Long = 5           ' language offer: at least this many Indonesian paragraphs
Private Const KAND_MAX As Long = 2000         ' kandidat.tsv: data lines at most
Private Const IGNORE_VAR As String = "SkripsiKit.EYD.Ignore"
Private Const IGNORE_CTX As Long = 20         ' Abaikan: chars of context kept left and right of the finding
Private Const USER_EYD As String = "SkripsiKit EYD"   ' author of the revisions of a tracked apply-safe
Private Const UNDO_NAME As String = "perbaikan EYD"   ' Word shows "SkripsiKit: perbaikan EYD"
Private Const WD_IN_FIELD_RESULT As Long = 45
Private Const OBJ_CHAR As Long = &HFFFC&      ' engine-text placeholder of a skipped construct
Private Const SAFE_PASSES As Long = 3         ' apply-safe: passes for findings that overlapped an applied one

' R3: True while the checker itself works on a document (full check, Apply, apply-safe, Abaikan, marks).
' Event handlers and the live tick return at once while it is set; SK_Run refuses document actions
' (Task 23 fix round 1, M11: the full check calls DoEvents). One flag for all of them.
Public gEydBusy As Boolean

Private mModels As Object       ' doc.FullName -> model Dictionary
Private mById As Object         ' finding id -> finding (every model)
Private mFindN As Long          ' finding id counter (ids are unique for the Word session)
Private mProgLog As Collection  ' the progress messages of the last run (SK_EYD_ProgressLog)
Private mLoadDec As Long        ' last decile shown for msg.eyd.loading / msg.eyd.checking (-1 = none)
Private mChkDec As Long
Private mKandSeen As Object     ' kandidat.tsv words already in the file or written this session
Private mKandPath As String     ' the file mKandSeen belongs to
Private mKandRows As Long       ' data lines in that file
Private mKandLen As Long        ' FileLen of that file when it was last read or written (-1 = none)
Private mLangNo As Object       ' doc.FullName -> True: No to the language offer, kept for the Word session
Private mCounters As Object     ' SK_EYD_Counters: bubbleShows, ticksRun, ticksScheduled (Tasks 27, 28 count)
Private mFakeVer As Long        ' test hook: Word version for ApplySafeAllowed (0 = Application.Version)
Private mFakeCoauth As Long     ' test hook: co-authors for ApplySafeAllowed (used when mFakeCoauthOn)
Private mFakeCoauthOn As Boolean

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

Private Function EnsureState() As Boolean
    If mModels Is Nothing Then Set mModels = NewDict()
    If mById Is Nothing Then Set mById = NewDict()
    If mProgLog Is Nothing Then Set mProgLog = New Collection
    EnsureState = True
End Function

' ---------- actions ----------

' Every eyd.* action (modDispatch routes them here; F14). eyd.check and eyd.panel only read the
' document, so PreCheck lets them run on protected and read-only documents (F41).
Public Sub EydRunAction(ByVal actionId As String)
    Select Case actionId
    Case "eyd.check", "eyd.panel"                ' Task 31: eyd.panel opens the panel instead
        RunCheckAction
    Case "eyd.toggleLive"                        ' Task 27 arms or cancels the live tick here
        FlipEydSetting "live"
    Case "eyd.toggleAdvanced"
        FlipEydSetting "advanced"
    Case "eyd.toggleSkipItalic"
        FlipEydSetting "skipItalic"
    Case "eyd.enableRules"
        EnableRules
    Case Else                                    ' toggleLiveDoc (27), skipMark / clearMarks (25), lexToggle (26),
        Notify T("msg.dispatch.unknown", actionId), True   ' markData (32), shortcut (29)
    End Select
End Sub

Private Sub FlipEydSetting(ByVal name As String)
    Dim v As Variant, cur As Boolean
    v = EydSetting(name)
    If VarType(v) = vbBoolean Then cur = v
    SetEydSetting name, Not cur
End Sub

Private Sub RunCheckAction()
    Dim res As Object, doc As Document
    Set doc = ActiveDocument
    Set res = EydCheckDocument(doc)
    If res Is Nothing Then Exit Sub
    If res("langOffer") Then OfferLanguage doc
    Notify T("msg.eyd.checkDone", res("findings").Count)
End Sub

' Spec 10.6: Yes sets the proofing language of the whole document exactly as the proofing.language
' action does (SK_Run: Track Changes paused, one undo record); the selection is collapsed for it and
' put back. No is kept for this document for the Word session (fix round 1, M6).
Private Sub OfferLanguage(ByVal doc As Document)
    Dim key As String, sel As Range
    key = doc.FullName
    If mLangNo Is Nothing Then Set mLangNo = NewDict()
    If mLangNo.Exists(key) Then Exit Sub
    If Not Ask(T("msg.eyd.langOffer")) Then
        mLangNo(key) = True
        Exit Sub
    End If
    Set sel = Selection.Range.Duplicate                 ' any story: body, footnote or endnote (N3)
    Selection.Collapse wdCollapseStart
    SK_Run "proofing.language"
    On Error Resume Next
    sel.Select
End Sub

' ---------- the full-document check ----------

' {ms, findings (Collection, document order), skipped (Dictionary skipWhy -> count), langOffer,
' complete}. Nothing while another check is running. A partial extraction (EydLastRunComplete False)
' or an error on the way still returns (and keeps in the model) the findings collected so far.
Public Function EydCheckDocument(ByVal doc As Document) As Object
    Dim t0 As Single, res As Object, items As Collection, model As Object, ctx As Object, cache As Object
    Dim it As Object, scan As Object, prevStory As String, n As Long, i As Long, kand As Object
    Dim labels As Object, ms As Double, lang As String
    If gEydBusy Then Exit Function
    If doc Is Nothing Then Exit Function
    gEydBusy = True
    EnsureState
    t0 = Timer
    Set res = NewDict()
    Set res("findings") = New Collection
    Set res("skipped") = NewDict()
    res("langOffer") = False
    res("complete") = False
    res("ms") = 0
    Set mProgLog = New Collection
    mLoadDec = -1
    mChkDec = -1
    On Error GoTo Fail
    If Not EydDataWarm() Then ColdLoad
    ChkTick 0, 1
    Set items = EydParagraphs(doc)
    res("complete") = EydLastRunComplete()
    lang = EydLastMajority()                            ' read now: nothing else may run EydParagraphs meanwhile
    Set model = NewModel(doc)
    Set ctx = NewDict()                                 ' one ctx for the whole run (panel ruling)
    Set ctx("ignore") = IgnoreKeys(doc)                 ' constant for the run (Abaikan semua: engine filter)
    Set cache = NewDict()
    Set kand = NewDict()
    Set labels = RunLabels(doc)
    n = items.Count
    For Each it In items
        i = i + 1
        AddEntry model, it
        If it("story") <> prevStory Then                ' a legend block never runs into another story
            Set scan = EydNewScanState()
            prevStory = it("story")
        End If
        it("scanIn") = CBool(scan("td03Block"))         ' the TD-03 state before it, for a one-paragraph re-check
        If it("zone") = "skip" Then
            CountSkip res("skipped"), CStr(it("skipWhy"))
            If Len(it("text")) > 0 Then
                If it("headingLevel") > 0 Then EydScanFeed scan, CStr(it("text")), "judul" Else EydScanFeed scan, CStr(it("text")), "isi"
            ElseIf it("skipWhy") = "peta" Then
                scan("td03Block") = False               ' ruling (N1): an unreadable paragraph closes a legend block;
            End If                                      ' a blank or hidden one leaves it as it is (ScanAdvance)
        Else
            CheckEntry doc, it, ctx, scan, labels, cache, kand, res("findings")
        End If
        ChkTick i, n
    Next it
    model("lang") = lang
    model("complete") = res("complete")
    res("langOffer") = LangOfferDue(doc, items)
    WriteKandidat kand
    GoTo Done
Fail:
    WriteLog "ERROR EYD: document check stopped (" & Err.Number & " " & Err.Description & "); findings so far kept"
    res("complete") = False
    If Not model Is Nothing Then model("complete") = False
    Resume Done
Done:
    On Error Resume Next
    ms = (Timer - t0) * 1000#
    If ms < 0 Then ms = ms + 86400000#
    res("ms") = CLng(ms)
    Application.StatusBar = ""
    gEydBusy = False
    Set EydCheckDocument = res
End Function

' The model of doc, new and empty; the findings of its previous model leave mById, and so do the
' models of documents that are no longer open.
Private Function NewModel(ByVal doc As Document) As Object
    Dim key As String, m As Object, opened As Object, d As Document, k As Variant
    key = doc.FullName
    Set opened = NewDict()
    On Error Resume Next
    For Each d In Documents
        opened(d.FullName) = True
    Next d
    On Error GoTo 0
    For Each k In mModels.Keys
        If CStr(k) = key Or Not opened.Exists(CStr(k)) Then ForgetModel CStr(k)
    Next k
    Set m = NewDict()
    Set m("entries") = New Collection
    Set m("idx") = NewDict()
    m("lang") = "id"
    m("complete") = False
    m("doc") = key
    Set mModels(key) = m
    Set NewModel = m
End Function

Private Sub ForgetModel(ByVal key As String)
    Dim it As Object, f As Variant
    For Each it In mModels(key)("entries")
        If it.Exists("findings") Then
            For Each f In it("findings")
                If mById.Exists(CStr(f("id"))) Then mById.Remove CStr(f("id"))
            Next f
        End If
    Next it
    mModels.Remove key
End Sub

Private Sub AddEntry(ByVal model As Object, ByVal it As Object)
    Dim key As String
    it("paraKey") = TextHash(CStr(it("text")))
    it("ragam") = 0
    it("words") = 0
    Set it("findings") = New Collection
    model("entries").Add it
    key = EntryKey(CStr(it("story")), CLng(it("start")))
    If Not model("idx").Exists(key) Then Set model("idx")(key) = it
End Sub

Private Function EntryKey(ByVal story As String, ByVal start As Long) As String
    EntryKey = story & "|" & start
End Function

Private Sub CountSkip(ByVal d As Object, ByVal why As String)
    If d.Exists(why) Then d(why) = d(why) + 1 Else d(why) = 1
End Sub

' Caption labels of the document's profile for TT-06 (the engine falls back to its own list when empty).
Private Function RunLabels(ByVal doc As Document) As Object
    On Error Resume Next
    Set RunLabels = EydCaptionLabels(GetDocProfile(doc))
    If RunLabels Is Nothing Then Set RunLabels = NewDict()
End Function

' One paragraph occurrence: the engine (or the run cache), then the per-occurrence findings.
Private Sub CheckEntry(ByVal doc As Document, ByVal it As Object, ByVal ctx As Object, ByVal scan As Object, _
                       ByVal labels As Object, ByVal cache As Object, ByVal kand As Object, ByVal all As Collection)
    Dim ck As String, hit As Variant, found As Collection, kc As Collection, v As Variant, first As Boolean
    ck = it("zone") & "|" & it("headingCase") & "|" & CStr(CBool(scan("td03Block"))) & "|" & CStr(it("text"))
    If cache.Exists(ck) Then
        hit = cache(ck)
        scan("td03Block") = hit(4)                      ' the state after this text, as the engine left it
    Else
        first = True
        ctx("zone") = it("zone")                        ' every key the engine reads or writes, every paragraph
        ctx("headingCase") = it("headingCase")
        Set ctx("scan") = scan
        Set ctx("captionLabels") = labels
        Set ctx("doc") = doc
        ctx("words") = 0
        ctx("ragam") = 0
        If ctx.Exists("kandidat") Then ctx.Remove "kandidat"
        Set found = EydCheckText(CStr(it("text")), ctx)
        Set kc = New Collection                         ' by value: strings, never the ctx Collection
        If ctx.Exists("kandidat") Then
            For Each v In ctx("kandidat")
                kc.Add CStr(v)
            Next v
        End If
        hit = Array(found, CLng(ctx("words")), CLng(ctx("ragam")), kc, CBool(scan("td03Block")))
        cache(ck) = hit
    End If
    it("words") = hit(1)
    it("ragam") = hit(2)
    TakeFindings doc, it, hit(0), first, all, ctx("ignore")
    For Each v In hit(3)
        KeepKandidat it, CStr(v), kand
    Next v
End Sub

' The engine findings of one occurrence (clones after the first), minus HM-03 inside italics (F32),
' findings ignored once at this place (Abaikan, ign key rule|text|context) and unmappable spans; ids,
' positions and the mixed-format check (A -> B) are per occurrence.
Private Sub TakeFindings(ByVal doc As Document, ByVal it As Object, ByVal found As Collection, _
                         ByVal own As Boolean, ByVal all As Collection, ByVal ign As Object)
    Dim src As Variant, f As Object, a As Long, b As Long, r As Range, key As String
    On Error Resume Next
    key = doc.FullName
    On Error GoTo 0
    For Each src In found
        If own Then Set f = src Else Set f = CloneFinding(src)
        If ItalicHm03(it, f) Then
        ElseIf IgnoredHere(ign, it, f) Then
        Else
            If SpanOf(it, CLng(f("mulai")), CLng(f("panjang")), a, b) Then
                mFindN = mFindN + 1
                f("id") = "f" & mFindN
                f("docKey") = key
                f("story") = it("story")
                f("paraStart") = it("start")
                f("paraKey") = it("paraKey")
                f("paraOffset") = f("mulai")
                f("campur") = False
                If f("kategori") = "A" And b > a Then
                    Set r = StoryRange(doc, CStr(it("story")), a, b)
                    If Not r Is Nothing Then
                        If MixedFormat(r) Then
                            f("kategori") = "B"
                            f("campur") = True
                        End If
                    End If
                End If
                it("findings").Add f, CStr(f("id"))
                Set mById(CStr(f("id"))) = f
                all.Add f
            End If
        End If
    Next src
End Sub

Private Function CloneFinding(ByVal src As Object) As Object
    Dim d As Object, k As Variant
    Set d = NewDict()
    For Each k In src.Keys
        If IsObject(src(k)) Then Set d(k) = src(k) Else d(k) = src(k)
    Next k
    If d.Exists("campur") Then
        If d("campur") Then d("kategori") = "A"          ' the first occurrence lowered it, not the engine
    End If
    Set CloneFinding = d
End Function

' HM-03 (cekMiring) whose every non-blank char lies inside an italic run of the item's ital string;
' no COM read (F32).
Private Function ItalicHm03(ByVal it As Object, ByVal f As Object) As Boolean
    Dim runs() As String, g() As String, txt As String, ital As String, p As Long, i As Long, c As Long
    Dim a As Long, n As Long, inRun As Boolean
    If Not f.Exists("cekMiring") Then Exit Function
    If Not f("cekMiring") Then Exit Function
    ital = CStr(it("ital"))
    If Len(ital) = 0 Then Exit Function
    a = CLng(f("mulai"))
    n = CLng(f("panjang"))
    If n <= 0 Then Exit Function
    txt = CStr(it("text"))
    runs = Split(ital, ";")
    If a < 0 Or a + n > Len(txt) Then Exit Function
    For p = a To a + n - 1
        c = AscW(Mid$(txt, p + 1, 1))
        If c <> 32 And c <> 160 And c <> 9 Then
            inRun = False
            For i = 0 To UBound(runs)
                If Len(runs(i)) > 0 Then
                    g = Split(runs(i), ":")
                    If p >= CLng(g(0)) And p < CLng(g(0)) + CLng(g(1)) Then inRun = True: Exit For
                End If
            Next i
            If Not inRun Then Exit Function
        End If
    Next p
    ItalicHm03 = True
End Function

' Story span [a, b) of the engine-text span [off, off + n) of item it; False when it does not map.
Private Function SpanOf(ByVal it As Object, ByVal off As Long, ByVal n As Long, ByRef a As Long, ByRef b As Long) As Boolean
    a = EydDocPos(it, off)
    If a < 0 Then Exit Function
    If n > 0 Then b = EydDocPosEnd(it, off + n - 1) Else b = a
    SpanOf = (b >= a)
End Function

' Range [a, b) of story "m", "f<i>" or "e<i>"; Nothing when it cannot be made.
Private Function StoryRange(ByVal doc As Document, ByVal story As String, ByVal a As Long, ByVal b As Long) As Range
    Dim r As Range
    On Error GoTo Fail
    Select Case Left$(story, 1)
    Case "f": Set r = doc.StoryRanges(wdFootnotesStory).Duplicate
    Case "e": Set r = doc.StoryRanges(wdEndnotesStory).Duplicate
    Case Else: Set r = doc.StoryRanges(wdMainTextStory).Duplicate
    End Select
    r.SetRange a, b
    If r.Start <> a Or r.End <> b Then Exit Function
    Set StoryRange = r
    Exit Function
Fail:
    Set StoryRange = Nothing
End Function

' Panel extra: an A finding over differently formatted runs is not safe to apply in one go. One read
' of r.Font: a property that is wdUndefined, or an empty font name, means mixed.
Private Function MixedFormat(ByVal r As Range) As Boolean
    Dim fnt As Font
    On Error GoTo Fail
    Set fnt = r.Font
    If fnt.Bold = WD_UNDEF Or fnt.Italic = WD_UNDEF Or fnt.Underline = WD_UNDEF Then MixedFormat = True: Exit Function
    If fnt.Size = WD_UNDEF Or fnt.Color = WD_UNDEF Then MixedFormat = True: Exit Function
    MixedFormat = (Len(fnt.Name) = 0)
    Exit Function
Fail:
    MixedFormat = True                                  ' unknown counts as mixed: never apply-safe
End Function

' Spec 10.6: of the paragraphs checked as Indonesian (at least OFFER_MIN), more than half are tagged
' English (US). Not on a protected document (the offer would change the language).
Private Function LangOfferDue(ByVal doc As Document, ByVal items As Collection) As Boolean
    Dim it As Object, total As Long, seen As Long, en As Long, r As Range, lid As Long
    On Error GoTo Fail
    If doc.ProtectionType <> wdNoProtection Or doc.ReadOnly Then Exit Function
    lid = doc.StoryRanges(wdMainTextStory).LanguageID     ' M8: one read decides a uniformly tagged document
    If lid <> LANG_EN_US And lid <> WD_UNDEF Then Exit Function
    For Each it In items
        If it("zone") <> "skip" And it("lang") = "id" Then total = total + 1
    Next it
    If total < OFFER_MIN Then Exit Function
    For Each it In items
        If it("zone") <> "skip" And it("lang") = "id" Then
            seen = seen + 1
            Set r = StoryRange(doc, CStr(it("story")), CLng(it("start")), CLng(it("end")) - 1)
            If Not r Is Nothing Then
                If r.LanguageID = LANG_EN_US Then en = en + 1
            End If
            If en * 2 > total Then LangOfferDue = True: Exit Function
            If (en + total - seen) * 2 <= total Then Exit Function
        End If
    Next it
    Exit Function
Fail:
    LangOfferDue = False
End Function

' ---------- kandidat.tsv (F57) ----------

' A kandidat item "kata<TAB>saran" of the paragraph counts only when an LX-K finding on that word
' survived the dedupe and the filters in this occurrence (another rule may win the span, e.g. US-08).
Private Sub KeepKandidat(ByVal it As Object, ByVal item As String, ByVal kand As Object)
    Dim t As Long, lo As String, f As Variant
    t = InStr(item, vbTab)
    If t <= 1 Then Exit Sub
    lo = Left$(item, t - 1)
    If kand.Exists(lo) Then Exit Sub
    For Each f In it("findings")
        If f("aturan") = "LX-K" Then
            If LCase$(CStr(f("teks"))) = lo Then
                kand(lo) = item
                Exit Sub
            End If
        End If
    Next f
End Sub

' Appends the new words of one check to <EydDataDir()>\kandidat.tsv: each word once per Word session
' (and never when the file already holds it), at most KAND_MAX data lines. A word counts as written only
' after the write succeeded. The file is read again when it changed outside this session (or is gone).
Private Sub WriteKandidat(ByVal kand As Object)
    Dim path As String, k As Variant, add As String, text As String, nAdd As Long, done As New Collection
    If kand.Count = 0 Then Exit Sub
    On Error GoTo Fail
    path = EydDataDir() & "\kandidat.tsv"
    If mKandSeen Is Nothing Or mKandPath <> path Then
        LoadKandidat path
    ElseIf KandLen(path) <> mKandLen Then
        LoadKandidat path
    End If
    For Each k In kand.Keys
        If Not mKandSeen.Exists(CStr(k)) Then
            If mKandRows + nAdd >= KAND_MAX Then Exit For
            add = add & kand(k) & vbCrLf
            done.Add CStr(k)
            nAdd = nAdd + 1
        End If
    Next k
    If nAdd = 0 Then Exit Sub
    If FileExists(path) Then
        text = ReadTextUtf8(path)
        If Len(text) > 0 And Right$(text, 1) <> vbLf Then text = text & vbCrLf
    Else
        EnsureFolder EydDataDir()
        text = "kata" & vbTab & "saran" & vbCrLf
    End If
    WriteTextUtf8 path, text & add
    For Each k In done
        mKandSeen(CStr(k)) = True
    Next k
    mKandRows = mKandRows + nAdd
    mKandLen = KandLen(path)
    Exit Sub
Fail:
    WriteLog "WARN  EYD: kandidat.tsv not written (" & Err.Description & ")"
End Sub

Private Function KandLen(ByVal path As String) As Long
    KandLen = -1
    On Error Resume Next
    If FileExists(path) Then KandLen = FileLen(path)
End Function

Private Sub LoadKandidat(ByVal path As String)
    Dim lines() As String, i As Long, ln As String, t As Long
    Set mKandSeen = NewDict()
    mKandPath = path
    mKandRows = 0
    mKandLen = KandLen(path)
    If mKandLen < 0 Then Exit Sub                       ' no file: the session set starts again (intended)
    lines = Split(ReadTextUtf8(path), vbLf)
    For i = 1 To UBound(lines)                          ' line 0 is the header
        ln = Replace(lines(i), vbCr, "")
        t = InStr(ln, vbTab)
        If t > 1 Then
            mKandSeen(Left$(ln, t - 1)) = True
            mKandRows = mKandRows + 1
        End If
    Next i
End Sub

' ---------- progress (P14) ----------

' Cold check: rules, lists, lexicons and the rule index are loaded with progress in the status bar.
Private Sub ColdLoad()
    Dim scratch As Object
    On Error GoTo Fail
    LoadTickAt 0
    EydData
    LoadTickAt 10
    EydLoadTicks 10, 60                                 ' the lexicon loops report their own steps
    EydLexicon
    LoadTickAt 60
    EydLoadTicks 60, 90
    EydEnglish
    LoadTickAt 90
    EydLoadTicks 0, 0
    KamusSaya
    EydList "@pustaka-judul"
    Set scratch = NewDict()
    EydCheckText "", scratch                            ' compiles the rule index
    LoadTickAt 100
    Exit Sub
Fail:
    EydLoadTicks 0, 0
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

' Called by modEydData inside the lexicon loops (EydLoadTicks) and by ColdLoad.
Public Sub EydLoadTick(ByVal pct As Long)
    LoadTickAt pct
End Sub

Private Sub LoadTickAt(ByVal pct As Long)
    If pct \ 10 <= mLoadDec Then Exit Sub
    mLoadDec = pct \ 10
    ShowProgress T("msg.eyd.loading", mLoadDec * 10)
End Sub

Private Sub ChkTick(ByVal i As Long, ByVal n As Long)
    Dim dec As Long
    If n <= 0 Then Exit Sub
    dec = (i * 10) \ n
    If dec <= mChkDec Then Exit Sub
    mChkDec = dec
    ShowProgress T("msg.eyd.checking", dec * 10)
End Sub

Private Sub ShowProgress(ByVal msg As String)
    If mProgLog Is Nothing Then Set mProgLog = New Collection
    mProgLog.Add msg
    On Error Resume Next
    Application.StatusBar = msg
    DoEvents                                            ' Word repaints, keys are not lost
End Sub

' ---------- model queries ----------

' test hook (Task 23, M11): pretend a check is running (True) or not (False); the same flag as gEydBusy
Public Sub SK_EYD_SetChecking(ByVal v As Boolean)
    gEydBusy = v
End Sub

Public Function EydFinding(ByVal id As String) As Object
    EnsureState
    If mById.Exists(id) Then Set EydFinding = mById(id)
End Function

Private Function ModelOf(ByVal doc As Document) As Object
    Dim key As String
    EnsureState
    On Error Resume Next
    key = doc.FullName
    On Error GoTo 0
    If Len(key) = 0 Then Exit Function
    If mModels.Exists(key) Then Set ModelOf = mModels(key)
End Function

' The entry f belongs to, while f is still in the model.
Private Function EntryOf(ByVal doc As Document, ByVal f As Object) As Object
    Dim m As Object, key As String
    If Not (f.Exists("id") And f.Exists("story") And f.Exists("paraStart")) Then Exit Function
    If Not mById.Exists(CStr(f("id"))) Then Exit Function
    If Not mById(CStr(f("id"))) Is f Then Exit Function
    Set m = ModelOf(doc)
    If m Is Nothing Then Exit Function
    key = EntryKey(CStr(f("story")), CLng(f("paraStart")))
    If m("idx").Exists(key) Then Set EntryOf = m("idx")(key)
End Function

Private Sub DropFinding(ByVal doc As Document, ByVal f As Object)
    Dim it As Object
    On Error Resume Next
    If Not f.Exists("id") Then Exit Sub
    Set it = EntryOf(doc, f)
    If Not it Is Nothing Then it("findings").Remove CStr(f("id"))
    If mById.Exists(CStr(f("id"))) Then
        If mById(CStr(f("id"))) Is f Then mById.Remove CStr(f("id"))
    End If
End Sub

' F8: the document range of f, mapped through its own occurrence's segs. The range text must equal
' teks (F8 final); otherwise (or when f is no longer in the model) Nothing, and f is dropped from the
' model, so no caller edits that range. A caller whose finding moved re-checks once (EydRelocate).
Public Function EydResolve(ByVal doc As Document, ByVal f As Object) As Range
    Dim it As Object, a As Long, b As Long, r As Range
    If doc Is Nothing Or f Is Nothing Then Exit Function
    EnsureState
    On Error GoTo Fail
    Set it = EntryOf(doc, f)
    If Not it Is Nothing Then
        If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
            Set r = StoryRange(doc, CStr(f("story")), a, b)
            If Not r Is Nothing Then
                If r.Text = CStr(f("teks")) Then
                    Set EydResolve = r
                    Exit Function
                End If
            End If
        End If
    End If
    DropFinding doc, f
    Exit Function
Fail:
    DropFinding doc, f
    Set EydResolve = Nothing
End Function

' F8: after f's occurrence moved, one re-check of doc; the new finding with the same story, aturan,
' teks and paraOffset whose paragraph starts nearest f's old paraStart, or Nothing.
Public Function EydRelocate(ByVal doc As Document, ByVal f As Object) As Object
    Dim res As Object, g As Variant, best As Object, dist As Long, d As Long
    If doc Is Nothing Or f Is Nothing Then Exit Function
    Set res = EydCheckDocument(doc)
    If res Is Nothing Then Exit Function
    For Each g In res("findings")
        If g("story") = f("story") And g("aturan") = f("aturan") And g("teks") = f("teks") And _
           g("paraOffset") = f("paraOffset") Then
            d = Abs(CLng(g("paraStart")) - CLng(f("paraStart")))
            If best Is Nothing Then
                Set best = g
                dist = d
            ElseIf d < dist Then
                Set best = g
                dist = d
            End If
        End If
    Next g
    Set EydRelocate = best
End Function

' P2 (F22): the majority language of the last full check of doc; "id" when it was never checked.
Public Function EydDocLanguage(ByVal doc As Document) As String
    Dim m As Object
    Set m = ModelOf(doc)
    If m Is Nothing Then EydDocLanguage = "id" Else EydDocLanguage = m("lang")
End Function

' F52: the findings of the paragraph at sel that sel touches. Empty when the paragraph's text changed
' since the last check (its paraKey differs) or it was never checked, so nothing points at stale offsets.
Public Function EydFindingsAt(ByVal doc As Document, ByVal sel As Range) As Collection
    Dim out As New Collection, cur As Object, m As Object, it As Object, key As String, f As Variant
    Dim a As Long, b As Long, s As Long, e As Long
    Set EydFindingsAt = out
    If doc Is Nothing Or sel Is Nothing Then Exit Function
    On Error GoTo Fail
    Set m = ModelOf(doc)
    If m Is Nothing Then Exit Function
    Set cur = EydParagraphAt(doc, sel, CStr(m("lang")))
    If cur Is Nothing Then Exit Function
    key = EntryKey(CStr(cur("story")), CLng(cur("start")))
    If Not m("idx").Exists(key) Then Exit Function
    Set it = m("idx")(key)
    If TextHash(CStr(cur("text"))) <> it("paraKey") Then Exit Function
    ' fix round 1, I2: equal text is not an equal map (an edit inside a quote, field result, NoProofing
    ' run or tracked deletion leaves the engine text alone); equal segs and ph are
    If cur("segs") <> it("segs") Or cur("ph") <> it("ph") Or cur("end") <> it("end") Then Exit Function
    s = sel.Start
    e = sel.End
    For Each f In it("findings")
        If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
            If s = e Then
                If a <= s And s <= b Then out.Add f
            ElseIf a < e And s < b Then
                out.Add f
            End If
        End If
    Next f
    Exit Function
Fail:
    Set EydFindingsAt = New Collection
End Function

' ---------- Terapkan (Task 24) ----------

' Terapkan: applies suggestion saranIndex (0-based) of finding id as one undo record "SkripsiKit:
' perbaikan EYD". Track Changes stays as the user set it (a tracked replacement by the user). False when
' the finding is gone, stale (dropped, F8 final), has no such suggestion or may not be fixed (field,
' content control, OMath, placeholder, more than one seg). A protected document shows
' msg.eyd.applyProtected and changes nothing (F41). Afterwards the paragraph is re-checked directly,
' the selection sits collapsed at the end of the changed text, and EydScheduleTick runs once after
' gEydBusy is cleared (R3).
Public Function SK_EYD_Apply(ByVal id As String, Optional ByVal saranIndex As Long = 0) As Boolean
    Dim f As Object, doc As Document, it As Object, undoOpen As Boolean, changed As Boolean, ok As Boolean
    Dim story As String, x As Long, y As Long, rep As String, fEnd As Long, delta As Long
    Dim edits As Collection, touched As Object
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    Set doc = DocOf(f)
    If doc Is Nothing Then Exit Function
    If doc.ProtectionType <> wdNoProtection Then
        Notify T("msg.eyd.applyProtected")
        Exit Function
    End If
    gEydBusy = True
    On Error GoTo Fail
    story = CStr(f("story"))
    Set it = EntryOf(doc, f)
    If FixPlan(doc, f, saranIndex, x, y, rep, fEnd) Then
        undoOpen = BeginUndo(UNDO_NAME)
        FailPoint "eyd.apply"
        delta = DoFix(doc, story, x, y, rep)
        changed = True
        If undoOpen Then EndUndo
        undoOpen = False
        ok = True
        DropFinding doc, f
        Set edits = New Collection
        edits.Add Array(Left$(story, 1), x, delta)
        Set touched = NewDict()
        If Not it Is Nothing Then Set touched(CStr(ObjPtr(it))) = it
        UpdateModel doc, edits, touched
        SelectAt doc, story, fEnd + delta
    End If
Done:
    gEydBusy = False
    SK_EYD_Apply = ok
    If ok Then EydScheduleTick
    Exit Function
Fail:
    WriteLog "ERROR EYD: Terapkan stopped (" & Err.Number & " " & Err.Description & ")"
    ok = False
    Resume Rollback
Rollback:
    On Error Resume Next
    If undoOpen Then EndUndo
    If changed Then doc.Undo 1
    GoTo Done
End Function

' The edit of finding f with suggestion k, checked right before it is made (F8 final, panel extra):
' f resolves (its range text equals teks), lies inside one seg of its paragraph with no placeholder,
' and its range holds no field, content control or OMath. Only the part between the common prefix and
' suffix of teks and the suggestion changes: story range [x, y) gets rep (y = x: a pure insertion,
' which must follow a visible char of the same seg; rep = "": a deletion, TD-01). Neither end may sit
' inside a field result. fEnd = the end of f's range. A finding that fails is dropped (no edit).
Private Function FixPlan(ByVal doc As Document, ByVal f As Object, ByVal k As Long, ByRef x As Long, _
                         ByRef y As Long, ByRef rep As String, ByRef fEnd As Long) As Boolean
    Dim it As Object, r As Range, s As String, p As Long, q As Long, story As String
    If Not SaranAt(f, k, s) Then Exit Function          ' no such suggestion: the finding stays
    On Error GoTo Refuse
    Set it = EntryOf(doc, f)
    If it Is Nothing Then GoTo Refuse
    Set r = EydResolve(doc, f)                          ' drops f on a mismatch
    If r Is Nothing Then Exit Function
    If Not FixAllowed(it, f) Then GoTo Refuse
    If r.Fields.Count > 0 Or r.ContentControls.Count > 0 Or r.OMaths.Count > 0 Then GoTo Refuse
    CommonEnds CStr(f("teks")), s, p, q
    x = r.Start + p
    y = r.End - q
    rep = Mid$(s, p + 1, Len(s) - p - q)
    If x = y Then
        If Len(rep) = 0 Then GoTo Refuse                ' teks equals the suggestion: nothing to do
        If Not InsertAllowed(it, CLng(f("paraOffset")) + p, x) Then GoTo Refuse
    End If
    story = CStr(f("story"))
    If InFieldResult(doc, story, x) Then GoTo Refuse
    If InFieldResult(doc, story, y) Then GoTo Refuse
    fEnd = r.End
    FixPlan = True
    Exit Function
Refuse:
    DropFinding doc, f
    FixPlan = False
End Function

' Sets story range [x, y) to rep; the story's length change (under Track Changes the deleted text stays).
Private Function DoFix(ByVal doc As Document, ByVal story As String, ByVal x As Long, ByVal y As Long, _
                       ByVal rep As String) As Long
    Dim r As Range, before As Long
    before = StoryEnd(doc, story)
    Set r = StoryRange(doc, story, x, y)
    If r Is Nothing Then Err.Raise 5, "DoFix", "range " & x & "-" & y & " not found"
    r.Text = rep
    DoFix = StoryEnd(doc, story) - before
End Function

' Suggestion k (0-based) of f as text; False when there is none (saran [] = message only).
Private Function SaranAt(ByVal f As Object, ByVal k As Long, ByRef s As String) As Boolean
    Dim c As Object
    If Not f.Exists("saran") Then Exit Function
    If Not IsObject(f("saran")) Then Exit Function
    Set c = f("saran")
    If TypeName(c) <> "Collection" Then Exit Function
    If k < 0 Or k >= c.Count Then Exit Function
    If IsObject(c(k + 1)) Then Exit Function
    s = CStr(c(k + 1))
    SaranAt = True
End Function

' Task 22 rule: the span of f lies inside ONE seg of its paragraph and its engine text holds no
' placeholder (U+FFFC). An empty span may also sit at the end of a seg.
Private Function FixAllowed(ByVal it As Object, ByVal f As Object) As Boolean
    Dim g() As String, h() As String, i As Long, off As Long, n As Long, t As Long, L As Long
    off = CLng(f("paraOffset"))
    n = CLng(f("panjang"))
    If off < 0 Or n < 0 Or off + n > Len(CStr(it("text"))) Then Exit Function
    If n > 0 Then
        If InStr(Mid$(CStr(it("text")), off + 1, n), ChrW$(OBJ_CHAR)) > 0 Then Exit Function
    End If
    g = Split(CStr(it("segs")), ";")
    For i = 0 To UBound(g)
        If Len(g(i)) > 0 Then
            h = Split(g(i), ":")
            t = CLng(h(0))
            L = CLng(h(2))
            If off >= t And off + n <= t + L Then
                FixAllowed = True
                Exit Function
            End If
        End If
    Next i
End Function

' A pure insertion at engine offset io (story position pos) lands right after the visible char before
' it, never inside deleted, hidden or skipped text that the engine text leaves out (Task 22 review note):
' io = 0 only at the paragraph start; otherwise char io - 1 must end exactly at pos.
Private Function InsertAllowed(ByVal it As Object, ByVal io As Long, ByVal pos As Long) As Boolean
    If io <= 0 Then
        InsertAllowed = (pos = CLng(it("start")))
    Else
        InsertAllowed = (EydDocPosEnd(it, io - 1) = pos)
    End If
End Function

' Lengths of the common prefix p and suffix q of a and b (p + q never exceeds the shorter one).
Private Sub CommonEnds(ByVal a As String, ByVal b As String, ByRef p As Long, ByRef q As Long)
    Dim m As Long
    m = Len(a)
    If Len(b) < m Then m = Len(b)
    p = 0
    Do While p < m
        If Mid$(a, p + 1, 1) <> Mid$(b, p + 1, 1) Then Exit Do
        p = p + 1
    Loop
    q = 0
    Do While q < m - p
        If Mid$(a, Len(a) - q, 1) <> Mid$(b, Len(b) - q, 1) Then Exit Do
        q = q + 1
    Loop
End Sub

' True when story position pos lies inside a field result (or cannot be read: refuse).
Private Function InFieldResult(ByVal doc As Document, ByVal story As String, ByVal pos As Long) As Boolean
    Dim r As Range
    InFieldResult = True
    On Error GoTo Fail
    Set r = StoryRange(doc, story, pos, pos)
    If r Is Nothing Then Exit Function
    InFieldResult = CBool(r.Information(WD_IN_FIELD_RESULT))
Fail:
End Function

Private Function StoryEnd(ByVal doc As Document, ByVal story As String) As Long
    Select Case Left$(story, 1)
    Case "f": StoryEnd = doc.StoryRanges(wdFootnotesStory).End
    Case "e": StoryEnd = doc.StoryRanges(wdEndnotesStory).End
    Case Else: StoryEnd = doc.StoryRanges(wdMainTextStory).End
    End Select
End Function

' R3: the cursor stays at the changed text (collapsed at pos).
Private Sub SelectAt(ByVal doc As Document, ByVal story As String, ByVal pos As Long)
    Dim r As Range
    On Error Resume Next
    Set r = StoryRange(doc, story, pos, pos)
    If Not r Is Nothing Then r.Select
End Sub

' The open document f was found in (its model key); Nothing when it is closed.
Private Function DocOf(ByVal f As Object) As Document
    Dim d As Document
    If Not f.Exists("docKey") Then Exit Function
    On Error Resume Next
    For Each d In Documents
        If d.FullName = CStr(f("docKey")) Then
            Set DocOf = d
            Exit Function
        End If
    Next d
End Function

' ---------- keeping the model valid after an edit ----------

' edits: Array(story kind "m" / "f" / "e", story position of the edit, length change). Every entry of the
' same story kind that starts after an edit moves by its change; the touched entries (ObjPtr -> entry)
' are then re-checked from the document. Errors are logged: the model may then be stale, and
' EydResolve's text check keeps any later edit safe.
Private Sub UpdateModel(ByVal doc As Document, ByVal edits As Collection, ByVal touched As Object)
    Dim m As Object, it As Variant, e As Variant, s As Long, k As Variant
    On Error GoTo Fail
    Set m = ModelOf(doc)
    If m Is Nothing Then Exit Sub
    If edits.Count > 0 Then
        For Each it In m("entries")
            s = 0
            For Each e In edits
                If e(0) = Left$(CStr(it("story")), 1) And e(1) < CLng(it("start")) Then s = s + e(2)
            Next e
            If s <> 0 Then ShiftEntry it, s
        Next it
    End If
    For Each k In touched.Keys
        ReCheckEntry doc, m, touched(k)
    Next k
    RebuildIdx m
    Exit Sub
Fail:
    WriteLog "WARN  EYD: model not updated after an edit (" & Err.Number & " " & Err.Description & ")"
End Sub

Private Sub ShiftEntry(ByVal it As Object, ByVal s As Long)
    Dim f As Variant
    it("start") = CLng(it("start")) + s
    it("end") = CLng(it("end")) + s
    it("segs") = ShiftList(CStr(it("segs")), s, 1, -1)
    it("ph") = ShiftList(CStr(it("ph")), s, 1, 2)
    For Each f In it("findings")
        f("paraStart") = it("start")
    Next f
End Sub

' "a:b:c;..." with fields i1 and i2 (0-based; -1 = none) moved by s.
Private Function ShiftList(ByVal v As String, ByVal s As Long, ByVal i1 As Long, ByVal i2 As Long) As String
    Dim g() As String, h() As String, i As Long, out As String
    If Len(v) = 0 Then Exit Function
    g = Split(v, ";")
    For i = 0 To UBound(g)
        If Len(g(i)) > 0 Then
            h = Split(g(i), ":")
            h(i1) = CStr(CLng(h(i1)) + s)
            If i2 >= 0 Then h(i2) = CStr(CLng(h(i2)) + s)
            out = out & Join(h, ":") & ";"
        End If
    Next i
    ShiftList = out
End Function

Private Sub RebuildIdx(ByVal m As Object)
    Dim d As Object, it As Variant, key As String
    Set d = NewDict()
    For Each it In m("entries")
        key = EntryKey(CStr(it("story")), CLng(it("start")))
        If Not d.Exists(key) Then Set d(key) = it
    Next it
    Set m("idx") = d
End Sub

' Re-reads the paragraph of entry it (EydParagraphAt, F12) and re-checks it with the TD-03 state it had in
' the full check; the entry Dictionary is updated in place (it stays in entries and idx).
Private Sub ReCheckEntry(ByVal doc As Document, ByVal m As Object, ByVal it As Object)
    Dim f As Variant, r As Range, cur As Object, k As Variant, ctx As Object, scan As Object
    Dim found As Collection, sink As New Collection
    For Each f In it("findings")
        If mById.Exists(CStr(f("id"))) Then mById.Remove CStr(f("id"))
    Next f
    Set it("findings") = New Collection
    Set r = StoryRange(doc, CStr(it("story")), CLng(it("start")), CLng(it("start")))
    If Not r Is Nothing Then Set cur = EydParagraphAt(doc, r, CStr(m("lang")))
    If cur Is Nothing Then                              ' the paragraph is empty now
        it("text") = ""
        it("segs") = ""
        it("ph") = ""
        it("ital") = ""
        it("paraKey") = TextHash("")
        Exit Sub
    End If
    For Each k In Array("story", "start", "end", "text", "segs", "ph", "ital", "npWords", "lang", "langWords", _
                        "zone", "skipWhy", "headingLevel", "headingCase")
        If cur.Exists(k) Then it(k) = cur(k)
    Next k
    it("paraKey") = TextHash(CStr(it("text")))
    If it("zone") = "skip" Or Len(it("text")) = 0 Then Exit Sub
    Set scan = EydNewScanState()
    If it.Exists("scanIn") Then scan("td03Block") = CBool(it("scanIn"))
    Set ctx = NewDict()
    ctx("zone") = it("zone")
    ctx("headingCase") = it("headingCase")
    Set ctx("scan") = scan
    Set ctx("captionLabels") = RunLabels(doc)
    Set ctx("doc") = doc
    Set ctx("ignore") = IgnoreKeys(doc)
    ctx("words") = 0
    ctx("ragam") = 0
    Set found = EydCheckText(CStr(it("text")), ctx)
    it("words") = CLng(ctx("words"))
    it("ragam") = CLng(ctx("ragam"))
    TakeFindings doc, it, found, True, sink, ctx("ignore")
End Sub

' ---------- Terapkan semua yang aman (Task 24) ----------

' The A findings of doc's model that apply-safe would change, in apply order (end to start of each
' story): not lowered for mixed formatting, with a suggestion, fixable by the Task 22 rule. only =
' Nothing for every entry, else a Dictionary ObjPtr -> entry.
Private Function SafeFindings(ByVal doc As Document, ByVal only As Object) As Collection
    Dim m As Object, it As Variant, f As Variant, s As String, a As Long, b As Long, n As Long
    Dim keys() As Double, objs() As Object, i As Long, j As Long, kv As Double, ov As Object
    Dim out As New Collection
    Set SafeFindings = out
    Set m = ModelOf(doc)
    If m Is Nothing Then Exit Function
    ReDim keys(1 To 16)
    ReDim objs(1 To 16)
    For Each it In m("entries")
        If only Is Nothing Then
        ElseIf Not only.Exists(CStr(ObjPtr(it))) Then
            GoTo NextEntry
        End If
        For Each f In it("findings")
            If f("kategori") = "A" And Not CBool(f("campur")) Then
                If SaranAt(f, 0, s) Then
                    If FixAllowed(it, f) Then
                        If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
                            n = n + 1
                            If n > UBound(keys) Then
                                ReDim Preserve keys(1 To n * 2)
                                ReDim Preserve objs(1 To n * 2)
                            End If
                            keys(n) = StoryRank(CStr(f("story"))) * 10000000000# + a
                            Set objs(n) = f
                        End If
                    End If
                End If
            End If
        Next f
NextEntry:
    Next it
    For i = 2 To n                                      ' insertion sort, descending
        kv = keys(i)
        Set ov = objs(i)
        j = i - 1
        Do While j >= 1
            If keys(j) >= kv Then Exit Do
            keys(j + 1) = keys(j)
            Set objs(j + 1) = objs(j)
            j = j - 1
        Loop
        keys(j + 1) = kv
        Set objs(j + 1) = ov
    Next i
    For i = 1 To n
        out.Add objs(i)
    Next i
End Function

Private Function StoryRank(ByVal story As String) As Long
    Select Case Left$(story, 1)
    Case "f": StoryRank = 1
    Case "e": StoryRank = 2
    End Select
End Function

' R2, P13: may "Terapkan semua yang aman" run on doc? In this order: Word 2010 or newer (no UndoRecord
' before), not protected, not co-authored; with Track Changes on and asTracked False the user is asked
' (n = the number of findings in the list). False: why holds the message, or "" when the user said No.
' Called with two arguments (the panel, Task 31) the question is left out.
Public Function ApplySafeAllowed(ByVal doc As Document, ByRef why As String, _
                                 Optional ByVal asTracked As Boolean = True, Optional ByVal n As Long = 0) As Boolean
    why = ""
    If WordVersion() < 14 Then
        why = T("msg.eyd.batch2007")
        Exit Function
    End If
    If doc.ProtectionType <> wdNoProtection Then
        why = T("msg.eyd.batchProtected")
        Exit Function
    End If
    If CoAuthors(doc) > 1 Then
        why = T("msg.eyd.batchCoauthor")
        Exit Function
    End If
    If doc.TrackRevisions And Not asTracked Then
        If Not Ask(T("msg.eyd.batchTracked", n)) Then Exit Function
    End If
    ApplySafeAllowed = True
End Function

Private Function WordVersion() As Long
    If mFakeVer > 0 Then
        WordVersion = mFakeVer
    Else
        WordVersion = CLng(Val(Application.Version))
    End If
End Function

' Authors editing doc together (late bound, Word 2010+); an error means not co-authored.
Private Function CoAuthors(ByVal doc As Document) As Long
    Dim o As Object
    If mFakeCoauthOn Then
        CoAuthors = mFakeCoauth
        Exit Function
    End If
    On Error Resume Next
    Set o = doc
    CoAuthors = o.CoAuthoring.Authors.Count
    If Err.Number <> 0 Then CoAuthors = 0
End Function

' Applies the SK_EYD_SafeList findings of the active document end to start, each re-verified right
' before its replacement (a finding that fails is skipped and not counted). Findings that overlap one
' already applied are taken again after their paragraph is re-checked, at most SAFE_PASSES passes.
' Everything is one undo record. asTracked: the changes become revisions by "SkripsiKit EYD" (the user
' name is kept in eyd.pendingUserName until it is back, EydInit). Returns the number applied, or -1
' when blocked or cancelled (ApplySafeAllowed; the reason is in SK_LastMessage) or when it failed: then
' the undo record is reverted (the text is exactly as before), msg.eyd.batchFailed is shown, and the
' user name and Track Changes are restored.
Public Function SK_EYD_ApplySafe(ByVal asTracked As Boolean) As Long
    Dim doc As Document, todo As Collection, why As String, applied As Long, pass As Long
    Dim undoOpen As Boolean, changed As Boolean, swapped As Boolean, oldUser As String, oldTrack As Boolean
    Dim trackSet As Boolean, edits As Collection, spans As Collection, redo As Object, touched As Object
    Dim f As Variant, it As Object, a As Long, b As Long, x As Long, y As Long, rep As String, fEnd As Long
    Dim story As String, delta As Long, failed As Boolean, localSet As Boolean
    SK_EYD_ApplySafe = -1
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    If Documents.Count = 0 Then Exit Function
    Set doc = ActiveDocument
    Set todo = SafeFindings(doc, Nothing)
    If Not ApplySafeAllowed(doc, why, asTracked, todo.Count) Then
        If Len(why) > 0 Then Notify why
        Exit Function
    End If
    If todo.Count = 0 Then
        SK_EYD_ApplySafe = 0
        Exit Function
    End If
    gEydBusy = True
    On Error GoTo Fail
    oldTrack = doc.TrackRevisions
    If asTracked Then
        oldUser = Application.UserName
        SetEydSetting "pendingUserName", oldUser
        swapped = True
        localSet = UseLocalUserInfo()                   ' else a signed-in Office account is the author
        Application.UserName = USER_EYD
        trackSet = True
        doc.TrackRevisions = True
    End If
    undoOpen = BeginUndo(UNDO_NAME)
    FailPoint "eyd.applysafe"
    For pass = 1 To SAFE_PASSES
        Set edits = New Collection
        Set spans = New Collection
        Set redo = NewDict()
        Set touched = NewDict()
        For Each f In todo
            Set it = EntryOf(doc, f)
            If Not it Is Nothing Then
                If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
                    story = CStr(f("story"))
                    If Overlaps(spans, Left$(story, 1), a, b) Then
                        Set redo(CStr(ObjPtr(it))) = it
                    ElseIf FixPlan(doc, f, 0, x, y, rep, fEnd) Then
                        delta = DoFix(doc, story, x, y, rep)
                        changed = True
                        applied = applied + 1
                        spans.Add Array(Left$(story, 1), a, b)
                        edits.Add Array(Left$(story, 1), x, delta)
                        Set touched(CStr(ObjPtr(it))) = it
                        DropFinding doc, f
                        If applied = 2 Then FailPoint "eyd.applysafe.after2"
                    End If
                End If
            End If
        Next f
        UpdateModel doc, edits, touched
        If redo.Count = 0 Then Exit For
        Set todo = SafeFindings(doc, redo)
        If todo.Count = 0 Then Exit For
    Next pass
    If undoOpen Then EndUndo
    undoOpen = False
    SK_EYD_ApplySafe = applied
    GoTo Restore
Fail:
    WriteLog "ERROR EYD: Terapkan semua yang aman stopped after " & applied & " (" & Err.Number & " " & _
             Err.Description & "); reverted"
    failed = True
    Resume Restore
Restore:
    On Error Resume Next
    If failed Then
        If undoOpen Then EndUndo
        If changed Then doc.Undo 1
    End If
    If trackSet Then doc.TrackRevisions = oldTrack
    If swapped Then
        Application.UserName = oldUser
        SetEydSetting "pendingUserName", ""
    End If
    If localSet Then RestoreLocalUserInfo
    gEydBusy = False
    If failed Then
        SK_EYD_ApplySafe = -1
        Notify T("msg.eyd.batchFailed", applied), True
        If changed Then EydCheckDocument doc             ' the undo made the updated model stale: rebuild it
    ElseIf applied > 0 Then
        EydScheduleTick
    End If
End Function

Private Function Overlaps(ByVal spans As Collection, ByVal kind As String, ByVal a As Long, ByVal b As Long) As Boolean
    Dim s As Variant
    For Each s In spans
        If s(0) = kind Then
            If a < s(2) And s(1) < b Then Overlaps = True: Exit Function
        End If
    Next s
End Function

' JSON array of the findings SK_EYD_ApplySafe would change in the active document, in apply order:
' [{id, aturan, teks, saran, story, mulai, panjang}] (saran = the first suggestion; story positions).
Public Function SK_EYD_SafeList() As String
    Dim out As New Collection, f As Variant, d As Object, it As Object, a As Long, b As Long, s As String
    If Documents.Count > 0 Then
        For Each f In SafeFindings(ActiveDocument, Nothing)
            Set d = NewDict()
            d("id") = f("id")
            d("aturan") = f("aturan")
            d("teks") = f("teks")
            SaranAt f, 0, s
            d("saran") = s
            d("story") = f("story")
            Set it = EntryOf(ActiveDocument, f)
            If Not it Is Nothing Then
                If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
                    d("mulai") = a
                    d("panjang") = b - a
                End If
            End If
            out.Add d
        Next f
    End If
    SK_EYD_SafeList = JsonConverter.ConvertToJson(out)
End Function

' Word 2013+ takes the revision author from the signed-in Office account unless "Always use these
' values regardless of sign in" (Options.UseLocalUserInfo) is on. A tracked apply-safe turns it on;
' True = it was off, and eyd.pendingUseLocal = "off" keeps that until RestoreLocalUserInfo. False when
' it was on already or does not exist (Word 2010).
Private Function UseLocalUserInfo() As Boolean
    Dim o As Object
    On Error GoTo Fail
    Set o = Application.Options
    If o.UseLocalUserInfo Then Exit Function
    SetEydSetting "pendingUseLocal", "off"
    o.UseLocalUserInfo = True
    UseLocalUserInfo = True
    Exit Function
Fail:
    UseLocalUserInfo = False
End Function

Private Sub RestoreLocalUserInfo()
    Dim o As Object
    On Error Resume Next
    Set o = Application.Options
    o.UseLocalUserInfo = False
    If Err.Number = 0 Then SetEydSetting "pendingUseLocal", ""
End Sub

' Startup: the user name (and the "always use these values" option) left by an apply-safe that never
' finished (Word closed or crashed meanwhile) is put back.
Public Sub EydInit()
    Dim v As Variant
    On Error GoTo Fail
    v = EydSetting("pendingUserName")
    If VarType(v) = vbString Then
        If Len(v) > 0 Then
            Application.UserName = CStr(v)
            SetEydSetting "pendingUserName", ""
            WriteLog "INFO  EYD: user name restored after an unfinished apply-safe"
        End If
    End If
    v = EydSetting("pendingUseLocal")
    If VarType(v) = vbString Then
        If v = "off" Then RestoreLocalUserInfo
    End If
    Exit Sub
Fail:
    WriteLog "WARN  EYD: user name not restored (" & Err.Number & " " & Err.Description & ")"
End Sub

' TEMP stub (F22): Task 27 schedules the next live tick here.
Public Sub EydScheduleTick()
    ' TEMP stub: replaced by Task 27
End Sub

' ---------- Abaikan, kamus saya, rules (Task 24) ----------

' Abaikan (allInDoc False): this finding at this place, kept as {r, t, c} (c = 20 chars left | 20 chars
' right of it in the paragraph). Abaikan semua (True): the rule on this text everywhere, {r, t} with t
' lower case. Both are written at once into the DocVar SkripsiKit.EYD.Ignore and leave the model now.
Public Function SK_EYD_Ignore(ByVal id As String, ByVal allInDoc As Boolean) As Boolean
    Dim f As Object, doc As Document, it As Object, st As Object, e As Object, lst As Collection
    Dim rule As String, tx As String, c As String
    If gEydBusy Then
        Notify T("msg.eyd.busy")
        Exit Function
    End If
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    Set doc = DocOf(f)
    If doc Is Nothing Then Exit Function
    gEydBusy = True
    On Error GoTo Fail
    rule = UCase$(CStr(f("aturan")))
    tx = LCase$(Trim$(CStr(f("teks"))))
    Set st = IgnoreStore(doc)
    Set e = NewDict()
    e("r") = rule
    e("t") = tx
    If allInDoc Then
        Set lst = st("all")
        If Not HasIgnore(lst, rule, tx, "", False) Then lst.Add e
    Else
        Set it = EntryOf(doc, f)
        If it Is Nothing Then GoTo Done
        c = IgnoreContext(CStr(it("text")), CLng(f("paraOffset")), CLng(f("panjang")))
        e("c") = c
        Set lst = st("one")
        If Not HasIgnore(lst, rule, tx, c, True) Then lst.Add e
    End If
    SetDocVar doc, IGNORE_VAR, JsonConverter.ConvertToJson(st)
    If DocVar(doc, IGNORE_VAR) = JsonConverter.ConvertToJson(st) Then
        If allInDoc Then
            DropMatching doc.FullName, rule, True, tx, False
        Else
            DropFinding doc, f
        End If
        SK_EYD_Ignore = True
    End If
Done:
    gEydBusy = False
    Exit Function
Fail:
    WriteLog "ERROR EYD: Abaikan stopped (" & Err.Number & " " & Err.Description & ")"
    Resume Done
End Function

' The DocVar SkripsiKit.EYD.Ignore of doc as {"v":1,"one":[...],"all":[...]} (new when absent or broken).
Private Function IgnoreStore(ByVal doc As Document) As Object
    Dim s As String, d As Object
    s = DocVar(doc, IGNORE_VAR)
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
    If Not d.Exists("one") Then Set d("one") = New Collection
    If TypeName(d("one")) <> "Collection" Then Set d("one") = New Collection
    If Not d.Exists("all") Then Set d("all") = New Collection
    If TypeName(d("all")) <> "Collection" Then Set d("all") = New Collection
    Set IgnoreStore = d
End Function

Private Function HasIgnore(ByVal lst As Collection, ByVal rule As String, ByVal tx As String, ByVal c As String, _
                           ByVal withCtx As Boolean) As Boolean
    Dim e As Variant
    For Each e In lst
        If withCtx Then
            If IgnoreKeyOf(e, True) = rule & "|" & tx & "|" & c Then HasIgnore = True: Exit Function
        ElseIf IgnoreKeyOf(e, False) = rule & "|" & tx Then
            HasIgnore = True: Exit Function
        End If
    Next e
End Function

' "RULE|text" of an all entry, "RULE|text|context" of a one entry; "" when the entry is malformed.
Private Function IgnoreKeyOf(ByVal e As Variant, ByVal withCtx As Boolean) As String
    If Not IsObject(e) Then Exit Function
    If TypeName(e) <> "Dictionary" Then Exit Function
    If Not (e.Exists("r") And e.Exists("t")) Then Exit Function
    If IsObject(e("r")) Or IsObject(e("t")) Then Exit Function
    IgnoreKeyOf = UCase$(CStr(e("r"))) & "|" & LCase$(Trim$(CStr(e("t"))))
    If withCtx Then
        If Not e.Exists("c") Then IgnoreKeyOf = "": Exit Function
        If IsObject(e("c")) Then IgnoreKeyOf = "": Exit Function
        IgnoreKeyOf = IgnoreKeyOf & "|" & CStr(e("c"))
    End If
End Function

' The ignore keys of doc for ctx("ignore"): "RULE|text" (Abaikan semua; the engine filter drops these)
' and "RULE|text|context" (Abaikan; TakeFindings drops these per occurrence).
Public Function IgnoreKeys(ByVal doc As Document) As Object
    Dim d As Object, st As Object, e As Variant, k As String
    Set d = NewDict()
    Set IgnoreKeys = d
    On Error GoTo Fail
    Set st = IgnoreStore(doc)
    For Each e In st("all")
        k = IgnoreKeyOf(e, False)
        If Len(k) > 0 Then d(k) = True
    Next e
    For Each e In st("one")
        k = IgnoreKeyOf(e, True)
        If Len(k) > 0 Then d(k) = True
    Next e
    Exit Function
Fail:
    WriteLog "WARN  EYD: ignore list unreadable (" & Err.Number & " " & Err.Description & ")"
End Function

' IGNORE_CTX chars left of the span, "|", IGNORE_CTX chars right of it, in the paragraph's engine text.
Private Function IgnoreContext(ByVal text As String, ByVal off As Long, ByVal n As Long) As String
    Dim a As Long
    a = off - IGNORE_CTX
    If a < 0 Then a = 0
    IgnoreContext = Mid$(text, a + 1, off - a) & "|" & Mid$(text, off + n + 1, IGNORE_CTX)
End Function

Private Function IgnoredHere(ByVal ign As Object, ByVal it As Object, ByVal f As Object) As Boolean
    If ign Is Nothing Then Exit Function
    If ign.Count = 0 Then Exit Function
    IgnoredHere = ign.Exists(UCase$(CStr(f("aturan"))) & "|" & LCase$(Trim$(CStr(f("teks")))) & "|" & _
                             IgnoreContext(CStr(it("text")), CLng(f("mulai")), CLng(f("panjang"))))
End Function

' Kamus saya: the finding's word is correct from now on (kamus-saya.tsv, every document); the word
' findings on it leave every model.
Public Sub SK_EYD_AddToDict(ByVal id As String)
    Dim f As Object, w As String
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Sub
    w = LCase$(Trim$(CStr(f("teks"))))
    If Len(w) = 0 Then Exit Sub
    AddKamusSaya w
    DropMatching "", "", True, w, True
End Sub

' Rule off: ruleId joins eyd.disabledRules (once); its findings leave every model. eyd.enableRules
' turns it on again.
Public Sub SK_EYD_DisableRule(ByVal ruleId As String)
    Dim c As Collection, seen As Object, id As String
    id = Trim$(ruleId)
    If Len(id) = 0 Then Exit Sub
    Set seen = NewDict()
    Set c = IdList("disabledRules", seen)
    If Not seen.Exists(UCase$(id)) Then
        c.Add id
        SetEydSetting "disabledRules", c
    End If
    DropMatching "", UCase$(id), False, "", False
End Sub

' F48, eyd.enableRules: one question listing eyd.disabledRules, and on a second line the defaultOff
' rules that are not in eyd.enabledRules; Yes clears disabledRules and adds those to enabledRules.
Private Sub EnableRules()
    Dim dis As String, offIds As New Collection, offList As String, en As Object, v As Variant
    Dim c As Collection, msg As String
    Set c = IdList("disabledRules", Nothing)
    For Each v In c
        If Len(dis) > 0 Then dis = dis & ", "
        dis = dis & CStr(v)
    Next v
    Set en = NewDict()
    Set c = IdList("enabledRules", en)
    For Each v In EydDefaultOffRules()
        If Not en.Exists(UCase$(CStr(v))) Then
            offIds.Add CStr(v)
            If Len(offList) > 0 Then offList = offList & ", "
            offList = offList & CStr(v)
        End If
    Next v
    If Len(dis) = 0 And offIds.Count = 0 Then
        Notify T("msg.eyd.nothingToEnable")
        Exit Sub
    End If
    If Len(dis) = 0 Then dis = "-"
    msg = T("msg.eyd.enableRules", dis)
    If offIds.Count > 0 Then msg = msg & vbCr & T("msg.eyd.enableRulesDefaultOff", offList)
    If Not Ask(msg) Then Exit Sub
    SetEydSetting "disabledRules", New Collection
    If offIds.Count > 0 Then
        For Each v In offIds
            c.Add CStr(v)
        Next v
        SetEydSetting "enabledRules", c
    End If
End Sub

' A copy of the settings id list eyd.<name> (trimmed, non-empty strings); seen (when given) gets each
' id in upper case.
Private Function IdList(ByVal name As String, ByVal seen As Object) As Collection
    Dim c As New Collection, lst As Object, v As Variant
    Set IdList = c
    If Not IsObject(EydSetting(name)) Then Exit Function
    Set lst = EydSetting(name)
    If TypeName(lst) <> "Collection" Then Exit Function
    For Each v In lst
        If Not IsObject(v) Then
            If Len(Trim$(CStr(v))) > 0 Then
                c.Add Trim$(CStr(v))
                If Not seen Is Nothing Then seen(UCase$(Trim$(CStr(v)))) = True
            End If
        End If
    Next v
End Function

' Drops findings from the models (onlyDoc "" = every model): rule "" = any rule; byText: the lower text
' must equal lowText; wordRules: only word rules (kamus saya).
Private Sub DropMatching(ByVal onlyDoc As String, ByVal rule As String, ByVal byText As Boolean, _
                         ByVal lowText As String, ByVal wordRules As Boolean)
    Dim k As Variant, it As Variant, f As Variant, gone As Collection, hit As Boolean
    EnsureState
    For Each k In mModels.Keys
        If Len(onlyDoc) = 0 Or CStr(k) = onlyDoc Then
            For Each it In mModels(k)("entries")
                Set gone = New Collection
                For Each f In it("findings")
                    hit = True
                    If Len(rule) > 0 Then hit = (UCase$(CStr(f("aturan"))) = rule)
                    If hit And byText Then hit = (LCase$(Trim$(CStr(f("teks")))) = lowText)
                    If hit And wordRules Then hit = EydIsWordRule(UCase$(CStr(f("aturan"))))
                    If hit Then gone.Add f
                Next f
                For Each f In gone
                    it("findings").Remove CStr(f("id"))
                    If mById.Exists(CStr(f("id"))) Then mById.Remove CStr(f("id"))
                Next f
            Next it
        End If
    Next k
End Sub

' ---------- test hooks ----------

' R3: the busy flag (Task 27's tick and handlers return while it is set)
Public Function SK_EYD_Busy() As Boolean
    SK_EYD_Busy = gEydBusy
End Function

Public Sub SK_EYD_SetBusy(ByVal v As Boolean)
    gEydBusy = v
End Sub

' Counts an event for SK_EYD_Counters (bubbleShows, ticksRun, ticksScheduled; Tasks 27 and 28).
Public Sub EydCount(ByVal name As String)
    If mCounters Is Nothing Then SK_EYD_ResetCounters
    If mCounters.Exists(name) Then mCounters(name) = mCounters(name) + 1 Else mCounters(name) = 1
End Sub

Public Sub SK_EYD_ResetCounters()
    Set mCounters = NewDict()
    mCounters("bubbleShows") = 0
    mCounters("ticksRun") = 0
    mCounters("ticksScheduled") = 0
End Sub

' JSON {bubbleShows, ticksRun, ticksScheduled}
Public Function SK_EYD_Counters() As String
    If mCounters Is Nothing Then SK_EYD_ResetCounters
    SK_EYD_Counters = JsonConverter.ConvertToJson(mCounters)
End Function

' P13: the Word version ApplySafeAllowed sees (0 = Application.Version)
Public Sub SK_EYD_SetFakeVersion(ByVal v As Long)
    mFakeVer = v
End Sub

' R2: the co-author count ApplySafeAllowed sees (-1 = the document's own)
Public Sub SK_EYD_SetFakeCoauthors(ByVal n As Long)
    mFakeCoauthOn = (n >= 0)
    mFakeCoauth = n
End Sub

' JSON {ms, complete, langOffer, skipped, findings}; each finding with story positions mulai / panjang,
' plus story, paraStart, paraOffset, paraKey and the engine keys.
Public Function SK_EYD_CheckDoc() As String
    Dim res As Object, out As Object, list As New Collection, f As Variant
    Set res = EydCheckDocument(ActiveDocument)
    Set out = NewDict()
    If res Is Nothing Then
        SK_EYD_CheckDoc = "null"
        Exit Function
    End If
    out("ms") = res("ms")
    out("complete") = res("complete")
    out("langOffer") = res("langOffer")
    Set out("skipped") = res("skipped")
    For Each f In res("findings")
        list.Add FindingView(ActiveDocument, f)
    Next f
    Set out("findings") = list
    SK_EYD_CheckDoc = JsonConverter.ConvertToJson(out)
End Function

Private Function FindingView(ByVal doc As Document, ByVal f As Object) As Object
    Dim d As Object, k As Variant, it As Object, a As Long, b As Long
    Set d = NewDict()
    For Each k In f.Keys
        If IsObject(f(k)) Then Set d(k) = f(k) Else d(k) = f(k)
    Next k
    Set it = EntryOf(doc, f)
    If Not it Is Nothing Then
        If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
            d("mulai") = a
            d("panjang") = b - a
        End If
    End If
    Set FindingView = d
End Function

' JSON of the model finding id ("null" when it is not in the model)
Public Function SK_EYD_FindingJson(ByVal id As String) As String
    Dim f As Object
    Set f = EydFinding(id)
    If f Is Nothing Then SK_EYD_FindingJson = "null" Else SK_EYD_FindingJson = JsonConverter.ConvertToJson(f)
End Function

' JSON {ok, id, relocated, start, end, story (StoryType), text, fields} of EydResolve on finding id of
' the active document; relocate = True re-checks once (EydRelocate) when the range is stale.
Public Function SK_EYD_ResolveJson(ByVal id As String, Optional ByVal relocate As Boolean = False) As String
    Dim f As Object, g As Object, r As Range, d As Object
    Set d = NewDict()
    d("ok") = False
    d("id") = id
    d("relocated") = False
    Set f = EydFinding(id)
    If Not f Is Nothing Then
        Set r = EydResolve(ActiveDocument, f)
        If r Is Nothing And relocate Then
            Set g = EydRelocate(ActiveDocument, f)
            If Not g Is Nothing Then
                Set r = EydResolve(ActiveDocument, g)
                d("id") = g("id")
                d("relocated") = True
            End If
        End If
    End If
    If Not r Is Nothing Then
        d("ok") = True
        d("start") = r.Start
        d("end") = r.End
        d("story") = r.StoryType
        d("text") = r.Text
        d("fields") = r.Fields.Count
    End If
    SK_EYD_ResolveJson = JsonConverter.ConvertToJson(d)
End Function

' Selects the range of finding id in the active document (scrolls there); False when it is stale.
Public Function SK_EYD_SelectFinding(ByVal id As String) As Boolean
    Dim f As Object, r As Range
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    Set r = EydResolve(ActiveDocument, f)
    If r Is Nothing Then Exit Function
    r.Select
    SK_EYD_SelectFinding = True
End Function

' JSON array [{id, aturan, teks}] of EydFindingsAt at the current selection
Public Function SK_EYD_FindingsAtJson() As String
    Dim out As New Collection, f As Variant, d As Object
    For Each f In EydFindingsAt(ActiveDocument, Selection.Range)
        Set d = NewDict()
        d("id") = f("id")
        d("aturan") = f("aturan")
        d("teks") = f("teks")
        out.Add d
    Next f
    SK_EYD_FindingsAtJson = JsonConverter.ConvertToJson(out)
End Function

Public Function SK_EYD_DocLanguage() As String
    SK_EYD_DocLanguage = EydDocLanguage(ActiveDocument)
End Function

' JSON array of the progress messages of the last EydCheckDocument run
Public Function SK_EYD_ProgressLog() As String
    EnsureState
    SK_EYD_ProgressLog = JsonConverter.ConvertToJson(mProgLog)
End Function

' Drops the cached rules, lists and lexicons: the next check is cold (P14 tests).
Public Sub SK_EYD_Unload()
    SK_EYD_Reload
End Sub
