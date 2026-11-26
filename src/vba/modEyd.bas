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
' writes <EydDataDir()>\kandidat.tsv (LX-K candidates, F57) and the Word status bar. The eyd.check action
' marks the bibliography zone afterwards (MarkZones, modEydLex; Task 25, P8).
'
' Task 24: Terapkan, apply-safe, Abaikan, kamus saya and the rule actions live in modEydApply. This
' module keeps the model valid after their edits (EydUpdateModel: later paragraphs of the same story are
' shifted by the length change and the edited paragraph is re-checked directly, no tick, R3), applies
' Abaikan per occurrence (IgnoredHere) and holds the busy flag gEydBusy and the startup user-name restore.
' Task 27: the live tick (modEydLive) keeps the entries of the paragraphs it re-checks (EydLiveUpdate).
' Task 32: DataHint(entry) tells the bubble and the panel that a paragraph looks like a verbatim data quote;
' eyd.markData (EydMarkDataAction, modEydUI) marks it.

Private Const WD_UNDEF As Long = 9999999
Private Const LANG_EN_US As Long = 1033
Private Const OFFER_MIN As Long = 5           ' language offer: at least this many Indonesian paragraphs
Private Const KAND_MAX As Long = 2000         ' kandidat.tsv: data lines at most
Private Const HINT_COUNT As Long = 3          ' data-quote hint (Task 32): rules.json settings dataHintCount ...
Private Const HINT_RATIO As Double = 0.3      ' ... and dataHintRatio, when the settings do not say
Private Const HINT_MIN_WORDS As Long = 15     ' ... and dataHintMinWords (real-Word fix RW1-1)
Private Const COVERED_KEY As String = "~covered"   ' Task 35 review: entry key of CoveredCached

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
Private mCounters As Object     ' SK_EYD_Counters: bubbleShows, bubbleMoves, ticksRun, ticksScheduled (Tasks 27, 28)
Private mHintLogged As Long     ' Task 32 review: DataHint errors logged so far (at most 20)
Private mHintFor As Object      ' Task 35 review: the EydData() mHintCnt / mHintRatio were read from
Private mHintCnt As Long
Private mHintRatio As Double
Private mHintMinWords As Long
Private mCheckEdit As String    ' final review I3 test hook: typed at the start of the main text during a check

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
    Case "eyd.check"
        RunCheckAction True
    Case "eyd.panel"                             ' Task 31: a click, so the .lex question first (F10); then
        EydLexEnsureConsent "eyd.panel"          ' the check and the panel (modEydUI, frmEydPanel)
        RunCheckAction False
    Case "eyd.toggleLive"                        ' Task 27 (F56): on arms the live tick, off cancels it
        EydToggleLive
    Case "eyd.toggleLiveDoc"                     ' Task 27 (P1)
        EydToggleLiveDoc
    Case "eyd.toggleAdvanced"
        FlipEydSetting "advanced"
    Case "eyd.toggleSkipItalic"
        FlipEydSetting "skipItalic"
    Case "eyd.enableRules"
        EydEnableRules
    Case "eyd.skipMark"                          ' Task 25, modEydLex
        SK_EYD_MarkSelection "skip"
    Case "eyd.clearMarks"
        EydClearMarksAction
    Case "eyd.lexToggle"                         ' Task 26, modEydLex
        EydLexToggle
    Case "eyd.shortcut"                          ' Task 29, modEydKeys (frmEydKey)
        EydShortcutAction
    Case "eyd.markData"                          ' Task 32: frmEydQuote, then SK_EYD_MarkData (modEydLex)
        EydMarkDataAction
    Case Else
        Notify T("msg.dispatch.unknown", actionId), True
    End Select
End Sub

Private Sub FlipEydSetting(ByVal name As String)
    Dim v As Variant, cur As Boolean
    v = EydSetting(name)
    If VarType(v) = vbBoolean Then cur = v
    SetEydSetting name, Not cur
End Sub

' After the check (Task 25): eyd.check (withZones) gives the bibliography zone its NoProofing marks
' (MarkZones, skipped on a protected document; P8: eyd.check only). The one closing message says
' whether the check was complete (Task 23 ruling M7: a partial extraction is reported) and, when most
' checkable text carries the user's own NoProofing marks, that it was not checked (F51).
' Task 26 (eyd.check only): afterwards the .lex follows the data when the user agreed (EydLexRefresh), and
' the one-time .lex question (or the missing-proofing notice, R4) comes after the closing message.
' Task 31 (eyd.panel, withZones False): the panel shows the counts itself, so the closing message comes only
' when it says more (an incomplete check, mostly NoProofing text); then the panel opens or refills.
Private Sub RunCheckAction(ByVal withZones As Boolean)
    Dim res As Object, doc As Document, msg As String, more As Boolean
    Set doc = ActiveDocument
    Set res = EydCheckDocument(doc)
    If res Is Nothing Then Exit Sub
    If res("langOffer") Then OfferLanguage doc
    If withZones Then
        gEydBusy = True                                 ' R3: the marks are the checker's own change
        MarkZones doc
        EydEndBusy
    End If
    If res("complete") Then
        msg = T("msg.eyd.checkDone", res("findings").Count)
    Else
        msg = T("msg.eyd.incomplete", res("findings").Count)
        more = True
    End If
    If EydMostlyNoProof(doc) Then
        msg = msg & vbCr & vbCr & T("msg.eyd.mostlyNoProof")
        more = True
    End If
    If withZones And CheckOpensPanel(res("findings").Count, more) Then
        NoteMessage msg                                 ' owner 2026-11-26: the box did not say where they are
    ElseIf withZones Or more Then
        Notify msg
    End If
    SK_EydInvalidateCount                               ' Task 29: "Periksa EYD (n)"; an open panel refills
    If withZones Then
        EydLexRefresh
        EydLexEnsureConsent
        ' the panel lists every finding; a row click goes to the text (not in test mode: the tests drive the
        ' panel through eyd.panel and its hooks)
        If CheckOpensPanel(res("findings").Count, more) And Not SK_IsQuiet() Then EydOpenPanel
    Else
        EydOpenPanel                                    ' Task 31
    End If
End Sub

' Periksa EYD with findings opens the panel instead of a "n temuan" box (owner 2026-11-26). An incomplete
' check or a document mostly marked "do not check" keeps its box: that text must be read first.
Public Function CheckOpensPanel(ByVal findings As Long, ByVal more As Boolean) As Boolean
    CheckOpensPanel = (findings > 0 And Not more)
End Function

Public Function SK_EYD_CheckOpensPanel(ByVal findings As Long, ByVal more As Boolean) As Boolean
    SK_EYD_CheckOpensPanel = CheckOpensPanel(findings, more)
End Function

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
    EydHideBubble                                       ' bex fix: the model is replaced (the shown finding goes
                                                        ' stale) and no keyboard hook stays across this DoEvents
    EydRecoverReset                                     ' re-review: no carried recovery state (the model is new)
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
    EydEndBusy                                          ' Task 27: a tick that fired during DoEvents gave up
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
    If Not ctx.Exists("~docKey") Then ctx("~docKey") = DocKeyOf(doc)  ' Task 35: once per run, not per paragraph
    TakeFindings doc, it, hit(0), first, all, ctx("ignore"), CStr(ctx("~docKey"))
    For Each v In hit(3)
        KeepKandidat it, CStr(v), kand
    Next v
End Sub

' The engine findings of one occurrence (clones after the first), minus HM-03 inside italics (F32),
' findings ignored once at this place (Abaikan, ign key rule|text|context) and unmappable spans; ids,
' positions and the mixed-format check (A -> B) are per occurrence.
Private Sub TakeFindings(ByVal doc As Document, ByVal it As Object, ByVal found As Collection, _
                         ByVal own As Boolean, ByVal all As Collection, ByVal ign As Object, _
                         Optional ByVal docKey As String = vbNullChar)
    Dim src As Variant, f As Object, a As Long, b As Long, r As Range, key As String
    If docKey = vbNullChar Then key = DocKeyOf(doc) Else key = docKey
    For Each src In found
        If own Then Set f = src Else Set f = CloneFinding(src)
        If ItalicHm03(it, f) Then
        ElseIf IgnoredHere(ign, it, f) Then
        Else
            If EydSpanOf(it, CLng(f("mulai")), CLng(f("panjang")), a, b) Then
                mFindN = mFindN + 1
                f("id") = "f" & mFindN
                f("docKey") = key
                f("story") = it("story")
                f("paraStart") = it("start")
                f("paraKey") = it("paraKey")
                f("paraOffset") = f("mulai")
                f("campur") = False
                If f("kategori") = "A" And b > a Then
                    Set r = EydStoryRange(doc, CStr(it("story")), a, b)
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

' doc.FullName ("" when it cannot be read), as TakeFindings has always read it.
Private Function DocKeyOf(ByVal doc As Document) As String
    On Error Resume Next
    DocKeyOf = doc.FullName
End Function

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
Public Function EydSpanOf(ByVal it As Object, ByVal off As Long, ByVal n As Long, ByRef a As Long, ByRef b As Long) As Boolean
    a = EydDocPos(it, off)
    If a < 0 Then Exit Function
    If n > 0 Then b = EydDocPosEnd(it, off + n - 1) Else b = a
    EydSpanOf = (b >= a)
End Function

' Range [a, b) of story "m", "f<i>" or "e<i>"; Nothing when it cannot be made.
Public Function EydStoryRange(ByVal doc As Document, ByVal story As String, ByVal a As Long, ByVal b As Long) As Range
    Dim r As Range
    On Error GoTo Fail
    Select Case Left$(story, 1)
    Case "f": Set r = doc.StoryRanges(wdFootnotesStory).Duplicate
    Case "e": Set r = doc.StoryRanges(wdEndnotesStory).Duplicate
    Case Else: Set r = doc.StoryRanges(wdMainTextStory).Duplicate
    End Select
    r.SetRange a, b
    If r.Start <> a Or r.End <> b Then Exit Function
    Set EydStoryRange = r
    Exit Function
Fail:
    Set EydStoryRange = Nothing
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
            Set r = EydStoryRange(doc, CStr(it("story")), CLng(it("start")), CLng(it("end")) - 1)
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
    If i > 0 And Len(mCheckEdit) > 0 Then CheckEditNow
    If n <= 0 Then Exit Sub
    dec = (i * 10) \ n
    If dec <= mChkDec Then Exit Sub
    mChkDec = dec
    ShowProgress T("msg.eyd.checking", dec * 10)
End Sub

' Test hook (final review I3): the user types above everything while the check's DoEvents runs.
Private Sub CheckEditNow()
    Dim s As String
    s = mCheckEdit
    mCheckEdit = ""
    On Error Resume Next
    ActiveDocument.StoryRanges(wdMainTextStory).InsertBefore s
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
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    gEydBusy = v
End Sub

Public Function EydFinding(ByVal id As String) As Object
    EnsureState
    If mById.Exists(id) Then Set EydFinding = mById(id)
End Function

Public Function EydModelOf(ByVal doc As Document) As Object
    Dim key As String
    EnsureState
    On Error Resume Next
    key = doc.FullName
    On Error GoTo 0
    If Len(key) = 0 Then Exit Function
    If mModels.Exists(key) Then Set EydModelOf = mModels(key)
End Function

' The entry f belongs to, while f is still in the model.
Public Function EydEntryOf(ByVal doc As Document, ByVal f As Object) As Object
    Dim m As Object, key As String
    If Not (f.Exists("id") And f.Exists("story") And f.Exists("paraStart")) Then Exit Function
    If Not mById.Exists(CStr(f("id"))) Then Exit Function
    If Not mById(CStr(f("id"))) Is f Then Exit Function
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    key = EntryKey(CStr(f("story")), CLng(f("paraStart")))
    If m("idx").Exists(key) Then Set EydEntryOf = m("idx")(key)
End Function

Public Sub EydDropFinding(ByVal doc As Document, ByVal f As Object)
    Dim it As Object
    On Error Resume Next
    If Not f.Exists("id") Then Exit Sub
    Set it = EydEntryOf(doc, f)
    If Not it Is Nothing Then it("findings").Remove CStr(f("id"))
    If mById.Exists(CStr(f("id"))) Then
        If mById(CStr(f("id"))) Is f Then mById.Remove CStr(f("id"))
    End If
    SK_EydInvalidateCount                               ' Task 29: the ribbon count follows
End Sub

' Task 29: the findings of doc's model now (the ribbon label "Periksa EYD (n)"); 0 without a model. Task 32
' review: the findings of a paragraph that DataHint marks do not count (the panel shows its hint instead).
Public Function EydFindingCount(ByVal doc As Document) As Long
    Dim m As Object, it As Variant
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    For Each it In m("entries")
        If it("findings").Count > 0 Then
            If Not DataHint(it) Then EydFindingCount = EydFindingCount + it("findings").Count
        End If
    Next it
End Function

' F8: the document range of f, mapped through its own occurrence's segs. The range text must equal
' teks (F8 final); otherwise (or when f is no longer in the model) Nothing, and f is dropped from the
' model, so no caller edits that range. A caller whose finding moved re-checks once (EydRelocate).
Public Function EydResolve(ByVal doc As Document, ByVal f As Object) As Range
    Dim it As Object, a As Long, b As Long, r As Range
    If doc Is Nothing Or f Is Nothing Then Exit Function
    EnsureState
    On Error GoTo Fail
    Set it = EydEntryOf(doc, f)
    If Not it Is Nothing Then
        If EydSpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
            Set r = EydStoryRange(doc, CStr(f("story")), a, b)
            If Not r Is Nothing Then
                If r.Text = CStr(f("teks")) Then
                    Set EydResolve = r
                    Exit Function
                End If
            End If
        End If
    End If
    EydDropFinding doc, f
    Exit Function
Fail:
    EydDropFinding doc, f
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

' ---------- the data-quote hint (Task 32, spec 10.15, P7) ----------

' One model entry (a paragraph occurrence or a table cell's paragraph, F8) looks like a verbatim data quote:
' its ragam count (word tokens on a ragam row of baku.tsv, written by the engine whether LX-R shows or not:
' defaultOff, P7, F33) is at least dataHintCount, or the word tokens its findings cover are at least
' dataHintRatio of its words. The share needs at least dataHintCount covered tokens too: a short normal
' sentence with one finding ("Data dimana diolah.", 1 of 3 words) is not a data quote (a false hint hides
' real findings, so it is worse than a missing one). Skip entries are never hinted.
' Real-Word fix RW1-1: the share counts only for an entry of at least dataHintMinWords (15) words. A short
' normal sentence with a few findings ("Hasil resiko tinggi dan data di analisis .", 3 of 8 words) showed
' the hint instead of its findings; the ragam count still makes a hint at any length.
Public Function DataHint(ByVal entry As Object) As Boolean
    Dim cnt As Long, ratio As Double, minWords As Long, words As Long, covered As Long
    On Error GoTo Fail
    If entry Is Nothing Then Exit Function
    If Not entry.Exists("ragam") Then Exit Function
    If entry.Exists("zone") Then
        If entry("zone") = "skip" Then Exit Function
    End If
    HintSettings cnt, ratio, minWords
    If CLng(entry("ragam")) >= cnt Then
        DataHint = True
        Exit Function
    End If
    words = CLng(entry("words"))
    If words <= 0 Or words < minWords Then Exit Function
    If entry("findings").Count = 0 Then Exit Function
    covered = CoveredCached(entry)
    If covered < cnt Then Exit Function
    DataHint = (CDbl(covered) >= ratio * words - 0.000001)
    Exit Function
Fail:
    HintLog "DataHint"
    DataHint = False
End Function

' Task 32 review I1: entry it still describes its paragraph in doc as the document reads now (the F52 test of
' EydFindingsAt: same place, text hash, map and end). False when text above or inside it changed since the
' check, so a hint never selects or marks stale positions.
' Final review I1: also the guard of every writer that trusts model positions (FixPlan, apply-safe and its
' list, MarkZones).
Public Function EydEntryFresh(ByVal doc As Document, ByVal it As Object) As Boolean
    Dim m As Object
    On Error GoTo Fail
    If doc Is Nothing Or it Is Nothing Then Exit Function
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    EydEntryFresh = EntryFreshAt(doc, it, 0, CStr(m("lang")))
    Exit Function
Fail:
    EydEntryFresh = False
End Function

' Entry it, moved by s, describes the paragraph doc holds there now: same story and start, text hash, end,
' and map (segs and ph moved by s, as ShiftEntry moves them). The bibliography walk is left out (knownBib
' 0): the zone is not compared, and the text, map and end do not depend on it.
Private Function EntryFreshAt(ByVal doc As Document, ByVal it As Object, ByVal s As Long, _
                              ByVal lang As String) As Boolean
    Dim r As Range, cur As Object, a As Long
    On Error GoTo Fail
    a = CLng(it("start")) + s
    Set r = EydStoryRange(doc, CStr(it("story")), a, a)
    If r Is Nothing Then Exit Function
    Set cur = EydParagraphAt(doc, r, lang, 0)
    If cur Is Nothing Then Exit Function
    If CStr(cur("story")) <> CStr(it("story")) Or CLng(cur("start")) <> a Then Exit Function
    If TextHash(CStr(cur("text"))) <> it("paraKey") Then Exit Function
    If CLng(cur("end")) <> CLng(it("end")) + s Then Exit Function
    If s = 0 Then
        If cur("segs") <> it("segs") Or cur("ph") <> it("ph") Then Exit Function
    Else
        If CStr(cur("segs")) <> ShiftList(CStr(it("segs")), s, 1, -1) Then Exit Function
        If CStr(cur("ph")) <> ShiftList(CStr(it("ph")), s, 1, 2) Then Exit Function
    End If
    EntryFreshAt = True
    Exit Function
Fail:
    EntryFreshAt = False
End Function

' Many freshness checks in a row (apply-safe and its list, MarkZones): the scan's run settings are made once
' (EydScanTickBegin) unless a live tick holds them already. True when this call began them: the caller then
' ends them (EydScanTickEnd) on every path.
Public Function EydFreshBegin(ByVal doc As Document) As Boolean
    If EydScanTickOn() Then Exit Function
    EydScanTickBegin doc
    EydFreshBegin = True
End Function

Private Sub HintLog(ByVal where As String)
    If mHintLogged >= 20 Then Exit Sub
    mHintLogged = mHintLogged + 1
    WriteLog "WARN  EYD: " & where & " failed (" & Err.Number & " " & Err.Description & "); no data-quote hint"
End Sub

' The finding f sits in an entry that DataHint marks (the bubble and the panel show the hint instead).
Public Function EydHintedFinding(ByVal f As Object) As Boolean
    Dim doc As Document
    On Error GoTo Fail
    If f Is Nothing Then Exit Function
    Set doc = EydDocOf(f)
    If doc Is Nothing Then Exit Function
    EydHintedFinding = DataHint(EydEntryOf(doc, f))
    Exit Function
Fail:
    HintLog "EydHintedFinding"
    EydHintedFinding = False
End Function

Private Sub HintSettings(ByRef cnt As Long, ByRef ratio As Double, ByRef minWords As Long)
    Dim st As Object, d As Object
    On Error Resume Next
    Set d = EydData()
    If Not d Is Nothing And d Is mHintFor Then          ' Task 35 review: once per data load (the ribbon
        cnt = mHintCnt                                  ' count and the panel ask for every entry)
        ratio = mHintRatio
        minWords = mHintMinWords
        Exit Sub
    End If
    cnt = HINT_COUNT
    ratio = HINT_RATIO
    minWords = HINT_MIN_WORDS
    Set st = d("settings")
    If Not st Is Nothing Then
        If st.Exists("dataHintCount") Then cnt = CLng(st("dataHintCount"))
        If st.Exists("dataHintRatio") Then ratio = CDbl(st("dataHintRatio"))
        If st.Exists("dataHintMinWords") Then minWords = CLng(st("dataHintMinWords"))
    End If
    Set mHintFor = d
    mHintCnt = cnt
    mHintRatio = ratio
    mHintMinWords = minWords
End Sub

' Task 35 review: CoveredWords of entry it, kept on the entry with what it was counted from (paraKey, the
' findings Collection itself and its count). A re-check gives the entry a new Collection, Abaikan and a drop
' change its count, a text change its paraKey; anything else leaves the covered words as they were.
Private Function CoveredCached(ByVal it As Object) As Long
    Dim c As Variant, fs As Object, pk As String, n As Long
    Set fs = it("findings")
    If it.Exists("paraKey") Then pk = CStr(it("paraKey"))
    If it.Exists(COVERED_KEY) Then
        c = it(COVERED_KEY)
        If c(1) Is fs Then
            If c(0) = pk And c(2) = fs.Count Then CoveredCached = c(3): Exit Function
        End If
    End If
    n = CoveredWords(it)
    it(COVERED_KEY) = Array(pk, fs, fs.Count, n)
    CoveredCached = n
End Function

' The word tokens (runs of letters and digits) of the entry's engine text that any of its findings touches.
Private Function CoveredWords(ByVal it As Object) As Long
    Dim txt As String, n As Long, hit() As Boolean, f As Variant, a As Long, b As Long, p As Long
    Dim inWord As Boolean, touched As Boolean
    txt = CStr(it("text"))
    n = Len(txt)
    If n = 0 Then Exit Function
    ReDim hit(1 To n)
    For Each f In it("findings")
        a = CLng(f("paraOffset")) + 1
        b = a + CLng(f("panjang")) - 1
        If a < 1 Then a = 1
        If b > n Then b = n
        For p = a To b
            hit(p) = True
        Next p
    Next f
    For p = 1 To n + 1
        If p <= n Then
            If IsWordChar(Mid$(txt, p, 1)) Then
                inWord = True
                If hit(p) Then touched = True
                GoTo NextChar
            End If
        End If
        If inWord And touched Then CoveredWords = CoveredWords + 1
        inWord = False
        touched = False
NextChar:
    Next p
End Function

Private Function IsWordChar(ByVal ch As String) As Boolean
    If ch Like "[0-9A-Za-z]" Then
        IsWordChar = True
    ElseIf AscW(ch) > 191 Then
        IsWordChar = (LCase$(ch) <> UCase$(ch))
    End If
End Function

' P2 (F22): the majority language of the last full check of doc; "id" when it was never checked.
Public Function EydDocLanguage(ByVal doc As Document) As String
    Dim m As Object
    Set m = EydModelOf(doc)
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
    Set m = EydModelOf(doc)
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
        If EydSpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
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

' ---------- keeping the model valid after an edit ----------

' edits: Array(story kind "m" / "f" / "e", story position of the edit, length change). Every entry of the
' same story kind that starts after an edit moves by its change; the touched entries (ObjPtr -> entry)
' are then re-checked from the document. Errors are logged: the model may then be stale, and
' EydResolve's text check keeps any later edit safe.
Public Sub EydUpdateModel(ByVal doc As Document, ByVal edits As Collection, ByVal touched As Object)
    Dim m As Object, it As Variant, s As Long, k As Variant, labels As Object, ign As Object
    Dim pk() As String, pp() As Long, pc() As Long, n As Long
    On Error GoTo Fail
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Sub
    If edits.Count > 0 Then
        n = EditSums(edits, pk, pp, pc)                 ' review M7: sorted, with running sums
        For Each it In m("entries")
            s = ShiftBefore(Left$(CStr(it("story")), 1), CLng(it("start")), pk, pp, pc, n)
            If s <> 0 Then ShiftEntry it, s
        Next it
        For Each k In Array("m", "f", "e")              ' the dirty part of the live recovery moves too
            If m.Exists("dirty" & k) Then
                m("dirty" & k) = CLng(m("dirty" & k)) + ShiftBefore(CStr(k), CLng(m("dirty" & k)), pk, pp, pc, n)
            End If
        Next k
    End If
    If touched.Count > 0 Then
        Set labels = RunLabels(doc)                     ' review M7: once per update, not per paragraph
        Set ign = IgnoreKeys(doc)
        For Each k In touched.Keys
            ReCheckEntry doc, m, touched(k), labels, ign
        Next k
    End If
    RebuildIdx m
    SK_EydInvalidateCount                               ' Task 29: the ribbon count follows
    Exit Sub
Fail:
    WriteLog "WARN  EYD: model not updated after an edit (" & Err.Number & " " & Err.Description & ")"
End Sub

' The edits sorted by (story kind, position) into pk / pp, with pc(i) = the sum of the changes of
' edits 1..i of the same kind. Returns their number.
Private Function EditSums(ByVal edits As Collection, ByRef pk() As String, ByRef pp() As Long, _
                          ByRef pc() As Long) As Long
    Dim e As Variant, n As Long, i As Long, j As Long, k As String, p As Long, c As Long
    n = edits.Count
    ReDim pk(1 To n): ReDim pp(1 To n): ReDim pc(1 To n)
    For Each e In edits
        i = i + 1
        pk(i) = CStr(e(0)): pp(i) = CLng(e(1)): pc(i) = CLng(e(2))
    Next e
    For i = 2 To n                                      ' insertion sort (one pass's edits)
        k = pk(i): p = pp(i): c = pc(i)
        j = i - 1
        Do While j >= 1
            If pk(j) < k Or (pk(j) = k And pp(j) <= p) Then Exit Do
            pk(j + 1) = pk(j): pp(j + 1) = pp(j): pc(j + 1) = pc(j)
            j = j - 1
        Loop
        pk(j + 1) = k: pp(j + 1) = p: pc(j + 1) = c
    Next i
    For i = 2 To n
        If pk(i) = pk(i - 1) Then pc(i) = pc(i) + pc(i - 1)
    Next i
    EditSums = n
End Function

' The sum of the changes of the edits of story kind k placed before position pos (binary search).
Private Function ShiftBefore(ByVal k As String, ByVal pos As Long, ByRef pk() As String, ByRef pp() As Long, _
                             ByRef pc() As Long, ByVal n As Long) As Long
    Dim lo As Long, hi As Long, md As Long, best As Long
    lo = 1: hi = n
    Do While lo <= hi                                   ' the last edit with (pk, pp) < (k, pos)
        md = (lo + hi) \ 2
        If pk(md) < k Or (pk(md) = k And pp(md) < pos) Then
            best = md
            lo = md + 1
        Else
            hi = md - 1
        End If
    Loop
    If best > 0 Then
        If pk(best) = k Then ShiftBefore = pc(best)
    End If
End Function

Private Sub ShiftEntry(ByVal it As Object, ByVal s As Long)
    Dim f As Variant, a As Long, v As String
    a = CLng(it("start")) + s                           ' Task 35: fewer late-bound reads (the live tick
    it("start") = a                                     ' shifts every later entry after each edit)
    it("end") = CLng(it("end")) + s
    v = CStr(it("segs"))
    If Len(v) > 0 Then it("segs") = ShiftList(v, s, 1, -1)
    v = CStr(it("ph"))
    If Len(v) > 0 Then it("ph") = ShiftList(v, s, 1, 2)
    For Each f In it("findings")
        f("paraStart") = a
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
Private Sub ReCheckEntry(ByVal doc As Document, ByVal m As Object, ByVal it As Object, ByVal labels As Object, _
                         ByVal ign As Object)
    Dim r As Range, cur As Object, scan As Object
    ClearEntryFindings it
    Set r = EydStoryRange(doc, CStr(it("story")), CLng(it("start")), CLng(it("start")))
    If Not r Is Nothing Then Set cur = EydParagraphAt(doc, r, CStr(m("lang")))
    If cur Is Nothing Then                              ' the paragraph is empty now
        it("text") = ""
        it("segs") = ""
        it("ph") = ""
        it("ital") = ""
        it("paraKey") = TextHash("")
        Exit Sub
    End If
    TakeReading it, cur
    If it("zone") = "skip" Or Len(it("text")) = 0 Then Exit Sub
    Set scan = EydNewScanState()
    If it.Exists("scanIn") Then scan("td03Block") = CBool(it("scanIn"))
    EngineCheck doc, it, scan, labels, ign
End Sub

' The findings of entry it leave it and mById.
Private Sub ClearEntryFindings(ByVal it As Object)
    Dim f As Variant
    For Each f In it("findings")
        If mById.Exists(CStr(f("id"))) Then mById.Remove CStr(f("id"))
    Next f
    Set it("findings") = New Collection
End Sub

' Entry it takes the reading of item cur (EydParagraphAt): place, text, map, zone; paraKey follows the text.
Private Sub TakeReading(ByVal it As Object, ByVal cur As Object)
    Dim k As Variant
    For Each k In Array("story", "start", "end", "text", "segs", "ph", "ital", "npWords", "lang", "langWords", _
                        "zone", "skipWhy", "headingLevel", "headingCase", "zoneIn", "zoneOut")
        If cur.Exists(k) Then it(k) = cur(k)
    Next k
    it("paraKey") = TextHash(CStr(it("text")))
End Sub

' The engine on entry it (one paragraph, no findings yet) with the TD-03 state scan, which it advances past
' the paragraph; the findings join the entry and mById (ReCheckEntry and the live tick).
Private Sub EngineCheck(ByVal doc As Document, ByVal it As Object, ByVal scan As Object, ByVal labels As Object, _
                        ByVal ign As Object)
    Dim ctx As Object, found As Collection, sink As New Collection
    Set ctx = NewDict()
    ctx("zone") = it("zone")
    ctx("headingCase") = it("headingCase")
    Set ctx("scan") = scan
    Set ctx("captionLabels") = labels
    Set ctx("doc") = doc
    Set ctx("ignore") = ign
    ctx("words") = 0
    ctx("ragam") = 0
    Set found = EydCheckText(CStr(it("text")), ctx)
    it("words") = CLng(ctx("words"))
    it("ragam") = CLng(ctx("ragam"))
    TakeFindings doc, it, found, True, sink, ign
End Sub

' ---------- the live tick's model update (Task 27) ----------

' The model entry of the paragraph item cur (EydParagraphAt, F12) brought up to date by the live tick (no
' model yet: an empty one is made, language "id" until a full check). scan is the TD-03 state before the
' paragraph and is advanced past it as the full check advances it. The engine runs only when the entry is
' missing or stale (text, map, zone, heading case or incoming TD-03 state differ); a fresh entry keeps its
' findings and their ids. A skip paragraph keeps an entry without findings. When the entry at the same place
' changed length, the later entries of its story kind move with it (typing shifts them); a new entry replaces
' the entries it overlaps. Never writes to the document, never asks (F10), never writes kandidat.tsv (F57).
' True when the engine ran; dCount gets the change in the document's finding count. checkNext (the cursor's
' paragraph only, final re-review): when its entry was left as it was or is new, the entry after it must still
' describe its paragraph (NextMoves with no move): deleting a whole blank paragraph next to the cursor moves
' the later text without changing the cursor's paragraph. (A changed length already ran NextMoves.)
Public Function EydLiveUpdate(ByVal doc As Document, ByVal cur As Object, ByVal scan As Object, _
                              ByRef dCount As Long, Optional ByVal checkNext As Boolean = False) As Boolean
    Dim m As Object, key As String, it As Object, scanIn As Boolean, txt As String, wasNew As Boolean
    EnsureState
    Set m = EydModelOf(doc)
    If m Is Nothing Then Set m = NewModel(doc)
    key = EntryKey(CStr(cur("story")), CLng(cur("start")))
    scanIn = CBool(scan("td03Block"))
    txt = CStr(cur("text"))
    If m("idx").Exists(key) Then Set it = m("idx")(key)
    If cur("zone") = "skip" Then
        If Len(txt) > 0 Then                            ' the full check's feed of a skipped paragraph
            If cur("headingLevel") > 0 Then EydScanFeed scan, txt, "judul" Else EydScanFeed scan, txt, "isi"
        ElseIf cur("skipWhy") = "peta" Then
            scan("td03Block") = False
        End If
        LiveEntry doc, m, it, cur, scanIn, dCount       ' an entry without findings
        If checkNext Then LiveCheckNext doc, m, it, dCount
        Exit Function
    End If
    If Not it Is Nothing Then
        If LiveFresh(it, cur, scanIn) Then
            EydScanFeed scan, txt, CStr(cur("zone"))    ' as the engine advances it (judul closes a block)
            If checkNext Then LiveCheckNext doc, m, it, dCount
            Exit Function
        End If
    End If
    wasNew = (it Is Nothing)
    LiveEntry doc, m, it, cur, scanIn, dCount
    If checkNext And wasNew Then LiveCheckNext doc, m, it, dCount
    EngineCheck doc, it, scan, RunLabels(doc), IgnoreKeys(doc)   ' advances scan past this paragraph
    dCount = dCount + it("findings").Count
    EydLiveUpdate = True
End Function

' it (the entry at cur's place, or Nothing) holds cur's reading without findings afterwards. An entry at the
' same place that changed length moves the later entries of its story kind; a new entry (cur itself, panel
' ruling) replaces the entries it overlaps. Final review I1: the move is right only when the edit stayed
' inside the paragraph (typing). Enter splits it and Backspace joins two, and then the later entries did not
' move by the length change: so they move only when the next entry, moved, still describes the paragraph
' there (NextMoves); otherwise they leave the model (fewer findings until the next tick or check there,
' never findings at wrong places).
Private Sub LiveEntry(ByVal doc As Document, ByVal m As Object, ByRef it As Object, ByVal cur As Object, _
                      ByVal scanIn As Boolean, ByRef dCount As Long)
    Dim s As Long
    If Not it Is Nothing Then
        dCount = dCount - it("findings").Count
        s = CLng(cur("end")) - CLng(it("end"))
        If s <> 0 Then
            If NextMoves(doc, m, it, s) Then
                LiveShift m, it, s
            Else
                dCount = dCount - LiveDropAfter(m, it)
                MarkDirty m, Left$(CStr(it("story")), 1), CLng(cur("end"))   ' the idle tick reads them again
            End If
        End If
        ClearEntryFindings it
        TakeReading it, cur
    Else
        dCount = dCount - LiveDropOverlap(m, cur)
        Set it = cur
        it("paraKey") = TextHash(CStr(cur("text")))
        it("ragam") = 0
        it("words") = 0
        Set it("findings") = New Collection
        LiveInsert m, it
    End If
    it("scanIn") = scanIn
End Sub

' The entry still describes the paragraph as cur reads it now (F52 test of EydFindingsAt, plus zone, heading
' case and the TD-03 state coming in).
Private Function LiveFresh(ByVal it As Object, ByVal cur As Object, ByVal scanIn As Boolean) As Boolean
    If it("paraKey") <> TextHash(CStr(cur("text"))) Then Exit Function
    If it("segs") <> cur("segs") Or it("ph") <> cur("ph") Or it("end") <> cur("end") Then Exit Function
    If it("zone") <> cur("zone") Or it("headingCase") <> cur("headingCase") Then Exit Function
    If it.Exists("scanIn") Then
        If CBool(it("scanIn")) <> scanIn Then Exit Function
    End If
    LiveFresh = True
End Function

' The entries of it's story kind that start after it move by s (it grew or shrank by s while typing).
Private Sub LiveShift(ByVal m As Object, ByVal it As Object, ByVal s As Long)
    Dim e As Variant, kind As String, st As Long, sk As String, es As Long, d As Object, key As String
    kind = Left$(CStr(it("story")), 1)
    st = CLng(it("start"))
    ShiftDirty m, kind, st, s                           ' the dirty part moves with the text (follow-up)
    Set d = NewDict()                                   ' Task 35: one pass shifts and rebuilds the index
    For Each e In m("entries")                          ' (as ShiftEntry, then RebuildIdx, would)
        sk = CStr(e("story"))
        es = CLng(e("start"))
        If Left$(sk, 1) = kind And es > st Then
            ShiftEntry e, s
            es = es + s
        End If
        key = EntryKey(sk, es)
        If Not d.Exists(key) Then Set d(key) = e
    Next e
    Set m("idx") = d
End Sub

' Final review I1: the first entry of it's story kind after it, moved by s, still describes its paragraph
' (EntryFreshAt). True when there is no such entry (nothing to move).
Private Function NextMoves(ByVal doc As Document, ByVal m As Object, ByVal it As Object, ByVal s As Long) As Boolean
    Dim e As Variant, kind As String, st As Long, nx As Object
    kind = Left$(CStr(it("story")), 1)
    st = CLng(it("start"))
    For Each e In m("entries")
        If Left$(CStr(e("story")), 1) = kind Then
            If CLng(e("start")) > st Then
                If nx Is Nothing Then
                    Set nx = e
                ElseIf CLng(e("start")) < CLng(nx("start")) Then
                    Set nx = e
                End If
            End If
        End If
    Next e
    If nx Is Nothing Then
        NextMoves = True
    Else
        NextMoves = EntryFreshAt(doc, nx, s, CStr(m("lang")))
    End If
End Function

' Final re-review (blank paragraph deleted after it): the entry after it, not moved, must still describe its
' paragraph; otherwise the later entries leave the model and come back through the idle recovery.
Private Sub LiveCheckNext(ByVal doc As Document, ByVal m As Object, ByVal it As Object, ByRef dCount As Long)
    If NextMoves(doc, m, it, 0) Then Exit Sub
    dCount = dCount - LiveDropAfter(m, it)
    MarkDirty m, Left$(CStr(it("story")), 1), CLng(it("end"))
End Sub

' Final review follow-up: after LiveDropAfter the story kind is "dirty" from pos (the start of the paragraph
' after the edited one) to its end; the idle tick reads those paragraphs again in slices (modEydLive
' RecoverStep) and moves the mark on. A second drop keeps the smaller start. Model keys dirtym / dirtyf /
' dirtye (absent = clean); a full check makes a new model, clean.
Private Sub MarkDirty(ByVal m As Object, ByVal kind As String, ByVal pos As Long)
    If m.Exists("dirty" & kind) Then
        If CLng(m("dirty" & kind)) <= pos Then Exit Sub
    End If
    m("dirty" & kind) = pos
End Sub

' The dirty start of story kind in doc's model, or -1 (clean, or no model).
Public Function EydDirtyFrom(ByVal doc As Document, ByVal kind As String) As Long
    Dim m As Object
    EydDirtyFrom = -1
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    If m.Exists("dirty" & kind) Then EydDirtyFrom = CLng(m("dirty" & kind))
End Function

' Moves the dirty start of kind to pos (the next paragraph to read); pos < 0 marks the kind clean.
Public Sub EydSetDirty(ByVal doc As Document, ByVal kind As String, ByVal pos As Long)
    Dim m As Object
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Sub
    If pos < 0 Then
        If m.Exists("dirty" & kind) Then m.Remove "dirty" & kind
    Else
        m("dirty" & kind) = pos
    End If
End Sub

' Any story kind of doc's model is dirty.
Public Function EydDirtyAny(ByVal doc As Document) As Boolean
    Dim m As Object
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    EydDirtyAny = m.Exists("dirtym") Or m.Exists("dirtyf") Or m.Exists("dirtye")
End Function

' The dirty start of kind moves with an edit before it (s = the length change of the paragraph at st).
Private Sub ShiftDirty(ByVal m As Object, ByVal kind As String, ByVal st As Long, ByVal s As Long)
    If Not m.Exists("dirty" & kind) Then Exit Sub
    If CLng(m("dirty" & kind)) > st Then m("dirty" & kind) = CLng(m("dirty" & kind)) + s
End Sub

' Final review I1: the entries of it's story kind after it leave the model, their findings mById; the number
' of findings they held.
Private Function LiveDropAfter(ByVal m As Object, ByVal it As Object) As Long
    Dim e As Variant, kind As String, st As Long, keep As New Collection, f As Variant, gone As Boolean
    kind = Left$(CStr(it("story")), 1)
    st = CLng(it("start"))
    For Each e In m("entries")
        If Left$(CStr(e("story")), 1) = kind And CLng(e("start")) > st Then
            For Each f In e("findings")
                If mById.Exists(CStr(f("id"))) Then mById.Remove CStr(f("id"))
                LiveDropAfter = LiveDropAfter + 1
            Next f
            gone = True
        Else
            keep.Add e
        End If
    Next e
    If Not gone Then Exit Function
    Set m("entries") = keep
    RebuildIdx m
End Function

' Removes the entries of cur's story kind that overlap cur's range (stale after an edit the tick did not
' see); the number of findings they held.
Private Function LiveDropOverlap(ByVal m As Object, ByVal cur As Object) As Long
    Dim e As Variant, kind As String, a As Long, b As Long, i As Long, gone As New Collection, f As Variant
    kind = Left$(CStr(cur("story")), 1)
    a = CLng(cur("start"))
    b = CLng(cur("end"))
    For Each e In m("entries")
        i = i + 1
        If Left$(CStr(e("story")), 1) = kind Then
            If CLng(e("start")) < b And a < CLng(e("end")) Then gone.Add i
        End If
    Next e
    For i = gone.Count To 1 Step -1
        Set e = m("entries")(gone(i))
        For Each f In e("findings")
            If mById.Exists(CStr(f("id"))) Then mById.Remove CStr(f("id"))
            LiveDropOverlap = LiveDropOverlap + 1
        Next f
        m("entries").Remove gone(i)
    Next i
    If gone.Count > 0 Then RebuildIdx m
End Function

' Adds the entry in document order (story kind m, f, e; then position) and to the index.
Private Sub LiveInsert(ByVal m As Object, ByVal it As Object)
    Dim e As Variant, i As Long, rk As Long, st As Long, at As Long
    rk = InStr("mfe", Left$(CStr(it("story")), 1))
    st = CLng(it("start"))
    For Each e In m("entries")
        i = i + 1
        If InStr("mfe", Left$(CStr(e("story")), 1)) > rk Or _
           (InStr("mfe", Left$(CStr(e("story")), 1)) = rk And CLng(e("start")) > st) Then
            at = i
            Exit For
        End If
    Next e
    If at > 0 Then m("entries").Add it, Before:=at Else m("entries").Add it
    Set m("idx")(EntryKey(CStr(it("story")), st)) = it
End Sub

' Task 27: the model entry of doc at story / start, or Nothing.
Public Function EydEntryAt(ByVal doc As Document, ByVal story As String, ByVal start As Long) As Object
    Dim m As Object, key As String
    Set m = EydModelOf(doc)
    If m Is Nothing Then Exit Function
    key = EntryKey(story, start)
    If m("idx").Exists(key) Then Set EydEntryAt = m("idx")(key)
End Function

' Startup (always, also with the add-in switched off; Task 24 carry): the user name left by an apply-safe
' that never finished (Word closed or crashed meanwhile) is put back. EydInit runs it too.
Public Sub EydRestoreUserName()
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
    Exit Sub
Fail:
    WriteLog "WARN  EYD: user name not restored (" & Err.Number & " " & Err.Description & ")"
End Sub

Private Function IgnoredHere(ByVal ign As Object, ByVal it As Object, ByVal f As Object) As Boolean
    If ign Is Nothing Then Exit Function
    If ign.Count = 0 Then Exit Function
    IgnoredHere = ign.Exists(UCase$(CStr(f("aturan"))) & "|" & LCase$(Trim$(CStr(f("teks")))) & "|" & _
                             EydIgnoreContext(CStr(it("text")), CLng(f("mulai")), CLng(f("panjang"))))
End Function

' Drops findings from the models (onlyDoc "" = every model): rule "" = any rule; byText: the lower text
' must equal lowText; wordRules: only word rules (kamus saya).
Public Sub EydDropMatching(ByVal onlyDoc As String, ByVal rule As String, ByVal byText As Boolean, _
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
    SK_EydInvalidateCount                               ' Task 29: the ribbon count follows
End Sub

' ---------- test hooks ----------

' Review M4: adds an A finding of rule aturan with suggestion saran on engine offsets [off, off + n) of the
' checked main-story paragraph that starts at paraStart (active document); its id, or "" when that
' paragraph is not in the model. Reaches the Terapkan guards with a span the engine would not report.
Public Function SK_EYD_TestFinding(ByVal paraStart As Long, ByVal off As Long, ByVal n As Long, _
                                   ByVal saran As String, Optional ByVal aturan As String = "ZZ-T") As String
    Dim m As Object, it As Object, key As String
    Set m = EydModelOf(ActiveDocument)
    If m Is Nothing Then Exit Function
    key = EntryKey("m", paraStart)
    If Not m("idx").Exists(key) Then Exit Function
    Set it = m("idx")(key)
    SK_EYD_TestFinding = AddTestFinding(it, off, n, Mid$(CStr(it("text")), off + 1, n), saran, aturan)
End Function

' Review M4: a model entry that maps main-story range [a, b) one to one (one seg, as if the engine had
' read it as plain text) with one finding on all of it whose teks is the range's own text, so the text
' check passes and the range guards (field, content control, OMath, field result) decide. Its id.
Public Function SK_EYD_TestSpan(ByVal a As Long, ByVal b As Long, ByVal saran As String) As String
    Dim m As Object, it As Object
    Set m = EydModelOf(ActiveDocument)
    If m Is Nothing Then Exit Function
    Set it = NewDict()
    it("story") = "m"
    it("start") = a
    it("end") = b
    it("text") = String$(b - a, "x")
    it("segs") = "0:" & a & ":" & (b - a) & ";"
    it("ph") = ""
    it("ital") = ""
    it("zone") = "isi"
    it("headingCase") = ""
    it("lang") = "id"
    it("paraKey") = ""
    Set it("findings") = New Collection
    m("entries").Add it
    Set m("idx")(EntryKey("m", a)) = it
    SK_EYD_TestSpan = AddTestFinding(it, 0, b - a, ActiveDocument.Range(a, b).Text, saran, "ZZ-T")
End Function

Private Function AddTestFinding(ByVal it As Object, ByVal off As Long, ByVal n As Long, ByVal teks As String, _
                                ByVal saran As String, ByVal aturan As String) As String
    Dim f As Object, c As New Collection
    c.Add saran
    Set f = NewDict()
    f("aturan") = aturan
    f("kategori") = "A"
    f("mulai") = off
    f("panjang") = n
    f("teks") = teks
    Set f("saran") = c
    f("pesan") = ""
    mFindN = mFindN + 1
    f("id") = "f" & mFindN
    f("docKey") = ActiveDocument.FullName
    f("story") = it("story")
    f("paraStart") = it("start")
    f("paraKey") = it("paraKey")
    f("paraOffset") = off
    f("campur") = False
    it("findings").Add f, CStr(f("id"))
    Set mById(CStr(f("id"))) = f
    AddTestFinding = CStr(f("id"))
End Function

' R3: the busy flag (Task 27's tick and handlers return while it is set)
Public Function SK_EYD_Busy() As Boolean
    SK_EYD_Busy = gEydBusy
End Function

Public Sub SK_EYD_SetBusy(ByVal v As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    gEydBusy = v
End Sub

' Counts an event for SK_EYD_Counters (bubbleShows, ticksRun, ticksScheduled: Tasks 27 and 28;
' spellCalls, spellBlocked: Task 26).
Public Sub EydCount(ByVal name As String)
    If mCounters Is Nothing Then SK_EYD_ResetCounters
    If mCounters.Exists(name) Then mCounters(name) = mCounters(name) + 1 Else mCounters(name) = 1
End Sub

' The largest value seen for name since the last reset (tickMaxMs).
Public Sub EydCountMax(ByVal name As String, ByVal v As Double)
    If mCounters Is Nothing Then SK_EYD_ResetCounters
    If Not mCounters.Exists(name) Then
        mCounters(name) = v
    ElseIf v > CDbl(mCounters(name)) Then
        mCounters(name) = v
    End If
End Sub

Public Sub SK_EYD_ResetCounters()
    Set mCounters = NewDict()
    mCounters("bubbleShows") = 0
    mCounters("bubbleMoves") = 0                        ' Task 28: the shown finding moved (same id)
    mCounters("ticksRun") = 0
    mCounters("ticksScheduled") = 0
    mCounters("spellCalls") = 0                         ' Task 26: EydSpellOk let a speller call through
    mCounters("spellBlocked") = 0                       ' ... or stopped it (no proofing tools)
    mCounters("armCalls") = 0                           ' Task 27: calls of EydArmTick that scheduled
    mCounters("armNow") = 0                             ' ... of them EydArmTick 0 (the cold load while idle)
    mCounters("ticksSkippedTyping") = 0                 ' ticks that waited because the user was typing
    mCounters("ticksScanned") = 0                       ' ticks that re-checked at least one paragraph
    mCounters("tickMaxMs") = 0#                         ' the slowest tick (ms) since the reset
End Sub

' JSON {bubbleShows, bubbleMoves, ticksRun, ticksScheduled, spellCalls, spellBlocked, armCalls, armNow,
' ticksSkippedTyping, ticksScanned, tickMaxMs (the real-Word script reads these three), pending,
' pendingTarget, events, bubbleShown, hookInstalled}; pending (0 or 1: a live tick is scheduled), its macro
' and events (the clsEydEvents object is set) are read now (Task 27), and so are bubbleShown and
' hookInstalled (0 or 1, Task 28).
Public Function SK_EYD_Counters() As String
    If mCounters Is Nothing Then SK_EYD_ResetCounters
    If EydTickPending() Then mCounters("pending") = 1 Else mCounters("pending") = 0
    mCounters("pendingTarget") = EydPendingTarget()
    mCounters("events") = EydEventsOn()
    If EydBubbleShown() Then mCounters("bubbleShown") = 1 Else mCounters("bubbleShown") = 0
    If EydBubbleHookOn() Then mCounters("hookInstalled") = 1 Else mCounters("hookInstalled") = 0
    SK_EYD_Counters = JsonConverter.ConvertToJson(mCounters)
End Function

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
    Set it = EydEntryOf(doc, f)
    If Not it Is Nothing Then
        If EydSpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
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

' JSON array [{id, aturan, teks}] of the model entry of paragraph i of the active document's main text;
' "null" when the model has no entry there (Task 27).
Public Function SK_EYD_EntryFindings(ByVal i As Long) As String
    Dim m As Object, key As String, out As New Collection, f As Variant, d As Object
    SK_EYD_EntryFindings = "null"
    Set m = EydModelOf(ActiveDocument)
    If m Is Nothing Then Exit Function
    key = EntryKey("m", ActiveDocument.Paragraphs(i).Range.Start)
    If Not m("idx").Exists(key) Then Exit Function
    For Each f In m("idx")(key)("findings")
        Set d = NewDict()
        d("id") = f("id")
        d("aturan") = f("aturan")
        d("teks") = f("teks")
        out.Add d
    Next f
    SK_EYD_EntryFindings = JsonConverter.ConvertToJson(out)
End Function

' Final review I3: text typed at the start of the main text after the next check has read its paragraphs
' (at its first progress step after the extraction), as typing during its DoEvents would; "" = none.
Public Sub SK_EYD_SetCheckEdit(ByVal s As String)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mCheckEdit = s
End Sub

' Final review I1: JSON {count, findings: [{id, aturan, teks, story, mulai, fresh, here}]} of the active document's model:
' count is EydFindingCount (the ribbon and the panel), fresh is EydEntryFresh of the finding's entry and here
' the text the document holds at the finding's mapped span now (no finding is dropped, unlike EydResolve).
Public Function SK_EYD_ModelAudit() As String
    Dim doc As Document, m As Object, it As Variant, f As Variant, d As Object, out As New Collection
    Dim res As Object, a As Long, b As Long, r As Range, fresh As Boolean
    Set doc = ActiveDocument
    Set res = NewDict()
    res("count") = EydFindingCount(doc)
    Set m = EydModelOf(doc)
    If Not m Is Nothing Then
        For Each it In m("entries")
            If it("findings").Count > 0 Then
                fresh = EydEntryFresh(doc, it)
                For Each f In it("findings")
                    Set d = NewDict()
                    d("id") = f("id")
                    d("aturan") = f("aturan")
                    d("teks") = f("teks")
                    d("fresh") = fresh
                    d("here") = Null
                    d("story") = f("story")
                    d("mulai") = -1
                    If EydSpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
                        d("mulai") = a
                        Set r = EydStoryRange(doc, CStr(f("story")), a, b)
                        If Not r Is Nothing Then d("here") = r.Text
                    End If
                    out.Add d
                Next f
            End If
        Next it
    End If
    Set res("findings") = out
    SK_EYD_ModelAudit = JsonConverter.ConvertToJson(res)
End Function

' "zone|skipWhy" of the model entry of paragraph i of the active document's main text; "" when none.
Public Function SK_EYD_EntryZone(ByVal i As Long) As String
    Dim it As Object
    Set it = EydEntryAt(ActiveDocument, "m", ActiveDocument.Paragraphs(i).Range.Start)
    If Not it Is Nothing Then SK_EYD_EntryZone = it("zone") & "|" & it("skipWhy")
End Function

' Task 32: DataHint of the model entry of paragraph i of the active document's main text (False: none).
Public Function SK_EYD_EntryHint(ByVal i As Long) As Boolean
    SK_EYD_EntryHint = DataHint(EydEntryAt(ActiveDocument, "m", ActiveDocument.Paragraphs(i).Range.Start))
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
