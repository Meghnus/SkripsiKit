Attribute VB_Name = "modSettings"
Option Explicit

Public Const DOCVAR_SPEC As String = "SkripsiKit.Profile"
Private Const SETUP_PREFIX As String = "SK_SETUP_"        ' Setup's bookmark and spec backup (MarkSetup)
Private Const SETUP_NOW As String = "SK_SETUP"            ' the setup number DOCVAR_SPEC belongs to
Private Const SETUP_LOOK As String = "SK_SETUPLOOK"       ' "<setup number>|<look before it>|<look after it>"
Private mSettings As Object
Private mBroken As Boolean      ' settings.json could not be read: defaults in use, the file not yet rewritten
' Parse caches (Ruling R19). Cached objects are SHARED and must be treated as read-only.
Private mResCache As Object
Private mProfCache As Object
Private mHashCache As Object
Private mResolvedCache As Object   ' id -> resolved profile (extends merged), shared: callers never change it

' ---------- settings.json ----------

Public Function SettingsPath() As String
    SettingsPath = SK_HomeDir() & "\settings.json"
End Function

Public Function UserProfileDir() As String
    UserProfileDir = SK_HomeDir() & "\profiles"
End Function

Private Function DefaultSettings() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("keysProfile") = "ctrl"
    d("formatProfile") = "umum"
    d("enabled") = True
    d("welcomed") = False
    d("tocDepth") = 3
    d("lastCustomLabel") = ""
    d("exportDir") = ""
    d("uiLanguage") = "id"
    Set d("eyd") = EydDefaultSettings()
    Set DefaultSettings = d
End Function

Private Function TryParseObject(ByVal text As String) As Object
    Dim o As Object
    On Error Resume Next
    Set o = JsonConverter.ParseJson(text)
    If Err.Number <> 0 Then Set o = Nothing
    On Error GoTo 0
    If Not o Is Nothing Then
        If TypeName(o) <> "Dictionary" Then Set o = Nothing
    End If
    Set TryParseObject = o
End Function

Public Sub LoadSettings()
    Dim d As Object, loaded As Object, k As Variant, broken As Boolean
    Set d = DefaultSettings()
    If FileExists(SettingsPath()) Then
        Set loaded = TryParseObject(ReadTextUtf8(SettingsPath()))
        If loaded Is Nothing Then
            broken = True
        Else
            For Each k In loaded.Keys
                If IsObject(loaded(k)) Then Set d(k) = loaded(k) Else d(k) = loaded(k)
            Next k
        End If
    End If
    Set mSettings = d
    mBroken = broken
    If broken Then Notify T("msg.settings.broken", SettingsPath()), True     ' after mSettings is set: T reads uiLanguage
End Sub

Public Sub SaveSettings()
    If mSettings Is Nothing Then LoadSettings
    EnsureFolder SK_HomeDir()
    WriteTextUtf8 SettingsPath(), JsonConverter.ConvertToJson(mSettings, 2)
    mBroken = False
End Sub

' Task 29 review M7: True while the settings in use are the defaults that replaced a damaged settings.json.
' Bookkeeping writes (the automatic EYD key pick) wait, so the user can still repair the file by hand.
Public Function SettingsLoadedBroken() As Boolean
    If mSettings Is Nothing Then LoadSettings
    SettingsLoadedBroken = mBroken
End Function

Public Sub SK_InvalidateCaches()
    Set mResCache = Nothing
    Set mProfCache = Nothing
    Set mHashCache = Nothing
    Set mResolvedCache = Nothing
End Sub

Public Function CloneObj(ByVal o As Object) As Object
    Set CloneObj = TryParseObject(JsonConverter.ConvertToJson(o))
End Function

Public Sub SK_ReloadSettings()
    SK_InvalidateCaches
    Set mSettings = Nothing
    LoadSettings
End Sub

Public Function SK_GetSetting(ByVal key As String) As Variant
    If mSettings Is Nothing Then LoadSettings
    If mSettings.Exists(key) Then
        If IsObject(mSettings(key)) Then Set SK_GetSetting = mSettings(key) Else SK_GetSetting = mSettings(key)
    Else
        SK_GetSetting = Empty
    End If
End Function

' Removes every setting whose key starts with prefix (e.g. "askRemember."); returns how many.
Public Function RemoveSettingsWithPrefix(ByVal prefix As String) As Long
    Dim k As Variant, gone As New Collection
    If mSettings Is Nothing Then LoadSettings
    For Each k In mSettings.Keys
        If Left$(CStr(k), Len(prefix)) = prefix Then gone.Add CStr(k)
    Next k
    For Each k In gone
        mSettings.Remove CStr(k)
    Next k
    If gone.Count > 0 Then SaveSettings
    RemoveSettingsWithPrefix = gone.Count
End Function

Public Sub SK_SetSetting(ByVal key As String, ByVal value As Variant)
    If mSettings Is Nothing Then LoadSettings
    mSettings(key) = value
    SaveSettings
End Sub

' ---------- EYD settings (Task 11) ----------

' settings.json "eyd.<name>". A partial "eyd" block (loaded over the defaults as one key) falls back
' per key to EydDefaultSettings; a missing or null key gives the default. Unknown name -> Empty.
Public Function EydSetting(ByVal name As String) As Variant
    Dim e As Object, dflt As Object
    If mSettings Is Nothing Then LoadSettings
    Set e = EydSettingsObj(False)
    If Not e Is Nothing Then
        If e.Exists(name) Then
            If IsObject(e(name)) Then
                Set EydSetting = e(name)
                Exit Function
            ElseIf Not IsNull(e(name)) And Not IsEmpty(e(name)) Then
                EydSetting = e(name)
                Exit Function
            End If
        End If
    End If
    Set dflt = EydDefaultSettings()
    If dflt.Exists(name) Then
        If IsObject(dflt(name)) Then Set EydSetting = dflt(name) Else EydSetting = dflt(name)
    End If
End Function

Public Sub SetEydSetting(ByVal name As String, ByVal value As Variant)
    Dim e As Object
    If mSettings Is Nothing Then LoadSettings
    Set e = EydSettingsObj(True)
    If IsObject(value) Then Set e(name) = value Else e(name) = value
    SaveSettings
End Sub

' test hook: eyd.<name> as JSON
Public Function SK_EYD_Setting(ByVal name As String) As String
    SK_EYD_Setting = JsonConverter.ConvertToJson(EydSetting(name))
End Function

' test hook: SetEydSetting with a JSON value
Public Sub SK_EYD_SetSetting(ByVal name As String, ByVal json As String)
    Dim d As Object
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    Set d = JsonConverter.ParseJson("{""v"":" & json & "}")
    If IsObject(d("v")) Then SetEydSetting name, d("v") Else SetEydSetting name, d("v")
End Sub

Private Function EydSettingsObj(ByVal create As Boolean) As Object
    If mSettings.Exists("eyd") Then
        If TypeName(mSettings("eyd")) = "Dictionary" Then
            Set EydSettingsObj = mSettings("eyd")
            Exit Function
        End If
    End If
    If create Then
        Set EydSettingsObj = EydDefaultSettings()
        Set mSettings("eyd") = EydSettingsObj
    End If
End Function

' ---------- JSON resources (user file overrides embedded) ----------

Public Function LoadJsonResource(ByVal key As String) As Object
    If mResCache Is Nothing Then Set mResCache = CreateObject("Scripting.Dictionary")
    If mResCache.Exists(key) Then
        Set LoadJsonResource = mResCache(key)
        Exit Function
    End If
    Set LoadJsonResource = LoadJsonResourceRaw(key)
    If Not LoadJsonResource Is Nothing Then Set mResCache(key) = LoadJsonResource
End Function

Private Function LoadJsonResourceRaw(ByVal key As String) As Object
    Dim path As String, o As Object, text As String
    path = UserProfileDir() & "\" & Replace(key, "/", "\") & ".json"
    If FileExists(path) Then
        Set o = TryParseObject(ReadTextUtf8(path))
        If o Is Nothing Then
            Notify T("msg.settings.badFile", path), True
        Else
            Set LoadJsonResourceRaw = o
            Exit Function
        End If
    End If
    text = SK_EmbeddedJson(key)
    If Len(text) > 0 Then Set LoadJsonResourceRaw = TryParseObject(text)
End Function

' The profile with its "extends" chain merged in. Cached per id like LoadJsonResource: the Setup form
' reads name, type and keywords of every profile on each key typed in "Cari pedoman", and a merge
' clones the base profile through JSON (seconds per key with 70 campus profiles). Callers read the
' result only; a caller that changes a profile works on a CloneObj copy (SpecBaseProfile).
Public Function ResolveFormatProfile(ByVal id As String, Optional ByVal depth As Long = 0) As Object
    Dim p As Object, base As Object
    If mResolvedCache Is Nothing Then Set mResolvedCache = CreateObject("Scripting.Dictionary")
    If mResolvedCache.Exists(id) Then
        Set ResolveFormatProfile = mResolvedCache(id)
        Exit Function
    End If
    Set p = LoadJsonResource("format/" & id)
    If p Is Nothing Then
        If id <> "umum" Then Notify T("msg.settings.noProfile", id), True
        Set ResolveFormatProfile = TryParseObject(SK_EmbeddedJson("format/umum"))
        Exit Function
    End If
    If p.Exists("extends") And depth < 5 Then
        Set base = CloneObj(ResolveFormatProfile(CStr(p("extends")), depth + 1))
        ' a profile with a name (source) of its own but no English one must not show its base's
        If p.Exists("name") And Not p.Exists("nameEn") And base.Exists("nameEn") Then base.Remove "nameEn"
        If p.Exists("source") And Not p.Exists("sourceEn") And base.Exists("sourceEn") Then base.Remove "sourceEn"
        DeepMerge base, p
        If base.Exists("extends") Then base.Remove "extends"
        Set ResolveFormatProfile = base
    Else
        Set ResolveFormatProfile = p
    End If
    Set mResolvedCache(id) = ResolveFormatProfile
End Function

Public Function ListFormatProfiles() As Collection
    Dim c As New Collection, keys() As String, i As Long, f As String, id As String
    On Error Resume Next
    keys = Split(SK_EmbeddedKeys(), "|")
    For i = 0 To UBound(keys)
        If Left$(keys(i), 7) = "format/" Then c.Add Mid$(keys(i), 8), Mid$(keys(i), 8)
    Next i
    f = Dir$(UserProfileDir() & "\format\*.json")
    Do While Len(f) > 0
        id = Left$(f, Len(f) - 5)
        c.Add id, id          ' duplicate keys are ignored by On Error Resume Next
        f = Dir$()
    Loop
    Set ListFormatProfiles = c
End Function

' ---------- profile access ----------

Public Function ProfileGet(ByVal p As Object, ByVal path As String) As Variant
    Dim parts() As String, i As Long, cur As Object, last As String
    parts = Split(path, ".")
    Set cur = p
    For i = 0 To UBound(parts) - 1
        If Not cur.Exists(parts(i)) Then ProfileGet = Empty: Exit Function
        If Not IsObject(cur(parts(i))) Then ProfileGet = Empty: Exit Function
        Set cur = cur(parts(i))
    Next i
    last = parts(UBound(parts))
    If TypeOf cur Is Collection Then                     ' TypeName costs 0.3 ms on a Dictionary
        ProfileGet = cur(CLng(last))
    ElseIf cur.Exists(last) Then
        If IsObject(cur(last)) Then Set ProfileGet = cur(last) Else ProfileGet = cur(last)
    Else
        ProfileGet = Empty
    End If
End Function

Public Function PNum(ByVal p As Object, ByVal path As String, ByVal dflt As Double) As Double
    Dim v As Variant
    v = ProfileGet(p, path)
    If IsEmpty(v) Or IsNull(v) Then PNum = dflt Else PNum = CDbl(v)
End Function

Public Function PStr(ByVal p As Object, ByVal path As String, ByVal dflt As String) As String
    Dim v As Variant
    v = ProfileGet(p, path)
    If IsEmpty(v) Or IsNull(v) Then PStr = dflt Else PStr = CStr(v)
End Function

' The name / source a format or keys profile shows in the interface: "nameEn" / "sourceEn" in the
' English interface when the profile has one, else the Indonesian "name" / "source".
Public Function ShownName(ByVal p As Object, ByVal dflt As String) As String
    If SK_UiLanguage() = "en" Then ShownName = PStr(p, "nameEn", "")
    If Len(ShownName) = 0 Then ShownName = PStr(p, "name", dflt)
End Function

Public Function ShownSource(ByVal p As Object, ByVal dflt As String) As String
    If SK_UiLanguage() = "en" Then ShownSource = PStr(p, "sourceEn", "")
    If Len(ShownSource) = 0 Then ShownSource = PStr(p, "source", dflt)
End Function

' The Setup line for a profile measured on theses published in the campus repository ("practice":
' verdict terbukti, number of theses, years), "" for any other profile.
Public Function PracticeLine(ByVal p As Object) As String
    PracticeLine = ""
    If PStr(p, "practice.verdict", "") <> "terbukti" Then Exit Function
    PracticeLine = T("form.frmSetup.practice", PStr(p, "practice.theses", ""), PStr(p, "practice.years", ""))
End Function

Public Function SK_PracticeLine(ByVal id As String) As String
    SK_PracticeLine = PracticeLine(ResolveFormatProfile(id))
End Function

' ---------- "Ikuti praktik repositori" (profile key "repoPractice") ----------
'
' A campus profile may carry the values its approved repository theses use where they consistently
' differ from the written guideline ("repoPractice.values": dotted profile path -> value; theses, years).
' The guideline stays the default; a document spec with "repoPractice": true lays those values over the
' base profile, under the presets and the user's own overrides (both still win).

' The measured values of profile p, Nothing when it has none.
Public Function RepoPracticeValues(ByVal p As Object) As Object
    Set RepoPracticeValues = Nothing
    If p Is Nothing Then Exit Function
    If Not p.Exists("repoPractice") Then Exit Function
    If TypeName(p("repoPractice")) <> "Dictionary" Then Exit Function
    If Not p("repoPractice").Exists("values") Then Exit Function
    If TypeName(p("repoPractice")("values")) <> "Dictionary" Then Exit Function
    If p("repoPractice")("values").Count = 0 Then Exit Function
    Set RepoPracticeValues = p("repoPractice")("values")
End Function

Public Function SpecRepoPractice(ByVal spec As Object) As Boolean
    SpecRepoPractice = False
    If Not spec.Exists("repoPractice") Then Exit Function
    If VarType(spec("repoPractice")) = vbBoolean Then SpecRepoPractice = spec("repoPractice")
End Function

Private Sub ApplyRepoPractice(ByVal p As Object)
    Dim vals As Object, k As Variant
    Set vals = RepoPracticeValues(p)
    If vals Is Nothing Then Exit Sub
    For Each k In vals.Keys
        If Not IsObject(vals(k)) Then SetPath p, CStr(k), vals(k)
    Next k
End Sub

' Setup checkbox caption: "Ikuti praktik repositori (N skripsi, years)"; "" for a profile without values.
Public Function RepoPracticeCaption(ByVal p As Object) As String
    RepoPracticeCaption = ""
    If RepoPracticeValues(p) Is Nothing Then Exit Function
    RepoPracticeCaption = T("form.frmSetup.repoPractice", PStr(p, "repoPractice.theses", ""), _
                            PStr(p, "repoPractice.years", ""))
End Function

' The hint under the checkbox: what the practice changes, in plain words ("Berubah: margin atas 3 cm; ...").
Public Function RepoPracticeHint(ByVal p As Object) As String
    Dim vals As Object, k As Variant, s As String, one As String
    RepoPracticeHint = ""
    Set vals = RepoPracticeValues(p)
    If vals Is Nothing Then Exit Function
    For Each k In vals.Keys
        If Not IsObject(vals(k)) Then
            one = T("repoPractice.path." & CStr(k), RepoValueText(vals(k)))
            If Len(s) > 0 Then s = s & "; "
            s = s & one
        End If
    Next k
    RepoPracticeHint = T("form.frmSetup.repoPracticeHint", s)
End Function

Private Function RepoValueText(ByVal v As Variant) As String
    Dim s As String
    If VarType(v) = vbBoolean Then
        If v Then RepoValueText = T("repoPractice.value.true") Else RepoValueText = T("repoPractice.value.false")
    ElseIf VarType(v) = vbString Then
        If TryT("repoPractice.value." & v, s) Then RepoValueText = s Else RepoValueText = v
    Else
        s = Replace(CStr(v), ",", ".")                       ' a number: the interface's decimal mark
        If SK_UiLanguage() <> "en" Then s = Replace(s, ".", ",")
        RepoValueText = s
    End If
End Function

' Test hook: "caption|hint" for profile id.
Public Function SK_RepoPracticeText(ByVal id As String) As String
    Dim p As Object
    Set p = ResolveFormatProfile(id)
    SK_RepoPracticeText = RepoPracticeCaption(p) & "|" & RepoPracticeHint(p)
End Function

Public Function PBool(ByVal p As Object, ByVal path As String, ByVal dflt As Boolean) As Boolean
    Dim v As Variant
    v = ProfileGet(p, path)
    If IsEmpty(v) Or IsNull(v) Then PBool = dflt Else PBool = CBool(v)
End Function

' ---------- document spec ----------

Public Function GetDocSpec(ByVal doc As Document) As Object
    Dim spec As Object, text As String
    text = DocVar(doc, DOCVAR_SPEC)
    If Len(text) > 0 Then Set spec = TryParseObject(text)
    If spec Is Nothing Then
        Set spec = CreateObject("Scripting.Dictionary")
        spec("base") = CStr(SK_GetSetting("formatProfile"))
        Set spec("presets") = CreateObject("Scripting.Dictionary")
        Set spec("overrides") = CreateObject("Scripting.Dictionary")
    End If
    If Not spec.Exists("base") Then spec("base") = CStr(SK_GetSetting("formatProfile"))
    If Not spec.Exists("presets") Then Set spec("presets") = CreateObject("Scripting.Dictionary")
    If Not spec.Exists("overrides") Then Set spec("overrides") = CreateObject("Scripting.Dictionary")
    Set GetDocSpec = spec
End Function

' ---------- Ctrl+Z after Setup Dokumen ----------
'
' Word's undo does not cover document variables, where the document keeps its setup (DOCVAR_SPEC): after
' Ctrl+Z the page setup and footnote numbering of the undone Setup were back, the stored setup was not,
' so the Setup form showed the undone choice and the next command applied it again. Each Setup therefore
' also moves a bookmark inside its own undo record: setup n deletes SK_SETUP_<n-1> and adds SK_SETUP_<n>,
' and the variable SK_SETUP_<k> keeps the spec of setup k ("-" = none yet; the one before setup n stays
' as a one-step backup). Undo and Redo bring the bookmark of the setup in force back with the rest of
' the record; SyncUndoneSetup, run before a command reads the setup, makes DOCVAR_SPEC follow it.
' The bookmark also goes when the user (or a title command, "Bab 1" typed by hand) deletes the first text of
' the document. With no setup bookmark left at all, SETUP_LOOK decides: undone only when the page and the
' footnote numbering are back to what they were before that Setup; otherwise the stored setup stays.

Public Function DocSpecText(ByVal doc As Document) As String
    DocSpecText = DocVar(doc, DOCVAR_SPEC)
End Function

' Inside Setup's undo record, after the new spec is stored; prevSpec = DocSpecText before it.
Public Sub MarkSetup(ByVal doc As Document, ByVal prevSpec As String)
    Dim n As Long, i As Long, nm As String, k As Long
    n = Val(DocVar(doc, SETUP_NOW))
    If Len(DocVar(doc, SETUP_PREFIX & n)) = 0 Then SetDocVar doc, SETUP_PREFIX & n, SpecOrNone(prevSpec)
    If doc.Bookmarks.Exists(SETUP_PREFIX & n) Then doc.Bookmarks(SETUP_PREFIX & n).Delete
    doc.Bookmarks.Add SETUP_PREFIX & (n + 1), doc.Range(0, 0)
    SetDocVar doc, SETUP_PREFIX & (n + 1), SpecOrNone(DocVar(doc, DOCVAR_SPEC))
    SetDocVar doc, SETUP_NOW, CStr(n + 1)
    SetDocVar doc, SETUP_LOOK, (n + 1) & "|" & SetupLook(doc)
    For i = doc.Variables.Count To 1 Step -1              ' older backups and an undone branch go
        nm = doc.Variables(i).Name
        If Left$(nm, Len(SETUP_PREFIX)) = SETUP_PREFIX Then
            k = Val(Mid$(nm, Len(SETUP_PREFIX) + 1))
            If k < n Or k > n + 1 Then doc.Variables(i).Delete
        End If
    Next i
End Sub

' After Setup changed the page and the footnotes: the second half of SETUP_LOOK.
Public Sub MarkSetupDone(ByVal doc As Document)
    SetDocVar doc, SETUP_LOOK, DocVar(doc, SETUP_LOOK) & "|" & SetupLook(doc)
End Sub

' What a Setup changes inside its undo record, read from the first section; "" when Word does not tell
' (a protected document).
Private Function SetupLook(ByVal doc As Document) As String
    Dim ps As PageSetup
    On Error Resume Next
    Set ps = doc.Sections(1).PageSetup
    SetupLook = Round(ps.PageWidth, 1) & ";" & Round(ps.PageHeight, 1) & ";" & Round(ps.TopMargin, 1) & ";" & _
        Round(ps.BottomMargin, 1) & ";" & Round(ps.LeftMargin, 1) & ";" & Round(ps.RightMargin, 1) & ";" & _
        CLng(ps.MirrorMargins) & ";" & doc.Sections(1).Range.FootnoteOptions.NumberingRule
End Function

' No setup bookmark is left: was setup n undone (True), or did its bookmark go with deleted text?
Private Function LookIsBefore(ByVal doc As Document, ByVal n As Long) As Boolean
    Dim parts() As String
    parts = Split(DocVar(doc, SETUP_LOOK), "|")
    If UBound(parts) <> 2 Then Exit Function              ' a document of an older SkripsiKit: keep its setup
    If Val(parts(0)) <> n Or Len(parts(1)) = 0 Or parts(1) = parts(2) Then Exit Function
    LookIsBefore = (SetupLook(doc) = parts(1))
End Function

Private Function SpecOrNone(ByVal specText As String) As String
    If Len(specText) = 0 Then SpecOrNone = "-" Else SpecOrNone = specText
End Function

' True when a Setup was undone or redone and DOCVAR_SPEC does not say so yet: k = the number of the setup
' whose bookmark is in the document, want = its stored spec ("-" = none). Only reads. Cheap when nothing
' was undone: one variable, one bookmark lookup.
Private Function SetupUndone(ByVal doc As Document, ByRef k As Long, ByRef want As String) As Boolean
    Dim n As Long, bm As Bookmark, found As Boolean
    n = Val(DocVar(doc, SETUP_NOW))
    If n = 0 Then Exit Function
    If doc.Bookmarks.Exists(SETUP_PREFIX & n) Then Exit Function
    For Each bm In doc.Bookmarks
        If Left$(bm.Name, Len(SETUP_PREFIX)) = SETUP_PREFIX Then
            k = Val(Mid$(bm.Name, Len(SETUP_PREFIX) + 1))
            found = True
        End If
    Next bm
    If Not found Then
        If Not LookIsBefore(doc, n) Then Exit Function
        k = n - 1
    End If
    want = DocVar(doc, SETUP_PREFIX & k)
    SetupUndone = (Len(want) > 0)                         ' no backup of that setup: leave the document
End Function

' The profile of the setup in force, for a check that may not write to the document: what GetDocProfile gives
' after SyncUndoneSetup. chosen = False when the document has no setup of its own (the default profile).
Public Function ProfileInForce(ByVal doc As Document, ByRef chosen As Boolean) As Object
    Dim k As Long, want As String, spec As Object
    If SetupUndone(doc, k, want) Then
        chosen = (want <> "-")
        If chosen Then Set spec = TryParseObject(want)
        If spec Is Nothing Then
            chosen = False
            Set spec = NewSpec(CStr(SK_GetSetting("formatProfile")), Nothing, Nothing)
        End If
        Set ProfileInForce = ProfileFromSpec(spec)
    Else
        chosen = (Len(DocVar(doc, DOCVAR_SPEC)) > 0)
        Set ProfileInForce = GetDocProfile(doc)
    End If
End Function

' DOCVAR_SPEC back to the setup whose bookmark is in the document (after Ctrl+Z / Ctrl+Y of a Setup).
Public Sub SyncUndoneSetup(ByVal doc As Document)
    Dim k As Long, want As String, v As Variable
    If Not SetupUndone(doc, k, want) Then Exit Sub
    If want = "-" Then
        For Each v In doc.Variables
            If v.Name = DOCVAR_SPEC Then v.Delete: Exit For
        Next v
    Else
        SetDocVar doc, DOCVAR_SPEC, want
    End If
    SetDocVar doc, SETUP_NOW, CStr(k)
    SK_InvalidateCaches
End Sub

Public Sub SetDocSpec(ByVal doc As Document, ByVal spec As Object)
    SK_InvalidateCaches
    SetDocVar doc, DOCVAR_SPEC, JsonConverter.ConvertToJson(spec)
End Sub

Public Function ProfileFromSpec(ByVal spec As Object) As Object
    Dim p As Object, presets As Object, group As Variant, choice As String
    Set p = SpecBaseProfile(spec)
    If SpecRepoPractice(spec) Then ApplyRepoPractice p           ' under the presets and the overrides
    Set presets = LoadJsonResource("presets")
    If Not presets Is Nothing And spec.Exists("presets") Then
        For Each group In spec("presets").Keys
            choice = CStr(spec("presets")(group))
            If presets.Exists(group) Then
                If presets(group).Exists(choice) Then DeepMerge p, CloneObj(presets(group)(choice))
            End If
        Next group
    End If
    If spec.Exists("overrides") Then DeepMerge p, spec("overrides")
    Set ProfileFromSpec = p
End Function

' Base profile of a spec (a clone). A custom-* base whose file is gone (other PC, Reset ke Default)
' falls back to the copy stored in the document (Ruling R27).
Private Function SpecBaseProfile(ByVal spec As Object) As Object
    Dim base As String
    base = CStr(spec("base"))
    If Left$(base, 7) = "custom-" And spec.Exists("baseProfile") Then
        If LoadJsonResource("format/" & base) Is Nothing Then
            If TypeName(spec("baseProfile")) = "Dictionary" Then
                Set SpecBaseProfile = CloneObj(spec("baseProfile"))
                Exit Function
            End If
        End If
    End If
    Set SpecBaseProfile = CloneObj(ResolveFormatProfile(base))
End Function

' Ruling R27: the first styling freezes the document's spec (base taken from the current setting),
' so a later change of the global default, Reset ke Default or another PC never restyles it.
' A custom-* base also stores its resolved profile.
Public Sub PersistDocSpec(ByVal doc As Document)
    Dim spec As Object, changed As Boolean, base As String, rp As Object
    Set spec = GetDocSpec(doc)
    changed = (Len(DocVar(doc, DOCVAR_SPEC)) = 0)
    base = CStr(spec("base"))
    If Left$(base, 7) = "custom-" Then
        If Not LoadJsonResource("format/" & base) Is Nothing Then
            Set rp = ResolveFormatProfile(base)
            If Not spec.Exists("baseProfile") Then
                changed = True
            ElseIf JsonConverter.ConvertToJson(spec("baseProfile")) <> JsonConverter.ConvertToJson(rp) Then
                changed = True
            End If
            If changed Then Set spec("baseProfile") = CloneObj(rp)
        End If
    End If
    If changed Then SetDocSpec doc, spec
End Sub

Private Function ProfileCacheKey(ByVal doc As Document) As String
    ProfileCacheKey = doc.FullName & "|" & DocVar(doc, DOCVAR_SPEC) & "|" & CStr(SK_GetSetting("formatProfile"))
End Function

' Hash of the document's resolved profile, cached next to the profile (M16).
Public Function DocProfileHash(ByVal doc As Document) As String
    Dim ck As String
    ck = ProfileCacheKey(doc)
    If mHashCache Is Nothing Then Set mHashCache = CreateObject("Scripting.Dictionary")
    If mHashCache.Exists(ck) Then
        DocProfileHash = mHashCache(ck)
        Exit Function
    End If
    If mHashCache.Count > 20 Then mHashCache.RemoveAll
    DocProfileHash = TextHash(JsonConverter.ConvertToJson(GetDocProfile(doc)))
    mHashCache(ck) = DocProfileHash
End Function

Public Function TextHash(ByVal s As String) As String
    Dim h As Double, i As Long
    For i = 1 To Len(s)
        h = h * 31 + AscW(Mid$(s, i, 1))
        h = h - Int(h / 2147483647#) * 2147483647#
    Next i
    TextHash = CStr(Len(s)) & "-" & CStr(h)
End Function

Public Function GetDocProfile(ByVal doc As Document) As Object
    Dim ck As String
    ck = ProfileCacheKey(doc)
    If mProfCache Is Nothing Then Set mProfCache = CreateObject("Scripting.Dictionary")
    If mProfCache.Exists(ck) Then
        Set GetDocProfile = mProfCache(ck)
        Exit Function
    End If
    If mProfCache.Count > 20 Then mProfCache.RemoveAll
    Set GetDocProfile = ProfileFromSpec(GetDocSpec(doc))
    Set mProfCache(ck) = GetDocProfile
End Function

Public Function Slug(ByVal s As String) As String
    Dim i As Long, c As String, out As String
    s = LCase$(Trim$(s))
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "[a-z0-9]" Then
            out = out & c
        ElseIf Right$(out, 1) <> "-" And Len(out) > 0 Then
            out = out & "-"
        End If
    Next i
    If Right$(out, 1) = "-" Then out = Left$(out, Len(out) - 1)
    If Len(out) = 0 Then out = "profil"
    Slug = out
End Function

Public Function SaveCustomProfile(ByVal displayName As String, ByVal specJson As String) As String
    Dim spec As Object, p As Object, id As String
    Set spec = ParseJsonObject(specJson)
    If spec Is Nothing Then Err.Raise 5, "SaveCustomProfile", "spec JSON tidak valid"
    Set p = ProfileFromSpec(spec)
    id = "custom-" & Slug(displayName)
    If FileExists(UserProfileDir() & "\format\" & id & ".json") Then         ' M19: never overwrite silently
        If Not Ask(T("msg.settings.profileExists", id)) Then Exit Function
    End If
    p("id") = id
    p("name") = displayName
    If p.Exists("nameEn") Then p.Remove "nameEn"                ' the base profile's English name
    If p.Exists("practice") Then p.Remove "practice"            ' measured for the campus profile, not this one
    If p.Exists("repoPractice") Then p.Remove "repoPractice"    ' (a chosen practice is already in the values)
    ' stored in the profile file as data (shown by the setup form), in both interface languages
    p("source") = "Profil buatan pengguna (" & Format$(Date, "yyyy-mm-dd") & ")"
    p("sourceEn") = "User-made profile (" & Format$(Date, "yyyy-mm-dd") & ")"
    EnsureFolder UserProfileDir() & "\format"
    SK_InvalidateCaches
    WriteTextUtf8 UserProfileDir() & "\format\" & id & ".json", JsonConverter.ConvertToJson(p, 2)
    SK_InvalidateCaches
    SaveCustomProfile = id
End Function

Public Function SK_SaveCustomProfile(ByVal displayName As String, ByVal specJson As String) As String
    SK_SaveCustomProfile = SaveCustomProfile(displayName, specJson)
End Function

Public Sub SK_SetDocSpec(ByVal json As String)
    Dim spec As Object
    Set spec = TryParseObject(json)
    If spec Is Nothing Then Err.Raise 5, "SK_SetDocSpec", "spec JSON tidak valid"
    SetDocSpec ActiveDocument, spec
End Sub

Public Function SK_ProfileValue(ByVal profileId As String, ByVal path As String) As Variant
    SK_ProfileValue = ProfileGet(ResolveFormatProfile(profileId), path)
End Function

Public Function SK_DocProfileValue(ByVal path As String) As Variant
    SK_DocProfileValue = ProfileGet(GetDocProfile(ActiveDocument), path)
End Function

Public Function ParseJsonObject(ByVal text As String) As Object
    Set ParseJsonObject = TryParseObject(text)
End Function

Public Function PList(ByVal p As Object, ByVal path As String) As Collection
    Dim parts() As String, i As Long, cur As Object, last As String
    parts = Split(path, ".")
    Set cur = p
    For i = 0 To UBound(parts) - 1
        If Not cur.Exists(parts(i)) Then Exit Function
        If Not IsObject(cur(parts(i))) Then Exit Function
        Set cur = cur(parts(i))
    Next i
    last = parts(UBound(parts))
    If cur.Exists(last) Then
        If IsObject(cur(last)) Then
            If TypeName(cur(last)) = "Collection" Then Set PList = cur(last)
        End If
    End If
End Function

' ---------- Setup dialog (shared by frmSetup and the SK_SetupSpecFor test hook, Ruling R24) ----------

' "id - name" for profile pickers (M9); LabelId gives the id back.
Public Function ProfileLabel(ByVal id As String) As String
    ProfileLabel = id & " - " & ShownName(ResolveFormatProfile(id), id)
End Function

' Mode Tugas (owner round 4): what a profile formats. Campus profiles and umum leave it out: skripsi.
Public Function DocTypes() As Variant
    DocTypes = Array("skripsi", "makalah", "proposal-kegiatan", "proposal-penelitian")
End Function

Public Function ProfileDocType(ByVal id As String) As String
    Dim p As Object
    On Error Resume Next
    Set p = ResolveFormatProfile(id)
    On Error GoTo 0
    If p Is Nothing Then ProfileDocType = "skripsi": Exit Function
    ProfileDocType = PStr(p, "docType", "skripsi")
End Function

Public Function SK_ProfileDocType(ByVal id As String) As String
    SK_ProfileDocType = ProfileDocType(id)
End Function

Public Function ProfileName(ByVal id As String) As String
    ProfileName = ShownName(ResolveFormatProfile(id), id)
End Function

' The profile's search words ("keywords" list), lowercase and space-joined; "" when it has none.
Public Function ProfileKeywords(ByVal id As String) As String
    Dim lst As Collection, v As Variant
    Set lst = PList(ResolveFormatProfile(id), "keywords")
    If lst Is Nothing Then Exit Function
    For Each v In lst
        If Not IsObject(v) Then ProfileKeywords = ProfileKeywords & " " & LCase$(CStr(v))
    Next v
    ProfileKeywords = Trim$(ProfileKeywords)
End Function

' Setup "Pedoman" search box (B4): case-insensitive, and every typed word must appear in the profile's
' shown name, its id or its keywords. An empty query matches every profile.
Public Function ProfileMatches(ByVal id As String, ByVal shown As String, ByVal query As String, _
                               Optional ByVal keywords As String = "") As Boolean
    Dim words() As String, i As Long, w As String, hay As String
    query = LCase$(Trim$(query))
    If Len(query) = 0 Then ProfileMatches = True: Exit Function
    hay = LCase$(id) & " " & LCase$(shown) & " " & LCase$(keywords)
    words = Split(query, " ")
    For i = 0 To UBound(words)
        w = words(i)
        If Len(w) > 0 Then
            If InStr(1, hay, w) = 0 Then Exit Function
        End If
    Next i
    ProfileMatches = True
End Function

' Test hook: the profile ids of document type kind whose name or id matches query, in list order ("|").
Public Function SK_ProfileSearch(ByVal kind As String, ByVal query As String) As String
    Dim ids As Collection, i As Long, id As String, out As String
    Set ids = ListFormatProfiles()
    For i = 1 To ids.Count
        id = CStr(ids(i))
        If ProfileDocType(id) = kind Then
            If ProfileMatches(id, ProfileName(id), query, ProfileKeywords(id)) Then
                If Len(out) > 0 Then out = out & "|"
                out = out & id
            End If
        End If
    Next i
    SK_ProfileSearch = out
End Function

' Combo boxes show the human text and keep the id in a hidden first column (B14): AddIdItem fills,
' ComboChoiceId reads the id of the chosen row ("" when nothing is chosen).
Public Sub AddIdItem(ByVal cbo As Object, ByVal id As String, ByVal shown As String)
    If cbo.ColumnCount <> 2 Then
        cbo.ColumnCount = 2
        cbo.ColumnWidths = "0 pt;" & CStr(CLng(cbo.Width) - 20) & " pt"
        cbo.BoundColumn = 1
        cbo.TextColumn = 2
    End If
    cbo.AddItem id
    cbo.List(cbo.ListCount - 1, 1) = shown
End Sub

' A drop-down list shows up to 20 rows, so a list of campus profiles needs no scrolling (owner round 4).
Public Sub FitListRows(ByVal cbo As Object)
    Dim n As Long
    n = cbo.ListCount
    If n < 8 Then n = 8
    If n > 20 Then n = 20
    cbo.ListRows = n
End Sub

Public Function ComboChoiceId(ByVal cbo As Object) As String
    If cbo.ListIndex >= 0 Then ComboChoiceId = CStr(cbo.List(cbo.ListIndex, 0))
End Function

Public Function SK_ProfileLabelOf(ByVal id As String) As String
    SK_ProfileLabelOf = ProfileLabel(id)
End Function

Public Function LabelId(ByVal text As String) As String
    LabelId = Trim$(Split(text & " - ", " - ")(0))
End Function

Private Function NewSpec(ByVal base As String, ByVal presets As Object, ByVal ov As Object, _
                         Optional ByVal practice As Boolean = False) As Object
    Dim spec As Object
    Set spec = CreateObject("Scripting.Dictionary")
    spec("base") = base
    If practice Then spec("repoPractice") = True
    If presets Is Nothing Then Set presets = CreateObject("Scripting.Dictionary")
    If ov Is Nothing Then Set ov = CreateObject("Scripting.Dictionary")
    Set spec("presets") = presets
    Set spec("overrides") = ov
    Set NewSpec = spec
End Function

' Text-box values the Setup dialog shows for a base profile plus the chosen presets.
Public Function SetupFieldValues(ByVal base As String, ByVal presets As Object, _
                                 Optional ByVal practice As Boolean = False) As Object
    Dim p As Object, d As Object
    Set p = ProfileFromSpec(NewSpec(base, CloneObj(presets), Nothing, practice))
    Set d = CreateObject("Scripting.Dictionary")
    d("font") = PStr(p, "body.font", "Times New Roman")
    d("size") = CStr(PNum(p, "body.size", 12))
    d("headSize") = CStr(PNum(p, "headings.1.size", 12))
    d("label") = PStr(p, "numbering.chapterLabel", "BAB")
    d("paper") = PStr(p, "page.paper", "A4")
    d("headBold") = ""                                          ' "" = follow the profile (B2)
    d("footnote") = ""                                          ' "" = follow the profile (footnote.restart)
    Set SetupFieldValues = d
End Function

' The spec the Setup dialog applies. presets holds only the groups the user picked (not "ikuti
' profil"); a field becomes an override only when it differs from base+presets. Overrides the
' dialog does not show (e.g. chapterNumber from Ubah Format Bab) are kept while the base stays (M8).
' practice = "Ikuti praktik repositori" ticked: stored as "repoPractice": true, fields compared with it.
Public Function BuildSetupSpec(ByVal doc As Document, ByVal base As String, ByVal presets As Object, _
                               ByVal vals As Object, Optional ByVal practice As Boolean = False) As Object
    Dim old As Object, ov As Object, p As Object, path As Variant, s As String, i As Long
    Set old = GetDocSpec(doc)
    If CStr(old("base")) = base Then
        If TypeName(old("overrides")) = "Dictionary" Then Set ov = CloneObj(old("overrides"))
    End If
    If ov Is Nothing Then Set ov = CreateObject("Scripting.Dictionary")
    For Each path In Array("body.font", "body.size", "headings.1.size", "page.paper", "numbering.chapterLabel")
        RemovePath ov, CStr(path)
    Next path
    For i = 2 To 6                                        ' B2: the dialog owns levels 2-6 bold
        RemovePath ov, "headings." & i & ".bold"
    Next i
    RemovePath ov, "footnote.restart"                     ' the dialog owns the footnote numbering choice
    If presets.Exists("numbering") Then RemovePath ov, "numbering.chapterNumber"
    If practice Then practice = Not RepoPracticeValues(ResolveFormatProfile(base)) Is Nothing
    Set p = ProfileFromSpec(NewSpec(base, CloneObj(presets), Nothing, practice))
    s = Trim$(CStr(vals("font")))
    If Len(s) > 0 And s <> PStr(p, "body.font", "Times New Roman") Then SetPath ov, "body.font", s
    s = Trim$(CStr(vals("size")))
    If IsNumeric(s) Then
        If CDbl(s) <> PNum(p, "body.size", 12) Then SetPath ov, "body.size", CDbl(s)
    End If
    s = Trim$(CStr(vals("headSize")))
    If IsNumeric(s) Then
        If CDbl(s) <> PNum(p, "headings.1.size", 12) Then SetPath ov, "headings.1.size", CDbl(s)
    End If
    s = Trim$(CStr(vals("paper")))
    If Len(s) > 0 And LCase$(s) <> LCase$(PStr(p, "page.paper", "A4")) Then SetPath ov, "page.paper", s
    s = Trim$(CStr(vals("label")))
    If s <> PStr(p, "numbering.chapterLabel", "BAB") Then SetPath ov, "numbering.chapterLabel", s
    ' B2: "Subjudul tebal"; "" follows the profile. Italic stays the profile's (level 4 is italic).
    If vals.Exists("headBold") Then s = Trim$(CStr(vals("headBold"))) Else s = ""
    If s = "ya" Or s = "tidak" Then
        For i = 2 To 6
            If (s = "ya") <> PBool(p, "headings." & i & ".bold", True) Then
                SetPath ov, "headings." & i & ".bold", (s = "ya")
            End If
        Next i
    End If
    ' "Catatan kaki": "" follows the profile; continuous / perChapter is written where it differs
    If vals.Exists("footnote") Then s = Trim$(CStr(vals("footnote"))) Else s = ""
    If s = "continuous" Or s = "perChapter" Then
        If s <> PStr(p, "footnote.restart", "continuous") Then SetPath ov, "footnote.restart", s
    End If
    Set BuildSetupSpec = NewSpec(base, CloneObj(presets), ov, practice)
    DropStaleNumberFormats doc, BuildSetupSpec, ov
End Function

' "Samakan semua" keeps a number format made for the old numbering. When Setup changes what
' HeadingLevelFormat reads (preset, chapter label, chapter number style, suffix), the format, style
' and trailing-character choices go; the positions stay.
Private Sub DropStaleNumberFormats(ByVal doc As Document, ByVal spec As Object, ByVal ov As Object)
    Dim oldP As Object, newP As Object, k As Variant, i As Long, changed As Boolean
    Set oldP = GetDocProfile(doc)
    Set newP = ProfileFromSpec(spec)
    For Each k In Array("numbering.preset", "numbering.chapterLabel", "numbering.chapterNumber", _
                        "numbering.chapterSuffix", "numbering.chapterTitleOnNewLine")
        If PStr(oldP, CStr(k), "") <> PStr(newP, CStr(k), "") Then changed = True
    Next k
    If Not changed Then Exit Sub
    For i = 1 To 9
        RemovePath ov, "headings." & i & ".numberFormat"
        RemovePath ov, "headings." & i & ".numberStyle"
        RemovePath ov, "headings." & i & ".trailing"
    Next i
End Sub

' Test hook: the spec Setup Dokumen builds when the user picks profileId and touches nothing else.
Public Function SK_SetupSpecFor(ByVal profileId As String, Optional ByVal practice As Boolean = False) As String
    Dim presets As Object
    Set presets = CreateObject("Scripting.Dictionary")
    SK_SetupSpecFor = JsonConverter.ConvertToJson(BuildSetupSpec(ActiveDocument, profileId, presets, _
        SetupFieldValues(profileId, presets, practice), practice))
End Function

' B2: the "Subjudul tebal" choice a document spec holds. BuildSetupSpec writes headings.2-6.bold only
' where the choice differs from the profile, so any one of those overrides names the choice (a profile
' with level 3 not bold gets only headings.3.bold for "ya"); none = "" (follow the profile).
Public Function SetupHeadBoldChoice(ByVal spec As Object) As String
    Dim v As Variant, i As Long
    If Not spec.Exists("overrides") Then Exit Function
    If TypeName(spec("overrides")) <> "Dictionary" Then Exit Function
    For i = 2 To 6
        v = ProfileGet(spec("overrides"), "headings." & i & ".bold")
        If Not (IsEmpty(v) Or IsNull(v)) Then
            If CBool(v) Then SetupHeadBoldChoice = "ya" Else SetupHeadBoldChoice = "tidak"
            Exit Function
        End If
    Next i
End Function

' The "Catatan kaki" choice a document spec holds: its footnote.restart override, "" = follow the profile.
Public Function SetupFootnoteChoice(ByVal spec As Object) As String
    Dim v As Variant
    If Not spec.Exists("overrides") Then Exit Function
    If TypeName(spec("overrides")) <> "Dictionary" Then Exit Function
    v = ProfileGet(spec("overrides"), "footnote.restart")
    If Not (IsEmpty(v) Or IsNull(v)) Then SetupFootnoteChoice = CStr(v)
End Function

' Test hook: the spec Setup builds for profileId with the "Catatan kaki" choice ("" / continuous /
' perChapter), other fields default.
Public Function SK_SetupSpecFootnote(ByVal profileId As String, ByVal choice As String) As String
    Dim presets As Object, vals As Object
    Set presets = CreateObject("Scripting.Dictionary")
    Set vals = SetupFieldValues(profileId, presets)
    vals("footnote") = choice
    SK_SetupSpecFootnote = JsonConverter.ConvertToJson( _
        BuildSetupSpec(ActiveDocument, profileId, presets, vals))
End Function

Public Function SK_FootnoteChoiceOf(ByVal specJson As String) As String
    SK_FootnoteChoiceOf = SetupFootnoteChoice(JsonConverter.ParseJson(specJson))
End Function

Public Function SK_HeadBoldChoiceOf(ByVal specJson As String) As String
    SK_HeadBoldChoiceOf = SetupHeadBoldChoice(JsonConverter.ParseJson(specJson))
End Function

' Test hook (B2): the same spec with headBold ("ya"/"tidak"/"" = follow) chosen, other fields default.
Public Function SK_SetupSpecWith(ByVal profileId As String, ByVal headBold As String) As String
    Dim presets As Object, vals As Object
    Set presets = CreateObject("Scripting.Dictionary")
    Set vals = SetupFieldValues(profileId, presets)
    vals("headBold") = headBold
    SK_SetupSpecWith = JsonConverter.ConvertToJson( _
        BuildSetupSpec(ActiveDocument, profileId, presets, vals))
End Function
