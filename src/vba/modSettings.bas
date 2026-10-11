Attribute VB_Name = "modSettings"
Option Explicit

Public Const DOCVAR_SPEC As String = "SkripsiKit.Profile"
Private mSettings As Object
' Parse caches (Ruling R19). Cached objects are SHARED and must be treated as read-only.
Private mResCache As Object
Private mProfCache As Object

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
    Dim d As Object, loaded As Object, k As Variant
    Set d = DefaultSettings()
    If FileExists(SettingsPath()) Then
        Set loaded = TryParseObject(ReadTextUtf8(SettingsPath()))
        If loaded Is Nothing Then
            Notify "Pengaturan SkripsiKit rusak, jadi dipakai pengaturan bawaan. (" & SettingsPath() & ")", True
        Else
            For Each k In loaded.Keys
                If IsObject(loaded(k)) Then Set d(k) = loaded(k) Else d(k) = loaded(k)
            Next k
        End If
    End If
    Set mSettings = d
End Sub

Public Sub SaveSettings()
    If mSettings Is Nothing Then LoadSettings
    EnsureFolder SK_HomeDir()
    WriteTextUtf8 SettingsPath(), JsonConverter.ConvertToJson(mSettings, 2)
End Sub

Public Sub SK_InvalidateCaches()
    Set mResCache = Nothing
    Set mProfCache = Nothing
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

Public Sub SK_SetSetting(ByVal key As String, ByVal value As Variant)
    If mSettings Is Nothing Then LoadSettings
    mSettings(key) = value
    SaveSettings
End Sub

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
            Notify "File profil rusak dan diabaikan: " & path, True
        Else
            Set LoadJsonResourceRaw = o
            Exit Function
        End If
    End If
    text = SK_EmbeddedJson(key)
    If Len(text) > 0 Then Set LoadJsonResourceRaw = TryParseObject(text)
End Function

Public Function ResolveFormatProfile(ByVal id As String, Optional ByVal depth As Long = 0) As Object
    Dim p As Object, base As Object
    Set p = LoadJsonResource("format/" & id)
    If p Is Nothing Then
        If id <> "umum" Then Notify "Profil format '" & id & "' tidak ditemukan, jadi dipakai profil Umum.", True
        Set ResolveFormatProfile = TryParseObject(SK_EmbeddedJson("format/umum"))
        Exit Function
    End If
    If p.Exists("extends") And depth < 5 Then
        Set base = CloneObj(ResolveFormatProfile(CStr(p("extends")), depth + 1))
        DeepMerge base, p
        If base.Exists("extends") Then base.Remove "extends"
        Set ResolveFormatProfile = base
    Else
        Set ResolveFormatProfile = p
    End If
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
    If TypeName(cur) = "Collection" Then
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

Public Sub SetDocSpec(ByVal doc As Document, ByVal spec As Object)
    SK_InvalidateCaches
    SetDocVar doc, DOCVAR_SPEC, JsonConverter.ConvertToJson(spec)
End Sub

Public Function ProfileFromSpec(ByVal spec As Object) As Object
    Dim p As Object, presets As Object, group As Variant, choice As String
    Set p = CloneObj(ResolveFormatProfile(CStr(spec("base"))))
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

Public Function GetDocProfile(ByVal doc As Document) As Object
    Dim ck As String
    ck = doc.FullName & "|" & DocVar(doc, DOCVAR_SPEC) & "|" & CStr(SK_GetSetting("formatProfile"))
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
    p("id") = id
    p("name") = displayName
    p("source") = "Profil buatan pengguna (" & Format$(Date, "yyyy-mm-dd") & ")"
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
