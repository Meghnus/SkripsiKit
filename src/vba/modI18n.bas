Attribute VB_Name = "modI18n"
Option Explicit

' Interface language (round 3, task 7). Texts live in profiles/lang/<id>.json (flat key -> text,
' embedded as "lang/id" and "lang/en"; a user file under profiles\lang\ overrides). Key convention:
'   ribbon.<controlId>.label|screentip|title   ribbon controls (SK_GetLabel & co in modRibbon)
'   action.<actionId>                          ActionLabel (shortcut list)
'   form.<formName>.caption                    form title
'   form.<formName>.<controlName>              control caption (ApplyFormCaptions fills these)
'   form.<formName>.<group>.<id>               combo item text (ids stay language-independent)
'   msg.<area>.<name>                          Notify / Ask / MsgBox texts, {0} {1} ... = arguments
' The language is the setting uiLanguage ("id" default, "en"). Lookup order: chosen language,
' then Indonesian, then the key itself.

Public Const LANG_DEFAULT As String = "id"

Private mLooking As Boolean       ' guard: loading a broken language file notifies, which calls T again

Public Function SK_UiLanguage() As String
    Dim v As Variant
    v = SK_GetSetting("uiLanguage")
    If IsEmpty(v) Or IsNull(v) Then
        SK_UiLanguage = LANG_DEFAULT
    ElseIf CStr(v) = "en" Then
        SK_UiLanguage = "en"
    Else
        SK_UiLanguage = LANG_DEFAULT
    End If
End Function

' Looks the key up in one language table; found tells whether the key exists there.
Private Function LookupText(ByVal lang As String, ByVal key As String, ByRef found As Boolean) As String
    Dim tbl As Object
    found = False
    On Error Resume Next
    If mLooking Then
        ' the message about a damaged user language file, raised while that file loads: the built-in
        ' table (not cached), so the user reads a text and not its key (final review #10)
        Set tbl = ParseJsonObject(SK_EmbeddedJson("lang/" & lang))
    Else
        mLooking = True
        Set tbl = LoadJsonResource("lang/" & lang)       ' cached by modSettings (SK_InvalidateCaches clears it)
        mLooking = False
    End If
    If tbl Is Nothing Then Exit Function
    If tbl.Exists(key) Then
        LookupText = CStr(tbl(key))
        found = True
    End If
End Function

Public Function TryT(ByVal key As String, ByRef text As String) As Boolean
    Dim found As Boolean
    text = LookupText(SK_UiLanguage(), key, found)
    If Not found And SK_UiLanguage() <> LANG_DEFAULT Then text = LookupText(LANG_DEFAULT, key, found)
    TryT = found
End Function

Public Function T(ByVal key As String, ParamArray args() As Variant) As String
    Dim s As String, i As Long
    If Not TryT(key, s) Then
        T = key
        Exit Function
    End If
    For i = 0 To UBound(args)
        s = Replace(s, "{" & i & "}", CStr(args(i)))
    Next i
    T = s
End Function

' Text written INTO the document (content.* keys: table headers, diagram placeholders) follows the
' document's language like its caption labels do, not the interface language: Indonesian unless the
' profile sets body.language en-US (the English "chapter" numbering preset). Lintas bahasa check
' 2026-10-24: an English interface put "Activity / Month" under an Indonesian "Tabel 1" caption.
Public Function DocT(ByVal doc As Object, ByVal key As String, ParamArray args() As Variant) As String
    Dim lang As String, s As String, i As Long, found As Boolean
    lang = LANG_DEFAULT
    On Error Resume Next
    If LCase$(PStr(GetDocProfile(doc), "body.language", "id-ID")) = "en-us" Then lang = "en"
    On Error GoTo 0
    s = LookupText(lang, key, found)
    If Not found Then s = LookupText(LANG_DEFAULT, key, found)
    If Not found Then
        DocT = key
        Exit Function
    End If
    For i = 0 To UBound(args)
        s = Replace(s, "{" & i & "}", CStr(args(i)))
    Next i
    DocT = s
End Function

' Test hook: DocT on the active document with up to one argument.
Public Function SK_DocText(ByVal key As String, Optional ByVal a0 As Variant) As String
    If IsMissing(a0) Then SK_DocText = DocT(ActiveDocument, key) Else SK_DocText = DocT(ActiveDocument, key, a0)
End Function

Public Sub SetUiLanguage(ByVal id As String)
    If id <> "en" Then id = LANG_DEFAULT
    SK_SetSetting "uiLanguage", id
    SK_InvalidateCaches
    SK_InvalidateRibbon
End Sub

' Captions of a form from its key table: the form title and every control that has a
' form.<name>.<control> entry. The JSON design values stay the Indonesian ones. Every form calls this
' first in UserForm_Initialize, so it also applies the form theme (modTheme) once per form.
Public Sub ApplyFormCaptions(ByVal frm As Object)
    Dim ctl As Object, s As String, nm As String
    nm = frm.Name
    If TryT("form." & nm & ".caption", s) Then frm.Caption = s
    On Error Resume Next
    For Each ctl In frm.Controls
        If TryT("form." & nm & "." & ctl.Name, s) Then ctl.Caption = s
    Next ctl
    ApplyFormTheme frm
End Sub

' Test hook: T with up to two arguments.
Public Function SK_I18nText(ByVal key As String, Optional ByVal a0 As Variant, Optional ByVal a1 As Variant) As String
    If IsMissing(a0) Then
        SK_I18nText = T(key)
    ElseIf IsMissing(a1) Then
        SK_I18nText = T(key, a0)
    Else
        SK_I18nText = T(key, a0, a1)
    End If
End Function
