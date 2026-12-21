Attribute VB_Name = "modExtras"
Option Explicit

' owner 2026-12-21: the Tutorial menu links. SkripsiKit is fully free: support goes to Trakteer; the
' site always offers the newest version, so "Cek Pembaruan" opens it.
Public Const URL_SUPPORT As String = "https://trakteer.id/artabangun"
Public Const URL_UPDATE As String = "https://meghnus.github.io/SkripsiKit/"
Public Const URL_REPORT As String = "https://forms.gle/i1pGNP15GKfWbfHv6"
Private gLastWebPage As String

Public Function ExportPdf() As String
    Dim doc As Document, d As Object, folder As String, base As String, out As String, n As Long
    Set doc = ActiveDocument
    UpdateAllFields doc
    folder = ExportFolder(doc.Path, CStr(SK_GetSetting("exportDir")))
    base = doc.Name
    If InStrRev(base, ".") > 0 Then base = Left$(base, InStrRev(base, ".") - 1)
    If Len(base) = 0 Then base = "Dokumen"
    EnsureFolder folder
    out = folder & "\" & base & ".pdf"
    n = 2
    Do While FileExists(out)
        If n > 999 Then Err.Raise 58, "ExportPdf", "Terlalu banyak PDF bernama sama di " & folder
        out = folder & "\" & base & "-" & n & ".pdf"
        n = n + 1
    Loop
    Set d = doc
    d.ExportAsFixedFormat OutputFileName:=out, ExportFormat:=17, OpenAfterExport:=Not SK_IsQuiet(), _
                          OptimizeFor:=0, CreateBookmarks:=1
    Notify T("msg.pdf.saved", out)
    ExportPdf = out
End Function

' I7: where the PDF goes. A document in OneDrive/SharePoint has an https:// Path that local file
' functions cannot use: the PDF then goes to exportDir or the user's Documents folder.
Public Function ExportFolder(ByVal docPath As String, ByVal exportDir As String) As String
    If Len(exportDir) > 0 Then
        ExportFolder = exportDir
    ElseIf Len(docPath) = 0 Or LCase$(Left$(docPath, 4)) = "http" Or Left$(docPath, 2) = "//" Then
        ExportFolder = DocumentsFolder()
    Else
        ExportFolder = docPath
    End If
End Function

Public Function SK_ExportFolder(ByVal docPath As String, ByVal exportDir As String) As String
    SK_ExportFolder = ExportFolder(docPath, exportDir)
End Function

Private Function DocumentsFolder() As String
    Dim s As String
    On Error Resume Next
    s = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    On Error GoTo 0
    If Len(s) = 0 Then s = Environ$("USERPROFILE") & "\Documents"
    DocumentsFolder = s
End Function

Public Sub SetProofingLanguage()
    Dim doc As Document, para As Paragraph, english As Boolean, nm As String, h1 As String, txt As String
    Dim baseLang As Long, rng As Range, story As Range, selOnly As Boolean, sStart As Long, sEnd As Long
    Set doc = ActiveDocument
    h1 = doc.Styles(wdStyleHeading1).NameLocal
    If LCase$(PStr(GetDocProfile(doc), "body.language", "id-ID")) = "en-us" Then baseLang = 1033 Else baseLang = 1057
    If Selection.Type <> wdSelectionIP And Selection.StoryType = wdMainTextStory Then
        selOnly = True
        sStart = Selection.Start
        sEnd = Selection.End
        Selection.Range.LanguageID = baseLang
    Else
        For Each story In doc.StoryRanges
            Set rng = story
            Do While Not rng Is Nothing
                rng.LanguageID = baseLang
                Set rng = rng.NextStoryRange
            Loop
        Next story
    End If
    For Each para In doc.Paragraphs
        nm = ParaStyleName(para)
        If nm = ST_NONCHAPTER Or nm = h1 Then
            txt = UCase$(Trim$(Replace(Replace(para.Range.Text, vbCr, ""), Chr$(11), " ")))
            english = (txt = "ABSTRACT")
            If english Then
                If InScope(para, selOnly, sStart, sEnd) Then para.Range.LanguageID = 1033
            End If
        ElseIf english Then
            If InScope(para, selOnly, sStart, sEnd) Then para.Range.LanguageID = 1033
        End If
    Next para
    Notify T("msg.proof.done")
End Sub

Private Function InScope(ByVal para As Paragraph, ByVal selOnly As Boolean, ByVal sStart As Long, ByVal sEnd As Long) As Boolean
    If Not selOnly Then InScope = True: Exit Function
    InScope = (para.Range.Start < sEnd And para.Range.End > sStart)
End Function

Public Sub ChangeChapterFormat(ByVal label As String, ByVal numberStyle As String)
    Dim doc As Document, spec As Object, ov As Object, num As Object, problem As String
    problem = ChapterLabelError(label)
    If Len(problem) > 0 Then Notify problem, True: Exit Sub
    Set doc = ActiveDocument
    If Not StyleConsent(doc) Then Exit Sub          ' restyles the whole document (Ruling R25)
    Set spec = GetDocSpec(doc)
    Set ov = spec("overrides")
    If ov.Exists("numbering") Then
        Set num = ov("numbering")
    Else
        Set num = CreateObject("Scripting.Dictionary")
        Set ov("numbering") = num
    End If
    num("chapterLabel") = label
    num("chapterNumber") = numberStyle
    SetDocSpec doc, spec
    EnsureStyles doc, True
    UpdateAllFields doc
End Sub

Public Sub SK_ChangeChapterFormat(ByVal label As String, ByVal numberStyle As String)
    ChangeChapterFormat label, numberStyle
End Sub

Public Sub DoChapterFormat()
    Dim label As String, current As String
    If SK_IsQuiet() Then
        Notify T("msg.chapfmt.quiet")
        Exit Sub
    End If
    current = PStr(GetDocProfile(ActiveDocument), "numbering.chapterLabel", "BAB")
    label = InputBox(T("msg.chapfmt.label"), "SkripsiKit", current)
    If StrPtr(label) = 0 Then Exit Sub
    If Ask(T("msg.chapfmt.roman")) Then
        ChangeChapterFormat Trim$(label), "roman"
    Else
        ChangeChapterFormat Trim$(label), "arabic"
    End If
End Sub

Public Sub ResetSettings()
    Dim f As String, files As New Collection, x As Variant
    Dim lexConsent As String, lexOwned As Object, lexCreated As Boolean
    If Not Ask(T("msg.reset.ask")) Then Exit Sub
    lexConsent = CStr(EydSetting("lexConsent"))                 ' F40: the Word-dictionary bookkeeping survives a reset
    Set lexOwned = EydSetting("lexOwned")
    lexCreated = CBool(EydSetting("lexCreated"))
    If FileExists(SettingsPath()) Then Kill SettingsPath()
    f = Dir$(UserProfileDir() & "\format\custom-*.json")
    Do While Len(f) > 0
        files.Add UserProfileDir() & "\format\" & f
        f = Dir$()
    Loop
    For Each x In files
        Kill CStr(x)
    Next x
    SK_ReloadSettings
    If Len(lexConsent) > 0 Then SetEydSetting "lexConsent", lexConsent
    If lexOwned.Count > 0 Then SetEydSetting "lexOwned", lexOwned
    If lexCreated Then SetEydSetting "lexCreated", True
    BindProfile CStr(SK_GetSetting("keysProfile"))
    SK_InvalidateRibbon
    Notify T("msg.reset.done")
End Sub

' The guide as PDF (tools/gen_docs.py prints it next to the HTML); without it, the HTML guide.
Public Sub ShowTutorialPdf()
    Dim path As String
    path = SK_HomeDir() & "\docs\cara-pakai.pdf"
    If FileExists(path) And Not SK_IsQuiet() Then
        CreateObject("Shell.Application").ShellExecute path
    Else
        ShowTutorial
    End If
End Sub

' Opens a web page in the default browser; quiet mode (tests, hidden Word) opens nothing.
Public Sub OpenWebPage(ByVal url As String)
    gLastWebPage = url
    If SK_IsQuiet() Then Exit Sub
    CreateObject("Shell.Application").ShellExecute url
End Sub

' Test hook: the last page OpenWebPage was asked to open.
Public Function SK_LastWebPage() As String
    SK_LastWebPage = gLastWebPage
End Function

Public Sub ShowTutorial()
    Dim path As String
    path = SK_HomeDir() & "\docs\cara-pakai.html"
    If FileExists(path) And Not SK_IsQuiet() Then
        CreateObject("Shell.Application").ShellExecute path
    Else
        ShowShortcuts
    End If
End Sub
