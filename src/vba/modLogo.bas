Attribute VB_Name = "modLogo"
Option Explicit

' The campus logo on a cover (Kerangka Dokumen). SkripsiKit ships, downloads and links no logo: the student
' picks an image file once, a copy stays in <SK_HomeDir()>\logo\<key>.<ext> and later covers of the same
' campus use it. Without one the page keeps its placeholder "[Logo ...]", marked by a bookmark
' SK_LOGO_<n>_<height>_<width> (hundredths of a cm), so a logo picked later can take its place.
' Files go through FileSystemObject / ADODB: VBA's own file commands fail on names outside the code page.

Public Const LOGO_TEXT As String = "[Logo Universitas]"
Private Const LOGO_START As String = "[Logo "
Private Const LOGO_MARK As String = "SK_LOGO_"
Private Const LOGO_HEIGHT As Double = 3.5        ' cm; SkripsiKit's own size where the guideline states none
Private Const LOGO_WIDTH As Double = 8           ' cm; widest logo where the guideline states no width
Private Const LOGO_TYPES As String = "png jpg gif bmp"

Private mSkipped As String                       ' keys whose offer the user declined since Word started

' Logo key: one for all faculties of a university ("ugm"); a faculty's own logo and a profile that is no
' campus profile have their profile's id.
Public Function LogoKey(ByVal profileId As String, ByVal placeholder As String) As String
    Dim p() As String
    p = Split(profileId, "-")
    LogoKey = profileId
    If p(0) <> "kampus" Or placeholder <> LOGO_TEXT Then Exit Function
    LogoKey = p(1)
    If p(1) = "uin" Then LogoKey = p(1) & "-" & p(2)          ' uin-alauddin: every UIN is its own
End Function

Public Function IsLogoText(ByVal s As String) As Boolean
    IsLogoText = (Left$(s, Len(LOGO_START)) = LOGO_START)
End Function

Private Function LogoFolder() As String
    LogoFolder = SK_HomeDir() & "\logo"
End Function

' The remembered logo of key, "" when there is none (any more) or the file is damaged.
Public Function LogoFile(ByVal key As String) As String
    LogoFile = SavedPath(key)
    If Len(LogoFile) > 0 Then
        If Len(ImageType(LogoFile)) = 0 Then LogoFile = ""
    End If
End Function

Private Function SavedPath(ByVal key As String) As String
    Dim fso As Object, ext As Variant
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each ext In Split(LOGO_TYPES, " ")
        If fso.FileExists(LogoFolder() & "\" & key & "." & ext) Then
            SavedPath = LogoFolder() & "\" & key & "." & ext
            Exit Function
        End If
    Next ext
End Function

Public Sub ForgetLogo(ByVal key As String)
    Dim fso As Object, path As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    path = SavedPath(key)
    Do While Len(path) > 0
        fso.DeleteFile path, True
        path = SavedPath(key)
    Loop
End Sub

' Image type by the first bytes of the file (a wrong extension does not matter), "" for anything else. Word
' inserts a damaged picture without an error, as an empty box, so Windows (WIA) has to be able to open it.
Private Function ImageType(ByVal path As String) As String
    Dim st As Object, b As Variant, img As Object
    On Error GoTo Done
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile path
    If st.size < 16 Then Exit Function
    b = st.Read(4)
    If b(0) = &H89 And b(1) = &H50 And b(2) = &H4E And b(3) = &H47 Then ImageType = "png"
    If b(0) = &HFF And b(1) = &HD8 And b(2) = &HFF Then ImageType = "jpg"
    If b(0) = &H47 And b(1) = &H49 And b(2) = &H46 Then ImageType = "gif"
    If b(0) = &H42 And b(1) = &H4D Then ImageType = "bmp"
    st.Close
    On Error Resume Next
    Set img = CreateObject("WIA.ImageFile")
    If img Is Nothing Then Exit Function                    ' a Windows without WIA: the first bytes decide
    Err.Clear
    img.LoadFile path
    If Err.Number <> 0 Then ImageType = ""
Done:
End Function

' Copies path to the logo folder as the logo of key. False (with a message) when it is no usable image.
Public Function RememberLogo(ByVal key As String, ByVal path As String) As Boolean
    Dim fso As Object, ext As String, tmp As String
    On Error GoTo Fail
    ext = ImageType(path)
    If Len(ext) = 0 Then Notify T("msg.logo.bad"), True: Exit Function
    EnsureFolder LogoFolder()
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmp = LogoFolder() & "\" & key & ".tmp"                ' first: path may be the remembered file itself
    fso.CopyFile path, tmp, True
    fso.GetFile(tmp).Attributes = 0                        ' a read-only original must not lock the copy
    ForgetLogo key
    fso.MoveFile tmp, LogoFolder() & "\" & key & "." & ext
    RememberLogo = True
    Exit Function
Fail:
    WriteLog "ERROR logo key=" & key & " err=" & Err.Number & " " & Err.Description
    Notify T("msg.logo.bad"), True
End Function

' Word's file picker; "" when cancelled or in quiet mode.
Public Function PickLogoFile() As String
    Dim fd As Object, app As Object
    If SK_IsQuiet() Then Exit Function
    Set app = Application                                  ' late bound: no Office reference
    Set fd = app.FileDialog(3)                             ' msoFileDialogFilePicker
    fd.Title = T("msg.logo.pickTitle")
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add T("msg.logo.pickFilter"), "*.png;*.jpg;*.jpeg;*.gif;*.bmp"
    If fd.Show = -1 Then PickLogoFile = fd.SelectedItems(1)
End Function

' Before a page with a logo is inserted: no logo remembered yet, so offer to pick one. Declined or
' cancelled = not asked again for this campus until Word restarts.
Public Sub OfferLogo(ByVal key As String)
    Dim path As String
    If SK_IsQuiet() Or Len(LogoFile(key)) > 0 Or InStr(mSkipped, "|" & key & "|") > 0 Then Exit Sub
    If Ask(T("msg.logo.offer")) Then path = PickLogoFile()
    If Len(path) > 0 Then
        If RememberLogo(key, path) Then Exit Sub
    End If
    mSkipped = mSkipped & "|" & key & "|"
End Sub

' The placeholder text r (one line of a page) gets room for the logo: the picture in file path, or a bookmark
' when path is "". box = the page's {height, width} in cm, Nothing = none stated. False when Word cannot
' read the file; the placeholder stays then.
Public Function PutLogo(ByVal doc As Document, ByVal r As Range, ByVal path As String, ByVal box As Object) As Boolean
    Dim h As Double, w As Double, n As Long, bm As Bookmark
    h = LOGO_HEIGHT
    w = LOGO_WIDTH
    If Not box Is Nothing Then
        h = PNum(box, "height", h)
        w = PNum(box, "width", w)
    End If
    r.ParagraphFormat.LineSpacingRule = wdLineSpaceAtLeast  ' never clips a picture; one this high does not
    r.ParagraphFormat.LineSpacing = CmToPt(h) + 4           ' move the lines below it
    PutLogo = True
    If Len(path) > 0 Then
        PutLogo = PlacePicture(doc, r, path, CmToPt(h), CmToPt(w))
        If PutLogo Then Exit Function
    End If
    n = 1
    For Each bm In doc.Bookmarks
        If Left$(bm.Name, Len(LOGO_MARK)) = LOGO_MARK Then
            If Val(Mid$(bm.Name, Len(LOGO_MARK) + 1)) >= n Then n = Val(Mid$(bm.Name, Len(LOGO_MARK) + 1)) + 1
        End If
    Next bm
    doc.Bookmarks.Add LOGO_MARK & n & "_" & CLng(h * 100) & "_" & CLng(w * 100), r
End Function

' Replaces the text r by the picture, as large as fits in h x w points without distortion.
Private Function PlacePicture(ByVal doc As Document, ByVal r As Range, ByVal path As String, _
                              ByVal h As Single, ByVal w As Single) As Boolean
    Dim pic As InlineShape, p As Long, n As Long, k As Double, picH As Double, picW As Double
    On Error GoTo Fail
    p = r.Start
    n = r.End - p
    Set pic = doc.InlineShapes.AddPicture(path, False, True, doc.Range(p, p))
    picH = pic.Height
    picW = pic.Width
    k = h / picH
    If picW * k > w Then k = w / picW
    pic.LockAspectRatio = 0                                ' msoFalse: the project has no Office reference
    pic.Height = picH * k
    pic.Width = picW * k
    pic.LockAspectRatio = -1
    pic.AlternativeText = T("msg.logo.alt")
    doc.Range(p + 1, p + 1 + n).Delete
    PlacePicture = True
    Exit Function
Fail:
    WriteLog "WARN logo not inserted: " & Err.Number & " " & Err.Description
    If Not pic Is Nothing Then pic.Delete
End Function

' Puts the picture in place of every placeholder of this kind that SkripsiKit inserted in doc and nobody has
' changed since; returns how many.
Private Function FillPlaceholders(ByVal doc As Document, ByVal path As String, ByVal placeholder As String) As Long
    Dim i As Long, bm As Bookmark, f() As String, r As Range
    For i = doc.Bookmarks.Count To 1 Step -1
        Set bm = doc.Bookmarks(i)
        If Left$(bm.Name, Len(LOGO_MARK)) = LOGO_MARK Then
            f = Split(bm.Name, "_")
            Set r = bm.Range
            If UBound(f) = 4 And r.Text = placeholder Then
                If PlacePicture(doc, r, path, CmToPt(Val(f(3)) / 100), CmToPt(Val(f(4)) / 100)) Then
                    FillPlaceholders = FillPlaceholders + 1
                    If doc.Bookmarks.Exists(Join(f, "_")) Then doc.Bookmarks(Join(f, "_")).Delete
                End If
            End If
        End If
    Next i
End Function

' A logo chosen in the form (or by a test): remembered, and put on the pages of doc that wait for one.
' Returns the number of placeholders replaced, -1 when the file was refused.
Public Function UseLogo(ByVal doc As Document, ByVal key As String, ByVal placeholder As String, _
                        ByVal path As String) As Long
    Dim undoOpen As Boolean
    UseLogo = -1
    If Not RememberLogo(key, path) Then Exit Function
    UseLogo = 0
    If doc.ProtectionType <> wdNoProtection Or doc.ReadOnly Then Exit Function
    On Error GoTo Done
    undoOpen = BeginUndo("outline.logo")
    UseLogo = FillPlaceholders(doc, LogoFile(key), placeholder)
Done:
    If Err.Number <> 0 Then WriteLog "ERROR logo in document: " & Err.Number & " " & Err.Description
    If undoOpen Then EndUndo
End Function
