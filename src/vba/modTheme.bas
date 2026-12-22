Attribute VB_Name = "modTheme"
Option Explicit

' Form theme "Office modern" (docs/superpowers/specs/2026-10-24-form-theme-design.md). One table,
' profiles/ui/theme.json (embedded as "ui/theme"), gives the palettes and the style of every control
' type; tools/build.py sets its light palette at design time and ApplyFormTheme (called once per form
' by ApplyFormCaptions, at UserForm_Initialize) sets the palette chosen now:
'   - light (B) or dark (C) from the user's Office UI theme (read only, HKCU\...\Common\UI Theme;
'     "use system setting" follows Windows' AppsUseLightTheme); Windows high contrast keeps the
'     system colours;
'   - compact spacing (D) when the form is taller than the work area of the monitor Word is on;
'     a form that is still too tall gets a vertical scroll bar.
' Roles: the Default button is "primary"; a control's Tag may name "section" or "note".
' Controls the theme adds are named sk*; nothing here raises (a form must always open).

Private Type THEME_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type MONITORINFO
    cbSize As Long
    rcMonitor As THEME_RECT
    rcWork As THEME_RECT
    dwFlags As Long
End Type

Private Const HKEY_CURRENT_USER As Long = &H80000001
Private Const KEY_READ As Long = &H20019
Private Const MONITOR_DEFAULTTONEAREST As Long = 2
Private Const LOGPIXELSY As Long = 90
Private Const SPI_GETHIGHCONTRAST As Long = &H42
Private Const HCF_HIGHCONTRASTON As Long = 1

#If VBA7 Then
Private Type HIGHCONTRAST
    cbSize As Long
    dwFlags As Long
    lpszDefaultScheme As LongPtr
End Type
Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, _
    ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Private Declare PtrSafe Function RegQueryValueExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, _
    ByVal lpReserved As LongPtr, ByRef lpType As Long, ByRef lpData As Long, ByRef lpcbData As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoW Lib "user32" (ByVal hMonitor As LongPtr, ByRef lpmi As MONITORINFO) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function SystemParametersInfoHC Lib "user32" Alias "SystemParametersInfoW" ( _
    ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As HIGHCONTRAST, ByVal fuWinIni As Long) As Long
Private Declare PtrSafe Function ThemeFindWindow Lib "user32" Alias "FindWindowW" (ByVal lpClassName As LongPtr, _
    ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, _
    ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function ThemeFindWindowEx Lib "user32" Alias "FindWindowExW" (ByVal hWndParent As LongPtr, _
    ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare PtrSafe Function ThemeGetWindowRect Lib "user32" Alias "GetWindowRect" (ByVal hwnd As LongPtr, _
    ByRef lpRect As THEME_RECT) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
#Else
Private Type HIGHCONTRAST
    cbSize As Long
    dwFlags As Long
    lpszDefaultScheme As Long
End Type
Private Declare Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As Long, ByVal lpSubKey As Long, _
    ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As Long) As Long
Private Declare Function RegQueryValueExW Lib "advapi32" (ByVal hKey As Long, ByVal lpValueName As Long, _
    ByVal lpReserved As Long, ByRef lpType As Long, ByRef lpData As Long, ByRef lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long
Private Declare Function MonitorFromWindow Lib "user32" (ByVal hwnd As Long, ByVal dwFlags As Long) As Long
Private Declare Function GetMonitorInfoW Lib "user32" (ByVal hMonitor As Long, ByRef lpmi As MONITORINFO) As Long
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Private Declare Function SystemParametersInfoHC Lib "user32" Alias "SystemParametersInfoW" ( _
    ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As HIGHCONTRAST, ByVal fuWinIni As Long) As Long
Private Declare Function ThemeFindWindow Lib "user32" Alias "FindWindowW" (ByVal lpClassName As Long, _
    ByVal lpWindowName As Long) As Long
Private Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As Long, _
    ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare Function ThemeFindWindowEx Lib "user32" Alias "FindWindowExW" (ByVal hWndParent As Long, _
    ByVal hWndChildAfter As Long, ByVal lpszClass As Long, ByVal lpszWindow As Long) As Long
Private Declare Function ThemeGetWindowRect Lib "user32" Alias "GetWindowRect" (ByVal hwnd As Long, _
    ByRef lpRect As THEME_RECT) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
#End If

' test hooks (per Word session, never persisted)
Private mOverride As String         ' "" = follow Office, "light", "dark"
Private mCompactMode As String      ' "" / "auto", "on", "off"
Private mMockWorkPx As Long         ' > 0: work-area height in pixels instead of the real monitor
Private mMockDpi As Long
Private mMocked As Boolean          ' mocked Office / Windows theme values instead of the registry
Private mMockOffice As Long         ' -1 = value absent
Private mMockApps As Long
Private mHandlers As Object         ' form name -> Collection of its clsThemeButton/Drop/Focus handlers
Private mLastFocus As String         ' control the last ThemeFocusMoved found focused (tests)
Private mGlyphFont As String         ' font of the combo chevron (Segoe Fluent Icons / MDL2 Assets / Marlett)
Private mDwmLogged As Boolean        ' a DWM failure is logged once per session
Private mLastChrome As String        ' "hwnd found|dark-mode hr|caption hr" of the last form (tests)
Private mFontName As String         ' Segoe UI, or the fallback when it is not installed

' what the last ApplyFormTheme did (SK_ThemeProbe)
Private mLastTheme As String
Private mLastCompact As Boolean
Private mLastScroll As Boolean

' ---- choosing the palette --------------------------------------------------------------------

' Light or dark from the Office UI theme value (registry "UI Theme"; -1 = absent) and Windows'
' AppsUseLightTheme (-1 = absent). Office 2016+: 3 Dark Gray, 4 Black = dark; 6 "use system
' setting" and an absent value (newer Office follows Windows without writing it) = Windows' app
' mode; 0 Colorful, 5 White and anything else = light. Office 2013: 2 Dark Gray = dark. Older
' versions: light.
Public Function ThemeFromValues(ByVal ver As String, ByVal officeValue As Long, ByVal appsLight As Long) As String
    Dim major As Long
    ThemeFromValues = "light"
    major = CLng(Val(ver))
    If major >= 16 Then
        Select Case officeValue
            Case 3, 4: ThemeFromValues = "dark"
            Case 6, -1: If appsLight = 0 Then ThemeFromValues = "dark"     ' -1: never set = follows Windows
        End Select
    ElseIf major = 15 Then
        If officeValue = 2 Then ThemeFromValues = "dark"
    End If
End Function

' "light", "dark" or "system" (Windows high contrast: the form keeps the system colours).
Public Function CurrentThemeName() As String
    Dim office As Long, apps As Long
    On Error Resume Next
    If mOverride = "light" Or mOverride = "dark" Then CurrentThemeName = mOverride: Exit Function
    If HighContrastOn() Then CurrentThemeName = "system": Exit Function
    If mMocked Then
        office = mMockOffice
        apps = mMockApps
    Else
        office = RegDword("Software\Policies\Microsoft\Office\" & Application.Version & "\Common", "UI Theme")
        If office = -1 Then office = RegDword("Software\Microsoft\Office\" & Application.Version & "\Common", "UI Theme")
        apps = RegDword("Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme")
    End If
    CurrentThemeName = ThemeFromValues(Application.Version, office, apps)
End Function

Private Function HighContrastOn() As Boolean
    Dim hc As HIGHCONTRAST
    On Error Resume Next
    If mMocked Then Exit Function
    hc.cbSize = LenB(hc)
    If SystemParametersInfoHC(SPI_GETHIGHCONTRAST, LenB(hc), hc, 0) <> 0 Then
        HighContrastOn = ((hc.dwFlags And HCF_HIGHCONTRASTON) <> 0)
    End If
End Function

' A DWORD under HKEY_CURRENT_USER, read only; -1 when the key or the value is absent.
Private Function RegDword(ByVal subKey As String, ByVal valueName As String) As Long
#If VBA7 Then
    Dim hk As LongPtr
#Else
    Dim hk As Long
#End If
    Dim kind As Long, data As Long, size As Long
    RegDword = -1
    On Error GoTo Done
    If RegOpenKeyExW(HKEY_CURRENT_USER, StrPtr(subKey), 0, KEY_READ, hk) <> 0 Then Exit Function
    size = 4
    If RegQueryValueExW(hk, StrPtr(valueName), 0, kind, data, size) = 0 Then
        If kind = 4 Then RegDword = data                  ' REG_DWORD
    End If
    RegCloseKey hk
Done:
End Function

' ---- the screen ------------------------------------------------------------------------------

' Height of the work area (screen minus taskbar) of the monitor Word is on, in points; 0 = unknown.
Public Function WorkAreaPt() As Single
    Dim px As Long, dpi As Long
    On Error Resume Next
    If mMockWorkPx > 0 Then
        px = mMockWorkPx
        dpi = mMockDpi
    Else
        px = WorkAreaPx()
        dpi = ScreenDpi()
    End If
    If dpi <= 0 Then dpi = 96
    If px > 0 Then WorkAreaPt = px * 72 / dpi
End Function

Private Function WorkAreaPx() As Long
#If VBA7 Then
    Dim hwnd As LongPtr, hMon As LongPtr
#Else
    Dim hwnd As Long, hMon As Long
#End If
    Dim mi As MONITORINFO
    On Error Resume Next
    hwnd = Application.ActiveWindow.hwnd
    Err.Clear
    hMon = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST)       ' hwnd 0: the primary monitor
    If hMon = 0 Then Exit Function
    mi.cbSize = LenB(mi)
    If GetMonitorInfoW(hMon, mi) <> 0 Then WorkAreaPx = mi.rcWork.Bottom - mi.rcWork.Top
End Function

Private Function ScreenDpi() As Long
#If VBA7 Then
    Dim hdc As LongPtr
#Else
    Dim hdc As Long
#End If
    On Error Resume Next
    hdc = GetDC(0)
    If hdc = 0 Then Exit Function
    ScreenDpi = GetDeviceCaps(hdc, LOGPIXELSY)
    ReleaseDC 0, hdc
End Function

' ---- applying it -----------------------------------------------------------------------------

Public Function ThemeTable() As Object
    On Error Resume Next
    Set ThemeTable = LoadJsonResource("ui/theme")
End Function

' "RRGGBB" -> OLE colour (&HBBGGRR).
Public Function ThemeColor(ByVal hex6 As String) As Long
    On Error Resume Next
    ThemeColor = CLng("&H" & Mid$(hex6, 5, 2) & Mid$(hex6, 3, 2) & Left$(hex6, 2))
End Function

Private Function ThemeFontName(ByVal th As Object) As String
    Dim f As Variant, want As String
    On Error Resume Next
    If Len(mFontName) = 0 Then
        want = CStr(th("font")("name"))
        mFontName = CStr(th("font")("fallback"))
        For Each f In Application.FontNames
            If StrComp(CStr(f), want, vbTextCompare) = 0 Then mFontName = want: Exit For
        Next f
        If Len(mFontName) = 0 Then mFontName = "Tahoma"
    End If
    ThemeFontName = mFontName
End Function

' Sets "Prop" or "Font.Prop" on a control; a palette name becomes its colour.
Private Sub SetThemeProp(ByVal obj As Object, ByVal key As String, ByVal value As Variant, ByVal pal As Object)
    On Error Resume Next
    If VarType(value) = vbString Then
        If pal Is Nothing Then Exit Sub                     ' high contrast: colours stay the system ones
        value = ThemeColor(CStr(pal(CStr(value))))
    ElseIf pal Is Nothing Then
        If key = "BackStyle" Then Exit Sub                  ' keep the system face behind captions
    End If
    If Left$(key, 5) = "Font." Then
        CallByName obj.Font, Mid$(key, 6), VbLet, value
    Else
        CallByName obj, key, VbLet, value
    End If
End Sub

Private Sub ApplyRole(ByVal obj As Object, ByVal rules As Object, ByVal role As String, ByVal pal As Object)
    Dim k As Variant
    On Error Resume Next
    If Len(role) = 0 Then Exit Sub
    If Not rules.Exists(role) Then Exit Sub
    For Each k In rules(role).Keys
        SetThemeProp obj, CStr(k), rules(role)(k), pal
    Next k
End Sub

Private Function IsThemeControl(ByVal ctl As Object) As Boolean
    IsThemeControl = (LCase$(Left$(ctl.Name, 2)) = "sk")
End Function

Public Function ControlRole(ByVal ctl As Object) As String
    On Error Resume Next
    ControlRole = LCase$(CStr(ctl.Tag))
End Function

' From ApplyFormCaptions (UserForm_Initialize of every SkripsiKit form).
Public Sub ApplyFormTheme(ByVal frm As Object)
    Dim th As Object, pal As Object, rules As Object, ctl As Object, name As String
    Dim fontName As String, size As Single, compact As Boolean, avail As Single, tname As String
    On Error Resume Next
    Set th = ThemeTable()
    If th Is Nothing Then Exit Sub
    tname = CurrentThemeName()
    If tname <> "system" Then Set pal = th("palettes")(tname)
    Set rules = th("controls")
    avail = WorkAreaPt() - CSng(th("compact")("margin"))
    Select Case mCompactMode
        Case "on": compact = True
        Case "off": compact = False
        Case Else: compact = (avail > 0 And frm.Height > avail)
    End Select
    fontName = ThemeFontName(th)
    size = CSng(th("font")(IIf(compact, "compactSize", "size")))
    frm.Font.Name = fontName
    frm.Font.Size = size
    ApplyRole frm, rules, "Form", pal
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) Then
            name = TypeName(ctl)
            ctl.Font.Name = fontName
            ctl.Font.Size = size
            ApplyRole ctl, rules, name, pal
            If name = "CommandButton" Then
                If ctl.Default Then ApplyRole ctl, rules, "primary", pal
            End If
            ApplyRole ctl, rules, ControlRole(ctl), pal
            If compact And ControlRole(ctl) = "section" Then
                ctl.Caption = UCase$(ctl.Caption)
                ctl.Font.Size = CSng(th("font")("sectionCompactSize"))
            End If
        End If
    Next ctl
    If compact Then CompactLayout frm, CSng(th("compact")("scale"))
    EnsureTextFits frm
    SectionLines frm, pal
    ResetHandlers frm
    FlatCombos frm, pal
    FlatButtons frm, pal
    If Not pal Is Nothing Then TrackFocus frm
    PlaceButtonBar frm, pal, CSng(th("bar")("pad"))
    FitHeight frm, frm.InsideHeight, avail
    mLastTheme = tname
    mLastCompact = compact
    WindowChrome frm, tname, pal
End Sub

' The form as tall as contentHeight needs, at most avail points (0 = unknown) with a vertical scroll bar.
Private Sub FitHeight(ByVal frm As Object, ByVal contentHeight As Single, ByVal avail As Single)
    Dim chrome As Single
    On Error Resume Next
    chrome = frm.Height - frm.InsideHeight
    mLastScroll = (avail > 0 And contentHeight + chrome > avail)
    If mLastScroll Then
        frm.ScrollHeight = contentHeight
        If frm.ScrollBars = 0 Then
            frm.ScrollBars = 2                                      ' fmScrollBarsVertical
            frm.Width = frm.Width + 14
        End If
        frm.Height = avail
    Else
        If frm.ScrollBars <> 0 Then
            frm.ScrollTop = 0
            frm.ScrollBars = 0
            frm.Width = frm.Width - 14
        End If
        frm.Height = contentHeight + chrome
    End If
End Sub

' After a form's bottom rows moved down by delta points (frmSetup: the repository practice rows): the
' height, the scroll bar and the button bar follow, and a form on screen stays inside the work area.
Public Sub ThemeResize(ByVal frm As Object, ByVal delta As Single)
    Dim th As Object, contentHeight As Single
    On Error Resume Next
    If delta <> 0 Then
        Set th = ThemeTable()
        contentHeight = frm.InsideHeight
        If frm.ScrollBars <> 0 Then contentHeight = frm.ScrollHeight
        FitHeight frm, contentHeight + delta, WorkAreaPt() - CSng(th("compact")("margin"))
        If frm.Visible Then KeepOnScreen frm
    End If
    ThemeRefit frm
End Sub

' Moves a shown form up when its bottom edge is below the work area of its monitor.
Private Sub KeepOnScreen(ByVal frm As Object)
#If VBA7 Then
    Dim hwnd As LongPtr
#Else
    Dim hwnd As Long
#End If
    Dim r As THEME_RECT, mi As MONITORINFO, over As Long
    On Error Resume Next
    hwnd = OwnFormWindow("ThunderDFrame", CStr(frm.Caption))
    If hwnd = 0 Then Exit Sub
    If ThemeGetWindowRect(hwnd, r) = 0 Then Exit Sub
    mi.cbSize = LenB(mi)
    If GetMonitorInfoW(MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST), mi) = 0 Then Exit Sub
    over = r.Bottom - mi.rcWork.Bottom
    If over > r.Top - mi.rcWork.Top Then over = r.Top - mi.rcWork.Top    ' never above the top edge
    If over > 0 And r.Bottom > r.Top Then frm.Top = frm.Top - over * frm.Height / (r.Bottom - r.Top)
End Sub

' After a form moved its own buttons (frmRemap.FitLayout): the button bar follows.
Public Sub ThemeRefit(ByVal frm As Object)
    Dim th As Object, pal As Object, tname As String
    On Error Resume Next
    Set th = ThemeTable()
    If th Is Nothing Then Exit Sub
    tname = CurrentThemeName()
    If tname <> "system" Then Set pal = th("palettes")(tname)
    FlatButtons frm, pal
    PlaceButtonBar frm, pal, CSng(th("bar")("pad"))
    ThemeFocusMoved frm                                             ' FlatButtons hid the ring
End Sub

' Line height of a font in points (Segoe UI and Tahoma: about 1.36 x the size, as an AutoSize label
' measures it).
Public Function ThemeLineHeight(ByVal fontSize As Single) As Single
    ThemeLineHeight = fontSize * 1.36
End Function

' Owner report (round 4): a field is never shorter than one text line plus the MSForms text inset
' (FIELD_INSET: top inset + bottom border, measured in real Word: 3 pt above the line box, 1.5 pt
' below), and a one-line label is never shorter than its line; in compact and normal mode alike, so
' descenders (j p y g) are never cut. Grows the control downwards only.
Private Sub EnsureTextFits(ByVal frm As Object)
    Const FIELD_INSET As Single = 4.5
    Dim ctl As Object, need As Single
    On Error Resume Next
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) Then
            need = 0
            Select Case TypeName(ctl)
                Case "TextBox", "ComboBox": need = ThemeLineHeight(ctl.Font.Size) + FIELD_INSET
                Case "Label", "CheckBox", "OptionButton"
                    If ctl.Height < 2 * ThemeLineHeight(ctl.Font.Size) Then need = ThemeLineHeight(ctl.Font.Size) + 0.5
            End Select
            If need > 0 And ctl.Height < need Then ctl.Height = need + 0.5     ' + pixel snapping
        End If
    Next ctl
End Sub

' Compact (D): every vertical gap and single-line control shrinks by factor; a wrapped label keeps
' its height (its text needs it) and so does everything beside it. The map is monotonic, so
' controls that did not overlap still do not, and the order and alignment stay.
Private Sub CompactLayout(ByVal frm As Object, ByVal factor As Single)
    Dim ctl As Object, n As Long, i As Long, a() As Single, b() As Single, t As Single, bt As Single
    Dim chrome As Single
    On Error Resume Next
    If factor <= 0 Or factor >= 1 Then Exit Sub
    ReDim a(0 To frm.Controls.Count)
    ReDim b(0 To frm.Controls.Count)
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) And TypeName(ctl) = "Label" Then
            If ctl.WordWrap And ctl.Height > 24 Then
                a(n) = ctl.Top: b(n) = ctl.Top + ctl.Height: n = n + 1
            End If
        End If
    Next ctl
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) Then
            t = CompactY(ctl.Top, a, b, n, factor)
            bt = CompactY(ctl.Top + ctl.Height, a, b, n, factor)
            ctl.Top = t
            ctl.Height = bt - t
        End If
    Next ctl
    chrome = frm.Height - frm.InsideHeight
    frm.Height = CompactY(frm.InsideHeight, a, b, n, factor) + chrome
End Sub

' y after compacting: the part of [0, y] outside the kept intervals shrinks by factor.
Private Function CompactY(ByVal y As Single, ByRef a() As Single, ByRef b() As Single, ByVal n As Long, _
                          ByVal factor As Single) As Single
    Dim kept As Single, i As Long, cur As Single, lo As Single, hi As Single, best As Long
    ' length of the union of [a(i), b(i)] inside [0, y]: walk the intervals by start (few of them)
    cur = 0
    Do
        best = -1
        For i = 0 To n - 1
            If b(i) > cur And a(i) < y Then
                If best < 0 Then
                    best = i
                ElseIf a(i) < a(best) Then
                    best = i
                End If
            End If
        Next i
        If best < 0 Then Exit Do
        lo = a(best): If lo < cur Then lo = cur
        hi = b(best): If hi > y Then hi = y
        If hi > lo Then kept = kept + (hi - lo)
        If hi > cur Then cur = hi
    Loop While cur < y
    CompactY = kept + (y - kept) * factor
End Function

Private Function AddThemeLabel(ByVal frm As Object, ByVal name As String) As Object
    Dim lbl As Object
    On Error Resume Next
    Set lbl = frm.Controls(name)
    If lbl Is Nothing Then
        Err.Clear
        Set lbl = frm.Controls.Add("Forms.Label.1", name, True)
    End If
    lbl.Caption = ""
    lbl.BackStyle = 1
    lbl.TabStop = False
    lbl.WordWrap = False
    lbl.AutoSize = False
    Set AddThemeLabel = lbl
End Function

' A 1 px separator under every "section" label (B/C; the compact layout has none).
Private Sub SectionLines(ByVal frm As Object, ByVal pal As Object)
    Dim ctl As Object, ln As Object, list As New Collection
    On Error Resume Next
    If pal Is Nothing Then Exit Sub
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) Then
            If ControlRole(ctl) = "section" Then list.Add ctl
        End If
    Next ctl
    For Each ctl In list
        Set ln = AddThemeLabel(frm, "skSec" & ctl.Name)
        ln.Left = ctl.Left
        ln.Top = ctl.Top + ctl.Height + 1
        ln.Width = frm.InsideWidth - 2 * ctl.Left
        ln.Height = 0.75
        ln.BackColor = ThemeColor(CStr(pal("separator")))
    Next ctl
End Sub

' The bottom row of buttons sits on a bar the width of the form (B/C/D), with a 1 px line on top.
Private Sub PlaceButtonBar(ByVal frm As Object, ByVal pal As Object, ByVal pad As Single)
    Dim ctl As Object, rowTop As Single, above As Single, barTop As Single, found As Boolean
    Dim bar As Object, ln As Object
    On Error Resume Next
    If pal Is Nothing Then Exit Sub
    rowTop = -1
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) And TypeName(ctl) = "CommandButton" Then
            If ctl.Visible And ctl.Top > rowTop Then rowTop = ctl.Top
        End If
    Next ctl
    If rowTop < 0 Then Exit Sub
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) And ctl.Visible Then
            If ctl.Top > rowTop + 2 Then Exit Sub                   ' something under the buttons: no bar
            If TypeName(ctl) = "CommandButton" And Abs(ctl.Top - rowTop) <= 2 Then
                found = True
            ElseIf ctl.Top + ctl.Height > above Then
                above = ctl.Top + ctl.Height
            End If
        End If
    Next ctl
    If Not found Then Exit Sub
    barTop = rowTop - pad
    If barTop < above + 1 Then barTop = above + 1
    If barTop > rowTop - 1 Then barTop = rowTop - 1
    Set ln = AddThemeLabel(frm, "skBarLine")
    Set bar = AddThemeLabel(frm, "skBar")
    bar.Left = 0
    bar.Top = barTop
    bar.Width = frm.InsideWidth
    bar.Height = frm.InsideHeight - barTop
    If frm.ScrollBars <> 0 Then bar.Height = frm.ScrollHeight - barTop
    bar.BackColor = ThemeColor(CStr(pal("bar")))
    ln.Left = 0
    ln.Top = barTop
    ln.Width = frm.InsideWidth
    ln.Height = 0.75
    ln.BackColor = ThemeColor(CStr(pal("separator")))
    ln.ZOrder 1                                                     ' fmZOrderBack: the line first,
    bar.ZOrder 1                                                    ' then the bar behind it
End Sub

' Flat buttons (mockup B/C). MSForms draws a CommandButton with a 3D edge even when transparent,
' so the real button goes behind a flat face (skFace<name>: fill and 1 px border; primary = accent
' fill) with its caption on top (skCap<name>). The real button keeps Default/Cancel (Enter/Esc), Tab
' order, Space and accelerators; a click on the face runs its Public <name>_Click (clsThemeButton);
' the focused button's face gets a ring (ThemeFocusMoved, clsThemeFocus).
Private Sub FlatButtons(ByVal frm As Object, ByVal pal As Object)
    Dim ctl As Object, face As Object, cap As Object, list As New Collection, primary As Boolean
    Dim h As clsThemeButton, fresh As Boolean, textH As Single, ring As Object
    On Error Resume Next
    If pal Is Nothing Then Exit Sub
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) And TypeName(ctl) = "CommandButton" Then list.Add ctl
    Next ctl
    For Each ctl In list
        primary = IsPrimary(ctl)
        Err.Clear
        fresh = (frm.Controls("skFace" & ctl.Name) Is Nothing)
        If Err.Number <> 0 Then fresh = True
        Err.Clear
        Set face = AddThemeLabel(frm, "skFace" & ctl.Name)
        Set cap = AddThemeLabel(frm, "skCap" & ctl.Name)
        face.Left = ctl.Left
        face.Top = ctl.Top
        face.Width = ctl.Width
        face.Height = ctl.Height
        face.Visible = ctl.Visible
        face.BorderStyle = 1
        PaintButton ctl, face, cap, primary, pal
        cap.BackStyle = 0
        cap.Caption = ctl.Caption
        cap.Font.Name = ctl.Font.Name
        cap.Font.Size = ctl.Font.Size
        cap.Font.Bold = ctl.Font.Bold
        cap.TextAlign = 2                                           ' fmTextAlignCenter
        textH = ctl.Font.Size * 1.4
        cap.Left = ctl.Left + 2
        cap.Width = ctl.Width - 4
        cap.Height = textH
        cap.Top = ctl.Top + (ctl.Height - textH) / 2
        cap.Visible = ctl.Visible
        Set ring = AddThemeLabel(frm, "skRing" & ctl.Name)          ' focus ring (ThemeFocusMoved shows it)
        ring.Left = ctl.Left - 1.5
        ring.Top = ctl.Top - 1.5
        ring.Width = ctl.Width + 3
        ring.Height = ctl.Height + 3
        ring.Visible = False
        If fresh Then
            ctl.ZOrder 1                                            ' the real button behind its face
            ring.ZOrder 1                                           ' and the ring behind both
            Set h = New clsThemeButton
            Set h.Face = face
            Set h.Cap = cap
            Set h.Btn = ctl
            Set h.Frm = frm
            KeepHandler frm, h
        End If
    Next ctl
End Sub

' Colours of a button's face and caption; a disabled button loses the accent and gets a dimmed caption.
Private Sub PaintButton(ByVal btn As Object, ByVal face As Object, ByVal cap As Object, _
                        ByVal primary As Boolean, ByVal pal As Object)
    Dim fill As String, edge As String, ink As String
    fill = "button": edge = "border": ink = "text"
    If Not btn.Enabled Then
        ink = "disabled"
    ElseIf primary Then
        fill = "accent": edge = "accent": ink = "onAccent"
    End If
    face.BackColor = ThemeColor(CStr(pal(fill)))
    face.BorderColor = ThemeColor(CStr(pal(edge)))
    cap.ForeColor = ThemeColor(CStr(pal(ink)))
End Sub

' Enables or disables a button of a themed form; its flat face shows it.
Public Sub ThemeEnable(ByVal frm As Object, ByVal btn As Object, ByVal turnOn As Boolean)
    Dim face As Object, cap As Object
    btn.Enabled = turnOn
    On Error Resume Next
    Set face = frm.Controls("skFace" & btn.Name)
    Set cap = frm.Controls("skCap" & btn.Name)
    If face Is Nothing Or cap Is Nothing Then Exit Sub              ' not themed (yet): FlatButtons paints it
    PaintButton btn, face, cap, IsPrimary(btn), ThemeTable()("palettes")(CurrentThemeName())
End Sub

Private Function IsPrimary(ByVal btn As Object) As Boolean
    On Error Resume Next
    IsPrimary = btn.Default Or ControlRole(btn) = "primary"
End Function

' Handlers (clsThemeButton / clsThemeDrop / clsThemeFocus) live as long as their form's entry.
Private Sub KeepHandler(ByVal frm As Object, ByVal h As Object)
    On Error Resume Next
    If mHandlers Is Nothing Then Set mHandlers = CreateObject("Scripting.Dictionary")
    If Not mHandlers.Exists(frm.Name) Then mHandlers.Add frm.Name, New Collection
    mHandlers(frm.Name).Add h
End Sub

' From every form's UserForm_QueryClose (when the close goes ahead): the handlers hold the form and
' its controls, so they are dropped or the unloaded form would stay alive.
Public Sub ThemeRelease(ByVal frm As Object)
    ResetHandlers frm
End Sub

' Test hook helper: the face click of one button of a loaded form (clsThemeButton.Press).
Public Sub ThemePressButton(ByVal frm As Object, ByVal buttonName As String)
    Dim h As Variant
    On Error Resume Next
    For Each h In mHandlers(frm.Name)
        If TypeName(h) = "clsThemeButton" Then
            If h.Btn.Name = buttonName Then h.Press: Exit Sub
        End If
    Next h
End Sub

' Test hook: how many theme handlers a form name holds.
Public Function SK_ThemeHandlerCount(ByVal formName As String) As Long
    On Error Resume Next
    If mHandlers Is Nothing Then Exit Function
    If mHandlers.Exists(formName) Then SK_ThemeHandlerCount = mHandlers(formName).Count
End Function

Private Sub ResetHandlers(ByVal frm As Object)
    On Error Resume Next
    If mHandlers Is Nothing Then Set mHandlers = CreateObject("Scripting.Dictionary")
    If mHandlers.Exists(frm.Name) Then mHandlers.Remove frm.Name
End Sub

' Focus tracking for the button faces: every focusable control reports keys and clicks.
Private Sub TrackFocus(ByVal frm As Object)
    Dim ctl As Object, f As clsThemeFocus
    On Error Resume Next
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) Then
            Set f = New clsThemeFocus
            Set f.Frm = frm
            Select Case TypeName(ctl)
                Case "CommandButton": Set f.Btn = ctl
                Case "TextBox": Set f.Txt = ctl
                Case "ComboBox": Set f.Cbo = ctl
                Case "ListBox": Set f.Lst = ctl
                Case "CheckBox": Set f.Chk = ctl
                Case "OptionButton": Set f.Opt = ctl
                Case Else: Set f = Nothing
            End Select
            If Not f Is Nothing Then KeepHandler frm, f
        End If
    Next ctl
End Sub

' The face of the focused button gets a ring (text colour on the accent face, accent on the others).
Public Sub ThemeFocusMoved(ByVal frm As Object)
    Dim th As Object, pal As Object, tname As String, ctl As Object, active As String, face As Object
    On Error Resume Next
    tname = CurrentThemeName()
    If tname = "system" Then Exit Sub
    Set th = ThemeTable()
    Set pal = th("palettes")(tname)
    active = frm.ActiveControl.Name
    For Each ctl In frm.Controls
        If TypeName(ctl) = "CommandButton" Then
            Set face = Nothing
            Set face = frm.Controls("skRing" & ctl.Name)               ' 1.5 pt ring around the face
            If Not face Is Nothing Then
                face.BackColor = ThemeColor(CStr(pal(IIf(IsPrimary(ctl), "text", "accent"))))
                face.Visible = (ctl.Name = active) And ctl.Visible
            End If
        End If
    Next ctl
    mLastFocus = active
End Sub

' From every form's UserForm_Activate (the form is on screen now): title bar colours on the shown
' window, the focus ring, and no pre-selected text in the focused field.
Public Sub ThemeActivate(ByVal frm As Object)
    Dim th As Object, pal As Object, tname As String, ac As Object
    On Error Resume Next
    tname = CurrentThemeName()
    Set th = ThemeTable()
    If tname <> "system" Then Set pal = th("palettes")(tname)
    WindowChrome frm, tname, pal
    Set ac = frm.ActiveControl
    If TypeName(ac) = "TextBox" Or TypeName(ac) = "ComboBox" Then
        ac.SelStart = 0
        ac.SelLength = 0
    End If
    ThemeFocusMoved frm
End Sub


' Flat combo boxes: the native drop button is hidden and a flat chevron (clsThemeDrop) opens the list.
Private Sub FlatCombos(ByVal frm As Object, ByVal pal As Object)
    Dim ctl As Object, g As Object, list As New Collection, h As clsThemeDrop, sz As Single, fresh As Boolean
    On Error Resume Next
    If pal Is Nothing Then Exit Sub
    For Each ctl In frm.Controls
        If Not IsThemeControl(ctl) And TypeName(ctl) = "ComboBox" Then list.Add ctl
    Next ctl
    For Each ctl In list
        ctl.ShowDropButtonWhen = 0                                  ' fmShowDropButtonWhenNever
        Err.Clear
        fresh = (frm.Controls("skDrop" & ctl.Name) Is Nothing)
        If Err.Number <> 0 Then fresh = True
        Err.Clear
        Set g = AddThemeLabel(frm, "skDrop" & ctl.Name)
        g.BackStyle = 0
        g.Font.Name = GlyphFont()
        sz = IIf(GlyphFont() = "Marlett", 9, 7)
        g.Font.Size = sz
        g.Caption = IIf(GlyphFont() = "Marlett", "6", ChrW(&HE70D))   ' down arrow / ChevronDown
        g.TextAlign = 2                                             ' fmTextAlignCenter
        g.ForeColor = ThemeColor(CStr(pal("muted")))
        g.Width = 15
        g.Height = sz * 1.5
        g.Left = ctl.Left + ctl.Width - g.Width - 2
        g.Top = ctl.Top + (ctl.Height - g.Height) / 2 + 1
        g.Visible = ctl.Visible
        If fresh Then
            Set h = New clsThemeDrop
            Set h.Glyph = g
            Set h.Combo = ctl
            KeepHandler frm, h
        End If
    Next ctl
End Sub

Private Function GlyphFont() As String
    Dim f As Variant, want As Variant
    On Error Resume Next
    If Len(mGlyphFont) = 0 Then
        mGlyphFont = "Marlett"
        For Each want In Array("Segoe Fluent Icons", "Segoe MDL2 Assets")
            For Each f In Application.FontNames
                If StrComp(CStr(f), CStr(want), vbTextCompare) = 0 Then
                    mGlyphFont = CStr(want)
                    GlyphFont = mGlyphFont
                    Exit Function
                End If
            Next f
        Next want
    End If
    GlyphFont = mGlyphFont
End Function

' Window chrome follows the theme: dark title bar (DWMWA_USE_IMMERSIVE_DARK_MODE 20, 19 on older
' Windows 10) and on Windows 11 caption / text / border colours equal to the form's own, so the
' caption and the body match. Fails silently on older Windows (logged once).
Private Sub WindowChrome(ByVal frm As Object, ByVal tname As String, ByVal pal As Object)
#If VBA7 Then
    Dim hwnd As LongPtr
#Else
    Dim hwnd As Long
#End If
    Dim v As Long, hrDark As Long, hrCap As Long, cls As String, cap As String
    On Error GoTo Fail
    mLastChrome = "0||"
    If pal Is Nothing Then Exit Sub
    cls = "ThunderDFrame"
    cap = CStr(frm.Caption)
    hwnd = OwnFormWindow(cls, cap)                               ' a same-named form of another Word is skipped
    If hwnd = 0 Then Exit Sub
    v = IIf(tname = "dark", 1, 0)
    hrDark = DwmSetWindowAttribute(hwnd, 20, v, 4)
    If hrDark <> 0 Then hrDark = DwmSetWindowAttribute(hwnd, 19, v, 4)
    v = ThemeColor(CStr(pal("surface")))
    hrCap = DwmSetWindowAttribute(hwnd, 35, v, 4)                   ' DWMWA_CAPTION_COLOR (Windows 11)
    v = ThemeColor(CStr(pal("text")))
    DwmSetWindowAttribute hwnd, 36, v, 4                            ' DWMWA_TEXT_COLOR
    v = ThemeColor(CStr(pal("border")))
    DwmSetWindowAttribute hwnd, 34, v, 4                            ' DWMWA_BORDER_COLOR
    mLastChrome = "1|" & hrDark & "|" & hrCap
    If (hrDark <> 0 Or hrCap <> 0) And Not mDwmLogged Then
        mDwmLogged = True
        WriteLog "INFO theme: window chrome colours not supported here (dark " & hrDark & ", caption " & hrCap & ")"
    End If
    Exit Sub
Fail:
    If Not mDwmLogged Then
        mDwmLogged = True
        WriteLog "INFO theme: window chrome not themed (err " & Err.Number & " " & Err.Description & ")"
    End If
End Sub

#If VBA7 Then
Private Function OwnFormWindow(ByVal cls As String, ByVal cap As String) As LongPtr
    Dim h As LongPtr
#Else
Private Function OwnFormWindow(ByVal cls As String, ByVal cap As String) As Long
    Dim h As Long
#End If
    Dim pid As Long, n As Long
    On Error GoTo Done
    Do
        h = ThemeFindWindowEx(0, h, StrPtr(cls), StrPtr(cap))
        If h = 0 Then Exit Do
        pid = 0
        GetWindowThreadProcessId h, pid
        If pid = GetCurrentProcessId() Then OwnFormWindow = h: Exit Function
        n = n + 1
    Loop While n < 50
Done:
End Function

Public Function ThemeLastChrome() As String
    ThemeLastChrome = mLastChrome
End Function

' ---- test hooks ------------------------------------------------------------------------------

Public Sub SK_SetThemeOverride(ByVal themeName As String)
    mOverride = LCase$(themeName)
End Sub

Public Sub SK_SetThemeCompact(ByVal mode As String)
    mCompactMode = LCase$(mode)
End Sub

' Work area of a simulated monitor (pixels, dpi); 0 = the real one.
Public Sub SK_SetThemeScreen(ByVal workPx As Long, ByVal dpi As Long)
    mMockWorkPx = workPx
    mMockDpi = dpi
End Sub

' Mocked registry values for the theme choice (-1 = value absent); mocked=False reads the registry.
Public Sub SK_SetThemeMock(ByVal mocked As Boolean, Optional ByVal officeValue As Long = -1, _
                           Optional ByVal appsLight As Long = -1)
    mMocked = mocked
    mMockOffice = officeValue
    mMockApps = appsLight
End Sub

Public Sub SK_ThemeReset()
    mOverride = ""
    mCompactMode = ""
    mMockWorkPx = 0
    mMockDpi = 0
    mMocked = False
End Sub

Public Function SK_ThemeName() As String
    SK_ThemeName = CurrentThemeName()
End Function

Public Function SK_ThemeFromValues(ByVal ver As String, ByVal officeValue As Long, ByVal appsLight As Long) As String
    SK_ThemeFromValues = ThemeFromValues(ver, officeValue, appsLight)
End Function

Public Function SK_WorkAreaPt() As Single
    SK_WorkAreaPt = WorkAreaPt()
End Function

' What the last ApplyFormTheme did: "theme|compact 1/0|scroll 1/0" (modThemeProbe).
Public Function ThemeLastState() As String
    ThemeLastState = mLastTheme & "|" & IIf(mLastCompact, "1", "0") & "|" & IIf(mLastScroll, "1", "0")
End Function
