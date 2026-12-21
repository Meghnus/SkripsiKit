Attribute VB_Name = "modFootnotes"
Option Explicit

' Footnote numbering from the profile key footnote.restart (format only: the note text and its citation
' style belong to the writer or the reference manager):
'   "continuous"  one count through the whole document (Word's default);
'   "perChapter"  every chapter (BAB, Heading 1) starts again at 1 (law and sharia faculties).
'
' Word restarts footnote numbers only per section or per page, a restarting section must start at 1,
' and a "continuous" section shows its start plus every earlier footnote of the document, even past
' sections that restarted (Word 365, checked 2026-12-22: start 1 after notes 1 and 1 of two restarting
' sections showed 4; start 0 showed 2). So "perChapter" means:
'   - every chapter opens its own next-page section (EnsureChapterSections). The page-number generator,
'     Penomoran Otomatis per Bab and the "awal BAB" mark make these sections already. A chapter already
'     starts a new page, so the pages and the text stay; the new section continues the page numbers and
'     its linked header / footer show what the page showed before; a document numbered by marks is
'     renumbered from its marks (RecomputePageNumbers);
'   - a section that opens with a chapter restarts at 1 (SyncFootnoteNumbers); any other section
'     (front matter, a landscape page inside a chapter, a break typed by the user) is continuous with
'     the start that makes it follow its chapter: notes of the chapter so far + 1 - notes before it in
'     the document. That start must not go below 0, so it works before BAB I and in the first chapter
'     with notes; in a later chapter such a section cannot continue its chapter's count: it restarts at
'     1 and the user is told (MidChapterNotice). The start is a fixed number, set again by Setup
'     Dokumen, BAB / Ctrl+1, Petakan Ulang, Perbarui, Ekspor PDF and every command that makes sections.
' Back to "continuous": every section continuous again; the chapter sections stay (same pages, the page
' numbers continue). Only a document SkripsiKit numbered per chapter (FN_VAR) is touched, so footnote
' options set by hand in Word stay while the profile is continuous.

Private Const FN_VAR As String = "SkripsiKit.FootnoteRestart"

Public Function FootnotesPerChapter(ByVal p As Object) As Boolean
    FootnotesPerChapter = (PStr(p, "footnote.restart", "continuous") = "perChapter")
End Function

' Setup Dokumen, BAB / Ctrl+1, Petakan Ulang, Perbarui Nomor: chapter sections when the profile numbers
' per chapter, then the footnote numbering of every section. Returns what SyncFootnoteNumbers returns.
Public Function ApplyFootnoteNumbering(ByVal doc As Document) As Long
    If FootnotesPerChapter(GetDocProfile(doc)) Then EnsureChapterSections doc
    ApplyFootnoteNumbering = SyncFootnoteNumbers(doc)
End Function

' Footnote numbering rule and start of every section (see the module comment). Makes no section.
' Returns the number of footnotes that cannot follow their chapter's count (0 = all numbered right).
Public Function SyncFootnoteNumbers(ByVal doc As Document) As Long
    Dim k As Long, sec As Section, running As Long, before As Long, n As Long, h1 As String
    If Not FootnotesPerChapter(GetDocProfile(doc)) Then
        If DocVar(doc, FN_VAR) <> "perChapter" Then Exit Function
        For k = 1 To doc.Sections.Count
            SetNoteRule doc.Sections(k), wdRestartContinuous, 1
        Next k
        DeleteVar doc, FN_VAR
        Exit Function
    End If
    SetDocVar doc, FN_VAR, "perChapter"
    h1 = doc.Styles(wdStyleHeading1).NameLocal
    For k = 1 To doc.Sections.Count
        Set sec = doc.Sections(k)
        n = sec.Range.Footnotes.Count
        If ParaStyleName(sec.Range.Paragraphs(1)) = h1 Then
            running = 0
            SetNoteRule sec, wdRestartSection, 1
        ElseIf running + 1 - before >= 0 Then
            SetNoteRule sec, wdRestartContinuous, running + 1 - before
        Else
            SetNoteRule sec, wdRestartSection, 1
            SyncFootnoteNumbers = SyncFootnoteNumbers + n
        End If
        running = running + n
        before = before + n
    Next k
End Function

' The warning for SyncFootnoteNumbers' result: notes on a page that has its own section inside a chapter.
Public Sub MidChapterNotice(ByVal stray As Long)
    If stray > 0 Then Notify T("msg.footnote.midChapter", stray)
End Sub

' Writes only what differs: Perbarui and Ekspor PDF leave an unchanged document unchanged. Word refuses a
' start other than 1 on a restarting section, so that start is set while the section is still continuous.
Private Sub SetNoteRule(ByVal sec As Section, ByVal rule As Long, ByVal start As Long)
    With sec.Range.FootnoteOptions
        If rule = wdRestartContinuous Then
            If .NumberingRule <> rule Then .NumberingRule = rule
            If .StartingNumber <> start Then .StartingNumber = start
        Else
            If .NumberingRule <> rule Then
                If .StartingNumber <> 1 Then .StartingNumber = 1
                .NumberingRule = rule
            End If
        End If
    End With
End Sub

Private Sub DeleteVar(ByVal doc As Document, ByVal nm As String)
    On Error Resume Next
    doc.Variables(nm).Delete
End Sub

' Every chapter (Heading 1) at the start of a next-page section (EnsureSectionStart). Word copies the
' section it splits into the new one; as modLandscape's BreakBefore, the new chapter section continues
' the page numbers and keeps the different first page it inherited (a chapter's first page). Its page
' break before goes, as in AutoChapter: the section break starts the page.
Private Sub EnsureChapterSections(ByVal doc As Document)
    Dim chapters As Collection, i As Long, para As Paragraph, anchor As Range, n As Long, made As Boolean
    Set chapters = ChapterParagraphs(doc)
    For i = chapters.Count To 1 Step -1                 ' last to first: earlier positions stay valid
        Set para = chapters(i)
        If para.Range.Sections(1).Range.Start <> para.Range.Start Then
            ' the chapter paragraph's own mark: it stays in that paragraph whatever is inserted before it
            Set anchor = doc.Range(para.Range.End - 1, para.Range.End - 1)
            n = doc.Sections.Count
            EnsureSectionStart doc, para
            If doc.Sections.Count > n Then
                made = True
                anchor.Sections(1).Headers(1).PageNumbers.RestartNumberingAtSection = False
                anchor.Paragraphs(1).PageBreakBefore = False
            End If
        End If
    Next i
    If made And PageMarks(doc).Count > 0 Then RecomputePageNumbers doc, True
End Sub
