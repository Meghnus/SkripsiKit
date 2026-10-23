# Manual test checklist (per Word version)

Versions: Word 2007 / 2010 / 2013 / 2016 / 2019 / 2021 / 365, each 32- and 64-bit where available; WPS Office (Windows).

For each version:
- [ ] Install via Setup.exe without admin; SmartScreen flow understood.
- [ ] Word 2010 / 2013 (32- and 64-bit) especially: Alt+F11 > select project SkripsiKit > Tools > References shows no "MISSING:" entry and only Visual Basic For Applications, Microsoft Word xx Object Library, OLE Automation, Normal and Microsoft Forms 2.0 Object Library; Debug > Compile SkripsiKit gives no error (final review I8; build asserts the same list in build/gen/references.txt).
- [ ] Word opens without macro warning; tab "SkripsiKit" visible; no add-in UI error (Options > Advanced > Show add-in UI errors ON).
- [ ] Welcome dialog shows once; choosing Gaya Alt binds Alt+1.
- [ ] Ctrl profile: Ctrl+1 BAB, Ctrl+2 1.1, Ctrl+Alt+G caption, Ctrl+D TOC, Alt+R Roman page, Alt+N section, Alt+P remap work.
- [ ] Alt profile: Alt+1, Alt+G, Alt+D, Alt+K, Alt+Q/W work (record any Alt+letter that opens the ribbon KeyTips instead: R, Q, T, N, P, G, W, D, K, C, L, U).
- [ ] While SkripsiKit is ON, Alt+digit does not trigger Quick Access Toolbar commands; while OFF it does (native Word, R33) and the toggle message and guide say so.
- [ ] Ctrl+L, Ctrl+T, Ctrl+G, Ctrl+Alt+F, Ctrl+Shift+8, Alt+Left/Right still do their native jobs in both profiles.
- [ ] Microsoft 365: Alt+I (Copilot) unaffected / noted.
- [ ] One Ctrl+Z undoes a whole SkripsiKit action (Word 2010+); Word 2007: action works, undo may need several steps.
- [ ] TOC entry for BAB reads "BAB I PENDAHULUAN" on one line.
- [ ] Captions in a Roman-chapter document export to PDF as "Gambar 4.1".
- [ ] Page generator result correct in Print Preview (Roman front matter, Arabic from BAB I, chapter first page bottom centre).
- [ ] Toggle off restores all native shortcuts; toggle on restores profile.
- [ ] Setup Dokumen on a new document shows "(ikuti profil)"; picking kampus-its reloads the text boxes, and Terapkan gives ITS spacing (1) and margins 3/2.5/3/2.
- [ ] First styling of a document with text asks the R25 question (wording plain, Indonesian); No changes nothing (styles, text, no SkripsiKit variables).
- [ ] Petakan Ulang on a document with Heading-styled typed numbers lists the "(hapus nomor ketikan)" rows.
- [ ] Close every document, then click Gaya Ctrl, Gaya Alt and the on/off toggle on the ribbon and press Alt+Shift+0: no SkripsiKit.dotm window or taskbar entry appears, the toggle shows the real state, and on a new document Ctrl+1 (or Alt+1) still works; Word does not ask to save SkripsiKit.dotm on exit.
- [ ] Mouse wheel and touchpad two-finger scroll: in Daftar Shortcut, Generator (list of titles) and Petakan Ulang (document with more headings than fit), hovering the list and turning the wheel one notch moves it 3 rows (Windows "lines to scroll" setting); a touchpad scrolls smoothly; it stops at the first and last row; wheeling over a button scrolls the focused list; clicks, Space, arrows and Tab behave as before. After closing each form (Tutup/Batal/X/Esc/Terapkan) Word keeps working, and the wheel scrolls the document again.
- [ ] Uninstall removes tab and shortcuts; reopening a formatted thesis keeps its formatting.
- [ ] WPS: record what works (VBA, ribbon, KeyBindings) - informational only for v1.

Known limitations to confirm and note per version (documented in docs/panduan/cara-pakai.html):
- [ ] R12: after F9 / print-time field update the TOC may show "BAB I" and the title on two lines; "Perbarui Semua" fixes it.
- [ ] R21: "Bahasa Pemeriksa Ejaan" with no selection sets the whole document (incl. footnotes/headers) to Indonesian; selected English abstract stays English.
- [ ] R22: Ekspor PDF never overwrites (Nama-2.pdf, Nama-3.pdf ...).
- [ ] R16: Petakan Ulang does not auto-detect lowercase-initial or sentence-like headings; preview is shown first.
- [ ] After a Word crash the add-in may be disabled; File > Options > Add-ins > Manage: Disabled Items > Go > Enable restores it.
- [ ] Uninstall keeps %APPDATA%\SkripsiKit unless "y" is answered; Normal.dotm is unchanged (compare timestamp before/after).
