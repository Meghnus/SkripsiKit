# Manual test checklist (per Word version)

Versions: Word 2007 / 2010 / 2013 / 2016 / 2019 / 2021 / 365, each 32- and 64-bit where available; WPS Office (Windows).

For each version:
- [ ] Install via Setup.exe without admin; SmartScreen flow understood.
- [ ] Word 2010 / 2013 (32- and 64-bit) especially: Alt+F11 > select project SkripsiKit > Tools > References shows no "MISSING:" entry and only Visual Basic For Applications, Microsoft Word xx Object Library, OLE Automation, Normal and Microsoft Forms 2.0 Object Library; Debug > Compile SkripsiKit gives no error (final review I8; build asserts the same list in build/gen/references.txt).
- [ ] Word opens without macro warning; tab "SkripsiKit" visible; no add-in UI error (Options > Advanced > Show add-in UI errors ON).
- [ ] Welcome dialog shows once; choosing Gaya Alt binds Alt+1.
- [ ] Ctrl profile: Ctrl+1 BAB, Ctrl+2 1.1, Alt+G caption, Ctrl+D TOC, Alt+R Roman page, Alt+N section, Alt+P remap work.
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

EYD checker, Spike 1 (bubble, focus, ticks, shortcuts) - only what the dev machine cannot check (dev machine: Word 2021 64-bit, display scale 150 % = 144 DPI; see docs/research/eyd/spikes/spike-1-gelembung.md):
- [ ] Display scale 100 % and 125 % (Settings > Display > Scale, then sign out/in): run `python docs/research/eyd/spikes/probes/spike1.py <out>`; exit 0 (bubble <= 300 ms, 20 characters typed, foreground Word + focus _WwG, bubble top within one line below the word, Esc seen and passed on). Check the screenshots: the bubble's left edge is under the start of "resiko".
- [ ] Two monitors with different scale: drag Word to the other monitor and repeat (GetDpiForWindow is per window).
- [ ] Word 2010 (32- and 64-bit): Window.Hwnd does not exist there, so the probe needs the main window handle from the driver (it passes it); `_WwF > _WwB > _WwG` child chain still finds the document window; on Windows 7 GetDpiForWindow is missing and the LOGPIXELSX fallback must give the right DPI (log line `dpi_from=LOGPIXELSX`).
- [ ] Word 2010 and Microsoft 365: `--shortcuts-only` run; Ctrl+F7, Ctrl+Alt+F8, Ctrl+Alt+J and Ctrl+Alt+B still show an empty FindKey command (Ctrl+F7 was the window "Move" command in older Word).
- [ ] Microsoft 365: full run as above; note whether Word's own AutoCorrect also has resiko -> risiko (`autocorrect.entry_resiko` in realword.json; the probe switches ReplaceText off for the run and puts it back).

EYD checker, Spike 2 (right-click menus, customUI14) - only what the dev machine cannot check (dev machine: Word 2021 64-bit; see docs/research/eyd/spikes/spike-2-klik-kanan.md):
- [ ] Word 2010, 2013, 2016 (32- and 64-bit) and Microsoft 365: run `python docs/research/eyd/spikes/probes/spike2.py <out>`; the only expected failure is `first.spell` (Word's own spelling block stays above our items). Check in verdict.json: the menus row (ContextMenuText / Spell / TextTable / Heading / List / Footnote), labels change between text1 and text2, hidden cases show none of our items, ribbon A = B with onload06_14_A [1, 0] and onload06_14_B [0, 1].
- [ ] Word 2007: a template with both parts loads the 2006/01 part only; the SkripsiKit tab is complete and no add-in UI error is shown (Options > Advanced > Show add-in user interface errors ON); no right-click items (expected).
- [ ] Not yet tested anywhere: right-click a heading inside a table, a list inside a table, text in a linked style, and a word with a grammar mark; note which menu shows (ContextMenuHeadingTable, ContextMenuListTable, ContextMenuTextLinked, ContextMenuHeadingLinked, ContextMenuGrammar are the candidates from the official control list).

EYD checker, release checks (Task 34; carries from the Task 27-31 reviews). Real Word only: the hidden test Word cannot run these. Follow the Word safety rules of the house rules (own Word only, registry snapshot and restore, no real input while the owner uses the PC).

Gate rows (a failure blocks the release):
- [ ] BLOCKING, customUI14: Word 2010, 2013, 2016, 2019, 2021 and Microsoft 365 (32- and 64-bit where available), with Options > Advanced > "Show add-in user interface errors" ON (snapshot the value first, put it back after): Word accepts the 2009/07 part. The SkripsiKit tab is present and unchanged (same groups and buttons as the 2006 part, group Periksa included), no add-in UI error is shown, and the EYD items show on a real right-click of a finding. When both parts exist, Word 2010+ loads only the 14 part, so a rejected part removes the whole ribbon.
- [ ] Word 2010 (32- and 64-bit): Alt+F11 > Debug > Compile SkripsiKit gives no error with the EYD modules and forms (modEyd*, clsEydEvents, frmEydBubble, frmEydPanel, frmEydKey and the data-quote form).

Bubble (Task 28):
- [ ] Display scale 100 %, 125 % and 150 % (sign out/in after each change): put the caret in "resiko". The bubble shows within about 300 ms, without a title bar (caption strip removed), its left edge under the start of the word and its top within one line below it. Near the bottom of the window it goes above the word.
- [ ] Bubble near the right edge: a finding at the end of a line in a narrow (not maximized) Word window. Record whether the bubble runs past the window's right edge or off the screen (no left/right clamp yet).
- [ ] Focus and keys: after the bubble shows, type 20 characters at normal speed. No character is lost and the focus stays in the text (_WwG). Typing hides the bubble. Esc hides it, and Word still gets the Esc. After Esc the same finding does not come back until the caret leaves it.
- [ ] Two monitors with different scale (for example 100 % and 125 %): drag Word to the other monitor and repeat the placement row (GetDpiForWindow is per window).
- [ ] Windows 7 (no GetDpiForWindow): the bubble is placed right at 100 % and 125 %; the LOGPIXELSX fallback gives the DPI.
- [ ] Word 2010 window lookup (no Window.Hwnd): the bubble shows on the right Word window, with one and with two Word windows open, and the focus goes back to the text.
- [ ] Two documents open (Word 2013+, one window per document): open document A, then B; show the bubble in B, then in A. The bubble is never behind the active document's window.

Panel (Task 31):
- [ ] Lainnya > Panel Periksa EYD at 100/125/150 % and on two monitors: the panel opens at the right edge of the Word window, inside it, and can be moved.
- [ ] Clicking a row selects the text, scrolls to it and shows the bubble; the focus goes to the text. Record whether arrow keys in the list still work after a row click.
- [ ] With the panel open and its group drop-down ("Semua (n)") focused, open a Word dialog (for example Font) and turn the mouse wheel over its list: the dialog's list scrolls, not the panel's drop-down.
- [ ] Wheel (review I1): with the panel open, open a Setup Dokumen drop-down list (modal form) and scroll it with the wheel: the list scrolls (the foreground window is the form while its drop-down is open). With the panel open and focused, open Word's Font dialog and the Styles pane: the wheel scrolls them, not the panel. Known limitation: closing a SkripsiKit modal form opened while the panel is open removes the wheel hook until the panel is shown again.
- [ ] Focus (Task 31 fix round 2): with the panel open beside the document and "Periksa saat mengetik" on, click into the document and type 30 characters at normal speed, including a word with a finding (for example "dimana") so the live check changes the panel's list. Every character lands in the document; none goes to the panel. Then click a panel button (for example Batal or a group in the drop-down): the panel's list has the focus.
- [ ] "Terapkan semua yang aman (n)": the list shows exactly the A findings; Batal changes nothing; "Terapkan (n)" applies them in one Ctrl+Z; "sebagai Track Changes" gives tracked revisions. The author is best effort: offline or older Word shows "SkripsiKit EYD", a signed-in Microsoft 365 Word shows the account name. Afterwards Word's own user name is unchanged; on Microsoft 365 also record whether the local user-name registry value (HKCU\Software\Microsoft\Office\Common\UserInfo) changed.
- [ ] A campus profile that lowers a rule: the line "Diturunkan profil kampus: ..." names it, and the arrow is drawn correctly.

Right-click (Task 30):
- [ ] Word 2010, 2016, 2019, 2021 and Microsoft 365 (32- and 64-bit): right-click "resiko". The items "risiko (SkripsiKit)", "Abaikan", "Lihat di KBBI" and "Mengapa? (EYD)" sit below Word's own spelling block and above Cut. The labels match the bubble's texts. Plain text without a finding shows none of them.
- [ ] Shift+F10 and the menu key, once with the caret on a finding and once on plain text. Expected: no EYD items, because the cache belongs to a mouse right-click at the same selection. Record whether Word fires WindowBeforeRightClick for the keyboard menu at all; if it does, the items show for the finding under the caret.
- [ ] Read-only document (opened read-only) and protected document (Restrict Editing: filling in forms, and comments only): right-click a finding. The menu opens normally and our items do not break it; record where they sit. A fix item on a protected document shows "Dokumen ini dilindungi ..." and changes nothing.
- [ ] Not yet tested anywhere: right-click a finding in a heading inside a table, a list inside a table, text in a linked style, a heading in a linked style, and a word with a grammar mark. Note which menu shows (ContextMenuHeadingTable, ContextMenuListTable, ContextMenuTextLinked, ContextMenuHeadingLinked, ContextMenuGrammar) and whether our items are there (they are not shipped for these five yet).
- [ ] An item that getVisible hides while its label is empty: no blank row, no error.

Underline (.lex, Task 26):
- [ ] Word 2010, 2016, 2019 and Microsoft 365: click Periksa EYD in a fresh profile and answer Yes. Type "analisa" in a new paragraph: the red underline appears within a few seconds, without restarting Word. If it does not, a second Periksa EYD shows it.
- [ ] Word's "Check spelling as you type" off: the question has the unticked box "Nyalakan pemeriksaan ejaan saat mengetik". Ticked: the option is on afterwards. Unticked: no underline; bubble, panel and right-click still work; the box is not offered again.
- [ ] Office without Indonesian proofing tools: the notice "Garis bawah Word untuk kata tidak baku butuh alat pemeriksa bahasa Indonesia ..." shows once and not again on the next Periksa EYD.
- [ ] Uninstall removes only SkripsiKit's entries from ExcludeDictionaryID0421.lex. A word the user had added before, which is also in our list, stays.
- [ ] Uninstall deletes the .lex file only when SkripsiKit created it and it is empty afterwards; otherwise the file stays.

Shortcut (Task 29, P11):
- [ ] Word 2010: Ctrl+F7 is "Move window" in old Word. Record the key SkripsiKit picked (Daftar Shortcut, screentip of Periksa EYD) and that it runs Periksa EYD.
- [ ] A laptop whose F-keys need Fn: the EYD shortcut works with Fn held.
- [ ] Czech or Hungarian layout installed (AltGr+B/W/Q/X type characters there): Ctrl+Alt+B is not picked, and AltGr+B in the document still types its character.
- [ ] German or Polish layout installed: the EYD shortcut works, and no AltGr character is lost (type AltGr+Q, AltGr+E, AltGr+A in the document).
- [ ] "Ganti shortcut Periksa EYD...": the list shows only free keys; Simpan binds the new key at once; "(tanpa shortcut)" removes it, and the ribbon button still works.

Ribbon (Task 29):
- [ ] Maximized Word on a 1920 px wide screen at 100 % and 150 %: the SkripsiKit tab shows the Periksa group and the last group (SkripsiKit) without collapsing them to a single button. Record the width at which a group collapses.

Live check (Task 27):
- [ ] Add-in unload while a live tick is pending: in a document set up with SkripsiKit, with "Periksa saat mengetik" on, type a few words, then at once untick SkripsiKit in Templates and Add-ins. Wait 5 s and keep typing: no error box (for example "The macro cannot be found") appears.
- [ ] Another add-in with an Application.OnTime timer due more than 2 s ahead: record whether it still fires while "Periksa saat mengetik" runs in a live document (the guide says it can be cancelled), and that it fires with the live check off.

Data quotes (Task 32):
- [ ] Lainnya > "Tandai sebagai kutipan data" on a paragraph, a selection and a table: the look stays the same with both boxes unticked; "Miringkan" and "Beri tanda petik" change it only when ticked; one Ctrl+Z undoes it. The right-click item "Tandai sebagai kutipan data" shows on a finding. A slang-heavy paragraph shows one "Sepertinya ini kutipan data" row in the panel.

Word 2007 (P13; once per release on a VM; best effort):
- [ ] The SkripsiKit tab loads from the 2006 part only, with no add-in UI error and no right-click items. Periksa EYD and the panel work; the panel has no "Terapkan semua yang aman" button; a single Terapkan from the bubble and from the panel changes the word.
