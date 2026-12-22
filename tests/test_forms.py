import json
import re
import time
from pathlib import Path

from conftest import ROOT, run


def test_layouts_have_code_and_valid_types():
    allowed = {"Label", "TextBox", "ComboBox", "ListBox", "CommandButton", "CheckBox", "OptionButton"}
    layouts = sorted((ROOT / "src" / "forms").glob("*.json"))
    assert {p.stem for p in layouts} == {"frmShortcuts", "frmCaptionLabel", "frmRemap", "frmPageGen",
                                          "frmSetup", "frmWelcome", "frmPageNum", "frmOldDoc",
                                          "frmOutline", "frmGantt", "frmEydBubble", "frmEydKey", "frmEydPanel",
                                          "frmEydQuote", "frmCekFormat"}
    for p in layouts:
        spec = json.loads(p.read_text(encoding="utf-8"))
        assert spec["name"] == p.stem
        assert p.with_suffix(".vba").exists()
        names = [c["name"] for c in spec["controls"]]
        assert len(names) == len(set(names))
        assert {c["type"] for c in spec["controls"]} <= allowed
        code = p.with_suffix(".vba").read_text(encoding="ascii")
        for n in names:
            if n.startswith("btn"):
                assert f"Sub {n}_Click" in code, f"{p.stem}.{n} has no click handler"


def test_forms_load(word, new_doc):
    new_doc(["Kata Pengantar", "Bab"])
    assert word.Run("SK_FormSmokeTest") == "ok"


def test_save_custom_profile(word, new_doc):
    new_doc(["x"])
    spec = json.dumps({"base": "umum", "presets": {"spacing": "2"}, "overrides": {"body": {"size": 11}}})
    pid = word.Run("SK_SaveCustomProfile", "Kampus Saya!", spec)
    assert pid == "custom-kampus-saya"
    path = Path(word.Run("SK_HomeDir")) / "profiles" / "format" / f"{pid}.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["body"]["lineSpacing"] == 2 and data["body"]["size"] == 11
    assert word.Run("SK_ProfileValue", pid, "body.size") == 11
    path.unlink()


def test_setup_practice_line_only_for_measured_profiles(word, new_doc):
    """Setup Dokumen adds "Terbukti pada N skripsi repositori (years)." under the source of a profile with a
    "practice" verdict; other profiles and a custom profile saved from a measured one get no such line."""
    new_doc(["x"])
    folder = Path(word.Run("SK_HomeDir")) / "profiles" / "format"
    # no shipped profile may carry the label yet, so give a user profile one
    measured = word.Run("SK_SaveCustomProfile", "Uji Terbukti", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))
    copy = ""
    try:
        path = folder / f"{measured}.json"
        data = json.loads(path.read_text(encoding="utf-8"))
        data["practice"] = {"verdict": "terbukti", "theses": 12, "years": "2024-2026", "checked": "2026-12-22"}
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        word.Run("SK_InvalidateCaches")
        assert word.Run("SK_PracticeLine", measured) == "Terbukti pada 12 skripsi repositori (2024-2026)."
        assert word.Run("SK_PracticeLine", "umum") == ""
        copy = word.Run("SK_SaveCustomProfile", "Salinan Terbukti",
                        json.dumps({"base": measured, "presets": {}, "overrides": {}}))
        assert word.Run("SK_PracticeLine", copy) == ""
    finally:
        for pid in (measured, copy):
            if pid:
                (folder / f"{pid}.json").unlink(missing_ok=True)
        word.Run("SK_InvalidateCaches")


def test_setup_repo_practice_option(word, new_doc):
    """"Ikuti praktik repositori": the checkbox shows only for a profile with "repoPractice"; ticked, the
    measured values replace the guideline's in the document, unticked the guideline stays; a value typed in
    Setup still wins; the choice is stored in the document's spec (Setup reopens ticked, Ctrl+Z restores the
    previous setup); a custom profile saved from it carries no repoPractice."""
    doc = new_doc(["Pendahuluan", "isi"])
    folder = Path(word.Run("SK_HomeDir")) / "profiles" / "format"
    pid = word.Run("SK_SaveCustomProfile", "Uji Praktik", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))
    copy = ""
    cm = lambda pt: round(pt / 28.3465, 2)  # noqa: E731
    try:
        path = folder / f"{pid}.json"
        data = json.loads(path.read_text(encoding="utf-8"))
        data["repoPractice"] = {"theses": 12, "years": "2024-2026", "checked": "2026-12-22",
                                "values": {"page.margin.top": 3, "pageNumbers.body.position": "bottomCenter"}}
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        word.Run("SK_InvalidateCaches")
        assert word.Run("SK_RepoPracticeText", pid) == ("Ikuti praktik repositori (12 skripsi, 2024-2026)|"
                                                       "Berubah: margin atas 3 cm; nomor halaman isi di bawah tengah.")
        assert word.Run("SK_RepoPracticeText", "umum") == "|"
        # unticked (default): the guideline
        spec = json.loads(word.Run("SK_SetupSpecFor", pid))
        assert "repoPractice" not in spec
        assert word.Run("SK_ApplySetupSafe", json.dumps(spec)) is True
        assert cm(doc.Sections(1).PageSetup.TopMargin) == 4
        assert word.Run("SK_DocProfileValue", "pageNumbers.body.position") == "topRight"
        shown = word.Run("SK_FormProbe", "setup").split("|")
        assert shown[10:12] == ["1", "0"]
        guideline_spec = doc.Variables("SkripsiKit.Profile").Value
        # ticked: the measured values, and no override written for them
        spec = json.loads(word.Run("SK_SetupSpecFor", pid, True))
        assert spec == {"base": pid, "repoPractice": True, "presets": {}, "overrides": {}}
        assert word.Run("SK_ApplySetupSafe", json.dumps(spec)) is True
        assert cm(doc.Sections(1).PageSetup.TopMargin) == 3
        assert word.Run("SK_DocProfileValue", "pageNumbers.body.position") == "bottomCenter"
        shown = word.Run("SK_FormProbe", "setup").split("|")
        assert shown[10:12] == ["1", "1"]                                   # Setup reopens ticked
        assert float(shown[8]) >= float(shown[12])                          # source note below the hint
        doc.Undo()
        run(word, "numbering.update")
        assert doc.Variables("SkripsiKit.Profile").Value == guideline_spec
        # a value typed in Setup wins over the practice
        spec["overrides"] = {"page": {"margin": {"top": 2.5}}}
        assert word.Run("SK_ApplySetupSafe", json.dumps(spec)) is True
        assert cm(doc.Sections(1).PageSetup.TopMargin) == 2.5
        assert word.Run("SK_DocProfileValue", "pageNumbers.body.position") == "bottomCenter"
        # a custom profile saved from it holds the values but offers no checkbox
        copy = word.Run("SK_SaveCustomProfile", "Salinan Praktik",
                        json.dumps({"base": pid, "repoPractice": True, "presets": {}, "overrides": {}}))
        assert "repoPractice" not in json.loads((folder / f"{copy}.json").read_text(encoding="utf-8"))
        assert word.Run("SK_ProfileValue", copy, "page.margin.top") == 3
        assert word.Run("SK_RepoPracticeText", copy) == "|"
        # a profile without repoPractice: no checkbox, the source note takes its place
        word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {}, "overrides": {}}))
        shown = word.Run("SK_FormProbe", "setup").split("|")
        assert shown[10:12] == ["0", "0"] and float(shown[8]) <= 450
    finally:
        for p in (pid, copy):
            if p:
                (folder / f"{p}.json").unlink(missing_ok=True)
        word.Run("SK_InvalidateCaches")


def test_setup_input_validation(word, new_doc):
    new_doc(["x"])
    err = lambda a, b, c="BAB": word.Run("SK_SetupInputError", a, b, c)  # noqa: E731
    assert err("12", "14") == ""
    assert err("12", "12") == ""
    for bad in ("0", "-3", "7", "21", "1e999", "abc", ""):
        assert "Ukuran isi" in err(bad, "14"), bad
    for bad in ("0", "1e999", "99", ""):
        assert "judul BAB" in err("12", bad), bad
    assert "Label bab" in err("12", "14", "x" * 21)


def test_pagegen_reports_rejection(word, new_doc):
    new_doc(["x", "y"])
    word.Run("SK_ClearLastMessage")
    assert word.Run("SK_PageGen", 1, "kananAtas", True, False) is False
    assert "Belum ada BAB" in word.Run("SK_LastMessage")


def test_setup_combos_show_names_not_ids(word, new_doc):
    """B14 + B15: combos show human text and keep the id in a hidden column; the form has no big empty block."""
    new_doc(["x"])
    shown = word.Run("SK_FormProbe", "setup").split("|")
    assert shown[1] == "umum" and shown[0].startswith("Umum") and " - " not in shown[0]
    assert shown[3] == "" and shown[2] == "(ikuti profil)"          # a preset combo starts on "follow profile"
    assert shown[5] == "" and shown[6] == "(ikuti profil)"
    assert float(shown[8]) + float(shown[9]) + 12 >= float(shown[7]) - 20     # note label sits right above the buttons


def test_welcome_and_pagegen_combos_show_names(word, new_doc):
    new_doc(["Kata Pengantar", "Pendahuluan", "isi"])
    w = word.Run("SK_FormProbe", "welcome").split("|")
    assert w[1] == "umum" and " - " not in w[0] and not w[0].startswith("umum")
    g = word.Run("SK_FormProbe", "pagegen").split("|")
    assert g[1] == "" and g[0].startswith("Ikuti profil")            # a campus rule is not overridden
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"pagenum": "kananBawahBab"}, "overrides": {}}))
    g = word.Run("SK_FormProbe", "pagegen").split("|")
    assert g[1] == "kananBawahBab" and g[0].startswith("Kanan bawah") and "kananBawahBab" not in g[0]


def test_welcome_has_no_empty_band_between_text_and_radios(word, new_doc):
    """P1: the radios sit right under the intro text; the form is no taller than its content."""
    new_doc(["x"])
    w = word.Run("SK_FormProbe", "welcome").split("|")
    intro_bottom, radio_top, btn_top, height = (float(v.replace(",", ".")) for v in w[2:6])
    assert radio_top - intro_bottom <= 12
    assert height - (btn_top + 24) <= 60


def test_remap_rows_ticked_without_full_row_highlight(word, new_doc):
    """P2: rows show a tick, none is drawn as a selected (blue) row, and the list is sized to its rows."""
    new_doc(["BAB I PENDAHULUAN", "isi", "1.1 Latar Belakang", "isi"])
    n, ticked, selected, lst_top, lst_h, btn_top, form_h = (float(v.replace(",", ".")) for v in
                                                           word.Run("SK_FormProbe", "remap").split("|"))
    assert n >= 2 and ticked == n, "every found heading starts ticked"
    assert selected == 0, "ticked rows must not be selected (blue)"
    assert lst_h < 150, "no big empty area under the list"
    assert btn_top - (lst_top + lst_h) <= 12 and form_h - (btn_top + 24) <= 60


def test_shortcut_list_is_two_aligned_columns_with_drive_note(word):
    text = word.Run("SK_FormProbe", "shortcuts")
    rows = [r for r in text.split("\n") if "=" in r]
    assert len(rows) >= 40 and all(r.index("=") > 0 for r in rows)
    assert any(r.startswith("Alt+Shift+0=") for r in rows)
    assert "Google Drive" in text.split("\n")[-1]


def test_welcome_choice_makes_no_second_message(word, new_doc):
    """B9: the Welcome form is the confirmation; its profile switch is silent (menu/ribbon switches still report)."""
    new_doc(["x"])
    word.Run("SK_ClearLastMessage")
    word.Run("SwitchKeysProfile", "ctrl", True)
    assert word.Run("SK_LastMessage") == ""
    word.Run("SwitchKeysProfile", "ctrl")
    assert "Profil shortcut sekarang" in word.Run("SK_LastMessage")


def test_pagenum_form_prefill_defaults(word, new_doc):
    """No marks yet: cover ticked, row 1 Roman from page 2, no BAB so no second row."""
    doc = new_doc(["Sampul", "isi"])
    doc.Paragraphs(2).PageBreakBefore = True
    f = word.Run("SK_FormProbe", "pagenum").split("|")
    assert f[0] == "1"
    assert f[1] == "2,lowerRoman,bottomCenter"
    assert f[2] == ",," and len(f) == 6


def test_pagenum_form_offers_no_page_the_document_lacks(word, new_doc):
    """Final review #12: a 1-page document gets no default row for page 2 (Terapkan would refuse it)."""
    new_doc(["Sampul", "isi"])
    f = word.Run("SK_FormProbe", "pagenum").split("|")
    assert f[1:] == [",,"] * 5


def test_pagenum_form_prefill_from_marks(word, new_doc):
    doc = new_doc(["Sampul"] + ["isi"] * 3)
    for i in (2, 3, 4):
        doc.Paragraphs(i).PageBreakBefore = True
    word.Run("SK_ApplySetup", '{"base": "umum", "presets": {}, "overrides": {}}')
    word.Run("SK_SetTestAnswer", False)
    assert word.Run("SK_SetPageNumberFrom", 3, "arabic", "topRight") == 3
    f = word.Run("SK_FormProbe", "pagenum").split("|")
    assert f[0] == "0"
    assert f[1] == "3,arabic,topRight" and f[2] == ",,"


# ---- mouse wheel / touchpad scrolling (modWheel) ----------------------------------------------

WHEEL_FORMS = {"frmShortcuts", "frmPageNum", "frmPageGen", "frmRemap", "frmSetup", "frmEydKey", "frmEydPanel",
               "frmCekFormat"}


def _proc_body(code, header):
    m = re.search(rf"^Private Sub {header}\(.*?\)\s*$(.*?)^End Sub", code, re.M | re.S)
    return m.group(1) if m else None


def test_wheel_forms_install_on_show_and_remove_on_every_close():
    """Every form with a ListBox or a multi-line TextBox (and every form the owner named) turns the
    wheel hook on when shown and off on every close path."""
    for p in sorted((ROOT / "src" / "forms").glob("*.json")):
        spec = json.loads(p.read_text(encoding="utf-8"))
        scrolls = any(c["type"] == "ListBox" or (c["type"] == "TextBox" and c.get("props", {}).get("MultiLine"))
                      for c in spec["controls"])
        if not (scrolls or p.stem in WHEEL_FORMS):
            continue
        code = p.with_suffix(".vba").read_text(encoding="ascii")
        assert "WheelOn Me" in (_proc_body(code, "UserForm_Activate") or ""), p.stem
        assert "WheelOff Me" in (_proc_body(code, "UserForm_QueryClose") or ""), p.stem
        assert "WheelOff Me" in (_proc_body(code, "UserForm_Terminate") or ""), p.stem
    main = (ROOT / "src" / "vba" / "modMain.bas").read_text(encoding="ascii")
    assert "WheelOff" in (re.search(r"^Public Sub AutoExit\(\)(.*?)^End Sub", main, re.M | re.S).group(1))


def test_wheel_hook_is_thread_local_and_64bit_safe():
    code = (ROOT / "src" / "vba" / "modWheel.bas").read_text(encoding="ascii")
    assert "Private Const WH_MOUSE As Long = 7" in code and "WH_MOUSE_LL" not in code
    assert "GetCurrentThreadId()" in code and "CallNextHookEx(mHook" in code
    vba7 = code.split("#If VBA7 Then", 1)[1].split("#Else", 1)[0]
    decls = re.findall(r"^Private Declare .*$", vba7, re.M)
    assert decls and all("PtrSafe" in d for d in decls)
    assert re.search(r"SK_WheelProc\(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr\) As LongPtr",
                     code)
    # a VBA reset with a hook in place can crash Word: no End statement anywhere in the add-in
    for p in list((ROOT / "src" / "vba").glob("*.bas")) + list((ROOT / "src" / "forms").glob("*.vba")):
        for line in p.read_text(encoding="ascii").splitlines():
            stmt = line.split("'", 1)[0].strip()
            assert not re.fullmatch(r"(.*:\s*)?End", stmt), f"{p.name}: {line}"


def test_wheel_hook_removed_after_each_form_closes(word, new_doc):
    new_doc(["BAB I PENDAHULUAN", "isi", "1.1 Latar Belakang", "isi", "BAB II TINJAUAN", "isi"])
    for which in ("shortcuts", "pagegen", "remap", "pagenum", "setup"):   # setup/pagenum: drop-down lists
        r = word.Run("SK_WheelProbe", which).split("|")
        assert r[:2] == ["1", "0"], (which, r)
        assert word.Run("SK_WheelHookActive") is False
    assert word.Run("SK_WheelHookActive") is False
    word.Run("WheelOff")                                   # idempotent (the AutoExit path)
    assert word.Run("SK_WheelHookActive") is False


def test_wheel_scrolls_the_list_within_its_rows(word):
    count, top = (int(v) for v in word.Run("SK_WheelProbe", "shortcuts", 3).split("|")[2:])
    assert count >= 40 and top == 3
    top_end = int(word.Run("SK_WheelProbe", "shortcuts", 1000).split("|")[3])
    assert 0 < top_end < count
    assert int(word.Run("SK_WheelProbe", "shortcuts", -5).split("|")[3]) == 0


def test_wheel_drop_down_branch_needs_our_form_in_front(word):
    """Task 31 review I1: the drop-down branch of OnWheel acts only when the hooked form is the foreground
    window, so a modeless form (the EYD panel) never takes the wheel of Word's dialogs or the bubble."""
    assert word.Run("WheelDropDownAllowed", 5, 5) is True
    assert word.Run("WheelDropDownAllowed", 5, 6) is False      # another window of the thread in front
    assert word.Run("WheelDropDownAllowed", 0, 0) is False      # no form window known
    code = (ROOT / "src" / "vba" / "modWheel.bas").read_text(encoding="ascii")
    body = re.search(r"Private Function OnWheel\(.*?End Function", code, re.S).group(0)
    branch = body.split("If GetAncestor(hwnd, GA_ROOT) <> mFormHwnd Then", 1)[1].split("Else", 1)[0]
    assert branch.index("WheelDropDownAllowed(GetForegroundWindow(), mFormHwnd)") < branch.index("ActiveControl")


def test_wheel_arithmetic_in_vba(word):
    top = lambda t, r, n, v: word.Run("NewTopIndex", t, r, n, v)  # noqa: E731
    assert top(0, 3, 50, 10) == 3
    assert top(0, -3, 50, 10) == 0                      # never above the first row
    assert top(38, 3, 50, 10) == 40                     # last full page
    assert top(45, -3, 50, 10) == 40                    # a top past the last page comes back to it
    assert top(0, 3, 5, 10) == 0                        # everything fits: nothing to scroll
    assert top(2, 1, 5, 0) == 3                         # bad visible count counts as one row
    delta = lambda d: word.Run("WheelDelta", d)  # noqa: E731
    assert delta(120 * 65536) == 120 and delta(-120 * 65536) == -120
    assert delta(-120 * 65536 + 5) == -120              # low word ignored
    assert delta(-2147483648) == -32768
    rows = lambda p, n: word.Run("WheelRowsFor", p, n)  # noqa: E731
    assert rows(120, 3) == -3 and rows(-120, 3) == 3    # wheel up = towards the top
    assert rows(30, 3) == 0 and rows(40, 3) == -1       # touchpad steps add up
    assert rows(-240, 3) == 6 and rows(120, 0) == 0


# ---- owner round 4: Setup drop-downs, paper names, shortcut search ------------------------------

def test_setup_dropdowns_show_every_row_and_paper_names_its_size(word, new_doc):
    new_doc(["x"])
    kind_rows, count, rows, paper = word.Run("SK_FormProbe", "setuprows").split("|")
    assert int(count) >= 12 and int(rows) == min(int(count), 20)   # every row up to 20, then the list scrolls
    assert int(kind_rows) >= 4
    assert paper == "A4 (21 x 29,7 cm)"


def test_profile_search_filters_by_name_and_id(word):
    """B4: every word in the Pedoman search box must appear in the profile name or its id."""
    bandung = word.Run("SK_ProfileSearch", "skripsi", "bandung").split("|")
    assert "kampus-umbandung-fai" in bandung and "kampus-uinsgd-pasca" in bandung
    assert "kampus-ui" not in bandung
    assert word.Run("SK_ProfileSearch", "skripsi", "uin pasca") == "kampus-uinsgd-pasca"
    every = word.Run("SK_ProfileSearch", "skripsi", "").split("|")
    assert "umum" in every and "kampus-ui" in every
    assert not any(pid.startswith("tugas-") for pid in every)
    assert word.Run("SK_ProfileSearch", "skripsi", "zzzz") == ""


def test_profile_search_uses_keywords(word):
    """Every typed word may match the name, the id or the profile's keywords; all words must match."""
    found = word.Run("SK_ProfileSearch", "skripsi", "diponegoro").split("|")
    assert {"kampus-undip-feb", "kampus-undip-fpik"} <= set(found) and "kampus-ui" not in found
    assert word.Run("SK_ProfileSearch", "skripsi", "DIPONEGORO perikanan") == "kampus-undip-fpik"
    assert "kampus-ub-ft" in word.Run("SK_ProfileSearch", "skripsi", "malang teknik").split("|")
    assert word.Run("SK_ProfileSearch", "skripsi", "gadjah zzzz") == ""


def test_profile_search_per_key_is_quick(word):
    """Every key typed in the search box searches all profiles again: with 70 campus profiles that took
    5-7 s per key in a visible Word (each profile's base merged through JSON every time)."""
    word.Run("SK_ProfileSearch", "skripsi", "u")                # the first search may read the profiles
    t = time.perf_counter()
    for q in ("ug", "ugm", "ugm h", "ugm hu"):
        word.Run("SK_ProfileSearch", "skripsi", q)
    assert (time.perf_counter() - t) / 4 < 0.5


def test_setup_head_bold_no_writes_overrides(word, new_doc):
    """B2: "Tidak" writes bold=False for heading levels 2-6 and leaves level 1 alone."""
    new_doc(["x"])
    spec = json.loads(word.Run("SK_SetupSpecWith", "tugas-makalah", "tidak"))
    heads = spec["overrides"]["headings"]
    for lvl in ("2", "3", "4", "5", "6"):
        assert heads[lvl]["bold"] is False, lvl
    assert "1" not in heads


def test_setup_head_bold_choice_survives_reopening(word, new_doc):
    """B2: IPB has level 3 not bold, so "ya" writes only headings.3.bold; the reopened dialog still shows
    "ya" (a "follow" there would drop the override on the next Apply)."""
    new_doc(["x"])
    spec = word.Run("SK_SetupSpecWith", "kampus-ipb", "ya")
    heads = json.loads(spec)["overrides"]["headings"]
    assert heads == {"3": {"bold": True}}
    assert word.Run("SK_HeadBoldChoiceOf", spec) == "ya"
    assert word.Run("SK_HeadBoldChoiceOf", word.Run("SK_SetupSpecWith", "kampus-ipb", "tidak")) == "tidak"
    assert word.Run("SK_HeadBoldChoiceOf", word.Run("SK_SetupSpecWith", "kampus-ipb", "")) == ""


def test_setup_head_bold_follow_writes_nothing(word, new_doc):
    new_doc(["x"])
    spec = json.loads(word.Run("SK_SetupSpecWith", "tugas-makalah", ""))
    assert "headings" not in spec["overrides"]


def test_setup_head_bold_applied_to_styles(word, new_doc):
    """B2: applying the "tidak" spec makes the heading styles 2-6 not bold; level 1 stays bold."""
    doc = new_doc(["x"])
    spec = word.Run("SK_SetupSpecWith", "tugas-makalah", "tidak")
    word.Run("SK_ApplySetup", spec)
    assert doc.Styles(-2).Font.Bold
    assert not doc.Styles(-3).Font.Bold and not doc.Styles(-4).Font.Bold
    assert not doc.Styles(-5).Font.Bold and not doc.Styles(-6).Font.Bold and not doc.Styles(-7).Font.Bold
    assert doc.Styles(-5).Font.Italic                   # heading level 4 stays bold+italic's italic


def test_shortcut_search_filters_the_list(word):
    full = word.Run("SK_FormProbe", "shortcutsearch:").split("|")
    found = word.Run("SK_FormProbe", "shortcutsearch:caption gambar").split("|")
    assert 0 < int(found[0]) < int(full[0])
    assert all("caption" in r.lower() and "gambar" in r.lower() for r in found[1:])
    assert any(r.startswith("Alt+G	") for r in found[1:])
    assert word.Run("SK_FormProbe", "shortcutsearch:alt+g").split("|")[0] != "0"   # by key, any case
    assert word.Run("SK_FormProbe", "shortcutsearch:zzzz") == "0"


def test_ribbon_search_box_opens_the_filtered_list(word):
    assert word.Run("SK_RibbonLabel", "eFind") == "Cari shortcut"
    assert word.Run("SK_ShortcutListFiltered", "zzzz") == ""
    word.Run("SK_ClearLastMessage")
    word.Run("ShowShortcutsFiltered", "halaman romawi")
    msg = word.Run("SK_LastMessage")
    assert "romawi" in msg.lower() and "Ctrl+1	" not in msg


# ---- owner feedback round 3: every action in Daftar Shortcut, also the ones without a key ---------

def _lang(lang):
    return json.loads((ROOT / "profiles" / "lang" / f"{lang}.json").read_text(encoding="utf-8"))


def _actions():
    return [a.strip() for a in (ROOT / "src" / "actions.txt").read_text().splitlines() if a.strip()]


def test_shortcut_list_shows_every_action_keyless_ones_marked(word, new_doc):
    new_doc(["x"])
    run(word, "settings.langId")
    rows = [r for r in word.Run("SK_ShortcutListFiltered", "").split("\n") if r]
    keys = [r.split("\t")[0] for r in rows]
    labels = [r.split("\t")[1] for r in rows]
    for a in _actions():                                    # every action, each with a real label
        assert word.Run("ActionLabel", a) != a, a
        assert word.Run("ActionLabel", a) in labels, a
    marker = _lang("id")["msg.shortcuts.noKey"]
    assert marker == "(tanpa shortcut)"
    roman_tr = _lang("id")["action.page.romanTopRight"]
    assert f"{marker}\t{roman_tr}" in rows
    assert "Ctrl+1\tBAB (judul bab)" in rows and "Alt+Shift+0\t" + labels[keys.index("Alt+Shift+0")] in rows
    first_keyless = keys.index(marker)                       # keyed rows first, keyless after
    assert all(k != marker for k in keys[:first_keyless]) and all(k == marker for k in keys[first_keyless:])
    assert len(set(labels)) == len(labels)                   # no action twice


def test_shortcut_search_finds_keyless_actions(word, new_doc):
    new_doc(["x"])
    run(word, "settings.langId")
    roman_tr = _lang("id")["action.page.romanTopRight"]
    found = word.Run("SK_FormProbe", "shortcutsearch:romawi").split("|")
    assert f"(tanpa shortcut)\t{roman_tr}" in found[1:]
    assert any(r.startswith("Alt+R\t") for r in found[1:])           # the keyed one still has its key
    assert int(found[0]) >= 16
    assert word.Run("SK_FormProbe", "shortcutsearch:romawi kanan atas").split("|")[0] == "2"
    assert word.Run("SK_FormProbe", "shortcutsearch:tanpa shortcut").split("|")[0] != "0"   # by key text
    assert f"(tanpa shortcut)\t{roman_tr}" in word.Run("SK_ShortcutListFiltered", "romawi kanan atas")
    word.Run("SK_ClearLastMessage")
    word.Run("ShowShortcutsFiltered", "romawi kanan atas")                # ribbon box, quiet mode
    assert roman_tr in word.Run("SK_LastMessage")


def test_shortcut_list_in_english(word, new_doc):
    new_doc(["x"])
    run(word, "settings.langEn")
    try:
        en = _lang("en")
        roman_tr = en["action.page.romanTopRight"]
        assert en["msg.shortcuts.noKey"] == "(no shortcut)"
        found = word.Run("SK_FormProbe", "shortcutsearch:roman").split("|")
        assert f"(no shortcut)\t{roman_tr}" in found[1:]
        assert any(r.startswith("Alt+R\t") for r in found[1:])
        assert f"(no shortcut)\t{roman_tr}" in word.Run("SK_ShortcutListFiltered", "roman top right")
        assert word.Run("SK_FormProbe", "shortcuts").split("\n")[-2].startswith(en["msg.shortcuts.runHint"])
    finally:
        run(word, "settings.langId")


def test_shortcut_list_row_runs_its_action(word, new_doc):
    """Double-click / Enter on a row: the form closes and the row's action runs via SK_Run."""
    doc = new_doc(["satu", "dua"])
    word.Run("SK_SetTestAnswer", True)
    assert word.Run("SK_FormProbe", "shortcutrun:romawi kecil kanan atas") == "page.romanTopRight"
    sec = doc.Sections(doc.Sections.Count)
    assert sec.Headers(1).PageNumbers.NumberStyle == 2                     # lower-case Roman
    assert any(f.Type == 33 for f in sec.Headers(1).Range.Fields)         # PAGE field at the top
    assert word.Run("SK_FormProbe", "shortcutrun:zzzz") == ""


# ---- Task 29: Ganti shortcut Periksa EYD (frmEydKey) ----------------------------------------------

def test_eyd_key_form_lists_usable_candidates_and_saves(word, new_doc):
    """frmEydKey: the usable candidates plus "(tanpa shortcut)", the bound key selected; Simpan stores
    eyd.shortcut and binds it, "(tanpa shortcut)" stores "-"."""
    from pathlib import Path
    new_doc(["x"])
    run(word, "settings.langId")
    settings = Path(word.Run("SK_HomeDir")) / "settings.json"
    old = settings.read_bytes() if settings.exists() else None
    try:
        word.Run("SK_EYD_SetSetting", "shortcut", '""')
        word.Run("SK_EYD_SetSetting", "shortcutChosen", '""')
        run(word, "settings.keysCtrl")
        word.Run("SK_EYD_SetFakeAltGr", "J")
        rows = word.Run("SK_FormProbe", "eydkey").split("|")
        assert rows[0] == "Ctrl+F7"                                  # the selected row
        assert rows[1:] == ["Ctrl+F7", "Ctrl+Alt+F8", "Ctrl+Alt+B", "(tanpa shortcut)"]
        assert word.Run("SK_FormProbe", "eydkeysave:1") == "Ctrl+Alt+F8"
        assert json.loads(word.Run("SK_EYD_Setting", "shortcut")) == "Ctrl+Alt+F8"
        assert word.Run("SK_EYD_BoundKey") == "Ctrl+Alt+F8"
        assert word.Run("SK_FormProbe", "eydkey").split("|")[0] == "Ctrl+Alt+F8"
        assert word.Run("SK_FormProbe", "eydkeysave:3") == ""        # (tanpa shortcut)
        assert json.loads(word.Run("SK_EYD_Setting", "shortcut")) == "-"
        assert word.Run("SK_EYD_BoundKey") == ""
        assert word.Run("SK_FormProbe", "eydkey").split("|")[0] == "(tanpa shortcut)"
        word.Run("SK_ClearLastMessage")
        run(word, "eyd.shortcut")                                    # quiet mode: the choices as a message
        assert "Ctrl+F7" in word.Run("SK_LastMessage")
    finally:
        word.Run("SK_EYD_SetFakeAltGr", "")
        if old is None:
            settings.unlink(missing_ok=True)
        else:
            settings.write_bytes(old)
        word.Run("SK_ReloadSettings")
        run(word, "settings.keysCtrl")


# ---- Task 32: Tandai sebagai kutipan data (frmEydQuote) ---------------------------------------------

def test_eyd_quote_form_ticks_off_and_marks(word, new_doc):
    """frmEydQuote: "Miringkan" and "Beri tanda petik" start unticked; Tandai marks with the ticks as left,
    Batal changes nothing."""
    run(word, "settings.langId")
    lang = json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))
    parts = word.Run("SK_FormProbe", "eydquote").split("|")
    assert parts == [lang["form.frmEydQuote.caption"], lang["form.frmEydQuote.lblInfo"], "Miringkan=0",
                     "Beri tanda petik=0", "Tandai", "Batal"]
    assert lang["form.frmEydQuote.caption"] == lang["ribbon.bEydData.label"] == "Tandai sebagai kutipan data"
    d = new_doc(["Kalimat pembuka.", "gak tau sih", "udah bagus"])
    r = d.Paragraphs(2).Range
    r.Collapse(1)
    r.Select()
    assert word.Run("SK_FormProbe", "eydquotemark:cancel") == "0"
    assert d.Content.NoProofing == 0 and d.Paragraphs(2).Range.Text == "gak tau sih\r"
    assert word.Run("SK_FormProbe", "eydquotemark:11") == "1"
    p2 = d.Paragraphs(2).Range
    assert p2.Text == '"gak tau sih"\r'
    body = d.Range(p2.Start, p2.End - 1)
    assert body.Font.Italic == -1 and body.NoProofing == -1
    r = d.Paragraphs(3).Range
    r.Collapse(1)
    r.Select()
    assert word.Run("SK_FormProbe", "eydquotemark:00") == "1"
    p3 = d.Paragraphs(3).Range
    assert p3.Text == "udah bagus\r" and p3.Font.Italic == 0
    assert d.Range(p3.Start, p3.End - 1).NoProofing == -1
