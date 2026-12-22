"""Form theme "Office modern" (docs/superpowers/specs/2026-10-24-form-theme-design.md): every form, in
Indonesian and English, light / dark / compact: no clipped or overlapping text, every control inside
the form, the buttons visible on a 768 px high screen; light/dark follows the Office theme value."""
import json
import re
from pathlib import Path

import pytest

from conftest import ROOT, run

FORMS = sorted(p.stem for p in (ROOT / "src" / "forms").glob("*.json"))
THEME = json.loads((ROOT / "profiles" / "ui" / "theme.json").read_text(encoding="utf-8"))
FIELD_INSET = 4.5             # pt: MSForms TextBox/ComboBox text inset (top + bottom) around one line
COMBO_ROOM = 8 + 17           # pt: left text inset of a combo box (measured), its chevron (15 wide, 2 from the edge)
TOL = 1.0                         # pt: MSForms snaps positions to whole pixels (0.75 pt at 96 dpi)
WORK_768 = 768 - 40               # work area of a 1366x768 screen with the taskbar


def ole(hex6):
    return int(hex6[4:6] + hex6[2:4] + hex6[0:2], 16)


def num(v):
    return float(v.replace(",", "."))


def probe(word, form, *profile):
    text = word.Run("SK_ThemeProbe", form, *profile)
    assert not text.startswith("ERROR"), (form, text)
    lines = text.split("\n")
    f = lines[0].split("|")
    head = dict(width=num(f[1]), height=num(f[2]), iw=num(f[3]), ih=num(f[4]), theme=f[5], compact=f[6] == "1",
                scroll=f[7] == "1", sh=num(f[8]), back=int(f[9]), work=num(f[10]), hwnd=f[11] == "1",
                hr_dark=f[12], hr_caption=f[13])
    ctls = []
    for ln in lines[1:]:
        c = ln.split("|")
        ctls.append(dict(name=c[0], type=c[1], left=num(c[2]), top=num(c[3]), w=num(c[4]), h=num(c[5]),
                         visible=c[6] == "1", wrap=c[7] == "1", need_w=num(c[8]), need_h=num(c[9]),
                         line_h=num(c[10]), back=int(c[11]), fore=int(c[12]), font=c[13], size=num(c[14]),
                         bold=c[15] == "1", role=c[16]))
    return head, ctls


@pytest.fixture
def theme(word, new_doc):
    """A document every form can open on (titles for Petakan Ulang / Nomor Halaman); hooks reset after."""
    new_doc(["BAB I PENDAHULUAN", "isi", "1.1 Latar Belakang", "isi", "BAB II TINJAUAN PUSTAKA", "isi"])
    word.Run("SK_ThemeReset")
    yield word
    word.Run("SK_ThemeReset")
    run(word, "settings.langId")


def own(ctls):
    return [c for c in ctls if not c["name"].lower().startswith("sk") and c["visible"]]


def check_layout(form, head, ctls, where):
    bottom = head["sh"] if head["scroll"] else head["ih"]
    for c in ctls:
        if not c["visible"]:
            continue
        tag = f"{where} {form}.{c['name']}"
        assert c["left"] >= -TOL and c["top"] >= -TOL, tag
        assert c["left"] + c["w"] <= head["iw"] + TOL, (tag, c["left"] + c["w"], head["iw"])
        assert c["top"] + c["h"] <= bottom + TOL, (tag, c["top"] + c["h"], bottom)
    mine = own(ctls)
    for i, a in enumerate(mine):                           # no two controls overlap
        for b in mine[i + 1:]:
            if (a["name"], b["name"]) == ("txtProfileSearch", "lblProfileSearch"):
                assert a["left"] < b["left"] and b["left"] + b["w"] <= a["left"] + a["w"], where    # hint in the box
                continue
            ox = min(a["left"] + a["w"], b["left"] + b["w"]) - max(a["left"], b["left"])
            oy = min(a["top"] + a["h"], b["top"] + b["h"]) - max(a["top"], b["top"])
            assert ox <= TOL or oy <= TOL, f"{where} {form}: {a['name']} overlaps {b['name']}"
    for c in mine:                                         # no clipped text
        tag = f"{where} {form}.{c['name']}"
        if c["type"] in ("Label", "CheckBox", "OptionButton") and c["need_h"] > 0:
            room_w = c["w"] - (16 if c["type"] != "Label" else 0)
            assert c["need_h"] <= c["h"] + 0.3, (tag, "height", c["need_h"], c["h"])
            assert c["line_h"] <= c["h"] + 0.3, (tag, "shorter than one line", c["line_h"], c["h"])
            assert c["need_w"] <= room_w + TOL, (tag, "width", c["need_w"], room_w)
        elif c["type"] == "CommandButton" and c["need_h"] > 0:
            assert c["need_w"] + 6 <= c["w"] + TOL, (tag, "width", c["need_w"], c["w"])
            assert c["need_h"] + 2 <= c["h"] + TOL, (tag, "height", c["need_h"], c["h"])
        elif c["type"] in ("TextBox", "ComboBox"):
            # owner report round 4: one text line + the MSForms text inset (3 pt above the line box,
            # 1.5 pt below, measured in real Word), or descenders (j p y g) are cut off
            assert c["line_h"] + FIELD_INSET <= c["h"] + 0.3, (tag, "field too short", c["line_h"], c["h"])
            if c["type"] == "ComboBox":                    # the longest option stays readable
                assert c["need_w"] + COMBO_ROOM <= c["w"] + TOL, (tag, "option cut", c["need_w"], c["w"])
        elif c["type"] == "ListBox":
            assert c["line_h"] <= c["h"], tag


MODES = [("light", "off"), ("dark", "off"), ("light", "on"), ("dark", "on")]


@pytest.mark.parametrize("lang", ["id", "en"])
def test_every_form_fits_in_every_mode(theme, lang):
    word = theme
    run(word, "settings.langEn" if lang == "en" else "settings.langId")
    for name, compact in MODES:
        word.Run("SK_SetThemeOverride", name)
        word.Run("SK_SetThemeCompact", compact)
        for form in FORMS:
            head, ctls = probe(word, form)
            where = f"[{lang} {name} compact={compact}]"
            assert head["theme"] == name and head["compact"] == (compact == "on"), (where, form, head)
            assert head["back"] == ole(THEME["palettes"][name]["surface"]), (where, form)
            check_layout(form, head, ctls, where)
            size = THEME["font"]["compactSize" if compact == "on" else "size"]
            for c in own(ctls):
                assert c["font"] in (THEME["font"]["name"], THEME["font"]["fallback"]), (where, form, c["name"])
                if c["role"] != "section":
                    assert abs(c["size"] - size) < 0.3, (where, form, c["name"], c["size"])


@pytest.mark.parametrize("dpi", [96, 120])
def test_buttons_visible_on_a_768_px_screen(theme, dpi):
    """Auto mode on a 1366x768 screen (work area 728 px) at 100 % and 125 %: compact where needed,
    the whole form and its buttons inside the work area, no scroll bar needed."""
    word = theme
    word.Run("SK_SetThemeScreen", WORK_768, dpi)
    work = WORK_768 * 72 / dpi
    for lang in ("id", "en"):
        run(word, "settings.langEn" if lang == "en" else "settings.langId")
        for form in FORMS:
            head, ctls = probe(word, form)
            assert abs(head["work"] - work) < 0.1
            assert head["height"] <= work, (lang, dpi, form, head["height"], work)
            assert not head["scroll"], (lang, dpi, form)
            for c in own(ctls):
                if c["type"] == "CommandButton":
                    assert c["top"] + c["h"] <= head["ih"] + TOL, (lang, dpi, form, c["name"])
            check_layout(form, head, ctls, f"[768px {dpi}dpi {lang}]")


@pytest.fixture
def practice_profile(theme):
    """A user profile whose repository practice changes many values: checkbox and a wrapped hint."""
    word = theme
    folder = Path(word.Run("SK_HomeDir")) / "profiles" / "format"
    pid = word.Run("SK_SaveCustomProfile", "Uji Praktik Panjang",
                   json.dumps({"base": "umum", "presets": {}, "overrides": {}}))
    path = folder / f"{pid}.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    data["repoPractice"] = {"theses": 12, "years": "2024-2026", "checked": "2026-12-22", "values": {
        "page.margin.top": 3, "pageNumbers.body.position": "bottomCenter",
        "pageNumbers.body.chapterFirstPage": "bottomRight", "captions.figurePosition": "above",
        "footnote.restart": "perChapter"}}
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    word.Run("SK_InvalidateCaches")
    yield pid
    path.unlink(missing_ok=True)
    word.Run("SK_InvalidateCaches")


def longest_source(key):
    files = (ROOT / "profiles" / "format").glob("kampus-*.json")
    data = [json.loads(p.read_text(encoding="utf-8")) for p in files]
    return max(data, key=lambda d: len(d.get(key) or d["source"]))["id"]


@pytest.mark.parametrize("dpi", [96, 120])
def test_setup_fits_a_768_px_screen_for_every_guideline_state(theme, practice_profile, dpi):
    """Setup Dokumen on a 1366x768 screen, the guideline chosen in the open form or already in the document:
    with "Ikuti praktik repositori" (one changed value, many changed values) and with the longest source."""
    word = theme
    word.Run("SK_SetThemeScreen", WORK_768, dpi)
    work = WORK_768 * 72 / dpi
    for lang, key in (("id", "source"), ("en", "sourceEn")):
        run(word, "settings.langEn" if lang == "en" else "settings.langId")
        states = [("kampus-unimed-fip", True), (practice_profile, True), (longest_source(key), False)]
        for in_document in (False, True):
            for pid, offered in states:
                base = pid if in_document else "umum"
                word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": {}, "overrides": {}}))
                head, ctls = probe(word, "frmSetup", pid)
                where = f"[768px {dpi}dpi {lang} {pid} in_document={in_document}]"
                by = {c["name"]: c for c in ctls}
                assert by["chkRepoPractice"]["visible"] == by["lblRepoHint"]["visible"] == offered, where
                assert head["height"] <= work and not head["scroll"], (where, head)
                check_layout("frmSetup", head, ctls, where)
                assert by["skFacebtnApply"]["top"] == by["btnApply"]["top"], where    # the face follows its button
                assert abs(by["skBar"]["top"] + by["skBar"]["h"] - head["ih"]) <= TOL, where


def test_setup_scrolls_when_the_practice_rows_do_not_fit(theme):
    """Between the two heights only the state with the practice rows scrolls, down to its buttons."""
    word = theme
    word.Run("SK_SetThemeCompact", "on")
    short, tall = (probe(word, "frmSetup", pid)[0]["height"] for pid in ("umum", "kampus-unimed-fip"))
    assert tall > short + 10
    word.Run("SK_SetThemeScreen", round((short + tall) / 2 + THEME["compact"]["margin"]), 72)
    head, ctls = probe(word, "frmSetup", "umum")
    assert not head["scroll"] and abs(head["height"] - short) <= TOL
    check_layout("frmSetup", head, ctls, "[short]")
    head, ctls = probe(word, "frmSetup", "kampus-unimed-fip")
    assert head["scroll"] and head["height"] <= head["work"]
    check_layout("frmSetup", head, ctls, "[tall]")


def test_setup_tab_order_follows_the_rows():
    """Controls are created in reading order (row by row, left to right), which is the tab order."""
    spec = json.loads((ROOT / "src" / "forms" / "frmSetup.json").read_text(encoding="utf-8"))
    fields = [c for c in spec["controls"] if c["type"] != "Label"]
    assert fields == sorted(fields, key=lambda c: (c["top"], c["left"]))


def test_compact_only_when_the_form_does_not_fit(theme):
    word = theme
    word.Run("SK_SetThemeScreen", 1040, 96)                 # tall screen: nothing compact
    for form in FORMS:
        assert not probe(word, form)[0]["compact"], form
    word.Run("SK_SetThemeScreen", WORK_768, 120)            # Setup Dokumen (507 pt) does not fit 437 pt
    head, _ = probe(word, "frmSetup")
    assert head["compact"] and head["height"] <= WORK_768 * 72 / 120
    word.Run("SK_SetThemeScreen", 300, 96)                  # far too small: a scroll bar, buttons reachable
    head, ctls = probe(word, "frmSetup")
    assert head["compact"] and head["scroll"] and head["height"] <= 300 * 72 / 96
    check_layout("frmSetup", head, ctls, "[300px]")


def test_compact_is_shorter_and_keeps_the_order(theme):
    word = theme
    word.Run("SK_SetThemeCompact", "off")
    full_head, full = probe(word, "frmSetup")
    word.Run("SK_SetThemeCompact", "on")
    small_head, small = probe(word, "frmSetup")
    assert small_head["height"] < full_head["height"] - 60
    order = lambda ctls: [c["name"] for c in sorted(own(ctls), key=lambda c: (round(c["top"]), c["left"]))]  # noqa: E731
    assert order(full) == order(small)
    sec = {c["name"]: c for c in small}["secDoc"]
    assert sec["role"] == "section" and sec["bold"] and abs(sec["size"] - THEME["font"]["sectionCompactSize"]) < 0.3


def test_roles_colours_and_button_bar(theme):
    word = theme
    for name in ("light", "dark"):
        pal = THEME["palettes"][name]
        word.Run("SK_SetThemeOverride", name)
        head, ctls = probe(word, "frmSetup")
        by = {c["name"]: c for c in ctls}
        assert by["btnApply"]["back"] == ole(pal["accent"]) and by["btnApply"]["bold"]      # Default = primary
        assert by["btnCancel"]["back"] == ole(pal["button"]) and not by["btnCancel"]["bold"]
        assert by["cboKind"]["back"] == ole(pal["input"]) and by["cboKind"]["fore"] == ole(pal["text"])
        assert by["secDoc"]["fore"] == ole(pal["accent"])
        assert by["lblSource"]["fore"] == ole(pal["muted"])
        assert by["lblKind"]["fore"] == ole(pal["text"])
        bar = by["skBar"]
        assert bar["back"] == ole(pal["bar"])
        assert bar["top"] < by["btnApply"]["top"] and bar["top"] >= by["lblSource"]["top"] + by["lblSource"]["h"] - TOL
        assert abs(bar["top"] + bar["h"] - head["ih"]) <= TOL and abs(bar["w"] - head["iw"]) <= TOL
        assert "skSecsecDoc" in by                                     # separator under a section title


def test_remap_bar_follows_its_fitted_buttons(theme):
    word = theme
    head, ctls = probe(word, "frmRemap")
    by = {c["name"]: c for c in ctls}
    assert by["skBar"]["top"] < by["btnApply"]["top"] <= by["skBar"]["top"] + 12


@pytest.mark.parametrize("ver, office, apps, expect", [
    ("16.0", 0, 1, "light"), ("16.0", 5, 0, "light"), ("16.0", 3, 1, "dark"), ("16.0", 4, 1, "dark"),
    ("16.0", 6, 0, "dark"), ("16.0", 6, 1, "light"), ("16.0", 6, -1, "light"), ("16.0", -1, 0, "dark"), ("16.0", -1, 1, "light"),
    ("16.0", -1, -1, "light"),
    ("16.0", 7, 0, "light"), ("15.0", 2, 0, "dark"), ("15.0", 0, 0, "light"), ("14.0", 3, 0, "light"),
])
def test_theme_from_office_value(word, ver, office, apps, expect):
    assert word.Run("SK_ThemeFromValues", ver, office, apps) == expect


def test_form_follows_mocked_office_theme(theme):
    word = theme
    for office, apps, name in ((4, 1, "dark"), (5, 0, "light"), (6, 0, "dark"), (6, 1, "light")):
        word.Run("SK_SetThemeMock", True, office, apps)
        assert word.Run("SK_ThemeName") == name
        head, _ = probe(word, "frmShortcuts")
        assert head["theme"] == name and head["back"] == ole(THEME["palettes"][name]["surface"])
    word.Run("SK_SetThemeMock", False)
    assert word.Run("SK_ThemeName") in ("light", "dark", "system")      # the real (read-only) registry


def test_build_and_runtime_share_one_theme_table():
    """The build sets the light palette at design time from the same profiles/ui/theme.json."""
    import sys
    sys.path.insert(0, str(ROOT / "tools"))
    import build
    props = dict(build.theme_props(THEME, "CommandButton", {"Default": True}))
    assert props["BackColor"] == ole(THEME["palettes"]["light"]["accent"]) and props["Font.Bold"] is True
    props = dict(build.theme_props(THEME, "Label", {"Tag": "section"}))
    assert props["ForeColor"] == ole(THEME["palettes"]["light"]["accent"]) and props["BackStyle"] == 0
    assert set(THEME["palettes"]["light"]) == set(THEME["palettes"]["dark"])
    for role in THEME["controls"].values():
        for v in role.values():
            assert not isinstance(v, str) or v in THEME["palettes"]["light"]


def test_every_form_applies_the_theme_once():
    """ApplyFormCaptions (first line of every UserForm_Initialize) applies the theme; no form sets
    colours or fonts of its own."""
    i18n = (ROOT / "src" / "vba" / "modI18n.bas").read_text(encoding="ascii")
    body = re.search(r"Public Sub ApplyFormCaptions\(.*?End Sub", i18n, re.S).group(0)
    assert "ApplyFormTheme frm" in body
    for p in (ROOT / "src" / "forms").glob("*.vba"):
        code = p.read_text(encoding="ascii")
        init = re.search(r"Private Sub UserForm_Initialize\(\)(.*?)End Sub", code, re.S).group(1)
        stmts = [ln.strip() for ln in init.splitlines() if ln.strip() and not ln.strip().startswith(("Dim ", "'"))]
        assert stmts[0] == "ApplyFormCaptions Me", p.name
        assert not re.search(r"\.(BackColor|ForeColor|Font\.Name)\s*=", code), p.name
    for p in (ROOT / "src" / "forms").glob("*.json"):
        for c in json.loads(p.read_text(encoding="utf-8"))["controls"]:
            assert not {"BackColor", "ForeColor", "BorderColor", "SpecialEffect"} & set(c.get("props", {})), (p.stem, c["name"])


def test_theme_reads_the_registry_only():
    code = (ROOT / "src" / "vba" / "modTheme.bas").read_text(encoding="ascii")
    assert "RegOpenKeyExW" in code and "KEY_READ" in code
    assert r'"Software\Policies\Microsoft\Office\" & Application.Version & "\Common", "UI Theme"' in code   # policy first
    for bad in ("RegSetValue", "RegCreateKey", "RegDeleteValue", "SaveSetting", "WScript.Shell"):
        assert bad not in code, bad
    vba7 = code.split("#If VBA7 Then", 1)[1].split("#Else", 1)[0]
    decls = re.findall(r"^Private Declare .*$", vba7, re.M)
    assert decls and all("PtrSafe" in d for d in decls)


# ---- polish round (owner: match mockup B/C) ------------------------------------------------------

def test_flat_buttons_keep_the_real_button_on_top(theme):
    """Every CommandButton gets a flat face (accent fill for the primary one, button fill + border for the
    others and for a disabled one) at exactly its rectangle; the real button stays
    (Default/Cancel/Tab/accelerator/focus)."""
    word = theme
    for name in ("light", "dark"):
        pal = THEME["palettes"][name]
        word.Run("SK_SetThemeOverride", name)
        for form in FORMS:
            _, ctls = probe(word, form)
            by = {c["name"]: c for c in ctls}
            for c in ctls:
                if c["type"] != "CommandButton":
                    continue
                face = by["skFace" + c["name"]]
                assert (face["left"], face["top"], face["w"], face["h"]) == (c["left"], c["top"], c["w"], c["h"])
                off = by["skCap" + c["name"]]["fore"] == ole(pal["disabled"])      # no accent on a disabled one
                primary = (c["role"] == "primary" or c["back"] == ole(pal["accent"])) and not off
                assert face["back"] == ole(pal["accent" if primary else "button"]), (name, form, c["name"])
    spec = json.loads((ROOT / "src" / "forms" / "frmSetup.json").read_text(encoding="utf-8"))
    props = {c["name"]: c.get("props", {}) for c in spec["controls"]}
    assert props["btnApply"].get("Default") and props["btnCancel"].get("Cancel")   # Enter / Esc unchanged
    code = (ROOT / "src" / "vba" / "modTheme.bas").read_text(encoding="ascii")
    body = re.search(r"Private Sub FlatButtons\(.*?End Sub", code, re.S).group(0)
    assert "ctl.ZOrder 1" in body and "ctl.Visible = False" not in body      # real button behind its face
    cls = (ROOT / "src" / "vba" / "clsThemeButton.cls").read_text(encoding="ascii")
    assert 'CallByName f, nm & "_Click", VbMethod' in cls and "If Not Btn.Enabled Then Exit Sub" in cls
    for p in (ROOT / "src" / "forms").glob("*.vba"):                     # the face can run every handler
        src = p.read_text(encoding="ascii")
        assert not re.search(r"^Private Sub btn\w+_Click\(", src, re.M), p.name
        act = re.search(r"Private Sub UserForm_Activate\(\)(.*?)End Sub", src, re.S)
        assert act and "ThemeActivate Me" in act.group(1), p.name


def test_a_disabled_button_looks_disabled(theme):
    """MSForms greys a disabled CommandButton, but the flat face covers it: "Berikutnya" in Cek Format and
    "Lupakan Logo" in Kerangka looked clickable while a click did nothing."""
    word = theme
    for name in ("light", "dark"):
        pal = THEME["palettes"][name]
        word.Run("SK_SetThemeOverride", name)
        for form, off, on in (("frmCekFormat", "btnNext", "btnRecheck"), ("frmOutline", "btnLogoForget", "btnLogo")):
            by = {c["name"]: c for c in probe(word, form)[1]}
            assert by["skCap" + off]["fore"] == ole(pal["disabled"]), (name, form)
            assert by["skCap" + on]["fore"] == ole(pal["text"]), (name, form)


def test_button_captions_sit_centred_on_their_faces(theme):
    word = theme
    for form in FORMS:
        _, ctls = probe(word, form)
        by = {c["name"]: c for c in ctls}
        for c in ctls:
            if c["type"] != "CommandButton":
                continue
            cap = by["skCap" + c["name"]]
            assert c["left"] <= cap["left"] and cap["left"] + cap["w"] <= c["left"] + c["w"], (form, c["name"])
            assert c["top"] <= cap["top"] and cap["top"] + cap["h"] <= c["top"] + c["h"] + TOL, (form, c["name"])
            assert cap["need_w"] <= cap["w"] + TOL and cap["need_h"] <= cap["h"] + TOL, (form, c["name"])


def test_flat_combo_chevrons(theme):
    word = theme
    for form in FORMS:
        _, ctls = probe(word, form)
        by = {c["name"]: c for c in ctls}
        for c in ctls:
            if c["type"] != "ComboBox":
                continue
            g = by["skDrop" + c["name"]]
            assert c["left"] < g["left"] and g["left"] + g["w"] <= c["left"] + c["w"], (form, c["name"])
            assert c["top"] <= g["top"] and g["top"] + g["h"] <= c["top"] + c["h"] + TOL, (form, c["name"])
    code = (ROOT / "src" / "vba" / "clsThemeDrop.cls").read_text(encoding="ascii")
    assert "WithEvents Glyph As MSForms.Label" in code and "Combo.DropDown" in code
    assert "ShowDropButtonWhen = 0" in (ROOT / "src" / "vba" / "modTheme.bas").read_text(encoding="ascii")


def test_no_auto_selection_and_visible_separators():
    for t in ("TextBox", "ComboBox"):
        assert THEME["controls"][t]["EnterFieldBehavior"] == 1          # recall selection, never select all
    for name in ("light", "dark"):                                   # separator contrast against the surface
        pal = THEME["palettes"][name]
        lum = lambda h: sum(int(h[i:i + 2], 16) for i in (0, 2, 4)) / 3  # noqa: E731
        assert abs(lum(pal["separator"]) - lum(pal["surface"])) >= 40, name


def test_separators_in_every_mode(theme):
    word = theme
    for compact in ("off", "on"):
        word.Run("SK_SetThemeCompact", compact)
        _, ctls = probe(word, "frmSetup")
        by = {c["name"]: c for c in ctls}
        for sec in ("secDoc", "secPage", "secHead", "secFont"):
            ln = by["skSec" + sec]
            assert ln["top"] >= by[sec]["top"] + by[sec]["h"] - TOL, (compact, sec)


def test_setup_and_shortcuts_follow_the_mockup_grid():
    """Mockup B: 12 pt margins, 24 pt rows, 18 pt fields, 114 pt label column, 21 pt buttons."""
    for form in ("frmSetup", "frmShortcuts"):
        spec = json.loads((ROOT / "src" / "forms" / f"{form}.json").read_text(encoding="utf-8"))
        for c in spec["controls"]:
            assert c["left"] >= 12, (form, c["name"])
            if c["type"] in ("TextBox", "ComboBox"):
                assert c["height"] == 18, (form, c["name"])
            if c["type"] == "CommandButton":
                assert c["height"] == 21, (form, c["name"])
    spec = json.loads((ROOT / "src" / "forms" / "frmSetup.json").read_text(encoding="utf-8"))
    tops = sorted({c["top"] for c in spec["controls"] if c["type"] in ("ComboBox", "TextBox")})
    assert {b - a for a, b in zip(tops, tops[1:])} <= {24, 50}           # 24 pt rows, sections in between
    labels = [c for c in spec["controls"] if c["name"].startswith("lbl")
              and c["name"] not in ("lblSource", "lblRepoHint", "lblProfileSearch")]
    assert {(c["left"], c["width"]) for c in labels} == {(12, 114), (356, 90)}            # one width per column


def test_window_chrome_follows_the_theme(theme):
    """Title bar: dark mode attribute (20, else 19) and on Windows 11 caption/text/border colours."""
    import sys
    word = theme
    for name in ("light", "dark"):
        word.Run("SK_SetThemeOverride", name)
        head, _ = probe(word, "frmShortcuts")
        assert head["hwnd"], "form window not found at Initialize"
        assert head["hr_dark"] == "0"
        if sys.getwindowsversion().build >= 22000:
            assert head["hr_caption"] == "0"


def test_handlers_are_released_and_face_click_runs_the_handler(theme):
    """Re-review M4: a closed form keeps no theme handlers; a face click runs the button's handler
    (Tutup unloads Daftar Shortcut) and releases them, even from inside the click."""
    word = theme
    for form in FORMS:
        probe(word, form)                                              # Load + Unload
        assert word.Run("SK_ThemeHandlerCount", form) == 0, form
    before, after, loaded = word.Run("SK_ThemePress", "frmShortcuts", "btnClose").split("|")
    assert int(before) > 0 and after == "0" and loaded == "0"
    for p in (ROOT / "src" / "forms").glob("*.vba"):
        src = p.read_text(encoding="ascii")
        qc = re.search(r"Private Sub UserForm_QueryClose\(.*?\)(.*?)End Sub", src, re.S)
        assert qc and "If Cancel = 0 Then ThemeRelease Me" in qc.group(1), p.name


def test_chrome_only_on_our_own_window_and_refit_keeps_focus():
    code = (ROOT / "src" / "vba" / "modTheme.bas").read_text(encoding="ascii")
    own = re.search(r"Private Function OwnFormWindow\(.*?End Function", code, re.S).group(0)
    assert "GetWindowThreadProcessId h, pid" in own and "GetCurrentProcessId()" in own
    refit = re.search(r"Public Sub ThemeRefit\(.*?End Sub", code, re.S).group(0)
    assert "ThemeFocusMoved frm" in refit
