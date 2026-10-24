"""Form theme "Office modern" (docs/superpowers/specs/2026-10-24-form-theme-design.md): every form, in
Indonesian and English, light / dark / compact: no clipped or overlapping text, every control inside
the form, the buttons visible on a 768 px high screen; light/dark follows the Office theme value."""
import json
import re

import pytest

from conftest import ROOT, run

FORMS = sorted(p.stem for p in (ROOT / "src" / "forms").glob("*.json"))
THEME = json.loads((ROOT / "profiles" / "ui" / "theme.json").read_text(encoding="utf-8"))
TOL = 1.0                         # pt: MSForms snaps positions to whole pixels (0.75 pt at 96 dpi)
WORK_768 = 768 - 40               # work area of a 1366x768 screen with the taskbar


def ole(hex6):
    return int(hex6[4:6] + hex6[2:4] + hex6[0:2], 16)


def num(v):
    return float(v.replace(",", "."))


def probe(word, form):
    text = word.Run("SK_ThemeProbe", form)
    assert not text.startswith("ERROR"), (form, text)
    lines = text.split("\n")
    f = lines[0].split("|")
    head = dict(width=num(f[1]), height=num(f[2]), iw=num(f[3]), ih=num(f[4]), theme=f[5], compact=f[6] == "1",
                scroll=f[7] == "1", sh=num(f[8]), back=int(f[9]), work=num(f[10]))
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
            ox = min(a["left"] + a["w"], b["left"] + b["w"]) - max(a["left"], b["left"])
            oy = min(a["top"] + a["h"], b["top"] + b["h"]) - max(a["top"], b["top"])
            assert ox <= TOL or oy <= TOL, f"{where} {form}: {a['name']} overlaps {b['name']}"
    for c in mine:                                         # no clipped text
        tag = f"{where} {form}.{c['name']}"
        if c["type"] in ("Label", "CheckBox", "OptionButton") and c["need_h"] > 0:
            room_w = c["w"] - (16 if c["type"] != "Label" else 0)
            assert c["need_h"] <= c["h"] + TOL, (tag, "height", c["need_h"], c["h"])
            assert c["need_w"] <= room_w + TOL, (tag, "width", c["need_w"], room_w)
        elif c["type"] == "CommandButton" and c["need_h"] > 0:
            assert c["need_w"] + 6 <= c["w"] + TOL, (tag, "width", c["need_w"], c["w"])
            assert c["need_h"] + 2 <= c["h"] + TOL, (tag, "height", c["need_h"], c["h"])
        elif c["type"] in ("TextBox", "ComboBox"):
            assert c["line_h"] + 2 <= c["h"] + TOL, (tag, "line", c["line_h"], c["h"])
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


def test_compact_only_when_the_form_does_not_fit(theme):
    word = theme
    word.Run("SK_SetThemeScreen", 1040, 96)                 # tall screen: nothing compact
    for form in FORMS:
        assert not probe(word, form)[0]["compact"], form
    word.Run("SK_SetThemeScreen", WORK_768, 120)            # Setup Dokumen (524 pt) does not fit 437 pt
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
    ("16.0", 6, 0, "dark"), ("16.0", 6, 1, "light"), ("16.0", 6, -1, "light"), ("16.0", -1, 0, "light"),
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
    for bad in ("RegSetValue", "RegCreateKey", "RegDeleteValue", "SaveSetting", "WScript.Shell"):
        assert bad not in code, bad
    vba7 = code.split("#If VBA7 Then", 1)[1].split("#Else", 1)[0]
    decls = re.findall(r"^Private Declare .*$", vba7, re.M)
    assert decls and all("PtrSafe" in d for d in decls)
