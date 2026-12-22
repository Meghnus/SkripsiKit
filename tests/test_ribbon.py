import json
import time
import re

import pythoncom
import xml.etree.ElementTree as ET
import zipfile

from conftest import DOTM, ROOT

NS = "{http://schemas.microsoft.com/office/2006/01/customui}"


def actions():
    return {a.strip() for a in (ROOT / "src" / "actions.txt").read_text().splitlines() if a.strip()}


def ribbon_root():
    with zipfile.ZipFile(DOTM) as z:
        return ET.fromstring(z.read("customUI/customUI.xml"))


def test_every_ribbon_tag_is_an_action():
    tags = {el.get("tag") for el in ribbon_root().iter() if el.get("tag")}
    assert tags and tags <= actions()


def test_every_callback_exists():
    vba = (ROOT / "src" / "vba" / "modRibbon.bas").read_text(encoding="ascii")
    names = set()
    for el in ribbon_root().iter():
        for attr in ("onAction", "getPressed", "onLoad", "getLabel", "getScreentip", "getTitle"):
            if el.get(attr):
                names.add(el.get(attr))
    for n in names:
        assert re.search(rf"Public Sub {n}\(", vba), n


def test_every_action_is_routed():
    dispatch = (ROOT / "src" / "vba" / "modDispatch.bas").read_text(encoding="ascii")
    for a in actions():
        assert f'"{a}"' in dispatch, f"action {a} not routed"


def id_label(el):
    """Labels live in profiles/lang/id.json (task 7), keyed by control id."""
    return json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))[f"ribbon.{el.get('id')}.label"]


def test_ribbon_covers_core_groups():
    labels = {id_label(el) for el in ribbon_root().iter(NS + "group")}
    assert {"Struktur", "Isi", "Caption && Daftar", "Nomor Halaman", "Dokumen", "SkripsiKit"} <= labels


# Task 14 routes these; until then the ribbon shows a "tidak dikenal" notice for them.
PENDING_TASK14 = {"export.pdf", "proofing.language", "chapter.format", "settings.reset",
                  "help.tutorial", "format.copy", "format.paste"}


def test_ribbon_tags_routed_except_pending_task14():
    dispatch = (ROOT / "src" / "vba" / "modDispatch.bas").read_text(encoding="ascii")
    route = dispatch.split("Private Sub Route(", 1)[1].split("End Sub", 1)[0]
    tags = {el.get("tag") for el in ribbon_root().iter() if el.get("tag")}
    for t in tags - PENDING_TASK14:
        assert f'"{t}"' in route, f"tag {t} not routed"


def controls():
    return [el for el in ribbon_root().iter() if el.tag in (NS + "button", NS + "toggleButton", NS + "menu")]


def test_ampersand_in_group_label_is_escaped_for_the_ribbon():
    """B13: a single & in a ribbon label is swallowed as an accelerator marker; && shows one &."""
    labels = [id_label(el) for el in ribbon_root().iter(NS + "group")]
    assert "Caption && Daftar" in labels
    assert not any("&" in (l or "").replace("&&", "") for l in labels)


def test_setup_group_comes_first_and_is_large():
    """B7: groups collapse from the right; the first thing a student needs must never be hidden."""
    groups = list(ribbon_root().iter(NS + "group"))
    assert groups[0].get("id") == "grpDok"
    setup = [b for b in groups[0] if b.get("id") == "bSetup"][0]
    assert setup.get("size") == "large"
    for g in groups:
        # grpSk (rightmost, settings and help) keeps one large toggle: with a second large button the
        # tab no longer fits a maximized Word on the owner's 1920 px screen and the group folds into a
        # single "SkripsiKit" drop-down (2026-10-23, measured in real Word)
        # grpPeriksa (Task 29) has one large button, the rest stacked small, for the same reason; grpHelp
        # (owner 2026-11-27) is the one large Tutorial button
        need = 1 if g.get("id") in ("grpSk", "grpPeriksa", "grpHelp") else 2
        assert len([c for c in g if c.get("size") == "large"]) >= need, g.get("id")


POSITIONS = ["BottomCenter", "BottomLeft", "BottomRight", "TopLeft", "TopCenter", "TopRight"]


def lang_table(lang):
    return json.loads((ROOT / "profiles" / "lang" / f"{lang}.json").read_text(encoding="utf-8"))


def page_menu():
    return [m for m in ribbon_root().iter(NS + "menu") if m.get("id") == "mPageMore"][0]


def test_page_number_menu_groups_by_type_then_position():
    """Owner round 5: No. Halaman lists the number type first (three submenus), then its positions;
    every type offers the same six positions in the same order, and the outside (odd/even) edge."""
    menu = page_menu()
    top = [(el.tag.replace(NS, ""), el.get("id")) for el in menu]
    assert top == [("button", "bPNForm"), ("button", "bSec"), ("menuSeparator", "sepJenis"),
                   ("menu", "mRomL"), ("menu", "mRomU"), ("menu", "mArab"), ("menuSeparator", "sepHapus"),
                   ("button", "bClr"), ("menuSeparator", "sepLand"), ("button", "bLand"), ("button", "bPort")]
    sub = {m.get("id"): [el.get("tag") for el in m if el.get("tag")] for m in menu.iter(NS + "menu")
           if m.get("id") != "mPageMore"}
    assert sub["mRomL"] == (["page.roman"] + [f"page.roman{p}" for p in POSITIONS] + ["page.romanOutside"])
    assert sub["mRomU"] == (["page.romanUpper"] + [f"page.romanUpper{p}" for p in POSITIONS] +
                            ["page.romanUpperOutside"])
    # the Arabic ids predate the submenus (shortcut profiles use them): bottom centre is "arabicBottom"
    assert sub["mArab"] == (["page.arabicBottom"] + [f"page.arabic{p}" for p in POSITIONS[1:]] +
                            ["page.arabicChapter", "page.arabicOutside"])
    for m in ("mRomL", "mRomU", "mArab"):
        sm = [x for x in menu.iter(NS + "menu") if x.get("id") == m][0]
        assert all(el.tag != NS + "menu" for el in sm)            # one level deep, no further nesting


def test_page_number_menu_labels_in_both_languages():
    menu = page_menu()
    for lang in ("id", "en"):
        t = lang_table(lang)
        labels = {m.get("id"): [t[f"ribbon.{b.get('id')}.label"] for b in m.iter(NS + "button")]
                  for m in menu.iter(NS + "menu") if m.get("id") != "mPageMore"}
        # the same position words, in the same order, under each type
        assert labels["mRomL"][1:7] == labels["mRomU"][1:7] == labels["mArab"][:6], lang
        assert labels["mRomL"][-1] == labels["mRomU"][-1] == labels["mArab"][-1], lang
        assert len(set(labels["mRomL"])) == len(labels["mRomL"])
    id_, en = lang_table("id"), lang_table("en")
    assert id_["ribbon.mRomL.label"] == "Romawi Kecil (i, ii, iii)"
    assert id_["ribbon.mRomU.label"] == "Romawi Besar (I, II, III)"
    assert id_["ribbon.mArab.label"] == "Angka (1, 2, 3)"
    assert id_["ribbon.bRom.label"] == "Sesuai Pedoman" and id_["ribbon.bRomTR.label"] == "Atas Kanan"
    assert en["ribbon.mRomU.label"] == "Upper-case Roman (I, II, III)" and en["ribbon.bRomUTR.label"] == "Top Right"
    # every new position action reads well in the shortcut list (both languages, no raw id)
    for a in actions():
        if a.startswith("page.roman") and a not in ("page.roman", "page.romanUpper"):
            for t in (id_, en):
                assert f"action.{a}" in t and "Roma" in t[f"action.{a}"] and a not in t[f"action.{a}"]


def test_new_roman_actions_label_and_route(word, new_doc):
    new_doc(["x"])
    assert word.Run("ActionLabel", "page.romanUpperTopRight") == lang_table("id")["action.page.romanUpperTopRight"]
    vba = (ROOT / "src" / "vba" / "modDispatch.bas").read_text(encoding="ascii")
    for style, prefix in (("lowerRoman", "page.roman"), ("upperRoman", "page.romanUpper")):
        for p in POSITIONS:
            assert f'Case "{prefix}{p}": DoPageMark "{style}", "{p[0].lower() + p[1:]}"' in vba
        assert f'Case "{prefix}Outside": DoPageMark "{style}", "outside"' in vba


def test_every_control_has_a_valid_imageMso(word):
    """B7: a control without a valid imageMso gets the generic blue circle. GetImageMso answers
    E_INVALIDARG for an unknown id and a marshaling failure (valid, no picture over COM) otherwise."""
    missing, invalid = [], []
    for el in controls():
        name = el.get("imageMso")
        if not name:
            missing.append(el.get("id"))
            continue
        try:
            word.CommandBars.GetImageMso(name, 16, 16)
        except pythoncom.com_error as exc:
            if exc.excepinfo and exc.excepinfo[5] == -2147024809:
                invalid.append((el.get("id"), name))
    assert not missing, missing
    assert not invalid, invalid


def test_every_icon_draws_a_picture(word, new_doc, tmp_path):
    """Owner's screen: a valid imageMso can still draw no picture (SectionBreakInsert left the
    No. Halaman button empty). Word then hands out one shared placeholder picture (an orange dot);
    no control may get it. The placeholder is taken from SectionBreakInsert, which has no picture."""
    new_doc()
    empty = []
    for el in controls():
        size = 32 if el.get("size") == "large" else 16
        pic = tmp_path / f"{el.get('id')}.bmp"
        assert word.Run("SK_SaveImageMso", el.get("imageMso"), size, str(pic)), el.get("id")
        ref = tmp_path / f"placeholder{size}.bmp"
        if not ref.exists():
            assert word.Run("SK_SaveImageMso", "SectionBreakInsert", size, str(ref))
        if pic.read_bytes() == ref.read_bytes():
            empty.append((el.get("id"), el.get("imageMso")))
    assert not empty, empty


# ---- Task 29: the Periksa group --------------------------------------------------------------

EYD_IDS = ["grpPeriksa", "bEyd", "tEydLive", "mEydMore", "bEydPanel", "bEydData", "bEydSkip", "bEydClear",
           "tEydAdv", "tEydItalic", "tEydLex", "bEydRules", "bEydKey"]
EYD_TOGGLES = {"tEydLive": ("eyd.toggleLive", "live"), "tEydAdv": ("eyd.toggleAdvanced", "advanced"),
               "tEydItalic": ("eyd.toggleSkipItalic", "skipItalic"), "tEydLex": ("eyd.lexToggle", None)}


def by_id(i):
    return [el for el in ribbon_root().iter() if el.get("id") == i][0]


def test_eyd_group_layout_and_tags():
    groups = [g.get("id") for g in ribbon_root().iter(NS + "group")]
    assert groups.index("grpPeriksa") == groups.index("grpPage") + 1
    assert groups.index("grpSk") == groups.index("grpPeriksa") + 1
    g = by_id("grpPeriksa")
    assert [c.get("id") for c in g] == ["bEyd", "bCekFormat", "tEydLive", "mEydMore"]
    assert by_id("bCekFormat").get("tag") == "format.check" and not by_id("bCekFormat").get("size")
    assert by_id("bEyd").get("size") == "large" and by_id("bEyd").get("tag") == "eyd.check"
    menu = [(el.tag.replace(NS, ""), el.get("id")) for el in by_id("mEydMore")]
    assert by_id("bBlank").get("tag") == "page.removeBlank"
    assert menu == [("button", "bBlank"), ("menuSeparator", "sepBlank"),
                    ("button", "bEydPanel"), ("button", "bEydData"), ("button", "bEydSkip"),
                    ("button", "bEydClear"), ("menuSeparator", "sepEyd"), ("toggleButton", "tEydAdv"),
                    ("toggleButton", "tEydItalic"), ("toggleButton", "tEydLex"), ("button", "bEydRules"),
                    ("button", "bEydKey")]
    tags = {i: by_id(i).get("tag") for i in ("bEydPanel", "bEydData", "bEydSkip", "bEydClear", "bEydRules",
                                             "bEydKey")}
    assert tags == {"bEydPanel": "eyd.panel", "bEydData": "eyd.markData", "bEydSkip": "eyd.skipMark",
                    "bEydClear": "eyd.clearMarks", "bEydRules": "eyd.enableRules", "bEydKey": "eyd.shortcut"}
    used = {el.get("imageMso") for el in ribbon_root().iter() if el.get("imageMso")
            and not (el.get("id") in EYD_IDS)}
    for i in EYD_IDS[1:]:                                   # icons already proven to draw (F18)
        assert by_id(i).get("imageMso") in used, i


def test_eyd_group_labels():
    for lang in ("id", "en"):
        t = lang_table(lang)
        for i in EYD_IDS:
            assert t.get(f"ribbon.{i}.label"), (lang, i)
        for i in ("bEyd", "tEydLex"):
            assert t.get(f"ribbon.{i}.screentip"), (lang, i)
    t = lang_table("id")
    assert t["ribbon.grpPeriksa.label"] == "Periksa" and t["ribbon.bEyd.label"] == "Periksa EYD"
    assert t["ribbon.tEydLive.label"] == "Periksa saat mengetik"
    assert t["ribbon.bEydKey.label"].startswith("Ganti shortcut Periksa EYD")
    assert t["eyd.countSuffix"] == " ({0})"


def test_eyd_toggles_use_eyd_callback(word, eyd):
    for i, (tag, _) in EYD_TOGGLES.items():
        el = by_id(i)
        assert el.get("onAction") == "SK_OnEydToggle" and el.get("getPressed") == "SK_GetEydPressed", i
        assert el.get("tag") == tag, i
    from eyd_util import eyd_setting
    with eyd_setting(eyd, "advanced", "false"):
        assert word.Run("SK_RibbonPressed", "tEydAdv", "eyd.toggleAdvanced") is False
        word.Run("SK_RibbonPress", "tEydAdv", "eyd.toggleAdvanced", True)
        assert json.loads(word.Run("SK_EYD_Setting", "advanced")) is True
        assert word.Run("SK_RibbonPressed", "tEydAdv", "eyd.toggleAdvanced") is True
        assert word.Run("SK_GetSetting", "enabled") is True
        assert word.Run("SK_RibbonLastInvalidated") == "tEydAdv"
        word.Run("SK_RibbonPress", "tEydAdv", "eyd.toggleAdvanced", False)
        assert json.loads(word.Run("SK_EYD_Setting", "advanced")) is False
    with eyd_setting(eyd, "skipItalic", "true"):
        assert word.Run("SK_RibbonPressed", "tEydItalic", "eyd.toggleSkipItalic") is True
    with eyd_setting(eyd, "live", "false"):
        assert word.Run("SK_RibbonPressed", "tEydLive", "eyd.toggleLive") is False


def test_lex_toggle_screentip_without_proofing(word, eyd):
    from eyd_util import eyd_setting
    noid = lang_table("id")["msg.eyd.noIdProofing"]
    with eyd_setting(eyd, "lexConsent", '"ya"'):
        word.Run("SK_EYD_SetFakeLexAvailable", True)
        assert word.Run("SK_RibbonPressed", "tEydLex", "eyd.lexToggle") is True
        assert word.Run("SK_RibbonScreentip", "tEydLex") == lang_table("id")["ribbon.tEydLex.screentip"]
        word.Run("SK_EYD_SetFakeLexAvailable", False)
        assert word.Run("SK_RibbonPressed", "tEydLex", "eyd.lexToggle") is False
        assert word.Run("SK_RibbonScreentip", "tEydLex") == noid
    word.Run("SK_EYD_SetFakeLexAvailable", None)


def test_eyd_label_shows_count(word, eyd, new_doc):
    base = lang_table("id")["ribbon.bEyd.label"]
    d = new_doc(["Data dimana diolah dan dimana disimpan."])
    assert word.Run("SK_RibbonLabel", "bEyd") == base                 # not checked yet: no count
    n = word.Run("SK_RibbonCountInvalidations")
    word.Run("SK_Run", "eyd.check")
    found = len(json.loads(word.Run("SK_EYD_CheckDoc"))["findings"])
    assert found > 0
    assert word.Run("SK_RibbonLabel", "bEyd") == f"{base} ({found})"
    assert word.Run("SK_RibbonCountInvalidations") > n                 # the check refreshed bEyd
    e = new_doc(["Teks ini rapi."])
    assert word.Run("SK_RibbonLabel", "bEyd") == base                 # the active document counts
    d.Activate()
    assert word.Run("SK_RibbonLabel", "bEyd") == f"{base} ({found})"
    # Activate() raises Word's DocumentChange a moment later, and that event refreshes bEyd too
    # (EydOnDocumentChange): wait until the count stands still, so only the direct call is counted.
    n = _settled_invalidations(word)
    word.Run("SK_EydInvalidateCount")
    assert word.Run("SK_RibbonCountInvalidations") == n + 1
    assert word.Run("SK_RibbonLastInvalidated") == "bEyd"
    e.Activate()


def _settled_invalidations(word, quiet_s=0.5, limit_s=5.0):
    """The invalidation count once it has not changed for quiet_s (pending Word events have run)."""
    end = time.time() + limit_s
    n = word.Run("SK_RibbonCountInvalidations")
    while time.time() < end:
        time.sleep(quiet_s)
        m = word.Run("SK_RibbonCountInvalidations")
        if m == n:
            return n
        n = m
    return n


def test_eyd_screentip_shows_bound_key(word):
    """M6: a known key is bound first; the screentip text is asserted literally, then without a key."""
    from pathlib import Path
    from conftest import run
    settings = Path(word.Run("SK_HomeDir")) / "settings.json"
    old = settings.read_bytes() if settings.exists() else None
    try:
        run(word, "settings.langId")
        word.Run("SK_EYD_SetSetting", "shortcut", '""')
        word.Run("SK_EYD_SetSetting", "shortcutChosen", '""')
        run(word, "settings.keysCtrl")
        assert word.Run("SK_RibbonScreentip", "bEyd") == "Periksa ejaan dan tata tulis EYD seluruh dokumen (Ctrl+F7)"
        assert word.Run("SK_EYD_SetShortcut", "-") == ""
        assert word.Run("SK_RibbonScreentip", "bEyd") == "Periksa ejaan dan tata tulis EYD seluruh dokumen"
    finally:
        if old is None:
            settings.unlink(missing_ok=True)
        else:
            settings.write_bytes(old)
        word.Run("SK_ReloadSettings")
        run(word, "settings.keysCtrl")


def test_toggle_live_on_schedules_tick(word, eyd, new_doc):
    """F56: pressing tEydLive on arms the live tick (pending 1), off drops it (pending 0)."""
    from eyd_util import eyd_setting
    w = word
    with eyd_setting(eyd, "live", "false"):
        w.Run("SK_EYD_LiveReset")
        w.Run("SK_EYD_SetFakeDeferredPending", False)
        w.Run("EydInit")
        w.Run("SK_EYD_LiveReset")
        d = new_doc(["Data dimana diolah."])
        d.Variables.Add("SkripsiKit.Profile", '{"base":"umum"}')
        try:
            assert json.loads(w.Run("SK_EYD_Counters"))["pending"] == 0
            w.Run("SK_RibbonPress", "tEydLive", "eyd.toggleLive", True)
            assert json.loads(w.Run("SK_EYD_Setting", "live")) is True
            assert json.loads(w.Run("SK_EYD_Counters"))["pending"] == 1
            assert w.Run("SK_RibbonPressed", "tEydLive", "eyd.toggleLive") is True
            w.Run("SK_RibbonPress", "tEydLive", "eyd.toggleLive", False)
            assert json.loads(w.Run("SK_EYD_Setting", "live")) is False
            assert json.loads(w.Run("SK_EYD_Counters"))["pending"] == 0
        finally:
            w.Run("SK_EYD_LiveReset")
    w.Run("EydInit")
    w.Run("SK_EYD_LiveReset")


def test_every_group_has_an_image_for_its_collapsed_button():
    """Owner 2026-11-26: on a narrow window Word collapses a group into one button; without an image it is a
    plain circle that says nothing."""
    import xml.etree.ElementTree as ET
    ns = {"c": "http://schemas.microsoft.com/office/2006/01/customui"}
    root = ET.parse(ROOT / "src" / "ribbon" / "customUI.xml").getroot()
    groups = root.findall(".//c:group", ns)
    assert groups
    assert [g.get("id") for g in groups if not g.get("imageMso")] == []


def test_check_with_findings_opens_the_panel(word):
    """Owner 2026-11-26: Periksa EYD opens the panel when it finds something (the box did not say where);
    no findings, an incomplete check or a mostly unchecked document keep the box."""
    assert word.Run("SK_EYD_CheckOpensPanel", 1, False) is True
    assert word.Run("SK_EYD_CheckOpensPanel", 0, False) is False
    assert word.Run("SK_EYD_CheckOpensPanel", 3, True) is False


def test_tutorial_is_its_own_group_at_the_right_end():
    """Owner 2026-11-27: Tutorial in plain sight, a large button in the last group (Bantuan), next to Periksa
    and SkripsiKit; no longer inside the Pengaturan menu."""
    groups = list(ribbon_root().iter(NS + "group"))
    assert [g.get("id") for g in groups][-3:] == ["grpPeriksa", "grpSk", "grpHelp"]
    split = [c for c in groups[-1] if c.get("id") == "sbTut"]
    assert len(split) == 1 and split[0].tag == NS + "splitButton" and split[0].get("size") == "large"
    tut = split[0].find(NS + "button")
    assert tut.get("id") == "bTut" and tut.get("tag") == "help.tutorial"
    assert len([b for b in ribbon_root().iter() if b.get("id") == "bTut"]) == 1
    for lang, label in (("id", "Bantuan"), ("en", "Help")):
        texts = json.loads((ROOT / "profiles" / "lang" / f"{lang}.json").read_text(encoding="utf-8"))
        assert texts["ribbon.grpHelp.label"] == label



def test_tutorial_menu_order_and_links():
    """Owner 2026-11-28: the arrow of Tutorial lists the guide first, then support, reports / requests
    (form) and the version. Owner 2026-12-21: support = Trakteer, the version opens the site."""
    menu = next(m for m in ribbon_root().iter(NS + "menu") if m.get("id") == "mTut")
    ids = [c.get("id") for c in menu]
    assert ids == ["bTutHtml", "bTutPdf", "sepTut", "bSupport", "bReport", "bUpdate"]
    extras = (ROOT / "src" / "vba" / "modExtras.bas").read_text(encoding="ascii")
    assert '"https://trakteer.id/artabangun"' in extras
    assert '"https://meghnus.github.io/SkripsiKit/"' in extras
    assert '"https://forms.gle/i1pGNP15GKfWbfHv6"' in extras


def test_tutorial_links_open_nothing_in_quiet_mode_and_show_the_version(word):
    import re as _re
    for tag, url in (("help.support", "trakteer.id/artabangun"), ("help.update", "meghnus.github.io/SkripsiKit"),
                     ("help.report", "forms.gle/")):
        word.Run("SK_Run", tag)
        assert url in word.Run("SK_LastWebPage")
    iss = (ROOT / "installer" / "SkripsiKit.iss").read_text(encoding="utf-8")
    version = _re.search(r'#define AppVersion "([^"]+)"', iss).group(1)
    assert word.Run("SK_Version") == version                     # installer and add-in agree
    assert word.Run("SK_RibbonLabel", "bUpdate") == f"Cek Pembaruan (Versi {version})"
