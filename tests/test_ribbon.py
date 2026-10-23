import json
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
        need = 1 if g.get("id") == "grpSk" else 2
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
