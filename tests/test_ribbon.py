import re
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
        for attr in ("onAction", "getPressed", "onLoad"):
            if el.get(attr):
                names.add(el.get(attr))
    for n in names:
        assert re.search(rf"Public Sub {n}\(", vba), n


def test_every_action_is_routed():
    dispatch = (ROOT / "src" / "vba" / "modDispatch.bas").read_text(encoding="ascii")
    for a in actions():
        assert f'"{a}"' in dispatch, f"action {a} not routed"


def test_ribbon_covers_core_groups():
    labels = {el.get("label") for el in ribbon_root().iter(NS + "group")}
    assert {"Struktur", "Isi", "Caption & Daftar", "Nomor Halaman", "Dokumen", "SkripsiKit"} <= labels


# Task 14 routes these; until then the ribbon shows a "tidak dikenal" notice for them.
PENDING_TASK14 = {"export.pdf", "proofing.language", "chapter.format", "settings.reset",
                  "help.tutorial", "format.copy", "format.paste"}


def test_ribbon_tags_routed_except_pending_task14():
    dispatch = (ROOT / "src" / "vba" / "modDispatch.bas").read_text(encoding="ascii")
    route = dispatch.split("Private Sub Route(", 1)[1].split("End Sub", 1)[0]
    tags = {el.get("tag") for el in ribbon_root().iter() if el.get("tag")}
    for t in tags - PENDING_TASK14:
        assert f'"{t}"' in route, f"tag {t} not routed"
