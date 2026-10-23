import json
import re
import xml.etree.ElementTree as ET

import pytest

from conftest import ROOT, run

NS = "{http://schemas.microsoft.com/office/2006/01/customui}"
LANG = ROOT / "profiles" / "lang"


def table(lang):
    return json.loads((LANG / f"{lang}.json").read_text(encoding="utf-8"))


def sources():
    for p in sorted((ROOT / "src" / "vba").glob("*.bas")) + sorted((ROOT / "src" / "forms").glob("*.vba")):
        yield p, p.read_text(encoding="ascii")


def test_id_and_en_have_identical_keys():
    assert set(table("id")) == set(table("en"))
    assert all(isinstance(v, str) for v in table("en").values())


def test_placeholders_match_between_languages():
    ph = lambda s: sorted(re.findall(r"\{\d+\}", s))  # noqa: E731
    for k, v in table("id").items():
        assert ph(v) == ph(table("en")[k]), k


def test_every_literal_T_key_exists():
    keys = set(table("id"))
    used = set()
    for p, text in sources():
        if p.name == "modI18n.bas":
            continue
        for m in re.finditer(r'\b(?:T|DocT)\(\s*(?:\w+\s*,\s*)?"([^"]+)"\s*[,)]', text):
            used.add(m.group(1))
            assert m.group(1) in keys, f"{p.name}: T(\"{m.group(1)}\") missing in id.json"
    assert used


def test_every_ribbon_getter_has_a_key():
    keys = set(table("id"))
    root = ET.fromstring((ROOT / "src" / "ribbon" / "customUI.xml").read_text(encoding="utf-8"))
    n = 0
    for el in root.iter():
        for attr, suffix in (("getLabel", "label"), ("getScreentip", "screentip"), ("getTitle", "title")):
            if el.get(attr):
                n += 1
                assert f"ribbon.{el.get('id')}.{suffix}" in keys, (el.get("id"), suffix)
        assert not el.get("label") and not el.get("screentip"), el.get("id")   # nothing static left
    assert n > 60


def test_every_form_caption_has_a_key_equal_to_the_design_value():
    keys = table("id")
    for p in (ROOT / "src" / "forms").glob("*.json"):
        spec = json.loads(p.read_text(encoding="utf-8"))
        assert keys[f"form.{spec['name']}.caption"] == spec["caption"]
        for c in spec["controls"]:
            cap = c.get("props", {}).get("Caption")
            if cap is not None:
                assert keys[f"form.{spec['name']}.{c['name']}"] == cap


@pytest.fixture
def english(word, new_doc):
    new_doc(["x"])
    run(word, "settings.langEn")
    yield
    run(word, "settings.langId")


def test_default_language_is_indonesian(word, new_doc):
    new_doc(["x"])
    run(word, "settings.langId")
    assert word.Run("SK_RibbonLabel", "bBab") == "BAB"
    assert word.Run("SK_RibbonLabel", "grpCaption") == "Caption && Daftar"
    assert word.Run("SK_RibbonLabel", "bPdf") == "Ekspor PDF"
    assert word.Run("SK_RibbonScreentip", "bBab") == "Jadikan judul bab (BAB I, BAB II, ...)"
    assert word.Run("SK_RibbonTitle", "sepJenis") == "Jenis Nomor"
    assert word.Run("SK_RibbonLabel", "mUiLang") == "Bahasa / Language"


def test_switch_to_english_and_back(word, new_doc):
    new_doc(["x"])
    run(word, "settings.langId")
    before = word.Run("SK_RibbonInvalidations")
    run(word, "settings.langEn")
    try:
        assert word.Run("SK_RibbonLabel", "bPdf") == table("en")["ribbon.bPdf.label"] != "Ekspor PDF"
        assert word.Run("SK_RibbonScreentip", "bBab") == table("en")["ribbon.bBab.screentip"]
        assert word.Run("SK_RibbonLabel", "mUiLang") == "Bahasa / Language"
        assert word.Run("SK_GetSetting", "uiLanguage") == "en"
        assert word.Run("SK_RibbonInvalidations") > before
        assert word.Run("ActionLabel", "toc.insert") == table("en")["action.toc.insert"]
    finally:
        run(word, "settings.langId")
    assert word.Run("SK_RibbonLabel", "bPdf") == "Ekspor PDF"
    assert word.Run("ActionLabel", "toc.insert") == "Sisipkan daftar isi"


def test_T_substitution_and_fallback(word, new_doc):
    new_doc(["x"])
    assert word.Run("SK_I18nText", "no.such.key.at.all") == "no.such.key.at.all"
    assert word.Run("ActionLabel", "heading.3") == "Sub-bab level 3"


def test_form_probe_shows_english_captions(word, new_doc, english):
    cap, intro, kinds, poss = word.Run("SK_FormProbe", "pagenumtext").split("|")
    en = table("en")
    assert cap == en["form.frmPageNum.caption"] != "No. Halaman"
    assert intro == en["form.frmPageNum.lblIntro"]
    assert kinds.split(";") == [en["form.frmPageNum.kind.lowerRoman"], en["form.frmPageNum.kind.upperRoman"],
                                en["form.frmPageNum.kind.arabic"], en["form.frmPageNum.kind.none"]]
    # ids stay Indonesian-independent: the chosen rows still report the same ids
    assert word.Run("SK_FormProbe", "pagenum").count(",") >= 10


def test_form_probe_indonesian_default(word, new_doc):
    new_doc(["x"])
    run(word, "settings.langId")
    cap, intro, kinds, poss = word.Run("SK_FormProbe", "pagenumtext").split("|")
    assert cap == "No. Halaman"
    assert kinds.split(";")[0] == "Romawi kecil (i, ii)"


def code_lines(text):
    """VBA lines without their comments (a ' outside a string literal starts one)."""
    for line in text.splitlines():
        inside = False
        for i, ch in enumerate(line):
            if ch == '"':
                inside = not inside
            elif ch == "'" and not inside:
                line = line[:i]
                break
        yield line


def test_no_message_is_a_raw_literal():
    """Every message the user sees goes through T: Notify, Ask and MsgBox never start with a
    string literal (that text would stay Indonesian in English mode)."""
    pat = re.compile(r'\b(Notify|Ask|MsgBox)\b\s*\(?\s*"')
    bad = [f"{p.name}: {line.strip()}" for p, text in sources() for line in code_lines(text) if pat.search(line)]
    assert bad == []


def test_messages_follow_the_language(word, new_doc):
    """The same message in both languages: a document with content whose styling the user cancels."""
    for lang, setting in (("en", "settings.langEn"), ("id", "settings.langId")):
        run(word, setting)
        try:
            new_doc(["Pendahuluan", "isi"])
            word.Run("SK_SetTestAnswer", False)
            assert run(word, "heading.1") == table(lang)["msg.styles.cancelled"]
        finally:
            word.Run("SK_SetTestAnswer", True)
            run(word, "settings.langId")
    assert table("en")["msg.styles.cancelled"] != table("id")["msg.styles.cancelled"]


def test_broken_user_language_file_shows_a_message_not_its_key(word, new_doc):
    """Final review #10: the damaged-file message raised while the language table loads is a text."""
    from pathlib import Path
    new_doc(["x"])
    f = Path(word.Run("SK_HomeDir")) / "profiles" / "lang" / "en.json"
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text("{ rusak", encoding="utf-8")
    try:
        run(word, "settings.langEn")
        word.Run("SK_InvalidateCaches")
        word.Run("SK_ClearLastMessage")
        assert word.Run("SK_I18nText", "msg.styles.cancelled") == table("en")["msg.styles.cancelled"]
        msg = word.Run("SK_LastMessage")
        assert "msg.settings.badFile" not in msg
        assert table("en")["msg.settings.badFile"].split("{0}")[0] in msg and "en.json" in msg
    finally:
        f.unlink()
        word.Run("SK_InvalidateCaches")
        run(word, "settings.langId")


def test_every_profile_has_an_english_name():
    """Lintas bahasa (2026-10-24): the Pedoman list, the welcome form and the consent question showed the
    Indonesian profile names in the English interface."""
    for folder in ("format", "keys"):
        for p in (ROOT / "profiles" / folder).glob("*.json"):
            data = json.loads(p.read_text(encoding="utf-8"))
            assert data.get("nameEn") and data["nameEn"] != data["name"], p.name


def test_profile_names_follow_the_language(word, new_doc):
    from pathlib import Path
    new_doc(["x"])
    fmt = json.loads((ROOT / "profiles" / "format" / "umum.json").read_text(encoding="utf-8"))
    f = Path(word.Run("SK_HomeDir")) / "profiles" / "format" / "custom-lintas-bahasa.json"
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(json.dumps({"id": "custom-lintas-bahasa", "extends": "kampus-ipb", "name": "Profil Saya",
                             "source": "buatan sendiri"}), encoding="utf-8")
    word.Run("SK_InvalidateCaches")
    try:
        run(word, "settings.langEn")
        assert word.Run("SK_ProfileLabelOf", "umum") == "umum - " + fmt["nameEn"]
        # a profile with its own name but no English one keeps its own name, not its base's
        assert word.Run("SK_ProfileLabelOf", "custom-lintas-bahasa") == "custom-lintas-bahasa - Profil Saya"
        run(word, "settings.langId")
        assert word.Run("SK_ProfileLabelOf", "umum") == "umum - " + fmt["name"]
    finally:
        f.unlink()
        word.Run("SK_InvalidateCaches")
        run(word, "settings.langId")


def test_document_texts_follow_the_document_language(word, new_doc):
    """Lintas bahasa (2026-10-24): table headers and diagram placeholders are document content and
    follow the document's language (body.language), like the caption labels; the interface language
    does not matter."""
    new_doc(["x"])
    try:
        run(word, "settings.langEn")
        assert word.Run("SK_DocText", "content.gantt.activity") == table("id")["content.gantt.activity"]
        assert word.Run("SK_DocText", "content.gantt.item", 2) == table("id")["content.gantt.item"].replace("{0}", "2")
        word.Run("SK_SetDocSpec", json.dumps({"base": "umum", "presets": {"numbering": "chapter"}, "overrides": {}}))
        run(word, "settings.langId")
        assert word.Run("SK_DocText", "content.gantt.activity") == table("en")["content.gantt.activity"]
        assert word.Run("SK_DocText", "content.chart.orgNodes") == table("en")["content.chart.orgNodes"]
    finally:
        run(word, "settings.langId")
