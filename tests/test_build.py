import gc
import json
import os
import re
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET

import pytest

import pythoncom

from conftest import DOTM, ROOT, _restore_vbom, _vbom_value
from wordsession import start_word

sys.path.insert(0, str(ROOT / "tools"))
import build  # noqa: E402


def test_stub_name():
    assert build.stub_name("page.arabicBottom") == "SK_K_page_arabicBottom"


def test_gen_key_stubs_contains_every_action():
    actions = build.read_actions()
    text = build.gen_key_stubs(actions)
    for a in actions:
        assert f'SK_Run "{a}"' in text
    assert "\r\n" in text


def test_gen_embedded_is_ascii_and_escapes():
    text = build.gen_embedded({"format/x": '{"name": "Café \\"q\\""}'})
    text.encode("ascii")
    assert 'Case "format/x"' in text
    assert "\\u00e9" in text
    assert '\\""q\\""' in text


def test_dotm_has_ribbon_part():
    with zipfile.ZipFile(DOTM) as z:
        assert "customUI/customUI.xml" in z.namelist()
        assert "skCustomUI" in z.read("_rels/.rels").decode()


CTX_MENUS = ["ContextMenuText", "ContextMenuSpell", "ContextMenuTextTable", "ContextMenuHeading", "ContextMenuList",
             "ContextMenuFootnote"]
CTX_TAGS = ["fix1", "fix2", "fix3", "ignore", "kbbi", "why", "data"]
SAME_MENUS = {"ContextMenuText", "ContextMenuSpell", "ContextMenuHeading", "ContextMenuList"}   # + the "same" item (modSame)
NS14 = "{http://schemas.microsoft.com/office/2009/07/customui}"


def _ui_parts():
    with zipfile.ZipFile(DOTM) as z:
        return (z.read("customUI/customUI.xml").decode("ascii"), z.read("customUI/customUI14.xml").decode("ascii"),
                z.read("_rels/.rels").decode("utf-8"))


def _ribbon_child(text):
    return text[text.index("<ribbon>"):text.index("</ribbon>") + len("</ribbon>")]


def test_customui14_part_matches_ribbon():
    """Task 30 (Spike 2 question 4): the 14 part holds the 2006 ribbon byte for byte plus contextMenus, and
    has its own relationship; Word 2007 reads only customUI.xml, which has no context items."""
    ui06, ui14, rels = _ui_parts()
    assert _ribbon_child(ui14) == _ribbon_child(ui06)
    assert ui06 == (ROOT / "src" / "ribbon" / "customUI.xml").read_text(encoding="ascii")
    assert "contextMenu" not in ui06
    root = ET.fromstring(ui14)
    assert root.tag == NS14 + "customUI"
    assert [c.tag for c in root] == [NS14 + "ribbon", NS14 + "contextMenus"]
    rel = re.search(r'<Relationship [^>]*Id="skCustomUI14"[^>]*/>', rels)
    assert rel, rels
    assert 'Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"' in rel.group(0)
    assert 'Target="customUI/customUI14.xml"' in rel.group(0)
    assert rels.count('Id="skCustomUI"') == 1


def test_customui14_onload_same_as_2006_part():
    """Both parts name onLoad="SK_RibbonOnLoad" (Word 2021 loads only the 14 part, so it still runs once);
    the contextMenus block names only the six menus Spike 2 saw, never ContextMenuFootnotes, and every item
    sits before Cut in the same order."""
    ui06, ui14, _ = _ui_parts()
    assert ET.fromstring(ui06).get("onLoad") == "SK_RibbonOnLoad"
    assert ET.fromstring(ui14).get("onLoad") == "SK_RibbonOnLoad"
    menus = ET.fromstring(ui14).find(NS14 + "contextMenus")
    assert [m.get("idMso") for m in menus] == CTX_MENUS
    assert "ContextMenuFootnotes" not in ui14
    for m in menus:
        title = m.get("idMso") in SAME_MENUS
        want = CTX_TAGS + ["same", "chapnum"] if title else CTX_TAGS
        assert [b.get("tag") for b in m] == want, m.get("idMso")
        assert {b.get("insertBeforeMso") for b in m} == {"Cut"}
        assert {b.tag for b in m if b.get("tag") != "chapnum"} == {NS14 + "button"}
        for sub in m.findall(NS14 + "menu"):
            assert [c.get("tag") for c in sub] == ["chapnum." + c for c in "1239845670".replace("0", "d0")]


def test_customui14_builder_keeps_the_ribbon_bytes():
    """build.customui14 alone: namespace swapped once, the block right after </ribbon>, the rest unchanged."""
    ui06 = (ROOT / "src" / "ribbon" / "customUI.xml").read_bytes()
    menus = (ROOT / "src" / "ribbon" / "contextMenus14.xml").read_bytes()
    ui14 = build.customui14(ui06, menus).decode("ascii")
    head, tail = ui06.decode("ascii").split("</ribbon>")
    head14, tail14 = ui14.split("</ribbon>")
    assert head14 == head.replace(build.NS_2006, build.NS_2009, 1)
    assert tail14.lstrip().startswith("<contextMenus>") and tail14.endswith(tail)
    assert "<!--" not in tail14                                      # the fragment's own comment stays out


def test_version_macro(word):
    iss = (ROOT / "installer" / "SkripsiKit.iss").read_text(encoding="utf-8")
    assert word.Run("SK_Version") == re.search(r'#define AppVersion "([^"]+)"', iss).group(1)


@pytest.mark.foreign_word
def test_build_does_not_touch_running_word(tmp_path, no_session_word):
    pythoncom.CoInitialize()
    vbom_before = _vbom_value()
    other, other_pids, guard = start_word()
    try:
        other.Visible = False
        doc = other.Documents.Add()
        doc.Content.Text = "jangan disentuh"
        # SK_NO_KILL: `other` is itself an automation instance and must survive the build
        env = dict(os.environ, SK_BUILD_OUT=str(tmp_path / "SkripsiKit.dotm"), SK_NO_KILL="1")
        subprocess.run([sys.executable, str(ROOT / "tools" / "build.py")], check=True, env=env)
        assert (tmp_path / "SkripsiKit.dotm").exists()
        assert other.Documents.Count == 1
        assert other.Documents(1).Content.Text.startswith("jangan disentuh")
    finally:
        other.Documents(1).Close(0)
        other.NormalTemplate.Saved = True
        other.Quit(0)
        other = doc = None
        gc.collect()
        _restore_vbom(vbom_before, other_pids)  # waits for that exact pid, never kills foreign Word
        if guard is not None:
            guard.stop()


def test_project_references_are_version_stable():
    """I8: only VBA, Word, stdole, Normal and MSForms; no early-bound Office/Scripting types."""
    refs = (ROOT / "build" / "gen" / "references.txt").read_text(encoding="ascii").split()
    assert refs and set(refs) <= build.ALLOWED_REFS, refs
    assert {"VBA", "Word"} <= set(refs)
    for src in list((ROOT / "src" / "vba").glob("*.bas")) + list((ROOT / "src" / "forms").glob("*.vba")):
        code = src.read_text(encoding="ascii")
        for bad in ("IRibbonUI", "IRibbonControl", "As Office.", "As Scripting.", "As Dictionary",
                    "As FileDialog", "As CommandBar"):
            assert bad not in code, f"{src.name}: early-bound {bad}"


def test_macro_table_lists_startup_and_key_macros():
    """Word finds AutoExec, OnTime and KeyBindings macros through the macro table in vbaData.xml;
    Word filled it only in about half of the builds, so the build writes it (2026-10-23)."""
    x = zipfile.ZipFile(DOTM).read("word/vbaData.xml").decode("utf-8")
    for m in ("PROJECT.MODMAIN.AUTOEXEC", "PROJECT.MODMAIN.SK_DEFERREDSTARTUP", "PROJECT.MODMAIN.SK_STARTUP"):
        assert f'wne:macroName="{m}"' in x, m
    for a in build.read_actions():
        assert f'wne:macroName="PROJECT.MODKEYSTUBS.{build.stub_name(a).upper()}"' in x, a
    assert "PROJECT.MODKEYS.CLEARBINDINGS" not in x          # Private Sub
    assert x.count("<wne:mcds>") == 1


def _vba_functions(text):
    """name -> body lines of every Function in a generated module."""
    out, cur = {}, None
    for line in text.splitlines():
        m = re.match(r"^(?:Private |Public )?Function (\w+)\(", line)
        if m:
            cur = out.setdefault(m.group(1), [])
        elif line.startswith("End Function"):
            cur = None
        elif cur is not None:
            cur.append(line)
    return out


def _vba_value(funcs, name):
    """Evaluate a generated resource function: `s = s & "..."` chunks or `E_i = E_i_0() & ...` joins."""
    parts = []
    for line in funcs[name]:
        m = re.match(r'^    s = s & "(.*)"$', line)
        if m:
            parts.append(m.group(1).replace('""', '"'))
            continue
        m = re.match(rf"^    {name} = (E_\w+\(\)(?: & E_\w+\(\))*)$", line)
        if m:
            parts += [_vba_value(funcs, p.strip()[:-2]) for p in m.group(1).split("&")]
    return "".join(parts)


def _embedded_keys(text, select_fn):
    keys = {}
    for m in re.finditer(rf'Case "([^"]+)": {select_fn} = (E_\w+)\(\)', text):
        keys[m.group(1)] = m.group(2)
    return keys


def test_large_resource_split():
    big = {"items": [{"kata": f"kata{i:05d}", "isi": "x" * 80 + "é"} for i in range(1100)]}
    raw = json.dumps(big)
    assert len(raw) > 100_000
    text = build.gen_embedded({"eyd/besar": raw, "eyd/kecil": '{"a": 1}'})
    text.encode("ascii")
    funcs = _vba_functions(text)
    private = re.findall(r"^Private Function (E_\w+)\(", text, re.M)
    assert len([p for p in private if p.startswith("E_")]) >= 3
    for name in private:                                   # every procedure stays well under 64 KB
        assert sum(len(x) for x in funcs[name]) < 40_000, name
    keys = _embedded_keys(text, "SK_EmbeddedJson")
    assert json.loads(_vba_value(funcs, keys["eyd/besar"])) == big
    assert json.loads(_vba_value(funcs, keys["eyd/kecil"])) == {"a": 1}


def test_embedded_lines_fit_vba():
    """Every generated line stays under VBA's 1023-character limit, the key list too: with dozens of campus
    profiles one keys line no longer fit and Word refused to save the project."""
    files = {f"format/kampus-profil-nomor-{i:03d}": '{"a": 1}' for i in range(200)}
    text = build.gen_embedded(files)
    assert max(len(ln) for ln in text.split("\r\n")) < 1023
    funcs = _vba_functions(text)
    assert _vba_value(funcs, "SK_EmbeddedKeys").split("|") == sorted(files)


def test_eyd_data_embedded():
    """F44: EYD data lives in its own generated module; the embedded baku is slim."""
    gen = ROOT / "build" / "gen"
    eyd = (gen / "modEmbeddedEyd.bas").read_text(encoding="ascii")
    core = (gen / "modEmbedded.bas").read_text(encoding="ascii")
    assert 'Attribute VB_Name = "modEmbeddedEyd"' in eyd
    assert "Public Function EmbeddedEydJson(ByVal key As String) As String" in eyd
    assert "Public Function SK_EmbeddedEydKeys() As String" in eyd
    keys = _embedded_keys(eyd, "EmbeddedEydJson")
    assert {"eyd/rules", "eyd/baku", "eyd/kata-depan", "eyd/gabungan"} <= set(keys)
    assert not any(k.startswith("eyd/id_ID") or k.startswith("eyd/en_US") for k in keys)
    assert '"eyd/' not in core and "eyd/" not in "".join(_embedded_keys(core, "SK_EmbeddedJson"))
    funcs = _vba_functions(eyd)
    rules = json.loads(_vba_value(funcs, keys["eyd/rules"]))
    assert rules == json.loads((ROOT / "data" / "eyd" / "rules.json").read_text(encoding="utf-8"))
    baku = json.loads(_vba_value(funcs, keys["eyd/baku"]))["tsv"]
    header = [ln for ln in baku.split("\n") if ln and not ln.startswith("#")][0].split("\t")
    assert "catatan" not in header and "rujukan_eyd" not in header
    assert {"tidak_baku", "baku", "kategori", "jenis", "kbbi"} <= set(header)
    assert "KBBI VI:" not in baku
    src_rows = [ln for ln in (ROOT / "data" / "eyd" / "baku.tsv").read_text(encoding="utf-8").split("\n")
                if ln and not ln.startswith("#")]
    assert len([ln for ln in baku.split("\n") if ln and not ln.startswith("#")]) == len(src_rows)
    assert build.collect_eyd_data().keys() == keys.keys()
    # both modules are part of the built project
    assert (gen / "import" / "modEmbeddedEyd.bas").exists()
    x = zipfile.ZipFile(DOTM).read("word/vbaData.xml").decode("utf-8")
    assert 'wne:macroName="PROJECT.MODEYDDATA.SK_EYD_RELOAD"' in x
