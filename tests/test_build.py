import gc
import os
import subprocess
import sys
import zipfile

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


def test_version_macro(word):
    assert word.Run("SK_Version") == "0.1.0"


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
