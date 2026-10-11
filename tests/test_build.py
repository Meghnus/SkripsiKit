import gc
import os
import subprocess
import sys
import zipfile

import pytest

import pythoncom
import win32com.client

from conftest import DOTM, ROOT, _restore_vbom, _vbom_value
from vbom import started_pids, word_pids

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
    before = word_pids()
    other = win32com.client.DispatchEx("Word.Application")
    other_pids = started_pids(other, before)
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
