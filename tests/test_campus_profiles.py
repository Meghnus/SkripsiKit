import json

import pytest

from conftest import ROOT

CAMPUS = sorted((ROOT / "profiles" / "format").glob("kampus-*.json"))
POSITIONS = {"bottomCenter", "bottomRight", "topRight", "none"}


def test_eleven_campus_profiles():
    assert len(CAMPUS) == 11


@pytest.mark.parametrize("path", CAMPUS, ids=lambda p: p.stem)
def test_profile_shape(path):
    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["id"] == path.stem
    assert data["extends"] == "umum"
    assert data["name"] and data["source"]
    pn = data.get("pageNumbers", {})
    for part in pn.values():
        for key in ("position", "chapterFirstPage"):
            if key in part:
                assert part[key] in POSITIONS


@pytest.mark.parametrize("path", CAMPUS, ids=lambda p: p.stem)
def test_profile_resolves_in_word(word, path):
    pid = path.stem
    assert word.Run("SK_ProfileValue", pid, "body.font") == "Times New Roman"
    assert word.Run("SK_ProfileValue", pid, "id") == pid


def test_specific_values(word):
    assert word.Run("SK_ProfileValue", "kampus-ipb", "numbering.preset") == "ipb"
    assert word.Run("SK_ProfileValue", "kampus-ipb", "headings.1.size") == 14
    assert word.Run("SK_ProfileValue", "kampus-ipb", "headings.2.size") == 12
    assert word.Run("SK_ProfileValue", "kampus-its", "page.margin.right") == 2
    assert word.Run("SK_ProfileValue", "kampus-ugm-fib", "captions.figurePosition") == "above"
