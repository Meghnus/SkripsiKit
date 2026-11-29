import json
from pathlib import Path

from conftest import ROOT


def home(word):
    return Path(word.Run("SK_HomeDir"))


def test_default_settings(word):
    (home(word) / "settings.json").unlink(missing_ok=True)
    word.Run("SK_ReloadSettings")
    assert word.Run("SK_GetSetting", "keysProfile") == "ctrl"
    assert word.Run("SK_GetSetting", "formatProfile") == "umum"
    assert word.Run("SK_GetSetting", "enabled") is True


def test_corrupt_settings_fall_back(word):
    path = home(word) / "settings.json"
    path.write_text("{rusak", encoding="utf-8")
    try:
        word.Run("SK_ReloadSettings")
        assert word.Run("SK_GetSetting", "formatProfile") == "umum"
        assert "rusak" in word.Run("SK_LastMessage")
    finally:
        path.unlink(missing_ok=True)
        word.Run("SK_ReloadSettings")


def test_settings_roundtrip(word):
    try:
        word.Run("SK_SetSetting", "keysProfile", "alt")
        data = json.loads((home(word) / "settings.json").read_text(encoding="utf-8"))
        assert data["keysProfile"] == "alt"
    finally:
        word.Run("SK_SetSetting", "keysProfile", "ctrl")


def test_umum_values(word):
    assert word.Run("SK_ProfileValue", "umum", "body.font") == "Times New Roman"
    assert word.Run("SK_ProfileValue", "umum", "body.lineSpacing") == 1.5
    assert word.Run("SK_ProfileValue", "umum", "page.margin.left") == 4
    assert word.Run("SK_ProfileValue", "umum", "headings.1.capsInGuide") is True


def test_extends_user_profile(word):
    d = home(word) / "profiles" / "format"
    d.mkdir(parents=True, exist_ok=True)
    (d / "uji-anak.json").write_text(json.dumps(
        {"id": "uji-anak", "extends": "umum", "body": {"lineSpacing": 2}}), encoding="utf-8")
    assert word.Run("SK_ProfileValue", "uji-anak", "body.lineSpacing") == 2
    assert word.Run("SK_ProfileValue", "uji-anak", "body.font") == "Times New Roman"


def test_corrupt_user_profile_ignored(word):
    d = home(word) / "profiles" / "format"
    d.mkdir(parents=True, exist_ok=True)
    (d / "umum.json").write_text("[[[", encoding="utf-8")
    try:
        assert word.Run("SK_ProfileValue", "umum", "body.font") == "Times New Roman"
    finally:
        (d / "umum.json").unlink()


def test_missing_profile_falls_back(word):
    assert word.Run("SK_ProfileValue", "tidak-ada", "body.font") == "Times New Roman"


def test_doc_spec_with_presets_and_overrides(word, new_doc):
    new_doc(["x"])
    word.Run("SK_SetDocSpec", json.dumps({
        "base": "umum",
        "presets": {"numbering": "huruf", "spacing": "2", "margin": "3-3-4-3"},
        "overrides": {"body": {"size": 11}}}))
    assert word.Run("SK_DocProfileValue", "numbering.preset") == "huruf"
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 2
    assert word.Run("SK_DocProfileValue", "page.margin.top") == 3
    assert word.Run("SK_DocProfileValue", "body.size") == 11
    assert word.Run("SK_DocProfileValue", "body.font") == "Times New Roman"


def test_list_item_by_index(word):
    assert word.Run("SK_ProfileValue", "umum", "lists.levels.1") == "1."


def test_doc_profile_default_on_fresh_doc(word, new_doc):
    new_doc(["x"])
    assert word.Run("SK_DocProfileValue", "body.font") == "Times New Roman"
    assert word.Run("SK_DocProfileValue", "page.margin.left") == 4


def test_baseless_spec_falls_back_silently(word, new_doc):
    new_doc(["x"])
    word.Run("SK_ClearLastMessage")
    word.Run("SK_SetDocSpec", json.dumps({"presets": {"spacing": "2"}}))
    assert word.Run("SK_DocProfileValue", "body.lineSpacing") == 2
    assert word.Run("SK_DocProfileValue", "body.font") == "Times New Roman"
    assert word.Run("SK_LastMessage") == ""


def test_presets_json_groups():
    presets = json.loads((ROOT / "profiles" / "presets.json").read_text(encoding="utf-8"))
    assert set(presets) == {"numbering", "spacing", "margin", "caption", "pagenum", "underHeading"}
    assert set(presets["numbering"]) == {"desimal", "huruf", "angka", "bab-arab", "ipb", "tanpa-nomor", "chapter",
                                          "romawi-huruf", "pkm"}
    assert set(presets["spacing"]) == {"1.5", "2", "1"}
    assert set(presets["margin"]) == {"4-3-4-3", "3-3-4-3", "3-3-3-3", "cermin"}
    assert set(presets["caption"]) == {"perChapter", "sequential", "romanChapter", "apa"}
    assert set(presets["pagenum"]) == {"kananAtas", "bawahTengah", "kananBawah", "kananBawahBab"}
    assert set(presets["underHeading"]) == {"margin", "headingText"}
