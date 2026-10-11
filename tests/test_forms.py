import json
from pathlib import Path

from conftest import ROOT


def test_layouts_have_code_and_valid_types():
    allowed = {"Label", "TextBox", "ComboBox", "ListBox", "CommandButton", "CheckBox", "OptionButton"}
    layouts = sorted((ROOT / "src" / "forms").glob("*.json"))
    assert {p.stem for p in layouts} == {"frmShortcuts", "frmCaptionLabel", "frmRemap", "frmPageGen",
                                          "frmSetup", "frmWelcome"}
    for p in layouts:
        spec = json.loads(p.read_text(encoding="utf-8"))
        assert spec["name"] == p.stem
        assert p.with_suffix(".vba").exists()
        names = [c["name"] for c in spec["controls"]]
        assert len(names) == len(set(names))
        assert {c["type"] for c in spec["controls"]} <= allowed
        code = p.with_suffix(".vba").read_text(encoding="ascii")
        for n in names:
            if n.startswith("btn"):
                assert f"Sub {n}_Click" in code, f"{p.stem}.{n} has no click handler"


def test_forms_load(word, new_doc):
    new_doc(["Kata Pengantar", "Bab"])
    assert word.Run("SK_FormSmokeTest") == "ok"


def test_save_custom_profile(word, new_doc):
    new_doc(["x"])
    spec = json.dumps({"base": "umum", "presets": {"spacing": "2"}, "overrides": {"body": {"size": 11}}})
    pid = word.Run("SK_SaveCustomProfile", "Kampus Saya!", spec)
    assert pid == "custom-kampus-saya"
    path = Path(word.Run("SK_HomeDir")) / "profiles" / "format" / f"{pid}.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["body"]["lineSpacing"] == 2 and data["body"]["size"] == 11
    assert word.Run("SK_ProfileValue", pid, "body.size") == 11
    path.unlink()
