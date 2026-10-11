import json

import pytest

from conftest import ROOT, run

CTRL, ALT, SHIFT = 512, 1024, 256
ESSENTIAL = {"Ctrl+L", "Ctrl+T", "Ctrl+G", "Ctrl+Alt+F", "Ctrl+Shift+8", "Alt+Left", "Alt+Right"}


def profile(name):
    return json.loads((ROOT / "profiles" / "keys" / f"{name}.json").read_text(encoding="utf-8"))


def actions():
    return {a.strip() for a in (ROOT / "src" / "actions.txt").read_text().splitlines() if a.strip()}


def cmd(word, keycode):
    return word.FindKey(keycode).Command or ""


@pytest.mark.parametrize("name", ["ctrl", "alt"])
def test_profile_json_is_consistent(name):
    binds = profile(name)["bindings"]
    keys = [b["keys"] for b in binds]
    assert len(keys) == len(set(keys)), "duplicate key in profile"
    assert {b["action"] for b in binds} <= actions()
    assert not (set(keys) & ESSENTIAL)
    assert "Alt+Shift+0" not in keys        # reserved for addin.toggle


def test_profile_spot_checks():
    c = {b["keys"]: b["action"] for b in profile("ctrl")["bindings"]}
    a = {b["keys"]: b["action"] for b in profile("alt")["bindings"]}
    assert c["Ctrl+1"] == "heading.1" and c["Ctrl+Alt+G"] == "caption.figure"
    assert c["Alt+Shift+P"] == "page.arabicTopRight" and c["Ctrl+Alt+Shift+5"] == "spacing.15"
    assert a["Alt+1"] == "heading.1" and a["Alt+G"] == "caption.figure"
    assert a["Alt+K"] == "page.arabicBottom" and a["Ctrl+Alt+K"] == "page.togglePosition"
    assert a["Alt+Q"] == "format.copy" and a["Ctrl+Alt+Shift+2"] == "body.2"


@pytest.mark.parametrize("keys,code", [
    ("Ctrl+1", CTRL + 49), ("Alt+Shift+/", ALT + SHIFT + 191), ("Alt+Shift+]", ALT + SHIFT + 221),
    ("Alt+Left", ALT + 37), ("Ctrl+Alt+Shift+5", CTRL + ALT + SHIFT + 53), ("Alt+g", ALT + 71),
    ("Ctrl+", -1), ("Ctrl+1+2", -1), ("Hyper+X", -1),
])
def test_parse_key_code(word, keys, code):
    assert word.Run("SK_ParseKeyCode", keys) == code


def test_ctrl_profile_binds(word):
    run(word, "settings.keysCtrl")
    assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")
    assert cmd(word, ALT + 49).endswith("SK_K_body_1")
    assert cmd(word, ALT + SHIFT + 48).endswith("SK_K_addin_toggle")


@pytest.mark.parametrize("prof", ["settings.keysCtrl", "settings.keysAlt"])
def test_essential_natives_untouched(word, prof):
    run(word, prof)
    for code in [CTRL + ord("L"), CTRL + ord("T"), CTRL + ord("G"), CTRL + ALT + ord("F"),
                 CTRL + SHIFT + ord("8"), ALT + 37, ALT + 39]:
        assert "SK_K_" not in cmd(word, code)
    run(word, "settings.keysCtrl")


def test_switch_to_alt_restores_ctrl_digits(word):
    run(word, "settings.keysAlt")
    assert "SK_K_" not in cmd(word, CTRL + 49)
    assert cmd(word, ALT + 49).endswith("SK_K_heading_1")
    run(word, "settings.keysCtrl")
    assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")


def test_toggle_off_and_on(word):
    run(word, "settings.keysCtrl")
    run(word, "addin.toggle")
    assert word.Run("SK_GetSetting", "enabled") is False
    assert "SK_K_" not in cmd(word, CTRL + 49)
    assert cmd(word, ALT + SHIFT + 48).endswith("SK_K_addin_toggle")
    run(word, "addin.toggle")
    assert word.Run("SK_GetSetting", "enabled") is True
    assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")


def test_shortcut_list_text(word):
    run(word, "settings.keysCtrl")
    text = word.Run("SK_ShortcutListText")
    assert "Ctrl+1\t" in text and "BAB" in text


def test_normal_conflict_detected(word):
    word.CustomizationContext = word.NormalTemplate
    word.KeyBindings.Add(1, "FileSave", CTRL + ALT + ord("G"))   # wdKeyCategoryCommand
    try:
        assert "Ctrl+Alt+G" in word.Run("SK_NormalConflicts", "ctrl")
    finally:
        word.CustomizationContext = word.NormalTemplate
        word.FindKey(CTRL + ALT + ord("G")).Clear()
        word.NormalTemplate.Saved = True
        run(word, "settings.keysCtrl")


def test_binding_leaves_addin_and_normal_clean(word):
    run(word, "settings.keysCtrl")
    run(word, "settings.keysAlt")
    run(word, "settings.keysCtrl")
    addin = [t for t in word.Templates if t.Name == "SkripsiKit.dotm"][0]
    assert addin.Saved is True            # no "save changes?" prompt on quit
    assert word.NormalTemplate.Saved is True
