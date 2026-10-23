import json

import pytest

from conftest import ROOT, run, vba_documents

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
    assert c["Ctrl+1"] == "heading.1" and c["Alt+G"] == "caption.figure" and "Ctrl+Alt+G" not in c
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


@pytest.mark.parametrize("start", [True, False])
def test_failed_toggle_keeps_the_setting(word, start):
    """Owner report: a rebind Word refused left enabled flipped, so Ctrl+1 stayed dead."""
    run(word, "settings.keysCtrl")
    if not start:
        run(word, "addin.toggle")
    try:
        word.Run("SK_SetFailPoint", "togglebind")
        assert "gagal" in run(word, "addin.toggle")
        assert word.Run("SK_GetSetting", "enabled") is start
    finally:
        word.Run("SK_SetFailPoint", "")
        word.Run("SK_SetSetting", "enabled", True)
        run(word, "settings.keysCtrl")


def test_shortcut_list_text(word):
    run(word, "settings.keysCtrl")
    text = word.Run("SK_ShortcutListText")
    assert "Ctrl+1\t" in text and "BAB" in text


def test_normal_conflict_detected(word):
    word.CustomizationContext = word.NormalTemplate
    word.KeyBindings.Add(1, "FileSave", CTRL + ALT + ord("T"))   # wdKeyCategoryCommand
    try:
        assert "Ctrl+Alt+T" in word.Run("SK_NormalConflicts", "ctrl")
    finally:
        word.CustomizationContext = word.NormalTemplate
        word.FindKey(CTRL + ALT + ord("T")).Clear()
        word.NormalTemplate.Saved = True
        run(word, "settings.keysCtrl")


def test_binding_leaves_addin_and_normal_clean(word):
    run(word, "settings.keysCtrl")
    run(word, "settings.keysAlt")
    run(word, "settings.keysCtrl")
    addin = [t for t in word.Templates if t.Name == "SkripsiKit.dotm"][0]
    assert addin.Saved is True            # no "save changes?" prompt on quit
    assert word.NormalTemplate.Saved is True


def test_key_actions_with_no_document_open(word):
    """Follow-up R29: after an action on a document and closing every document, a key action
    (Gaya Ctrl / Gaya Alt / toggle) must not leave SkripsiKit.dotm open as a document."""
    doc = word.Documents.Add()
    doc.Content.Text = "Pendahuluan"
    doc.Activate()
    run(word, "heading.1")                             # a real action on a document first
    for d in list(word.Documents):
        d.Close(0)
    try:
        for action in ["settings.keysAlt", "settings.keysCtrl", "addin.toggle", "addin.toggle"]:
            run(word, action)
            assert word.Documents.Count == 0, (action, [d.FullName for d in word.Documents])
            names = vba_documents(word)
            assert names == [], (action, names)
            assert not any(n.lower().endswith("skripsikit.dotm") for n in names)
        assert "Buka" in run(word, "sk.ping")
        assert word.Run("SK_GetSetting", "enabled") is True
        addin = [t for t in word.Templates if t.Name == "SkripsiKit.dotm"][0]
        assert addin.Saved is True
        doc = word.Documents.Add()                     # the bindings still work on a new document
        doc.Content.Text = "Pendahuluan"
        doc.Activate()
        assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")
        assert cmd(word, ALT + SHIFT + 48).endswith("SK_K_addin_toggle")
        r = doc.Paragraphs(1).Range
        r.Collapse(1)
        r.Select()
        word.Run("SK_K_heading_1")
        assert doc.Paragraphs(1).Style.NameLocal == doc.Styles(-2).NameLocal
    finally:
        for d in list(word.Documents):
            d.Close(0)
        word.Run("SK_SetSetting", "enabled", True)
        run(word, "settings.keysCtrl")


def test_failed_toggle_resyncs_ribbon(word, new_doc):
    """m4: Office flips the toggle button before the callback runs; when the action fails the ribbon
    must still be invalidated so the button shows the real setting again."""
    doc = new_doc(["x"])
    word.Run("SK_SetSetting", "enabled", "rusak")        # CBool fails inside ToggleAddin
    try:
        n = word.Run("SK_RibbonInvalidations")
        assert "gagal" in run(word, "addin.toggle")      # keyboard path (Alt+Shift+0)
        assert word.Run("SK_RibbonInvalidations") > n
        n = word.Run("SK_RibbonInvalidations")
        word.Run("SK_OnToggle", doc, True)               # ribbon path; the control is not used
        assert "gagal" in word.Run("SK_LastMessage")
        assert word.Run("SK_RibbonInvalidations") >= n + 2   # inner error path + after SK_Run
    finally:
        word.Run("SK_SetSetting", "enabled", True)
        run(word, "settings.keysCtrl")
    n = word.Run("SK_RibbonInvalidations")
    word.Run("SK_OnToggle", doc, False)                  # success path: off, then on again
    word.Run("SK_OnToggle", doc, True)
    assert word.Run("SK_GetSetting", "enabled") is True
    assert word.Run("SK_RibbonInvalidations") >= n + 2
    assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")


def test_toggle_off_message_names_native_shortcuts(word):
    """R33/B6: switched off, Alt+1 is Word's own Quick Access Toolbar button; say so."""
    msg = run(word, "addin.toggle")
    try:
        assert "Quick Access Toolbar" in msg and "Alt+1" in msg
    finally:
        run(word, "addin.toggle")
        assert word.Run("SK_GetSetting", "enabled") is True


def test_deferred_startup_leaves_an_invisible_word_to_its_caller(word):
    """The ribbon load schedules SK_DeferredStartup (AutoExec does not run for -Embedding or /x);
    an automation Word (tests) is invisible and starts SkripsiKit itself."""
    word.Run("SK_ResetStartedFlag")
    try:
        word.Run("SK_DeferredStartup")
        assert word.Run("SK_Started") is False
    finally:
        word.Run("SK_Startup")


def test_first_action_starts_skripsikit(word, new_doc):
    """A ribbon click can come before the deferred start: SK_Run starts SkripsiKit (keys bound)."""
    new_doc(["isi"])
    word.Run("SK_ResetStartedFlag")
    try:
        run(word, "help.shortcuts")
        assert word.Run("SK_Started") is True
        assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")
    finally:
        word.Run("SK_ResetStartedFlag")
        word.Run("SK_Startup")
