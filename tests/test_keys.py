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


# ---- Task 29: the Periksa EYD shortcut (P11, Spike 1) -------------------------------------------

SPIKE1 = ["Ctrl+F7", "Ctrl+Alt+F8", "Ctrl+Alt+J", "Ctrl+Alt+B"]
EYD_STUB = "SK_K_eyd_check"


def code(keys):
    mods = {"Ctrl": CTRL, "Alt": ALT, "Shift": SHIFT}
    parts = keys.split("+")
    key = parts[-1]
    k = 111 + int(key[1:]) if key.startswith("F") and key[1:].isdigit() else ord(key.upper())
    return sum(mods[p] for p in parts[:-1]) + k


def eyd_cmd(word, keys):
    return cmd(word, code(keys))


def _setting(word, name):
    return json.loads(word.Run("SK_EYD_Setting", name))


@pytest.fixture
def eydkeys(word):
    """settings.json and the temp-home eyd-shortcut.json are restored, fakes cleared and the ctrl profile
    bound again afterwards, so the next test sees the shipped pick (Ctrl+F7)."""
    from pathlib import Path
    home = Path(word.Run("SK_HomeDir"))
    settings = home / "settings.json"
    old = settings.read_bytes() if settings.exists() else None
    override = home / "profiles" / "keys" / "eyd-shortcut.json"

    class K:
        w = word

        @staticmethod
        def candidates(cands):
            override.parent.mkdir(parents=True, exist_ok=True)
            override.write_text(json.dumps({"name": "Uji", "nameEn": "Test", "candidates": cands,
                                            "avoid": ["Alt+Shift+*", "Ctrl+Alt+Shift+*", "Ctrl+Alt+E"]}),
                                encoding="utf-8")
            word.Run("SK_InvalidateCaches")

        @staticmethod
        def fresh(profile="settings.keysCtrl"):
            """No user choice and no earlier auto pick, then bind the profile."""
            word.Run("SK_EYD_SetSetting", "shortcut", '""')
            word.Run("SK_EYD_SetSetting", "shortcutChosen", '""')
            run(word, profile)

    yield K
    override.unlink(missing_ok=True)
    word.Run("SK_EYD_SetFakeAltGr", "")
    word.Run("SK_EYD_SetFakeNative", "")
    if old is None:
        settings.unlink(missing_ok=True)
    else:
        settings.write_bytes(old)
    word.Run("SK_ReloadSettings")
    word.Run("SK_InvalidateCaches")
    run(word, "settings.keysCtrl")


def test_shipped_candidates_match_spike1():
    data = profile("eyd-shortcut")
    assert data["candidates"] == SPIKE1
    assert data["name"] and data["nameEn"] and data["nameEn"] != data["name"]
    for rejected in ("Ctrl+Alt+F7", "Ctrl+Shift+F8", "Ctrl+Alt+W", "Ctrl+Alt+Q", "Ctrl+Alt+X", "Ctrl+Alt+E"):
        assert rejected not in data["candidates"]
    assert {"Alt+Shift+*", "Ctrl+Alt+Shift+*", "Ctrl+Alt+E"} <= set(data["avoid"])


def test_eyd_candidates_not_in_profiles():
    """No EYD key in the shipped profiles (P11); no candidate equals a profile key."""
    for name in ("ctrl", "alt"):
        binds = profile(name)["bindings"]
        assert not {b["keys"] for b in binds} & set(profile("eyd-shortcut")["candidates"]), name
        assert not any(b["action"].startswith("eyd.") for b in binds), name


@pytest.mark.parametrize("prof", ["settings.keysCtrl", "settings.keysAlt"])
def test_eyd_shortcut_is_first_free_candidate(word, eydkeys, prof):
    eydkeys.candidates(["Ctrl+B", SPIKE1[0]])
    eydkeys.fresh(prof)
    assert eyd_cmd(word, "Ctrl+B") == "Bold"                       # native, skipped
    assert eyd_cmd(word, SPIKE1[0]).endswith(EYD_STUB)
    assert _setting(word, "shortcutChosen") == SPIKE1[0]
    assert word.Run("SK_EYD_BoundKey") == SPIKE1[0]


def test_eyd_shortcut_avoids_alt_shift_and_ctrl_alt_e(word, eydkeys):
    cands = ["Alt+Shift+E", "Ctrl+Alt+E", "Ctrl+Alt+Shift+K"]
    eydkeys.candidates(cands)
    eydkeys.fresh()
    for k in cands:
        assert not eyd_cmd(word, k).endswith(EYD_STUB), k
        assert word.Run("SK_EYD_KeyUsable", k, "ctrl") is False, k
    assert word.Run("SK_EYD_BoundKey") == ""
    assert _setting(word, "shortcutChosen") == ""


def test_eyd_shortcut_skips_altgr(word, eydkeys):
    eydkeys.candidates(["Ctrl+Alt+Q", SPIKE1[0]])
    word.Run("SK_EYD_SetFakeAltGr", "Q")
    eydkeys.fresh()
    assert not eyd_cmd(word, "Ctrl+Alt+Q").endswith(EYD_STUB)
    assert word.Run("SK_EYD_BoundKey") == SPIKE1[0]
    word.Run("SK_EYD_SetFakeAltGr", "")
    assert word.Run("SK_EYD_IsAltGrChar", ord("J")) is False       # US / Indonesian layouts: no AltGr J


@pytest.mark.parametrize("prof", ["settings.keysCtrl", "settings.keysAlt"])
def test_shipped_first_candidate_binds_when_free(word, eydkeys, prof):
    eydkeys.fresh(prof)
    assert word.Run("SK_EYD_SeenCommand", SPIKE1[0]) == ""            # FindKey after ClearBindings
    assert eyd_cmd(word, SPIKE1[0]).endswith(EYD_STUB)
    assert _setting(word, "shortcutChosen") == SPIKE1[0]


def _log(word):
    from pathlib import Path
    p = Path(word.Run("SK_HomeDir")) / "log.txt"
    return p.read_text(encoding="utf-8", errors="replace") if p.exists() else ""


def test_shipped_list_walks_to_next_when_taken_or_altgr(word, eydkeys, new_doc):
    word.Run("SK_EYD_SetFakeNative", "Ctrl+F7")
    eydkeys.fresh()
    assert word.Run("SK_EYD_BoundKey") == "Ctrl+Alt+F8"
    word.Run("SK_EYD_SetFakeNative", "Ctrl+F7|Ctrl+Alt+F8")
    word.Run("SK_EYD_SetFakeAltGr", "J")
    eydkeys.fresh()
    assert word.Run("SK_EYD_BoundKey") == "Ctrl+Alt+B"
    assert eyd_cmd(word, "Ctrl+Alt+B").endswith(EYD_STUB)
    word.Run("SK_EYD_SetFakeAltGr", "JB")
    before = _log(word).count("WARN EYD shortcut: no free candidate")
    eydkeys.fresh()
    assert word.Run("SK_EYD_BoundKey") == ""
    assert _setting(word, "shortcutChosen") == ""
    for k in SPIKE1:
        assert not eyd_cmd(word, k).endswith(EYD_STUB), k
    assert _log(word).count("WARN EYD shortcut: no free candidate") == before + 1
    assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")          # the profile itself is bound
    new_doc(["Data dimana diolah."])                                 # the ribbon way in still works
    assert word.Run("SK_RibbonLabel", "bEyd") == json.loads(
        (ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))["ribbon.bEyd.label"]
    word.Run("SK_RibbonPress", "bEyd", "eyd.check", True)
    assert "Periksa EYD selesai" in word.Run("SK_LastMessage")


def test_user_shortcut_overrides_and_none(word, eydkeys):
    eydkeys.fresh()
    assert word.Run("SK_EYD_BoundKey") == SPIKE1[0]
    assert word.Run("SK_EYD_SetShortcut", SPIKE1[1]) == SPIKE1[1]
    assert _setting(word, "shortcut") == SPIKE1[1]
    assert eyd_cmd(word, SPIKE1[1]).endswith(EYD_STUB)
    assert "SK_K_" not in eyd_cmd(word, SPIKE1[0])                  # the old key is Word's own again
    assert word.Run("SK_EYD_SetShortcut", "Ctrl+B") == SPIKE1[0]     # not usable: WARN, back to the auto pick
    assert word.Run("SK_EYD_SetShortcut", "-") == ""
    for k in SPIKE1[:2]:
        assert "SK_K_" not in eyd_cmd(word, k), k
    rows = word.Run("SK_ShortcutListText")
    assert f"{SPIKE1[0]}\t" not in rows
    assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")


def test_eyd_key_row_in_shortcut_list(word, eydkeys):
    """F17: the bound EYD key sits right after the addin.toggle row, before the keyless rows."""
    eydkeys.fresh()
    rows = [r for r in word.Run("SK_ShortcutListText").split("\n") if r]
    keys = [r.split("\t")[0] for r in rows]
    i = keys.index("Alt+Shift+0")
    assert keys[i + 1] == SPIKE1[0]
    assert rows[i + 1].split("\t")[1] == word.Run("ActionLabel", "eyd.check")


def test_disabled_addin_binds_no_eyd_key(word, eydkeys):
    eydkeys.fresh()
    run(word, "addin.toggle")
    try:
        assert not eyd_cmd(word, SPIKE1[0]).endswith(EYD_STUB)
        assert word.Run("SK_EYD_BoundKey") == ""
    finally:
        run(word, "addin.toggle")
    assert eyd_cmd(word, SPIKE1[0]).endswith(EYD_STUB)


# ---- Task 29 review fix round 1 ------------------------------------------------------------------

def _lang_id(key):
    return json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))[key]


def test_readonly_settings_keep_the_bound_key(word, eydkeys):
    """I1: the pick is bound first; a settings.json that cannot be written costs only the save (WARN)."""
    import os
    import stat
    from pathlib import Path
    settings = Path(word.Run("SK_HomeDir")) / "settings.json"
    word.Run("SK_EYD_SetSetting", "shortcut", '""')
    word.Run("SK_EYD_SetSetting", "shortcutChosen", '""')
    before = settings.read_bytes()
    log_before = _log(word).count(f"WARN EYD shortcut: pick {SPIKE1[0]} not saved err=")
    os.chmod(settings, stat.S_IREAD)
    try:
        word.Run("BindProfile", "ctrl")
        assert word.Run("SK_EYD_BoundKey") == SPIKE1[0]
        assert eyd_cmd(word, SPIKE1[0]).endswith(EYD_STUB)
        assert cmd(word, CTRL + 49).endswith("SK_K_heading_1")
        assert settings.read_bytes() == before
        assert _log(word).count(f"WARN EYD shortcut: pick {SPIKE1[0]} not saved err=") == log_before + 1
    finally:
        os.chmod(settings, stat.S_IWRITE | stat.S_IREAD)


def test_damaged_settings_are_not_overwritten_by_the_pick(word, eydkeys):
    """M7: while settings.json is damaged (defaults in use) the pick is bound but not saved."""
    from pathlib import Path
    settings = Path(word.Run("SK_HomeDir")) / "settings.json"
    settings.write_bytes(b"{kaputt")
    word.Run("SK_ReloadSettings")
    word.Run("BindProfile", "ctrl")
    assert word.Run("SK_EYD_BoundKey") == SPIKE1[0]
    assert settings.read_bytes() == b"{kaputt"
    assert "not saved (settings.json damaged" in _log(word)


def test_refused_key_moves_to_the_next_candidate(word, eydkeys):
    """M3: a usable key Word refuses to bind (err 5346) does not end the search."""
    word.Run("SK_EYD_SetFakeRefuse", SPIKE1[0])
    eydkeys.fresh()
    assert word.Run("SK_EYD_BoundKey") == SPIKE1[1]
    assert _setting(word, "shortcutChosen") == SPIKE1[1]
    word.Run("SK_EYD_SetFakeRefuse", SPIKE1[1])                     # the user key and the stored pick refused
    assert word.Run("SK_EYD_SetShortcut", SPIKE1[1]) == SPIKE1[0]
    assert _setting(word, "shortcutChosen") == SPIKE1[0]
    word.Run("SK_EYD_SetFakeRefuse", "")


def test_saved_key_while_off_applies_on_switch_on(word, eydkeys):
    """M2: with SkripsiKit off, Simpan says the key applies when it is switched on (not "no shortcut")."""
    eydkeys.fresh()
    run(word, "addin.toggle")
    try:
        word.Run("SK_ClearLastMessage")
        assert word.Run("EydSaveShortcut", SPIKE1[1], True) == ""
        msg = word.Run("SK_LastMessage")
        assert _lang_id("msg.eyd.keyLater").replace("{0}", SPIKE1[1]) in msg
        assert _lang_id("msg.eyd.keyNone") not in msg
    finally:
        run(word, "addin.toggle")
    assert word.Run("SK_GetSetting", "enabled") is True
    assert word.Run("SK_EYD_BoundKey") == SPIKE1[1]
