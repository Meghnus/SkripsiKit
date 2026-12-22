"""Static checks for the busy feedback (owner report 2026-11-27): SkripsiKit's long actions must not
make a visible Word look frozen, and quiet mode must show nothing. The Word-driven behaviour is
covered by the controller's tests; these read the VBA sources only."""

import json
import re

from conftest import ROOT

VBA = ROOT / "src" / "vba"
LANG = ROOT / "profiles" / "lang"

# action id -> status-bar message key; SK_Run wraps exactly these (the page-number generator runs
# from its form and wraps itself in SK_PageGen)
WRAPPED = {
    "toc.insert": "msg.busy.toc",
    "fields.update": "msg.busy.fields",
    "page.autoChapter": "msg.busy.autoChapter",
    "export.pdf": "msg.busy.pdf",
}

# more long actions (single Case lines or grouped Cases): action -> key
MORE_WRAPPED = {
    "list.figures": "msg.busy.lists", "list.tables": "msg.busy.lists", "list.appendices": "msg.busy.lists",
    "list.custom": "msg.busy.lists", "numbering.update": "msg.busy.numbering",
    "biblio.format": "msg.busy.biblio", "format.check": "msg.busy.format",
    "page.roman": "msg.busy.pagemark", "page.arabicChapter": "msg.busy.pagemark",
    "page.romanUpperOutside": "msg.busy.pagemark", "page.togglePosition": "msg.busy.pagemark",
    "page.clear": "msg.busy.pagemark", "page.continue": "msg.busy.pagemark", "page.restart": "msg.busy.pagemark",
    "page.landscape": "msg.busy.landscape", "page.portrait": "msg.busy.landscape",
}

BUSY_KEYS = (["msg.busy.wait"] + sorted(WRAPPED.values()) + ["msg.busy.pagegen", "msg.busy.same", "msg.busy.remap", "msg.busy.setup"]
             + sorted(set(MORE_WRAPPED.values())))


def src(name):
    return (VBA / name).read_text(encoding="ascii")


def proc(text, name):
    """Body of the procedure with this exact name, Sub or Function."""
    m = re.search(rf"(?:Public |Private )?(?:Sub|Function) {name}\((?:.|\n)*?\nEnd (?:Sub|Function)", text)
    assert m, name
    return m.group(0)


def test_busy_module_shape():
    raw = (VBA / "modBusy.bas").read_bytes()
    assert raw.count(b"\r\n") == raw.count(b"\n")            # CRLF throughout, like the other modules
    text = raw.decode("ascii")
    assert "Option Explicit" in text
    # module-level variables before any procedure (VBA compile error otherwise)
    first_proc = text.index("Public Sub BusyStart")
    assert text.index("Public gSkBusy As Boolean") < first_proc
    assert text.index("Private mDepth As Long") < first_proc


def test_busy_shows_nothing_when_quiet():
    text = src("modBusy.bas")
    for name in ("BusyStart", "BusyEnd"):
        body = proc(text, name)
        assert "On Error Resume Next" in body                 # feedback never breaks the action
        assert "If SK_IsQuiet() Then Exit Sub" in body
        assert "DoEvents" not in body
    start = proc(text, "BusyStart")
    assert start.index("If SK_IsQuiet() Then Exit Sub") < start.index("System.Cursor = wdCursorWait")
    assert start.index("If SK_IsQuiet() Then Exit Sub") < start.index("Application.StatusBar = T(msgKey)")
    end = proc(text, "BusyEnd")
    assert end.index("If SK_IsQuiet() Then Exit Sub") < end.index("System.Cursor = wdCursorNormal")
    assert end.index("If SK_IsQuiet() Then Exit Sub") < end.index('Application.StatusBar = ""')
    assert "If mDepth > 0 Then Exit Sub" in end               # nesting: only the last BusyEnd restores


def test_breathe_only_when_not_quiet():
    body = proc(src("modBusy.bas"), "BusyBreathe")
    assert body.index("If SK_IsQuiet() Then Exit Sub") < body.index("DoEvents")
    assert "If i Mod 100 <> 0 Then Exit Sub" in body


def test_sk_run_refuses_other_commands_while_busy():
    run_body = proc(src("modDispatch.bas"), "SK_Run")
    assert "If NeedsDocument(actionId) And gSkBusy Then" in run_body
    assert 'T("msg.busy.wait")' in run_body
    # the flag is only raised after the check: the wrapped action never refuses itself
    assert run_body.index("And gSkBusy Then") < run_body.index("BusyStart busyKey")


def test_sk_run_wraps_the_long_actions_with_busy_end_on_all_paths():
    text = src("modDispatch.bas")
    run_body = proc(text, "SK_Run")
    assert run_body.index("busyKey = BusyMessageKey(actionId)") < run_body.index("BusyStart busyKey")
    assert run_body.index("BusyStart busyKey") < run_body.index("Route actionId")
    # Done is the first thing after Route and the Fail path ends in Resume Done: BusyEnd on every exit
    assert re.search(r"Route actionId\s*\r?\nDone:\s*\r?\n\s*If busyOn Then BusyEnd", run_body)
    assert "Resume Done" in run_body
    # nothing between BusyStart and Route can leave the procedure without passing Done
    between = run_body[run_body.index("BusyStart busyKey"):run_body.index("Route actionId")]
    assert "Exit Sub" not in between
    keys = proc(text, "BusyMessageKey")
    for action, key in WRAPPED.items():
        assert f'Case "{action}": BusyMessageKey = "{key}"' in keys
    # every wrapped action is really routed
    route = proc(text, "Route")
    for action in WRAPPED:
        assert f'"{action}"' in route


def test_more_long_actions_are_wrapped_and_routed():
    text = src("modDispatch.bas")
    keys = proc(text, "BusyMessageKey").replace(" _\n", " ")        # grouped Cases continue on the next line
    route = proc(text, "Route")
    for action, key in MORE_WRAPPED.items():
        at = keys.index(f'"{action}"')                          # the assignment after its Case line(s)
        # the first assignment after the action's Case line(s) is its key
        got = re.search(r'BusyMessageKey = "([^"]+)"', keys[at:]).group(1)
        assert got == key, action
        assert f'"{action}"' in route, action


def test_remap_commit_is_busy_and_breathes():
    text = src("modRemap.bas")
    body = proc(text, "RemapCommit")
    assert body.index('BusyStart "msg.busy.remap"') < body.index("RemapApply doc, items")
    assert body.count("BusyEnd") == 2                         # normal and error path
    assert "BusyBreathe" in proc(text, "RemapApply")


def test_setup_wraps_itself():
    body = proc(src("modDispatch.bas"), "SK_ApplySetupSafe")
    assert body.index('BusyStart "msg.busy.setup"') < body.index("SetDocSpec ActiveDocument, spec")
    assert "If busyOn Then BusyEnd" in body.split("Done:")[1].split("Fail:")[0]     # Done is also the Fail path
    assert "Resume Done" in body


def test_pagegen_wraps_itself():
    body = proc(src("modPageNum.bas"), "SK_PageGen")
    assert body.index('BusyStart "msg.busy.pagegen"') < body.index("PageGen(startIndex")
    assert "BusyEnd" in body.split("Done:")[1]                # Done is also the Fail path (Resume Done)
    assert "Resume Done" in body


def test_no_wdWithInTable_in_whole_document_loops():
    # modPageNum keeps Range.Information(wdWithInTable): Tables.Count there broke a page mark next to a
    # table (test_pagemarks::test_toggle_position_keeps_a_chapter_pattern, -1 instead of 3); its checks
    # run per section start, not over every paragraph
    for name in ("modLandscape.bas",):
        text = src(name)
        code = "\n".join(re.sub(r"'.*$", "", ln) for ln in text.splitlines())   # comments may name it
        assert "Information(wdWithInTable)" not in code, name
        assert re.search(r"\.Tables\.Count [<>=]+ 0", code), name


def test_breathing_in_the_whole_document_loops():
    pagenum = src("modPageNum.bas")
    for name in ("SyncCoverTitles", "RecomputePageNumbers", "PageGen", "PageReset"):
        assert "BusyBreathe" in proc(pagenum, name), name
    # chapter / title lists come from a Find per style (StyleParagraphs), which breathes itself
    assert "BusyBreathe" in proc(src("modHeadings.bas"), "StyleParagraphs")
    toc = src("modTOC.bas")
    for name in ("UpdateFieldsIn", "BlankEmptyCaptionLists"):
        assert "BusyBreathe" in proc(toc, name), name
    landscape = src("modLandscape.bas")
    for name in ("TagPieces", "LandscapeNumbers", "LandscapeSuspend", "LandscapeResume", "LandscapeParts"):
        assert "BusyBreathe" in proc(landscape, name), name


def test_busy_keys_exist_in_both_languages():
    for lang in ("id", "en"):
        table = json.loads((LANG / f"{lang}.json").read_text(encoding="utf-8"))
        for key in BUSY_KEYS:
            assert table.get(key, "").strip(), (lang, key)


def test_update_all_fields_keeps_its_declarations():
    text = src("modTOC.bas")
    body = proc(text, "UpdateAllFields")
    for name in ("skipped", "failed", "wasUpd", "n"):
        assert re.search(rf"Dim [^\n]*\b{name} As ", body), name
    one = proc(text, "UpdateFieldsIn")                        # the per-field loop lives here now
    for name in ("f", "ok"):
        assert re.search(rf"Dim [^\n]*\b{name} As ", one), name
