"""Every format profile (Umum, each campus, each Mode Tugas type): title spacing, the gaps around titles and
the title text position, checked against a reference computed here from the profile JSON.

Owner rule (2026-11-28, docs/research/pedoman/rekonsiliasi.md "Spasi judul dan jarak judul ke teks"): a title
and its gaps follow the body spacing unless the guide states a value. A stated gap of N spasi adds
(N - line spacing of the paragraph above) x 1.15 x body size, never below 0, in half points. A title that
opens a page has no space before. A decimal title's text lines up with the body first-line indent when the
number fits with 0.25 cm to spare.
"""
import copy
import json

import pytest

from conftest import ROOT, cm

FORMAT_DIR = ROOT / "profiles" / "format"
PROFILES = sorted(p.stem for p in FORMAT_DIR.glob("*.json"))
DECIMAL = {"desimal", "bab-arab", "ipb"}
NEED = {2: 0.78, 3: 1.1, 4: 1.41}
FIXED = {2: 1.0, 3: 1.25, 4: 1.5}


def _merge(base, over):
    out = copy.deepcopy(base)
    for k, v in over.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def _resolve(pid):
    data = json.loads((FORMAT_DIR / f"{pid}.json").read_text(encoding="utf-8"))
    parent = data.get("extends")
    return _merge(_resolve(parent), data) if parent else data


def _gap(node, side, above, body_lines, size):
    if f"space{side}" in node:
        return float(node[f"space{side}"])
    extra = (node.get(f"gap{side}", body_lines) - above) * 1.15 * size
    return round(max(extra, 0) * 2) / 2


def _expected(prof):
    body = prof["body"]
    lines, size = body.get("lineSpacing", 1.5), body.get("size", 12)
    out = {}
    for n in (1, 2, 3, 4):
        h = prof["headings"].get(str(n), {})
        t = h.get("lineSpacing", lines)
        before = h.get("spaceBefore", 0) if h.get("pageBreakBefore", False) else _gap(h, "Before", lines, lines, size)
        out[-1 - n] = (t, before, _gap(h, "After", t, lines, size))
    for name in ("nonChapterTitle", "subtitle"):
        h = prof.get(name, {})
        t = h.get("lineSpacing", lines)
        out[name] = (t, 0.0 if name == "nonChapterTitle" else None, _gap(h, "After", t, lines, size))
    return out


def _lines_of(pf):
    rule = pf.LineSpacingRule
    if rule == 0:
        return 1.0
    if rule == 1:
        return 1.5
    if rule == 2:
        return 2.0
    assert rule == 5, f"unexpected line spacing rule {rule}"
    return round(pf.LineSpacing / 12, 2)


def _text_pos(prof, level):
    preset = prof["numbering"].get("preset", "desimal")
    if preset in ("huruf", "angka"):
        return round(0.63 * (level - 2) + 0.63, 2)
    pos = FIXED[level]
    if prof["body"].get("firstLineIndent", 1.27) >= NEED[level]:
        pos = prof["body"]["firstLineIndent"]
    return pos


@pytest.mark.parametrize("pid", PROFILES)
def test_profile_title_spacing(word, new_doc, pid):
    prof = _resolve(pid)
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": pid, "presets": {}, "overrides": {}}))
    styles = {-2: doc.Styles(-2), -3: doc.Styles(-3), -4: doc.Styles(-4), -5: doc.Styles(-5),
              "nonChapterTitle": doc.Styles("SK Judul Non-Bab"), "subtitle": doc.Styles("SK Subjudul")}
    bad = []
    for key, (t, before, after) in _expected(prof).items():
        pf = styles[key].ParagraphFormat
        got = (_lines_of(pf), pf.SpaceBefore, pf.SpaceAfter)
        want = (round(t, 2), pf.SpaceBefore if before is None else before, after)
        if got != want:
            bad.append(f"{key}: got {got}, want {want}")
    assert not bad, f"{pid}: " + "; ".join(bad)


@pytest.mark.parametrize("pid", [p for p in PROFILES
                                 if _resolve(p)["numbering"].get("preset", "desimal") != "tanpa-nomor"])
def test_profile_title_text_position(word, new_doc, pid):
    prof = _resolve(pid)
    doc = new_doc(["x"])
    word.Run("SK_ApplySetup", json.dumps({"base": pid, "presets": {}, "overrides": {}}))
    lt = doc.Styles(-3).ListTemplate
    got = tuple(round(lt.ListLevels(i).TextPosition / cm(1), 2) for i in (2, 3, 4))
    want = tuple(round(_text_pos(prof, i), 2) for i in (2, 3, 4))
    assert got == want, f"{pid}: got {got}, want {want}"
