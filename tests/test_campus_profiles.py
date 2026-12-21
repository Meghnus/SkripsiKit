import json

import pytest

from conftest import ROOT

CAMPUS = sorted((ROOT / "profiles" / "format").glob("kampus-*.json"))
POSITIONS = {"bottomCenter", "bottomRight", "topRight", "none"}


def test_fourteen_campus_profiles():
    assert len(CAMPUS) == 14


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


# (profile, path, expected resolved value after `extends`)
RESOLVED = [
    # UI
    ("kampus-ui", "page.margin.top", 3), ("kampus-ui", "page.margin.bottom", 3),
    ("kampus-ui", "page.margin.left", 3), ("kampus-ui", "page.margin.right", 3),
    ("kampus-ui", "numbering.preset", "bab-arab"), ("kampus-ui", "numbering.chapterNumber", "arabic"),
    ("kampus-ui", "numbering.chapterLabel", "BAB"), ("kampus-ui", "blockQuote.lineSpacing", 1.5),
    ("kampus-ui", "blockQuote.leftIndent", 1.27),
    # IPB
    ("kampus-ipb", "page.margin.top", 3), ("kampus-ipb", "page.margin.left", 4),
    ("kampus-ipb", "body.lineSpacing", 1), ("kampus-ipb", "body.firstLineIndent", 1.0),
    ("kampus-ipb", "numbering.preset", "ipb"), ("kampus-ipb", "numbering.chapterLabel", ""),
    ("kampus-ipb", "numbering.chapterNumber", "roman"),
    ("kampus-ipb", "numbering.chapterTitleOnNewLine", False),
    ("kampus-ipb", "headings.1.size", 14), ("kampus-ipb", "headings.3.bold", False),
    ("kampus-ipb", "headings.2.bold", True),
    ("kampus-ipb", "pageNumbers.body.position", "topRight"),
    ("kampus-ipb", "pageNumbers.body.chapterFirstPage", "topRight"),
    ("kampus-ipb", "pageNumbers.front.style", "lowerRoman"),
    ("kampus-ipb", "pageNumbers.front.position", "topRight"),        # hlm. 138 butir 3
    ("kampus-binus", "captions.numbering", "sequential"),            # contoh hlm. 15-16
    ("kampus-ub-ft", "captions.align", "left"),                      # hlm. PDF 31-32
    # UGM FIB
    ("kampus-ugm-fib", "body.lineSpacing", 2), ("kampus-ugm-fib", "captions.numbering", "sequential"),
    ("kampus-ugm-fib", "captions.figurePosition", "above"), ("kampus-ugm-fib", "page.margin.left", 4),
    # UPI
    ("kampus-upi", "page.margin.top", 4), ("kampus-upi", "page.margin.left", 4),
    ("kampus-upi", "captions.style", "apa"), ("kampus-upi", "captions.align", "left"),
    ("kampus-upi", "captions.labelBold", True), ("kampus-upi", "captions.numbering", "perChapter"),
    # ITS
    ("kampus-its", "page.margin.top", 3), ("kampus-its", "page.margin.bottom", 2.5),
    ("kampus-its", "page.margin.left", 3), ("kampus-its", "page.margin.right", 2),
    ("kampus-its", "body.lineSpacing", 1), ("kampus-its", "pageNumbers.front.position", "bottomRight"),
    ("kampus-its", "pageNumbers.front.style", "lowerRoman"),
    ("kampus-its", "pageNumbers.body.position", "bottomRight"),
    ("kampus-its", "pageNumbers.body.chapterFirstPage", "bottomRight"),
    # UII PAI
    ("kampus-uii-pai", "body.lineSpacing", 2), ("kampus-uii-pai", "numbering.preset", "huruf"),
    ("kampus-uii-pai", "headings.1.size", 14), ("kampus-uii-pai", "headings.2.size", 12),
    ("kampus-uii-pai", "pageNumbers.body.position", "bottomRight"),
    ("kampus-uii-pai", "pageNumbers.body.chapterFirstPage", "none"),
    # UNAIR FST
    ("kampus-unair-fst", "page.margin.top", 2.5), ("kampus-unair-fst", "page.margin.bottom", 2.5),
    ("kampus-unair-fst", "page.margin.left", 3), ("kampus-unair-fst", "page.margin.right", 2.5),
    ("kampus-unair-fst", "body.firstLineIndent", 1.0), ("kampus-unair-fst", "captions.align", "left"),
    ("kampus-unair-fst", "captions.labelBold", True),
    ("kampus-unair-fst", "pageNumbers.body.position", "bottomCenter"),
    ("kampus-unair-fst", "pageNumbers.body.chapterFirstPage", "none"),
    # UNDIP FPIK
    ("kampus-undip-fpik", "page.margin.left", 4), ("kampus-undip-fpik", "page.margin.right", 3),
    ("kampus-undip-fpik", "body.firstLineIndent", 1.25),
    ("kampus-undip-fpik", "numbering.preset", "bab-arab"),
    ("kampus-undip-fpik", "numbering.chapterNumber", "arabic"),
    ("kampus-undip-fpik", "pageNumbers.front.position", "bottomRight"),
    ("kampus-undip-fpik", "pageNumbers.body.position", "topRight"),
    ("kampus-undip-fpik", "pageNumbers.body.chapterFirstPage", "none"),
    # UB FT
    ("kampus-ub-ft", "page.margin.top", 2.5), ("kampus-ub-ft", "page.margin.left", 3),
    ("kampus-ub-ft", "page.margin.right", 2.5), ("kampus-ub-ft", "page.margin.mirror", True),
    ("kampus-ub-ft", "body.firstLineIndent", 0.75), ("kampus-ub-ft", "bibliography.hanging", 0.75),
    ("kampus-ub-ft", "bibliography.lineSpacing", 1),
    # BINUS
    ("kampus-binus", "page.margin.left", 4), ("kampus-binus", "page.margin.top", 2.5),
    ("kampus-binus", "numbering.preset", "bab-arab"), ("kampus-binus", "numbering.chapterNumber", "arabic"),
    ("kampus-binus", "nonChapterTitle.size", 14), ("kampus-binus", "nonChapterTitle.bold", True),
    # UIN Suka PAI
    ("kampus-uinsuka-pai", "body.lineSpacing", 2), ("kampus-uinsuka-pai", "footnote.size", 10),
    ("kampus-uinsuka-pai", "pageNumbers.body.position", "bottomRight"),
    ("kampus-uinsuka-pai", "pageNumbers.body.chapterFirstPage", "bottomRight"),
    # UM Bandung FAI
    ("kampus-umbandung-fai", "page.margin.top", 2.54), ("kampus-umbandung-fai", "page.margin.left", 2.54),
    ("kampus-umbandung-fai", "page.margin.right", 2.54), ("kampus-umbandung-fai", "page.margin.bottom", 2.54),
    ("kampus-umbandung-fai", "page.margin.gutter", 1), ("kampus-umbandung-fai", "page.margin.mirror", True),
    ("kampus-umbandung-fai", "body.align", "left"), ("kampus-umbandung-fai", "headings.1.size", 14),
    ("kampus-umbandung-fai", "pageNumbers.body.position", "bottomCenter"),
    ("kampus-umbandung-fai", "pageNumbers.body.chapterFirstPage", "bottomCenter"),
    # UNDIP FEB (Edisi 2008)
    ("kampus-undip-feb", "body.lineSpacing", 2),                      # hlm. 10
    ("kampus-undip-feb", "headings.1.size", 14),                      # hlm. 11
    ("kampus-undip-feb", "numbering.chapterNumber", "roman"),         # hlm. 12
    ("kampus-undip-feb", "captions.figurePosition", "above"),         # hlm. 13
    ("kampus-undip-feb", "captions.labelBold", True),                 # contoh hlm. 48-49
    ("kampus-undip-feb", "blockQuote.leftIndent", 1.0),               # hlm. 14: 4 karakter
    ("kampus-undip-feb", "toc.depth", 3),                             # aturan diam; skripsi FEB 2022/2025 memuat 3 tingkat
    ("kampus-undip-feb", "pageNumbers.body.chapterFirstPage", "bottomCenter"),  # hlm. 12
    # UIN SGD Pascasarjana
    ("kampus-uinsgd-pasca", "numbering.preset", "huruf"), ("kampus-uinsgd-pasca", "numbering.chapterNumber", "roman"),
    ("kampus-uinsgd-pasca", "headings.3.case", "title"), ("kampus-uinsgd-pasca", "headings.4.case", "title"),
    ("kampus-uinsgd-pasca", "toc.depth", 2), ("kampus-uinsgd-pasca", "page.headerDistance", 3),
    # one inherited (not overridden) value per profile
    ("kampus-ui", "body.size", 12), ("kampus-ipb", "body.font", "Times New Roman"),
    ("kampus-ugm-fib", "body.size", 12), ("kampus-upi", "body.lineSpacing", 1.5),
    ("kampus-its", "page.paper", "A4"), ("kampus-uii-pai", "page.margin.left", 4),
    ("kampus-unair-fst", "body.lineSpacing", 1.5), ("kampus-undip-fpik", "page.paper", "A4"),
    ("kampus-ub-ft", "body.size", 12), ("kampus-binus", "body.lineSpacing", 1.5),
    ("kampus-uinsuka-pai", "page.margin.left", 4),
    ("kampus-umbandung-fai", "body.lineSpacing", 1.5), ("kampus-uinsgd-pasca", "page.margin.left", 4),
    ("kampus-undip-feb", "page.margin.top", 4),
]


def test_resolved_covers_every_profile():
    assert {r[0] for r in RESOLVED} == {p.stem for p in CAMPUS}


@pytest.mark.parametrize("pid,path,expected", RESOLVED,
                         ids=[f"{r[0]}:{r[1]}" for r in RESOLVED])
def test_resolved_value(word, pid, path, expected):
    got = word.Run("SK_ProfileValue", pid, path)
    assert got == expected


def test_eyd_overrides_shape():
    """Task 11 (P3): `eyd.overrides` of every format profile names shipped rule ids and only lowers
    (off, B, C; never A). Passes with no overrides now; guards the Task 17 (AB-06) and Task 19 (US-08) edits."""
    rules = json.loads((ROOT / "data" / "eyd" / "rules.json").read_text(encoding="utf-8"))
    ids = {r["id"] for r in rules["rules"]}
    for path in sorted((ROOT / "profiles" / "format").glob("*.json")):
        data = json.loads(path.read_text(encoding="utf-8"))
        eyd = data.get("eyd", {})
        assert set(eyd) <= {"overrides"}, path.name
        for rid, val in eyd.get("overrides", {}).items():
            assert rid in ids, f"{path.name}: unknown rule {rid}"
            assert val in {"off", "B", "C"}, f"{path.name}: {rid}={val!r}"
