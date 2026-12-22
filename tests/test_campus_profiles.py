import json
import re

import pytest

from conftest import ROOT

CAMPUS = sorted((ROOT / "profiles" / "format").glob("kampus-*.json"))
OUTER = {"outside", "outsideBottom"}                 # odd pages right, even pages left: top / bottom
POSITIONS = {"bottomCenter", "bottomRight", "topRight", "none"} | OUTER


PAPERS = {"a4", "letter", "legal", "a5", "b5", "kuarto", "f4"}


def test_campus_profiles_exist():
    assert len(CAMPUS) >= 14


@pytest.mark.parametrize("path", sorted((ROOT / "profiles" / "format").glob("*.json")), ids=lambda p: p.stem)
def test_paper_and_keywords_shape(path):
    """page.paper is one ApplyPageSetup knows; keywords (optional) is a list of lowercase words."""
    data = json.loads(path.read_text(encoding="utf-8"))
    paper = data.get("page", {}).get("paper")
    assert paper is None or paper.lower() in PAPERS
    kw = data.get("keywords")
    if kw is not None:
        assert isinstance(kw, list) and kw
        assert all(isinstance(k, str) and k and k == k.lower().strip() for k in kw)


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
    # a chapter's first page has one header for both sides, so it takes the outer side only with the body;
    # an outer front-matter number needs a two-sided body (FrontPosition in modPageNum)
    body, front = pn.get("body", {}), pn.get("front", {})
    if body.get("chapterFirstPage") in OUTER:
        assert body["chapterFirstPage"] == body.get("position")
    if front.get("position") in OUTER:
        assert front["position"] == body.get("position")
    # optional practice label: only "terbukti" (>= 10 measured repository theses; paper, margins, font, spacing,
    # chapter and subchapter titles, captions and page numbers all measured, each matching in >= 90% of them)
    pr = data.get("practice")
    if pr is not None:
        assert set(pr) == {"verdict", "theses", "years", "checked"}
        assert pr["verdict"] == "terbukti"
        assert isinstance(pr["theses"], int) and not isinstance(pr["theses"], bool) and pr["theses"] >= 10
        assert re.fullmatch(r"\d{4}(-\d{4})?", pr["years"]) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", pr["checked"])


def _flat(d: dict, prefix: str = "") -> dict:
    out = {}
    for k, v in d.items():
        if isinstance(v, dict):
            out.update(_flat(v, f"{prefix}{k}."))
        else:
            out[prefix + k] = v
    return out


LANG = {lang: json.loads((ROOT / "profiles" / "lang" / f"{lang}.json").read_text(encoding="utf-8"))
        for lang in ("id", "en")}
FREE_TEXT = {"body.font", "page.paper", "numbering.chapterLabel"}      # shown as written, no value key


@pytest.mark.parametrize("path", CAMPUS, ids=lambda p: p.stem)
def test_repo_practice_shape(path):
    """Optional "repoPractice" ("Ikuti praktik repositori" in Setup): >= 10 measured repository theses, years,
    check date, and values = known dotted profile paths whose measured value differs from the guideline;
    each path (and each worded value) has its hint text in both languages."""
    data = json.loads(path.read_text(encoding="utf-8"))
    rp = data.get("repoPractice")
    if rp is None:
        return
    assert set(rp) == {"theses", "years", "checked", "values"}
    assert isinstance(rp["theses"], int) and not isinstance(rp["theses"], bool) and rp["theses"] >= 10
    assert re.fullmatch(r"\d{4}(-\d{4})?", rp["years"]) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", rp["checked"])
    assert isinstance(rp["values"], dict) and rp["values"]
    umum = json.loads((ROOT / "profiles" / "format" / "umum.json").read_text(encoding="utf-8"))
    guideline = {**_flat(umum), **_flat({k: v for k, v in data.items() if k != "repoPractice"})}
    for key, value in rp["values"].items():
        assert key in guideline, key
        kinds = {type(value), type(guideline[key])}
        assert len(kinds) == 1 and kinds <= {str, int, float, bool} or kinds <= {int, float}, key
        assert value != guideline[key], f"{key}: same as the guideline"
        if key.startswith("pageNumbers.") and key.endswith(("position", "chapterFirstPage")):
            assert value in POSITIONS, key
        for lang in ("id", "en"):
            assert f"repoPractice.path.{key}" in LANG[lang], (lang, key)
            if isinstance(value, bool):
                assert f"repoPractice.value.{str(value).lower()}" in LANG[lang]
            elif isinstance(value, str) and key not in FREE_TEXT:
                assert f"repoPractice.value.{value}" in LANG[lang], (lang, value)


def test_every_position_has_its_labels():
    """The outer positions read well wherever a position is named: repository practice hint, page-number
    messages and form (both languages), the campus pages of the site."""
    import gen_site_pages
    for value in POSITIONS:
        assert value in gen_site_pages.POS, value
        for lang in LANG.values():
            assert f"repoPractice.value.{value}" in lang, value
            assert f"form.frmPageNum.pos.{value}" in lang, value
            assert value == "none" or f"msg.page.pos.{value}" in lang, value


@pytest.mark.parametrize("path", CAMPUS, ids=lambda p: p.stem)
def test_profile_resolves_in_word(word, path):
    pid = path.stem
    font = json.loads(path.read_text(encoding="utf-8")).get("body", {}).get("font", "Times New Roman")
    assert word.Run("SK_ProfileValue", pid, "body.font") == font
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
    ("kampus-ipb", "pageNumbers.body.position", "outside"),          # hlm. 138 butir 3, revisi 4 Sep 2020
    ("kampus-ipb", "pageNumbers.body.chapterFirstPage", "outside"),
    ("kampus-ipb", "pageNumbers.front.style", "lowerRoman"),
    ("kampus-ipb", "pageNumbers.front.position", "outside"),         # hlm. 138 butir 3-4
    ("kampus-ipb", "page.margin.mirror", True),
    ("kampus-binus", "pageNumbers.body.position", "outside"),        # hlm. 7
    ("kampus-binus", "pageNumbers.body.chapterFirstPage", "bottomCenter"),
    ("kampus-binus", "pageNumbers.front.position", "bottomCenter"),  # hlm. 6
    ("kampus-binus", "page.margin.mirror", True),
    ("kampus-ub-ft", "pageNumbers.body.position", "outside"),        # hlm. PDF 25 (4.1.6)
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
    # ---- campus and faculty profiles added 2026-12 (pages: docs/research/pedoman/<id>.md) ----
    # Atma Jaya - Fakultas Bisnis dan Inovasi Sosial
    ("kampus-atmajaya-fbis", "body.font", "Arial"),                     # PDF 72 (hlm. 68)
    ("kampus-atmajaya-fbis", "body.lineSpacing", 2),                    # PDF 72 (hlm. 68)
    ("kampus-atmajaya-fbis", "headings.1.size", 14),                    # PDF 73 (hlm. 69)
    # Gunadarma - Fakultas Ekonomi
    ("kampus-gunadarma-feb", "headings.1.size", 14),                    # PDF 27 (hlm. 26)
    ("kampus-gunadarma-feb", "page.footerDistance", 2),                 # PDF 27 (hlm. 26)
    ("kampus-gunadarma-feb", "blockQuote.leftIndent", 1.78),            # PDF 28 (hlm. 27)
    # Gunadarma - Fakultas Ilmu Komunikasi
    ("kampus-gunadarma-fikom", "headings.1.size", 14),                  # PDF 8 (hlm. 8)
    ("kampus-gunadarma-fikom", "page.footerDistance", 2),               # PDF 8 (hlm. 8)
    # Mercu Buana (pedoman universitas)
    ("kampus-mercubuana", "page.margin.top", 3),                        # PDF 14 (hlm. 6)
    ("kampus-mercubuana", "pageNumbers.body.position", "bottomRight"),  # PDF 15 (hlm. 7); a thesis is one-sided
    ("kampus-mercubuana", "pageNumbers.body.chapterFirstPage", "bottomCenter"),
    ("kampus-mercubuana", "pageNumbers.front.position", "bottomRight"),
    ("kampus-telkom-feb", "pageNumbers.body.position", "outside"),      # PDF 48 (hlm. 48)
    ("kampus-mercubuana", "page.footerDistance", 2),                    # PDF 15 (hlm. 7)
    # Telkom University - Fakultas Ekonomi dan Bisnis
    ("kampus-telkom-feb", "numbering.preset", "bab-arab"),              # PDF 51 (hlm. 51)
    ("kampus-telkom-feb", "page.margin.mirror", True),                  # PDF 48 (hlm. 48)
    ("kampus-telkom-feb", "captions.lineSpacing", 1.5),                 # PDF 49 (hlm. 49)
    # Telkom University - FKB Prodi Administrasi Bisnis
    ("kampus-telkom-fkb", "page.margin.top", 3),                        # PDF 31 (hlm. 24)
    ("kampus-telkom-fkb", "headings.1.size", 14),                       # PDF 31 (hlm. 24)
    ("kampus-telkom-fkb", "page.margin.right", 2.5),                    # PDF 31 (hlm. 24)
    # Trisakti - Fakultas Ekonomi dan Bisnis
    ("kampus-trisakti-feb", "body.lineSpacing", 2),                     # PDF 19 (hlm. 12)
    ("kampus-trisakti-feb", "page.margin.right", 2.5),                  # PDF 20 (hlm. 13)
    ("kampus-trisakti-feb", "headings.3.case", "title"),                # PDF 20 (hlm. 13)
    ("kampus-trisakti-feb", "headings.2.align", "center"),              # PDF 20 (hlm. 13): "subbab ditulis simetris di tengah"
    # UAD - FEB Prodi Akuntansi
    ("kampus-uad-feb-akuntansi", "body.lineSpacing", 2),                # hlm. 11
    ("kampus-uad-feb-akuntansi", "headings.1.size", 14),                # hlm. 11
    # UAD - Fakultas Hukum
    ("kampus-uad-fh", "body.lineSpacing", 2),                           # hlm. 18
    ("kampus-uad-fh", "numbering.preset", "huruf"),                     # hlm. 20
    ("kampus-uad-fh", "body.firstLineIndent", 1.0),                     # hlm. 19
    # UAD - FTI Prodi Informatika
    ("kampus-uad-fti-informatika", "body.font", "Calibri"),             # hlm. 13
    ("kampus-uad-fti-informatika", "page.margin.left", 3),              # hlm. 12
    ("kampus-uad-fti-informatika", "page.margin.top", 3),               # hlm. 12
    ("kampus-uad-fti-informatika", "body.firstLineIndent", 0.63),       # official template 2025 v3, "Skripsi INF Paragraf"
    # UB - FEB Prodi Kewirausahaan
    ("kampus-ub-feb", "page.margin.top", 3),                            # hlm. 12
    ("kampus-ub-feb", "body.lineSpacing", 2),                           # hlm. 12
    ("kampus-ub-feb", "captions.labelBold", True),                      # hlm. 13
    # UB - Fakultas Hukum
    ("kampus-ub-fh", "body.font", "Tahoma"),                            # hlm. 61
    ("kampus-ub-fh", "page.margin.top", 3),                             # hlm. 61
    ("kampus-ub-fh", "body.firstLineIndent", 1.2),                      # hlm. 62
    # UB - Fakultas Ilmu Komputer
    ("kampus-ub-filkom", "body.font", "Calibri"),                       # hlm. 47
    ("kampus-ub-filkom", "page.margin.top", 3),                         # hlm. 47
    ("kampus-ub-filkom", "body.lineSpacing", 1),                        # hlm. 47
    ("kampus-ub-filkom", "numbering.chapterTitleOnNewLine", False),     # hlm. 47 "BAB 1 PENDAHULUAN"; official template
    ("kampus-ub-filkom", "numbering.chapterSuffix", ""),                # hlm. 47 "BAB 1 PENDAHULUAN" (no dot)
    # UGM - Fakultas Ekonomika dan Bisnis
    ("kampus-ugm-feb", "body.lineSpacing", 2),                          # hlm. 14
    ("kampus-ugm-feb", "headings.4.italic", False),                     # hlm. 15
    ("kampus-ugm-feb", "captions.align", "left"),                       # hlm. 17
    # UGM - FH Prodi Sarjana Hukum
    ("kampus-ugm-hukum", "body.lineSpacing", 2),                        # PDF 9
    ("kampus-ugm-hukum", "numbering.preset", "huruf"),                  # PDF 9
    ("kampus-ugm-hukum", "body.firstLineIndent", 1.0),                  # PDF 9
    # UGM - Fakultas Psikologi
    ("kampus-ugm-psikologi", "body.lineSpacing", 2),                    # hlm. 19
    ("kampus-ugm-psikologi", "numbering.preset", "tanpa-nomor"),        # PDF 5: skripsi in manuscript format; BAB only for proposals (hlm. 20)
    ("kampus-ugm-psikologi", "numbering.chapterLabel", ""),             # PDF 5
    ("kampus-ugm-psikologi", "abstract.lineSpacing", 2),                # hlm. 7 (PDF 10), manuscript abstract
    ("kampus-ugm-psikologi", "captions.figurePosition", "above"),       # hlm. 20-21
    # UIN Alauddin Makassar (pedoman universitas)
    ("kampus-uin-alauddin", "body.font", "Cambria"),                    # hlm. 48
    ("kampus-uin-alauddin", "body.lineSpacing", 2),                     # hlm. 35
    ("kampus-uin-alauddin", "numbering.preset", "huruf"),               # hlm. 51-53
    ("kampus-uin-alauddin", "headings.4.italic", False),                # official template, Heading 4
    ("kampus-uin-alauddin", "headings.7.bold", True),                   # official template, Heading 7
    # UIN Jakarta - Fakultas Dakwah dan Ilmu Komunikasi
    ("kampus-uinjkt-fdk", "page.paper", "B5"),                          # PDF 54 (hlm. 39)
    ("kampus-uinjkt-fdk", "page.margin.top", 3),                        # PDF 55 (hlm. 40)
    ("kampus-uinjkt-fdk", "numbering.preset", "huruf"),                 # PDF 57 (hlm. 42)
    # UIN Jakarta - Fakultas Syariah dan Hukum
    ("kampus-uinjkt-fsh", "page.paper", "Kuarto"),                      # PDF 24 (hlm. 13)
    ("kampus-uinjkt-fsh", "numbering.preset", "huruf"),                 # PDF 25 (hlm. 14)
    # UIN Jakarta - Fakultas Psikologi
    ("kampus-uinjkt-psikologi", "body.lineSpacing", 2),                 # PDF 41 (hlm. 32)
    ("kampus-uinjkt-psikologi", "captions.figurePosition", "above"),    # PDF 50 (hlm. 41)
    ("kampus-uinjkt-psikologi", "headings.1.lineSpacing", 1),           # PDF 43 (hlm. 34)
    # UIN Malang - Fakultas Ekonomi
    ("kampus-uinmalang-fe", "body.lineSpacing", 2),                     # hlm. 45
    ("kampus-uinmalang-fe", "headings.1.size", 14),                     # hlm. 45
    ("kampus-uinmalang-fe", "body.firstLineIndent", 1.5),               # hlm. 46
    # UIN Malang - Fakultas Ilmu Tarbiyah dan Keguruan
    ("kampus-uinmalang-fitk", "page.margin.top", 3),                    # hlm. 83
    ("kampus-uinmalang-fitk", "body.lineSpacing", 2),                   # hlm. 84
    ("kampus-uinmalang-fitk", "numbering.preset", "huruf"),             # hlm. 63-66
    # UIN Malang - Fakultas Syariah
    ("kampus-uinmalang-syariah", "body.lineSpacing", 2),                # hlm. 30
    ("kampus-uinmalang-syariah", "numbering.preset", "huruf"),          # hlm. 32
    ("kampus-uinmalang-syariah", "body.firstLineIndent", 1.5),          # hlm. 31
    # UIN Ar-Raniry - Fakultas Tarbiyah dan Keguruan
    ("kampus-uinraniry-ftk", "numbering.preset", "huruf"),              # hlm. 44
    ("kampus-uinraniry-ftk", "headings.1.size", 14),                    # hlm. 44
    ("kampus-uinraniry-ftk", "page.headerDistance", 1.45),              # hlm. 45
    # UINSA - Fakultas Sains dan Teknologi
    ("kampus-uinsa-fst", "page.margin.top", 3),                         # hlm. 37
    ("kampus-uinsa-fst", "pageNumbers.body.position", "bottomCenter"),  # hlm. 38
    ("kampus-uinsa-fst", "headings.2.capsInGuide", True),               # hlm. 38
    # UINSA - FTK Prodi Pendidikan IPA
    ("kampus-uinsa-pipa", "body.lineSpacing", 2),                       # hlm. 33
    ("kampus-uinsa-pipa", "numbering.preset", "huruf"),                 # hlm. 33
    ("kampus-uinsa-pipa", "captions.numbering", "sequential"),          # hlm. 34
    # ULM - Fakultas Ekonomi dan Bisnis
    ("kampus-ulm-feb", "page.margin.top", 3),                           # hlm. 13
    ("kampus-ulm-feb", "body.lineSpacing", 2),                          # hlm. 13
    ("kampus-ulm-feb", "bibliography.hanging", 1.0),                    # hlm. 16
    # UM (pedoman universitas)
    ("kampus-um", "page.margin.top", 3),                                # hlm. 57
    ("kampus-um", "body.firstLineIndent", 1.2),                         # hlm. 60
    ("kampus-um", "headings.2.capsInGuide", True),                      # hlm. 51
    # UMM - Fakultas Ekonomi dan Bisnis
    ("kampus-umm-feb", "body.lineSpacing", 2),                          # hlm. 24
    ("kampus-umm-feb", "numbering.preset", "huruf"),                    # hlm. 25
    ("kampus-umm-feb", "body.firstLineIndent", 1),                      # hlm. 24
    # UMS - FEB Prodi Manajemen
    ("kampus-ums-feb", "body.lineSpacing", 2),                          # hlm. 22
    ("kampus-ums-feb", "numbering.preset", "huruf"),                    # hlm. 11
    # UMY - Fakultas Ekonomi dan Bisnis
    ("kampus-umy-feb", "body.lineSpacing", 2),                          # hlm. 37
    ("kampus-umy-feb", "numbering.preset", "huruf"),                    # hlm. 38-39
    ("kampus-umy-feb", "headings.1.size", 14),                          # hlm. 38
    # UNAIR - Fakultas Hukum
    ("kampus-unair-fh", "body.lineSpacing", 2),                         # hlm. 12
    ("kampus-unair-fh", "body.firstLineIndent", 1),                     # hlm. 12
    ("kampus-unair-fh", "captions.numbering", "sequential"),            # hlm. 43-46
    # UNAIR - Fakultas Ilmu Sosial dan Ilmu Politik
    ("kampus-unair-fisip", "pageNumbers.body.position", "bottomCenter"),  # hlm. 9
    ("kampus-unair-fisip", "page.margin.left", 4),                      # hlm. 9
    # UNAND - Fakultas Ekonomi dan Bisnis
    ("kampus-unand-feb", "pageNumbers.body.position", "bottomRight"),   # hlm. 7
    ("kampus-unand-feb", "blockQuote.leftIndent", 1.5),                 # hlm. 16
    ("kampus-unand-feb", "bibliography.hanging", 1.0),                  # hlm. 15
    # UNAND - Fakultas Hukum
    ("kampus-unand-fh", "page.margin.top", 2.5),                        # hlm. 62
    ("kampus-unand-fh", "body.lineSpacing", 2),                         # hlm. 62
    ("kampus-unand-fh", "page.margin.right", 2.5),                      # hlm. 62
    # UNDIP - FH Prodi Sarjana Hukum
    ("kampus-undip-fh", "body.lineSpacing", 2),                         # hlm. 13
    ("kampus-undip-fh", "page.margin.left", 4),                         # hlm. 13
    # UNDIP - Fakultas Ilmu Sosial dan Ilmu Politik
    ("kampus-undip-fisip", "body.lineSpacing", 2),                      # hlm. 69
    ("kampus-undip-fisip", "headings.2.case", "sentence"),              # hlm. 80
    ("kampus-undip-fisip", "headings.3.italic", True),                  # hlm. 80
    # UNDIP - FT Prodi Teknik Komputer
    ("kampus-undip-ft-tekkom", "headings.2.capsInGuide", True),         # PDF 9
    ("kampus-undip-ft-tekkom", "captions.align", "left"),               # PDF 10
    # UNEJ (pedoman universitas)
    ("kampus-unej", "numbering.preset", "bab-arab"),                    # hlm. 21 (PDF 29)
    ("kampus-unej", "numbering.chapterNumber", "arabic"),               # hlm. 21 (PDF 29)
    ("kampus-unej", "page.margin.top", 4),                              # hlm. 20 (PDF 28)
    ("kampus-unej", "numbering.chapterTitleOnNewLine", False),          # guideline examples 7/7, theses 11/12
    ("kampus-unej", "numbering.chapterSuffix", "."),                    # "BAB 1. PENDAHULUAN" (PDF 9)
    # UNESA (pedoman universitas)
    ("kampus-unesa", "page.paper", "A5"),                               # hlm. 31
    ("kampus-unesa", "body.font", "Book Antiqua"),                      # hlm. 31
    ("kampus-unesa", "page.margin.left", 2.5),                          # hlm. 31
    # UNHAS (pedoman universitas)
    ("kampus-unhas", "page.paper", "B5"),                               # hlm. 42
    ("kampus-unhas", "body.font", "Arial"),                             # hlm. 42
    ("kampus-unhas", "page.margin.left", 2.25),                         # hlm. 42
    # UNILA (pedoman universitas)
    ("kampus-unila", "page.margin.top", 3),                             # hlm. 20
    ("kampus-unila", "headings.3.case", "title"),                       # hlm. 29
    ("kampus-unila", "captions.align", "left"),                         # hlm. 25
    # UNIMED - Fakultas Ilmu Pendidikan
    ("kampus-unimed-fip", "body.lineSpacing", 2),                       # hlm. 33
    ("kampus-unimed-fip", "captions.figurePosition", "above"),          # hlm. 33
    ("kampus-unimed-fip", "pageNumbers.body.position", "bottomCenter"),  # hlm. 34
    ("kampus-unimed-fip", "page.margin.top", 4),                        # hlm. 33 (practice 3 cm; guideline text wins)
    # UNISBA - FEB Prodi Akuntansi
    ("kampus-unisba-feb", "page.margin.top", 3),                        # PDF 16
    ("kampus-unisba-feb", "body.lineSpacing", 2),                       # PDF 16
    ("kampus-unisba-feb", "body.firstLineIndent", 0.75),                # PDF 16
    # UNJ - Fakultas Ilmu Pendidikan
    ("kampus-unj-fip", "page.margin.top", 3),                           # PDF 23 (hlm. 12)
    ("kampus-unj-fip", "numbering.preset", "huruf"),                    # PDF 61 (hlm. 50)
    # UNJ - Fakultas Teknik
    ("kampus-unj-ft", "page.margin.top", 3),                            # PDF 30 (hlm. 21)
    ("kampus-unj-ft", "page.margin.left", 4),                           # PDF 30 (hlm. 21)
    # UNM (pedoman universitas)
    ("kampus-unm", "numbering.preset", "huruf"),                        # hlm. 93
    ("kampus-unm", "headings.1.size", 14),                              # hlm. 90
    ("kampus-unm", "bibliography.spaceAfter", 6),                       # hlm. 104
    # UNMUL - Fakultas Ilmu Sosial dan Ilmu Politik
    ("kampus-unmul-fisip", "body.lineSpacing", 2),                      # hlm. 46
    ("kampus-unmul-fisip", "body.firstLineIndent", 1.0),                # hlm. 47
    # UNNES (pedoman universitas)
    ("kampus-unnes", "page.margin.top", 3),                             # hlm. 16
    ("kampus-unnes", "page.margin.left", 4),                            # hlm. 16
    # UNP (pedoman universitas)
    ("kampus-unp", "body.lineSpacing", 2),                              # hlm. 5
    ("kampus-unp", "numbering.preset", "huruf"),                        # hlm. 6
    ("kampus-unp", "headings.3.case", "title"),                         # hlm. 6
    # UNPAD (pedoman universitas)
    ("kampus-unpad", "body.lineSpacing", 2),                            # PDF 28 (hlm. 21)
    ("kampus-unpad", "headings.1.lineSpacing", 2),                      # PDF 28 (hlm. 21)
    ("kampus-unpad", "headings.3.case", "title"),                       # PDF 45 (hlm. 38)
    # UNPAD - Fakultas Ilmu Sosial dan Ilmu Politik
    ("kampus-unpad-fisip", "body.lineSpacing", 2),                      # PDF 33 (hlm. 66)
    ("kampus-unpad-fisip", "headings.1.lineSpacing", 2),                # PDF 33 (hlm. 66)
    ("kampus-unpad-fisip", "pageNumbers.front.position", "topRight"),   # PDF 35 (hlm. 68)
    # UNRI - Fakultas Ekonomi dan Bisnis
    ("kampus-unri-feb", "body.lineSpacing", 2),                         # hlm. 3
    ("kampus-unri-feb", "headings.1.size", 14),                         # hlm. 3
    ("kampus-unri-feb", "headings.2.case", "sentence"),                 # hlm. 3
    # UNRI - Fakultas Ilmu Sosial dan Ilmu Politik
    ("kampus-unri-fisip", "page.margin.top", 3),                        # hlm. 19
    ("kampus-unri-fisip", "body.lineSpacing", 2),                       # hlm. 19
    ("kampus-unri-fisip", "pageNumbers.body.position", "bottomRight"),  # hlm. 20
    # UNS - Fakultas Teknologi Informasi dan Sains Data
    ("kampus-uns-fatisda", "body.firstLineIndent", 1.5),                # hlm. 33
    ("kampus-uns-fatisda", "headings.2.align", "center"),               # hlm. 33
    ("kampus-uns-fatisda", "headings.3.italic", True),                  # hlm. 33
    # UNS - Fakultas Keguruan dan Ilmu Pendidikan
    ("kampus-uns-fkip", "page.paper", "Kuarto"),                        # hlm. 12
    ("kampus-uns-fkip", "numbering.preset", "huruf"),                   # hlm. 13
    ("kampus-uns-fkip", "captions.figurePosition", "above"),            # hlm. 15
    # UNSRAT - Fakultas Perikanan dan Ilmu Kelautan
    ("kampus-unsrat-fpik", "page.margin.top", 3),                       # hlm. 35
    ("kampus-unsrat-fpik", "body.lineSpacing", 2),                      # hlm. 36
    ("kampus-unsrat-fpik", "pageNumbers.body.position", "bottomCenter"),  # hlm. 37
    # UNTAN - Fakultas Ekonomi dan Bisnis
    ("kampus-untan-feb", "bibliography.hanging", 1.75),                 # hlm. 34
    ("kampus-untan-feb", "bibliography.spaceAfter", 6),                 # hlm. 34
    # UNTAN - FEB Prodi Ekonomi Pembangunan (article)
    ("kampus-untan-feb-ep", "body.size", 11),                           # hlm. 7 (PDF 11)
    ("kampus-untan-feb-ep", "body.lineSpacing", 1.15),                  # hlm. 7 (PDF 11)
    ("kampus-untan-feb-ep", "page.margin.top", 3),                      # hlm. 7 (PDF 11): 1,18"
    ("kampus-untan-feb-ep", "page.margin.left", 4),                     # hlm. 7 (PDF 11): 1,58"
    ("kampus-untan-feb-ep", "page.footerDistance", 1.27),               # hlm. 7 (PDF 11): 0,5"
    ("kampus-untan-feb-ep", "numbering.chapterLabel", ""),              # template hlm. 32: "1. PENDAHULUAN"
    ("kampus-untan-feb-ep", "numbering.chapterSuffix", "."),            # template hlm. 32
    ("kampus-untan-feb-ep", "headings.1.pageBreakBefore", False),       # template hlm. 33-34
    ("kampus-untan-feb-ep", "body.font", "Times New Roman"),            # hlm. 7 (PDF 11), inherited
    # UNUD - Fakultas Ilmu Sosial dan Ilmu Politik
    ("kampus-unud-fisip", "body.font", "Arial"),                        # hlm. 47
    ("kampus-unud-fisip", "body.lineSpacing", 2),                       # hlm. 47
    ("kampus-unud-fisip", "headings.1.size", 11),                       # hlm. 47
    # UNY (pedoman universitas)
    ("kampus-uny", "body.lineSpacing", 2),                              # hlm. 25
    ("kampus-uny", "numbering.preset", "huruf"),                        # hlm. 27
    ("kampus-uny", "captions.figurePosition", "above"),                 # hlm. 27-28
    # UPN Veteran Jakarta - Fakultas Ekonomi dan Bisnis
    ("kampus-upnvj-feb", "page.margin.top", 3),                         # PDF 28 (hlm. 24)
    ("kampus-upnvj-feb", "headings.1.size", 14),                        # PDF 28 (hlm. 24)
    ("kampus-upnvj-feb", "body.firstLineIndent", 1.0),                  # PDF 28 (hlm. 24)
    # UPN Veteran Jawa Timur - FEB Prodi Akuntansi
    ("kampus-upnvjt-feb", "body.lineSpacing", 2),                       # PDF 16 (hlm. 8)
    ("kampus-upnvjt-feb", "page.margin.left", 4),                       # PDF 16-17 (hlm. 8-9)
    # USU - FEB Prodi Manajemen
    ("kampus-usu-feb", "body.lineSpacing", 2),                          # hlm. 8
    ("kampus-usu-feb", "page.headerDistance", 2.5),                     # hlm. 7
    ("kampus-usu-feb", "body.firstLineIndent", 1.25),                   # hlm. 15
    # footnote numbering, indent and spacing (research notes cite the pages)
    ("kampus-ugm-hukum", "footnote.restart", "perChapter"),              # PDF 11-12
    ("kampus-ugm-hukum", "footnote.firstLineIndent", 1.0),              # PDF 12
    ("kampus-undip-fh", "footnote.restart", "continuous"),              # PDF 22 (hlm. 15)
    ("kampus-unair-fh", "footnote.restart", "continuous"),              # PDF 28 (hlm. 15)
    ("kampus-unair-fh", "footnote.firstLineIndent", 1.5),               # PDF 28 (hlm. 15)
    ("kampus-uinjkt-fdk", "footnote.restart", "perChapter"),            # PDF 57 (hlm. 42)
    ("kampus-uinjkt-fsh", "footnote.restart", "perChapter"),            # PDF 74 (hlm. 63)
    ("kampus-uinjkt-fsh", "footnote.firstLineIndent", 1.27),            # PDF 74 (hlm. 63)
    ("kampus-uin-alauddin", "footnote.restart", "perChapter"),          # PDF 54-55 (hlm. 43-44)
    ("kampus-uin-alauddin", "footnote.firstLineIndent", 1.25),          # PDF 47 (hlm. 36)
    ("kampus-uin-alauddin", "footnote.spaceAfter", 6),                  # PDF 47 (hlm. 36)
    ("kampus-uinraniry-ftk", "footnote.restart", "perChapter"),         # PDF 52 (hlm. 45)
    ("kampus-uinraniry-ftk", "footnote.spaceAfter", 3),                 # PDF 52 (hlm. 45)
    ("kampus-unj-fip", "footnote.restart", "perChapter"),               # PDF 37 (hlm. 26)
    ("kampus-ugm-fib", "footnote.restart", "perChapter"),               # hlm. 23
    ("kampus-uii-pai", "footnote.restart", "continuous"),               # hlm. 22
    ("kampus-uinsgd-pasca", "footnote.restart", "perChapter"),          # hlm. 24, 26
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


@pytest.mark.parametrize("path", sorted((ROOT / "profiles" / "format").glob("*.json")), ids=lambda p: p.stem)
def test_footnote_keys_shape(path):
    """footnote.restart is one SyncFootnoteNumbers knows; indents (cm) and spacing (pt) are numbers >= 0."""
    fn = json.loads(path.read_text(encoding="utf-8")).get("footnote", {})
    assert fn.get("restart", "continuous") in {"continuous", "perChapter"}
    for key in ("size", "lineSpacing", "firstLineIndent", "hanging", "spaceAfter"):
        if key in fn:
            assert isinstance(fn[key], (int, float)) and not isinstance(fn[key], bool) and fn[key] >= 0, key
    assert set(fn) <= {"size", "lineSpacing", "restart", "firstLineIndent", "hanging", "spaceAfter"}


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
