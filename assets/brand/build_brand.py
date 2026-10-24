"""Build the SkripsiKit brand assets (logo B2 "Penanda - Pembatas di Halaman").

Writes the SVGs in assets/brand/, the PNG renders in assets/brand/png/, installer/SkripsiKit.ico and
the Inno Setup wizard bitmaps in installer/wizard/. The wordmark is outlined from Source Sans 3
Semibold (SIL OFL 1.1) with fontTools; SVG -> PNG goes through headless Chrome.

Run: python assets/brand/build_brand.py
"""
import io
import os
import shutil
import struct
import subprocess
import tempfile
from pathlib import Path

from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen
from fontTools.ttLib import TTFont
from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
BRAND = ROOT / "assets" / "brand"
PNG = BRAND / "png"
INSTALLER = ROOT / "installer"
WIZARD = INSTALLER / "wizard"
CHROME = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")
FONT_CANDIDATES = [
    Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/Windows/Fonts/SourceSans3-Semibold.ttf",
    Path(r"C:\Windows\Fonts\SourceSans3-Semibold.ttf"),
]

BLUE, GOLD = "#2B579A", "#E3A21A"
DARK_BLUE, DARK_GOLD = "#4A90E2", "#F2B94B"

# colour sets: outline, heading bar, text lines, bookmark, check mark
PALETTES = {
    "light": dict(page="#5677B0", bar=GOLD, lines="#9FB7DA", mark=BLUE, check="#FFFFFF"),
    "dark": dict(page="#7FA6D9", bar=DARK_GOLD, lines="#7FA6D9", mark=DARK_BLUE, check="#FFFFFF"),
    "inverse": dict(page="#AFC6E8", bar=DARK_GOLD, lines="#AFC6E8", mark="#FFFFFF", check=BLUE),
}
# the small drawing uses a stronger page outline so the page still reads at 16 px
SMALL_PALETTES = {
    "light": dict(PALETTES["light"], page=BLUE, lines="#7F9CC9"),
    "dark": dict(PALETTES["dark"], page=DARK_BLUE),
    "inverse": dict(PALETTES["inverse"], page="#FFFFFF"),
}
WORD_COLOURS = {"light": ("#1F1F1F", BLUE), "dark": ("#FFFFFF", DARK_BLUE),
                "inverse": ("#FFFFFF", "#AFC6E8"), "mono": ("currentColor", "currentColor")}

# ---------------------------------------------------------------- symbol geometry
# Full drawing, 32-unit grid: a lined page with a gold heading bar; a checked bookmark is clipped
# to its top edge, separated from the page by a knock-out gap (the mask).
FULL = dict(
    size=32,
    mark="M17 2H27V20L22 16.5L17 20Z",
    cut_width=3,
    page='<rect x="4" y="6" width="20" height="23" rx="2.5" fill="none" stroke="{page}" stroke-width="2"/>',
    bar='<rect x="7.5" y="11" width="6" height="3.5" rx="1" fill="{bar}"/>',
    lines='<rect x="7.5" y="18" width="13" height="2" rx="1" fill="{lines}"/>'
          '<rect x="9.5" y="22" width="11" height="2" rx="1" fill="{lines}"/>',
    mark_stroke=1,
    check='<path d="M19.5 8.5L21.5 10.5L24.5 7" fill="none" stroke="{check}" stroke-width="2" '
          'stroke-linecap="round" stroke-linejoin="round"/>',
)
# Small drawing for <= 24 px, 16-unit grid: every edge sits on a whole pixel at 16 px (and 32 px);
# fewer, bolder parts: one heading bar, two lines, a wider bookmark and a heavier check.
SMALL = dict(
    size=16,
    small=True,
    mark="M8 1H14V9L11 7L8 9Z",
    cut_width=2,
    page='<rect x="2.5" y="3.5" width="9" height="11" rx="1.5" fill="none" stroke="{page}"/>',
    bar='<rect x="4" y="6" width="3" height="2" fill="{bar}"/>',
    lines='<rect x="4" y="10" width="6" height="1" fill="{lines}"/>'
          '<rect x="4" y="12" width="4" height="1" fill="{lines}"/>',
    mark_stroke=0,
    check='<path d="M9.4 4.1L10.6 5.3L12.6 2.9" fill="none" stroke="{check}" stroke-width="1.3" '
          'stroke-linecap="round" stroke-linejoin="round"/>',
)

# The same small drawing re-fitted to 20- and 24-unit grids, so 20 px and 24 px are as crisp as 16 px
# instead of a blurry 1.25x / 1.5x scale of the 16-grid master.
SMALL20 = dict(
    size=20,
    small=True,
    mark="M10 1H18V11L14 9L10 11Z",
    cut_width=2,
    page='<rect x="2.5" y="4.5" width="12" height="14" rx="1.5" fill="none" stroke="{page}"/>',
    bar='<rect x="5" y="7" width="4" height="3" fill="{bar}"/>',
    lines='<rect x="5" y="13" width="8" height="1" fill="{lines}"/>'
          '<rect x="5" y="15" width="5" height="1" fill="{lines}"/>',
    mark_stroke=0,
    check='<path d="M11.8 5.1L13.4 6.7L16.2 3.5" fill="none" stroke="{check}" stroke-width="1.6" '
          'stroke-linecap="round" stroke-linejoin="round"/>',
)
SMALL24 = dict(
    size=24,
    small=True,
    mark="M12 1H22V13L17 10L12 13Z",
    cut_width=2,
    page='<rect x="3.5" y="4.5" width="15" height="18" rx="2" fill="none" stroke="{page}"/>',
    bar='<rect x="6" y="8" width="4" height="3" fill="{bar}"/>',
    lines='<rect x="6" y="15" width="10" height="1" fill="{lines}"/>'
          '<rect x="6" y="18" width="6" height="1" fill="{lines}"/>',
    mark_stroke=0,
    check='<path d="M14.5 5.6L16.3 7.4L19.3 3.8" fill="none" stroke="{check}" stroke-width="1.7" '
          'stroke-linecap="round" stroke-linejoin="round"/>',
)


def _mark(geo, fill):
    if geo["mark_stroke"]:
        return (f'<path d="{geo["mark"]}" fill="{fill}" stroke="{fill}" stroke-width="{geo["mark_stroke"]}" '
                'stroke-linejoin="round"/>')
    return f'<path d="{geo["mark"]}" fill="{fill}"/>'


def symbol_body(geo, variant, uid):
    """Inner SVG markup of the symbol in its own grid (0..size)."""
    s = geo["size"]
    box = f'x="0" y="0" width="{s}" height="{s}"'
    cut = (f'<path d="{geo["mark"]}" fill="#000" stroke="#000" stroke-width="{geo["cut_width"]}" '
           'stroke-linejoin="round"/>')
    page = geo["page"] + geo["bar"] + geo["lines"]
    if variant == "mono":
        white = dict(page="#fff", bar="#fff", lines="#fff", check="#000")
        return (f'<mask id="{uid}" maskUnits="userSpaceOnUse" {box}>{page.format(**white)}{cut}'
                f'{_mark(geo, "#fff")}{geo["check"].format(**white)}</mask>'
                f'<rect {box} fill="currentColor" mask="url(#{uid})"/>')
    pal = (SMALL_PALETTES if geo.get("small") else PALETTES)[variant]
    return (f'<mask id="{uid}" maskUnits="userSpaceOnUse" {box}><rect {box} fill="#fff"/>{cut}</mask>'
            f'<g mask="url(#{uid})">{page.format(**pal)}</g>'
            f'{_mark(geo, pal["mark"])}{geo["check"].format(**pal)}')


def svg_doc(view_w, view_h, body, title="SkripsiKit"):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {fmt(view_w)} {fmt(view_h)}" role="img" '
            f'aria-label="{title}"><title>{title}</title>{body}</svg>\n')


def fmt(v):
    return f"{v:.2f}".rstrip("0").rstrip(".")


# ---------------------------------------------------------------- wordmark
def font_path():
    for p in FONT_CANDIDATES:
        if p.exists():
            return p
    raise SystemExit("Source Sans 3 Semibold not found (SourceSans3-Semibold.ttf)")


def _kern_table(font):
    """(left glyph, right glyph) -> x advance adjustment, from GPOS 'kern' pair lookups."""
    gpos = font["GPOS"].table
    idx = {i for fr in gpos.FeatureList.FeatureRecord if fr.FeatureTag == "kern"
           for i in fr.Feature.LookupListIndex}
    subtables = []
    for i in sorted(idx):
        lk = gpos.LookupList.Lookup[i]
        for st in lk.SubTable:
            if lk.LookupType == 9:
                st = st.ExtSubTable
            if getattr(st, "LookupType", 2) == 2 or lk.LookupType in (2, 9):
                subtables.append(st)

    def kern(a, b):
        for st in subtables:
            cov = st.Coverage.glyphs
            if a not in cov:
                continue
            if st.Format == 1:
                ps = st.PairSet[cov.index(a)]
                for rec in ps.PairValueRecord:
                    if rec.SecondGlyph == b:
                        v = rec.Value1
                        return getattr(v, "XAdvance", 0) or 0
            elif st.Format == 2:
                c1 = st.ClassDef1.classDefs.get(a, 0)
                c2 = st.ClassDef2.classDefs.get(b, 0)
                v = st.Class1Record[c1].Class2Record[c2].Value1
                adj = getattr(v, "XAdvance", 0) or 0
                if adj:
                    return adj
        return 0
    return kern


def wordmark(parts, size, x0, baseline, tracking=0.0):
    """Outline `parts` [(text, fill), ...] as SVG paths. Returns (markup, end x)."""
    font = TTFont(font_path())
    cmap, gs, hmtx = font.getBestCmap(), font.getGlyphSet(), font["hmtx"]
    scale = size / font["head"].unitsPerEm
    kern = _kern_table(font)
    x, prev, out = x0, None, []
    for text, fill in parts:
        d = []
        for ch in text:
            g = cmap[ord(ch)]
            if prev is not None:
                x += kern(prev, g) * scale + tracking
            pen = SVGPathPen(gs, ntos=lambda v: fmt(round(v, 2)))
            gs[g].draw(TransformPen(pen, (scale, 0, 0, -scale, x, baseline)))
            d.append(pen.getCommands())
            x += hmtx[g][0] * scale
            prev = g
        out.append(f'<path fill="{fill}" d="{"".join(d)}"/>')
    return "".join(out), x


# lockup: symbol 40x40 (full drawing x1.25) at (4,4), cap height ~ the page height's middle 60 %
LOCK_H, SYM_X, SYM_Y, SYM_SCALE = 48, 4, 4, 1.25
TEXT_X, TEXT_SIZE, TEXT_BASE, TEXT_TRACK = 52, 28.5, 33.5, -0.25


def lockup(variant):
    sym = symbol_body(FULL, variant, f"sk-lockup-{variant}")
    a, b = WORD_COLOURS[variant]
    words, end = wordmark([("Skripsi", a), ("Kit", b)], TEXT_SIZE, TEXT_X, TEXT_BASE, TEXT_TRACK)
    width = round(end + 4)
    body = f'<g transform="translate({SYM_X} {SYM_Y}) scale({SYM_SCALE})">{sym}</g>{words}'
    return svg_doc(width, LOCK_H, body), width


# ---------------------------------------------------------------- rendering
def render(html_body, w, h, out, bg="transparent"):
    """Screenshot `html_body` at exactly w x h CSS px (device scale 1) with headless Chrome."""
    with tempfile.TemporaryDirectory() as tmp:
        page = Path(tmp) / "r.html"
        page.write_text(f'<!doctype html><html><head><meta charset="utf-8"><style>html,body{{margin:0;'
                        f'padding:0;overflow:hidden;background:{bg};width:{w}px;height:{h}px}}'
                        f'svg{{display:block}}</style></head><body>{html_body}</body></html>',
                        encoding="utf-8")
        shot = Path(tmp) / "s.png"
        subprocess.run([str(CHROME), "--headless=new", "--disable-gpu", "--hide-scrollbars",
                        "--no-first-run", f"--user-data-dir={Path(tmp) / 'profile'}",
                        "--force-device-scale-factor=1", "--default-background-color=00000000",
                        f"--window-size={w},{h}", f"--screenshot={shot}", page.as_uri()],
                       check=True, capture_output=True, timeout=60)
        im = Image.open(shot).convert("RGBA")
        im.load()
    if im.size != (w, h):
        raise RuntimeError(f"{out.name}: Chrome gave {im.size}, expected {(w, h)}")
    out.parent.mkdir(parents=True, exist_ok=True)
    im.save(out, optimize=True)
    return im


def sized(svg_text, w, h):
    return svg_text.replace("<svg ", f'<svg width="{w}" height="{h}" ', 1)


# ---------------------------------------------------------------- ICO and BMP writers
def write_ico(images, out):
    """Multi-size ICO: 32-bit BMP (DIB + AND mask) entries up to 64 px, PNG for 256 px."""
    entries = []
    for im in images:
        w, h = im.size
        if w >= 256:
            buf = io.BytesIO()
            im.save(buf, "PNG", optimize=True)
            data = buf.getvalue()
        else:
            bgra = im.convert("RGBA").transpose(Image.Transpose.FLIP_TOP_BOTTOM).tobytes("raw", "BGRA")
            mask_row = ((w + 31) // 32) * 4
            mask = bytearray(mask_row * h)
            alpha = im.getchannel("A").transpose(Image.Transpose.FLIP_TOP_BOTTOM).tobytes()
            for y in range(h):
                for x in range(w):
                    if alpha[y * w + x] == 0:
                        mask[y * mask_row + x // 8] |= 0x80 >> (x % 8)
            header = struct.pack("<IiiHHIIiiII", 40, w, h * 2, 1, 32, 0, len(bgra) + len(mask), 0, 0, 0, 0)
            data = header + bgra + bytes(mask)
        entries.append((w, h, data))
    offset = 6 + 16 * len(entries)
    head = struct.pack("<HHH", 0, 1, len(entries))
    dirs, blobs = b"", b""
    for w, h, data in entries:
        dirs += struct.pack("<BBBBHHII", w % 256, h % 256, 0, 0, 1, 32, len(data), offset + len(blobs))
        blobs += data
    out.write_bytes(head + dirs + blobs)


def to_bmp24(im, out):
    """Flatten onto white and save as a 24-bit BMP (no alpha) for Inno Setup."""
    flat = Image.new("RGB", im.size, "white")
    flat.paste(im, mask=im.getchannel("A"))
    flat.save(out, "BMP")


# ---------------------------------------------------------------- wizard artwork
# Inno Setup 6.7 help (WizardImageFile / WizardSmallImageFile): image-area sizes at 100..250 % DPI
# with the 6.6+ defaults, plus the pre-6.6 100 % size 164x314.
WIZARD_SIZES = [(164, 314), (202, 386), (269, 515), (336, 643), (403, 772), (430, 824), (498, 953),
                (534, 1022)]
WIZARD_SMALL_SIZES = [58, 77, 97, 116, 124, 143, 159]


def wizard_side(w, h, sym_inverse_svg, word_svg, word_vw, word_vh):
    sym = round(w * 0.44)
    word = round(w * 0.74)
    word_h = round(word * word_vh / word_vw)
    tag = max(10, round(w * 0.062))
    return (f'<div style="width:{w}px;height:{h}px;background:{BLUE};position:relative;'
            f'font-family:\'Source Sans 3\',\'Segoe UI\',sans-serif">'
            f'<div style="position:absolute;left:0;right:0;top:{round(h * 0.30)}px;display:flex;'
            f'flex-direction:column;align-items:center">'
            f'{sized(sym_inverse_svg, sym, sym)}'
            f'<div style="height:{round(h * 0.045)}px"></div>{sized(word_svg, word, word_h)}'
            f'<div style="margin-top:{round(h * 0.02)}px;color:#AFC6E8;font-size:{tag}px;font-weight:600;'
            f'letter-spacing:.02em">Add-in Microsoft Word</div></div>'
            '</div>')


def main():
    BRAND.mkdir(parents=True, exist_ok=True)
    WIZARD.mkdir(parents=True, exist_ok=True)
    svgs = {}
    for v in ("light", "dark", "mono", "inverse"):
        suffix = "" if v == "light" else f"-{v}"
        # mask ids are unique per file so several of these SVGs can be inlined in one page
        svgs[f"symbol{suffix}"] = svg_doc(32, 32, symbol_body(FULL, v, f"sk-symbol{suffix}"))
        for geo, tag in ((SMALL, ""), (SMALL20, "-20"), (SMALL24, "-24")):
            name = f"symbol-small{tag}{suffix}"
            svgs[name] = svg_doc(geo["size"], geo["size"], symbol_body(geo, v, f"sk-{name}"))
    widths = {}
    for v in ("light", "dark", "mono", "inverse"):
        suffix = "" if v == "light" else f"-{v}"
        svgs[f"lockup{suffix}"], widths[v] = lockup(v)
    for name, text in svgs.items():
        (BRAND / f"{name}.svg").write_text(text, encoding="utf-8", newline="\n")

    # symbol PNGs: <= 24 px from the small drawing (16-, 20- and 24-grid masters)
    renders = {}
    for v, suffix in (("light", ""), ("dark", "-dark")):
        for px in (16, 20, 24, 32, 40, 48, 64, 96, 128, 256, 512):
            name = {16: "symbol-small", 20: "symbol-small-20", 24: "symbol-small-24"}.get(px, "symbol")
            src = svgs[name + suffix]
            renders[(v, px)] = render(sized(src, px, px), px, px, PNG / f"symbol{suffix}-{px}.png")
    for v, suffix in (("light", ""), ("dark", "-dark")):
        for h in (48, 96):
            w = round(widths[v] * h / LOCK_H)
            render(sized(svgs[f"lockup{suffix}"], w, h), w, h, PNG / f"lockup{suffix}-{h}.png")

    write_ico([renders[("light", px)] for px in (16, 20, 24, 32, 40, 48, 64, 256)],
              INSTALLER / "SkripsiKit.ico")

    for old in WIZARD.glob("*.bmp"):
        old.unlink()
    word_inv, word_w, word_h = word_only("inverse")
    for w, h in WIZARD_SIZES:
        im = render(wizard_side(w, h, svgs["symbol-inverse"], word_inv, word_w, word_h), w, h,
                    Path(tempfile.gettempdir()) / "skk-wiz.png")
        to_bmp24(im, WIZARD / f"wizard-{w}x{h}.bmp")
    for s in WIZARD_SMALL_SIZES:
        pad = round(s * 0.08)
        im = render(f'<div style="width:{s}px;height:{s}px;background:#fff;box-sizing:border-box;'
                    f'padding:{pad}px">{sized(svgs["symbol"], s - 2 * pad, s - 2 * pad)}</div>',
                    s, s, Path(tempfile.gettempdir()) / "skk-wiz-small.png", bg="#fff")
        to_bmp24(im, WIZARD / f"wizard-small-{s}.bmp")
    print("brand assets written")


def word_only(variant):
    """Wordmark alone, viewBox cropped to the ink (for the stacked wizard artwork)."""
    a, b = WORD_COLOURS[variant]
    words, end = wordmark([("Skripsi", a), ("Kit", b)], TEXT_SIZE, 0, 0, TEXT_TRACK)
    font = TTFont(font_path())
    glyf, scale = font["glyf"], TEXT_SIZE / font["head"].unitsPerEm
    top = max(glyf[g].yMax for g in ("S", "k", "K")) * scale
    bottom = -glyf["p"].yMin * scale
    h = top + bottom
    body = f'<g transform="translate(0 {fmt(top)})">{words}</g>'
    return svg_doc(end, h, body), end, h


if __name__ == "__main__":
    if not CHROME.exists():
        raise SystemExit(f"Chrome not found: {CHROME}")
    main()
