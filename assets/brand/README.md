# SkripsiKit brand assets

Logo B2 "Penanda · Pembatas di Halaman": a lined page with a gold heading bar, and a blue bookmark with a check mark clipped to the page's top edge. A knock-out gap separates the bookmark from the page.

Everything here is generated. To change the artwork, edit `build_brand.py` and run it again:

```
python assets/brand/build_brand.py
```

It needs Python with Pillow and fontTools, Google Chrome (used headless to turn the SVGs into PNGs) and the Source Sans 3 Semibold font. It writes the SVGs here, the PNGs in `png/`, `installer/SkripsiKit.ico` and `installer/wizard/*.bmp`.

## Colours

| Role | Light | Dark | Inverse (on #2B579A) |
|---|---|---|---|
| Bookmark | #2B579A | #4A90E2 | #FFFFFF |
| Check mark | #FFFFFF | #FFFFFF | #2B579A |
| Heading bar | #E3A21A | #F2B94B | #F2B94B |
| Page outline | #5677B0 | #7FA6D9 | #AFC6E8 |
| Text lines | #9FB7DA | #7FA6D9 | #AFC6E8 |
| Wordmark "Skripsi" / "Kit" | #1F1F1F / #2B579A | #FFFFFF / #4A90E2 | #FFFFFF / #AFC6E8 |

The light page outline was darkened from the approved #9FB7DA to #5677B0 so there is no visible jump between the 24 px and 32 px icons. The small drawings use #2B579A for the page outline (light), #4A90E2 (dark) and #FFFFFF (inverse), with #7F9CC9 lines in light mode, so the page still reads at 16 px. Mono files use `currentColor`.

## Files

| File | Use |
|---|---|
| `symbol.svg`, `symbol-dark.svg`, `symbol-mono.svg`, `symbol-inverse.svg` | Symbol, 32-unit grid. Use at 32 px and up. |
| `symbol-small*.svg` | Small drawing, 16-unit grid. Pixel-fitted for 16 px. |
| `symbol-small-20*.svg`, `symbol-small-24*.svg` | The same small drawing re-fitted to 20- and 24-unit grids for 20 px and 24 px. |
| `lockup.svg`, `lockup-dark.svg`, `lockup-mono.svg`, `lockup-inverse.svg` | Horizontal lockup (symbol and wordmark). The wordmark is converted to paths. |
| `png/symbol[-dark]-{16,20,24,32,40,48,64,96,128,256,512}.png` | Symbol renders. Sizes 16, 20 and 24 use the small drawings. |
| `png/lockup[-dark]-{48,96}.png` | Lockup renders, 48 px and 96 px high. |
| `../../installer/SkripsiKit.ico` | 16, 20, 24, 32, 40, 48, 64 and 256 px. Sizes up to 64 px are 32-bit BMP; 256 px is PNG. |
| `../../installer/wizard/wizard-WxH.bmp` | Inno Setup side image (24-bit) in the image-area sizes from the Inno Setup 6.7 help (100–250 % DPI), plus the pre-6.6 size of 164x314. |
| `../../installer/wizard/wizard-small-N.bmp` | Inno Setup small image (24-bit), 58–159 px square. |

Each SVG has a unique mask id, so several SVGs can be inlined in one HTML page.

## Wordmark font

The wordmark "SkripsiKit" is set in **Source Sans 3 Semibold** (Adobe, version 3.052) and outlined to SVG paths with fontTools, using the font's GPOS kerning and -0.25 unit tracking. The SVGs embed no font.

Source Sans 3 is licensed under the **SIL Open Font License 1.1** (https://openfontlicense.org). The OFL allows the font to be used for logos, and glyph outlines made from it are not restricted. Segoe UI was not used because its licence restricts redistribution.

The wizard side image also has the tagline "Add-in Microsoft Word", rendered in Source Sans 3 when the bitmaps are built.
