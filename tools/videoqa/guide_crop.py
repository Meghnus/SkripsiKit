"""Crop the guide screenshots (guide_shots.py) to Word's own areas and save them as WebP in docs/src/img.

    python tools/videoqa/guide_crop.py [--preview DIR]

Only the primary screen is read (the shots span every monitor; anything outside Word stays out). Form crops
come from guide-rects.json; the ribbon, the page and the EYD view use fixed areas of a maximized Word on the
primary screen (1920 x 1200 at 200 %), checked by eye in the preview.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
WORK = ROOT / ".superpowers" / "sdd" / "2026-10-11-video-qa" / "work"
SHOTS = WORK / "shots-guide"
OUT = ROOT / "docs" / "src" / "img"

# name -> (shot key, box in primary-screen pixels or "form", output width in pixels)
CROPS = {
    "welcome": ("welcome", "form", 760),
    "ribbon": ("ribbon", (0, 80, 1920, 264), 1440),
    "setup": ("setup", "form", 820),
    "dokumen": ("document", (372, 300, 1554, 1092), 900),
    "eyd": ("eyd-bubble", (360, 234, 1885, 1092), 1100),
    "shortcut": ("shortcuts", "form", 820),
    "kerangka": ("kerangka", "form", 800),
    "generator": ("generator", "form", 800),
}


def primary(img: Image.Image) -> tuple[Image.Image, int]:
    """The primary screen part of an all-screens grab (the primary monitor is the right-hand 1920 px)."""
    x0 = img.width - 1920
    return img, x0


def main(preview: Path | None) -> int:
    rects = json.loads((WORK / "guide-rects.json").read_text(encoding="utf-8"))
    OUT.mkdir(parents=True, exist_ok=True)
    only = [a for a in sys.argv[1:] if a in CROPS]       # e.g. ribbon dokumen eyd: just those
    for name, (key, box, width) in CROPS.items():
        if only and name not in only:
            continue
        entry = {"file": key[5:]} if key.startswith("file:") else rects[key]
        img, x0 = primary(Image.open(SHOTS / entry["file"]).convert("RGB"))
        if box == "form":
            l, t, r, b = entry["form"]
            box = (l + 8, t, r - 8, b - 8)                              # window rect includes the shadow edges
        l, t, r, b = box
        crop = img.crop((x0 + l, t, x0 + r, b))
        h = round(crop.height * width / crop.width)
        crop = crop.resize((width, h), Image.LANCZOS)
        crop.save(OUT / f"{name}.webp", "WEBP", quality=82, method=6)
        if preview:
            preview.mkdir(parents=True, exist_ok=True)
            crop.save(preview / f"{name}.png")
        print(name, crop.size, (OUT / f"{name}.webp").stat().st_size)
    return 0


if __name__ == "__main__":
    pv = Path(sys.argv[sys.argv.index("--preview") + 1]) if "--preview" in sys.argv else None
    sys.exit(main(pv))
