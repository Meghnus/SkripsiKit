"""docs/rilis.html: every published release with its date, what changed and its two downloads.

The text is the change list of the GitHub release notes (everything between the first line and "Memperbarui:"),
so the notes are written once. Needs the gh CLI. Run it after the release is published, then push the page:

Run: python tools/gen_site_releases.py
"""
import html
import json
import re
import subprocess
from pathlib import Path

from gen_site_pages import FORM, REPO, SITE

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "rilis.html"
MONTHS = ("Januari Februari Maret April Mei Juni Juli Agustus September Oktober November Desember").split()
# Known faults of old releases, shown next to their downloads.
FAULTS = {
    ("1.0.3", "1.0.4", "1.0.5"): "Di versi ini, pedoman yang dipilih di Setup Dokumen bisa kembali ke pilihan sebelumnya. "
                                 "Sudah diperbaiki di 1.1.0.",
}


def releases() -> list[dict]:
    out = subprocess.run(["gh", "api", "--paginate", "repos/Meghnus/SkripsiKit/releases"], check=True,
                         capture_output=True, text=True, encoding="utf-8").stdout
    return [r for r in json.loads(out) if not r["draft"] and not r["prerelease"]]


def inline(s: str) -> str:
    s = html.escape(s, quote=False)
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"`(.+?)`", r"\1", s)
    s = re.sub(r"\[(.+?)\]\((https?://[^)]+)\)", r'<a href="\2">\1</a>', s)
    return re.sub(r'(?<!["=])(https?://[^\s<,]+[^\s<,.])', r'<a href="\1">\1</a>', s)


def changes(body: str) -> str:
    """The change list as HTML: "**Heading**" lines, bullets with one nested level, plain lines."""
    lines = body.replace("\r", "").split("\n")[1:]
    end = next((i for i, s in enumerate(lines) if s.startswith(("Memperbarui", "**Unduh**"))), len(lines))
    out, depth = [], 0

    def to(level: int) -> None:
        nonlocal depth
        while depth < level:
            out.append("<ul>")
            depth += 1
        while depth > level:
            out.append("</ul>")
            depth -= 1

    for s in lines[:end]:
        if not s.strip():
            continue
        m = re.match(r"( *)- (.*)", s)
        if m:
            to(2 if m.group(1) else 1)
            out.append(f"<li>{inline(m.group(2))}</li>")
            continue
        to(0)
        head = re.fullmatch(r"\*\*(.+)\*\*", s.strip())
        out.append(f"<h3>{inline(head.group(1))}</h3>" if head else f"<p>{inline(s.strip())}</p>")
    to(0)
    return "\n".join(out)


def day(iso: str) -> str:
    """Date in Indonesian, in Jakarta time (GitHub gives UTC)."""
    from datetime import datetime, timedelta
    d = datetime.fromisoformat(iso.replace("Z", "+00:00")) + timedelta(hours=7)
    return f"{d.day} {MONTHS[d.month - 1]} {d.year}"


def entry(r: dict, newest: bool) -> str:
    v = r["tag_name"].removeprefix("v")
    files = {a["name"]: a for a in r["assets"]}
    links = []
    for name, label in (("SkripsiKit-Setup.exe", "Pemasang"), ("SkripsiKit-portable.zip", "Versi portabel")):
        if name in files:
            mb = f'{files[name]["size"] / 1048576:.1f}'.replace(".", ",")
            links.append(f'<a href="{files[name]["browser_download_url"]}">{label} {v}</a> <span>({mb} MB)</span>')
    fault = next((t for vs, t in FAULTS.items() if v in vs), "")
    return (f'<section id="v{v}">\n<h2>{v}{" <small>terbaru</small>" if newest else ""}</h2>\n'
            f'<p class="small">{day(r["published_at"])}</p>\n'
            + (f'<p class="note">{fault}</p>\n' if fault else "")
            + changes(r["body"]) + f'\n<p class="dl">{" &middot; ".join(links)}</p>\n</section>')


def page(rs: list[dict]) -> str:
    v = rs[0]["tag_name"].removeprefix("v")
    title = "Riwayat Rilis SkripsiKit: unduh versi terbaru atau versi lama"
    desc = "Semua versi SkripsiKit, apa yang berubah, dan tautan unduhnya. Versi lama tetap bisa diunduh."
    return f"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title}</title>
<meta name="description" content="{desc}">
<link rel="canonical" href="{SITE}/rilis.html">
<meta property="og:title" content="{title}">
<meta property="og:description" content="{desc}">
<meta property="og:image" content="{SITE}/web/og.jpg">
<link rel="icon" href="web/favicon.png">
<link rel="stylesheet" href="web/pedoman.css">
</head>
<body>
<header><a class="mark" href="index.html">SkripsiKit</a><nav><a href="index.html#bab-4">Pedoman</a><a href="index.html#unduh">Unduh</a></nav></header>
<main class="rilis">
<h1>Riwayat Rilis</h1>
<p>Pakai versi terbaru kalau tidak ada alasan khusus: perbaikan hanya masuk ke sana. Versi lama tetap tersedia kalau ada yang lebih cocok untuk Anda.</p>
<p class="get"><a href="{REPO}/releases/latest/download/SkripsiKit-Setup.exe">Unduh SkripsiKit {v}</a></p>
<p class="small">Kembali ke versi lama: simpan salinan dokumen Anda, tutup Word, lalu jalankan pemasang versi yang Anda pilih. Versi yang terpasang digantikan, dan dokumen yang sudah rapi tetap rapi.</p>
{chr(10).join(entry(r, i == 0) for i, r in enumerate(rs))}
</main>
<footer>Ada masalah di versi tertentu? <a href="{FORM}">Laporkan lewat formulir</a> atau <a href="{REPO}/issues/new/choose">GitHub</a>.</footer>
</body>
</html>
"""


def main() -> None:
    rs = releases()
    OUT.write_text(page(rs), encoding="utf-8", newline="\n")
    print(f"{len(rs)} releases -> {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
