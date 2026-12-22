"""Regenerate the campus guideline list on the site (docs/index.html) from profiles/format/kampus-*.json:
the searchable <ul id="skk-pedoman"> (one <li data-k="keywords">name</li> per profile, sorted by name; a
profile with a "practice" verdict gets a quiet "terbukti di N skripsi YYYY-YYYY" mark after its name, one with
"repoPractice" a quiet "praktik repositori N skripsi" mark),
the profile count in the BAB III sentence and the "dan N lainnya" tail of the campus strip above BAB IV.
README.md's count is updated too, and every name links to its own page (docs/pedoman, tools/gen_site_pages.py).
A new profile is then one command.

Run: python tools/gen_site_list.py
"""
import html
import json
import re
from pathlib import Path

import gen_site_pages

ROOT = Path(__file__).resolve().parents[1]
INDEX = ROOT / "docs" / "index.html"
README = ROOT / "README.md"
# Short strip above BAB IV: a few well-known campuses, the rest summed up as "dan N lainnya".
STRIP = ["Universitas Indonesia", "UGM", "UNPAD", "IPB University", "ITS", "UNAIR", "UNDIP", "UB", "UPI",
         "BINUS", "Telkom University", "UIN Jakarta"]


def profiles() -> list[dict]:
    items = [json.loads(p.read_text(encoding="utf-8"))
             for p in (ROOT / "profiles" / "format").glob("kampus-*.json")]
    return sorted(items, key=lambda d: d["name"].casefold())


def practice_mark(d: dict) -> str:
    """' <small class="skk-bukti">terbukti di N skripsi YYYY-YYYY</small>' for a profile measured on published
    repository theses (profile key "practice"), else ''."""
    pr = d.get("practice")
    if not pr:
        return ""
    return f' <small class="skk-bukti">terbukti di {pr["theses"]} skripsi {html.escape(pr["years"])}</small>'


def repo_practice_mark(d: dict) -> str:
    """' <small class="skk-praktik">praktik repositori N skripsi</small>' for a profile whose Setup offers
    "Ikuti praktik repositori" (profile key "repoPractice"), else ''."""
    rp = d.get("repoPractice")
    if not rp:
        return ""
    return f' <small class="skk-praktik">praktik repositori {rp["theses"]} skripsi</small>'


def site_list(items: list[dict]) -> str:
    rows = "".join(f'        <li data-k="{html.escape(" ".join(d["keywords"]))}">'
                   f'<a href="pedoman/{gen_site_pages.slug(d)}.html">{html.escape(d["name"])}</a>'
                   f'{practice_mark(d)}{repo_practice_mark(d)}</li>\n' for d in items)
    return f'<ul class="skk-pedoman" id="skk-pedoman">\n{rows}      </ul>'


def strip(count: int) -> str:
    spans = "".join(f"<span>{html.escape(s)}</span>" for s in STRIP)
    return f'<div class="skk-campus-track">{spans}<span>dan {count - len(STRIP)} lainnya</span></div>'


def main() -> None:
    items = profiles()
    n = len(items)
    text = INDEX.read_text(encoding="utf-8")
    text = re.sub(r'<ul class="skk-pedoman" id="skk-pedoman">.*?</ul>', lambda _: site_list(items), text,
                  count=1, flags=re.S)
    text = re.sub(r'<div class="skk-campus-track">.*?</div>', lambda _: strip(n), text, count=1, flags=re.S)
    text = re.sub(r"salah satu dari \d+ pedoman kampus", f"salah satu dari {n} pedoman kampus", text)
    INDEX.write_text(text, encoding="utf-8", newline="\n")
    readme = README.read_text(encoding="utf-8")
    README.write_text(re.sub(r"profil Umum, \d+ profil pedoman kampus", f"profil Umum, {n} profil pedoman kampus",
                             readme), encoding="utf-8", newline="\n")
    gen_site_pages.write(items)
    print(f"{n} campus profiles listed, one page each")


if __name__ == "__main__":
    main()
