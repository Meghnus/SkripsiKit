"""Generate docs/panduan/cara-pakai.html and cara-menghapus.html from docs/src. The shortcut tables, the
campus list and the map of the SkripsiKit tab come from profiles/keys/*.json, profiles/format/kampus-*.json and
src/ribbon/customUI.xml, labels from modKeys.ActionLabel and profiles/lang/id.json, so the guide cannot drift
from the shipped behaviour (tests/test_docs.py checks that). Both pages share docs/src/panduan.css, the band
logo and the formatted-page drawing, inlined: the pages stay single self-contained files.

Run: python tools/gen_docs.py
"""
import base64
import html
import json
import os
import re
import subprocess
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "docs" / "src"
PAGES = {name: (SRC / f"{name}.template.html", ROOT / "docs" / "panduan" / f"{name}.html")
         for name in ("cara-pakai", "cara-menghapus")}
OUT = PAGES["cara-pakai"][1]
TEMPLATE_FILE = PAGES["cara-pakai"][0]



def _toggle_keys() -> str:
    src = (ROOT / "src" / "vba" / "modKeys.bas").read_text(encoding="ascii")
    return re.search(r'Public Const TOGGLE_KEYS As String = "([^"]+)"', src).group(1)


TOGGLE_KEYS = _toggle_keys()


def vba_labels() -> dict[str, str]:
    """Action id -> Indonesian label: modKeys.ActionLabel names a key (T("action.<id>")), the text is
    in profiles/lang/id.json (including the numbered families, whose text has a {0} for the number)."""
    src = (ROOT / "src" / "vba" / "modKeys.bas").read_text(encoding="ascii")
    texts = json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))
    labels = {aid: texts[key] for aid, key in re.findall(r'Case "([^"]+)": ActionLabel = T\("([^"]+)"\)', src)}
    pat = r'Case ((?:"[a-z0-9.]+",? ?)+)(?::|\r?\n\s*)\s*ActionLabel = T\("([^"]+)", Mid\$\(a, (\d+)\)\)'
    for m in re.finditer(pat, src):
        for aid in re.findall(r'"([^"]+)"', m.group(1)):
            labels[aid] = texts[m.group(2)].replace("{0}", aid[int(m.group(3)) - 1:])
    return labels


def key_rows(name: str, labels: dict[str, str]) -> list[tuple[str, str]]:
    data = json.loads((ROOT / "profiles" / "keys" / f"{name}.json").read_text(encoding="utf-8"))
    rows = [(b["keys"], labels.get(b["action"], b["action"])) for b in data["bindings"]]
    rows.append((TOGGLE_KEYS, labels["addin.toggle"]))
    return rows


def key_table(name: str, labels: dict[str, str]) -> str:
    rows = "".join(f"<tr><td><kbd>{html.escape(k)}</kbd></td><td>{html.escape(t)}</td></tr>\n"
                   for k, t in key_rows(name, labels))
    return ("<table>\n<thead><tr><th>Tombol</th><th>Fungsi</th></tr></thead>\n<tbody>\n"
            f"{rows}</tbody>\n</table>")


def campus_list() -> str:
    items = []
    for p in sorted((ROOT / "profiles" / "format").glob("kampus-*.json")):
        d = json.loads(p.read_text(encoding="utf-8"))
        pr = d.get("practice")
        proven = (f"<br><small><em>Terbukti pada {pr['theses']} skripsi repositori ({html.escape(pr['years'])}).</em>"
                  "</small>" if pr else "")
        rp = d.get("repoPractice")
        repo = (f"<br><small><em>Praktik repositori tersedia ({rp['theses']} skripsi).</em></small>" if rp else "")
        items.append(f"<li><strong>{html.escape(d['name'])}</strong><br>"
                     f"<small>Sumber: {html.escape(d['source'])}</small>{proven}{repo}</li>")
    return '<ul class="campus">\n' + "\n".join(items) + "\n</ul>"


def app_version() -> str:
    m = re.search(r'#define AppVersion "([^"]+)"', (ROOT / "installer" / "SkripsiKit.iss").read_text(encoding="utf-8"))
    return m.group(1)


def web_links() -> dict[str, str]:
    """The Tutorial menu links (modExtras URL_SUPPORT / URL_UPDATE / URL_REPORT): one source for the add-in
    and the guide."""
    src = (ROOT / "src" / "vba" / "modExtras.bas").read_text(encoding="ascii")
    return {k: re.search(rf'Public Const {k} As String = "([^"]+)"', src).group(1)
            for k in ("URL_SUPPORT", "URL_UPDATE", "URL_REPORT")}


def _ribbon_items(node, ns: str, texts: dict[str, str]) -> str:
    """The labelled controls under node; a group's menus fold open (details), nested menus nest. A split
    button shows as its own button, with the items of its menu."""
    out = []
    for c in node:
        cid = c.get("id")
        kids_node = c
        if c.tag == ns + "splitButton":
            cid, kids_node = c.find(ns + "button").get("id"), c.find(ns + "menu")
        label = (c.get("label") or texts.get(f"ribbon.{cid}.label")) if cid else None
        if not label:
            continue                                     # separators carry no label
        label = html.escape(label.replace("&&", "&").replace("{0}", app_version()))
        kids = _ribbon_items(kids_node, ns, texts) if kids_node is not None else ""
        if kids and node.tag == ns + "group":
            out.append(f"<li><details><summary>{label}</summary><ul>{kids}</ul></details></li>")
        elif kids:
            out.append(f"<li>{label}<ul>{kids}</ul></li>")
        else:
            out.append(f"<li>{label}</li>")
    return "".join(out)


def ribbon_groups() -> list[tuple[str, str]]:
    """(group label, its controls as <li> items) in ribbon order, from customUI.xml and id.json."""
    texts = json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))
    root = ET.parse(ROOT / "src" / "ribbon" / "customUI.xml").getroot()
    ns = root.tag.split("}")[0] + "}"
    return [(texts[f"ribbon.{g.get('id')}.label"].replace("&&", "&"), _ribbon_items(g, ns, texts))
            for g in root.iter(ns + "group")]


def ribbon_map() -> str:
    groups = "".join(f'<li><ul>{items}</ul><span class="grp-name">{html.escape(name)}</span></li>\n'
                     for name, items in ribbon_groups())
    return f'<ol class="ribbon" aria-label="Tab SkripsiKit">\n{groups}</ol>'


def build(name: str = "cara-pakai") -> str:
    labels = vba_labels()
    text = PAGES[name][0].read_text(encoding="utf-8")
    parts = {
        "{{STYLE}}": (SRC / "panduan.css").read_text(encoding="utf-8").rstrip("\n"),
        "{{LOGO}}": (SRC / "logo-band.svg").read_text(encoding="utf-8").rstrip("\n"),
        "{{SHEET}}": (SRC / "sheet.svg").read_text(encoding="utf-8").rstrip("\n"),
        "{{FAVICON}}": "data:image/png;base64," + base64.b64encode((SRC / "favicon.png").read_bytes()).decode("ascii"),
        "{{VERSION}}": app_version(),
        "{{CTRL}}": key_table("ctrl", labels),
        "{{ALT}}": key_table("alt", labels),
        "{{CAMPUS}}": campus_list(),
        "{{RIBBON}}": ribbon_map(),
        **{"{{%s}}" % k: v for k, v in web_links().items()},
    }
    for key, value in parts.items():
        text = text.replace(key, value)
    return re.sub(r'\{\{IMG:([a-z-]+)\}\}" width="(\d+)"', sized_image, text)


def webp_size(data: bytes) -> tuple[int, int]:
    """Pixel width and height from a WebP header (VP8X, VP8 or VP8L chunk)."""
    kind = data[12:16]
    if kind == b"VP8X":
        return 1 + int.from_bytes(data[24:27], "little"), 1 + int.from_bytes(data[27:30], "little")
    if kind == b"VP8 ":
        return int.from_bytes(data[26:28], "little") & 0x3FFF, int.from_bytes(data[28:30], "little") & 0x3FFF
    if kind == b"VP8L":
        bits = int.from_bytes(data[21:25], "little")
        return 1 + (bits & 0x3FFF), 1 + ((bits >> 14) & 0x3FFF)
    raise ValueError("not a WebP image")


def sized_image(m: re.Match) -> str:
    """src plus width and height (the shown width, the height from the image's own aspect ratio), so the
    browser reserves the space before the image is decoded."""
    data = (SRC / "img" / f"{m.group(1)}.webp").read_bytes()
    pw, ph = webp_size(data)
    width = int(m.group(2))
    return f'{image_uri(m.group(1))}" width="{width}" height="{round(width * ph / pw)}"'


def image_uri(name: str) -> str:
    """A screenshot from docs/src/img (tools/videoqa/guide_shots.py + guide_crop.py), inlined as a data URI:
    the guide stays one self-contained file."""
    data = (SRC / "img" / f"{name}.webp").read_bytes()
    return "data:image/webp;base64," + base64.b64encode(data).decode("ascii")


EDGE = [Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Microsoft/Edge/Application/msedge.exe",
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Microsoft/Edge/Application/msedge.exe"]


def print_pdf(page: Path) -> Path | None:
    """docs/panduan/<page>.pdf next to the HTML, printed by a headless Edge with a throwaway profile (the
    user's own Edge profile is never touched). None when Edge is missing: the add-in then opens the HTML."""
    edge = next((e for e in EDGE if e.exists()), None)
    if edge is None:
        print("Edge not found: no PDF guide")
        return None
    out = page.with_suffix(".pdf")
    with tempfile.TemporaryDirectory(prefix="sk-pdf-") as profile:
        subprocess.run([str(edge), "--headless", "--disable-gpu", "--no-first-run", f"--user-data-dir={profile}",
                        "--no-pdf-header-footer", f"--print-to-pdf={out}", page.resolve().as_uri()],
                       check=True, capture_output=True, timeout=180)
    out.write_bytes(relative_links(out.read_bytes()))
    return out


def relative_links(pdf: bytes) -> bytes:
    """Edge writes links to the other guide page as file:///<this checkout>/...: keep only the file name, so
    the PDF holds no local path (the reader resolves it next to the PDF). Padded with spaces to the same
    length, so the cross-reference offsets stay valid."""
    def short(m: re.Match) -> bytes:
        new = b"/URI (" + m.group(1) + b")"
        return new + b" " * (len(m.group(0)) - len(new))
    return re.sub(rb"/URI \(file:///[^)]*/([^/)]+)\)", short, pdf)


if __name__ == "__main__":
    for name, (_, out) in PAGES.items():
        out.write_text(build(name), encoding="utf-8", newline="\n")
        print(f"wrote {out}")
    pdf = print_pdf(OUT)
    if pdf:
        print(f"wrote {pdf}")
