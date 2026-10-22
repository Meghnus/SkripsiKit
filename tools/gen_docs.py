"""Generate docs/panduan/cara-pakai.html. The shortcut tables and the campus list come from
profiles/keys/*.json and profiles/format/kampus-*.json, labels from modKeys.ActionLabel, so the
guide cannot drift from the shipped behaviour (tests/test_docs.py checks that).

Run: python tools/gen_docs.py
"""
import html
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "panduan" / "cara-pakai.html"
TEMPLATE_FILE = ROOT / "docs" / "src" / "cara-pakai.template.html"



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
        items.append(f"<li><strong>{html.escape(d['name'])}</strong><br>"
                     f"<small>Sumber: {html.escape(d['source'])}</small></li>")
    return "<ul>\n" + "\n".join(items) + "\n</ul>"


def build() -> str:
    labels = vba_labels()
    text = TEMPLATE_FILE.read_text(encoding="utf-8")
    return (text.replace("{{CTRL}}", key_table("ctrl", labels))
                .replace("{{ALT}}", key_table("alt", labels))
                .replace("{{CAMPUS}}", campus_list()))


if __name__ == "__main__":
    OUT.write_text(build(), encoding="utf-8", newline="\n")
    print(f"wrote {OUT}")
