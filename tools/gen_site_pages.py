"""One page per campus profile for the site: docs/pedoman/<slug>.html (slug = profile id without "kampus-") and
docs/sitemap.xml. Every value shown is the resolved profile (umum + overrides), so a page says what SkripsiKit
applies; the per-value page numbers and quotes stay in the research note it links to.

The version line compares the resolved values with the release tags (git): the first release from which the
values are the same as now. A key an old release did not have yet counts as today's Umum default, so a new
feature is not reported as a change of every campus.

Run through tools/gen_site_list.py.
"""
import html
import json
import re
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "pedoman"
SITE = "https://meghnus.github.io/SkripsiKit"
REPO = "https://github.com/Meghnus/SkripsiKit"
FORM = "https://forms.gle/i1pGNP15GKfWbfHv6"
META = {"id", "extends", "version", "name", "nameEn", "source", "sourceEn", "keywords", "research", "practice"}

# Name as in the profile (the part before " - " or " (") -> full name, for people who search for it.
FULL = {
    "Atma Jaya": "Universitas Katolik Indonesia Atma Jaya", "BINUS University": "Universitas Bina Nusantara",
    "Gunadarma": "Universitas Gunadarma", "IPB University": "Institut Pertanian Bogor",
    "Mercu Buana": "Universitas Mercu Buana", "Telkom University": "Universitas Telkom",
    "Trisakti": "Universitas Trisakti", "UAD": "Universitas Ahmad Dahlan", "UB": "Universitas Brawijaya",
    "UGM": "Universitas Gadjah Mada", "UII": "Universitas Islam Indonesia",
    "UIN Jakarta": "UIN Syarif Hidayatullah Jakarta", "UIN Malang": "UIN Maulana Malik Ibrahim Malang",
    "UINSA": "UIN Sunan Ampel Surabaya", "ULM": "Universitas Lambung Mangkurat",
    "UM": "Universitas Negeri Malang", "UMM": "Universitas Muhammadiyah Malang",
    "UMS": "Universitas Muhammadiyah Surakarta", "UMY": "Universitas Muhammadiyah Yogyakarta",
    "UNAIR": "Universitas Airlangga", "UNAND": "Universitas Andalas", "UNDIP": "Universitas Diponegoro",
    "UNEJ": "Universitas Jember", "UNESA": "Universitas Negeri Surabaya", "UNHAS": "Universitas Hasanuddin",
    "UNILA": "Universitas Lampung", "UNIMED": "Universitas Negeri Medan", "UNISBA": "Universitas Islam Bandung",
    "UNJ": "Universitas Negeri Jakarta", "UNM": "Universitas Negeri Makassar",
    "UNMUL": "Universitas Mulawarman", "UNNES": "Universitas Negeri Semarang",
    "UNP": "Universitas Negeri Padang", "UNPAD": "Universitas Padjadjaran", "UNRI": "Universitas Riau",
    "UNS": "Universitas Sebelas Maret", "UNSRAT": "Universitas Sam Ratulangi",
    "UNTAN": "Universitas Tanjungpura", "UNUD": "Universitas Udayana", "UNY": "Universitas Negeri Yogyakarta",
    "UPN Veteran Jakarta": "UPN \u201cVeteran\u201d Jakarta",
    "UPN Veteran Jawa Timur": "UPN \u201cVeteran\u201d Jawa Timur", "USU": "Universitas Sumatera Utara",
}
PAPER = {"A4": "A4 (21 × 29,7 cm)", "A5": "A5 (14,8 × 21 cm)", "B5": "B5 (17,6 × 25 cm)",
         "Kuarto": "Kuarto (21,5 × 28 cm)"}
POS = {"topRight": "kanan atas", "topCenter": "tengah atas", "topLeft": "kiri atas", "bottomRight": "kanan bawah",
       "bottomCenter": "tengah bawah", "bottomLeft": "kiri bawah", "none": "tidak ditampilkan",
       "outside": "kanan atas di halaman ganjil, kiri atas di halaman genap",
       "outsideBottom": "kanan bawah di halaman ganjil, kiri bawah di halaman genap"}
ALIGN = {"justify": "rata kiri dan kanan", "left": "rata kiri", "center": "tengah", "right": "rata kanan"}
esc = html.escape


def slug(d: dict) -> str:
    return d["id"].removeprefix("kampus-")


def merge(base: dict, over: dict) -> dict:
    out = dict(base)
    for k, v in over.items():
        out[k] = merge(out[k], v) if isinstance(v, dict) and isinstance(out.get(k), dict) else v
    return out


def resolve(pid: str, raw: dict[str, dict]) -> dict:
    d = raw[pid]
    return merge(resolve(d["extends"], raw), d) if d.get("extends") else d


def values(pid: str, raw: dict[str, dict], defaults: dict) -> dict | None:
    """The formatting values only (no names, sources, notes); None when the profile does not exist."""
    if pid not in raw:
        return None
    return {k: v for k, v in merge(defaults, resolve(pid, raw)).items() if k not in META}


def git(*args: str) -> str:
    return subprocess.run(["git", *args], cwd=ROOT, check=True, capture_output=True, encoding="utf-8").stdout


def releases() -> list[tuple[str, dict[str, dict]]]:
    """[(version, {profile id: raw profile})], oldest first."""
    tags = [t for t in git("tag", "--list", "v*").split() if re.fullmatch(r"v\d+(\.\d+)+", t)]
    out = []
    for tag in sorted(tags, key=lambda t: [int(n) for n in t[1:].split(".")]):
        raw = {}
        for path in git("ls-tree", "--name-only", tag, "profiles/format/").split():
            d = json.loads(git("show", f"{tag}:{path}"))
            raw[d["id"]] = d
        out.append((tag[1:], raw))
    return out


def version_note(pid: str, raw: dict, history: list) -> str:
    now, found, before = values(pid, raw, raw["umum"]), "", None
    for version, old in reversed(history):
        before = values(pid, old, raw["umum"])
        if before != now:
            break
        found = version
    if not found:
        return "Nilai terbaru ini akan ada di versi berikutnya."
    if before is None:
        return f"Tersedia sejak versi {found}, dan nilainya belum berubah."
    if before == now:
        return f"Nilainya tidak berubah sejak versi {found}."
    return f"Terakhir diubah di versi {found}. Memakai versi yang lebih lama? Perbarui dulu."


def num(x: float) -> str:
    return f"{x:g}".replace(".", ",")


def font_style(h: dict) -> str:
    return ", ".join(["tebal" if h["bold"] else "tidak tebal"] + (["miring"] if h["italic"] else []))


def numbering(p: dict) -> list[str]:
    """Example numbers of the chapter and the next three levels (HeadingDefaultFormat, modStyles.bas)."""
    n = p["numbering"]
    if n["preset"] == "tanpa-nomor":
        return []
    chapter = f"{n['chapterLabel']} {'1' if n['chapterNumber'] == 'arabic' else 'I'}".strip() + n["chapterSuffix"]
    return [chapter] + (["A.", "1.", "a."] if n["preset"] == "huruf" else ["1.1", "1.1.1", "1.1.1.1"])


def front_pages(pid: str) -> list[tuple[str, str]]:
    """Whether Kerangka Dokumen has the campus's own cover and approval page (profiles/covers)."""
    path = ROOT / "profiles" / "covers" / f"{pid}.json"
    data = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    return [(label, "sesuai pedoman ini, lewat tombol Kerangka" if key in data
             else "bentuk umum (contoh lengkapnya belum ditemukan di pedoman)")
            for key, label in (("cover", "Sampul"), ("approval", "Lembar pengesahan"))]


def rows(p: dict) -> list[tuple[str, list[tuple[str, str]]]]:
    pg, m, b, h, c = p["page"], p["page"]["margin"], p["body"], p["headings"], p["captions"]
    fn, bib, q, pn = p["footnote"], p["bibliography"], p["blockQuote"], p["pageNumbers"]
    margin = f"atas {num(m['top'])}, bawah {num(m['bottom'])}, kiri {num(m['left'])}, kanan {num(m['right'])} cm"
    if m["mirror"]:
        margin += "; dicerminkan untuk cetak bolak-balik"
    if m["gutter"]:
        margin += f"; ditambah ruang jilid {num(m['gutter'])} cm"
    levels = numbering(p)
    case = {"title": "Huruf Kapital Tiap Kata", "sentence": "Huruf kapital di awal saja"}

    def head(level: str) -> str:
        x = h[level]
        letters = "HURUF KAPITAL" if x["capsInGuide"] else case.get(x.get("case"), "")
        return ", ".join(s for s in (f"{num(x['size'])} pt", font_style(x), ALIGN[x["align"]], letters) if s)

    first = pn["body"]["chapterFirstPage"]
    per_chapter = c["numbering"] == "perChapter"
    figure = "Gambar 2.1, Tabel 2.1 (nomor bab ikut)" if per_chapter else "Gambar 1, Tabel 1 (urut sampai akhir)"
    return [
        ("Halaman", [("Kertas", PAPER[pg["paper"]]), ("Margin", margin)]),
        ("Teks isi", [
            ("Huruf", f"{b['font']} {num(b['size'])} pt"), ("Spasi baris", num(b["lineSpacing"])),
            ("Perataan", ALIGN[b["align"]]), ("Baris pertama paragraf", f"menjorok {num(b['firstLineIndent'])} cm")]),
        ("Judul", [
            ("Penomoran", " → ".join(levels) if levels else "judul tanpa nomor"),
            ("Judul bab", head("1")), ("Subbab", head("2")), ("Anak subbab", head("3"))]),
        ("Nomor halaman", [
            ("Bagian awal", f"i, ii, iii di {POS[pn['front']['position']]}"),
            ("Bagian isi", f"1, 2, 3 di {POS[pn['body']['position']]}"),
            ("Halaman pertama bab", POS[first] if first == "none" else f"di {POS[first]}")]),
        ("Gambar dan tabel", [
            ("Penomoran", figure),
            ("Letak judul", "tabel di atas; gambar di " + ("atas" if c["figurePosition"] == "above" else "bawah")),
            ("Perataan judul", ALIGN[c["align"]])]),
        ("Kutipan, catatan kaki, daftar pustaka", [
            ("Kutipan panjang", f"menjorok {num(q['leftIndent'])} cm, spasi {num(q['lineSpacing'])}"),
            ("Catatan kaki", f"{num(fn['size'])} pt, nomor " + ("mulai lagi dari 1 tiap bab"
                             if fn["restart"] == "perChapter" else "berlanjut sampai akhir")),
            ("Daftar pustaka", f"baris kedua menjorok {num(bib['hanging'])} cm, spasi {num(bib['lineSpacing'])}, "
                               f"jarak antarsumber {num(bib['spaceAfter'])} pt")]),
        ("Sampul dan lembar pengesahan", front_pages(p["id"])),
    ]


def practice_note(d: dict) -> str:
    rp = d.get("repoPractice")
    if not rp:
        return ""
    names = {"pageNumbers.body.position": "nomor halaman isi di {}"}
    parts = [names[k].format(POS[v]) for k, v in rp["values"].items()]      # KeyError = describe the new key here
    return (f'<p class="note"><b>Praktik di repositori berbeda.</b> Pada {rp["theses"]} skripsi '
            f'{esc(rp["years"])} yang sudah disahkan, yang lazim dipakai: {esc("; ".join(parts))}. Kalau dosen Anda '
            'memakai kebiasaan itu, centang <b>Ikuti praktik repositori</b> di Setup Dokumen.</p>')


def split_name(name: str) -> tuple[str, str]:
    """("UNDIP", "Fakultas Hukum"); the unit is '' for a university-wide guideline."""
    campus, _, unit = name.partition(" - ")
    return campus.removesuffix(" (pedoman universitas)"), unit


def page(d: dict, raw: dict, items: list[dict], history: list) -> str:
    p = resolve(d["id"], raw)
    campus, unit = split_name(d["name"])
    full = FULL.get(campus, campus)
    kind = "Tesis dan Disertasi" if unit == "Pascasarjana" else "Skripsi"
    title = f"Format {kind} {campus}" + (f" {unit}" if unit else "")
    b, m = p["body"], p["page"]["margin"]
    desc = (f"Format {kind.lower()} {full}{', ' + unit if unit else ''}: margin {num(m['top'])}-{num(m['bottom'])}-"
            f"{num(m['left'])}-{num(m['right'])} cm (atas, bawah, kiri, kanan), {b['font']} {num(b['size'])}, spasi "
            f"{num(b['lineSpacing'])}, nomor halaman, dan judul bab. Terapkan otomatis di Word.")
    body = "".join(
        f'<tr class="g"><th colspan="2" scope="colgroup">{esc(group)}</th></tr>'
        + "".join(f'<tr><th scope="row">{esc(k)}</th><td>{esc(v)}</td></tr>' for k, v in lines)
        for group, lines in rows(p))
    others = [x for x in items if x is not d and FULL.get(split_name(x["name"])[0], split_name(x["name"])[0]) == full]
    more = ("<h2>Pedoman lain di kampus ini</h2><ul>" + "".join(
        f'<li><a href="{slug(x)}.html">{esc(x["name"])}</a></li>' for x in others) + "</ul>") if others else ""
    url = f"{SITE}/pedoman/{slug(d)}.html"
    return f"""<!doctype html>
<html lang="id">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(title)} | SkripsiKit</title>
<meta name="description" content="{esc(desc)}">
<link rel="canonical" href="{url}">
<link rel="icon" type="image/png" href="../web/favicon.png">
<link rel="stylesheet" href="../web/pedoman.css">
<meta name="theme-color" content="#142c52">
<meta property="og:type" content="article">
<meta property="og:locale" content="id_ID">
<meta property="og:title" content="{esc(title)}">
<meta property="og:description" content="{esc(desc)}">
<meta property="og:url" content="{url}">
<meta property="og:image" content="{SITE}/web/og.jpg">
</head>
<body>
<header><a class="mark" href="../index.html">SkripsiKit</a><nav><a href="../index.html#bab-4">Semua pedoman</a><a href="../index.html#unduh">Unduh</a></nav></header>
<main>
<h1>{esc(title)}</h1>
<p class="full">{esc(full)}{f"<br>{esc(unit)}" if unit else ""}</p>
<p>Ini format yang diterapkan SkripsiKit di Word kalau Anda memilih pedoman <b>{esc(d["name"])}</b>.</p>
<table>{body}</table>
{practice_note(d)}
<h2>Sumber</h2>
<p>{esc(d["source"])}.</p>
<p>Yang tidak diatur pedoman mengikuti profil Umum SkripsiKit. Asal tiap nilai, dengan nomor halaman pedomannya, ada di <a href="{REPO}/blob/main/{d["research"]}">catatan riset</a>.</p>
<p class="note">Halaman ini bukan situs resmi {esc(full)}. Pedoman bisa berubah dan sering berbeda antarfakultas, jadi cocokkan dengan pedoman terbaru dan arahan dosen pembimbing Anda.</p>
<h2>Terapkan di Word</h2>
<ol>
<li>Pasang SkripsiKit (gratis, Word desktop 2010 ke atas di Windows).</li>
<li>Di tab <b>SkripsiKit</b>, klik <b>Setup Dokumen</b>.</li>
<li>Di kolom Pedoman, pilih <b>{esc(d["name"])}</b>, lalu <b>Terapkan</b>.</li>
</ol>
<p class="get"><a href="{REPO}/releases/latest/download/SkripsiKit-Setup.exe">Unduh SkripsiKit</a></p>
<p class="small">{version_note(d["id"], raw, history)} Nomor versi Anda ada di Word: panah Tutorial, Cek Pembaruan.</p>
<p class="small">Ada nilai yang tidak sesuai? <a href="{FORM}">Kirim koreksi atau pedoman terbaru</a>.</p>
{more}
</main>
<footer><a href="../panduan/cara-pakai.html">Cara Pakai</a> &middot; <a href="{REPO}">Kode sumber</a> &middot; &copy; 2026 Meghnus</footer>
</body>
</html>
"""


def write(items: list[dict]) -> None:
    raw = {d["id"]: d for d in (json.loads(f.read_text(encoding="utf-8"))
                                for f in (ROOT / "profiles" / "format").glob("*.json"))}
    history = releases()
    OUT.mkdir(exist_ok=True)
    for old in OUT.glob("*.html"):
        if f"kampus-{old.stem}" not in raw:
            old.unlink()
    for d in items:
        (OUT / f"{slug(d)}.html").write_text(page(d, raw, items, history), encoding="utf-8", newline="\n")
    urls = ["", "rilis.html", "panduan/cara-pakai.html", "panduan/cara-menghapus.html"]
    urls += [f"pedoman/{slug(d)}.html" for d in items]
    locs = "".join(f"<url><loc>{SITE}/{u}</loc></url>\n" for u in urls)
    (ROOT / "docs" / "sitemap.xml").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
        f"{locs}</urlset>\n", encoding="utf-8", newline="\n")
