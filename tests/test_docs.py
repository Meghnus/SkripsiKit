"""The user guide must match the shipped behaviour: shortcut tables are generated from the key
profiles, campus list from the format profiles, and the known limitations must be documented."""
import html
import json
import re
import sys

from conftest import ROOT

sys.path.insert(0, str(ROOT / "tools"))
import gen_docs  # noqa: E402
import gen_site_pages  # noqa: E402

PANDUAN = ROOT / "docs" / "panduan"


def _guide():
    return (PANDUAN / "cara-pakai.html").read_text(encoding="utf-8")


def test_guide_is_in_sync_with_generator():
    for name, (_, out) in gen_docs.PAGES.items():
        assert out.read_text(encoding="utf-8") == gen_docs.build(name), "run: python tools/gen_docs.py"


def test_tab_map_lists_every_ribbon_group_and_control():
    """The map of the SkripsiKit tab is drawn from customUI.xml: every group in ribbon order, its controls and
    its menus' items, with the labels of id.json."""
    text = _guide()
    sec = text[text.index('<h2 id="peta-tab">'):text.index('<h2 id="shortcut">')]
    groups = gen_docs.ribbon_groups()
    assert [g for g, _ in groups] == ["Dokumen", "Struktur", "Isi", "Caption & Daftar", "Nomor Halaman", "Periksa",
                                      "SkripsiKit", "Bantuan"]
    pos = [sec.index(f'<span class="grp-name">{g.replace("&", "&amp;")}</span>') for g, _ in groups]
    assert pos == sorted(pos)
    for label in ("Setup Dokumen", "Petakan Ulang", "Generator", "Panel Periksa EYD", "Reset ke Default", "Tutorial"):
        assert f"<li>{label}</li>" in sec or f"<summary>{label}</summary>" in sec, label
    assert "<summary>Lainnya</summary>" in sec and "&amp;&amp;" not in sec


def test_pages_share_one_style_and_show_the_version():
    css = (gen_docs.SRC / "panduan.css").read_text(encoding="utf-8").rstrip("\n")
    for name in gen_docs.PAGES:
        text = (PANDUAN / f"{name}.html").read_text(encoding="utf-8")
        assert css in text and "{{" not in text
        assert f"Versi {gen_docs.app_version()}" in text and "Meghnus" in text


def test_every_binding_is_listed_with_its_label():
    text = _guide()
    labels = gen_docs.vba_labels()
    for name in ("ctrl", "alt"):
        data = json.loads((ROOT / "profiles" / "keys" / f"{name}.json").read_text(encoding="utf-8"))
        for b in data["bindings"]:
            assert f"<kbd>{b['keys']}</kbd></td><td>{labels[b['action']]}</td>" in text.replace("&amp;", "&")
    assert "<kbd>Alt+Shift+0</kbd></td><td>Matikan" in text
    assert "Alt+Shift+P" in text and "Ctrl+Alt+Shift+1" in text


def test_all_campus_profiles_listed():
    text = _guide()
    files = list((ROOT / "profiles" / "format").glob("kampus-*.json"))
    assert len(files) >= 77
    for p in files:
        d = json.loads(p.read_text(encoding="utf-8"))
        assert d["source"] in text and d["name"] in text
        if "repoPractice" in d:
            assert f"Praktik repositori tersedia ({d['repoPractice']['theses']} skripsi)." in text, p.stem
    assert text.count("Praktik repositori tersedia (") == sum(
        "repoPractice" in json.loads(p.read_text(encoding="utf-8")) for p in files)
    assert "Ikuti praktik repositori" in text and "tetap mengikuti pedoman" in text     # the option is explained


def test_site_lists_every_campus_profile():
    """docs/index.html (tools/gen_site_list.py): one searchable <li> per profile, keywords as data-k, and the
    stated count matches."""
    site = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    files = list((ROOT / "profiles" / "format").glob("kampus-*.json"))
    ul = site[site.index('<ul class="skk-pedoman" id="skk-pedoman">'):]
    ul = ul[:ul.index("</ul>")]
    assert ul.count("<li ") == len(files)
    for p in files:
        d = json.loads(p.read_text(encoding="utf-8"))
        pr = d.get("practice")
        mark = f' <small class="skk-bukti">terbukti di {pr["theses"]} skripsi {pr["years"]}</small>' if pr else ""
        rp = d.get("repoPractice")
        mark += f' <small class="skk-praktik">praktik repositori {rp["theses"]} skripsi</small>' if rp else ""
        link = f'<a href="pedoman/{p.stem.removeprefix("kampus-")}.html">{d["name"]}</a>'
        assert f'<li data-k="{" ".join(d["keywords"])}">{link}{mark}</li>' in ul, p.stem
    assert ul.count('class="skk-bukti"') == sum("practice" in json.loads(p.read_text(encoding="utf-8")) for p in files)
    assert "terbukti di N skripsi" in site and "repositori resmi" in site      # the mark is explained
    assert ul.count('class="skk-praktik"') == sum("repoPractice" in json.loads(p.read_text(encoding="utf-8"))
                                                   for p in files)
    assert "praktik repositori N skripsi" in site and "Ikuti praktik repositori" in site
    assert f"salah satu dari {len(files)} pedoman kampus" in site


def test_every_campus_has_a_page_with_the_applied_values():
    """docs/pedoman (tools/gen_site_pages.py): one page per profile, no leftovers, showing the resolved values."""
    raw = {d["id"]: d for d in (json.loads(p.read_text(encoding="utf-8"))
                                for p in (ROOT / "profiles" / "format").glob("*.json"))}
    campus = {i.removeprefix("kampus-") for i in raw if i.startswith("kampus-")}
    pages = {p.stem: p.read_text(encoding="utf-8") for p in (ROOT / "docs" / "pedoman").glob("*.html")}
    assert set(pages) == campus
    sitemap = (ROOT / "docs" / "sitemap.xml").read_text(encoding="utf-8")
    for name, text in pages.items():
        d = raw[f"kampus-{name}"]
        for _, lines in gen_site_pages.rows(gen_site_pages.resolve(d["id"], raw)):
            for label, value in lines:
                row = f'<tr><th scope="row">{html.escape(label)}</th><td>{html.escape(value)}</td></tr>'
                assert row in text, f"{name}: {label} (run: python tools/gen_site_list.py)"
        assert html.escape(d["source"]) in text and "bukan situs resmi" in text
        assert ("Ikuti praktik repositori" in text) == ("repoPractice" in d)
        assert f"/pedoman/{name}.html</loc>" in sitemap
    assert "atas 4, bawah 3, kiri 4, kanan 3 cm" in pages["undip-feb"]
    assert "BAB I → 1.1 → 1.1.1" in pages["undip-feb"] and "BAB I → A. → 1. → a." in pages["uny"]


def test_limitations_and_safety_notes_documented():
    guide, remove = _guide(), (PANDUAN / "cara-menghapus.html").read_text(encoding="utf-8")
    for needle in ("dua baris", "Perbarui Semua", "seluruh", "Nama-2.pdf", "Petakan Ulang", "Disabled Items",
                   "STARTUP", "Enable all macros", "pratinjau", "Normal.dotm"):
        assert needle in guide, needle
    for needle in ("Alt+Shift+0", "Reset ke Default", "Settings", "Hapus SkripsiKit", "uninstall.bat",
                   "Normal.dotm", "tetap rapi"):
        assert needle in remove, needle


def test_settings_controls_are_located_where_they_really_are():
    """M5: Gaya Ctrl/Alt, Reset ke Default and Petakan Ulang live in menus, not loose in the tab."""
    guide, remove = _guide(), (PANDUAN / "cara-menghapus.html").read_text(encoding="utf-8")
    assert "menu <strong>Pengaturan</strong>" in remove
    assert "tab SkripsiKit, menu <strong>Pengaturan</strong>" in guide
    assert "menu <strong>Lainnya</strong>" in guide
    for stale in ("Klik <strong>Gaya Ctrl</strong> atau <strong>Gaya Alt</strong> di tab SkripsiKit",
                  "<strong>Reset ke Default</strong> di tab SkripsiKit",
                  "Ganti gaya lewat tab SkripsiKit: "):
        assert stale not in guide and stale not in remove, stale


def test_pages_are_self_contained():
    for name in ("cara-pakai.html", "cara-menghapus.html"):
        text = (PANDUAN / name).read_text(encoding="utf-8")
        assert text.startswith("<!doctype html>") and 'charset="utf-8"' in text
        # the only web addresses are the two links of the Tutorial menu (support / reports), as plain links:
        # nothing is loaded from the web
        for url in re.findall(r'Public Const URL_\w+ As String = "([^"]+)"',
                              (ROOT / "src" / "vba" / "modExtras.bas").read_text(encoding="ascii")):
            text = text.replace(f'<a href="{url}">', "<a>")
        assert "http://" not in text and "https://" not in text and "<script" not in text


def _eyd_section():
    text = _guide()
    start = text.index('<h2 id="periksa-eyd">')
    return " ".join(text[start:text.index("<h2 ", start + 1)].split())   # line breaks as single spaces


def test_eyd_section_documents_limits():
    """Task 34: the "Periksa EYD" section names every way in, the marks, the live-check switches, the shortcut
    and the limits (P1, P3, P8, P11, P13, R1, R2, R4, Spike 1 OnTime cost), and says Word shows the
    exclusion-list underline after it is reopened (RW1-5, real-Word runs 7 and 8)."""
    sec = _eyd_section()
    for needle in ("Periksa EYD", "Hapus tanda abaikan", "Tandai sebagai kutipan data",
                   "Periksa saat mengetik di dokumen ini", "Ganti shortcut Periksa EYD", "Terapkan yang dipilih",
                   "Lewati teks miring", "kamus saya", "Matikan aturan ini", "Daftar Shortcut", "Diturunkan profil",
                   "A aman", "B saran", "C lanjutan", "Header, footer", "dilindungi", "Word 2007",
                   "kamus pengecualian", "semua</em> dokumen", "ditutup dan dibuka lagi", "Nyalakan pemeriksaan ejaan saat mengetik"):
        assert needle in sec, needle
    w2007 = sec[sec.index("<strong>Word 2007</strong>"):]
    w2007 = w2007[:w2007.index("</li>")]
    assert "Terapkan yang dipilih" in w2007 and "klik kanan" in w2007
    live = sec[sec.index("<code>OnTime</code>") - 400:sec.index("<code>OnTime</code>") + 400]
    assert "Periksa saat mengetik" in live and "2 detik" in live
    low = sec.lower()
    for stale in ("restart", "mulai ulang", "buka ulang", "tutup lalu buka", "buka lagi word", "nyalakan ulang"):
        assert stale not in low, stale
    assert "petik yang tidak ditutup tidak melewati apa pun" in low
    # review I1: a protected document blocks every fix (msg.eyd.applyProtected), so the advice is to remove the
    # protection; only a co-authored document falls back to applying one by one (msg.eyd.batchCoauthor)
    prot = sec[sec.index("<strong>Dokumen yang dilindungi</strong>"):]
    prot = prot[:prot.index("</li>")]
    assert "Buka proteksinya dulu" in prot and "Terapkan satu per satu" in prot and "satu per satu." not in prot
    coauth = sec[sec.index("<strong>Dokumen yang sedang disunting bersama orang lain</strong>"):]
    coauth = coauth[:coauth.index("</li>")]
    assert "Terapkan yang dipilih" in coauth and "Terapkan satu per satu." in coauth
    assert "proteksi" not in coauth
    # review M4: Hapus tanda abaikan may also offer to clear stray Word "Jangan periksa ejaan" marks
    assert "Jangan periksa ejaan" in sec


def test_drive_hotkey_and_native_shortcut_notes():
    """R32: Ctrl+Alt+G is taken by Google Drive on many PCs; R33: switched off, Alt+digit is Word's QAT."""
    guide, remove = _guide(), (PANDUAN / "cara-menghapus.html").read_text(encoding="utf-8")
    for needle in ("Google Drive", "Ctrl+Alt+G", "Alt+G", "Quick Access Toolbar"):
        assert needle in guide, needle
    assert "Quick Access Toolbar" in remove


def test_screenshots_are_inlined_with_alt_text():
    """The Word screenshots (tools/videoqa/guide_shots.py, guide_crop.py) sit in the page as WebP data URIs,
    each with an alt text and a caption; every image in docs/src/img is used."""
    import re
    template = (gen_docs.SRC / "cara-pakai.template.html").read_text(encoding="utf-8")
    used = set(re.findall(r"\{\{IMG:([a-z-]+)\}\}", template))
    assert used == {p.stem for p in (gen_docs.SRC / "img").glob("*.webp")}
    text = _guide()
    imgs = re.findall(r"<img [^>]*>", text)
    assert len(imgs) == len(used)
    for tag in imgs:
        assert 'src="data:image/webp;base64,' in tag and re.search(r'alt="[^"]{12,}"', tag), tag[:80]
    assert text.count("<figcaption>") == len(used)


def test_pages_carry_the_app_icon_in_the_browser_tab():
    """Owner 2026-11-27: the browser tab shows the SkripsiKit icon (docs/src/favicon.png, the 64 px image of
    installer/SkripsiKit.ico), inlined so the page stays one offline file."""
    import base64
    icon = base64.b64encode((gen_docs.SRC / "favicon.png").read_bytes()).decode("ascii")
    for name in gen_docs.PAGES:
        text = (PANDUAN / f"{name}.html").read_text(encoding="utf-8")
        assert f'<link rel="icon" type="image/png" href="data:image/png;base64,{icon}">' in text

