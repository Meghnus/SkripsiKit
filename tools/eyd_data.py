"""EYD checker data pipeline.

    python tools/eyd_data.py build   # docs/research/eyd/baku-draft.tsv -> data/eyd/baku.tsv + gabungan.tsv
    python tools/eyd_data.py fetch   # dev only, network: pinned hunspell-id + SCOWL en_US -> data/eyd/

build() follows the promotion algorithm of the EYD plan, Task 6 (spec 4, 10.4; pre-flight F1, F46, F65):
only rows that KBBI confirms (kbbi_manual=ya), proposed A, not ambiguous and not ragam become A; every
other kept row is B. Pairs that differ only in spaces/hyphens go to gabungan.tsv (KT-02 for bound forms,
the hand-kept rule of src/gabungan-aturan.tsv for gabungan rows); kata-depan rows ship nowhere because
KD-01/KD-02 serve them from kata-depan.tsv. Hand rows in src/gabungan-tangan.tsv are merged every time.
Draft rows listed in src/keluarkan.tsv (id + reason, e.g. real-text false positives) never ship.
Any problem stops the build with SystemExit naming the draft row id.

fetch() downloads only from the official upstreams, checks every download against a pinned sha256
before anything is written, and never runs anything it downloads.
"""
from __future__ import annotations

import csv
import hashlib
import io
import re
import sys
import tarfile
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "eyd"
DRAFT = ROOT / "docs" / "research" / "eyd" / "baku-draft.tsv"

LICENCE = ("Copyright (c) 2026 Meghnus. PolyForm Noncommercial 1.0.0 atau lisensi komersial dari pemilik; "
           "lihat data/eyd/LICENSE-DATA.md.")
LICENCE_LINE = "# " + LICENCE

BAKU_COLS = ["id", "tidak_baku", "baku", "kategori", "jenis", "rujukan_eyd", "kbbi", "sumber", "catatan"]
GABUNGAN_COLS = ["salah", "benar", "aturan", "kategori", "sumber"]
GABUNGAN_RULES = {"KT-08", "KT-09", "KT-10", "KT-11"}
KD_HEADS = ("dari", "di", "ke")
MAX_CELL = 120

# --- pinned third-party sources (fetch) --------------------------------------------------------
HUNSPELL_REPO = "https://github.com/LibreOffice/dictionaries"
HUNSPELL_COMMIT = "40580c5dbb5b06fbf402b5864e736527b05cd2f5"   # "id: sync dictionaries to version v2.3.0"
HUNSPELL_RAW = "https://raw.githubusercontent.com/LibreOffice/dictionaries/" + HUNSPELL_COMMIT + "/id/"
HUNSPELL_FILES = {   # upstream file -> sha256 of the download
    "id_ID.dic": "775ff17a52801f3d2ee80120952fb44cc9bac6c3cf61740de775e439851a5803",
    "id_ID.aff": "c625d5b237a489c452cf1f9c666600103e8093667dff89e7030a24217995dc79",
    "LICENSE-dict": "97628afebc60f026f5c2b25d7491c46a5c4ee61f693e7cfa07fbd2c03605979b",
    "README-dict.adoc": "7c18fabf4169a4b7f0f7effac5309c26294d8cb354d9ed5cbc8ea2868abcf942",
}
SCOWL_VERSION = "2020.12.07"
SCOWL_URL = "https://downloads.sourceforge.net/wordlist/scowl-2020.12.07.tar.gz"   # linked from wordlist.aspell.net/other/
SCOWL_SHA256 = "5587667caa20c4891390c2d42dbb4d5c4c3f41bee77af1457ece3ba23fb859cc"
SCOWL_SIZES = (10, 20, 35, 40, 50)          # size 50 = every list up to 50
SCOWL_LISTS = ("english-words", "american-words")   # en_US, no variant lists, no special lists
EN_US_SHA256 = "6dc6cc302ed4453fe306b1d6fcc27016235409d9a80c62a2ab6146566329c716"   # generated en_US.txt
SUMBER_BEGIN = "<!-- fetch:begin (ditulis oleh tools/eyd_data.py fetch) -->"
SUMBER_END = "<!-- fetch:end -->"


def fail(msg: str):
    raise SystemExit("eyd_data: " + msg)


def squash(s: str) -> str:
    return s.lower().replace(" ", "").replace("-", "")


# --- TSV I/O -------------------------------------------------------------------------------------

def read_tsv(path: Path) -> tuple[list[str], list[dict]]:
    """Our own TSV: '#' comment lines, a header row, then rows; plain tab split, no quoting."""
    lines = [ln for ln in Path(path).read_text(encoding="utf-8").splitlines() if not ln.startswith("#")]
    if not lines:
        fail(f"{path}: no header row")
    head = lines[0].split("\t")
    rows = []
    for n, ln in enumerate(lines[1:], 2):
        if not ln.strip():
            continue
        cells = ln.split("\t")
        if len(cells) != len(head):
            fail(f"{path}: row {n} has {len(cells)} cells, header has {len(head)}")
        rows.append(dict(zip(head, cells)))
    return head, rows


def read_draft(path: Path) -> list[dict]:
    """The research draft keeps spreadsheet quoting ("" inside quoted cells)."""
    with open(path, encoding="utf-8", newline="") as f:
        rows = [r for r in csv.reader(f, delimiter="\t") if r and not r[0].startswith("#")]
    head = rows[0]
    out = []
    for r in rows[1:]:
        if len(r) != len(head):
            fail(f"{path}: row {r[:1]} has {len(r)} cells, header has {len(head)}")
        out.append(dict(zip(head, r)))
    return out


def write_tsv(path: Path, sumber: str, cols: list[str], rows: list[dict]) -> None:
    lines = [LICENCE_LINE, "# sumber: " + sumber, "\t".join(cols)]
    for r in rows:
        cells = [r[c] for c in cols]
        for c in cells:
            if "\t" in c or "\n" in c or "\r" in c:
                fail(f"{path.name}: cell with tab/newline: {c!r}")
            if len(c) > MAX_CELL:
                fail(f"{path.name}: cell longer than {MAX_CELL} chars: {c[:40]!r}...")
        lines.append("\t".join(cells))
    path.write_bytes(("\n".join(lines) + "\n").encode("utf-8"))


# --- lists ---------------------------------------------------------------------------------------

def load_kata_depan(data_dir: Path) -> dict[str, set[str]]:
    _, rows = read_tsv(Path(data_dir) / "kata-depan.tsv")
    out: dict[str, set[str]] = {"tertutup": set(), "kecuali": set(), "terbuka": set()}
    for r in rows:
        if r["jenis"] not in out:
            fail(f"kata-depan.tsv: unknown jenis {r['jenis']!r} for {r['kata']!r}")
        out[r["jenis"]].add(r["kata"].lower())
    return out


def covered_by_kd(tidak_baku: str, baku: str, lists: dict[str, set[str]]) -> str | None:
    """'tertutup' (KD-01) or 'terbuka' (KD-02) when the pair is head+tail(+pun) -> 'head tail( pun)'."""
    tb, bk = tidak_baku.lower(), baku.lower()
    for head in KD_HEADS:
        if not tb.startswith(head):
            continue
        rest = tb[len(head):]
        splits = [(rest, "")]
        if rest.endswith("pun"):
            splits.append((rest[:-3], " pun"))
        for tail, pun in splits:
            if not tail or bk != head + " " + tail + pun:
                continue
            for jenis in ("tertutup", "terbuka"):
                if tail in lists[jenis]:
                    return jenis
    return None


def short_note(text: str) -> str:
    """Draft notes carry only KBBI status remarks; drop the method boilerplate, cap the length."""
    t = re.sub(r"\s*\(cek aplikasi KBBI VI luring[^)]*\)", "", text)
    t = re.sub(r"\s+", " ", t).strip()
    if len(t) <= MAX_CELL:
        return t
    parts, out = t.split("; "), ""
    for p in parts:
        cand = p if not out else out + "; " + p
        if len(cand) > MAX_CELL - 1:
            break
        out = cand
    return (out or t[:MAX_CELL - 1]) + "…"


# --- build ---------------------------------------------------------------------------------------

def build(draft: Path = DRAFT, data_dir: Path = DATA, quiet: bool = True) -> dict:
    draft, data_dir = Path(draft), Path(data_dir)
    src = data_dir / "src"
    rows = read_draft(draft)
    kd = load_kata_depan(data_dir)
    _, turun_rows = read_tsv(src / "turun.tsv")
    turun = {r["kata"].lower() for r in turun_rows}
    _, aturan_rows = read_tsv(src / "gabungan-aturan.tsv")
    aturan: dict[str, str] = {}
    gab_ids = {r["id"] for r in rows if r["jenis"] == "gabungan"}   # entries for excluded rows are unused
    for r in aturan_rows:
        if r["aturan"] not in GABUNGAN_RULES:
            fail(f"src/gabungan-aturan.tsv: {r['id']} has rule {r['aturan']!r}, not one of KT-08..KT-11")
        if r["id"] in aturan:
            fail(f"src/gabungan-aturan.tsv: {r['id']} listed twice")
        if r["id"] not in gab_ids:
            fail(f"src/gabungan-aturan.tsv: {r['id']} is not a jenis=gabungan row of the draft")
        aturan[r["id"]] = r["aturan"]
    _, hand = read_tsv(src / "gabungan-tangan.tsv")
    _, out_rows = read_tsv(src / "keluarkan.tsv")
    all_ids = {r["id"] for r in rows}
    keluarkan: dict[str, str] = {}
    for r in out_rows:
        if r["id"] not in all_ids:
            fail(f"src/keluarkan.tsv: {r['id']} is not a row of the draft")
        if not r["alasan"].strip():
            fail(f"src/keluarkan.tsv: {r['id']} needs an alasan")
        keluarkan[r["id"]] = r["alasan"]

    baku_out: list[dict] = []
    gab_out: list[dict] = []
    stats = {"dropped": 0, "excluded": 0, "kata-depan": 0}
    for row in rows:
        rid = row["id"]
        m = row["kbbi_manual"].strip().lower()
        if m not in ("", "ya", "tidak"):
            fail(f"{rid}: kbbi_manual {row['kbbi_manual']!r} is not one of '', 'ya', 'tidak'")
        if rid in keluarkan:          # owner/controller ruling: the pair never ships (src/keluarkan.tsv)
            stats["excluded"] += 1
            if not quiet:
                print(f"eyd_data build: {rid} {row['tidak_baku']!r} excluded: {keluarkan[rid]}")
            continue
        if m == "tidak":
            stats["dropped"] += 1
            continue
        if row["jenis"] == "kata-depan":
            if covered_by_kd(row["tidak_baku"], row["baku"], kd) is None:
                fail(f"{rid}: kata-depan row {row['tidak_baku']!r} -> {row['baku']!r} is not served by "
                     "kata-depan.tsv (head di/ke/dari + a tertutup or terbuka tail)")
            stats["kata-depan"] += 1
            continue
        kat = "A" if (m == "ya" and row["kategori_usulan"] == "A" and row["ambigu"] == "tidak"
                      and row["jenis"] != "ragam" and row["tidak_baku"].lower() not in turun) else "B"
        same = squash(row["tidak_baku"]) == squash(row["baku"])
        if same and row["jenis"] == "bentuk-terikat":
            gab_out.append({"salah": row["tidak_baku"], "benar": row["baku"], "aturan": "KT-02",
                            "kategori": kat, "sumber": rid})
        elif same and row["jenis"] == "gabungan":
            if rid not in aturan:
                fail(f"{rid}: jenis=gabungan row {row['tidak_baku']!r} has no rule in src/gabungan-aturan.tsv")
            gab_out.append({"salah": row["tidak_baku"], "benar": row["baku"], "aturan": aturan[rid],
                            "kategori": kat, "sumber": rid})
        else:
            baku_out.append({"id": rid, "tidak_baku": row["tidak_baku"], "baku": row["baku"], "kategori": kat,
                             "jenis": row["jenis"], "rujukan_eyd": row["rujukan_eyd"],
                             "kbbi": "ya" if m == "ya" else "", "sumber": rid,
                             "catatan": short_note(row["catatan"])})
    for h in hand:
        if h["aturan"] not in GABUNGAN_RULES | {"KT-02"}:
            fail(f"src/gabungan-tangan.tsv: {h['salah']!r} has rule {h['aturan']!r}")
        if h["kategori"] not in ("A", "B"):
            fail(f"src/gabungan-tangan.tsv: {h['salah']!r} has kategori {h['kategori']!r}")
        if not h["sumber"].startswith("manual:") or len(h["sumber"]) <= len("manual:"):
            fail(f"src/gabungan-tangan.tsv: {h['salah']!r} needs sumber manual:<rule id>")
        gab_out.append({c: h[c] for c in GABUNGAN_COLS})

    seen: dict[str, str] = {}
    for r in baku_out:
        k = r["tidak_baku"].lower()
        if k in seen:
            fail(f"{r['sumber']}: tidak_baku {r['tidak_baku']!r} repeats {seen[k]}")
        seen[k] = r["sumber"]
    for r in gab_out:
        k = r["salah"].lower()
        if k in seen:
            fail(f"{r['sumber']}: {r['salah']!r} repeats {seen[k]} (baku.tsv and gabungan.tsv are disjoint)")
        seen[k] = r["sumber"]

    write_tsv(data_dir / "baku.tsv", "baku-draft.tsv", BAKU_COLS, baku_out)
    write_tsv(data_dir / "gabungan.tsv", "baku-draft.tsv + src/gabungan-tangan.tsv", GABUNGAN_COLS, gab_out)
    stats.update({
        "baku": len(baku_out), "baku_A": sum(r["kategori"] == "A" for r in baku_out),
        "gabungan": len(gab_out), "gabungan_A": sum(r["kategori"] == "A" for r in gab_out),
        "tangan": len(hand),
    })
    if not quiet:
        print("eyd_data build: " + ", ".join(f"{k}={v}" for k, v in stats.items()))
    return stats


# --- fetch (dev only, network) -------------------------------------------------------------------

def _download(url: str, sha: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "SkripsiKit-eyd-data/1"})
    with urllib.request.urlopen(req, timeout=300) as r:   # noqa: S310 (pinned https URLs only)
        data = r.read()
    got = hashlib.sha256(data).hexdigest()
    if got != sha:
        fail(f"sha256 mismatch for {url}: got {got}, pinned {sha}")
    return data


def scowl_en_us(tarball: bytes) -> tuple[bytes, str]:
    """en_US size 50, no variants, lower-case a-z words only (drops names, possessives, accents).

    Returns (en_US.txt bytes, text of the SCOWL Copyright file)."""
    words: set[str] = set()
    with tarfile.open(fileobj=io.BytesIO(tarball), mode="r:gz") as t:
        for lst in SCOWL_LISTS:
            for size in SCOWL_SIZES:
                f = t.extractfile(f"scowl-{SCOWL_VERSION}/final/{lst}.{size}")
                if f is None:
                    fail(f"SCOWL member {lst}.{size} missing")
                for w in f.read().decode("latin-1").splitlines():
                    w = w.strip()
                    if re.fullmatch(r"[a-z]+", w):
                        words.add(w)
        cf = t.extractfile(f"scowl-{SCOWL_VERSION}/Copyright")
        if cf is None:
            fail("SCOWL Copyright file missing")
        copyright_text = cf.read().decode("latin-1")
    return ("\n".join(sorted(words)) + "\n").encode("utf-8"), copyright_text


def _sha(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def fetch(data_dir: Path = DATA) -> dict:
    data_dir = Path(data_dir)
    got = {name: _download(HUNSPELL_RAW + name, sha) for name, sha in HUNSPELL_FILES.items()}
    tarball = _download(SCOWL_URL, SCOWL_SHA256)
    en_us, scowl_copyright = scowl_en_us(tarball)
    if _sha(en_us) != EN_US_SHA256:
        fail(f"generated en_US.txt sha256 {_sha(en_us)} differs from pinned {EN_US_SHA256}")

    (data_dir / "id_ID.dic").write_bytes(got["id_ID.dic"])
    (data_dir / "id_ID.aff").write_bytes(got["id_ID.aff"])
    (data_dir / "en_US.txt").write_bytes(en_us)
    lic_h = ("hunspell-id (id_ID.dic, id_ID.aff)\n"
             f"Sumber/source: {HUNSPELL_REPO}/tree/{HUNSPELL_COMMIT}/id\n"
             "Lisensi/licence: LGPL-3.0 (README: version 3 or any later; SPDX in id_ID.aff: LGPL-3.0-only).\n"
             "Berkas berikut disalin apa adanya dari upstream / verbatim upstream files follow.\n\n"
             "===== README-dict.adoc =====\n\n"
             + got["README-dict.adoc"].decode("utf-8")
             + "\n\n===== LICENSE-dict (GNU LGPL 3.0; the GNU GPL 3.0 it extends is in the repo LICENSE) =====\n\n"
             + got["LICENSE-dict"].decode("utf-8"))
    (data_dir / "LICENSE-hunspell-id.txt").write_bytes(lic_h.encode("utf-8"))
    lic_s = ("SCOWL (Spell Checker Oriented Word Lists), version " + SCOWL_VERSION + "\n"
             f"Sumber/source: {SCOWL_URL}\n"
             "en_US.txt is derived from it (see data/eyd/SUMBER.md). The SCOWL Copyright file follows verbatim.\n\n"
             + scowl_copyright)
    (data_dir / "LICENSE-SCOWL.txt").write_bytes(lic_s.encode("utf-8"))

    shas = {n: _sha((data_dir / n).read_bytes()) for n in
            ("id_ID.dic", "id_ID.aff", "en_US.txt", "LICENSE-hunspell-id.txt", "LICENSE-SCOWL.txt")}
    block = "\n".join([
        SUMBER_BEGIN,
        "",
        "| Berkas | sha256 | Sumber (URL, versi) | Lisensi |",
        "|---|---|---|---|",
        f"| `id_ID.dic` | {shas['id_ID.dic']} | {HUNSPELL_RAW}id_ID.dic (commit `{HUNSPELL_COMMIT}`) | LGPL-3.0 |",
        f"| `id_ID.aff` | {shas['id_ID.aff']} | {HUNSPELL_RAW}id_ID.aff (commit `{HUNSPELL_COMMIT}`) | LGPL-3.0 |",
        f"| `en_US.txt` | {shas['en_US.txt']} | {SCOWL_URL} (SCOWL {SCOWL_VERSION}, sha256 arsip "
        f"{SCOWL_SHA256}) | lisensi SCOWL |",
        f"| `LICENSE-hunspell-id.txt` | {shas['LICENSE-hunspell-id.txt']} | README-dict.adoc + LICENSE-dict, "
        f"commit `{HUNSPELL_COMMIT}` | - |",
        f"| `LICENSE-SCOWL.txt` | {shas['LICENSE-SCOWL.txt']} | berkas `Copyright` di arsip SCOWL {SCOWL_VERSION} | - |",
        "",
        f"Repositori hunspell-id di LibreOffice: {HUNSPELL_REPO} (folder `id/`, commit `{HUNSPELL_COMMIT}`, "
        "pesan \"id: sync dictionaries to version v2.3.0 (2022.09.21)\").",
        "",
        SUMBER_END,
    ])
    sumber = data_dir / "SUMBER.md"
    text = sumber.read_text(encoding="utf-8")
    i, j = text.find(SUMBER_BEGIN), text.find(SUMBER_END)
    if i < 0 or j < 0:
        fail("SUMBER.md lacks the fetch markers")
    sumber.write_bytes((text[:i] + block + text[j + len(SUMBER_END):]).encode("utf-8"))
    return shas


def main(argv: list[str]) -> int:
    if len(argv) != 1 or argv[0] not in ("build", "fetch"):
        print(__doc__)
        return 2
    if argv[0] == "build":
        build(quiet=False)
    else:
        for k, v in fetch().items():
            print(f"{k}  {v}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
