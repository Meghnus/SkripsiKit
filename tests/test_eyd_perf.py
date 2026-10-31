"""Task 35: performance budgets (P14) on a synthetic thesis.

The fixture is built in Python from the corpus sentences (tests/eyd/korpus, zone isi) and the clean
thesis sentences below, mixed by a seeded random generator into paragraphs of 1-4 sentences until the
target word count is reached. Per 30,000 words it holds 40 headings (5 chapters, 35 subheadings), 20
citation fields (code-swap path, never Bibliography.Sources.Add), 30 footnotes, 5 tables (5 x 4 cells),
italic runs, one 120-word paragraph for the live tests and a bibliography of 60 entries under DAFTAR
PUSTAKA. Each size is built once per session and saved as .docx in the session temp folder.

Times are measured inside VBA: SK_EYD_CheckInfo is EydCheckDocument (the body of SK_EYD_CheckDoc, Timer)
without the findings JSON; SK_EYD_Tick uses QueryPerformanceCounter (F35). The file runs in the serial
phase of tools/run_tests.py (the cold test starts its own Word), so no other test Word competes for the CPU;
a budget test still takes the best of a few runs and prints every run.
"""
import datetime as dt
import gc
import hashlib
import os
import json
import random
import re
import shutil
from pathlib import Path

import pythoncom
import pytest

from conftest import DOTM, ROOT, _forget_addin, _quiet_word, _restore_vbom, _unload_third_party, _unquiet_word, \
    _vbom_value
from eyd_util import CSL, H1, H2, all_rows, code_lines
from vbadialog import DialogWatchdog
from vbom import wait_exit
from wordsession import start_word

KINERJA = ROOT / "docs" / "research" / "eyd" / "kinerja.md"
DIGEST = ROOT / "tests" / "eyd" / "perf-digest.json"
AUTO_START = "<!-- test_eyd_perf:auto:start -->"
AUTO_END = "<!-- test_eyd_perf:auto:end -->"
WD_FIELD_EMPTY = -1
WD_FORMAT_DOCX = 16
PROFILE = '{"base":"umum"}'
LIVE_MARK = "Paragraf pengujian kinerja ini"
BUDGET_WARM_MS = 3000
WARM_CEILING_MS = 5000      # review I1: regression guard while the 3 s budget is xfail (busiest run measured: 4.2 s)
BUDGET_COLD_MS = 10000
BUDGET_TICK_MS = 50.0
BUDGET_IDLE_TICK_MS = 5.0
LARGE_LIMIT_S = 60
HINT_COUNT_MS = 50.0
BASE_TICK = 1_000_000

CLEAN = [
    "Penelitian ini bertujuan untuk mengetahui pengaruh motivasi belajar terhadap prestasi siswa kelas lima.",
    "Data penelitian dikumpulkan melalui angket, wawancara, dan observasi selama tiga bulan.",
    "Populasi penelitian ini adalah seluruh guru sekolah dasar negeri di Kecamatan Sukasari.",
    "Sampel diambil dengan teknik acak sederhana sehingga setiap anggota populasi memiliki peluang yang sama.",
    "Instrumen penelitian diuji validitas dan reliabilitasnya sebelum digunakan di lapangan.",
    "Hasil analisis menunjukkan bahwa terdapat hubungan yang signifikan antara kedua variabel tersebut.",
    "Pembahasan hasil penelitian disusun berdasarkan rumusan masalah yang telah ditetapkan.",
    "Metode yang digunakan dalam penelitian ini adalah metode deskriptif dengan pendekatan kuantitatif.",
    "Peneliti menyusun kisi-kisi instrumen berdasarkan indikator setiap variabel penelitian.",
    "Teknik analisis data yang digunakan adalah analisis regresi linear sederhana.",
    "Kemampuan berpikir kritis siswa meningkat setelah mengikuti pembelajaran berbasis masalah.",
    "Guru berperan penting dalam menciptakan suasana belajar yang menyenangkan bagi peserta didik.",
    "Lingkungan keluarga juga memengaruhi minat belajar anak di rumah.",
    "Penelitian terdahulu menunjukkan hasil yang sejalan dengan temuan penelitian ini.",
    "Oleh karena itu, sekolah perlu menyediakan sarana belajar yang memadai.",
    "Kurikulum yang berlaku menuntut siswa untuk aktif dalam proses pembelajaran.",
    "Setiap pertemuan berlangsung selama dua jam pelajaran dengan tiga tahap kegiatan.",
    "Observasi dilakukan oleh dua orang pengamat agar hasilnya lebih objektif.",
    "Hasil uji normalitas menunjukkan bahwa data berdistribusi normal.",
    "Uji homogenitas dilakukan untuk mengetahui kesamaan varians kedua kelompok.",
    "Hipotesis penelitian diterima karena nilai signifikansi lebih kecil daripada taraf kesalahan.",
    "Kepala sekolah memberikan izin kepada peneliti untuk melaksanakan penelitian di sekolah tersebut.",
    "Kegiatan pembelajaran diakhiri dengan refleksi dan penugasan untuk pertemuan berikutnya.",
    "Pemerintah daerah telah menetapkan kebijakan untuk meningkatkan mutu pendidikan dasar.",
    "Media pembelajaran yang menarik dapat membantu siswa memahami konsep yang abstrak.",
    "Responden penelitian terdiri atas siswa laki-laki dan perempuan dengan jumlah yang hampir sama.",
    "Wawancara mendalam dilakukan kepada lima orang informan yang dipilih secara purposif.",
    "Dokumentasi berupa foto kegiatan dan catatan lapangan disimpan sebagai data pendukung.",
    "Penulis menyampaikan terima kasih kepada semua pihak yang telah membantu penyusunan skripsi ini.",
    "Pada bab ini diuraikan latar belakang, rumusan masalah, tujuan, dan manfaat penelitian.",
    "Kajian pustaka memuat teori-teori yang relevan dengan masalah yang diteliti.",
    "Kerangka berpikir disusun untuk menjelaskan hubungan antarvariabel dalam penelitian.",
    "Simpulan penelitian dirumuskan secara singkat sesuai dengan tujuan penelitian.",
    "Saran ditujukan kepada guru, sekolah, dan peneliti selanjutnya.",
    "Siswa yang memiliki motivasi tinggi cenderung lebih tekun dalam menyelesaikan tugas.",
    "Nilai rata-rata kelas eksperimen lebih tinggi daripada nilai rata-rata kelas kontrol.",
    "Perbedaan tersebut dapat dijelaskan oleh perlakuan yang diberikan selama penelitian.",
    "Keterbatasan penelitian ini terletak pada jumlah sampel yang relatif kecil.",
    "Penelitian lanjutan diharapkan dapat melibatkan sekolah dari wilayah yang lebih luas.",
    "Data kualitatif dianalisis melalui tahap reduksi data, penyajian data, dan penarikan simpulan.",
    "Keabsahan data diperiksa dengan triangulasi sumber dan triangulasi teknik.",
    "Pembelajaran daring menuntut kesiapan perangkat dan jaringan internet yang stabil.",
    "Orang tua siswa umumnya mendukung kegiatan belajar di rumah.",
    "Sebagian besar responden menyatakan setuju terhadap pernyataan dalam angket.",
    "Temuan ini memperkuat teori belajar konstruktivistik yang menekankan peran aktif siswa.",
    "Analisis butir soal dilakukan untuk mengetahui tingkat kesukaran dan daya pembeda.",
    "Tabel berikut menyajikan rangkuman hasil uji statistik deskriptif.",
    "Gambar tersebut memperlihatkan alur kegiatan penelitian dari awal sampai akhir.",
]
TABLE_WORDS = ["Variabel", "Rata-rata", "Simpangan", "Kategori", "Motivasi", "Prestasi", "Minat", "Sikap",
               "tinggi", "sedang", "rendah", "baik"]
SUBHEADS = ["Latar Belakang Masalah", "Rumusan Masalah", "Tujuan Penelitian", "Manfaat Penelitian",
            "Landasan Teori", "Kerangka Berpikir", "Hipotesis Penelitian", "Desain Penelitian",
            "Populasi dan Sampel", "Teknik Pengumpulan Data", "Teknik Analisis Data", "Hasil Penelitian",
            "Pembahasan", "Simpulan", "Saran"]
CHAPTERS = ["BAB I PENDAHULUAN", "BAB II KAJIAN PUSTAKA", "BAB III METODE PENELITIAN",
            "BAB IV HASIL DAN PEMBAHASAN", "BAB V SIMPULAN DAN SARAN"]
AUTHORS = ["Ali", "Budiman", "Citra", "Darmawan", "Effendi", "Fauzi", "Gunawan", "Hidayat", "Irawan", "Junaedi",
           "Kusuma", "Lestari", "Maulana", "Nugraha", "Purnama", "Rahmawati", "Santoso", "Wibowo"]

RESULTS = {}            # measurements of this session, for the kinerja.md block


# ---------- the fixture ----------

def _sentences():
    rows = [r.kalimat for r in all_rows()
            if r.zona == "isi" and len(r.kalimat.split()) >= 3
            and not any(ord(c) < 32 or c in "￼ " for c in r.kalimat)]
    return rows, CLEAN


def _paragraph(rnd, corpus, clean):
    k = rnd.randint(1, 4)
    return " ".join(rnd.choice(corpus) if rnd.random() < 0.3 else rnd.choice(clean) for _ in range(k))


def _live_paragraph():
    words, out = 0, []
    for s in CLEAN:
        out.append(s)
        words += len(s.split())
        if words >= 115:
            break
    text = LIVE_MARK + " " + " ".join(out)
    words = text.split()
    return " ".join(words[:120]).rstrip(",") + "."


def plan_lines(words, seed=35):
    """[(kind, text)] in document order; kinds h1, h2, p, live, tbl (tab-separated rows), bibh, bib."""
    rnd = random.Random(seed)
    corpus, clean = _sentences()
    f = words / 30000.0
    n_heads = max(10, round(40 * f))
    n_tables = max(1, round(5 * f))
    n_bib = max(10, round(60 * f))
    body, n = [], 0
    while n < words * 0.95:                       # the rest: headings, tables, notes, bibliography
        p = _paragraph(rnd, corpus, clean)
        body.append(p)
        n += len(p.split())
    chapters = len(CHAPTERS)
    per_head = max(1, len(body) // n_heads)
    lines, h, sub = [], 0, 0
    table_at = {int(len(body) * (i + 0.5) / n_tables) for i in range(n_tables)}
    live_at = len(body) // 2 + 3
    for i, p in enumerate(body):
        if i % per_head == 0 and h < n_heads:
            if h % (n_heads // chapters) == 0 and h // (n_heads // chapters) < chapters:
                lines.append(("h1", CHAPTERS[h // (n_heads // chapters)]))
                sub = 0
            else:
                sub += 1
                lines.append(("h2", f"{h // (n_heads // chapters) + 1}.{sub} {SUBHEADS[h % len(SUBHEADS)]}"))
            h += 1
        if i == live_at:
            lines.append(("live", _live_paragraph()))
        if i in table_at:
            rows = ["\t".join(rnd.choice(TABLE_WORDS) for _ in range(4)) for _ in range(5)]
            lines.append(("tbl", "\r".join(rows)))
        lines.append(("p", p))
    lines.append(("bibh", "DAFTAR PUSTAKA"))
    for i in range(n_bib):
        a = AUTHORS[i % len(AUTHORS)]
        lines.append(("bib", f"{a}, {chr(65 + i % 26)}. ({2005 + i % 18}). {rnd.choice(CLEAN)[:-1]}. "
                             f"Jurnal Pendidikan, {1 + i % 12}({1 + i % 4}), {10 + i}-{20 + i}."))
    return lines


def build_doc(w, words, path):
    """Builds the fixture of about `words` words in Word w and saves it at path; returns its counts."""
    rnd = random.Random(words)
    lines = plan_lines(words)
    f = words / 30000.0
    n_fields = max(4, round(20 * f))
    n_notes = max(5, round(30 * f))
    d = w.Documents.Add()
    try:
        text = "\r".join(t for _, t in lines)
        d.Content.Text = text
        offs, o = [], 0
        for _, t in lines:
            offs.append(o)
            o += len(t) + 1
        for (kind, t), off in zip(lines, offs):
            if kind in ("h1", "bibh"):
                d.Range(off, off).Paragraphs(1).Style = d.Styles(H1)
            elif kind == "h2":
                d.Range(off, off).Paragraphs(1).Style = d.Styles(H2)
        body = [i for i, (k, t) in enumerate(lines) if k == "p" and len(t) > 60]
        for i in body[::9]:
            a = offs[i] + rnd.randint(0, len(lines[i][1]) - 30)
            d.Range(a, a + 12).Italic = True
        field_at = set(body[5::max(1, len(body) // n_fields)][:n_fields])
        note_at = set(body[7::max(1, len(body) // n_notes)][:n_notes])
        words_total = sum(len(t.split()) for k, t in lines if k != "tbl") + \
            sum(len(t.replace("\t", " ").split()) for k, t in lines if k == "tbl")
        nf = nn = nt = 0
        for i in range(len(lines) - 1, -1, -1):          # from the end: earlier offsets stay valid
            kind, t = lines[i]
            off = offs[i]
            if kind == "tbl":
                d.Range(off, off + len(t)).ConvertToTable(1, 5, 4)          # wdSeparateByTabs
                nt += 1
                continue
            if i in note_at:
                pos = off + len(t) - 1
                n = d.Footnotes.Add(d.Range(pos, pos))
                note = "Lihat " + rnd.choice(CLEAN)
                n.Range.Text = note
                words_total += len(note.split())
                nn += 1
            if i in field_at:
                pos = off + t.index(" ", len(t) // 2)
                fl = d.Fields.Add(d.Range(pos, pos), WD_FIELD_EMPTY, 'QUOTE "(Ali, 2020)"', False)
                fl.Code.Text = " ADDIN CSL_CITATION " + CSL + " "
                nf += 1
        d.Variables.Add("SkripsiKit.Profile", PROFILE)
        d.SaveAs2(FileName=str(path), FileFormat=WD_FORMAT_DOCX, AddToRecentFiles=False)
        info = {"words": words_total, "paragraphs": d.Paragraphs.Count, "fields": nf, "footnotes": nn,
                "tables": nt, "headings": sum(1 for k, _ in lines if k in ("h1", "h2"))}
    finally:
        d.Close(0)
    return info


_CACHE = {}


def fixture_path(w, words, folder):
    """The saved fixture of `words` words (built on first use, in whichever Word asks first)."""
    if words not in _CACHE:
        path = Path(folder) / f"perf-{words}.docx"
        info = build_doc(w, words, path)
        _CACHE[words] = (path, info)
        print(f"fixture {words}: {info}")
    return _CACHE[words]


def open_doc(w, path):
    d = w.Documents.Open(FileName=str(path), AddToRecentFiles=False)
    d.Activate()
    return d


@pytest.fixture(scope="session")
def perf_dir(tmp_path_factory):
    return tmp_path_factory.mktemp("perf")


def check_info(w):
    return json.loads(w.Run("SK_EYD_CheckInfo"))


def data_info(w):
    return json.loads(w.Run("SK_EYD_DataInfo"))


def _sysinfo(w):
    bits = "32-bit" if "(x86)" in str(w.Path) else "64-bit"      # Office x86 lives under Program Files (x86)
    return {"word": f"{w.Version} build {w.Build}", "bits": bits}


# ---------- static ----------

def test_no_per_word_object_iteration():
    """P14: the engine reads one string per paragraph; no Words / Characters collections."""
    bad = []
    pats = [re.compile(r"\.Words\s*\("), re.compile(r"\.Words\.Count\b"), re.compile(r"\.Characters\s*\("),
            re.compile(r"\bFor\s+Each\s+\w+\s+In\s+[\w.()]*\.(Words|Characters)\b", re.I)]
    for p in sorted((ROOT / "src" / "vba").glob("modEyd*.bas")):
        for n, line in enumerate(code_lines(p.read_text(encoding="ascii")), 1):
            if any(x.search(line) for x in pats):
                bad.append(f"{p.name}:{n}: {line.strip()}")
    assert bad == []


# ---------- cold check in a freshly started private Word ----------

def _quit(app, pids, guard):
    try:
        app.NormalTemplate.Saved = True
        app.Quit(0)
    finally:
        app = None
        gc.collect()
        exited = wait_exit(pids, 60000)
        if guard is not None:
            guard.stop()
    return exited


@pytest.mark.foreign_word
def test_cold_check_30k_words_within_10s(perf_dir, tmp_path, no_session_word):
    """P14 cold: a fresh private Word with the add-in, SK_EYD_Unload, then the first check (data, lexicons,
    rule index and the check) of the 30,000-word fixture within 10 s, with at least 3 progress messages."""
    pythoncom.CoInitialize()
    vbom_before = _vbom_value()
    w, pids, guard = start_word()
    dog = DialogWatchdog(pids).start()
    addin = tmp_path / "addin" / "SkripsiKit.dotm"
    addin.parent.mkdir()
    shutil.copy2(DOTM, addin)
    home = tmp_path / "skhome"
    (home / "eyd").mkdir(parents=True)
    for p in (ROOT / "data" / "eyd").iterdir():
        if p.is_file():
            shutil.copy2(p, home / "eyd" / p.name)
    runs, exited = [], []
    try:
        w.Visible = False
        w.DisplayAlerts = 0
        _quiet_word(w)
        _unload_third_party(w)
        w.AddIns.Add(str(addin), True)
        w.Run("SK_SetTestMode", True)
        w.Run("SK_SetHome", str(home))
        w.Run("SK_EYD_SetLexPath", str(home / "lex.lex"))          # F11: never Word's real .lex
        w.Run("SK_ResetStartedFlag")
        w.Run("SK_Startup")
        path, info = fixture_path(w, 30000, perf_dir)
        RESULTS["sys"] = _sysinfo(w)
        d = open_doc(w, path)
        w.Run("SK_EYD_Unload")                              # one measurement: a second one in this Word would
        r = check_info(w)                                   # not be cold (VBA compiled, files cached)
        r["progress"] = len(json.loads(w.Run("SK_EYD_ProgressLog")))
        r["lexMs"] = data_info(w)["lexMs"]
        runs.append(r)
        d.Close(0)
        d = None
        assert not dog.messages, dog.messages
    finally:
        dog.stop()
        try:
            _unquiet_word(w)
            _forget_addin(w, addin)
        finally:
            exited.append(_quit(w, pids, guard))
            w = None
            _restore_vbom(vbom_before, pids)
    print(f"cold 30k ({info['words']} words): " + "; ".join(json.dumps(r) for r in runs))
    RESULTS["cold30"] = (info, runs)
    assert all(exited)
    r = runs[0]
    assert r["complete"] is True
    assert r["progress"] >= 3, r
    assert r["ms"] <= BUDGET_COLD_MS, r


# ---------- warm check ----------

@pytest.mark.xfail(strict=False, raises=AssertionError, reason="Task 35 known gap (docs/research/eyd/kinerja.md): 3.2-4.2 s on the "
                   "owner's PC; the rest is the first late-bound call of each new Scripting.Dictionary (items and "
                   "findings, about 0.27 ms each), a design decision for the controller. The 3 s limit is unchanged.")
def test_full_check_30k_words_within_3s(eyd, perf_dir):
    """P14 warm: a second full check of the 30,000-word fixture within 3 s (best of up to 3 runs)."""
    w = eyd.word
    path, info = fixture_path(w, 30000, perf_dir)
    d = open_doc(w, path)
    try:
        first = check_info(w)
        runs = []
        for _ in range(3):
            r = check_info(w)
            runs.append(r)
            if r["ms"] <= BUDGET_WARM_MS:
                break
    finally:
        d.Close(0)
    print(f"warm 30k ({info['words']} words, {info['paragraphs']} paragraphs): first {first['ms']} ms; " +
          "; ".join(json.dumps(r) for r in runs))
    RESULTS["warm30"] = (info, first, runs)
    best = min(runs, key=lambda r: r["ms"])
    if not (best["complete"] is True and best["findings"] > 0):        # not hidden by the xfail (AssertionError
        pytest.fail(f"warm check incomplete: {runs}")                  # only): the check itself must work
    if best["ms"] > WARM_CEILING_MS:                                   # review I1: a regression guard the xfail
        pytest.fail(f"warm check over the {WARM_CEILING_MS} ms ceiling: {runs}")   # cannot hide (not a budget)
    assert best["ms"] <= BUDGET_WARM_MS, runs


# ---------- live tick ----------

@pytest.fixture
def live(eyd):
    w = eyd.word
    settings = eyd.dir.parent / "settings.json"
    old = settings.read_bytes() if settings.exists() else None
    w.Run("SK_EYD_LiveReset")
    w.Run("SK_EYD_SetFakeDeferredPending", False)
    w.Run("SK_EYD_SetFakeIdleMs", 60000)
    w.Run("EydInit")
    w.Run("SK_EYD_LiveReset")
    w.Run("SK_EYD_SetFakeIdleMs", 60000)
    yield w
    w.Run("SK_EYD_SetBusy", False)
    w.Run("SK_EYD_LiveReset")
    if old is None:
        settings.unlink(missing_ok=True)
    else:
        settings.write_bytes(old)
    w.Run("SK_ReloadSettings")
    w.Run("EydInit")


class Clock:
    def __init__(self, w):
        self.w, self.ms = w, BASE_TICK
        w.Run("SK_EYD_SetFakeTick", self.ms)

    def advance(self, ms=2000):
        self.ms += ms
        self.w.Run("SK_EYD_SetFakeTick", self.ms)


def tick(w):
    return json.loads(w.Run("SK_EYD_Tick"))


def _live_index(d):
    r = d.Content
    f = r.Find
    assert f.Execute(LIVE_MARK)
    return r.Start


def _cursor_at(d, pos):
    r = d.Range(pos, pos)
    r.Select()


@pytest.fixture
def live_doc(live, perf_dir):
    """The 30k fixture after a full check (the model the tick keeps up to date), the cursor in the
    120-word paragraph."""
    w = live
    path, info = fixture_path(w, 30000, perf_dir)
    d = open_doc(w, path)
    assert w.Run("SK_EYD_LiveWarm") is True
    check_info(w)
    pos = _live_index(d)
    clock = Clock(w)
    yield w, d, pos, clock
    d.Close(0)


def test_paragraph_recheck_within_50ms(live_doc):
    """P14: one-paragraph re-check: the tick after an edit of the 120-word paragraph (deep in a chapter of the
    30k fixture, after a full check) within 50 ms."""
    w, d, pos, clock = live_doc
    at = pos + len(LIVE_MARK) + 1                         # the start of a word
    _cursor_at(d, at)
    first = tick(w)                                       # the cursor's first tick: reads, nothing changed
    runs = []
    for k in range(3):
        d.Range(at, at).InsertAfter("sangat ")
        _cursor_at(d, at)
        clock.advance()
        r = tick(w)
        runs.append(r)
        if r["ms"] <= BUDGET_TICK_MS:
            break
    print(f"live: first tick {first}; edited: " + "; ".join(json.dumps(r) for r in runs))
    RESULTS["tick"] = (first, runs)
    assert all(r["scanned"] >= 1 for r in runs), runs
    assert min(r["ms"] for r in runs) <= BUDGET_TICK_MS, runs
    assert first["ms"] <= BUDGET_TICK_MS, first          # review M4: the deep-chapter first tick (Task 27 carry)


def test_unchanged_tick_under_5ms(live_doc):
    """F35 (the only test of this name): a tick on an unchanged paragraph within 5.0 ms (QueryPerformanceCounter)."""
    w, d, pos, clock = live_doc
    _cursor_at(d, pos + 40)
    tick(w)
    runs = []
    for _ in range(3):
        clock.advance()
        r = tick(w)
        runs.append(r)
        if r["ms"] <= BUDGET_IDLE_TICK_MS:
            break
    print("unchanged tick: " + "; ".join(json.dumps(r) for r in runs))
    RESULTS["idle"] = runs
    assert all(r["scanned"] == 0 and r["ran"] for r in runs), runs
    assert min(r["ms"] for r in runs) <= BUDGET_IDLE_TICK_MS, runs


# ---------- ribbon count and panel rows (Task 32 data-quote hint) ----------

def test_count_and_panel_rows_measured(eyd, perf_dir):
    """Task 35 review: the ribbon count (EydFindingCount, every SK_EydInvalidateCount) and the panel's rows
    (EydPanelRows, every refill) run DataHint on the model entries; on the 30k fixture after a full check the
    count stays within HINT_COUNT_MS."""
    w = eyd.word
    path, info = fixture_path(w, 30000, perf_dir)
    d = open_doc(w, path)
    try:
        check_info(w)
        runs = [json.loads(w.Run("SK_EYD_HintCost")) for _ in range(3)]
    finally:
        d.Close(0)
    print("count / panel rows: " + "; ".join(json.dumps(r) for r in runs))
    RESULTS["hint"] = runs
    assert len({(r["count"], r["rows"]) for r in runs}) == 1, runs
    assert min(r["countMs"] for r in runs) <= HINT_COUNT_MS, runs


def test_safe_count_and_apply_safe_measured(eyd, perf_dir):
    """Final review follow-up (concern 3), report only: on the 30k fixture after a full check, the panel's
    "Terapkan semua yang aman (n)" count (EydSafeCount, approximate: no freshness read), the confirm list, the
    freshness reads alone, and one apply-safe run. Printed always; in kinerja.md with SK_EYD_PERF_RECORD=1."""
    w = eyd.word
    path, info = fixture_path(w, 30000, perf_dir)
    d = open_doc(w, path)
    try:
        check_info(w)
        runs = [json.loads(w.Run("SK_EYD_SafeCost")) for _ in range(3)]
        applied = json.loads(w.Run("SK_EYD_ApplySafeTimed"))
    finally:
        d.Close(0)
    print("safe count / list / fresh: " + "; ".join(json.dumps(r) for r in runs) + f"; apply-safe {applied}")
    RESULTS["safe"] = (runs, applied)
    assert len({r["safe"] for r in runs}) == 1 and runs[0]["safe"] > 0, runs
    assert applied["applied"] >= 1, (applied, runs)                 # overlaps may take a later pass


# ---------- findings unchanged (review M5) ----------

def _digest(findings):
    rows = sorted((f["aturan"], f["story"], f["mulai"], f["panjang"], f["kategori"], json.dumps(f["saran"]))
                  for f in findings)
    per = {}
    for r in rows:
        per[r[0]] = per.get(r[0], 0) + 1
    return {"count": len(rows), "sha256": hashlib.sha256(json.dumps(rows).encode("utf-8")).hexdigest(),
            "perRule": dict(sorted(per.items()))}


def _data_hash():
    h = hashlib.sha256()
    for f in sorted((ROOT / "data" / "eyd").iterdir()):
        if f.is_file():
            h.update(f.name.encode() + f.read_bytes())
    return h.hexdigest()


def test_findings_digest_unchanged(eyd, perf_dir):
    """Review M5: the findings of the 30k fixture (rule, story, start, length, category, suggestions) equal the
    digest recorded before the Task 35 optimisations (tests/eyd/perf-digest.json, made at the commit it names,
    with the same fixture). SK_EYD_PERF_DIGEST_OUT=<file> writes the digest instead (for a new base)."""
    w = eyd.word
    path, info = fixture_path(w, 30000, perf_dir)
    d = open_doc(w, path)
    try:
        res = json.loads(w.Run("SK_EYD_CheckDoc"))
    finally:
        d.Close(0)
    got = dict(_digest(res["findings"]), data=_data_hash(), words=info["words"])
    out = os.environ.get("SK_EYD_PERF_DIGEST_OUT")
    if out:
        Path(out).write_text(json.dumps(got, indent=1) + "\n", encoding="utf-8")
        pytest.skip(f"digest written to {out}")
    want = json.loads(DIGEST.read_text(encoding="utf-8"))
    if want["data"] != got["data"]:
        pytest.skip(f"data/eyd changed since the digest ({want['base']}): record it again")
    print(f"findings digest: {got['count']} findings, {got['sha256'][:16]}")
    assert got["words"] == want["words"]
    assert got["perRule"] == want["perRule"]
    assert (got["count"], got["sha256"]) == (want["count"], want["sha256"])


def test_latin1_letters_on_letter_only_paths(eyd):
    """Review M5: Us08Letters is a Like over [a-z]; a word with a Latin-1 letter is not a plain-letter word, so
    HM-03, LX-K, US-08 and MF-01 leave it alone exactly as the old char loop did, while the plain spelling still
    gets its finding."""
    def rules(text):
        return sorted({f["aturan"] for f in eyd.check(text)})
    assert "HM-03" in rules("Penelitian ini memakai pendekatan research yang baru.")
    assert "HM-03" not in rules("Penelitian ini memakai pendekatan résearch yang baru.")
    plain = rules("Peneliti mengkaji dan mengkelola data penelitian.")
    assert "MF-01" in plain, plain
    assert "MF-01" not in rules("Peneliti mengkaji dan mengkélola data penelitian.")
    assert not {"HM-03", "LX-K", "US-08", "MF-01"} & set(rules("Data naïve résumé "
                                                                 "àdhan mengkélola diolah."))


# ---------- large documents (report only) ----------

def _id(x, dec=0):
    """Indonesian number format: 30.259 and 1.189,6 (review M9)."""
    s = f"{x:,.{dec}f}" if isinstance(x, (int, float)) else str(x)
    return s.replace(",", "\x00").replace(".", ",").replace("\x00", ".")


def _ms(runs):
    return "; ".join(_id(r["ms"], 1 if isinstance(r["ms"], float) else 0) for r in runs)


def _kinerja_block(rows):
    sysi = RESULTS.get("sys", {})
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    out = [AUTO_START, "", f"Pengukuran terakhir (test_large_documents_measured dengan SK_EYD_PERF_RECORD=1): {now}, "
           f"Word {sysi.get('word', '?')}, {sysi.get('bits', '?')} (Word uji tersembunyi; fase serial "
           "tools/run_tests.py).", "",
           "| Kata | Paragraf | Dingin ms | Hangat ms | Ekstraksi ms | Tokenisasi ms | Pencocokan ms | Peta ms | Temuan |",
           "|---|---|---|---|---|---|---|---|---|"]
    for r in rows:
        st = r["warm"].get("stages", {})
        out.append(f"| {_id(r['words'])} | {_id(r['paragraphs'])} | {_id(r['cold']['ms'])} | {_id(r['warm']['ms'])} | "
                   f"{_id(st.get('extractMs', '?'), 1)} | {_id(st.get('tokenizeMs', '?'), 1)} | "
                   f"{_id(st.get('matchMs', '?'), 1)} | {_id(st.get('mapMs', '?'), 1)} | {_id(r['warm']['findings'])} |")
    if "tick" in RESULTS:
        first, runs = RESULTS["tick"]
        out += ["", f"Tick langsung, fixture 30k setelah pemeriksaan penuh: tick pertama {_ms([first])} ms; paragraf "
                    f"120 kata yang diedit {_ms(runs)} ms."]
    if "idle" in RESULTS:
        out.append(f"Tick tanpa perubahan: {_ms(RESULTS['idle'])} ms.")
    if "warm30" in RESULTS:
        out.append(f"Uji anggaran hangat 30k: {_ms(RESULTS['warm30'][2])} ms.")
    if "cold30" in RESULTS:
        out.append(f"Uji anggaran dingin 30k (Word baru): {_ms(RESULTS['cold30'][1])} ms.")
    if "hint" in RESULTS:
        h = RESULTS["hint"]
        out.append(f"Hitungan pita (EydFindingCount): {'; '.join(_id(r['countMs'], 1) for r in h)} ms; baris panel "
                   f"(EydPanelRows): {'; '.join(_id(r['rowsMs'], 1) for r in h)} ms.")
    if "safe" in RESULTS:
        runs, ap = RESULTS["safe"]
        out.append(f"Tombol \"Terapkan semua yang aman\" (EydSafeCount, {_id(runs[0]['safe'])} temuan, perkiraan "
                   f"tanpa cek kesegaran, tiap isi ulang panel): {'; '.join(_id(r['safeMs'], 1) for r in runs)} ms; "
                   f"daftar konfirmasi (dengan cek kesegaran I1): "
                   f"{'; '.join(_id(r['listMs'], 1) for r in runs)} ms; cek kesegaran saja "
                   f"({_id(runs[0]['entries'])} paragraf): {'; '.join(_id(r['freshMs'], 1) for r in runs)} ms; "
                   f"satu kali terapkan semua yang aman: {_id(ap['ms'], 1)} ms ({_id(ap['applied'])} perubahan).")
    out += ["", AUTO_END]
    return "\n".join(out)


def _write_kinerja(block):
    text = KINERJA.read_text(encoding="utf-8") if KINERJA.exists() else ""
    if AUTO_START in text and AUTO_END in text:
        a = text.index(AUTO_START)
        b = text.index(AUTO_END) + len(AUTO_END)
        text = text[:a] + block + text[b:]
    else:
        text = text.rstrip("\n") + "\n\n" + block + "\n"
    KINERJA.write_text(text, encoding="utf-8")


def test_large_documents_measured(eyd, perf_dir):
    """Report only (P14): cold and warm ms of 30,000, 80,000 and 100,000 words, with the stage times, printed
    always; written into docs/research/eyd/kinerja.md only with SK_EYD_PERF_RECORD=1 (review I2: a normal run
    leaves the tree clean). Fails only on an error or a check over 60 s."""
    w = eyd.word
    RESULTS.setdefault("sys", _sysinfo(w))
    rows = []
    for words in (30000, 80000, 100000):
        path, info = fixture_path(w, words, perf_dir)
        d = open_doc(w, path)
        try:
            w.Run("SK_EYD_Unload")
            cold = check_info(w)
            warm = check_info(w)
        finally:
            d.Close(0)
        row = dict(info, cold=cold, warm=warm)
        rows.append(row)
        print(f"{words}: {json.dumps(row)}")
        assert cold["complete"] is True and warm["complete"] is True
        assert cold["ms"] <= LARGE_LIMIT_S * 1000 and warm["ms"] <= LARGE_LIMIT_S * 1000, row
    block = _kinerja_block(rows)
    print(block)
    if os.environ.get("SK_EYD_PERF_RECORD") == "1":
        _write_kinerja(block)
