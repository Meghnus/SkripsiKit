# Kinerja pemeriksa EYD (Tugas 35, P14)

Anggaran P14 (Word 2021 x64): pemeriksaan penuh hangat 30.000 kata ≤ 3 s; dingin (muat data pertama kali
termasuk) ≤ 10 s dengan indikator kemajuan; pemeriksaan ulang satu paragraf (tick langsung) ≤ 50 ms; 80.000 dan
100.000 kata diukur dan dicatat. Uji: `tests/test_eyd_perf.py` (fase serial `tools/run_tests.py`, karena uji
dingin memakai Word privat yang baru dan karena anggaran tidak boleh diukur sambil pekerja lain berjalan).

## Cara mengukur

- Fixture dibuat di Python dari kalimat korpus (`tests/eyd/korpus`, zona isi; 30 %) dan kalimat skripsi bersih
  di file uji (70 %), 1-4 kalimat per paragraf, sampai jumlah kata tercapai. Per 30.000 kata: 40 judul (5 bab,
  35 subbab), 20 field sitasi (jalur tukar kode, tanpa `Bibliography.Sources.Add`), 30 catatan kaki, 5 tabel
  5 x 4, run miring, satu paragraf 120 kata untuk uji tick, dan DAFTAR PUSTAKA 60 entri. Fixture 30k:
  30.259 kata, 1.535 paragraf, 1.029 temuan.
- Waktu diukur di dalam VBA: `SK_EYD_CheckInfo` adalah `EydCheckDocument` (isi `SK_EYD_CheckDoc`, Timer) tanpa
  JSON temuan; `SK_EYD_Tick` memakai QueryPerformanceCounter (F35). Tahap per pemeriksaan penuh ada di
  `SK_EYD_CheckInfo` → `stages` (ekstraksi, tokenisasi, pencocokan, peta), diisi hanya selama pemeriksa bekerja
  (`gEydBusy`).
- Mesin: laptop pemilik (Intel Core Ultra 7 155H, 16 GB), Word 16.0 build 16.0.20527 64-bit, Word uji
  tersembunyi. Mesin dipakai agen lain pada saat yang sama, sehingga angka bergoyang sekitar ±10 %. Uji anggaran
  hangat dan tick yang diedit mengambil yang terbaik dari tiga pengukuran dan mencetak semuanya; uji dingin satu
  pengukuran (pengukuran kedua di Word yang sama tidak dingin lagi).
- Blok otomatis di akhir berkas ditulis oleh `test_large_documents_measured` hanya bila `SK_EYD_PERF_RECORD=1`
  (tanpa itu angka hanya dicetak, jadi run biasa tidak mengubah berkas). Menyegarkan:
  `set SK_EYD_PERF_RECORD=1` lalu `python tools/run_tests.py --groups tests/test_eyd_perf.py -n 1`.
- Penjaga regresi (bukan anggaran): selama anggaran hangat 3 s masih `xfail`, uji hangat gagal keras bila
  pengukuran terbaik di atas 5.000 ms.
- Bukti perilaku tidak berubah: `test_findings_digest_unchanged` membandingkan temuan fixture 30k (aturan,
  cerita, posisi, panjang, kategori, saran) dengan digest yang direkam sebelum optimasi
  (`tests/eyd/perf-digest.json`).

## Sebelum dan sesudah

"Sesudah A" = run 05:01 (mesin sibuk), "Sesudah B" = run 05:11 dalam `run_tests.py --groups "tests/test_eyd_*.py"`
(mesin lebih tenang), kode yang sama.

| Ukuran | Sebelum (HEAD 352a0ac) | Sesudah A | Sesudah B |
|---|---|---|---|
| 30k hangat (3 pengukuran, ≤ 3 s) | 5.685 / 6.060 / 6.364 ms | 4.195 / 3.707 / 3.926 ms | 3.287 / 3.156 / 3.234 ms |
| — ekstraksi / tokenisasi / pencocokan / peta | 1,23-1,52 s / 0,31-0,33 / 3,78-4,10 / 12 ms | 1,50-1,65 / 0,24-0,25 / 1,65-1,80 s / 11-12 ms | 1,19 / 0,24 / 1,50 s / 10 ms |
| 30k dingin, Word baru (≤ 10 s) | 6.423 ms | 4.992 ms | 5.131 ms |
| Tick: paragraf 120 kata diedit (≤ 50 ms) | 119,2 / 111,2 / 98,5 ms | 44,7 ms | 36,9 ms |
| Tick pertama di paragraf itu (tidak berubah) | 79,8 ms | 33,3 ms | 24,2 ms |
| Tick tanpa perubahan (≤ 5,0 ms) | 1,4 ms | 1,5 ms | 1,9 ms |
| 80k dingin / hangat | 15.360 / 14.171 ms | 9.498 / 8.789 ms | 8.857 / 8.037 ms |
| 100k dingin / hangat | 22.025 / 21.825 ms | 11.189 / 10.832 ms | 10.717 / 9.934 ms |

Ekstraksi hampir tidak disentuh optimasi; selisihnya antarpengukuran adalah beban mesin.

## Profil (sebelum optimasi, 30k hangat)

- Ekstraksi (`EydParagraphs`) 1,2-1,5 s: item Dictionary baru per paragraf 0,57-0,67 s, hitung bahasa (P2)
  0,26 s, pembacaan COM per paragraf (Range, Start/End, gaya) sekitar 0,3 s.
- Pencocokan 3,8 s: penyaring temuan dibangun ulang per paragraf (beberapa Dictionary baru, baca Document
  Variable, `KamusSaya` mengecek tanggal dan ukuran file tiap panggilan), pola keranjang jenis (SP-04, US-01,
  US-03, AB-07) dicoba penuh pada setiap token spasi dan kata, `mOn` per aturan dibuat per paragraf, pencarian
  kepala split hingga 8 kali per kata, natif LX-K / HM-03 / HK-21 / MF-01.
- Tick yang diedit 100-120 ms: geser model (`LiveShift`) sekitar 15 ms, jalan mundur TD-03 (`EydScanBefore`) 30
  paragraf dengan pembacaan teks, `InitRun` (Dictionary baru dan baca gaya) per pembacaan paragraf,
  `Range.Information(wdInFieldResult)` 4-14 ms per paragraf.

## Optimasi (perilaku tidak berubah; semua uji EYD hijau)

modEydRules
- `RunFilter`: penyaring temuan sekali per ctx. Pemeriksaan penuh memakai satu ctx per run (putusan panel R1),
  penyaringnya tidak bisa berubah selama `gEydBusy`; pemanggil lain (tick, Apply, hook uji) membuat ctx baru per
  paragraf sehingga tetap mendapat penyaring baru seperti sebelumnya.
- `RunKamus`: `KamusSaya()` sekali per ctx untuk LX-K dan HM-03.
- `mOn` dibuat sekali per zona (berubah hanya saat kompilasi ulang).
- `QuickOk`: pola keranjang jenis ditolak lebih dulu dengan uji jenis / panjang / tab / nbsp / huruf besar /
  Like dari predikat pertamanya (uji yang sama, urutan yang sama) sebelum `TryPattern`.
- Token spasi tidak dicari di indeks `w:` bila tidak ada kunci yang diawali spasi atau tab.
- Kepala split: uji string `InStr` (awalan dan kepala per panjang) sebelum pencarian Dictionary; berhenti bila
  tidak ada kepala dengan awalan itu.
- Natif: HM-03 menguji daftar Inggris lebih dulu (syarat paling jarang); LX-K menguji `KnownWord` lebih dulu dan
  membaca pasangan konsonan sekali per muat data; MF-01 menguji huruf pertama m/p dulu; `Us08Letters` satu `Like`;
  satu Dictionary tangkapan (`NatEx`) dipakai ulang untuk temuan natif (AddFinding tidak menyimpannya).
- `EydScanResets`: jalan mundur TD-03 berhenti sebelum paragraf > 12 kata (paragraf itu menutup blok apa pun,
  jadi hasilnya sama).

modEydScan
- `EydScanTickBegin` / `EydScanTickEnd`: `InitRun` sekali per tick, bukan per pembacaan paragraf.
- Jalan mundur memakai satu reader (`HeadingText` dengan reader) dan satu `pp.Range` per paragraf.
- Tabel kelas karakter (`mCC`) untuk tokenizer dan hitung bahasa, menggantikan panggilan fungsi per karakter.
- Pewaktu tahap (`EydStageReset` / `EydStageAdd`, `SK_EYD_DataInfo.stages`, `SK_EYD_CheckInfo`).

modEydLive
- Tick memanggil `EydScanTickBegin/End` (juga setelah galat, di label Done).

modEyd (kecil, lokal)
- `LiveShift`: satu putaran menggeser entri dan membangun indeks (hasil sama dengan ShiftEntry lalu RebuildIdx).
- `ShiftEntry`: lebih sedikit baca late-bound; `segs` / `ph` kosong tidak ditulis ulang.
- `TakeFindings`: `doc.FullName` sekali per run (`ctx("~docKey")`), bukan per paragraf.

## Putusan R2 (item kelas `clsEydPara` vs Dictionary) — dari angka terukur

Diukur bergantian dalam satu sesi Word (build yang sama, sakelar uji sementara):

| | Item Dictionary | Item kelas VBA |
|---|---|---|
| Ekstraksi 30k | 1,15-1,24 s | 0,71-1,07 s |
| Pemeriksaan penuh 30k | 4,18-4,47 s | 3,91-4,76 s |
| Geser model di tick (`LiveShift` + indeks) | 9-10 + 5,5 ms | 32-38 + 13 ms |
| Tick paragraf diedit | 42-53 ms | 76-83 ms |

Kelas menghemat biaya panggilan pertama per objek baru, tetapi setiap baca/tulis late-bound ke kelas VBA kira-kira
tiga kali lebih mahal daripada ke Dictionary. Pemeriksaan penuh jadi seri, tick langsung jauh melewati 50 ms.
**Putusan: item tetap Dictionary (R3).**

Catatan (review M6): kelas diukur late-bound, yaitu lewat variabel `As Object`, seperti semua kode model
memegang item. Akses early-bound (`Dim it As clsEydPara`, panggilan vtable) tidak diukur dan bisa jauh lebih
murah. Jadi "kira-kira tiga kali lebih mahal" berlaku hanya untuk akses late-bound. Usulan kelas untuk temuan
(batas di bawah) hanya masuk akal bila pemakainya diketik early-bound, dan itu refaktor yang lebih besar.

Bench (1.500 Dictionary baru): `CreateObject` 11-25 ms; panggilan late-bound pertama ke tiap objek 393-427 ms
(0,26-0,28 ms per objek); panggilan kedua 1 ms. `GetObject("new:{CLSID}")` gagal (galat 91).

## Setelah rebase ke main 14e67a3 (Tugas 32 dan 37) dan perbaikan review

Gerbang Tugas 37 (rules.json, leksikal.tsv) menurunkan temuan fixture 30k dari 1.029 menjadi 482, sehingga
Dictionary temuan berkurang. Pada run perekaman 05:37: hangat 30k 2.742-2.814 ms (anggaran 3 s tercapai: uji
`xfail` menjadi XPASS), dingin 3.770-3.910 ms, tick diedit 38,5 ms, tick pertama 27,2 ms, tick tanpa perubahan
1,8 ms; 80k hangat 7,6 s, 100k hangat 9,7 s.

Hint kutipan data (Tugas 32) berjalan di setiap hitungan pita (`EydFindingCount`, tiap `SK_EydInvalidateCount`)
dan tiap isi ulang panel (`EydPanelRows`). Diukur di fixture 30k setelah pemeriksaan penuh: sebelum cache 42-46
ms per hitungan dan 56-59 ms per isi ulang (baris panel). Sesudah cache per entri (`CoveredCached`: jumlah kata
yang tertutup temuan, disimpan di entri bersama paraKey, Collection temuan dan jumlahnya; Collection baru, jumlah
lain atau paraKey lain = hitung ulang) dan pengaturan hint sekali per muat data: hitungan pertama setelah
pemeriksaan 80 ms (mengisi cache), berikutnya 6,3 ms; baris panel 10-21 ms.

Digest temuan fixture 30k pada 14e67a3 (sebelum optimasi Tugas 35) dan pada HEAD identik: 482 temuan, sha256
d04e863a…b2b7c (`tests/eyd/perf-digest.json`). Basis 352a0ac tidak dipakai karena belum memuat perubahan aturan
dan data Tugas 32/37.

## Batas yang diketahui

- **Hangat 30k: sebelum rebase 3,16-4,2 s (1.029 temuan), sesudah rebase 2,74-2,81 s (482 temuan).** Anggaran
  3 s kini tercapai di fixture ini, tetapi tanpa banyak ruang: sisa terbesar tetap panggilan pertama tiap
  Dictionary baru (item paragraf ~1.500 x ~0,27 ms, temuan ~0,27 ms per temuan) plus pembacaan COM per paragraf
  (~0,3 s); dokumen dengan lebih banyak temuan atau mesin yang sibuk bisa melewati 3 s. Menutupnya dengan aman
  perlu perubahan desain (mis. kelas untuk temuan yang dipakai early-bound, atau kumpulan Dictionary yang sudah
  "dipanaskan" saat menganggur). `test_full_check_30k_words_within_3s` tetap `xfail` non-strict (hanya
  AssertionError anggaran; batas 3 s tetap) dengan penjaga regresi 5.000 ms di luar xfail; keputusan mencabut
  xfail diserahkan ke pengontrol/pemilik.
- **100k hangat 9,7-10,8 s, di sekitar 10 s** (P14 tidak memberi anggaran untuk 100k; dicatat untuk pemilik).
  80k: 7,6-8,8 s.
- Tick yang diedit 37-45 ms: di bawah 50 ms tetapi tanpa banyak ruang saat mesin sibuk. Biaya tetapnya:
  `Range.Information` (field result) 4-6 ms, jalan mundur TD-03 6-7 ms, geser model ~13 ms (1.500 entri), mesin
  untuk 120 kata 6-8 ms. Dokumen yang jauh lebih panjang membuat geser model naik linier.

<!-- test_eyd_perf:auto:start -->

Pengukuran terakhir (test_large_documents_measured dengan SK_EYD_PERF_RECORD=1): 2026-10-31 07:10, Word 16.0 build 16.0.20527, 64-bit (Word uji tersembunyi; fase serial tools/run_tests.py).

| Kata | Paragraf | Dingin ms | Hangat ms | Ekstraksi ms | Tokenisasi ms | Pencocokan ms | Peta ms | Temuan |
|---|---|---|---|---|---|---|---|---|
| 30.257 | 1.508 | 3.682 | 2.740 | 1.080,7 | 236,2 | 1.212,6 | 6,2 | 482 |
| 80.474 | 3.973 | 8.250 | 7.379 | 2.820,2 | 610,0 | 3.424,9 | 19,0 | 1.644 |
| 100.565 | 4.983 | 9.789 | 10.594 | 3.817,0 | 838,5 | 5.082,0 | 29,0 | 2.291 |

Tick langsung, fixture 30k setelah pemeriksaan penuh: tick pertama 23,3 ms; paragraf 120 kata yang diedit 40,3 ms.
Tick tanpa perubahan: 1,3 ms.
Uji anggaran hangat 30k: 2.887 ms.
Uji anggaran dingin 30k (Word baru): 3.670 ms.
Hitungan pita (EydFindingCount): 48,0; 4,8; 6,2 ms; baris panel (EydPanelRows): 11,5; 11,2; 13,0 ms.
Tombol "Terapkan semua yang aman" (EydSafeCount, 227 temuan, perkiraan tanpa cek kesegaran, tiap isi ulang panel): 57,3; 16,3; 16,3 ms; daftar konfirmasi (dengan cek kesegaran I1): 725,7; 648,5; 622,1 ms; cek kesegaran saja (199 paragraf): 507,2; 453,1; 485,2 ms; satu kali terapkan semua yang aman: 7.659,4 ms (227 perubahan).

<!-- test_eyd_perf:auto:end -->
