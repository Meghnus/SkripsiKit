# Spike 5 — perilaku `Range.NoProofing` (2026-10-24)

Rencana EYD Tugas 5; spesifikasi §10 keputusan 2 dan putusan panel P8. Ini temuan, bukan kode produk. Yang diuji:
atribut "Jangan periksa ejaan atau tata bahasa" (`Range.NoProofing`, `w:noProof` di berkas) yang dipakai SkripsiKit
untuk zona Daftar Pustaka dan untuk aksi eksplisit pengguna (Abaikan, Abaikan semua, Tandai sebagai kutipan data,
Lewati pemeriksaan). Hasil langsung dipakai Tugas 25 (tanda, "Hapus tanda abaikan") dan Tugas 32.

## Lingkungan dan cara menjalankan

- Word 2021 16.0.20430, 64-bit, Windows 11, kamus Indonesia terpasang (`MSSP7ID.LEX`).
- Add-in yang diuji di pertanyaan 7: `dist/SkripsiKit.dotm` saat itu (sha256 `5c4a9ace…c6d3`, dibangun
  2026-10-24 07:37), disalin ke folder sementara.
- Opsi pemilik: "Check spelling as you type" **mati** (dinyalakan hanya untuk sesi pertanyaan 1–3, 6, 8, lalu
  dikembalikan).

```
python docs/research/eyd/spikes/probes/spike5.py <A> --only q1_marks,q2_undo,q3_track,q8_saved,q6_find,q4_prepare,q4_open
python docs/research/eyd/spikes/probes/spike5.py <B> --only q5_paste,q7_styles      # exit 0 = kriteria lulus
```

Satu run penuh ±7 menit, jadi dibagi dua agar muat di `timeout 590`.

`probes/spike5.py` (hanya Word tersembunyi privat lewat `start_word`/DispatchEx, tanpa input):
1. Menolak jalan bila ada Word **terlihat** yang bukan miliknya (Word pemilik akan ikut membaca `.lex` uji). Word
   otomasi tersembunyi milik agen lain dibiarkan dan tidak pernah disentuh.
2. `.lex` Indonesia dicadangkan seperti Spike 3 (memori + cadangan darurat di `%TEMP%`), diisi `analisa`, `Analisa`
   hanya selama sesi pertama, lalu dikembalikan byte demi byte (sha256 dicek). Akibatnya *analisa* diberi garis
   merah oleh Word: inilah "kata yang dikecualikan" untuk pertanyaan 1.
3. `SpellingErrors` hanya dipanggil pada teks id-ID setelah `Languages(1057).ActiveSpellingDictionary` dicek
   (aturan Spike 3: bahasa tanpa proofing memunculkan dialog modal).
4. Template STARTUP (SkripsiKit dan satu template pengelola referensi) dilepas untuk proses probe saja. Untuk pertanyaan 7 add-in hasil build
   dipasang dengan `AddIns.Add` lalu didaftarkan lepas lagi (`AddIn.Delete`) sebelum Quit.
5. Clipboard (pertanyaan 5) dicadangkan dan dikembalikan; di run akhir isinya hanya teks (format 13, 16, 1, 7),
   semua kembali.
6. Registri `Word\Options`, `Proofing Tools\1.0\Office`, `Word\AddInLoadTimes`, `Word\Data` dikembalikan ke potret
   awal. Bila run sebelumnya terbunuh, cadangan darurat di `%TEMP%` dipakai, tetapi hanya bila tidak ada WINWORD;
   bila ada, run berhenti dan berkasnya disimpan. Slot `Reading Locations` yang
   dipakai Word untuk berkas probe dikembalikan. Seluruh kunci `HKCU\…\Word` dibandingkan dan dilaporkan.

## Jawaban pertanyaan 1–8

### 1. NoProofing menghapus garis merah kata yang dikecualikan — **ya**

Teks: "Kata analisa ini perlu diganti." / "Peneliti melakukan analisa data pada bab empat." / "Ini kata xqzvbkt yang
salah eja." Isi `SpellingErrors` (sama sebelum dan sesudah `SpellingChecked = False`):

| Langkah | Kesalahan | *analisa* ditandai |
|---|---|---|
| awal | analisa, analisa, xqzvbkt | 2 |
| NoProofing pada kata *analisa* di P1 saja | analisa, xqzvbkt | 1 |
| + seluruh P2 | xqzvbkt | 0 |
| + seluruh dokumen | (kosong) | 0 |
| seluruh dokumen kembali `False` | analisa, analisa, xqzvbkt | 2 |

Efeknya seketika, tepat pada rentang yang ditandai, dan bisa dicabut. `Range.NoProofing` pada rentang campuran
bernilai `9999999` (`wdUndefined`).

### 2. Langkah undo — **satu langkah per penugasan; `UndoRecord` memberi nama**

- Satu `rng.NoProofing = True` = satu langkah undo. Daftar Undo (kontrol Id 128 di `CommandBars("Standard")`)
  menamainya **"VBA-Range.NoProofing"**. `doc.Undo` mengembalikan tanda ke `False`.
- Dua penugasan tanpa rekaman = dua langkah terpisah.
- Dibungkus `Application.UndoRecord.StartCustomRecord "SkripsiKit: Abaikan"` … `EndCustomRecord`: dua penugasan
  menjadi **satu** langkah bernama **"SkripsiKit: Abaikan"** (caption kontrol "&Undo SkripsiKit: Abaikan", daftar
  `["SkripsiKit: Abaikan", "VBA-Range.InsertBefore"]`). Satu Undo mencabut kedua tanda dan suntingan sebelumnya tetap
  ada.
- Catatan alat: `CommandBars.FindControl(Id:=128)` di Word 2021 mengembalikan kontrol lain ("New Blank Document");
  yang benar adalah iterasi `CommandBars("Standard").Controls` mencari `Id = 128`. Ini hanya untuk tes.

### 3. Track Changes — **tidak ada revisi, bahkan tanpa jeda**

| Mode (`TrackRevisions = True`, `TrackFormatting` bawaan = True) | `Revisions.Count` |
|---|---|
| NoProofing langsung, pelacakan tetap menyala | 0 |
| pelacakan dijeda di sekitar perubahan lalu dinyalakan lagi | 0 |
| dijeda + di dalam `UndoRecord` | 0 (satu Undo mencabut tanda, pelacakan tetap menyala) |
| `TrackFormatting = False` | 0 |

Word tidak mencatat NoProofing sebagai revisi format. Menjeda pelacakan tidak diperlukan, tetapi tidak merugikan.

### 4. Berkas tersimpan di Word tanpa SkripsiKit — **tampak sama**

Satu dokumen disimpan dua kali sebagai .docx: sebelum (kontrol) dan sesudah (uji) NoProofing. Isinya: satu kata
ditandai di kalimat pendek, dua paragraf utuh ditandai, satu baris bergaris bawah/miring sebagai pembanding, dan tiga
paragraf rata kiri-kanan dengan 60 kata tunggal ditandai (2 halaman, 43 baris). Keduanya dibuka di Word kedua tanpa
SkripsiKit (STARTUP dilepas, tanpa add-in) lalu diekspor ke PDF dan dirender dengan fitz.

| Pembanding (kontrol vs uji) | Hasil |
|---|---|
| teks `Content.Text` | sama |
| `Font.Underline` (per kata di baris pendek, per paragraf di paragraf panjang) | sama |
| `Font.Italic` | sama |
| `Revisions.Count` | 0 dan 0 |
| jumlah halaman (Word dan PDF) | 2 dan 2 |
| pemenggalan baris di PDF | sama, 43 baris |
| urutan glif | sama, 3.168 glif |
| pergeseran glif terbesar | x 0,258 pt, y 0 pt |
| piksel render 110 dpi | **tidak identik** (51.002 dan 6.604 piksel berbeda, antialias) |

- Baris dengan paragraf yang ditandai **utuh** identik sampai ke posisi glif (geser 0,000 pt). Zona Daftar Pustaka
  ditandai per paragraf, jadi di sana tidak ada perbedaan sama sekali.
- Baris yang memuat kata tunggal yang ditandai bergeser ≤ 0,26 pt (≈ 0,09 mm, kurang dari ½ piksel layar pada
  100 %). Pada teks rata kiri-kanan pergeseran menyebar ke seluruh baris. Ada dua penyebab yang terukur:
  - batas *run*: kontrol "hanya terpecah" (berkas uji dengan semua `w:noProof` dihapus) sudah bergeser terhadap
    kontrol, sampai 0,22 pt;
  - atribut `w:noProof` sendiri: berkas uji bergeser lagi terhadap kontrol hanya-terpecah, sampai 0,26 pt.

  Word menata spasi glif sedikit berbeda di sekitar run yang ditandai.
- Tidak ada pemenggalan baris atau halaman yang berubah di uji ini. Kemungkinan itu tidak nol untuk baris yang
  persis di batas lebar. Hanya tanda kata tunggal (Abaikan) yang berisiko; tanda paragraf utuh tidak.
- Di Word lain teks bertanda hanya tidak diperiksa ejaannya: garis merah *xqzvbkt* (tidak bertanda) tetap ada di
  kedua berkas; *analisa* tidak bergaris di keduanya karena Word kedua memakai `.lex` asli.
- Di `document.xml` tanda tersimpan sebagai `<w:noProof/>` (69 tag di berkas uji, 0 di kontrol).

Kriteria "tampak sama" yang dipakai probe: teks, garis bawah, miring, revisi, halaman, pemenggalan baris dan urutan
glif sama, dan tidak ada glif bergeser ≥ 0,5 pt. Identitas piksel dicatat tetapi tidak disyaratkan.

### 5. Salin-tempel — **hanya "Keep source formatting" membawa tanda**

`Range.Copy` lalu `PasteAndFormat`, ke dokumen yang sama dan ke dokumen lain (hasil sama di keduanya):

| Mode tempel | Kalimat dengan satu kata bertanda | Paragraf bertanda utuh |
|---|---|---|
| Keep source formatting (`wdFormatOriginalFormatting`, 16) | kata tetap bertanda, sisanya tidak | tetap bertanda |
| Merge formatting (`wdFormatSurroundingFormattingWithEmphasis`, 20) | tanda hilang | tanda hilang |
| Keep text only (`wdFormatPlainText`, 22) | tanda hilang | tanda hilang |

Akibat: teks yang ditempel dengan sumber utuh membawa NoProofing tanpa catatan di registri `SkripsiKit.EYD.NoProof`
dokumen tujuan. Ini kasus "tempel" yang sudah direncanakan Tugas 25 (`msg.eyd.clearAllAsk`).

### 6. `Find.NoProofing = True` menemukan run bertanda — **ya, dengan satu batasan**

Pencarian `Text = ""`, `Format = True`, `NoProofing = True`, maju, `Wrap = wdFindStop` di `doc.Content`:

- Hasilnya tepat tiga rentang yang diharapkan, posisi awal/akhir sama: kata *analisa* (5–12), seluruh P2 termasuk
  tanda paragraf (32–80), dan bagian dalam kata *zvb* (91–94).
- Dua rentang bertanda yang bersebelahan muncul sebagai satu hasil (0–12 "Kata analisa").
- Rentang pencarian yang lebih lebar daripada run (P1–P2, P2–P3, seluruh P3 untuk run di dalamnya) juga menemukan
  run dengan tepat.
- **Batasan:** probe tidak mendapat hasil di dalam rentang bila rentang pencarian sama dengan run bertanda atau
  terletak di dalamnya (hanya P2, P2 tanpa tanda paragraf, hanya kata itu). Ada dua kemungkinan penyebab:
  - `Execute` mengembalikan False;
  - Find melewati batas rentang. Bila seluruh rentang cocok, Word bisa melanjutkan pencarian ke luar rentang.

  `found_runs` di probe membuang hasil yang melewati batas, sehingga probe **tidak dapat membedakan** kedua kasus itu.
  Akibat untuk Tugas 25:
  - setiap hasil `Find` harus dicek batasnya (`r.Start >= lo And r.End <= hi`) sebelum tandanya dicabut;
  - untuk rentang kecil yang sudah diketahui, baca `rng.NoProofing` langsung.
- Semua uji Find di probe hanya berjalan di story teks utama. `Find.NoProofing` di story catatan kaki dan catatan
  akhir **tidak diuji**.
- `Find.NoProofing = False` menemukan teks tak bertanda pertama ("Kata ").

### 7. Gaya paragraf diterapkan ulang — **tanda tetap ada; hanya Ctrl+Spasi yang menghapus**

Dengan SkripsiKit termuat. Dokumen 3 paragraf: P1 bertanda utuh, P2 hanya kata *analisa*, P3 (entri pustaka)
bertanda utuh. Tiap aksi di dokumen baru:

| Aksi | Tanda yang hilang |
|---|---|
| `SK_ApplySetup` (memanggil `EnsureStyles` dengan force), tanda dipasang sebelum Setup | tidak ada |
| `SK_EnsureStylesActive`, `SK_ApplySetup` kedua kali | tidak ada |
| `SK_Run "heading.1"` di P1 (bertanda utuh), dua kali | tidak ada |
| `SK_Run "heading.1"`, `"heading.2"`, `"body.1"`, `"style.normal"` di P2 (satu kata bertanda) | tidak ada |
| `SK_Run "style.normal"` di P3 | tidak ada |
| gaya `SK Daftar Pustaka` dipasang seperti `modOutline` (`para.Style = …`), sekali dan dua kali, di P3 dan di P2 | tidak ada |
| gaya bawaan Heading 1 / Normal lewat `para.Style` | tidak ada |
| `Range.Font.Reset` (= Ctrl+Spasi) pada P2 / P1 | P2: *analisa*; P1: seluruh P1 |

`Style.NoProofing` pada `SK Daftar Pustaka`, `SK Kutipan` dan `Normal` = False. Jadi tanda selalu berasal dari
format langsung pada rentang, bukan dari gaya.

### 8. `doc.Saved` — **menjadi False**

Setelah disimpan (`Saved = True`), setiap penugasan NoProofing membuat `Saved = False`, juga:
- `NoProofing = False` pada rentang yang memang sudah False (tanpa perubahan nyata);
- penugasan di dalam `UndoRecord`;
- setelah Undo, `Saved` tetap False.

## Kriteria lulus (run 4a + 4b)

| Kriteria brief | Hasil |
|---|---|
| Pertanyaan 1 berlaku | ya |
| Pertanyaan 4 berlaku | ya, dengan catatan pergeseran ≤ 0,26 pt pada baris berkata-tunggal bertanda (tidak identik piksel) |
| Pertanyaan 6 berlaku | ya (3/3 run tepat di seluruh dokumen; batasan rentang sempit di atas) |
| Pertanyaan 3: tanpa revisi saat pelacakan dijeda | ya (dan juga tanpa jeda) |

Baris rumah run 4a dan 4b (keduanya `all_pass true`): `.lex` kembali (sha `b3d510ef…2209`, isinya hanya BOM), UProof,
Normal.dotm dan settings.json tidak berubah, registri opsi sama, tidak ada Word milik probe tersisa, AccessVBOM tidak
ada, opsi kembali, tidak ada dialog, tidak ada galat kasus.

## Akibat untuk Tugas 25 dan 32

Brief langkah 3 memberi empat cadangan bersyarat. Tidak ada yang terpicu:

1. **Pertanyaan 1 gagal → buang NoProofing:** tidak berlaku. NoProofing tetap dipakai sesuai §10.2 / P8.
2. **Pertanyaan 6 gagal → telusuri paragraf:** tidak berlaku. `ClearMarks` memakai `Find.NoProofing = True` di
   **setiap story R1**:
   - teks utama, catatan kaki dan catatan akhir;
   - telusuri `doc.StoryRanges` (`wdMainTextStory`, `wdFootnotesStory`, `wdEndnotesStory`) beserta
     `NextStoryRange`;
   - lewati kepala/kaki halaman dan kotak teks, sesuai R1.

   Aturan pemakaian `Find`:
   - jangan membatasi `Find` ke rentang yang sama atau lebih kecil daripada run;
   - cek batas setiap hasil (`r.Start >= lo And r.End <= hi`) sebelum mencabut tanda (lihat Batasan di pertanyaan 6);
   - untuk rentang kecil yang sudah diketahui (entri registri), baca `rng.NoProofing` langsung.

   **Probe tidak pernah menjalankan `Find.NoProofing` di story catatan kaki atau catatan akhir.** Tugas 25 wajib
   mengujinya: satu tanda di catatan kaki dan satu di catatan akhir harus ditemukan dan dicabut oleh `ClearMarks`.
3. **Pertanyaan 7 menghapus tanda → hook di `modStyles.EnsureStyles`:** tidak berlaku. Tugas 25 **tidak** perlu
   menyentuh `modStyles.bas` (F45). `test_style_reapply_keeps_marks` cukup menegaskan perilaku ini. Satu-satunya
   penghapus yang ditemukan adalah Ctrl+Spasi oleh pengguna: itu aksi pengguna, tidak dipasang ulang.
4. **Pertanyaan 3 membuat revisi walau dijeda:** tidak berlaku. Menjeda pelacakan seperti rencana tetap boleh
   (pengaman murah, tetap satu langkah undo); tidak perlu pemberitahuan ke pengguna.

Tambahan:
- Bungkus setiap kelompok tanda dalam `UndoRecord.StartCustomRecord`. Rencana memakai nama "SkripsiKit: tanda
  abaikan EYD", dan nama itulah yang muncul di daftar Undo. Tanpa rekaman, setiap penugasan menjadi langkah
  "VBA-Range.NoProofing" sendiri.
- `doc.Saved` menjadi False. Jangan menulis tanda saat dokumen hanya dibuka atau saat cek langsung (P8 sudah begitu).
  Tulis hanya bila nilai memang berubah: baca dulu `rng.NoProofing`, karena penugasan nilai yang sama pun membuat
  dokumen kotor.
- Tanda kata tunggal (Abaikan) bisa menggeser glif di baris itu sampai ±0,26 pt. Ini tidak terlihat, tetapi
  `test_saved_doc_clean_without_skripsikit` jangan membandingkan piksel PDF. Bandingkan teks, garis bawah, revisi,
  jumlah halaman (dan pemenggalan baris bila perlu).
- Tempel "Keep source formatting" membawa tanda tanpa catatan registri: jalur `msg.eyd.clearAllAsk` memang perlu.
- `Range.NoProofing` bernilai `9999999` pada rentang campuran. Kode harus memperlakukan `<> False` sebagai "ada
  tanda", bukan `= True`.

## Riwayat run

Folder: `%TEMP%\claude\…\scratchpad\spike5-run*`.

- **Run 1 (lengkap):** semua jawaban seperti di atas, kecuali pertanyaan 4 gagal pada perbandingan piksel PDF.
  Analisis: glif baris pertama bergeser ≤ 0,05 pt. Probe diperluas dengan paragraf rata kiri-kanan, ukuran
  pergeseran glif, pemenggalan baris dan kontrol hanya-terpecah.
  - Rumah: semua true. Registri: Word menulis `Options\VisiFlm` saat keluar, dan probe mengembalikannya.
  - Selain itu Word mengubah `AddInLoadTimes`, `Data\Settings`, satu slot `Reading Locations` dan
    `Resiliency\PotentialDataLossInfo2`. Sejak run 3, probe juga mengembalikan tiga yang pertama.
    `PotentialDataLossInfo2` ditulis setiap Word keluar (juga oleh Word agen lain) dan dibiarkan.
- **Uji kecil `undo_try.py` (scratch):** menemukan cara membaca nama langkah Undo. Skrip ini tidak memulihkan
  registri, sehingga `VisiFlm` berubah dari 3 menjadi 0. Saya mengembalikannya ke 3 dengan tangan. Nilai 3 terlihat
  di potret registri pukul 12:58 sebelum run ini.
- **Run 2 (lengkap):** terbunuh oleh `timeout 590` di akhir pertanyaan 7, karena pertanyaan 4 butuh 264 dtk dengan
  pemeriksaan ejaan latar menyala.
  - Akibatnya: `AutoSpell` 0→1 dan `WordSpellingOptions` 6→7 tertinggal. Keduanya saya kembalikan dengan tangan.
  - `.lex` sudah kembali; cadangan darurat `.lex` dipulihkan otomatis oleh run berikutnya.
  - Registrasi add-in dari run itu tidak tersimpan, karena Word tidak keluar dengan Quit; ini dicek dengan
    `AddIns`.
  - Perbaikan:
    - cadangan darurat registri di `%TEMP%`;
    - pemeriksaan ejaan latar hanya di sesi pertanyaan 1;
    - pertanyaan 4 per paragraf;
    - run dibagi dua.
- **Run 3a:** pertanyaan 1–4, `all_pass false` hanya karena kriteria piksel lama. Pergeseran 0,258 pt di teks rata
  kiri-kanan, pemenggalan baris sama.
- **Uji kecil `split_try.py` (scratch):** tidak ada sifat tak terlihat (Hidden=False, warna auto, highlight none,
  bahasa sama, Spacing 0, Position 0) yang memecah run saat disimpan. Karena itu kontrol hanya-terpecah dibuat dengan
  menghapus `w:noProof` dari XML.
- **Run 4a (pertanyaan 1, 2, 3, 4, 6, 8) dan 4b (pertanyaan 5, 7):** `all_pass true`, angka di catatan ini.
- **Run 5 (pertanyaan 6 saja, rentang pencarian sempit):** menambah baris "Batasan" di pertanyaan 6.
  - Rumah: `accessvbom_absent false`. AccessVBOM muncul pukul 13:39 bersamaan dengan `spike4.py` milik Tugas 4, yang
    berjalan paralel dan mengimpor VBA. Probe ini tidak menyentuh AccessVBOM.
  - Nilai itu tidak saya ubah, karena sesi lain masih berjalan.
- Akhir: tidak ada WINWORD milik probe, 13 berkas .asd seperti semula, tidak ada `~WRA`. `AutoSpell` = 0,
  `WordSpellingOptions` = 6, `VisiFlm` = 3 (dibaca pukul ±13:37; sesudah itu probe tidak menjalankan Word lagi).
- **Perbaikan tinjauan 1 (kode saja, tanpa Word; Word Tugas 4 masih berjalan):**
  - Cadangan darurat registri di awal run hanya diterapkan bila tidak ada WINWORD. Bila ada Word, berkas
    disimpan, satu baris log ditulis, dan run berhenti, karena potret baru akan merekam nilai kotor.
  - Pemulihan akhir dilewati selama Word probe masih hidup. Hal itu dicatat di `results.json`, berkas darurat
    disimpan, dan `registry_restore_done` = False.
  - `Session` dibagi dua: Word dimulai dulu, lalu opsi dan add-in diubah di `setup()` di dalam `try`, sehingga
    `close()` tetap mengembalikan opsi bila setup gagal di tengah.
  - Ada `--deadline` (bawaan 510 dtk): sesudahnya tidak ada kasus atau aksi q7 baru, jadi penutupan Word dan
    pemulihan selesai di dalam `timeout 590`.
  - Diuji luring dengan registri dan Word palsu (`scratchpad\test_spike5_offline.py`, 10/10 lulus).
  - Angka di catatan ini tetap dari run 4a, 4b dan 5 (kode kasus tidak berubah).
