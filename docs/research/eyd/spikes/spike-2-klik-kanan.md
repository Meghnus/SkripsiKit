# Spike 2 — menu klik kanan dari customUI14 (2026-10-24)

Rencana EYD Tugas 2; spesifikasi §5.2 opsi D, §9 spike 2. Ini temuan, bukan kode produk.

## Lingkungan dan cara menjalankan

- Word 2021 (Home & Student 2021 Retail) 16.0.20430.20182, VBA 64-bit, Windows 11, layar 150 % (144 DPI),
  zoom dokumen 119 %, tampilan Print Layout.
- Ikut termuat di Word yang dimulai dari shell: `SkripsiKit.dotm` dan satu template pengelola referensi (STARTUP),
  serta satu add-in COM pemeriksa tulisan pihak ketiga.

Berkas probe (`docs/research/eyd/spikes/probes/`):

| Berkas | Isi |
|---|---|
| `make_probe.py` | Opsi baru `--ribbon14 <xml>`: menambah `customUI/customUI14.xml` dengan relasi tipe `http://schemas.microsoft.com/office/2007/relationships/ui/extensibility`. `--ribbon` tetap bagian 2006/01 (`customUI/customUI.xml`, relasi 2006, persis seperti build produk). Keduanya bersama = template dengan dua bagian. |
| `spike2.xml` | Bagian 2009/07: ribbon `src/ribbon/customUI.xml` apa adanya, hanya namespace diganti ke 2009/07 dan `onLoad` ke `Spike2_OnLoad14`, ditambah blok `contextMenus`. Tiap menu dapat dua tombol, keduanya `insertBeforeMso="Cut"` dan `getVisible`: satu `getLabel` (pencacah + kata di seleksi), satu label statis. |
| `spike2.bas` | `modSpike2`: callback menu, stub semua callback ribbon produk (`SK_GetLabel` dll.; label = `P:<id>`), log per callback, `Spike2_PointOf` (`Window.GetPoint` sebuah kata), `Spike2_ActivateTab` (`IRibbonUI.ActivateTab`, late-bound). Semua callback memakai `On Error Resume Next`: galat run-time di callback ribbon memunculkan dialog VBA modal di Word yang terlihat. |
| `clsSpike2Events.cls` | `WithEvents Application` untuk `WindowBeforeRightClick` (event aplikasi butuh modul kelas). |
| `spike2.py` | Driver: membangun probe A dan B, fase 1 Word tersembunyi (kompilasi), fase 2 Word sungguhan. |

Tambahan dari daftar berkas brief: modul kelas (alasan sama dengan Spike 1) dan opsi `--ribbon14` di `make_probe.py`.
`tools/build.py::inject_ribbon` hanya menulis bagian 2006, dan brief meminta template dengan dua bagian.

```
python docs/research/eyd/spikes/probes/spike2.py <folder-keluaran>              # exit 0 = semua kriteria lulus
python docs/research/eyd/spikes/probes/spike2.py <folder-keluaran> --discover   # tanpa insertBeforeMso
```

Dua probe dibangun dengan `make_probe.py` (tabel makro selalu ikut, F38):
- A: hanya bagian 2006/01 (`src/ribbon/customUI.xml`), yaitu yang dikirim produk sekarang;
- B: bagian 2006/01 yang sama ditambah `spike2.xml` sebagai `customUI14.xml`.

Fase 1 (Word tersembunyi, tanpa input): template STARTUP dilepas untuk proses itu saja, B dimuat dan dikompilasi
(`Spike2_CompileCheck`). Galat kompilasi tidak mungkin muncul sebagai dialog modal di Word yang terlihat.

Fase 2 (Word sungguhan, aturan Tugas 39 seperti Spike 1):
1. Tidak ada WINWORD asing; PC diam ≥ 60 dtk; `/x /w`; tunggu 15 dtk; tepat satu "Document1" kosong.
2. `SkripsiKit.dotm` dilepas untuk proses Word ini saja (lihat temuan 1). Run berikutnya membuktikan template itu
   termuat lagi saat Word mulai: daftar `startup` di tiap run tetap memuat `SkripsiKit.dotm`.
3. "Periksa ejaan saat mengetik" dinyalakan untuk run ini, lalu dikembalikan sebelum Quit (`restored: true`; lihat
   temuan 2).
4. Dokumen uji ditulis lewat COM, bahasa Indonesia:
   - paragraf biasa;
   - dua kata salah eja (`xqzvbkt` tanpa saran, `kalimta` dengan saran);
   - Heading 1;
   - daftar berbutir;
   - tabel 2 × 2 (salah satu sel berisi kata salah eja);
   - satu catatan kaki.
5. A dimuat, tabnya dipilih dengan `IRibbonUI.ActivateTab`, ribbon dibaca UI Automation (nama `P:<id>`), lalu A
   dilepas. B dimuat dan dibaca dengan cara yang sama.
6. Klik kanan sungguhan (`SendInput`, lewat `vq.Input` yang ditambah klik kanan) di tengah kata, pada posisi dari
   `Window.GetPoint`. Sebelum tiap kirim: foreground harus Word kita dan target harus `_WwG` Word kita. Input yang
   lebih baru dari kiriman terakhir kita menghentikan run.
7. Setelah tiap klik kanan: elemen UIA "Context Menu" dan item menunya dibaca (urutan atas ke bawah), tangkapan layar
   diambil, lalu Esc.
8. Probe dilepas dengan `Installed = False`, lalu `_forget_addin`. Word ditutup dengan `Saved = True`.

Bukti di bawah dari run 4 (kode final). Run 1–3 dipakai untuk temuan, lihat "Riwayat run". Setelah tiap run:
- tidak ada WINWORD tersisa;
- `AccessVBOM` tidak ada;
- jumlah `.asd` tetap 13 dan tidak ada `~WRA`/`~WRL` baru;
- `Normal.dotm`, `settings.json` dan `ExcludeDictionaryID0421.lex` sama (sha256; `Normal.dotm` juga mtime);
- opsi `CheckSpellingAsYouType` kembali ke nilai semula.

## Jawaban pertanyaan 1–4

### 1. Menu `idMso` yang tampil di Word 2021

| Tempat klik kanan | Menu yang tampil |
|---|---|
| Kata biasa di paragraf | `ContextMenuText` |
| Kata bergaris ejaan (dengan atau tanpa saran) | `ContextMenuSpell` |
| Kata bergaris ejaan di dalam sel tabel | `ContextMenuSpell` (bukan menu tabel) |
| Teks di sel tabel | `ContextMenuTextTable` |
| Paragraf Heading 1 | `ContextMenuHeading` |
| Paragraf daftar berbutir | `ContextMenuList` |
| Teks catatan kaki | `ContextMenuFootnote` (tunggal) |
| Tanda rujukan catatan kaki di teks utama | `ContextMenuText` |

`ContextMenuFootnotes` (jamak, nama di brief) **tidak ada**. Tombol yang dipasang ke nama itu tidak pernah tampil, dan
callback-nya tidak pernah dipanggil. Daftar kontrol resmi Word (Office 2019, `wordcontrols.xlsx` di repositori
`OfficeDev/office-fluent-ui-command-identifiers`) memuat `ContextMenuFootnote`. Run 4 memakai nama itu dan tombolnya
tampil.

Menu `contextMenu` dengan `idMso` yang tidak dikenal diabaikan tanpa pesan. Ribbon dan menu lain tetap jalan.

Belum diuji, tetapi ada di daftar kontrol resmi dan relevan untuk skripsi:
- `ContextMenuHeadingTable` dan `ContextMenuListTable` (judul/daftar di dalam tabel);
- `ContextMenuTextLinked` dan `ContextMenuHeadingLinked` (gaya tertaut);
- `ContextMenuGrammar` (garis tata bahasa).

### 2. Bisakah tombol kita di urutan teratas?

`insertBeforeMso="Cut"` menaruh dua tombol kita tepat di atas Cut di semua menu yang diuji.

- `ContextMenuText`, `ContextMenuTextTable`, `ContextMenuHeading`, `ContextMenuList`, `ContextMenuFootnote`:
  Cut adalah item bawaan pertama, jadi tombol kita **nomor 1 dan 2**.
- `ContextMenuSpell`: Word menaruh blok ejaannya sendiri di atas, lalu tombol kita, lalu Cut.
  - Tanpa saran: "(No Spelling Suggestions)", Ignore All, Add to Dictionary, lalu tombol kita (nomor 4 dan 5).
  - Dengan saran (`kalimta`): "kalimat", Ignore All, Add to Dictionary, Add to AutoCorrect, lalu tombol kita
    (nomor 5 dan 6).

Blok ejaan tidak bisa dilompati:
- Item menu tidak punya AutomationId di UIA (semua kosong), jadi `idMso`-nya tidak terbaca dari Word.
- Daftar kontrol resmi tidak mencantumkan anak `ContextMenuSpell`.
- Saran ejaan dibuat Word saat menu dibuka; jumlahnya berubah per kata.

Jadi kriteria "pertama di menu ejaan" **tidak terpenuhi**. Posisi terbaik yang bisa dicapai adalah tepat di bawah blok
ejaan Word. Blok itu sendiri adalah tempat saran baku dari kamus pengecualian (opsi A) muncul.

### 3. Apakah `getLabel`/`getVisible` dipanggil tiap kali menu dibuka?

**Ya.** Pada tiap klik kanan (14 dari 14), urutan log selalu:
1. `WindowBeforeRightClick`;
2. `getVisible` untuk kedua tombol;
3. `getLabel` untuk tombol dinamis.

Ketiganya terjadi 0–32 ms setelah event, sebelum menu tergambar. Label berganti antara dua klik kanan pada dua kata
berbeda:
- klik ke-1 di "pertama": `SKText #1 pertama`;
- klik ke-2 di "biasa": `SKText #2 biasa`.

`IRibbonUI.InvalidateControl` dari `WindowBeforeRightClick` **tidak perlu**. Mode uji yang memanggilnya untuk 14 id
(`invalidated n=14`, tanpa galat) memberi hasil yang sama: `SKText #13 berisi`, lalu `SKText #14 kata`.

Saat event terpicu, Word sudah memindahkan titik sisip ke kata yang diklik kanan. Jadi `Selection` di `getLabel`
sudah menunjuk kata itu (log: `rclick word=pertama`, lalu `getlabel word=pertama`).

`getLabel` tetap dipanggil walaupun `getVisible` mengembalikan False. Callback label harus murah dan tidak boleh gagal.

### 4. Bagian 2006/01 + 2009/07 bersama: hanya bagian 14 yang dimuat, ribbon sama?

**Ya.** Word 2021 hanya memuat bagian 14:
- probe A (hanya 2006): `onload06=1`, `onload14=0`;
- probe B (2006 + 14): `onload06=0`, `onload14=1`.

Ribbon B sama dengan A:
- 33 elemen UIA berlabel `P:` dengan nama, jenis, lebar dan tinggi yang sama, dalam urutan yang sama;
- 32 id kontrol yang sama meminta `getLabel`;
- tangkapan layar `ribbon-A.png` dan `ribbon-B.png` memuat tab, grup, ikon dan label yang sama (perbandingan
  piksel tidak nol hanya karena geseran vertikal sekitar 1 px; posisi x/y tidak ikut dibandingkan).

## Kriteria lulus (run 4)

| Kriteria | Hasil |
|---|---|
| Item SkripsiKit pertama di menu teks | **Lulus**: nomor 1–2 di `ContextMenuText`, juga di menu tabel, judul, daftar, catatan kaki |
| Item SkripsiKit pertama di menu ejaan | **Tidak lulus**: nomor 4–5 (tanpa saran) / 5–6 (dengan saran), tepat di bawah blok ejaan Word, di atas Cut |
| Label berganti antara dua klik kanan pada dua kata | **Lulus**: `SKText #1 pertama`, lalu `SKText #2 biasa` |
| Item tersembunyi saat `getVisible` = False | **Lulus**: menu teks dan menu ejaan tanpa item kita; menu bawaan tetap lengkap |
| Ribbon tidak berubah | **Lulus**: sama item per item, dan hanya `onLoad` bagian 14 yang dipanggil |

`spike2.py` keluar dengan exit 1 karena kriteria menu ejaan. Semua pemeriksaan rumah lulus.

## Temuan tambahan (berdampak ke Tugas 30 dan 39)

1. **Callback ribbon dicari berdasarkan nama makro, lintas template global.**
   - Di run 1 `SkripsiKit.dotm` masih termuat. Probe memakai nama callback yang sama dengan produk (`SK_RibbonOnLoad`,
     `SK_GetLabel`), karena bagian 2006-nya salinan persis `src/ribbon/customUI.xml`.
   - Semua panggilan itu jatuh ke sub milik produk, bukan sub probe: tab probe berlabel teks produk, dan log probe
     mencatat `onload06=0` dan `ribbonlabels=0`.
   - Callback dengan nama unik (`Spike2_*`) sampai ke probe.
   - Akibat untuk produk:
     - setiap callback baru (Tugas 30) wajib bernama unik dengan awalan `SK_`, misalnya `SK_EydCtxLabel`;
     - add-in lain yang kebetulan memakai nama sama bisa merebut callback itu, dan sebaliknya;
     - salinan pengembangan SkripsiKit yang dimuat berdampingan dengan versi STARTUP akan bertabrakan.
2. **"Periksa ejaan saat mengetik" mati di Word pemilik** (`CheckSpellingAsYouType = False`).
   - Akibatnya tidak ada garis merah sama sekali, dan klik kanan pada kata salah eja membuka `ContextMenuText`, bukan
     `ContextMenuSpell` (run 1).
   - Opsi A di spesifikasi (garis bawah dari kamus pengecualian) bergantung pada opsi ini.
   - Pemeriksa EYD perlu mendeteksi opsi ini dan memberi tahu pengguna. Ia tidak boleh mengubahnya diam-diam.
     Tugas 39 harus menyalakannya selama uji dan mengembalikannya, seperti probe ini.
3. **Popup menu adalah anak jendela utama di pohon UIA**, bukan jendela tingkat atas tersendiri (run 2: dump yang
   melewati `OpusApp` kosong). Jendela Win32-nya `Net UI Tool Window`. Elemen UIA-nya bernama "Context Menu", dan item
   menunya tidak punya AutomationId.
4. Tombol kita tidak mengubah item bawaan: pada mode tersembunyi, menu teks dan menu ejaan masing-masing berisi
   10 item bawaan, sama dengan item bawaan di kasus lain, tanpa item kita.

## Cadangan (brief langkah 3) dan putusan

- **Label tidak segar:** tidak terjadi. Label dinamis boleh dipakai. Label statis "Saran SkripsiKit…",
  "Abaikan (SkripsiKit)", "Lihat di KBBI", "Mengapa? (EYD)" tetap jadi cadangan bila Word 2010/365 berperilaku lain.
- **Menu ejaan:** bisa diperluas, tetapi tidak di urutan teratas.
  - Tugas 30 memasang item di `ContextMenuSpell` dengan `insertBeforeMso="Cut"`, jadi item berada tepat di bawah blok
    ejaan Word.
  - Kata bergaris tetap dilayani gelembung (Tugas 30 langkah 3).
  - Menu teks dan menu konteks lain memakai posisi teratas yang sama (`insertBeforeMso="Cut"`).
- **Bagian 14 merusak ribbon:** tidak terjadi. Tugas 30 tetap jalan. Produk mengirim dua bagian:
  - 2006/01 untuk Word 2007;
  - 2009/07 berisi ribbon yang sama ditambah `contextMenus`.
  Keduanya harus dijaga identik bagian ribbon-nya. Usul: dibangkitkan dari satu sumber oleh `tools/build.py`.
- Daftar menu untuk Tugas 30:
  - teruji: `ContextMenuText`, `ContextMenuSpell`, `ContextMenuTextTable`, `ContextMenuHeading`, `ContextMenuList`,
    `ContextMenuFootnote`;
  - belum teruji, untuk dicek di Tugas 30/39: `ContextMenuHeadingTable`, `ContextMenuListTable`,
    `ContextMenuTextLinked`, `ContextMenuHeadingLinked`, `ContextMenuGrammar`.

## Riwayat run

| Run | Mode | Hasil |
|---|---|---|
| 1 | `--discover` | Temuan 1 (callback ke produk) dan 2 (ejaan saat mengetik mati). Dump UIA kosong (temuan 3). `ContextMenuFootnotes` tidak tampil. |
| 2 | `--discover`, produk dilepas, ejaan dinyalakan | Pertanyaan 1, 3 dan 4 terjawab; item kita di akhir tiap menu; AutomationId item kosong. |
| 3 | final | Item di atas Cut; `ContextMenuFootnote` tampil. Filter UIA berbasis kotak masih ikut menangkap item ribbon di belakang popup. |
| 4 | final, filter UIA berbasis pohon, kasus kata dengan saran | Bukti di atas. |

Untuk uji di versi lain lihat `tests/manual-checklist.md` (bagian "EYD checker, Spike 2").
