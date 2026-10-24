# Spike 1 — gelembung modeless, event seleksi, tick idle, posisi, fokus, shortcut (2026-10-24)

Rencana EYD Tugas 1; spesifikasi §3.1, §5.2 opsi C, §9 spike 1, §10 P11. Ini temuan, bukan kode produk.

## Lingkungan dan cara menjalankan

- Word 2021 (Home & Student 2021 Retail) 16.0.20430.20182, VBA 64-bit, Windows 11.
- Layar 1920 × 1200 dengan skala **150 % (144 DPI)**; zoom dokumen 119 %; teks Aptos 12 pt, bahasa Indonesia.
- Ikut termuat di Word yang dimulai dari shell: `SkripsiKit.dotm` dan satu template pengelola referensi (STARTUP),
  serta satu add-in COM pemeriksa tulisan pihak ketiga.
- Tata letak papan ketik terpasang: US (`04090409`) dan Indonesia-US (`04090421`).

Berkas probe (`docs/research/eyd/spikes/probes/`):

| Berkas | Isi |
|---|---|
| `make_probe.py` | `make_probe.py <out.dotm> <module.bas|.cls|form.json>... [--ribbon <xml>]`: `tools/build.py::_build_in_word` (penjaga VBOM ikut), lalu selalu `inject_macro_table`, dan `inject_ribbon` bila `--ribbon`. `build/gen/references.txt` dikembalikan seperti semula. |
| `spike1.bas` | `modSpike1`: event, tick, gelembung, hook Esc, `Spike1_Shortcuts` (pertanyaan 8–9). |
| `clsSpike1Events.cls` | `WithEvents Application` (event aplikasi butuh modul kelas). |
| `frmSpike1.json` + `.vba` | form 260 × 90 pt, satu label (format `src/forms`). |
| `spike1.py` | driver: fase 1 Word tersembunyi (shortcut), fase 2 Word sungguhan (aturan Tugas 39). |

Tambahan dari daftar berkas brief: modul kelas dan tata letak form. `WithEvents` tidak bisa di modul standar, dan
form tidak bisa dibuat saat jalan tanpa akses VBOM, jadi `make_probe.py` juga menerima `.cls` dan tata letak `.json`.
Tanpa `.json`, panggilannya tetap persis `_build_in_word(modules, [], out)`.

```
python docs/research/eyd/spikes/probes/spike1.py <folder-keluaran>            # dua fase, exit 0 = semua lulus
python docs/research/eyd/spikes/probes/spike1.py <folder-keluaran> --shortcuts-only
```

Alur fase 2 (Word sungguhan):
1. Tidak boleh ada WINWORD asing, dan PC harus diam ≥ 60 dtk (`GetLastInputInfo`).
2. Word dimulai dengan `/x /w`, lalu tunggu 15 dtk. Run dibatalkan kecuali ada tepat satu "Document1" kosong tanpa
   jendela modal.
3. Probe dimuat dengan `AddIns.Add(path, True)`.
4. Semua tombol lewat `vq.Input`. Sebelum tiap kirim, input yang lebih baru dari kiriman terakhir kita menghentikan run.
5. Tahapan:
   - A: ketik "Hasil resiko tinggi ";
   - B: Left × 12;
   - C: ketik 20 karakter;
   - D: Esc saat gelembung tampil;
   - E: ketik 120 karakter terus-menerus (± 5 dtk).
   Tiap tahap diberi tangkapan layar.
6. Probe dilepas dengan `Installed = False`, lalu `_forget_addin`. Word ditutup dengan `Saved = True`.

Bukti di bawah dari run 3 (kode final). Run 1 dan 2 dipakai untuk dua temuan, lihat "Temuan tambahan".
Setelah tiap run:
- tidak ada WINWORD tersisa;
- `AccessVBOM` tidak ada;
- jumlah `.asd` tetap 13 dan tidak ada `~WRA` baru;
- `Normal.dotm`, `settings.json` dan `ExcludeDictionaryID0421.lex` sama (sha256; `Normal.dotm` juga mtime);
- AutoCorrect `ReplaceText` kembali ke nilai semula;
- daftar tata letak papan ketik kembali `4090409 4090421`.

## Jawaban pertanyaan 1–9

1. **`WindowSelectionChange`** terpicu sekali per tekan panah. Saat mengetik biasa tidak terpicu: 0 event selama
   20 karakter (tahap C) dan 0 event selama 120 karakter (tahap E). `End` juga memicunya.
2. **Tick `OnTime Now + 1.5/86400`** terkirim saat idle, tetapi jaraknya 1,0 atau 2,0 dtk, tidak pernah 1,5 dtk,
   karena `Now` beresolusi 1 detik. Contoh selang tahap A: 1015 dan 2016 ms.
   Tick **tidak ditahan** saat mengetik terus-menerus. Di tahap E (40 ms per karakter) tetap ada 3 tick dalam
   5,2 dtk, dengan `idle_ms=0`. Di tahap C, satu tick jatuh di tengah ketikan.
3. **`GetLastInputInfo` / `GetTickCount`** jalan dari VBA 64-bit (`Declare PtrSafe`, `LASTINPUTINFO` = 2 × `Long`).
   Nilai idle masuk akal: 0–31 ms saat mengetik dan naik terus saat diam (1859, 2875, 3891 …).
   `GetTickCount` mengembalikan `DWORD`, padahal `Long` VBA bertanda. Setelah ±24,8 hari uptime nilainya negatif,
   jadi probe mengubahnya ke tak-bertanda lewat `Double`. Kode produk wajib melakukan hal yang sama.
4. **`Window.GetPoint`** mengembalikan piksel layar dalam ruang koordinat yang sama dengan `GetWindowRect`. Ini
   piksel fisik, karena Word sadar-DPI. Contoh: `getpoint=495,505,74,60`. `GetDpiForWindow(OpusApp)` = 144.
   Konversi pt = px × 72 / DPI menghasilkan `Left=247,5 Top=282,5` pt, dan form jatuh tepat di
   `form_px=495,565,1015,745` (2 px per pt). Celah atas form ke dasar kata: **0 px**. Tinggi baris dari GetPoint:
   60 px. Tangkapan layar `s2-bubble.png` cocok: tepi kiri gelembung di bawah awal "resiko", tepat di bawah baris.
   Cadangan `GetDeviceCaps(LOGPIXELSX)` ada di kode, tetapi tidak terpakai di mesin ini.
5. **Bingkai judul hilang.** `SetWindowLongPtr(GWL_STYLE)` pada `ThunderDFrame` setelah `Load` (sebelum `Show`)
   mengubah style dari `84C80080` menjadi `84000080`, dengan `SWP_FRAMECHANGED`. Setelah `Show vbModeless` style
   tetap tanpa caption (`94000080`). Yang tersisa bingkai tipis 3 px: window 520 × 180, klien 514 × 174.
6. **Fokus kembali ke dokumen.** Setelah `.Show vbModeless`, `SetFocus` Win32 ke `_WwG` mengembalikan fokus dalam
   0–16 ms. Log VBA tiap show: `fg=OpusApp focus=_WwG`. Python (`GetGUIThreadInfo`) setelah tahap B, C dan D:
   foreground = jendela utama Word, fokus `_WwG`. Ke-20 karakter masuk utuh:
   `Hasil reqwertyuiopasdfghjklzsiko tinggi`.
   - `_WwG` didapat dari rantai `FindWindowEx` `OpusApp > _WwF > _WwB > _WwG`.
   - `ActiveWindow.Hwnd` (Word 2013+) mengembalikan `OpusApp`.
7. **Hook `WH_KEYBOARD` thread-lokal** melihat Esc (`hook esc shown=True`) dan meneruskannya (`CallNextHookEx`,
   tidak ditelan). Buktinya, mode Extend Word yang menyala (`ExtendMode` True) mati setelah Esc. Gelembung
   tersembunyi.
   - Hook hanya terpasang selama gelembung tampil, dan dilepas saat sembunyi dan saat stop.
   - Callback tidak re-entrant dan tidak pernah menampilkan dialog.
   - Callback hanya menjadwalkan penyembunyian. Lihat temuan OnTime di bawah.
8. **`FindKey` setelah `ClearAll`** (Word tersembunyi pribadi, STARTUP dilepas untuk proses itu saja, konteks =
   template probe), lalu binding `Normal.dotm` dicek terpisah:

   | Kombinasi | FindKey | Normal.dotm | Profil ctrl | Profil alt | AltGr | Hasil |
   |---|---|---|---|---|---|---|
   | Ctrl+Alt+F7 | `ToolsHHC` (bawaan) | – | bebas | bebas | t/a | **gagal: bawaan** |
   | Ctrl+F7 | kosong | – | bebas | bebas | t/a | bebas |
   | Ctrl+Alt+F8 | kosong | – | bebas | bebas | t/a | bebas |
   | Ctrl+Shift+F8 | `ColumnSelect` (bawaan) | – | bebas | bebas | t/a | **gagal: bawaan** |
   | Ctrl+Alt+J | kosong | – | bebas | bebas | aman di 5 tata letak | bebas |
   | Ctrl+Alt+W | kosong | – | bebas | bebas | US-International `å` (E5) | **gagal: AltGr** |
   | Ctrl+Alt+Q | kosong | – | bebas | bebas | Jerman `@` (40), US-International `ä` (E4) | **gagal: AltGr** |
   | Ctrl+Alt+B | kosong | – | bebas | bebas | aman di 5 tata letak | bebas |
   | Ctrl+Alt+X | kosong | – | bebas | bebas | Polandia `ź` (17A) | **gagal: AltGr** |

   - Baris kontrol: Ctrl+B = `Bold`; Ctrl+Alt+E = simbol € (kategori 6), juga AltGr di Jerman, Polandia dan
     US-International; Ctrl+Alt+G = `SelectAndScrollToNextE2o`. Jadi `FindKey` memang melaporkan perintah bawaan.
   - Tidak ada kandidat yang sama dengan kasus Ctrl+Alt+G di `SK_ShortcutNote` atau dengan `Alt+Shift+0`.
9. **AltGr** diuji dengan `ToUnicodeEx(vk, scan, state VK_CONTROL+VK_MENU, buf, 4, 0, hkl)` pada lima tata letak:
   - US dan Indonesia (= US): selalu 0;
   - Jerman `00000407`, Polandia `00000415` dan US-International `00020409`: dimuat sementara dengan
     `LoadKeyboardLayout(KLF_NOTELLSHELL)` lalu di-`UnloadKeyboardLayout`.
   Daftar dan tata letak aktif sebelum/sesudah sama (`4090409 4090421`, aktif `4090421`).
   US-International ditambahkan karena varian US ini wajar dipakai di Indonesia, dan ternyata ia yang menggugurkan
   Ctrl+Alt+W.

## Kriteria lulus (run 3: semua lulus, exit 0)

| Kriteria | Hasil |
|---|---|
| Gelembung ≤ 300 ms setelah navigasi panah | Tekan Left ke-8 (kursor masuk "resiko"): event → tampil 31 ms, → fokus kembali 47 ms; dari kirim tombol sampai fokus 47 ms; Python melihat jendela tampil 47 ms setelah kirim. Tampil ulang di kata yang sama: 0–16 ms |
| 20 karakter ada di dokumen | `Hasil re` + `qwertyuiopasdfghjklz` + `siko tinggi` |
| Foreground = jendela utama Word, `GetFocus` = `_WwG` | Ya, di 7 dari 7 show (VBA) dan di tahap B/C/D (Python) |
| Atas gelembung ≤ satu tinggi baris di bawah kata | Celah 0 px, tinggi baris 60 px, di 150 % |
| Tidak ada event/tick per ketukan | Tahap C: 0 event, 1 tick dalam 1,4 dtk; tahap E: 0 event, 3 tick dalam 5,2 dtk (120 ketukan) |
| Esc terlihat hook dan tetap sampai ke Word | `hook esc shown=True`; ExtendMode True → False; gelembung tersembunyi |
| ≥ 3 kandidat bebas native, bebas di kedua profil, aman AltGr | 4: Ctrl+F7, Ctrl+Alt+F8, Ctrl+Alt+J, Ctrl+Alt+B |
| DPI 125 / 150 % dan Word 2010/365 | 150 % diuji di sini. 100 %, 125 %, dua monitor, Word 2010 dan Microsoft 365 masuk `tests/manual-checklist.md` |

## Temuan tambahan (berdampak ke Tugas 27–29 dan 39)

1. **Word hanya punya satu timer `OnTime`.** `OnTime` baru membatalkan yang masih tertunda. Run 1 membuktikannya:
   hook menjadwalkan `OnTime Now, "Spike1_HideFromEsc"`, lalu tick berhenti selamanya (0 tick selama 10 dtk
   sesudahnya). Run 2 dan 3 memakai `HideFromEsc` yang memasang ulang tick, dan tick jalan lagi.
   Slot itu milik seluruh proses Word, jadi kerugiannya dua arah:
   - add-in lain yang memanggil `OnTime` membatalkan tick EYD;
   - setiap kali EYD memasang ulang tick, `OnTime` lain yang masih tertunda ikut batal. Ini termasuk timer
     template STARTUP pengelola referensi milik pengguna dan `SK_DeferredStartup` milik SkripsiKit sendiri
     (modMain).
   Tick 1–2 dtk yang terus dipasang ulang, apalagi juga dari `WindowSelectionChange`, membuat timer add-in lain
   praktis tidak pernah sempat jalan selama pemeriksaan langsung menyala.

   **Aturan koeksistensi untuk Tugas 27 (dipilih).** `OnTime` dipanggil sesedikit mungkin, dan hanya selama ada
   yang perlu dikerjakan:
   - `OnTime` EYD dipanggil hanya dari dua tempat:
     - callback tick EYD sendiri (memasang tick berikutnya);
     - `WindowSelectionChange`, dan hanya bila tick EYD dianggap hilang (`GetTickCount` sudah lewat jatuh tempo
       + 3 dtk tanpa tick jalan). Bila tick masih tertunda, event seleksi **tidak** memanggil `OnTime`.
   - Hook Esc tidak memakai nama makro lain. Hook menyalakan bendera lalu memanggil `OnTime Now` untuk tick EYD
     itu sendiri. Yang terganti hanya tick kita yang tertunda; tick itulah yang menyembunyikan gelembung lalu
     memasang ulang. Jalan ini sudah dibuktikan di run 2–3 lewat `HideFromEsc`.
   - Rantai tick hanya hidup selama pemeriksaan langsung menyala **dan** dokumen aktif adalah dokumen live (P1).
     Di luar itu rantai berhenti, dan tidak ada `OnTime` EYD yang tertunda.
   - Tick EYD tidak pernah dipasang selama `SK_DeferredStartup` masih tertunda. `SK_DeferredStartup` memasang
     tick EYD pertama di akhir jalannya.
   - Biaya yang diterima dan dicatat di panduan pengguna: selama pemeriksaan langsung menyala di dokumen live,
     `OnTime` add-in lain yang jatuh temponya lebih dari ±2 dtk ke depan akan batal. Pengguna yang terganggu bisa
     mematikan "Periksa saat mengetik"; tombol "Periksa EYD" tidak memakai tick.

   Alternatif Win32 `SetTimer` + `AddressOf` **tidak** dipakai di v1, karena:
   - callback-nya jalan dari loop pesan, di luar konteks makro Word;
   - memanggil model objek dari situ saat dialog modal terbuka atau Word sedang sibuk tidak aman;
   - reset VBA dengan timer aktif bisa membuat Word crash (risiko yang sama dengan hook);
   - spike ini tidak mengujinya.
   Bila biaya di atas terbukti mengganggu, `SetTimer` perlu spike sendiri.
2. **Interval tick:** `Now + 1.5/86400` berarti 1–2 dtk. Untuk produk, jadwalkan tick 1 dtk
   (`Now + TimeSerial(0, 0, 1)`) dan kerjakan pemindaian hanya bila `GetTickCount` sudah ≥ 1500 ms sejak pemindaian
   terakhir. Karena `Now` beresolusi 1 detik, selang efektifnya 2 dtk.
3. **Tick tetap jalan saat mengetik.** Mesin harus memeriksa idle sendiri (`GetLastInputInfo`, mis. ≥ 700 ms)
   sebelum memindai. Ini dasar hitungan `skippedTyping` di Tugas 39.
4. **AutoCorrect Word sudah mengganti `resiko` → `risiko`** saat spasi diketik di dokumen berbahasa Indonesia
   (entri AutoCorrect `resiko` = `risiko`, `ReplaceText` menyala). Run 1 tidak pernah menampilkan gelembung di
   tahap B karena katanya sudah berubah.
   - Uji Word sungguhan (Tugas 39) harus mematikan `ReplaceText` selama run lalu memulihkannya (seperti probe ini),
     atau mengetik kata tanpa spasi sesudahnya.
   - Untuk mesin, sebagian pasangan `baku.tsv` sudah dibetulkan Word sendiri saat mengetik. Pemeriksa tetap perlu
     untuk teks tempelan dan dokumen lama.
5. **Mengetik tidak menyembunyikan gelembung** karena tidak ada event seleksi. Di tahap C gelembung baru hilang
   pada tick berikutnya (`hide why=tick-word-changed`), ±1,3 dtk setelah ketikan pertama (bisa sampai ±2 dtk). Spesifikasi §3.1 meminta
   "terus mengetik → gelembung hilang". Hook keyboard memang terpasang selama gelembung tampil, jadi produk bisa
   menyembunyikan gelembung pada tombol karakter pertama. Tidak ada biaya per ketukan saat gelembung tidak tampil.
6. **Tampil ulang di kata yang sama** (setiap Left di dalam "resiko") hanya memindah dan memfokus ulang dalam 0 ms.
   Produk sebaiknya melewatkannya bila temuannya sama.
7. **Tombol F8 sungguhan tidak menyalakan `Selection.ExtendMode`** (dibaca lewat COM) di kedua run; sebabnya belum
   diketahui. Bukti Esc memakai `ExtendMode = True` yang dipasang lewat COM.
8. **Satu tick tertunda masih jalan setelah `Spike1_Stop`** (`tick-after-stop`). Pelepasan add-in harus menunggu
   ±3 dtk, atau sub tick harus selalu keluar diam-diam bila sudah berhenti (probe melakukan keduanya).
9. **Bingkai 3 px** tersisa setelah caption dibuang. Bila desain ingin tanpa bingkai, `WS_EX_DLGMODALFRAME` /
   `WS_EX_WINDOWEDGE` di `GWL_EXSTYLE` juga perlu dibuang; ini belum diuji.

## Cadangan (brief langkah 3)

Semua kriteria lulus di Word 2021 pada 150 %, jadi tidak ada cadangan yang dipakai. Aturan cadangan berikut tetap
berlaku bila uji manual (100/125 %, Word 2010, Microsoft 365) gagal:
- Fokus gagal kembali: gelembung tidak muncul otomatis. Gelembung hanya dibuka dari baris panel, klik kanan
  "Mengapa? (EYD)" atau shortcut EYD. Selama kursor di temuan, status bar menampilkan "teks → saran" (Tugas 28
  langkah 3–4 berubah).
- `GetPoint` tidak andal: gelembung menempel di kanan bawah jendela Word (Tugas 28).
- Event seleksi tidak terpicu saat navigasi: tick membandingkan `Selection.Start` (Tugas 27).
- Hook keyboard tidak aman: Esc menutup gelembung hanya bila gelembung punya fokus. Selain itu gelembung
  sembunyi pada perubahan seleksi atau tick berikutnya.
- Kandidat shortcut bebas < 3: kirim yang ada. Bila tidak ada, v1 tanpa shortcut EYD bawaan; pengguna tetap bisa
  memasangnya (Tugas 29), dan ribbon serta klik kanan tidak berubah.

Untuk Word 2010, `Window.Hwnd` tidak ada. Produk mencari `OpusApp` sendiri, misalnya `FindWindow` dengan judul
jendela, atau `GetForegroundWindow` saat event datang. Di Windows 7, `GetDpiForWindow` tidak ada, jadi cadangan
`LOGPIXELSX` yang dipakai. Keduanya ada di daftar uji manual.

## Daftar kandidat shortcut final (urutan; Tugas 29 menyalinnya ke `profiles/keys/eyd-shortcut.json`)

1. `Ctrl+F7`
2. `Ctrl+Alt+F8`
3. `Ctrl+Alt+J`
4. `Ctrl+Alt+B`

Gagal:
- `Ctrl+Alt+F7`: perintah bawaan `ToolsHHC`.
- `Ctrl+Shift+F8`: perintah bawaan `ColumnSelect`.
- `Ctrl+Alt+W`: AltGr di US-International (`å`).
- `Ctrl+Alt+Q`: AltGr di Jerman (`@`) dan US-International (`ä`).
- `Ctrl+Alt+X`: AltGr di Polandia (`ź`).

Tidak diuji, sesuai P11: kombinasi Alt+Shift dan `Ctrl+Alt+E` (sumber catatan akhir/€).

Catatan untuk Tugas 29:
- Saat binding dipasang, P11 tetap mengecek `FindKey` dan AltGr pada tata letak yang **terpasang** di PC pengguna.
  Daftar ini hanya urutan usulan. Tata letak lain (mis. Ceko, Hungaria) memakai AltGr+B/W/Q/X.
- `Ctrl+F7` adalah perintah "Move" jendela di Word lama. Di Word 2021 `FindKey` kosong; Word 2010 dicek manual.
- Di laptop, tombol F biasanya perlu Fn.
