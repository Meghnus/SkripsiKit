# Spike 3 — perilaku kamus pengecualian Word (2026-10-24)

Rencana EYD Tugas 3; spesifikasi §5.2 opsi A, §9 spike 3, §10 keputusan 2. Ini temuan, bukan kode produk.
Melanjutkan uji `.lex` di `docs/research/2026-10-24-eyd-research.md` §1.5.

## Lingkungan dan cara menjalankan

- Word 2021 (Home & Student 2021 Retail) 16.0.20430, 64-bit, Windows 11. Kamus Indonesia terpasang
  (`C:\Program Files\Microsoft Office\root\Office16\PROOF\MSSP7ID.LEX`).
- Berkas yang diuji: `%APPDATA%\Microsoft\UProof\ExcludeDictionaryID0421.lex`. Di mesin ini isinya hanya BOM
  (`FF FE`, 2 bita).
- Opsi pemilik saat uji: "Check spelling as you type" **mati**, "Ignore words in UPPERCASE" **menyala**.

```
python docs/research/eyd/spikes/probes/spike3.py <folder-keluaran>                  # exit 0 = semua kriteria lulus
python docs/research/eyd/spikes/probes/spike3.py <folder-keluaran> --only live,size400
```

`probes/spike3.py` (hanya Word tersembunyi, tanpa input):
1. Menolak jalan bila ada WINWORD apa pun: Word pemilik akan ikut membaca `.lex` uji. Sebelum tiap tulis `.lex`
   dicek lagi bahwa tidak ada WINWORD selain milik probe.
2. Cadangan darurat di `%TEMP%`, dipulihkan oleh run berikutnya sebelum hal lain bila run sebelumnya terbunuh
   (seperti run 2):
   - potret registri `Word\Options` dan `Proofing Tools\1.0\Office` di `skripsikit-spike3-reg-backup.json`;
   - bita `.lex` asli di `skripsikit-spike3-lex-backup.json` (juga disimpan di memori).

   Bila di akhir masih ada WINWORD, pemulihan registri tidak dijalankan: hasil mencatat `registry_restore_skipped`,
   berkas cadangan dibiarkan untuk run berikutnya, dan run dinyatakan gagal.
3. Setiap Word probe dicek dulu: bila `Languages(1057).ActiveSpellingDictionary` Nothing, probe menutup Word dan
   berhenti sebelum pemeriksaan ejaan apa pun (lihat pertanyaan 6).
4. Per kasus: tulis entri uji (UTF-16 LE + BOM, satu entri per baris CRLF), mulai satu Word tersembunyi privat
   (`start_word`), lepas template STARTUP untuk proses itu saja, nyalakan "Check spelling as you type", buat dokumen
   id-ID dan baca `doc.Content.SpellingErrors`. Lalu kembalikan opsi, Quit, tunggu proses keluar, tulis kembali
   bita asli dan cek sha256-nya. Bila berkas tadinya tidak ada, berkas dihapus.
5. Setelah semua kasus: nilai registri `Word\Options` dan `Proofing Tools\1.0\Office` dikembalikan ke potret
   awal (lihat temuan 3), lalu dibandingkan bersama Normal.dotm, settings.json, seluruh isi `UProof`, AccessVBOM
   dan sisa WINWORD.

Teks uji: satu baris "Kata <bentuk> ini." per bentuk, setiap bentuk muncul tepat sekali:
- dasar: *analisa, obyek, ijin, himbau, sistim*;
- turunan: *menganalisa, dianalisa, analisanya, menganalisanya, obyeknya, perijinan, diijinkan, ijinnya, himbauan,
  menghimbau*;
- huruf: *Analisa, ANALISA, Obyek, Ijin, Ramadhan, ramadhan*;
- tanda hubung: *non-formal, Non-formal, sub-bab*;
- frasa: *tolak ukur, olah raga*;
- kontrol: *analisis, objek, izin, imbau, sistem, nonformal, subbab, xqzvbkt, XQZVBKT*.

Isi `.lex` per kasus:

| Kasus | Entri |
|---|---|
| `base` | `.lex` asli (kosong) |
| `lower` | analisa, obyek, ijin, himbau, sistim, non-formal, sub-bab, ramadhan, tolak ukur, olah raga |
| `cap` | Analisa, Obyek, Ramadhan, Non-formal |
| `upper` | ANALISA, OBYEK |
| `derived` | analisa, menganalisa, dianalisa, analisanya, ijin, perijinan, diijinkan |
| `live`, `late_first`, `live_remove` | seperti `lower`, ditulis atau dicabut saat Word berjalan |
| `size400` … `size50000` | n entri: kata tidak baku dari `baku-draft.tsv`, lalu kata sintetis `zq????x`; *analisa* di awal, *sistim* di tengah, *obyek* di akhir |

"Ditandai karena .lex" = ditandai di kasus itu tetapi tidak ditandai di `base`.

Tanpa `.lex`, Word sudah menandai: *menganalisa, dianalisa, menganalisanya, diijinkan, ramadhan* (huruf kecil) dan
*xqzvbkt*. Untuk bentuk-bentuk ini kasus lain tidak memberi informasi.

## Jawaban pertanyaan 1–7

### 1. Bentuk berimbuhan: tidak ikut

Hanya *analisa*, *obyek*, *ijin*, *himbau* yang terdaftar (kasus `lower`):

| Bentuk | Hasil |
|---|---|
| analisanya, obyeknya, perijinan, ijinnya, himbauan, menghimbau | **tidak ditandai** |
| menganalisa, dianalisa, menganalisanya, diijinkan | sudah ditandai Word tanpa `.lex` |

Bentuk turunan yang didaftarkan sendiri (kasus `derived`) ditandai: *analisanya*, *perijinan*.
Jadi `.lex` mencocokkan token utuh, bukan kata dasar.

### 2. Huruf besar/kecil: entri kecil mencakup Kapital, kecuali dua kelompok

| Entri | ditandai di teks |
|---|---|
| huruf kecil (`lower`) | analisa, **Analisa**, obyek, **Obyek**, ijin, **Ijin**, himbau, sistim, non-formal, sub-bab |
| huruf kecil, "Ignore UPPERCASE" dimatikan sementara | yang di atas + **ANALISA** |
| Kapital (`cap`) | hanya Analisa, Obyek, Ramadhan, Non-formal; *analisa*, *obyek* huruf kecil **tidak** |
| KAPITAL (`upper`) | tidak ada; ANALISA hanya bila "Ignore UPPERCASE" dimatikan |

Dua kelompok yang tidak tercakup oleh entri huruf kecil:
- kata bertanda hubung: entri `non-formal` tidak menandai *Non-formal*;
- kata yang di kamus utama Word berhuruf Kapital: entri `ramadhan` tidak menandai *Ramadhan*. Word sendiri sudah
  menandai *ramadhan* kecil.

Entri Kapital hanya menandai bentuk Kapital. Entri KAPITAL tidak berguna: pengaturan bawaan Word (juga di mesin
pemilik) mengabaikan kata KAPITAL, dan bila opsi itu mati, entri huruf kecil sudah menandainya.

### 3. Tidak perlu mulai ulang Word

Kasus `live` (run 5): Word sudah memeriksa ejaan dengan `.lex` kosong, lalu `.lex` ditulis selagi Word berjalan.

| Langkah sesudah menulis | *analisa, obyek, ijin, himbau, sistim* ditandai? |
|---|---|
| langsung baca ulang dokumen yang sama | tidak |
| langsung `SpellingChecked = False` + `ResetIgnoreAll` ("Periksa ulang dokumen") | tidak |
| 3 dtk kemudian, periksa ulang dokumen yang sama | **ya** |
| dokumen baru | ya |
| teks dokumen lama ditulis ulang (seperti diketik baru) | ya |

- `late_first`: Word dimulai, dokumen dibuat, `.lex` ditulis sebelum pemeriksaan pertama. Hasil: ditandai.
- `live_remove`: Word dimulai dengan entri, lalu `.lex` asli dikembalikan. Pemeriksaan ulang langsung dan dokumen
  baru sudah tidak menandai lagi.

Kesimpulan: Word membaca ulang `.lex` sendiri dalam beberapa detik setelah berkas berubah (run 4: belum terbaca
pada pemeriksaan sekitar 0,1 dtk sesudah menulis, run 5: sudah terbaca setelah 3 dtk). "Periksa ulang dokumen"
menampilkan perubahan bila dijalankan setelah jeda itu. Word tidak mengunci berkas selama berjalan dan tidak
menulis ulang berkas (`word_rewrote_lex = false` di semua kasus).

### 4. Ukuran: tidak ada batas sampai 50.000 entri

| Entri | Bita | Awal/tengah/akhir ditandai | Mulai Word (ms) | Pemeriksaan pertama (ms) | Dokumen 18.301 kata (ms) |
|---|---|---|---|---|---|
| 0 (`base`) | 2 | – | 1.632–3.559 | 69–3.869 | 507–2.443 |
| 400 | 8.194 | ya/ya/ya | 1.622–3.215 | 275–5.624 | 933–7.452 |
| 2.000 | 36.994 | ya/ya/ya | 2.152–3.772 | 280–8.460 | 1.249–4.288 |
| 10.000 | 180.994 | ya/ya/ya | 2.498–3.938 | 276–9.654 | 1.146–4.026 |
| 50.000 | 900.994 | ya/ya/ya | 2.742–3.442 | 526–11.782 | 1.138–1.894 |

Rentang dari run 4–7 (4 run per ukuran) dan run 3–8 untuk `base` (6 run):
- Waktu mulai Word tidak naik dengan ukuran.
- Pemeriksaan dokumen besar sesudah pemanasan juga tidak naik dengan ukuran. Jumlah temuannya sama (2.000) di
  semua ukuran.
- Pemeriksaan pertama sesudah mulai (memuat speller dan `.lex`) sangat bervariasi. Mesin sedang dipakai proses
  lain, jadi angkanya berisik. Ukuran 10.000 dan 50.000 cenderung beberapa detik lebih lama, tetapi 400 pun
  pernah 5,6 dtk.
- Entri tidak perlu urut: entri terakhir dari 50.000 tetap ditandai.

### 5. Tanda hubung dan frasa

- Entri bertanda hubung berlaku sebagai satu token: `non-formal` dan `sub-bab` ditandai utuh (rentang galat =
  "non-formal"). Saran Word: *nonformal*, *subbab*.
- Bentuk Kapital bertanda hubung butuh entri sendiri (lihat 2).
- Entri berspasi (`tolak ukur`, `olah raga`) tidak berefek. Frasa utuh maupun bagiannya tidak ditandai. Ini cocok
  dengan §5.2 ("hanya kata tunggal tanpa spasi").

### 6. Cara mengetahui kamus Indonesia terpasang

| Pemeriksaan | Indonesia (1057) | Inggris (1033) | Finlandia (1035) / Thai (1054), tanpa proofing |
|---|---|---|---|
| `Languages(n).ActiveSpellingDictionary` | `MSSP7ID.LEX`, `...\Office16\PROOF` | `MSSP7EN.LEX` | **Nothing** |
| `Languages(n).SpellingDictionaryType` | 0 | 0 | 0 (tidak membedakan) |
| `PROOF\MSSP7xx.LEX` di `Application.Path` | ada | ada | tidak ada |

Pakai `Languages(1057).ActiveSpellingDictionary Is Nothing` sebagai tanda utama. Keberadaan
`Application.Path & "\PROOF\MSSP7ID.LEX"` hanya cadangan: jalur PROOF bisa berbeda di instalasi MSI lama, dan ini
belum diuji. `SpellingDictionaryType` tidak berguna untuk ini.

**Temuan penting:** `SpellingErrors` pada teks berbahasa tanpa proofing (Finlandia) membuka dialog modal
"Cannot find the proofing tools for Finnish. Check your Office Language Preferences…".
- Dialog tetap muncul di Word tersembunyi dengan `DisplayAlerts = 0`, dan **terlihat** di layar.
- Panggilan COM menunggu sampai OK ditekan, lalu tidak mengembalikan galat apa pun.
- Di run 8 dialog muncul 0,6 dtk setelah panggilan.
- Perilaku ini didokumentasikan dari run 1–3 dan 8. Dialog itu muncul di layar pemilik pada keempat run tersebut.
  Probe sekarang tidak lagi memicunya: uji Finlandia (`--fi-dialog`) sudah dihapus, dan untuk bahasa tanpa
  proofing hanya properti `Languages(n)` yang dibaca.

Jadi SkripsiKit tidak boleh memanggil `SpellingErrors`/pemeriksaan ejaan Word pada rentang id-ID bila kamus
Indonesia tidak ada. `Application.CheckSpelling` belum diuji untuk kasus ini; perlakukan sama.

### 7. `Application.CheckSpelling` mengikuti kamus pengecualian

| Kata | Tanpa `.lex` | Dengan `lower` |
|---|---|---|
| analisa | True (benar) | **False** |
| Analisa | – | **False** |
| obyek | – | **False** |
| analisis | True | True |
| xqzvbkt | False | False |

Hasilnya sama untuk ketiga varian: tanpa `MainDictionary`, `MainDictionary` = nama kamus, dan `MainDictionary` =
objek Dictionary. Tidak ada UI.

## Kriteria lulus (run 4)

| Kriteria | Hasil |
|---|---|
| Bentuk yang terdaftar ditandai di teks id-ID | lulus: analisa, obyek, ijin, himbau, sistim (+ Analisa, Obyek, Ijin, non-formal, sub-bab) |
| Berkas dikembalikan byte-per-byte | lulus: sha256 sama setelah tiap kasus dan di akhir; isi `UProof` sama |
| Tidak ada Word tersisa | lulus: setiap Word keluar sendiri (`wait_exit`), tidak ada yang dibunuh |
| Lain-lain | Normal.dotm (hash + mtime), settings.json sama; AccessVBOM tidak ada; opsi Word kembali; tidak ada dialog VBA; registri sama setelah pemulihan |

Output run 4 (ringkas):
```
q3_live {"before_write": [], "same_doc_no_action": [], "recheck_document": [], "new_document": ["analisa", "himbau", "ijin", "obyek", "sistim"], ...}
q5_hyphen_phrase {"non-formal": true, "Non-formal": false, "sub-bab": true, "tolak ukur": false, "olah raga": false}
house {"lex_restored_every_case": true, "lex_sha_now_equals_orig": true, "uproof_same": true, "normal_same": true, "settings_same": true, "registry_same": true, "no_word_left": true, "accessvbom_absent": true, "options_restored": true, "no_dialogs": true, "no_case_error": true}
all_pass true
registry_restore_actions ["deleted Software\\Microsoft\\Shared Tools\\Proofing Tools\\1.0\\Office IgnoreUpperCase"]
```

## Temuan tambahan

1. **Saran Word untuk kata Kapital yang dikecualikan kosong.** `GetSpellingSuggestions` untuk *Analisa*, *Obyek*,
   *Ijin* mengembalikan daftar kosong. Untuk huruf kecil ada saran, tetapi saran pertama tidak selalu bentuk baku:
   - *analisa* → analis, analisis, …;
   - *ijin* → ijon, izin, …;
   - *himbau* → imbau, …;
   - *obyek* → objek, …;
   - *sistim* → sistem.

   Saran baku harus datang dari gelembung/panel SkripsiKit (`baku.tsv`), bukan dari Word.
2. **`SpellingErrors` tidak bergantung pada "Check spelling as you type"**: hasilnya sama saat opsi mati dan menyala
   (`autospell_off_same: true`). Garis merah di dokumen yang terlihat tetap butuh opsi itu (Spike 2).
3. **Mengubah opsi lewat COM menulis registri, walau nilainya dikembalikan.**
   - `Options.IgnoreUppercase` diubah lalu dikembalikan → muncul nilai baru
     `HKCU\Software\Microsoft\Shared Tools\Proofing Tools\1.0\Office\IgnoreUpperCase = 1` (sebelumnya tidak ada).
   - Run yang terbunuh sebelum opsi dikembalikan meninggalkan `HKCU\Software\Microsoft\Shared Tools\Proofing Tools\1.0\Office\WordSpellingOptions` = 7 (aslinya 6, sudah ada sebelum run pertama; nilai ini tidak ada di `Word\Options`). Bit 0
     tampaknya "Check spelling as you type", karena `Word\Options\AutoSpell` tidak berubah.
   - Probe sekarang memotret dan memulihkan kedua kunci. Tes Tugas 26/39 yang mengubah opsi ejaan juga harus begitu,
     dan `AutoSpell` saja tidak cukup untuk memeriksa opsi "as you type".
4. **Entri Kapital untuk kata yang di kamus utama berhuruf Kapital:** *Ramadhan* hanya ditandai lewat entri
   `Ramadhan`.

## Akibat untuk Tugas 26 (penulis `.lex`)

Brief langkah 3 memberi lima akibat bersyarat. Ini yang berlaku menurut hasil di atas:

1. **Bentuk berimbuhan tidak tercakup (berlaku).** Penulis hanya menambah bentuk turunan yang tercantum di
   `baku.tsv`. Tidak ada pembangkitan bentuk di v1.
2. **Peka huruf (berlaku).** Tulis bentuk huruf kecil **dan** bentuk Kapital, jangan KAPITAL.
   - Untuk kata biasa, entri Kapital sebenarnya mubazir.
   - Entri Kapital wajib untuk kata bertanda hubung dan kata yang di kamus Word berhuruf Kapital.
   - Menulis keduanya untuk semua entri itu sederhana dan aman.
3. **Mulai ulang (tidak berlaku).** Word membaca ulang `.lex` dalam beberapa detik.
   - `msg.eyd.lexRestart` sebaiknya tidak menyuruh mulai ulang. Isinya cukup: garis bawah muncul di dokumen baru
     dan setelah "Periksa ulang dokumen" (atau otomatis).
   - Usul: setelah menulis `.lex`, SkripsiKit menjadwalkan `OnTime` ±5 dtk untuk
     `SpellingChecked = False` pada dokumen yang terbuka.
   - Keputusan teks pesan diserahkan ke Tugas 26.
4. **Kamus Indonesia tidak ada (berlaku).** Deteksi dengan `Languages(1057).ActiveSpellingDictionary Is Nothing`.
   Jangan tanyakan izin `.lex`; pakai gelembung dan panel saja. Jangan memanggil pemeriksa ejaan Word pada teks
   id-ID: dialog modal (pertanyaan 6).
5. **Batas ukuran (tidak ditemukan sampai 50.000 entri / 900 KB).** Tetap pasang batas defensif 10.000 entri
   (ukuran terbesar yang diuji dengan semua posisi ditandai) dan catat ke log bila terpotong. Kebutuhan v1 jauh di
   bawahnya: kurang dari 400 kata tunggal kategori A, ditambah bentuk Kapital.

Tambahan untuk Tugas 26:
- Jangan menulis entri berspasi (tidak berefek).
- Entri bertanda hubung boleh.
- Berkas dibaca Word apa adanya: UTF-16 LE + BOM, CRLF, urutan bebas.
- Word tidak menulis ulang berkas, jadi entri milik SkripsiKit bisa dicabut dengan aman saat uninstall, asal
  entri pengguna dipertahankan.

## Riwayat run

| Run | Mode | Hasil |
|---|---|---|
| 1 | `--only lower` | Pertanyaan 1, 2, 5, 7 terjawab. `base` makan 274 dtk: dialog proofing Finlandia (pertanyaan 6) menunggu OK dan tertutup oleh pihak lain, kemungkinan pemilik. Registri `IgnoreUpperCase` tertinggal; dihapus manual, lalu pemulihan registri ditambahkan ke probe. |
| 2 | `--only none` di bawah `timeout 590` | Terbunuh saat dialog Finlandia terbuka. Word itu keluar belakangan tanpa tindakan saya. `WordSpellingOptions` tertinggal 7 → dikembalikan manual ke 6. `.lex` tidak tersentuh (kasus `base` tidak menulis). Run dengan `timeout` tidak dipakai lagi; run berikutnya di latar belakang dengan log progres. |
| 3 | `--only none` | Dialog diidentifikasi lewat dump UIA dan ditutup dengan UIA Invoke OK. Uji Finlandia dijadikan opsional (`--fi-dialog`, kemudian dihapus). |
| 4 | penuh | Bukti di atas, `all_pass true`. |
| 5 | `live` dengan langkah tambahan + ukuran | Jawaban pertanyaan 3 (jeda 3 dtk). |
| 6, 7 | ukuran saja | Pengulangan untuk rentang waktu. |
| 8 | `--fi-dialog` | Dialog muncul 0,6 dtk setelah panggilan dan ditutup otomatis lewat UIA dalam 2,5 dtk. Teks dialog diambil dari dump UIA run 3. Setelah review, jalur `--fi-dialog` dihapus dari probe: tidak boleh ada probe yang menampilkan dialog ini di layar pemilik. |

Perbaikan setelah review (ronde 1, tanpa run Word baru):
- potret registri disimpan ke berkas dan dipulihkan saat start berikutnya;
- `registry_restore_skipped` dicatat bila masih ada WINWORD di akhir;
- probe berhenti bila kamus Indonesia tidak ada;
- jalur `--fi-dialog` dihapus.

Pemulihan registri dari berkas diuji tanpa Word, dengan `winreg` palsu: potret ditulis, nilai diubah seperti oleh
Word, run "terbunuh", lalu start berikutnya mengembalikan semua nilai.

Setelah tiap run (kecuali sisa run 1 dan 2 yang sudah dipulihkan):
- tidak ada WINWORD tersisa;
- `.lex` = `FF FE` (sha256 `b3d510ef…2209`);
- jumlah `.asd` tetap 13, tidak ada `~WR*` baru;
- AccessVBOM tidak ada.

Belum diuji: Word 2010/2013/2016/Microsoft 365, instalasi MSI (jalur PROOF), dan `CheckSpelling` pada bahasa tanpa
proofing.
