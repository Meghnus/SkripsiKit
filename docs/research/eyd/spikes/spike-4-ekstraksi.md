# Spike 4 — ekstraksi teks dan pemetaan offset (2026-10-24)

Rencana EYD Tugas 4; spesifikasi §5.3–5.4, §9 spike 4, §10 "Putusan panel 1" R1; pre-flight F7 dan tambahan
panel (URL/DOI/e-mail/hasil field = rentang yang dilewati; tidak ada perbaikan yang melintasi batas field). Ini
temuan, bukan kode produk.

## Lingkungan dan cara menjalankan

- Word 2021 16.0.20430, 64-bit, Windows 11. Word tersembunyi pribadi (DispatchEx), tanpa input keyboard/mouse.
- Jendela dokumen di Word tersembunyi: tata letak cetak, `RevisionsView` 0 (final), `MarkupMode` 2 (semua markup),
  `ShowHiddenText` True. "Check spelling as you type" mati (opsi pemilik).
- Templat STARTUP (pengelola referensi dan SkripsiKit) dilepas untuk proses probe saja.
- API ejaan Word tidak pernah dipanggil (pelajaran Spike 3).

```
python docs/research/eyd/spikes/probes/spike4.py <folder-keluaran> [--seed 4] [--keep-docs]   # exit 0 = semua lulus
```

`probes/spike4.py`:
1. Membangun `spike4.dotm` dari `probes/spike4.bas` dengan `make_probe.py`. `AccessVBOM` hanya dinyalakan
   selama build dan dikembalikan oleh `tools/vbom.py`.
2. Menyalakan satu Word tersembunyi. PID-nya dicatat, dan hanya PID itu yang di-Quit, ditunggu atau dibunuh.
3. Membangun dua fixture lewat COM Python:
   - **A**: semua konstruksi pertanyaan 5, satu per paragraf, dengan kata yang bisa diperiksa di sekitarnya;
   - **B**: ±30.000 kata (31.120 kata, 1.464 paragraf utama termasuk sel tabel, 110 field sitasi, 64 catatan
     kaki, 20 tabel 3×3, 134 run miring).
4. Memanggil makro probe lewat `Application.Run`.
5. Membandingkan setiap rentang yang dipetakan dengan `Range(a, b).Text`.

Pengaman: `ShowFieldCodes` dibaca lalu dikembalikan karena tersimpan untuk seluruh aplikasi. Kunci registri
opsi Word dibandingkan sebelum dan sesudah. `Normal.dotm`, berkas `.asd`/`~WRA` baru, dan sisa WINWORD juga dicek.
Sejak putaran perbaikan 1:
- probe memegang `.superpowers/word.lock` selama run;
- `%APPDATA%\Microsoft\Bibliography\Sources.xml` di-hash dan dicadangkan (juga ke `%TEMP%`, untuk run yang
  terbunuh), lalu dikembalikan bita demi bita, atau dihapus bila sebelumnya tidak ada.

**Insiden run 1–6:** fixture CITATION waktu itu memakai `Bibliography.Sources.Add` lalu memperbarui field. Word
menulis sumber palsu "Ali20" ke `Sources.xml` milik pemilik (berkas baru, dibuat 13:15). Controller sudah
menghapusnya. Fixture sekarang hanya memakai jalur tukar-kode (`QUOTE` → kode `CITATION`). **Pelajaran untuk
Tugas 22 dan semua fixture: jangan pernah memanggil `Bibliography.Sources.Add`.**

## Strategi baca yang terbukti ("segment walk") — untuk Tugas 22

1. **Per story, sekali.** Story yang dibaca hanya utama (1), catatan kaki (2) dan catatan akhir (3). Story lain
   dilewati menurut `StoryType`, tanpa membaca paragrafnya. Rentang khusus dikumpulkan dari koleksi story:
   - `Fields`:
     - mulai = `Code.Start − 1`;
     - akhir = `Result.End + 1` bila hasil tidak kosong, selain itu `Code.End + 1`. Word membuang pemisah
       field bila hasilnya kosong (diuji: `QUOTE ""`, `ADDIN` tanpa hasil, `SEQ \h`).
     - Field bersarang juga ada di koleksi. Gabungan rentangnya menjadi satu.
   - `ContentControls`: `Range.Start − 1` … `Range.End + 1`. Penanda awal dan akhir masing-masing satu posisi
     tak terlihat.
   - `OMaths`: `Range`. Huruf matematika adalah pasangan surrogate, satu posisi per unit UTF-16.
   - `InlineShapes`: `Range`.
   - `Revisions` dengan `Type` hapus (2) atau pindah-dari (14).
   - Rentang tabel teratas, dan rentang `Footnotes(i)`/`Endnotes(i)` untuk kunci `f<i>`/`e<i>`.
2. **Per paragraf.** `For Each p In story.Paragraphs`; ambil `p.Range.Start/End`.
   - Badan paragraf = `[Start, End − 1)`. Tanda paragraf dan tanda sel selalu satu posisi, walaupun `Text`
     sel memberi `\r\a` (dua karakter).
   - Rentang khusus yang memotong badan dipotong ke badan itu. Bagian polos di antaranya dibaca lewat **satu
     Range milik story** dengan `TextRetrievalMode.IncludeHiddenText = False`, memakai `SetRange` + `Text`.
     Paragraf tanpa rentang khusus hanya butuh satu kali baca.
   - Bila panjang teks = jumlah posisi, petanya 1:1. Bila lebih pendek, bagian itu dibelah dua menurut panjang
     teks. Satu posisi yang teksnya kosong menjadi celah. Begitulah teks tersembunyi dan pembungkus tak
     terlihat di sekitar field `CITATION` hilang dengan peta tetap tepat. Bila teks lebih panjang dari posisinya,
     paragraf dilewati (`peta`); tidak pernah terjadi di run 2–6.
   - Untuk Tugas 22, tambahkan jalan pintas: bila `Len(t) = 0`, seluruh bagian itu langsung menjadi celah, tanpa
     membelah dua sampai ke posisi tunggal. Bagian yang seluruhnya tersembunyi lalu cukup satu baca. Probe tidak
     memakai jalan pintas ini; hasilnya sama, hanya lebih banyak baca.
3. **Jenis keluaran (F7).**
   - Placeholder: field, content control, OMath dan bentuk menjadi **satu** U+FFFC per rentang.
   - Celah: teks tersembunyi, revisi terhapus dan penanda tak terlihat dibuang. Peta hanya melompat.
   - `Chr(2)` (tanda rujukan catatan kaki/akhir, juga di awal setiap catatan), `Chr(5)` dan `Chr(1)` di dalam
     bagian polos diganti di tempat menjadi U+FFFC. Ini tetap 1:1, jadi U+FFFC seperti ini berada **di dalam**
     satu seg.
   - Rentang khusus yang melewati batas paragraf dipotong per paragraf. Hasil field multi-paragraf (`TOC`,
     `ADDIN CSL_BIBLIOGRAPHY`) dan content control blok menjadi satu U+FFFC di **setiap** paragrafnya, jadi
     seluruh wilayah itu tidak diperiksa. Untuk daftar pustaka itu memang dikehendaki (zona `pustaka`). Untuk
     content control blok yang membungkus teks biasa (misalnya templat kampus), wilayah itu terlewat; Tugas 22
     mencatatnya di `skipped`. Ini tidak diuji di fixture: content control di fixture hanya sebaris.
4. **Miring.** Dibaca hanya bila `story.Font.Italic <> False` (satu baca per story, 1–3 ms).
   - Per paragraf dibaca `Range.Font.Italic`. Paragraf campuran (`wdUndefined`) dibelah dua dengan
     `Font.Italic` pada sub-rentang, sekitar 2·log₂(panjang) baca per batas run.
   - Hasilnya `ital` = `"textStart:len;…"`, dan tepat di fixture A.
5. **Keluaran per paragraf.**
   - `segs` = `"textStart:docStart:len;…"` (bentuk rencana Tugas 22).
   - `ph` = `"textPos:docStart:docEnd:jenis;…"`.
   - Pemetaan: offset di dalam seg → `docStart + offset − textStart`. Offset placeholder → rentang
     konstruksinya.

## Jawaban pertanyaan 1–6

Angka adalah median 3 ulangan di fixture B (1.464 paragraf). Beban mesin berbeda antarrun karena agen lain
memakai CPU; run 5 berjalan dengan CPU 71 % dan semua angkanya sekitar 3× lebih lambat. Rentang di bawah
adalah run 2–6.

### 1. `Range.Text` per paragraf vs satu `Content.Text` dipisah `vbCr`

| Cara | ms (30 ribu kata) |
|---|---|
| `For Each p` + `p.Range.Text` | 71–230 |
| satu `Content.Text` + `Split(vbCr)` | 8–21 |
| `Text` pada Range yang sudah disimpan | 7–25 |
| `For Each p` + menyimpan `p.Range` saja | 157–350 |

- Membaca `Text` itu murah. Biayanya ada pada perjalanan `For Each p` / `p.Range`.
- `Content.Text` **tidak** sejajar dengan paragraf: hanya 1.224 dari 1.464 potongan sama dengan teks
  paragrafnya. Penyebabnya:
  - hasil field muncul tanpa kodenya;
  - sel memberi `\a`;
  - paragraf dengan field tidak 1:1 dengan posisi.
- `Content.Text` hanya cocok untuk menyaring calon temuan, bukan untuk peta.

### 2. `para.Style` vs `para.OutlineLevel`

| Baca | ms per paragraf |
|---|---|
| `Style` (nama) | 0,005–0,030 |
| `Paragraph.OutlineLevel`, 100 paragraf pertama, sebelum hal lain | 0,85–1,5 |
| `Paragraph.OutlineLevel` dalam loop penuh (median 3 ulangan; ulangan pertama 0,5–1,4) | 6,9–32 |
| level lewat gaya: nama gaya → `doc.Styles(nama).ParagraphFormat.OutlineLevel`, di-cache per nama | 0,007–0,035 |

- `Paragraph.OutlineLevel` di loop penuh menjadi sangat lambat setelah dokumen diproses tata letaknya (ulangan
  2–3).
- **Jangan pakai `Paragraph.OutlineLevel` dalam loop.** Pakai level lewat gaya yang di-cache.
- Akibat untuk F12 (`EydParagraphAt` berjalan mundur dengan `Paragraph.Previous`): dengan `OutlineLevel`,
  batas 20 ms tercapai setelah 1–20 paragraf. Pakai nama gaya + cache level gaya. Level outline langsung pada
  paragraf (bukan dari gaya) tidak terlihat dengan cara ini. Itu jarang, karena judul SkripsiKit berbasis gaya.

### 3. `Range.Information(wdWithInTable)` vs rentang tabel yang dihitung dulu

| Cara | ms per paragraf |
|---|---|
| `Information(12)` | median 6,9–32; ulangan pertama 1,3–10 (perilakunya sama dengan OutlineLevel: memicu tata letak) |
| rentang `story.Tables` sekali + penunjuk maju | 0,002–0,013 (pembangunan rentang ikut dihitung) |

Hasil keduanya sama (240 paragraf sel). Pakai rentang tabel.

### 4. `Range.NoProofing`, `Range.Font.Hidden`, `Range.Font.Italic` per paragraf

| Baca | ms per paragraf |
|---|---|
| `NoProofing` | 0,008–0,038 |
| `Font.Hidden` | 0,010–0,055 |
| `Font.Italic` | 0,010–0,048 |
| `Range.Italic` | 0,007–0,040 |

Semuanya jauh di bawah anggaran 0,3 ms. Dua catatan:
- **`Find` dengan format lambat**: sekitar 8–37 ms per `Execute` (134 run miring: 1,1–5,0 s). Jangan pakai
  `Find` untuk memecah run; pakai pembelahan dua.
- **Word mengabaikan spasi saat melaporkan font sebuah rentang.**
  - `" i"`, dengan hanya `i` miring, memberi `Italic = True`.
  - Spasi tersembunyi di akhir run tersembunyi, bila dibaca sendirian, memberi `Hidden = False`.
  - Maka teks tersembunyi dicari lewat panjang teks (`IncludeHiddenText = False`), bukan lewat `Font.Hidden`.
  - Untuk miring, huruf selalu benar; hanya spasi di tepi run yang bisa salah. Bendera miring per token (P2,
    HM-03) tidak terpengaruh. Probe tetap memeriksa tiap spasi dalam rentang yang seragam miring agar `ital`
    tepat; Tugas 22 boleh melewatkan pemeriksaan ini.

### 5. Peta offset tepat untuk semua konstruksi

**100/100 rentang tepat dengan kode field tersembunyi dan 100/100 dengan kode field tampil**, di run 2–6. Isi 100 rentang itu:
- 16 melintasi batas run format;
- 9 tepat setelah hyperlink;
- 8 tepat setelah smart tag;
- 13 tepat setelah placeholder lain (9 field, 2 content control, 1 bentuk, 1 OMath);
- 5 di sekitar celah/catatan;
- 49 acak.

Rekaman paragraf identik antara kode tampil dan tersembunyi, karena posisi tidak bergantung tampilan dan
pembacaan tidak pernah memuat field. Tambahan: 200/200 rentang acak di fixture B.

| Konstruksi | Yang diamati | Teks mesin (contoh) |
|---|---|---|
| `ADDIN CSL_CITATION`, `ADDIN ZOTERO_ITEM CSL_CITATION`, `ADDIN EN.CITE` dengan hasil | `\x13 kode \x14 hasil \x15`. Mode biasa: hanya hasil. `IncludeFieldCodes`: kode tanpa pemisah dan tanpa hasil. Keduanya tidak 1:1. | `penelitian terdahulu ￼ hasilnya` |
| `ADDIN` dari `Fields.Add(wdFieldEmpty)` saja | tanpa pemisah dan tanpa hasil; `Result` kosong di `Code.End + 1` | `Sitasi kosong ￼ tetap` |
| `CITATION` (sumber Word) | run 1–6 (jalur `Sources.Add`, kini dicabut): dibungkus SDT tak terlihat, satu posisi sebelum awal field dan satu sesudah akhirnya; **tidak** ada di `ContentControls`. Posisi itu dibuang sebagai celah. Fixture sekarang memakai tukar-kode, yang tidak membuat pembungkus; perilaku pembungkus tetap ditangani oleh pembelahan dua menurut panjang teks. | `Sumber bawaan ￼ dikutip` |
| `SEQ`, `SEQ \h`, `REF`, bersarang (`QUOTE` berisi `SEQ`) | aturan akhir field di atas berlaku; field bersarang digabung | `Tabel ￼ berisi … Gambar ￼ tersembunyi` |
| tanda rujukan catatan kaki/akhir | `Chr(2)`, satu posisi | `Pernyataan ini￼ didukung data￼ yang` |
| sel tabel | tanda sel satu posisi, `Text` `\r\a`; baris kosong `\r\a` (akhir baris) tidak didaftar | `sel pertama berisi kata` |
| gambar sebaris | lewat `InlineShapes` (COM Python melihat karakternya sebagai `/`, bukan `\x01`) | `Gambar ￼ menunjukkan` |
| content control (teks kaya, teks biasa) | penanda tak terlihat di kedua sisi; `cc.Range` tidak memuatnya | `Isian ￼ dan ￼ diisi` |
| OMath | `om.Range` tepat | `Rumus ￼ digunakan` |
| teks tersembunyi (tengah, akhir, satu paragraf penuh) | dibuang; paragraf yang seluruhnya tersembunyi tidak didaftar | `Hasil penelitian ini tinggi sekali.` |
| sisipan dan hapusan terlacak | hapusan ada di `Text` (semua markup) → celah; sisipan teks biasa | `Hasil tinggi sekali menurut data.` |
| `\x1F`, `\x1E`, nbsp | dikembalikan apa adanya, satu posisi; normalisasi Tugas 8 punya petanya sendiri | `pe\x1Fnelitian non\x1Eformal 10\xA0kg` |
| satu kata di beberapa run ("ol" tebal + "ah raga") | tidak berpengaruh pada posisi | 16/16 rentang tepat |
| `HYPERLINK` di sekitar kata; hyperlink buatan AutoFormat | keduanya field `HYPERLINK` (88) | `lihat ￼ ini`, `tersedia di ￼ untuk` |
| smart tag (`w:smartTag` lewat `InsertXML`, flat OPC) | **Word 2021 menyimpannya**: 4/4 elemen ada di `WordOpenXML` (skrip eksplorasi: juga setelah simpan .docx dan buka ulang). Tidak memakai posisi dan tidak tampak di `Text`; `SmartTags.Count` = 0. Smart tag WordML 2003 (`st1:`) dibuang Word. | `di kota Bandung pada` |
| komentar | tidak ada karakter dan tidak ada posisi (`Reference` = rentang kosong) | `Kalimat ini diberi komentar` |
| kotak teks, header/footer | story 5 dan 6–11 tidak pernah dibaca; kata uji tidak muncul | — |
| run miring dalam paragraf | `ital` tepat: `in situ` 8:7, `et al.` 20:6; potongan kata `pen`/`berda` | — |

**Hanya untuk probe:** dengan `hl = 1`, teks tampilan `HYPERLINK` dibaca sebagai teks (kode dan tanda field
menjadi celah), dan peta 3/3 rentang tetap tepat. Ini bukan pilihan produk. Putusan panel menjadikan semua hasil
field (termasuk URL dan hyperlink) rentang yang dilewati, jadi Tugas 22 selalu memakai placeholder.

### 6. Jalan story (R1)

- `doc.StoryRanges` memberi satu Range per jenis.
  - Story catatan kaki (2) dan catatan akhir (3) masing-masing **satu** Range berisi semua catatan.
  - Untuk 1, 2 dan 3, `NextStoryRange` adalah Nothing, jadi tidak diperlukan.
  - `Footnotes(i).Range` memberi kunci per catatan. Catatan dua paragraf (f3) dan field di dalam catatan (f2)
    terbaca benar.
  - Fixture B: 64/64 kunci catatan.
- Story lain dilewati hanya dengan membaca `StoryType`; loop itu 0,5–0,9 ms. Story yang dilewati: 4 komentar,
  5 kotak teks, 6–11 header/footer, 12–16 pemisah catatan.
- Kata `KATAHEADER`, `KATAFOOTER` dan `KATATEKSBOKS` tidak pernah muncul. Teks catatan tidak muncul di story
  utama.
- Probe menelusuri rantai `NextStoryRange` story yang dilewati hanya untuk catatan ini. Produk cukup membaca
  `StoryType` dan tidak menyentuh story lain.
- `doc.Saved` tetap True setelah ekstraksi.

## Kriteria lulus (run 6, exit 0; run 4 dan 5 juga exit 0)

| Kriteria | Hasil |
|---|---|
| 100/100 rentang tepat, kode field tersembunyi | lulus (run 2–6) |
| 100/100 rentang tepat, kode field tampil | lulus (run 2–6) |
| ≥ 10 lintas run, ≥ 5 setelah hyperlink, ≥ 5 setelah smart tag | 16 / 9 / 8 |
| jalan story: utama + semua catatan kaki/akhir; tanpa header, footer, kotak teks | lulus |
| ekstraksi 30 ribu kata ≤ 1,2 s | median 468 ms (run 6), 444 ms (run 4), 539 ms (run 3), 1.026 ms (run 5, CPU 71 %). Satu panggilan tunggal di run 5: 1.278 ms. |
| baca per paragraf ≤ 0,3 ms | lulus untuk baca yang dipakai strategi: nama gaya, level lewat gaya, rentang tabel, NoProofing, Font.Hidden, Font.Italic. `Paragraph.OutlineLevel` dan `Information` gagal, tidak dipakai. |
| teks mesin sesuai harapan untuk 21 paragraf konstruksi; `ital` tepat; 0 paragraf `peta` | lulus |
| tanpa dialog; Word keluar; `AccessVBOM` absen; `Normal.dotm` sama; tanpa `.asd`/`~WRA` baru; tanpa selisih registri | lulus. **Tetapi `Sources.xml` tidak dicek di run 1–6, dan berubah (lihat insiden di atas).** Cek itu kini ada (`sources_xml_unchanged`), tetapi belum dijalankan dengan Word. |

Rincian waktu ekstraksi:
- Run 4: kumpul 181 ms, jalan 458 ms (fixture B; satu panggilan).
- Run 5: kumpul 348 ms, jalan 917 ms.
- Sebagian besar waktu "jalan" adalah `For Each p` / `p.Range`.
- Anggaran pemeriksaan penuh hangat P14 adalah ≤ 3 s. Ekstraksi memakai 15–35 % darinya.

## Temuan tambahan

- **Nama variabel VBA yang bentrok dengan kata kunci tidak bisa dikompilasi**, dan Word tersembunyi hanya
  menjawab "Can't run the specified macro" atau "Can't move focus to the control…", tanpa dialog. Nama yang
  ditemukan: `iS` (= `Is`), `mE` (= `Me`), `sgN` (= `Sgn`). Pemeriksaan per baris deklarasi lewat VBOM
  menemukan barisnya.
- **`Footnotes.Add(Range, Text:=…)` lewat COM late-bound (Python) mengabaikan `Text`.** Catatan yang dibuat
  kosong. Pembangun fixture Tugas 22 (`tests/eyd_util.py`) harus menulis `note.Range.Text` sesudahnya.
- **`TextRetrievalMode` lewat Python:** mengubah properti pada objek yang dikembalikan
  (`p.TextRetrievalMode.IncludeFieldCodes = True`) tidak berlaku; objek itu harus diberikan kembali ke Range. Di
  VBA, `q.TextRetrievalMode.IncludeHiddenText = False` pada satu Range tetap berlaku setelah `SetRange`; dari
  sinilah semua harapan teks tersembunyi lulus.
- **Aturan batas perbaikan untuk Tugas 22** (tambahan panel: tidak ada perbaikan yang melintasi batas field):
  sebuah temuan hanya boleh diperbaiki bila rentangnya **berada di dalam satu seg dan tidak memuat U+FFFC**.
  - Syarat pertama menolak rentang yang melintasi placeholder atau celah.
  - Syarat kedua perlu karena U+FFFC di tempat (dari `Chr(2)`, `Chr(1)`, `Chr(5)`) tetap 1:1 **di dalam** seg.
    Perbaikan di atasnya akan menghapus rujukan catatan kaki, gambar atau tanda komentar.
  - `ph` menyimpan `docStart:docEnd` setiap placeholder, untuk memangkas rentang temuan.
- **Untuk tick langsung (F12, ≤ 50 ms per paragraf):** jangan memakai pengumpulan per story (fixture B, dengan
  110 field, 64 catatan dan 20 tabel: 67–348 ms). Kumpulkan rentang dari `p.Range.Fields`, `ContentControls`,
  `OMaths`, `InlineShapes` dan `Revisions` paragraf itu saja.
- **Registri `Word\Options\VisiFlm`:** Word sendiri menulis nilai ini di setiap sesi. Catatan controller: nilai
  aslinya 3, dan nilainya berganti mengikuti sesi Word. Selisih 0 → 3 yang terlihat di run 1 bukan akibat probe
  ini; pengecekan registri probe harus mengabaikan `VisiFlm`.

## Fallback untuk Tugas 22

Tidak ada fallback yang terpicu di fixture ini. Semuanya tetap dipasang sebagai jaring pengaman.

1. **Konstruksi tidak bisa dipetakan** (teks lebih panjang dari posisinya, atau jenis baru): lewati seluruh
   paragraf (`skip`/`peta`) dan hitung di `skipped`. Probe: 0 kejadian. Penanda tak terlihat (CITATION SDT,
   content control) tidak memicunya, karena dibuang sebagai celah lewat pembelahan dua.
2. **COM per paragraf terlalu lambat** (di Word nyata, Tugas 35 mengukur > 1,2 s untuk 30 ribu kata): baca
   `Content.Text` sekali (8–21 ms) hanya untuk mencari calon temuan. Jalankan segment walk hanya untuk paragraf
   yang punya calon (seperti `EydParagraphAt`). `Content.Text` sendiri tidak boleh dipakai untuk peta (lihat
   pertanyaan 1).
3. **Run tersembunyi atau miring campuran tidak bisa dipecah murah:** tidak terjadi.
   - Tersembunyi: lewat panjang teks, beberapa `Text` per run.
   - Miring: pembelahan dua `Font.Italic`. Fixture B: 4.430 baca font untuk 1.464 paragraf.
   - Bila mahal di dokumen nyata: lewati paragraf dengan run tersembunyi campuran (`tersembunyi`). Untuk miring,
     pakai porsi miring paragraf sebagai jumlah token tidak pasti P2, bukan bendera per token.
4. **Smart tag atau hyperlink merusak peta:** tidak terjadi. Smart tag transparan. Hyperlink adalah field dan
   sudah menjadi placeholder. Bila dokumen nyata menunjukkan sebaliknya, konstruksi itu menjadi placeholder
   U+FFFC seperti field.

## Riwayat run

| Run | Hasil | Perubahan sesudahnya |
|---|---|---|
| 1 | 98/100 rentang; 2 paragraf `peta` (CITATION SDT, ADDIN pertama); ekstraksi 1.493 ms; Find 1,2 s | penanda tak terlihat lewat pembelahan dua menurut panjang teks; `Find` diganti pembelahan dua `Font` |
| 2 | 100/100 rentang, 0 `peta`, ekstraksi 575 ms. Tetapi "hidden end" kehilangan spasi yang terlihat, dan run miring mulai satu spasi terlalu awal: Word mengabaikan spasi saat melaporkan font rentang. (Dua harapan teks lain salah tulis di skrip: hyperlink, komentar.) | cek font per posisi spasi dalam rentang yang seragam |
| 3 | lulus kecuali "hidden mid": spasi tersembunyi dibaca sendiri memberi `False` | teks tersembunyi lewat `IncludeHiddenText = False` dan panjang teks |
| 4 | semua lulus, ekstraksi 444 ms | info kunci diganti nama (`absentPositions`), cek `doc.Saved` |
| 5 | semua lulus, exit 0; CPU 71 % (beban agen lain), ekstraksi 1.026 ms | komentar dan pemotongan baris saja |
| 6 | semua lulus, exit 0; ekstraksi 468 ms | putaran perbaikan 1 (tanpa run Word): `Sources.Add` dicabut, ditambah penjaga `Sources.xml` + `word.lock`, `VisiFlm` diabaikan dalam selisih registri |

Sebelum run 1: satu percobaan berhenti di fixture (`Footnotes.Add` mengabaikan `Text`), dua percobaan berhenti
karena makro tidak terkompilasi (nama `iS`, lalu `mE`; lihat temuan tambahan). `sgN` ditemukan setelah run 2.
Penyebab `peta` pada ADDIN pertama di run 1 tidak diteliti lebih jauh: setelah pembacaan baru, paragraf itu
terpetakan tepat dan rentang setelah field-nya lulus.
