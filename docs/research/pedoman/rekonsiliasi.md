# Rekonsiliasi profil format kampus dengan riset pedoman

Tanggal: 2026-10-23. Sumber: `docs/research/pedoman/kampus-*.md` (11 berkas) dibandingkan dengan `profiles/format/kampus-*.json` yang diwarisi dari `umum.json`.

Aturan baca:
- "Nilai profil efektif" = nilai kampus bila ada, jika tidak nilai `umum.json`.
- Hanya butir yang disebut pedoman (aturan tertulis atau "dari contoh") dan setiap ketidakcocokan yang dicantumkan. Butir yang sama persis dengan umum dan tidak disebut pedoman tidak dimuat.
- "TIDAK DISEBUT" dipakai untuk ketidakpastian atau butir ambigu yang sengaja tidak diubah.
- Ketukan: 5 ketukan = 1,0 sampai 1,27 cm; 7 ketukan = 1,25 sampai 1,5 cm. Nilai profil 1,27 dipertahankan bila hanya ketukan yang disebut.
- Rekomendasi UBAH berkeyakinan sedang diberi tanda (sedang) dan alasan; pemilik boleh menolak.
- Pembacaan kode: `lists.levels` dibaca 6 entri; entri yang hilang diisi "1." (`ApplyPoinList`, modStyles.bas). Jadi array pendek tidak aman.

---

## 1. BINUS Akuntansi (`kampus-binus`, Petunjuk Skripsi 2016)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 2,5 / 2,5 / 4 / 2,5 (atas/bawah/kiri/kanan) | kiri 4, lainnya 2,5 | hlm. 5 butir 2: "Margin kiri 4 cm, margin kanan, margin atas dan margin bawah 2,5 cm" | TETAP |
| body.font, size, lineSpacing | TNR, 12, 1,5 | TNR, 12, 1,5 | hlm. 3: "berspasi 1,5 ... Times New Roman 12 point" | TETAP |
| body.align | justify | rata kiri-kanan | hlm. 5 butir 5: "Tepi kanan teks dibuat rata" | TETAP |
| body.firstLineIndent | 1,27 | tidak disebut (contoh Working Paper tanpa inden, bukan skripsi) | hlm. 14 | TIDAK DISEBUT (TETAP) |
| numbering | bab-arab, BAB, arabic, judul baris baru | "BAB n" angka biasa, judul 2 baris, subbab 1.1 / 1.1.1 | hlm. 8: 'ditulis "BAB n" ... angka biasa'; hlm. 26 contoh | TETAP |
| headings.1 | 12, bold, caps, center, pageBreak | 12, kapital bold, tengah, halaman baru | hlm. 5 butir 12; hlm. 8; hlm. 7 | TETAP |
| nonChapterTitle.size | 14 | REFERENSI TNR 14 tebal kapital tengah | hlm. 9 | TETAP |
| headings.2 / 3 case | title / sentence | tebal; rumusan ambigu ("hanya huruf pertama pada kata" vs "hanya yang paling depan"), contoh condong Title Case | hlm. 5 butir 12; hlm. 7; contoh hlm. 26 | TETAP (ambigu, level 3 tidak jelas) |
| pageNumbers.front | lowerRoman, bottomCenter | romawi kecil, bawah tengah | hlm. 6 | TETAP |
| pageNumbers.body | arabic, topRight, chapterFirstPage bottomCenter | ganjil kanan atas, genap kiri atas; halaman judul bab bawah tengah | hlm. 7 | UBAH position ke outside (2026-12-22) |
| page.headerDistance | 1,5 | 1,5 cm dari atas | hlm. 7 | TETAP |
| page.footerDistance | 1,5 | front 2,5 cm dari bawah; halaman judul bab 1,5 cm | hlm. 6 dan hlm. 7 | TETAP (konflik antar bagian; satu nilai global) |
| captions.numbering | perChapter | berurutan "Tabel 1", "Tabel 2" tanpa per bab | hlm. 15 contoh: "Tabel 1 Distribusi Frekuensi Mahasiswa" (dari contoh) | UBAH ke sequential |
| captions.figurePosition | below | gambar di bawah, tabel di atas | hlm. 14: "judul tabel ada di atas dan judul gambar terletak di bawah" | TETAP |
| captions.align / labelBold | center / false | tengah, tidak tebal | hlm. 15 contoh | TETAP |
| bibliography, footnote | 1,0 / hanging 1,27; footnote 10 | gaya APA; spasi dan hanging tidak disebut; tanpa catatan kaki | hlm. 11; contoh hlm. 27 | TIDAK DISEBUT |

Catatan: aturan tertulis tidak menyebut pemisah per bab; penomoran berurutan diambil dari contoh hlm. 15 dan 16 (satu-satunya sumber).

---

## 2. IPB (`kampus-ipb`, Pedoman edisi 4, 2019)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 3 / 3 / 4 / 3 | kiri 4, lainnya 3 | hlm. 138 butir 2 | TETAP |
| body.font, size | TNR, 12 | TNR 12 | hlm. 138 butir 1 | TETAP |
| body.lineSpacing | 1,0 | 1 spasi | hlm. 138 butir 5 | TETAP |
| body.firstLineIndent | 1,0 | 1 cm | hlm. 138 butir 6: "menjorok 1 cm ... rata kanan (justified)" | TETAP |
| body.align | justify | justified | idem | TETAP |
| numbering | ipb, label kosong, roman, 1 baris | Romawi tanpa "BAB", satu baris (contoh "II TINJAUAN PUSTAKA") | hlm. 138 butir 9; contoh hlm. 140 | TETAP |
| headings.1 | size 14, bold, caps, center, pageBreak | 14 pt, kapital, tebal, tengah, halaman baru | hlm. 138 butir 1, 9; hlm. 139 butir 12 | TETAP |
| headings.2 | title, bold | Title Case, tebal | hlm. 138 butir 10 | TETAP |
| headings.3 case | sentence | Title Case, tidak tebal | hlm. 139 butir 11 | UBAH ke title (bold false sudah benar) |
| headings.3 spasi | spaceBefore 12 | "1,5 spasi dengan paragraf di atasnya, 1 spasi di bawahnya" | hlm. 139 butir 11 | TETAP (tafsir pt tidak pasti) |
| page.headerDistance | 1,5 | nomor halaman: batas atas 2 cm | hlm. 138 butir 3 | UBAH ke 2 |
| pageNumbers.front | lowerRoman, bottomCenter | romawi; posisi umum "pojok atas kanan" | hlm. 138 butir 3, hlm. 139 butir 13 | UBAH position ke topRight (sedang: butir 3 bersifat umum, butir 13 hanya menyebut gaya) |
| pageNumbers.body | arabic, topRight, chapterFirstPage topRight | pojok atas kanan, tanpa pengecualian bab (berkas 2019); "kanan atau kiri (mirror)" (berkas 4 September 2020) | hlm. 138 butir 3, hlm. 139 butir 14 | UBAH body dan front ke outside, margin.mirror true (2026-12-22) |
| captions.numbering | perChapter | dua cara dibolehkan: berurutan atau per bab | hlm. 51 a(2) | TETAP |
| captions.figurePosition / align | below / center | gambar di bawah, judul di tengah bidang; tabel di atas | hlm. 50, 56 | TETAP |
| captions.labelBold | false | tidak disebut | - | TIDAK DISEBUT |
| captions.sourceSize / footnote.size | 10 / 10 | catatan kaki tabel "TNR 10 pt atau Arial 9 pt" | hlm. 52 d(7) | TETAP |
| bibliography.hanging | 1,27 | hanging ada, ukuran cm tidak disebut (kira-kira 0,5 sampai 1 cm dari contoh) | hlm. 140 contoh | TIDAK DISEBUT (TETAP) |
| blockQuote | 1,0 / indent 1,27 | ukuran huruf lebih kecil dan ditakikkan; pt, cm, spasi tidak disebut | hlm. 70 | TIDAK DISEBUT |
| lists.levels | 1. a. 1) a) (1) (a) | contoh: a / 1) / a) / (1); titik pada "a" tidak pasti | hlm. 140 contoh | TETAP (tidak cukup pasti) |

---

## 3. ITS (`kampus-its`, Keputusan Rektor 280/2022)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 3 / 2,5 / 3 / 2 | atas 3, bawah 2,5, kiri 3, kanan 2 | hlm. 12 3.2 c | TETAP |
| body.font, size, lineSpacing | TNR, 12, 1,0 | TNR 12, 1 spasi | hlm. 12 3.2 b, d | TETAP |
| body.firstLineIndent, align | 1,27 / justify | tidak disebut | - | TIDAK DISEBUT |
| numbering | desimal, BAB, roman, judul baris baru | bab Romawi, judul baris berikutnya; skema angka tidak eksplisit | hlm. 13 i | TETAP |
| headings.1 | bold, caps, center, pageBreak | kapital, halaman baru, center, tebal | hlm. 13 i | TETAP |
| headings.2 | title, bold, left | huruf pertama tiap kata (kecuali sambung) kapital, tebal, tepi kiri | hlm. 13 i | TETAP |
| headings.3 | sentence, bold, left | anak sub-judul: huruf pertama kapital, tebal, tepi kiri | hlm. 13 i | TETAP |
| headings.4 italic | true | tingkat lebih rendah "ditulis seperti pada anak sub-judul" (tebal, tidak miring) | hlm. 13 i | UBAH italic ke false (sedang) |
| headings.7, 8, 9 bold | false | idem: seperti anak sub-judul (tebal) | hlm. 13 i | UBAH bold ke true (sedang) |
| pageNumbers.front / body | bottomRight (juga halaman pertama bab) | footer sebelah kanan, tanpa pengecualian bab | hlm. 12 3.2 f | TETAP |
| captions.numbering | perChapter | per bab: "Tabel 2.1", "Gambar 2.1" | hlm. 12 3.2 g | TETAP |
| captions.figurePosition | below | tabel di atas, gambar di bawah | hlm. 12 3.2 g | TETAP |
| bibliography.hanging | 1,27 | APA 7 indentasi gantung; ukuran tidak disebut | hlm. 15 butir 3 | TETAP (1,27 standar APA, ukuran tidak disebut) |
| blockQuote, footnote, lists | umum | tidak disebut | - | TIDAK DISEBUT |

---

## 4. UB Fakultas Teknik (`kampus-ub-ft`, Pedoman 2016)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 2,5 / 2,5 / 3 / 2,5, mirror true | mirror: inside 3, outside 2,5, atas dan bawah 2,5 | hlm. PDF 25 (4.1.3) | TETAP |
| body.font, size, lineSpacing | TNR, 12, 1,5 | TNR 12, 1,5 | hlm. PDF 25 (4.1.2, 4.1.5) | TETAP |
| body.firstLineIndent | 0,75 | 7 ketukan = 0,75 cm | hlm. PDF 25 (4.1.4) | TETAP |
| body.spaceBefore / After | 0 | "Jarak antar paragraf satu setengah spasi" (dibaca sebagai spasi baris biasa) | hlm. PDF 25 (4.1.5) | TETAP (ambigu) |
| numbering | desimal, BAB, roman, 2 baris | BAB + Romawi; skema 1.1 dari contoh | contoh Lampiran 8, hlm. PDF 42 | TETAP |
| headings.1 | 12, bold, caps, center, pageBreak, spasi 1,0 | kapital, tebal, tengah atas, halaman baru, 1 spasi | hlm. PDF 25 | TETAP |
| headings.2 | title, bold, left, 1,0 | Title Case, tebal, tepi kiri | hlm. PDF 25 (4.1.4) | TETAP |
| headings.3 | sentence, bold | sub-sub-bab tebal; huruf kalimat dari contoh | contoh hlm. PDF 42 | TETAP |
| captions.numbering | perChapter | per bab, "Tabel 3.1", "Gambar 4.1" | hlm. PDF 31, 32 | TETAP |
| captions.figurePosition | below | gambar di bawah, tabel di atas | hlm. PDF 31, 32 | TETAP |
| captions.align | center | tabel dan gambar "diformat rata kiri (left alignment)" | hlm. PDF 31, 32 | UBAH ke left (sedang: rumusan bisa merujuk objek tabel; contoh Lampiran 17 tidak konsisten) |
| captions.lineSpacing | 1,0 | judul tabel 1 spasi; judul gambar 1 spasi | hlm. PDF 31, 32 | TETAP |
| pageNumbers.front | lowerRoman, bottomCenter | romawi, sisi tengah bawah | hlm. PDF 25 (4.1.6) | TETAP |
| pageNumbers.body | arabic, topRight, chapterFirstPage bottomCenter | sisi luar atas; halaman bab baru tengah bawah | hlm. PDF 25 (4.1.6) | UBAH position ke outside (2026-12-22) |
| bibliography.lineSpacing | 1,0 | 1 spasi | hlm. PDF 27 (4.2.2) | TETAP |
| bibliography.hanging | 0,75 | 7 ketukan = 0,75 cm | hlm. PDF 27 | TETAP |
| bibliography.spaceAfter | 12 | antar pustaka "jarak 1.5 spasi" | hlm. PDF 27 | TETAP (konversi ke pt tidak pasti) |
| footnote, blockQuote | umum | catatan kaki hanya isi; ukuran dan kutipan blok tidak disebut | hlm. PDF 27 | TIDAK DISEBUT |

---

## 5. UGM Fakultas Ilmu Budaya (`kampus-ugm-fib`, 2020)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 4 / 3 / 4 / 3 | atas 4, bawah 3, kiri 4, kanan 3 | hlm. 18 | TETAP |
| body.font, size | TNR, 12 | TNR 12 | hlm. 17 | TETAP |
| body.lineSpacing | 2 | 2 spasi | hlm. 18 | TETAP |
| body.firstLineIndent | 1,27 | ketukan ke-7 (cm tidak disebut) | hlm. 18 | TETAP (7 ketukan 1,25 sampai 1,5) |
| body.align | justify | "dari tepi kiri sampai tepi kanan" (tidak eksplisit) | hlm. 18 | TIDAK DISEBUT |
| numbering | desimal, BAB, roman, 2 baris | BAB Romawi kapital; subbab digital; 2 baris dari contoh | hlm. 20; contoh hlm. 51 | TETAP |
| headings.1 | caps, bold, center, pageBreak | kapital, tengah, 4 cm dari atas; tebal dan halaman baru tidak disebut | hlm. 19 | TETAP |
| headings.2 | title, bold, left | Title Case, tebal, tanpa titik, margin kiri | hlm. 19 | TETAP |
| headings.3 | sentence, bold | KONFLIK: tertulis hlm. 19 run-in ketukan ke-5 + titik, tebal, "dapat berupa kalimat"; hlm. 20 dan contoh hlm. 51: baris sendiri di margin | hlm. 19, 20, 51 | TETAP (run-in tidak bisa diwakili, lihat bagian 3) |
| headings spasi | spaceBefore 12 / 6 | "jarak uraian dan subbab 4 spasi" | hlm. 18 | TETAP (tafsir pt tidak pasti) |
| page.headerDistance / footerDistance | 1,5 / 1,5 | 1,5 cm dari tepi atas atau bawah | hlm. 20 | TETAP |
| pageNumbers.front | lowerRoman, bottomCenter | romawi kecil; posisi tidak disebut | hlm. 19 | TETAP |
| pageNumbers.body | arabic, topRight, chapterFirstPage bottomCenter | kanan atas; halaman judul bab tengah bawah | hlm. 20 | TETAP |
| captions.numbering | sequential | berurutan, bukan per bab (dari contoh "Gambar 2.", "Tabel 3."; tertulis hanya angka Arab) | contoh hlm. 53 | TETAP |
| captions.figurePosition | above | KONFLIK: hlm. 19 dan 20 judul di atas gambar; hlm. 22 "narasi gambar (caption) ... di bawah gambar" | hlm. 19, 20, 22 | TETAP (mayoritas aturan tertulis: atas; konflik dicatat) |
| captions.align | center | tengah | hlm. 19, 22 | TETAP |
| captions.lineSpacing | 1,0 | judul lebih dari 1 baris 1 spasi | hlm. 18 | TETAP |
| blockQuote | 1,0 spasi, indent 1,27 | kutipan 3 baris atau lebih, spasi tunggal, ketukan ke-7 | hlm. 21 | TETAP |
| bibliography.lineSpacing | 1,0 | 1 spasi | hlm. 12 | TETAP |
| bibliography.hanging | 1,27 | 1,27 cm | hlm. 12 | TETAP |
| bibliography.spaceAfter | 12 | antar sumber 1,5 spasi | hlm. 12 | TETAP (pt tidak pasti) |
| lists.levels | 1. a. 1) a) (1) (a) | urutan: angka, huruf, huruf kurung tunggal, huruf kurung ganda; contoh: 1. a. a) (a) | hlm. 19; contoh hlm. 52 | TETAP (array 4 level tidak aman; kode mengisi "1." untuk level 5-6) |

---

## 6. UI (`kampus-ui`, Keputusan Rektor 2017)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 3 / 3 / 3 / 3 | semua 3 | hlm. 6 3.2 a | TETAP |
| body.font, size, lineSpacing, align | TNR, 12, 1,5, justify | TNR 12, 1,5, justify | hlm. 7 3.2 d, e | TETAP |
| body.firstLineIndent | 1,27 | tidak disebut | - | TIDAK DISEBUT |
| numbering | bab-arab, BAB, arabic, 2 baris | "BAB" + angka Arab; contoh "BAB 2" / "TEORI PENUNJANG" | hlm. 11 3.13 c; contoh hlm. 12 | TETAP |
| headings.1 | 12, bold, caps, center, pageBreak, 1,0 | TNR 12 tebal kapital tengah, halaman baru, 1 spasi bila lebih dari satu baris | hlm. 11 3.13 a-c | TETAP |
| headings 2 dan seterusnya | umum | tidak disebut | - | TIDAK DISEBUT |
| page.footerDistance | 1,5 | nomor halaman bawah tengah 2,5 cm dari tepi bawah (bagian awal dan halaman judul bab) | hlm. 7 3.3.1, 3.3.2 d | UBAH ke 2,5 (nomor halaman bawah hanya muncul di dua tempat itu) |
| page.headerDistance | 1,5 | 1,5 cm dari tepi atas | hlm. 7 3.3.2 b | TETAP |
| pageNumbers.front | lowerRoman, bottomCenter | romawi kecil, tengah bawah | hlm. 7 3.3.1 | TETAP |
| pageNumbers.body | arabic, topRight, chapterFirstPage bottomCenter | sudut kanan atas; halaman judul bab tengah bawah | hlm. 7 3.3.2 | TETAP |
| captions.numbering | perChapter | per bab, "tabel 1.1" | hlm. 13 f | TETAP |
| captions.figurePosition | below | tabel judul di atas, gambar di bawah | hlm. 12 | TETAP |
| captions.align | center | rata kiri atau center | hlm. 12 | TETAP |
| captions.sourceSize | 10 | sumber TNR 10 poin tegak | hlm. 12-13 i | TETAP |
| captions.lineSpacing | 1,0 | judul lebih dari satu baris satu spasi | hlm. 12 k | TETAP |
| blockQuote.lineSpacing | 1,5 | tetap 1,5 spasi | hlm. 30 | TETAP |
| blockQuote.leftIndent | 1,27 | 5 ketuk dari margin kiri (APA); MLA 10 ketuk | hlm. 30, 35 | TETAP (5 ketukan 1,0 sampai 1,27) |
| bibliography.lineSpacing | 1,0 | jarak antar baris 1,5 spasi | hlm. 40 f, g | UBAH ke 1,5 |
| bibliography.hanging | 1,27 | 5 ketuk dari margin kiri baris pertama | hlm. 40 f | TETAP (ketukan saja) |
| bibliography.spaceAfter | 12 | tidak disebut; entri sudah 1,5 spasi | hlm. 40 | TETAP (tidak jelas; pemilik boleh menjadikan 0) |
| footnote | umum | tidak disebut | - | TIDAK DISEBUT |

---

## 7. UII PAI (`kampus-uii-pai`, 2017/2018)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 4 / 3 / 4 / 3 | kiri 4, kanan 3, atas 4, bawah 3 | hlm. 9 | TETAP |
| body.font, size | TNR, 12 | TNR 12 | hlm. 9 | TETAP |
| body.lineSpacing | 2 | 2 spasi | hlm. 9 | TETAP |
| body.firstLineIndent | 1,27 | ketukan ke-5 | hlm. 9 | TETAP (5 ketukan 1,0 sampai 1,27) |
| body.align | justify | rata kiri dan kanan | hlm. 9 | TETAP |
| numbering | huruf, BAB, roman, 2 baris | BAB Romawi; A. / 1. / a. dari contoh | hlm. 10 | TETAP |
| headings.1 | 14, bold, caps, center | 14, tebal, kapital, tengah | hlm. 11 | TETAP |
| headings.1 pageBreakBefore | true | "halaman judul bab" margin atas 5 cm menyiratkan halaman sendiri | hlm. 9 | TETAP |
| headings.2 | title, bold, 12 | Title Case, tebal, 12 | hlm. 11 | TETAP |
| headings.3 case | sentence | setiap kata diawali huruf besar untuk subbab dan sub-subbab, tebal | hlm. 11 | UBAH ke title (sedang: butir tanpa pembatas level) |
| headings.2 spasi | spaceBefore 12 | bab ke subbab 4 spasi; subbab ke kalimat 2 spasi | hlm. 11 | TETAP (tafsir pt tidak pasti) |
| pageNumbers.front | lowerRoman, bottomCenter | romawi, tengah bawah | hlm. 9-10 | TETAP |
| pageNumbers.body | arabic, bottomRight, chapterFirstPage none | sudut kanan bawah; halaman judul bab tidak diketik | hlm. 9-10 | TETAP |
| captions.numbering | perChapter | per bab "Tabel 4.1", "Gambar 4.1" | hlm. 14-16 | TETAP |
| captions.figurePosition / align | below / center | gambar di bawah; tengah (simetris) | hlm. 14, 15 | TETAP |
| blockQuote | 1,0 spasi, indent 1,27 | lebih dari 4 baris, 1 spasi, 5 ketukan dari margin kiri | hlm. 12 | TETAP |
| footnote | size 10, spasi 1,0 | TNR 10; satu spasi per catatan | hlm. 9, 22 | TETAP |
| bibliography.lineSpacing | 1,0 | 1 spasi dalam satu sumber | hlm. 33 butir 6 | TETAP |
| bibliography.hanging | 1,27 | KONFLIK: 10 ketukan (pengantar) vs 5 ketukan (butir 7) | hlm. 33 | TETAP (5 ketukan 1,0 sampai 1,27; konflik dicatat) |
| bibliography.spaceAfter | 12 | 2 spasi antar sumber | hlm. 33 | TETAP (pt tidak pasti) |
| lists.levels | 1. a. 1) a) (1) (a) | angka, huruf kecil, 1), a), (1), (a) | hlm. 10 | TETAP |

---

## 8. UIN Sunan Kalijaga PAI (`kampus-uinsuka-pai`, 2025)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 4 / 3 / 4 / 3 | atas dan kiri 4, bawah dan kanan 3 | hlm. 17 butir D | TETAP |
| body.font, size | TNR, 12 | TNR 12 | hlm. 17 | TETAP |
| body.lineSpacing | 2 | spasi ganda | hlm. 17 | TETAP |
| body.firstLineIndent | 1,27 | huruf keenam / 5 ketukan | hlm. 19 | TETAP |
| body.align | justify | rata kanan dan kiri | hlm. 19 | TETAP |
| numbering | huruf, BAB, roman, 2 baris | BAB I; A. / 1. / a. | hlm. 19; contoh hlm. 94 | TETAP |
| headings.1 | 12, bold, caps, center | kapital semua, tengah; tebal dari contoh | hlm. 19; contoh hlm. 94 | TETAP |
| headings.2 bold | true | subjudul tidak tebal dan tidak miring (dari contoh hlm. 19, 94, 95; aturan tertulis tidak menyebut) | contoh hlm. 19, 94, 95 | UBAH ke false (sedang: hanya dari contoh) |
| headings.3 bold, case | true, sentence | subjudul tidak tebal (contoh); Title Case semua subjudul (tertulis) | hlm. 19 (tertulis); contoh hlm. 94-95 | UBAH bold false, case title |
| headings.4 | bold true, italic true, case sentence | contoh Gambar 4 hlm. 19: level a. tidak tebal, tidak miring; Title Case | hlm. 19; contoh | UBAH bold false, italic false, case title |
| headings.5, 6 bold | true | contoh Gambar 4: level 1), a) tidak tebal | contoh hlm. 19 | UBAH bold ke false |
| pageNumbers.body | arabic, bottomRight, chapterFirstPage bottomRight | pojok kanan bawah; halaman awal bab tetap bernomor | hlm. 17, 19 | TETAP |
| pageNumbers.front | lowerRoman, bottomCenter | romawi; posisi tidak disebut | hlm. 15 | TIDAK DISEBUT |
| captions.numbering | perChapter | berurutan (contoh "Tabel 1." sampai "Tabel 19.", "Gambar 1.") | contoh hlm. 106, 107, 80 | UBAH ke sequential |
| captions.figurePosition | below | gambar di bawah, tabel di atas | Lampiran 17, hlm. 106-107 | TETAP |
| captions.align | center | di tengah | hlm. 106-107 | TETAP |
| captions.labelBold | false | tanpa tebal | hlm. 106 | TETAP |
| captions.lineSpacing | 1,0 | tabel 1,0; gambar dan diagram 1,5 | hlm. 106-108 | TETAP (satu nilai global; gambar 1,5 tidak bisa dipisah) |
| table | size 12, spasi 1,0 | TNR 12, spasi 1,0 | hlm. 106 | TETAP |
| blockQuote | 1,0 spasi, indent 1,27 | lebih dari 4 baris, indentasi 7 ketukan, spasi tunggal | hlm. 18 | TETAP (7 ketukan 1,25 sampai 1,5) |
| footnote | size 10, spasi 1,0 | TNR 10, 1 spasi | hlm. 18 | TETAP |
| bibliography | umum | spasi tidak 2; angka tidak disebut | hlm. 17 | TIDAK DISEBUT |
| body.underHeading | headingText | sudah ditangani | - | tidak diusulkan ulang |

---

## 9. UNAIR Fakultas Sains dan Teknologi (`kampus-unair-fst`, 2022)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 2,5 / 2,5 / 3 / 2,5 | kiri 3, lainnya 2,5 | hlm. 10 | TETAP |
| body.font, size, lineSpacing | TNR, 12, 1,5 | TNR 12, 1,5 | hlm. 10 | TETAP |
| body.firstLineIndent | 1,0 | 1 cm | hlm. 10 | TETAP |
| body.align | justify | tidak disebut | - | TIDAK DISEBUT |
| numbering | desimal, BAB, roman, 2 baris | BAB Romawi, judul baris di bawah; 1.1, 1.1.1 | hlm. 12 | TETAP |
| headings.1 | 12, bold, caps | TNR bold kapital 12 | hlm. 12 | TETAP |
| headings.1 spaceAfter; headings.2 spaceBefore | 24 / 12 | bab ke subbab "2 x 1,5 spasi"; antar subjudul "1 x 1,5 spasi" | hlm. 10 | TETAP (tafsir pt tidak pasti) |
| headings.2 | title, bold | Title Case, tebal, 12 | hlm. 12 | TETAP |
| headings.3 | sentence, bold | huruf kapital hanya huruf pertama, tebal, 12 | hlm. 12 | TETAP |
| headings.4 | bold, italic, sentence | pembagian lebih lanjut tanpa nomor "tetap dicetak tebal"; miring tidak disebut | hlm. 12 | TETAP |
| pageNumbers | bottomCenter; body chapterFirstPage none | tengah bawah; halaman judul bab tidak ditampakkan | hlm. 10 | TETAP |
| captions.numbering | perChapter | per bab, contoh "Tabel 1.", "Gambar 5.1." | hlm. 13-15 | TETAP |
| captions.figurePosition | below | gambar di bawah; tabel di atas | hlm. 13, 14 | TETAP |
| captions.align / labelBold | left / true | sejajar tepi kiri tabel; "Tabel" dan nomor tebal | hlm. 13 | TETAP |
| captions.lineSpacing | 1,0 | judul spasi 1 | hlm. 13, 14 | TETAP |
| table.lineSpacing | 1,0 | isi tabel 1,15 spasi | hlm. 13 | UBAH ke 1,15 |
| footnote | umum | "harus dihindari" | hlm. 10 | TIDAK DISEBUT |
| bibliography, blockQuote | umum | spasi, hanging, kutipan blok tidak disebut | hlm. 17-20 | TIDAK DISEBUT |
| lists.levels | umum | huruf kecil atau "-"; urutan simbol tidak disebut | hlm. 12 | TIDAK DISEBUT |

---

## 10. UNDIP FPIK (`kampus-undip-fpik`, edisi 2026; 2021 identik)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 3 / 3 / 4 / 3 | atas 3, bawah 3, kiri 4, kanan 3 | hlm. 15 | TETAP |
| body.font, size, lineSpacing | TNR, 12, 1,5 | TNR 12, 1,5 | hlm. 14, 15 | TETAP |
| body.firstLineIndent | 1,25 | 1,25 cm (1 tab) | hlm. 16 | TETAP |
| body.align | justify | rata kiri-kanan | hlm. 15 | TETAP |
| numbering | bab-arab, BAB, arabic, 2 baris | angka Arab; 2 baris; "BAB" tersirat | hlm. 16 | TETAP |
| headings.1 | caps, bold, lineSpacing 1,0 | kapital, tebal; judul di bawah tulisan bab "jarak 1,5 spasi" | hlm. 16 | UBAH lineSpacing ke 1,5 (sedang: jarak 1,5 spasi antara baris BAB dan judul) |
| headings.2 | title, bold | semua kata kapital kecuali penghubung dan kata depan, tebal | hlm. 16 | TETAP |
| headings.3 | sentence, bold | kata pertama kapital, tebal | hlm. 16 | TETAP |
| page.headerDistance / footerDistance | 1,5 / 1,5 | 1,5 cm dari tepi atas atau bawah | hlm. 18 | TETAP |
| pageNumbers.front | bottomRight | romawi kecil kanan bawah | hlm. 17-18 | TETAP |
| pageNumbers.body | topRight, chapterFirstPage none | kanan atas; halaman pertama bab tidak ditulis | hlm. 18 | TETAP |
| captions.numbering | perChapter | per bab, "Tabel 1.1" | hlm. 18 | TETAP |
| captions.figurePosition | below | gambar di bawah, tabel di atas | hlm. 16-17 | TETAP |
| captions.align / lineSpacing | center / 1,0 | simetris; judul 1 spasi | hlm. 15-17 | TETAP |
| table.lineSpacing | 1,0 | isi tabel 1 spasi | hlm. 15 | TETAP |
| abstract.lineSpacing | 1,0 | abstrak 1 spasi | hlm. 15 | TETAP |
| bibliography.lineSpacing | 1,0 | 1 spasi | hlm. 15 | TETAP |
| bibliography.hanging, footnote, blockQuote, lists | umum | tidak disebut | - | TIDAK DISEBUT |

---

## 11. UPI (`kampus-upi`, Peraturan Rektor 2019)

| key | nilai profil efektif | nilai pedoman | sumber | usulan |
|---|---|---|---|---|
| page.margin | 3 / 3 / 4 / 3 | kiri 4, lainnya 3 | hlm. 36 butir 5 | TETAP |
| body.font, size, lineSpacing | TNR, 12, 1,5 | TNR 12, 1,5 | hlm. 36 butir 2, 3 | TETAP |
| body.firstLineIndent | 1,27 | menjorok, nilai tidak disebut | hlm. 36 butir 4 | TIDAK DISEBUT (TETAP) |
| body.spaceBefore / After | 0 | tidak ada penambahan spasi antarparagraf bila menjorok | hlm. 36 butir 4 | TETAP |
| numbering | desimal, BAB, roman, 2 baris | "BAB I" / "PENDAHULUAN"; 1.1 / 1.1.1 / 1.1.1.1 | contoh hlm. 54 | TETAP |
| headings.1 | caps, bold, center | kapital, tebal, centering | hlm. 53 5.4.1 | TETAP |
| headings.2 | title, bold, left | Title Case, tebal, rata kiri | hlm. 54 | TETAP |
| headings.3 case | sentence | anak subjudul "format yang sama" dengan subjudul (Title Case, tebal) | hlm. 54 | UBAH ke title (sedang: hlm. 54 memuat kalimat ambigu soal daftar isi) |
| headings.4 | bold, italic, sentence | anak dari anak subjudul "format yang sama" | hlm. 54 | UBAH case title, italic false (sedang) |
| pageNumbers.body | arabic, topRight | kanan atas, kecuali bagian awal bab | hlm. 36 butir 6 | TETAP |
| pageNumbers.body.chapterFirstPage | bottomCenter | bukan kanan atas; pengganti tidak disebut | hlm. 36 butir 6 | TETAP |
| captions.numbering | perChapter | per bab, "Tabel 1.5", "Gambar 2.3" | hlm. 20, 21, 55 | TETAP |
| captions.figurePosition | below | tabel di atas; gambar dari contoh di bawah | hlm. 39, 55 | TETAP |
| captions.tableSpaceAfter / figureSpaceAfter | 6 / 12 | "Tidak ada penambahan spasi sebelum dan sesudah gambar atau tabel" | hlm. 36 butir 4 | UBAH ke 0 / 0 (sedang: kalimat dikaitkan dengan paragraf menjorok) |
| captions.align / labelBold | left / true | tidak disebut | - | TIDAK DISEBUT |
| blockQuote | 1,0 spasi, indent 1,27 | 40 kata atau lebih, 1 spasi; baris pertama dan kedua sama dengan inden paragraf | hlm. 56 | TETAP (inden mengikuti inden paragraf yang tidak disebut) |
| bibliography, footnote | umum | spasi, hanging, ukuran tidak disebut | hlm. 55, 60 | TIDAK DISEBUT |

---

## Usulan JSON

Audit 2026-11-29: tiga fragmen di bawah ternyata belum masuk profil dan kini diterapkan: BINUS
`captions.numbering` sequential, UB FT `captions.align` left, IPB `pageNumbers.front.position` topRight (IPB hlm. 138
butir 3 dibaca ulang: "Nomor halaman diketik di pojok atas kanan", tanpa pengecualian bagian awal). Edisi baru:
UPI 2021/2024 (lihat kampus-upi.md); UIN SGD Pascasarjana punya edisi 2023 dan 2024 di pps.uinsgd.ac.id dengan teks
nomor halaman, margin, spasi, dan inden yang sama; kampus lain tidak ditemukan edisi yang lebih baru. Generator nomor
halaman kini mengikuti profil secara bawaan, dan Daftar Pustaka tetap bernomor (posisi isi) pada profil yang halaman
pertama babnya tanpa nomor (UII, UNAIR, UNDIP). UNAIR: "Lampiran tanpa nomor halaman" belum punya kunci profil.

Setiap fragmen digabung (deep merge) ke `kampus-*.json` yang bersangkutan. Hanya kunci yang berubah. Rekomendasi bertanda (sedang) di tabel di atas ikut dimasukkan; hapus baris yang ditolak pemilik.

### kampus-binus
```json
{ "captions": { "numbering": "sequential" } }
```

### kampus-ipb
```json
{
  "page": { "headerDistance": 2 },
  "headings": { "3": { "case": "title" } },
  "pageNumbers": { "front": { "position": "topRight" } }
}
```
Catatan: `headings.3` sudah berisi `"bold": false`; gabungkan ke objek yang ada (`{ "bold": false, "case": "title" }`). Demikian pula `pageNumbers` sudah berisi `body`.

### kampus-its
```json
{
  "headings": {
    "4": { "italic": false },
    "7": { "bold": true },
    "8": { "bold": true },
    "9": { "bold": true }
  }
}
```

### kampus-ub-ft
```json
{ "captions": { "align": "left" } }
```

### kampus-ugm-fib
Tidak ada perubahan.

### kampus-ui
```json
{
  "page": { "footerDistance": 2.5 },
  "bibliography": { "lineSpacing": 1.5 }
}
```

### kampus-uii-pai
```json
{ "headings": { "3": { "case": "title" } } }
```
Catatan: `headings.1` sudah ada di profil (`size` 14); tambahkan kunci `3`.

### kampus-uinsuka-pai
```json
{
  "headings": {
    "2": { "bold": false },
    "3": { "bold": false, "case": "title" },
    "4": { "bold": false, "italic": false, "case": "title" },
    "5": { "bold": false },
    "6": { "bold": false }
  },
  "captions": { "numbering": "sequential" }
}
```

### kampus-unair-fst
```json
{ "table": { "lineSpacing": 1.15 } }
```

### kampus-undip-fpik
```json
{ "headings": { "1": { "lineSpacing": 1.5 } } }
```

### kampus-upi
```json
{
  "headings": {
    "3": { "case": "title" },
    "4": { "case": "title", "italic": false }
  },
  "captions": { "tableSpaceAfter": 0, "figureSpaceAfter": 0 }
}
```
Catatan: `captions` sudah berisi `style`, `align`, `labelBold`; gabungkan.

---

## Tidak bisa diwakili profil

Aturan pedoman yang tidak dapat diekspresikan oleh kunci yang didukung (kunci `umum.json` plus `body.underHeading`):

- **IPB**: sub-subbab (2.1.1) sendiri menjorok sekitar 0,5 cm dari margin; paragraf bertingkat menjorok 0,5 cm per tingkat (hlm. 138 butir 7); judul panjang berpola hanging di bawah huruf pertama teks judul; spasi sub-subbab "1,5 spasi dengan paragraf di atas dan 1 spasi di bawah" (tidak ada konversi pt yang disebut).
- **UGM FIB**: judul sub-subbab run-in pada ketukan ke-5, diikuti titik, kalimat pertama langsung menyatu satu baris (hlm. 19); penomoran huruf setelah 4 digit; jarak uraian ke subbab 4 spasi; penomoran catatan kaki diulang tiap bab (hlm. 23); inden daftar bertahap dalam cm tidak disebut.
- **UB FT**: halaman pertama bab margin atas 4 cm (hlm. PDF 25); judul tabel dan label "Gambar" dicetak miring (italic), tidak ada kunci miring untuk caption; catatan kaki isi saja.
- **BINUS**: bab selalu mulai dari halaman ganjil dengan satu halaman genap kosong jika perlu (hlm. 7); judul bab sekitar 3 cm dari atas; abstrak dan referensi memakai ukuran 14 pt hanya untuk referensi (sudah di `nonChapterTitle`), tidak ada kunci terpisah per judul non-bab.
- **UI**: footer "Universitas Indonesia" Arial 10 tebal rata kanan pada tiap halaman Abstrak sampai Daftar Referensi (hlm. 6 3.2 b); sumber tabel di bawah tabel dan sumber gambar di bawah judul gambar (hanya satu `figurePosition`); jarak judul ke tabel 1,5 spasi vs `tableSpaceAfter` pt.
- **UII PAI**: halaman pertama bab margin atas 5 cm (hlm. 9); judul gambar huruf kapital semua berbentuk piramida terbalik; spasi catatan kaki 2 spasi antar catatan, penomoran catatan kaki berurut seluruh skripsi, baris pertama catatan menjorok 5 ketukan; skripsi satu muka (tidak bolak-balik); "Pertama," miring sebagai level terakhir.
- **UIN Suka PAI**: caption gambar 1,5 spasi sedangkan tabel 1,0 (satu `captions.lineSpacing`); sumber tabel di kiri bawah tabel dan sumber gambar tengah; tidak ada pemisahan pola proposal (spasi 1,5, hlm. 14) dan laporan (2); jumlah halaman dan referensi minimum.
- **UNAIR FST**: judul tabel sejajar tepi kiri tabel dan "Tabel 1." berakhir titik; tabel hanya garis horizontal; sampul 14-18 pt; abstrak maksimal 200 kata.
- **UNDIP FPIK**: spasi 2 spasi setelah paragraf terakhir sebelum subbab (hlm. 16); jarak nomor halaman 2 cm dari kanan; isi tabel garis horizontal atas dan bawah saja.
- **UPI**: kutipan blok inden "sama dengan kalimat pertama paragraf" (mengikuti inden paragraf, bukan nilai tetap; kunci `blockQuote.leftIndent` independen).
- **ITS**: tidak ada hal baru selain penomoran judul tabel dan gambar lewat fitur caption Word.
- **Semua kampus**: batas jumlah kata atau baris untuk kutipan blok (3, 4, 40 kata atau baris) tidak dipakai sebagai kunci; `headings` spasi dalam satuan "N spasi" tidak punya konversi pasti ke pt; `footerDistance` hanya satu nilai global walau aturan membedakan halaman awal bab dan bagian awal (BINUS 2,5 vs 1,5 cm).

## Spasi judul dan jarak judul ke teks (2026-11-28)

Aturan pemilik: bila pedoman tidak mengatur spasi judul atau jarak di sekitarnya, judul mengikuti spasi umum
dokumen (isi 1,5 berarti judul dan jarak judul ke teks juga 1,5). Bila pedoman menyebut angka, angka itu yang
dipakai. Semua pedoman dibaca ulang dari dokumen resmi (5 penelaah, 2026-11-28).

Konversi: "jarak N spasi" = jarak garis dasar baris atas ke garis dasar baris bawah. Kunci profil `gapBefore` /
`gapAfter` (satuan spasi); Word menaruh tambahan spasi baris di bawah teks, jadi ruang tambahan = (N - spasi baris paragraf di atasnya) x 1,15 x ukuran huruf isi,
minimal 0, dibulatkan ke setengah poin (`GapPt`, `src/vba/modStyles.bas`). Kunci pt lama (`spaceBefore` /
`spaceAfter`) tetap menang bila ada. Spasi baris judul (`lineSpacing`) tanpa nilai = spasi isi.

| Profil | Nilai yang diterapkan | Sumber |
| --- | --- | --- |
| Umum, UPI, ITS, UIN Suka PAI, UM Bandung FAI, UIN SGD Pasca, Makalah, Hibah | semua judul ikut spasi isi, tanpa ruang tambahan | tidak disebut (dicek ulang) |
| UI | judul bab 1 spasi; judul non-bab ke isi 4 spasi | "satu spasi ... jika lebih dari satu baris" (hlm. 11); Kata Pengantar "2 x 2 spasi" (hlm. 9) |
| IPB | subbab 2 spasi dari judul bab/paragraf di atas, 1 spasi ke paragraf di bawah; sub-subbab 1,5 / 1, judul 1 spasi; Daftar Isi 2 spasi | hlm. 138-139 butir 10-11; "(spasi 2)" (dari contoh hlm. 128) |
| BINUS | "BAB n" ke judul bab 2 spasi; judul bab ke subbab 2 spasi; subbab ke isi 1 spasi (lebih rapat dari isi 1,5, jadi tetap 1,5) | hlm. 8; hlm. 5 butir 15 |
| UGM FIB | uraian ke subbab 4 spasi | hlm. 18 |
| UII PAI | judul bab ke subbab 4 spasi; subbab ke kalimat 2 spasi | hlm. 11 |
| UNAIR FST | "BAB" ke judul 1 spasi; judul bab ke subbab 2 x 1,5 spasi; antar subjudul 1 x 1,5 spasi | hlm. 10, 12 |
| UNDIP FPIK | "BAB" ke judul 1,5 spasi; paragraf terakhir ke subbab 2 spasi | hlm. 14 (edisi 2021; URL 2026 mati) |
| UB FT | judul bab dan subbab 1 spasi | hlm. 15 |
| PKM, Proposal Kegiatan | ruang 12 pt sebelum/sesudah judul bab dihapus (tidak disebut sumber) | dicek ulang |

Belum terwakili: UI Daftar Isi "3 spasi" (satu kunci untuk semua judul non-bab, dipakai nilai Kata Pengantar);
hibah UAD 1/4/3/2 spasi hanya untuk panduan PkM UAD, bukan sumber hibah lain (tidak diterapkan).

Jarak nomor ke teks judul dan titik di belakang nomor: tidak ada pedoman yang mengatur jaraknya; contoh di
pedoman menulis "1.1 Latar Belakang" (satu jarak, tanpa titik; IPB dan UGM FIB menulis "tanpa titik"). Aturan
negara: EYD V tidak mengatur nomor judul; judul tabel/gambar ditulis tanpa titik setelah angka terakhir.
Tata naskah dinas (Perka ANRI 7/2018, Permen PANRB 21/2021) hanya untuk naskah dinas, tidak mengikat skripsi.
Posisi teks judul SkripsiKit (1,0 / 1,25 / 1,5 cm) mendekati daftar bertingkat judul bawaan Word, jadi tetap.
