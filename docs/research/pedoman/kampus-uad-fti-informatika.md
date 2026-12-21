# Buku Panduan Skripsi Prodi S1 Informatika FTI UAD, versi 2025 (kampus-uad-fti-informatika)

- Judul dokumen: "Buku Panduan Skripsi Program Studi S1 Informatika", Fakultas Teknologi Industri, Universitas Ahmad Dahlan, versi 2025.
- URL resmi: https://tif.uad.ac.id/wp-content/uploads/Buku-Panduan-Skripsi-Versi-2025-v3.pdf
- Lingkup: hanya Prodi S1 Informatika; prodi lain di FTI UAD punya panduan sendiri.
- Catatan halaman: nomor cetak sama dengan nomor halaman PDF.
- Repositori (eprints.uad.ac.id, dua skripsi Informatika 2026): Calibri 11, margin kiri 3 cm, "1.1", judul gambar di bawah gambar; cocok dengan pedoman.
- Template resmi: "Template Laporan Skripsi Laporan 2025 v.3" (https://tif.uad.ac.id/wp-content/uploads/Template-Laporan-Skripsi-Laporan-2025-v.3.docx), dibaca dari XML Word 2026-12-22.
- Praktik repositori (diukur 2026-12-22): 7 skripsi Informatika 2026; inden baris pertama ada pada 6/7 (sekitar 0,6-1,27 cm); A4, Calibri 11 dan judul bab 14 pt pada 7/7.
- Nilai yang tidak disebut pedoman diwarisi dari profil Umum (extends umum).

## Nilai profil

| Kunci | Nilai | Halaman dan kutipan |
|---|---|---|
| page.paper | A4 (warisan Umum, sama) | hlm. 12: "kertas kuarto A4 / 21 cm x 29.7 cm" |
| page.margin | 3 / 3 / 3 / 3 cm | hlm. 12: "format TBLR 4343 dalam arti Top ... : 3 cm Bottom ... : 3 cm Left ... : 3 cm Right ... : 3 cm" |
| body.font / body.size | Calibri 11 | hlm. 13: "format huruf Calibri ukuran 11, untuk seluruh isi laporan" |
| body.lineSpacing | 2 (Bab I-V) | hlm. 12: "BAB I sampai BAB V menggunakan spasi 2" |
| body.spaceAfter | 12 pt | hlm. 17, style Normal: "Spacing: Before 0 pt, After 12 pt, Line Spacing Double; Alignment: Justified" |
| body.firstLineIndent | 0,63 cm | template resmi 2025 v.3: paragraf isi bab memakai style "Skripsi INF Paragraf" dengan `w:firstLine="357"` (357 twip = 0,63 cm); 26 paragraf isi panjang dalam template memakai style ini |
| numbering | BAB + Romawi, subbab 1.1, 1.2.3 (warisan Umum, sama) | hlm. 14: "BAB I, BAB II"; subbab "(contoh : 1.1,1.2,1.3)" |
| headings.1 | 14 pt, tebal, tengah, Capital Each Word (bukan kapital semua) | hlm. 14: "format case ... Capital Each World ..., format font bold dengan ukuran huruf 14 point"; hlm. 17 style Heading 1 "Calibri, 14pt, Bold" |
| headings.2 / headings.3 | Calibri 11, tebal, rata kiri, Title Case | hlm. 17: Heading 2 dan Heading 3 "Font: Calibri, 11pt, Bold"; hlm. 15: "semua kata dimulai dengan huruf besar, kecuali kata sambung" |
| pageNumbers | depan Romawi kecil bawah tengah; isi kanan atas, awal bab bawah tengah, 1,5 cm dari tepi (warisan Umum, sama) | hlm. 12-13: "bottom center untuk setiap awal bab"; "top right / kanan atas untuk halaman lainnya" |
| captions | nomor bab.urut; gambar di bawah, tabel di atas; tengah; 1 spasi (warisan Umum, sama) | hlm. 15-16: "dituliskan dibawah gambar"; "dituliskan di atas tabel"; hlm. 18 style Tabel_judul/Gambar_judul "Before 6 pt, After 6 pt" |
| captions.figureSpaceAfter | 6 pt | hlm. 18: style Gambar_judul "After 6 pt" |
| table.size | 11 | hlm. 18: style Tabel_isi "Font: Calibri, 11pt" |
| blockQuote | 1 spasi, inden kiri 1,25 cm, sebelum 0, sesudah 12 pt | hlm. 18: style Kutipan "Before 0 pt, After 12 pt, Line Spacing Single ... Indentation: Left 1,25 cm" |
| bibliography | 1 spasi, hanging 1,25 cm, sesudah 6 pt | hlm. 18: style Daftar Acuan "After 6 pt, Line Spacing Single ... Hanging 1,25 cm" |
| footnote.size | 10 (warisan Umum, sama) | hlm. 13: "catatan kaki ukuran huruf 10" |
| abstract.lineSpacing | 1 (warisan Umum, sama) | hlm. 24: "jarak antar baris 1 spasi, jenis huruf Calibri dengan ukuran 11" |

## Ambigu dan pilihan

- Margin: teks menulis "TBLR 4343" tetapi rinciannya 3 cm di keempat sisi; dipakai 3 cm (rincian angka) dan cocok dengan skripsi 2026.
- Ukuran subbab: prosa hlm. 14 menyebut 12 pt, tabel style hlm. 17 menyebut Calibri 11 pt. Dipakai tabel style (11 pt) karena mendefinisikan style Word secara lengkap dan sejalan dengan "Calibri ukuran 11 untuk seluruh isi laporan" (hlm. 13). Aturan yang sama dipakai untuk isi tabel (prosa hlm. 16: "1 tingkat lebih kecil"; style: 11 pt) dan spasi daftar pustaka (prosa hlm. 12: 1,15; style: Single).
- Inden baris pertama tidak disebut teks pedoman (tabel style hlm. 17 tidak mencantumkan indentasi untuk Normal). Template resmi 2025 v.3 mengaturnya: style isi bab "Skripsi INF Paragraf" `firstLine` 357 twip = 0,63 cm (docDefaults template 567 twip = 1 cm hanya berlaku untuk paragraf tanpa style isi, mis. halaman pernyataan). Karena pedoman diam, template menentukan: 0,63 cm. Praktik 6/7 skripsi 2026 memakai inden baris pertama (sekitar 0,6-1,27 cm). Sebelumnya profil memakai 0 cm (paragraf blok) hasil tafsiran tabel style.
- Template menulis jarak paragraf isi sebagai "Before 12 pt"; teks pedoman hlm. 17 menulis "After 12 pt". Teks pedoman menang: spaceAfter 12.
- Kutipan versi catatan riset (Before 12 pt) salah; teks hlm. 18 berbunyi "Before 0 pt".

## Aturan tanpa kunci profil

- Spasi 1,15 untuk bagian pra-bab dan lampiran (hlm. 12): profil belum bisa membedakan spasi bagian depan.
- Jarak sebelum/sesudah judul (Heading 1 after 12; Heading 2 before 24 after 6; Heading 3 before 18 after 12, hlm. 17).
- Kode program Courier New 10, 1 spasi, bernomor baris, berlabel "Kode Program m.n" (hlm. 13, 16-18).
- Penomoran sub-subbab memakai contoh bergambar di hlm. 14-15 yang tidak terbaca sebagai teks; tetap desimal.
- Gaya sitasi IEEE (hlm. 19).
