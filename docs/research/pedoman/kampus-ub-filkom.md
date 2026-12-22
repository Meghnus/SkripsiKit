# Panduan Skripsi Filkom UB versi 3.0 (2018) (kampus-ub-filkom)

- Judul: "Panduan Skripsi", Fakultas Ilmu Komputer Universitas Brawijaya, Versi 3.0 (revisi kedua), ditetapkan Dekan 20 Agustus 2018; versi terbaru di situs Filkom.
- URL resmi: https://file-filkom.ub.ac.id/fileupload/assets/upload/filemanager/Skripsi/PanduanSkripsiFilkom-v3.0.pdf
- Lingkup: fakultas Ilmu Komputer (semua prodi S1). Fakultas menyediakan template Word resmi.
- Repositori UB: skripsi Filkom 2024 terbatas, format tidak bisa dicek visual.
- Template resmi: Template-Skripsi-v3.0.docx (file-filkom.ub.ac.id, pendamping panduan v3.0), dibaca dari XML Word 2026-12-22.
- Praktik repositori (diukur 2026-12-22): 2 skripsi Teknik Komputer yang terbuka (2023, 2026) menulis "BAB 1 PENDAHULUAN" satu baris, 16 pt tebal (2/2); Calibri 12, spasi 1, kiri 4 cm, nomor halaman bawah tengah (2/2).
- Nilai yang tidak disebut pedoman diwarisi dari profil Umum (extends umum). Semua kutipan dicek ulang terhadap teks PDF pada halaman yang disebut (2026-12-22).

## Nilai profil

| Kunci | Nilai | Halaman dan kutipan |
|---|---|---|
| page.paper | A4 (warisan Umum, sama) | hlm. 47 (PDF 69): "HVS 70 mg berukuran A4" |
| page.margin | kiri 4; atas, kanan, bawah 3 cm | hlm. 47 (PDF 69): "Margin kiri: 4 cm; Margin atas: 3 cm; Margin kanan: 3 cm; Margin bawah: 3 cm" |
| body.font / size | Calibri 12 | hlm. 47 (PDF 69): "Jenis huruf yang dipakai dalam skripsi adalah Calibri"; "Badan teks berukuran 12 pt" |
| body.lineSpacing | 1 | hlm. 47 (PDF 69): "Jarak standar antar baris dalam badan teks adalah satu spasi." |
| body.firstLineIndent | 0,6 cm | template resmi: gaya Body Text First Indent `firstLine 340` twip (107 paragraf isi); panduan tidak mengaturnya |
| body.spaceAfter | 6 pt | template resmi: gaya Normal `after 120` twip; panduan tidak mengaturnya |
| bibliography.hanging / spaceAfter | 0,9 cm / 6 pt | template resmi: gaya References `hanging 510`, `after 120` twip (38 entri); panduan tidak mengaturnya |
| numbering | BAB 1, subbab 1.2 (preset bab-arab) | hlm. 47 (PDF 69): "misalnya "BAB 1 PENDAHULUAN""; "misalnya "1.2 Rumusan masalah"" |
| numbering.chapterTitleOnNewLine / chapterSuffix | false / "" ("BAB 1 PENDAHULUAN", satu baris, tanpa titik) | hlm. 47 (PDF 69): "Kepala bab terdiri dari kata "BAB" yang diikuti dengan nomor bab dan judul dari bab tersebut, misalnya "BAB 1 PENDAHULUAN""; judul bab pedoman sendiri PDF 24: "BAB 1 PENDAHULUAN" satu baris 16 pt; template resmi: penomoran Heading 1 `lvlText "BAB %1"`, `suff space`, judul di paragraf yang sama |
| headings.1 / 2 / 3 / 4 size | 16 / 14 / 14 / 12 (level 4 = Umum) | hlm. 47 (PDF 69): "Judul bab pada level 1 berukuran 16 pt"; level 2 dan 3 "berukuran 14 pt"; level 4 "berukuran 12 pt" |
| pageNumbers.body | arabic, bawah tengah (juga halaman bab) | hlm. 48 (PDF 70): "Semua nomor halaman diletakkan di tengah bawah." |
| pageNumbers.front | romawi kecil, bawah tengah (warisan Umum, sama) | hlm. 48 (PDF 70): "angka Romawi kecil (i, ii, iii, iv, dan seterusnya)" |
| captions.numbering | perChapter (warisan Umum, sama) | hlm. 49 (PDF 71): "terdiri atas nomor bab dan nomor urut kemunculan tabel itu dalam bab" |
| captions.figurePosition | below (warisan Umum, sama) | hlm. 50 (PDF 72): "nomor urut dan judul gambar diletakkan di bawah gambar" |
| captions.labelBold | true (judul tebal) | hlm. 49 (PDF 71): judul tabel "ditulis tebal (bold)" |

## Ambigu dan pilihan

- Perataan teks, inden paragraf, jarak paragraf, perataan caption, dan inden daftar pustaka tidak diatur di panduan, jadi mengikuti template resmi. Perataan teks dan caption di template sama dengan Umum.
- Judul caption tebal tanpa membedakan label; dipakai labelBold true.
- Template resmi berbeda dari teks pedoman di dua nilai: Heading 3 13 pt (pedoman: 14 pt) dan margin atas 3,5 cm pada seksi pertama (pedoman: 3 cm). Teks pedoman menang; profil tetap 14 pt dan 3 cm.

## Aturan tanpa kunci profil

- Daftar referensi gaya Harvard-Anglia adaptasi (hlm. 46, PDF 68); tidak ada catatan kaki.
- Tabel terpotong diberi "(lanjutan)"; sumber di bawah tabel/gambar (hlm. 50-51, PDF 72-73). Kode program sebaiknya pseudocode.
