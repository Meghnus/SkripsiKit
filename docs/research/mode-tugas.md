# Research: Indonesian document-format conventions for "Mode Tugas"

Date: 2026-10-23. Scope: defaults and page templates for 3 Tugas document types (makalah; proposal kegiatan/kerja; proposal penelitian outside a thesis), plus a check on proposal skripsi.

How to read this file:
- **Part A** gives the recommended defaults in tables, one table per type.
- **Part B** gives the detail behind each default and the sources, and notes where sources disagree.
- **Part C** lists open questions.

Confidence levels:
- **High**: an official or university pedoman states the rule verbatim.
- **Medium**: 2 or more secondary or university sources agree.
- **Low**: inference or common practice, with no written rule found.

---

## Part A. Recommended defaults

### A1. Makalah / tugas kuliah

| Setting | Recommended default | Confidence |
|---|---|---|
| Paper | A4 | High |
| Margins | top 4, left 4, bottom 3, right 3 cm ("4-4-3-3") | High (3 sources agree) |
| Body font | Times New Roman 12; bab title 12-14 bold caps | High |
| Line spacing | 1.5 | High |
| Paragraph | justified, first-line indent (about 1.27 cm, "ketukan ke-6") | Medium |
| Heading hierarchy | BAB I (centred, caps) > A. > 1. > a. > 1) > a) > (1) > (a) | High |
| Page numbers | cover unnumbered; Kata Pengantar and Daftar Isi in lowercase roman (i, ii), bottom centre; from BAB I arabic (1, 2...), top right, but bottom centre on the first page of each BAB | Medium (one source; a second says top right with page 1 hidden) |
| Caption numbering | sequential: Tabel 1, Gambar 1. Per-chapter (Tabel 2.1) is an option | Low-Medium (sources conflict) |
| Sections | Sampul > Kata Pengantar > Daftar Isi > [Daftar Tabel/Gambar] > BAB I PENDAHULUAN (A. Latar Belakang, B. Rumusan Masalah, C. Tujuan Penulisan, [D. Manfaat Penulisan]) > BAB II PEMBAHASAN (A., B., C. by topic) > BAB III PENUTUP (A. Kesimpulan, B. Saran) > Daftar Pustaka > [Lampiran] | High |
| Each BAB on new page | yes | Medium |
| Citation | campus-dependent (APA common; Chicago/Turabian footnotes at Islamic universities) | Medium |

### A2. Proposal kegiatan / kerja (event, kepanitiaan, sponsorship, usaha, CSR, community, workplace)

| Setting | Recommended default | Confidence |
|---|---|---|
| Paper | A4 portrait | High |
| Margins | top 3, left 3, right 2, bottom 2 cm. Alternative: Word "Normal" 2.54 cm all round | Medium (only 2 explicit sources, and they differ) |
| Body font | Times New Roman 12 (Arial allowed); cover title 14-16 bold | High |
| Line spacing | 1.5, 0 pt before and after | High |
| Heading hierarchy | **I. PENDAHULUAN > A. > 1. > a. > 1) > a)**, with a one-click switch to **BAB I / PENDAHULUAN** (2-line, centred). Sources split; see B2.3 | Medium |
| Chapter page breaks | off by default (proposals are short) | Low |
| Page numbers | cover and Lembar Pengesahan unnumbered; Kata Pengantar i, Daftar Isi ii; arabic from Pendahuluan = 1, bottom right | Medium-High |
| Caption numbering | sequential (Tabel 1). Tables are mostly budget and rundown tables | Low |
| Sections | Sampul > Lembar Pengesahan > [Kata Pengantar] > [Daftar Isi] > I. PENDAHULUAN (Latar Belakang; Dasar/Landasan Kegiatan; Nama dan Tema Kegiatan; Tujuan; Manfaat) > II. RINCIAN/RENCANA KEGIATAN (Bentuk/Jenis Kegiatan; Sasaran/Peserta; Target/Indikator; Waktu dan Tempat; Susunan Acara; Susunan Panitia; Anggaran Dana) > III. PENUTUP (plus narahubung) > LAMPIRAN (Rincian Anggaran, Susunan Acara, Susunan Panitia, poster, CV narasumber, surat-surat) | High (core) / Medium (order) |
| Cover | "PROPOSAL KEGIATAN"; nama kegiatan; tema; logo(s); penyelenggara (ormawa/unit); periode; fakultas/universitas/instansi; kota; tahun; [nomor proposal] | High |

### A3. Proposal penelitian (non-thesis): three presets

The sources differ too much to merge into one preset. Ship 3 presets.

| Setting | **PKM (Belmawa) 2025/2026**: exact rule | **LPPM internal (generic)** | **DPPM/BIMA hibah dosen** |
|---|---|---|---|
| Paper | A4, one column | A4 | A4 (BIMA template) |
| Margins | left 4, right 3, top 3, bottom 3 cm | top 4, left 4, bottom 3, right 3 cm | as the BIMA template ships (measured at about 2.5 cm); do not change |
| Font | Times New Roman 12 (page number also TNR 12 in 2026) | Times New Roman 12; title 14 | as the template ships; TNR 12 is safe |
| Spacing | **1.15**, justified | 1.5 (Ringkasan 1.0) | not specified; word limits govern |
| Headings | **BAB 1. PENDAHULUAN** > **4.1 Anggaran Biaya** > (1., a. for lists) | BAB I > 1.1 > 1.1.1 > 1 > a (max 4 numbered levels) | **A. JUDUL ... G. DAFTAR PUSTAKA** > **D.1., D.2.** |
| Page numbers | Daftar Isi: roman, **bottom right**. From BAB 1 and in lampiran: arabic, **top right**, BAB 1 = page 1 | roman front matter bottom centre; arabic body bottom centre (or top right, with bottom centre on BAB first pages) | none required |
| Captions | sequential (Tabel 1., Gambar 1.); table caption above, figure caption below | per chapter (Tabel 1.1), centred | sequential (Tabel 1.) |
| Page limit | bagian inti (BAB 1 to Daftar Pustaka) **max 10 pages** | typically max 20 pages for penelitian, 10 for PkM (excl. cover, pengesahan, lampiran) | word limits per section |
| Cover / pengesahan | **none in the file** (entered online in SIMBelmawa) | Sampul + Halaman Pengesahan required | none (identity filled in BIMA) |
| Citation | **Harvard** (wrong style = rejected at stage 1) | author-year or numbered, campus-dependent | numbered by order of citation; Vancouver for PkM |

### A4. Proposal skripsi (check)

Confirmed: a proposal skripsi is the thesis front matter plus **BAB I-III in the same campus format** (same margins, fonts, heading scheme and caption scheme). It also adds these parts:
- **Halaman Persetujuan/Pengesahan Pembimbing.** This replaces the examiner Lembar Pengesahan.
- **Jadwal Penelitian**, as a table. It goes at the end of BAB III or as its own section.
- An optional **Rencana Anggaran**.
- Often a **Sistematika Penulisan** subsection.
- Future-tense ("akan") wording. This is universal in practice, but **no written rule was found** (see B4).

---

## Part B. Details and evidence

### B1. Makalah / tugas kuliah

#### B1.1 Structure (verified)

The structure in the brief is confirmed:
- Sampul
- Kata Pengantar
- Daftar Isi
- BAB I Pendahuluan: Latar Belakang, Rumusan Masalah, Tujuan
- BAB II Pembahasan
- BAB III Penutup: Kesimpulan, Saran
- Daftar Pustaka
- Lampiran (optional)

Supporting sources:
- The FAI UMSurabaya guide lists exactly: "1. Halaman Judul 2. Kata Pengantar 3. Daftar Isi 4. Bab I Pendahuluan, meliputi Latar Belakang, Rumusan Masalah, Tujuan Penulisan (2-3 halaman) 5. Bab II Pembahasan (isi), berisi beberapa subbab ... (7-20 halaman) 6. Bab III Penutup, berisi kesimpulan dan saran (1-3 halaman) 7. Daftar Pustaka 8. Lampiran (jika ada)" ([Pedoman Penulisan KTI FAI UMSurabaya 2021](https://pai.fai.um-surabaya.ac.id/assets/files/9d53ed9a-b53d-11f0-bd90-da16932944bc_PEDOMAN%20KARYA%20TULIS%20ILMIAH%202021.pdf), Bab III A).
- A 2025 UIN Malang journal article gives the same order: "halaman judul, kata pengantar, daftar isi, bab 1 pendahuluan, bab 2 pembahasan, bab 3 penutup, daftar Pustaka, lampiran (jika di perlukan)". Its BAB I subsections are a. Latar belakang, b. Rumusan masalah, c. Tujuan penulisan ([Febriany, Maliki Interdisciplinary Journal 3(4), 2025](https://urj.uin-malang.ac.id/index.php/mij/article/download/14011/4505)).
- Deepublish, an Indonesian academic publisher's writing guide, lists the same front matter. It also shows a 5-chapter research-style variant ([Deepublish: Sistematika Makalah](https://penerbitdeepublish.com/panduan-menulis/sistematika-makalah/)).

Mandatory vs optional:

| Part | Status |
|---|---|
| Sampul / Halaman Judul | mandatory |
| Kata Pengantar | conventional; listed by all 3 BAB-style sources |
| Daftar Isi | mandatory |
| Daftar Tabel/Gambar | optional ("jika ada") |
| BAB I: Latar Belakang, Rumusan Masalah, Tujuan | mandatory |
| BAB I: Manfaat Penulisan | optional; the MIJ article mentions manfaat in prose, UMSurabaya does not list it |
| BAB II Pembahasan | mandatory; subsections are free-form by topic |
| BAB III: Kesimpulan | mandatory |
| BAB III: Saran | conventional (both main sources) |
| Daftar Pustaka | mandatory |
| Lampiran | optional |

Variants to support as options:
1. **Journal-article makalah.** There are no chapters: Judul/Penulis, Abstrak and Kata Kunci, then lettered parts A. Pendahuluan, B. Rumusan Permasalahan, C-E Pembahasan, F. Penutup, then Daftar Pustaka.
   - FAI UMSurabaya says course makalah are "diutamakan dalam bentuk jurnal" ([UMSurabaya 2021](https://pai.fai.um-surabaya.ac.id/assets/files/9d53ed9a-b53d-11f0-bd90-da16932944bc_PEDOMAN%20KARYA%20TULIS%20ILMIAH%202021.pdf)).
   - UIN Malang Pascasarjana requires makalah "ditulis dengan format artikel", with 3 elements (pendahuluan, pembahasan, kesimpulan) and 3,000-5,000 words ([Pedoman Penulisan S2 UIN Malang 2025](https://pasca.uin-malang.ac.id/wp-content/uploads/2026/04/PEDOMAN-PENULISAN-S2.pdf)). This variant is more common at postgraduate level.
2. **4-5 chapter makalah.** BAB II becomes Kajian Teori / Landasan Teori, and Pembahasan moves to BAB III. The MIJ article's Daftar Isi example and Deepublish both show it. It is less common for course papers.
3. **Decimal numbering (1.1, 1.1.1)** is used in engineering faculties. **Not found** in any makalah-specific guide, so treat it as low-frequency.

#### B1.2 Heading hierarchy

UMSurabaya gives the full 8-level ladder, quoted verbatim:

```
BAB I / JUDUL BAB  (Roman, caps, centred)
A. Judul Subbab        (left margin)
  1. Judul Pasal
    a. Judul Subpasal
      1) Judul Ayat
        a) Judul Anak Ayat
          (1) Judul Item
            (a) Judul Anak Item
```

UIN Malang S2 gives the same order for 6 levels: Bab I, II > Sub bab A, B > 1, 2 > a, b > 1), 2) > a), b) ([UIN Malang S2](https://pasca.uin-malang.ac.id/wp-content/uploads/2026/04/PEDOMAN-PENULISAN-S2.pdf)).

How common each variant is:
- BAB I > A. > 1. > a. > 1) > a): **dominant** in social science, education and Islamic studies faculties.
- BAB I > 1.1 > 1.1.1: common in science and engineering theses, rare for makalah.
- Journal-style lettered parts: common at UIN/UM postgraduate level.

#### B1.3 Page format

- **Margins 4-4-3-3.** Three sources agree:
  - UMSurabaya: "Tepi atas : 4 cm, Tepi bawah : 3 cm, Tepi kiri : 4 cm, Tepi kanan : 3 cm".
  - UIN Malang S2: "kertas ukuran A4, margin atas 4 cm, bawah 3 cm, kiri 4 cm, kanan 3 cm".
  - Deepublish: "4-4-3-3".
- **Font:** Times New Roman 12, with footnotes at 10 (UIN Malang). Times New Arabic 12 for transliteration, and Traditional Arabic for Arabic script (UMSurabaya 20 pt). This matters for Islamic-studies users.
- **Spacing:** 1.5. UMSurabaya: "Jarak antara dua baris dalam makalah dan jurnal adalah 1,5 spasi. Adapun dalam proposal skripsi dan skripsi dibuat 2 spasi". So makalah spacing is explicitly lighter than thesis spacing. UIN Malang and Deepublish also say 1.5.
- **Page numbers:**
  - UMSurabaya: front matter "angka romawi kecil ... tengah halaman bawah". Body "nomor Arab"; "Nomor halaman ditempatkan di sebelah kanan atas ... kecuali pada judul bab baru, nomor ditulis pada tengah halaman bagian bawah".
  - UIN Malang S2: "Angka halaman di atas kanan (pada halaman pertama, angka halaman tidak ditampilkan)".
  - The two agree on top-right body numbering.
- **Captions (conflict):**
  - UMSurabaya: "Tabel diberi nomor urut dengan angka Arab", which means sequential.
  - UIN Malang S2: "Penomoran tabel atau gambar disesuaikan dengan nomor bab ... Contoh: Tabel atau Gambar 2.1", with the title placed above.
  - Recommendation: sequential by default. A makalah has nearly all figures and tables in BAB II, so per-chapter numbers would almost all start "2.". Keep per-chapter as a switch.
- **Cover contents:**
  - UIN Malang S2: judul; "Makalah ini diajukan untuk memenuhi tugas ....."; logo; nama penulis dan NIM; nama dosen pengampu; program studi; institution; tahun.
  - The MIJ article lists: judul, tujuan penulisan, logo (opsional), nama, NIM, institusi, dosen, kota dan tahun.
  - UMSurabaya also has rules on the physical cover (white, plastic, mika colour per prodi). These are irrelevant for Word.

#### B1.4 Sources (makalah)
1. FAI UMSurabaya, *Pedoman Penulisan Karya Tulis Ilmiah* 2021: https://pai.fai.um-surabaya.ac.id/assets/files/9d53ed9a-b53d-11f0-bd90-da16932944bc_PEDOMAN%20KARYA%20TULIS%20ILMIAH%202021.pdf
2. Pascasarjana UIN Maulana Malik Ibrahim Malang, *Pedoman Penulisan S2* (2025 ed.): https://pasca.uin-malang.ac.id/wp-content/uploads/2026/04/PEDOMAN-PENULISAN-S2.pdf
3. Febriany, F. (2025), "Pengertian, sistematika dan cara membuat makalah", *Maliki Interdisciplinary Journal* 3(4): 483-489: https://urj.uin-malang.ac.id/index.php/mij/article/download/14011/4505
4. Penerbit Deepublish, "Sistematika Makalah": https://penerbitdeepublish.com/panduan-menulis/sistematika-makalah/ (secondary; it mixes a research-paper structure into a makalah list, so use it only for layout corroboration)
5. Not accessible: IAIN Tulungagung *Pedoman Penyusunan Makalah 2019* returned HTTP 403: https://fasih.uinsatu.ac.id/wp-content/uploads/2019/12/Pedoman_Penyusunan_Makalah_2019.pdf

---

### B2. Proposal kegiatan / kerja

#### B2.1 Structure

There is no national standard. Each ormawa, faculty or company sets its own. The core set below is stable across sources:

| Part | Status | Sources |
|---|---|---|
| Sampul | mandatory | all |
| Lembar/Halaman Pengesahan | mandatory for campus/organisation proposals; put directly after the cover. It holds the signature blocks (ketua panitia, ketua ormawa, "Mengetahui" pembina/BEM, "Menyetujui" Wakil Dekan/WR), with nama kegiatan, waktu, tempat and biaya | FF UI, FIB UB, USK |
| Kata Pengantar | optional | USK numbers it "i"; Katadata calls it "Prakata"; FF UI omits it |
| Daftar Isi | optional for short proposals | USK has it as page ii; FF UI omits it |
| Latar Belakang | mandatory | all |
| Dasar / Landasan Kegiatan (proker, SK) | common | FIB UB "Landasan Kegiatan"; Deepublish "Dasar pemikiran" |
| Nama dan Tema Kegiatan | mandatory | FF UI, FIB UB, Deepublish |
| Tujuan | mandatory | all |
| Manfaat | common | FF UI, FIB UB, USK |
| Bentuk/Jenis Kegiatan | common | |
| Sasaran/Peserta | mandatory | |
| Target / Indikator Keberhasilan / Output | common | FF UI; USK, tied to IKU |
| Waktu dan Tempat | mandatory | |
| Susunan Acara / Jadwal | mandatory; often "Terlampir" | |
| Susunan Panitia / Kepanitiaan | mandatory; often "Terlampir" | |
| Anggaran / Rincian Anggaran | mandatory if funds are requested. The body gives only the total; the detail goes to Lampiran (FIB UB, FF UI). USK splits it into Penerimaan and Pengeluaran | |
| Penutup | mandatory; a formal closing paragraph plus narahubung | |
| Lampiran | common | |

Section sources:
- **FF UI 2025 SOP:**
  - Cover > Lembar Pengesahan.
  - "I. PENDAHULUAN": A. Latar Belakang, B. Nama dan Tema Kegiatan, C. Waktu dan Tempat, D. Tujuan, E. Manfaat, F. Bentuk Kegiatan, G. Sasaran, H. Target.
  - "II. RINCIAN KEGIATAN": A. Deskripsi Kegiatan, B. Susunan Acara (Terlampir), C. Susunan Kepanitiaan (Terlampir), D. Anggaran (Terlampir), E. Poster.
  - "III. PENUTUP", with narahubung.
  - Lampiran 1-4.
  - Source: [SOP Proposal Lembaga Mahasiswa FF UI 2025](https://docs.google.com/document/d/1OSHm2R-TaJ3vcioKtjzcRlPvTe5YoT_V/export?format=pdf)
- **FIB UB 2024 template:**
  - Cover > Lembar Pengesahan.
  - "BAB I PENDAHULUAN": A. Latar Belakang Kegiatan, B. Landasan Kegiatan, C. Tema dan Nama Kegiatan, D. Tujuan.
  - "BAB II RENCANA PELAKSANAAN KEGIATAN": A. Target, B. Manfaat, C. Jenis Kegiatan, D. Waktu dan Tempat, E. Jadwal/Susunan Kegiatan, F. Anggaran Dana.
  - "BAB III PELAKSANAAN KEGIATAN": A. Kepanitiaan, B. Sasaran/Peserta.
  - "BAB IV PENUTUP".
  - Source: [Pedoman Penyusunan Proposal LKM FIB UB 2024](https://fib.ub.ac.id/wp-content/uploads/2024/03/PEDOMAN-PENYUSUNAN-PROPOSAL.pdf)
- **USK 2026 ormawa guide:**
  - Halaman Judul > Halaman Pengesahan > Kata Pengantar > Daftar Isi.
  - **Unnumbered** caps headings: LATAR BELAKANG; TUJUAN KEGIATAN; MANFAAT KEGIATAN; TANGGAL DAN TEMPAT KEGIATAN; PESERTA; INDIKATOR DAN OUTPUT KEGIATAN; SUSUNAN ACARA; SUSUNAN PANITIA; ANGGARAN KEGIATAN; ... Lampiran.
  - Source: [Buku Panduan Pengajuan dan Pelaporan Kegiatan Ormawa USK 2026](https://kemahasiswaan.usk.ac.id/wp-content/uploads/2026/07/Buku-Panduan-Pengajuan-dan-Pelaporan-Kegiatan-Ormawa-Universitas-Syiah-Kuala_2026.pdf)
- **Katadata (general guide):**
  - Halaman Cover, then Prakata.
  - "BAB I PENDAHULUAN": A. Profil Penyelenggara, B. Latar Belakang, C. Tujuan.
  - "BAB II RINCIAN ACARA": A. Susunan Panitia, B. Sasaran/Peserta, C. Waktu dan Tempat, D. Anggaran Dana, E. Strategi Pemasaran/Publikasi.
  - "BAB III PENUTUP".
  - Lampiran.
  - Source: [Katadata: Sistematika Proposal Kegiatan](https://katadata.co.id/agung/lifestyle/65165f1e1e473/tujuan-sistematika-dan-cara-membuat-proposal-kegiatan)
- **Deepublish:** an unnumbered 13-item list: Latar belakang, Dasar pemikiran, Nama kegiatan, Tujuan, Target, Manfaat, Jenis kegiatan, Waktu dan tempat, Jadwal, Pelaksanaan dan organisasi kerja, Sasaran, Anggaran dana, Penutup ([Deepublish: Perbedaan Proposal Kegiatan dan Penelitian](https://penerbitdeepublish.com/perbedaan-proposal-kegiatan-dan-proposal-penelitian/)).

#### B2.2 Sub-type section packs (optional blocks added to the core)

- **Sponsorship:** add Profil Penyelenggara (Katadata), Publikasi/Strategi Pemasaran (Katadata), and Bentuk Kerja Sama / Paket Sponsor with benefits and kompensasi. The sponsor package should list promotion and media exposure ([Dealls: contoh proposal sponsor](https://dealls.com/pengembangan-karir/contoh-proposal-sponsor)). Also add a narahubung. The Lembar Pengesahan is often dropped for external sponsors. This is **inference: no source states it**, so mark it optional.
- **Usaha / business plan:** Ringkasan Eksekutif (max 1-2 pages), Profil Usaha, Produk/Layanan, Analisis Pasar, Rencana dan Strategi Pemasaran, Rencana Operasional, Tim Manajemen, Rencana Keuangan, Penutup. Sources: Telkom University entrepreneurship final-report ToC ([Telkom Univ.](https://openlibrary.telkomuniversity.ac.id/pustaka/files/186796/daftarisi/laporan-tugas-akhir-wrap-entrepreneurship-startup-ketringan.pdf)), [Widyatama business-plan template](https://manajemens1.widyatama.ac.id/wp-content/uploads/2019/10/Template-Business-Plan-Paper.pdf), and [Binus Malang](https://binus.ac.id/malang/2023/08/cara-membuat-proposal-business-plan-yang-baik-dijamin-ciamik/).
- **CSR / community program / workplace proposal:** **Not found.** No authoritative Indonesian template turned up in these searches. Use the core kegiatan structure. Rename "Susunan Panitia" to "Tim Pelaksana", and add "Mitra/Penerima Manfaat" and "Rencana Keberlanjutan/Evaluasi". This is inference.

#### B2.3 Heading style: BAB vs "I." vs none

| Style | Example sources | Share in sample |
|---|---|---|
| BAB I / PENDAHULUAN, then A., B. | FIB UB 2024; Katadata | 2 of 5 |
| I. PENDAHULUAN, then A., B. | FF UI 2025 | 1 of 5 |
| Unnumbered caps headings | USK 2026; Deepublish | 2 of 5 |

All numbered variants use **capital letters A., B., C.** at level 2. Below that, the makalah ladder applies (1. > a. > 1) > a)). Recommendation: default to "I." because proposals are short and usually do not start each chapter on a new page. Offer a BAB toggle and a "no numbering" toggle. Confidence is medium; the sample is small and split.

#### B2.4 Page format

- **FF UI 2025:** "Font : Times New Roman 12 pt Justify; Paragraf : 1,5 pt, No before, No after; Margin normal; Paper : A4 portrait". Logo, name, address and contact go in the header. The page number goes in the footer, "di kanan bawah dengan angka dimulai dari bab pendahuluan (halaman 1, dst.)". The Lembar Pengesahan has no footer and must fit on one page (TNR 11 and single spacing are tolerated). Cover type sizes: title 14 pt bold, nama kegiatan and tema 16 pt bold, institution lines 14 pt bold, all centred.
- **USK 2026:** "Ukuran kertas : A4 ... Tipe huruf : Arial atau Times New Roman; Ukuran huruf : 12 (kecuali halaman judul); Spasi : 1,5; Margin : Atas 3 cm, Kiri 3 cm, Kanan 2 cm, Bawah 2 cm". Page numbering: "Lembar pengesahan: tanpa halaman; Kata Pengantar i; Daftar isi ii; ... Pendahuluan 1; Lampiran: melanjutkan halaman terakhir". It also says "Daftar tabel, daftar gambar dan daftar lampiran tidak perlu". Cover: logo, proposal number (e.g. 01/DPM/20XX), title in Arial 14+ bold.
- **FIB UB:** no typography rules. Print on A4, unbound, in a folder.
- **Conflict:** margins differ (Normal 2.54 vs 3/3/2/2), and both differ from the academic 4-4-3-3. No source asks for 4-4-3-3 for kegiatan proposals.

#### B2.5 Sources (proposal kegiatan)
1. BPM FF UI, *SOP Proposal Lembaga Mahasiswa FF UI 2025*: https://docs.google.com/document/d/1OSHm2R-TaJ3vcioKtjzcRlPvTe5YoT_V/export?format=pdf
2. Universitas Syiah Kuala, *Buku Panduan Pengajuan dan Pelaporan Kegiatan Ormawa 2026*: https://kemahasiswaan.usk.ac.id/wp-content/uploads/2026/07/Buku-Panduan-Pengajuan-dan-Pelaporan-Kegiatan-Ormawa-Universitas-Syiah-Kuala_2026.pdf
3. FIB Universitas Brawijaya, *Pedoman Penyusunan Proposal LKM 2024*: https://fib.ub.ac.id/wp-content/uploads/2024/03/PEDOMAN-PENYUSUNAN-PROPOSAL.pdf
4. Katadata (2023), *Tujuan, Sistematika, dan Cara Membuat Proposal Kegiatan*: https://katadata.co.id/agung/lifestyle/65165f1e1e473/tujuan-sistematika-dan-cara-membuat-proposal-kegiatan
5. Penerbit Deepublish, *Perbedaan Proposal Kegiatan dan Proposal Penelitian*: https://penerbitdeepublish.com/perbedaan-proposal-kegiatan-dan-proposal-penelitian/
6. Business plan structure: Telkom University ToC (above); Widyatama template: https://manajemens1.widyatama.ac.id/wp-content/uploads/2019/10/Template-Business-Plan-Paper.pdf

---

### B3. Proposal penelitian outside a thesis

#### B3.1 PKM (Program Kreativitas Mahasiswa, Belmawa / Kemdiktisaintek)

The 2025 *Pedoman Umum PKM* defers format rules to each scheme's book: "format dan sistematika penulisan proposal dapat dilihat di Buku Panduan Pelaksanaan masing-masing bidang PKM". Stage-1 (administrative) review checks "jumlah dan nomor halaman" and "Kesesuaian format proposal dan penulisan dengan Panduan PKM yang berlaku". A failure here can eliminate the proposal ([Pedoman Umum PKM 2025, UNM mirror](https://simpkm.unm.ac.id/Pedoman-Umum-PKM-2025.pdf)).

The 2026 PKM-RE book was checked against the 2025 PKM-RE book. The 2026 book is a Word-generated PDF dated 6 Mar 2026; its text references PKM 2026 dates and themes.

| Item | 2026 PKM-RE (verbatim) | 2025 PKM-RE |
|---|---|---|
| Font | "Tipe huruf menggunakan Times New Roman ukuran 12" | same |
| Page number font | "Nomor halaman menggunakan huruf Times New Roman ukuran 12" | not stated (new in 2026) |
| Spacing / alignment | "jarak baris 1,15 spasi dan perataan teks menggunakan rata kiri dan kanan" | same |
| Layout | "ukuran kertas A4, satu kolom, margin kiri 4 cm, margin kanan, atas, dan bawah masing-masing 3 cm" | same |
| Front numbering | Daftar Isi "huruf romawi: i, ii, iii ... sudut kanan bawah" | same |
| Body numbering | "angka arab: 1, 2, 3 ... sudut kanan atas. Penomoran halaman 1 (satu) dimulai dari Bab 1 Pendahuluan" | same |
| Page limit | "Bagian inti memuat maksimum 10 (sepuluh) halaman" (BAB 1 to Daftar Pustaka) | same |
| Cover / pengesahan | "Tidak ada halaman sampul dan halaman pengesahan pada berkas proposal" (filled in online) | same |
| Title | max 20 words, "huruf kapital", Bahasa Indonesia | same |
| Citation | "Harvard style ... yang tidak mengikuti Harvard Style akan dinyatakan gugur pada seleksi Tahap 1" | same |
| Structure | DAFTAR ISI; DAFTAR GAMBAR (jika ada); DAFTAR TABEL (jika ada); DAFTAR LAMPIRAN; **BAB 1. PENDAHULUAN; BAB 2. TINJAUAN PUSTAKA; BAB 3. METODE PENELITIAN; BAB 4. BIAYA DAN JADWAL KEGIATAN** (4.1 Anggaran Biaya, 4.2 Jadwal Kegiatan, bar chart, 3-4 months); DAFTAR PUSTAKA; LAMPIRAN 1-5 (biodata; justifikasi anggaran; susunan tim; surat pernyataan ketua; similarity check, max 25%) | BAB 3 named "METODE RISET" |

Captions:
- The guide's own tables are numbered sequentially ("Tabel 1.", "Tabel 3. Format Rekapitulasi Rencana Anggaran Biaya").
- The PKM-AI article section in the same book says figure captions go below and table captions above, in "Times New Roman 11 dan ditulis dalam satu spasi". Tables use no vertical or inner lines. **This rule is stated for the article format.** Applying it to proposals is reasonable but inferred.

Heading style:
- Level 1: "BAB 1. PENDAHULUAN". Arabic numeral, period, caps, normally left-aligned and bold in the official template.
- Level 2: decimal "4.1".
- No letter levels are defined. Lists use 1. / a.

Other PKM schemes (PKM-K, PKM-PM, PKM-KC, PKM-RSH, PKM-PI, PKM-VGK) are expected to use the same typography block. This is likely but **unverified**: only the PKM-RE books were read. BAB 2-3 names differ per scheme, e.g. PKM-K "BAB 2. GAMBARAN UMUM RENCANA USAHA" ([Esa Unggul PKM-K material](https://lms-paralel.esaunggul.ac.id/mod/resource/view.php?id=197588)). **I did not verify each 2026 scheme book.**

#### B3.2 Hibah penelitian dosen (DPPM / BIMA)

- The national *Panduan Penelitian dan Pengabdian kepada Masyarakat Tahun 2025* (DPPM, Ditjen Risbang, Kemdiktisaintek) prescribes no typography in the guide itself. It says:
  - "dokumen proposal penelitian harus disusun dalam Bahasa Indonesia sesuai dengan KBBI ... menggunakan aturan sitasi".
  - "Seluruh format proposal masing-masing skema penelitian dapat diunduh pada laman https://bima.kemdiktisaintek.go.id/ atau https://bit.ly/formproposalppm".
  - For pengabdian, the citation style is Vancouver.
  - Source: [Panduan PPM 2025, Itenas mirror](https://lp2m.itenas.ac.id/wp-content/uploads/2025/03/Buku-Panduan-Penelitian-dan-Pengabdian-kepada-Masyarakat-2025_compressed-2.pdf), section 2A.2.
- The BIMA **"Isian Substansi Proposal"** template (Skema Penelitian Dasar) reads: "Pengusul hanya diperkenankan mengisi di tempat yang telah disediakan ... tidak diperkenankan melakukan modifikasi template". Its sections ([BIMA template copy](https://docs.google.com/document/d/1ZdEts0-QPThGi-XTu-Q2osS42ciggRri/export?format=pdf)):
  - A. JUDUL (max 20 kata)
  - B. RINGKASAN (max 300 kata: urgensi, tujuan, metode, luaran)
  - C. KATA KUNCI (5, separated by ";")
  - D. PENDAHULUAN (max 1000 kata), with D.1. LATAR BELAKANG DAN RUMUSAN MASALAH, D.2. PENDEKATAN PEMECAHAN MASALAH, D.3. STATE OF THE ART DAN KEBARUAN, D.4. PETA JALAN PENELITIAN
  - E. METODE (max 1000 kata, with diagram alir)
  - F. JADWAL PENELITIAN (month table)
  - G. DAFTAR PUSTAKA ("sistem nomor sesuai dengan urutan pengutipan")
  - then the RAB table
- **Heading pattern:** A. > D.1.
- **Layout:** measured from the template PDF: A4, text block starting about 2.5 cm from the left and top edges. The fonts in the template are mixed (Calibri/Arial). A university adaptation adds "Times New Roman ukuran 12, spasi 1,5" ([UKDC Template Proposal Penelitian 2025](https://arimbi.ukdc.ac.id/asset/docs/TEMPLATE%20PROPOSAL%20PENELITIAN%202025.pdf)).
- **2026 cycle:** the 2026 national guide has 306 pages. Administrative screening checks "template, sitasi, jumlah kata per bagian" ([Materi Hibah DPPM 2026, UNIMMA](https://muji.blog.unimma.ac.id/wp-content/uploads/sites/2/2025/12/Materi-Hibah-DPPM-2026-_-Majelis-Diktilitbang.pdf)). **I did not obtain the 2026 template text.** Any template changes since 2025 are unverified.
- **Product implication:**
  - The value lies in **word counters per section** and **citation-order numbering**, not page styling.
  - The add-in should not restyle a BIMA template.

#### B3.3 Typical LPPM internal grant

- **FK UII 2025:**
  - Typography: "Proposal penelitian maksimum berjumlah 20 halaman (tidak termasuk halaman sampul, halaman pengesahan, dan lampiran) ... Times New Roman ukuran 12 dengan jarak baris 1,5 spasi kecuali ringkasan satu spasi dan ukuran kertas A4". Margins: "kiri dan atas adalah 4 cm, margin kanan dan bawah adalah 3 cm".
  - Headings: "nomor bab ... angka Romawi (I, II, III) ... subbab ... 1.1, 1.2 ... sub-sub bab 1.1.1 ... (1, 2, 3) ... (a, b, c) ... maksimum 4 level"; bab titles centred caps, subbab bold left.
  - Captions: "Penomoran gambar dan tabel mengikuti nomor bab ... Gambar 1.1"; captions centred.
  - Page numbers: front matter "angka romawi kecil", body arabic, "Nomor halaman diletakkan di bawah tengah".
  - Structure: HALAMAN SAMPUL; HALAMAN PENGESAHAN; DAFTAR ISI; RINGKASAN (max 1 page); BAB I. PENDAHULUAN (1.1 Latar Belakang, 1.2 Rumusan Masalah, 1.3 Tujuan, 1.4 Manfaat, 1.5 Keaslian, 1.6 Luaran); BAB II. TINJAUAN PUSTAKA; BAB III. METODE PENELITIAN; BAB IV. BIAYA DAN JADWAL PENELITIAN; DAFTAR PUSTAKA; LAMPIRAN (personalia, justifikasi anggaran, biodata).
  - PkM proposal maximum: 10 pages.
  - Source: [Panduan PPM FK UII 2025](https://fk.uii.ac.id/wp-content/uploads/Panduan-PPM-2025.pdf)
- **LPPM UAD 2025:**
  - A4; margins top 40 mm, bottom 30, left 40, right 30; Times New Roman. Bab title 14 bold, subjudul 12 bold, table content 11.
  - **Line spacing 2** (exceptions at 1).
  - Front matter: lowercase roman, bottom centre. Body: arabic, top right, except bab first pages at bottom centre.
  - Captions "urut dengan tambahan angka depan sesuai bab", i.e. per chapter. Numbered references.
  - Source: [Panduan Penelitian dan PkM UAD 2025](https://brin.uad.ac.id/wp-content/uploads/Panduan-Penelitian-dan-Pengabdian-kepada-Masyarakat-2025_Rev.pdf)
- **Conflicts:**
  - Spacing: PKM 1.15, UII 1.5, UAD 2.
  - Page-number position: UII bottom centre, UAD top right.
  - Generic LPPM default: choose **1.5**, the modal value across UII, the UKDC template and most campus rules.
  - Agreement: both LPPM guides agree on 4-4-3-3, roman front matter, and per-chapter captions.

#### B3.4 Sources (proposal penelitian)
1. Belmawa, *Panduan PKM-RE 2026*, UMPWR mirror: https://kemahasiswaan.umpwr.ac.id/images/dokumen/bfab4da5bac88c2cbc1c814996233c40.pdf
2. Belmawa, *Panduan PKM-RE 2025*, Undiksha mirror: https://cdn.undiksha.ac.id/wp-content/uploads/2025/08/14125422/Panduan-PKM-RE-Tahun-2025.pdf
3. Belmawa, *Pedoman Umum PKM 2025*, UNM mirror: https://simpkm.unm.ac.id/Pedoman-Umum-PKM-2025.pdf
4. DPPM Kemdiktisaintek, *Panduan Penelitian dan PkM 2025*: https://lp2m.itenas.ac.id/wp-content/uploads/2025/03/Buku-Panduan-Penelitian-dan-Pengabdian-kepada-Masyarakat-2025_compressed-2.pdf
5. BIMA *Isian Substansi Proposal, Skema Penelitian Dasar* (copy): https://docs.google.com/document/d/1ZdEts0-QPThGi-XTu-Q2osS42ciggRri/export?format=pdf
6. FK UII, *Panduan PPM 2025*: https://fk.uii.ac.id/wp-content/uploads/Panduan-PPM-2025.pdf
7. LPPM UAD, *Panduan Penelitian dan PkM 2025 (Rev)*: https://brin.uad.ac.id/wp-content/uploads/Panduan-Penelitian-dan-Pengabdian-kepada-Masyarakat-2025_Rev.pdf
8. UNIMMA, *Materi Hibah DPPM 2026*: https://muji.blog.unimma.ac.id/wp-content/uploads/sites/2/2025/12/Materi-Hibah-DPPM-2026-_-Majelis-Diktilitbang.pdf

---

### B4. Proposal skripsi (confirmation)

**Confirmed: proposal = front matter + BAB I-III of the thesis**, in the same typography.

- **FST UNAIR 2022:**
  - "Naskah proposal ditulis dengan huruf Times New Roman, ukuran 12, dan spasi 1,5", the same as its skripsi.
  - Order: Halaman Judul; "Halaman Pengesahan berisi persetujuan dari Pembimbing 1 dan 2 serta diketahui oleh Ketua Departemen"; Prakata; Daftar Isi/Gambar/Tabel/Singkatan/Lampiran; BAB I PENDAHULUAN (A. Latar Belakang, B. Rumusan Masalah, [Hipotesis], [Batasan], Tujuan, Manfaat); BAB II TINJAUAN PUSTAKA; BAB III METODE PENELITIAN, which ends with "e) Jadwal Penelitian, memuat jadwal penelitian dalam bentuk tabel. f) Anggaran Penelitian (jika ada)"; DAFTAR PUSTAKA; Lampiran.
  - Source: [Panduan Skripsi FST UNAIR 2022](https://fst.unair.ac.id/wp-content/uploads/2024/05/Panduan-Skripsi-FST-UNAIR_2022-REVISI.pdf)
- **UNIRA:**
  - "Bab I Pendahuluan, Bab II Tinjauan Pustaka, Bab III Metode, Daftar Pustaka, Lampiran".
  - Front: Sampul, Judul, **Pengesahan Dosen Pembimbing**, Daftar Isi/Tabel/Gambar/Lampiran.
  - Includes "Pentahapan dan Jadwal Penelitian".
  - Source: [Pedoman Proposal UNIRA](https://api.unira.ac.id/download/f5d7191aaf08774296624cbebe68cf31.pdf)
- **PNL 2025 template:** "HALAMAN PERSETUJUAN"; BAB I-III; "Rencana Jadwal Penelitian" table; and a Sistematika Penulisan that previews BAB IV-V ([Template Proposal PNL 2025](https://p3m.pnl.ac.id/download/TAMPLATE_PROPOSAL_PENELITIAN_SKRIPSI_DAN_TESIS_TAHUN_2025.docx)).
- **Variants:**
  - FAI UMSurabaya uses a **non-chapter** proposal: Halaman Judul, then A. Latar Belakang ... G. Metode Penelitian, H. Sistematika Pembahasan. It also uses **2 spasi** for proposal and skripsi vs 1.5 for makalah (UMSurabaya 2021).
  - Fapet UGM uses unnumbered chapter titles and puts "JADWAL PENELITIAN" as its own chapter after Daftar Pustaka. The max is 10 pages, and the pengesahan is on page 1 ([Fapet UGM](https://fapet.ugm.ac.id/wp-content/uploads/sites/32/2018/03/BUKU-PEDOMAN-PENULISAN-SKRIPSI.pdf)).
- **Future tense:**
  - **Not found as a written rule.** Searched: UNAIR, UNIRA, PNL, UGM Fapet, UGM Gizi, and the web.
  - Every template phrases proposal content prospectively: "sasaran yang akan diperoleh" (UNAIR), "penelitian yang akan dilakukan" (PNL), "hanya akan mengerjakan seperti apa yang tertulis dalam metodenya" (UGM Fapet).
  - Treat it as a strong convention, not a rule. The add-in could offer a "proposal to skripsi" tense reminder, but should not auto-rewrite.

---

## Part C. Risks, unknowns, follow-ups

- **Risk: campus override.** All makalah and kegiatan defaults are "most common", not mandated. Make every value editable, and show "ikuti pedoman kampus/dosen" in the UI.
- **Risk: PKM changes yearly.** The Pedoman Umum 2025 warns that last year's format can fail stage 1. The PKM preset should show its edition year ("Panduan PKM 2026"), and margins, spacing and page numbers must match exactly.
- **Unknown: DPPM 2026 template.** It was not obtained, so any changes since the 2025 BIMA template are unverified. Recheck at https://bima.kemdiktisaintek.go.id/ before shipping a BIMA preset.
- **Unknown: other 2026 PKM schemes.** Only PKM-RE 2026 was read. Typography is expected to be identical but is unverified; the BAB 2-3 titles differ per scheme.
- **Unknown: CSR, community and workplace proposals.** No authoritative Indonesian template was found. The section pack is inferred.
- **Gap: kegiatan margins.** Only 2 explicit rules were found, and they differ (Normal 2.54 vs 3/3/2/2).
- **Follow-up:** caption style for makalah (sequential vs per-chapter) is split 1:1 in the sources. Consider asking users on first run.
