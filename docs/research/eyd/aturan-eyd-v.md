# Katalog Aturan EYD Edisi V untuk Pemeriksa SkripsiKit (draf)

- Tanggal: 2026-10-24
- Sumber kaidah: EYD Edisi V daring, https://ejaan.kemendikdasmen.go.id/ (ditetapkan Keputusan Kepala Badan
  Pengembangan dan Pembinaan Bahasa Nomor 0424/I/BS.00.01/2022, 16 Agustus 2022; mencabut Keputusan
  0321/I/BS.00.00/2021 tentang PUEBI). Halaman dibaca ulang pada 2026-10-24.
- Status: draf riset. Belum ada kode. Daftar kata tidak baku ada di `baku-draft.tsv`.
- Catatan hak cipta: kaidah (aturan, prinsip, metode) diimplementasikan bebas (UU 28/2014 Pasal 41 huruf b).
  Contoh di dokumen ini **ditulis sendiri**; contoh resmi EYD V tidak disalin ke korpus uji. Setiap aturan
  merujuk ke URL bagian EYD V. Rincian di `../2026-10-24-eyd-research.md` §1.

## 0. Cara membaca katalog

Kolom tabel:

| Kolom | Arti |
|---|---|
| ID | Kode aturan tetap (dipakai di data `rules.json`, korpus uji, dan pesan temuan). |
| §EYD | Bagian dan butir EYD V. URL dasar: `https://ejaan.kemendikdasmen.go.id/eyd/` + jalur di §-judul. |
| Kat. | **A** = koreksi aman: boleh ikut tombol "Terapkan semua yang aman" setelah pengguna melihat daftarnya. **B** = saran: diterapkan satu per satu oleh pengguna. **C** = butuh konteks: mati secara bawaan; hanya muncul bila "Saran lanjutan" dinyalakan (atau setelah dinilai modul AI). |
| Pola | Gagasan deteksi untuk pembangun (token, daftar, konteks). Bukan regex final. |
| Kecuali | Pengecualian wajib. Positif palsu lebih buruk daripada luput. |
| Contoh | salah → benar (contoh buatan sendiri). |
| P | Prioritas skripsi: **1** = sering + mudah dideteksi, **2** = sedang, **3** = jarang atau sulit. |

Zona yang **tidak pernah** diperiksa (berlaku untuk semua aturan): Daftar Pustaka — paragraf bergaya
`SK Daftar Pustaka`, dan bagian yang dibuka judul (gaya `SK Judul Non-Bab` dari Ctrl+Shift+1, atau Heading
apa pun) yang teksnya, tanpa peduli huruf besar/kecil dan spasi/tanda baca di ujung, cocok dengan varian: *Daftar
Pustaka, Pustaka, Kepustakaan, Daftar Kepustakaan, Referensi, Daftar Referensi, Rujukan, Daftar Rujukan, Sumber
Rujukan, Bibliografi, Literatur, Daftar Literatur, References, Reference List, Bibliography, Works Cited* (daftar
varian disimpan di data, bisa ditambah) sampai judul `SK Judul Non-Bab` atau Heading 1 berikutnya (mis.
LAMPIRAN); field sitasi (`ADDIN CSL_CITATION`,
`ADDIN ZOTERO_ITEM`, `ADDIN EN.CITE`, `CITATION`, `BIBLIOGRAPHY`), persamaan (OMath), URL, surel, DOI, teks
berbahasa selain Indonesia (dideteksi dari teksnya, bukan tag LanguageID; lihat rancangan §10 butir 6), kode program, teks tersembunyi, aksara
Arab, kode field. Zona dengan aturan terbatas: tabel (AB-01, TT-01, TK-01 mati), keterangan gambar/tabel (aturan
judul), kutipan langsung dan transkrip wawancara (LX-R ragam cakapan dan HK-01 mati).

## 1. Prioritas untuk skripsi (bukti penelitian)

Penelitian kesalahan ejaan pada skripsi mahasiswa Indonesia (studi kasus kecil; dibaca sebagai indikasi):

| Penelitian | Sampel | Temuan utama |
|---|---|---|
| Alifya, Budiawan & Prayogi (2024), *Journal of Education Research* 5(4): 4824–4834, https://jer.or.id/index.php/jer/article/view/1580 | Skripsi PBSI Univ. PGRI Semarang 2022/2023, korpus digital | 2.646 kesalahan; **1.543 (58%) kata depan**; sisanya huruf kapital, gabungan kata, partikel, kata dasar, imbuhan, tanda baca |
| Pendas (2023), skripsi PBSI Univ. Muhadi Setiabudi, https://journal.unpas.ac.id/index.php/pendas/article/view/30834 | Latar belakang skripsi | 272 kesalahan: penggunaan huruf 95, tanda baca 72, penulisan kata 68, salah ketik 36, unsur serapan 1 |
| Hasanah & Utami (2020), dikutip jurnal IKIP Siliwangi, https://journal.ikipsiliwangi.ac.id/parole/article/download/17714/5657 | Abstrak skripsi PGSD | tanda baca 121, huruf kapital 95, kata depan 74, huruf miring 56 |
| Skripsi UNY (eprints.uny.ac.id/19289) dan versi JISIP Mandalika | Skripsi PBSI / Penjas | 247 kesalahan; kata depan di/ke dan huruf kapital termasuk menonjol |
| Atma Jaya, KOLITA (ejournal.atmajaya.ac.id/index.php/kolita/article/download/3784/1712) | Esai mahasiswa | daftar 948 pasangan tidak baku → baku dari 12 daftar daring; kata tidak baku sering muncul |

Simpulan prioritas: (1) kata depan *di/ke* serangkai/terpisah, (2) tanda baca (terutama koma dan spasi),
(3) huruf kapital, (4) kata tidak baku dan peluluhan imbuhan, (5) gabungan kata dan bentuk terikat, (6) partikel
*pun*, (7) huruf miring kata asing. Unsur serapan jarang dihitung terpisah di studi tersebut, tetapi
masuk lewat daftar kata tidak baku.

## 2. Penggunaan Huruf

### 2.1 Huruf Kapital — `penggunaan-huruf/huruf-kapital/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| HK-01 | butir 1 | B | Kalimat baru (setelah `. ` / `? ` / `! ` dan awal paragraf isi) diawali huruf kecil | Setelah singkatan bertitik (dkk., dll., hlm., No., S.Pd.), butir daftar, kutipan, nama yang memang huruf kecil (iPhone), simbol, angka | `...selesai. kemudian data` → `... Kemudian data` | 2 |
| HK-03 | butir 3 | A | Angka + nama orang sebagai satuan berhuruf kapital (Watt, Ampere, Volt, Newton, Joule, Pascal, Hertz, Kelvin) | Simbol satuan (W, A, V) tetap kapital | `daya 450 Watt` → `daya 450 watt` | 3 |
| HK-04 | butir 4 | C | Nama orang dalam nama teori/hukum/rumus ditulis kapital | — | `hukum archimedes` → `hukum Archimedes` | 3 |
| HK-05 | butir 5 | B | *bin, binti, boru, van* di tengah nama ditulis kecil | Di awal nama (Van Basten) | `Ali Bin Umar` → `Ali bin Umar` | 3 |
| HK-07a | butir 7 | B | Nama agama, kitab suci, Tuhan berhuruf kecil (islam, kristen, hindu, buddha, konghucu, alkitab, allah, tuhan) | Bentuk turunan (keislaman, mengislamkan); kata *tuhan* bermakna umum | `nilai-nilai islam` → `nilai-nilai Islam` | 1 |
| HK-07b | butir 7 | A | Kata ganti untuk Tuhan: *-nya* sesudah kata yang merujuk Tuhan ditulis `-Nya` dengan tanda hubung bila sudah kapital tanpa hubung | Hanya pola `kataNya` (huruf kecil + Nya) | `rahmatNya` → `rahmat-Nya` | 2 |
| HK-07c | butir 7 | C | *-nya* yang merujuk Tuhan ditulis kecil | Butuh rujukan | `kepada Allah dan rasulnya` → konteks | 3 |
| HK-07d | butir 7 | B | Singkatan setelah nama Tuhan: `Allah swt.`/`Swt.` → `Allah SWT` | Pedoman PTKI tertentu memakai `swt.`; profil kampus dapat mematikan | `Allah swt.` → `Allah SWT` | 2 |
| HK-08 | butir 8 | C | Gelar kehormatan/keagamaan/akademik di depan nama | — | `haji Agus Salim` → `Haji Agus Salim` | 3 |
| HK-10 | butir 10 | B | Nama jabatan di depan nama orang/instansi/tempat ditulis kapital | Jabatan umum tanpa nama (`seorang presiden`) | `menurut gubernur Jawa Barat` → `menurut Gubernur Jawa Barat` | 2 |
| HK-11 | butir 11 | A | Nama bangsa/suku/bahasa/aksara dari daftar tertutup berhuruf kecil sesudah *bangsa/suku/bahasa/aksara/orang* | — | `bahasa inggris` → `bahasa Inggris` | 1 |
| HK-11b | butir 11 | B | Kata *bahasa* sebelum nama bahasa ditulis kapital di tengah kalimat | Judul, nama mata kuliah/prodi (`Program Studi Bahasa Indonesia`), awal kalimat | `menggunakan Bahasa Indonesia` → `menggunakan bahasa Indonesia` | 1 |
| HK-12 | butir 12 | B | Nama bangsa/bahasa sebagai bentuk dasar kata turunan ditulis kecil | Bentuk dengan unsur kapital + hubung (ke-Indonesia-an tidak dikenal; pakai keindonesiaan) | `pengIndonesiaan` → `pengindonesiaan` | 3 |
| HK-13 | butir 13 | A | Nama hari, bulan, hari raya, tahun hijriah/masehi berhuruf kecil | *minggu* (pekan) → B; *rabu* dalam kata lain | `pada hari senin, 3 maret` → `pada hari Senin, 3 Maret` | 1 |
| HK-14 | butir 14–15 | C | Nama peristiwa sejarah | Pemakaian umum huruf kecil | `perang dunia II` → `Perang Dunia II` | 3 |
| HK-16 | butir 16–17 | B | Unsur geografi (*kota, kabupaten, provinsi, kecamatan, desa, kelurahan, jalan, sungai, gunung, pulau*) + nama diri berhuruf kapital → kapital | Unsur geografi tanpa nama diri (`di kota besar`) | `Kabupaten sleman`, `kabupaten Sleman` → `Kabupaten Sleman` | 2 |
| HK-18 | butir 18–19 | C | Nama geografi sebagai nama jenis (kecil) vs asal (kapital) | — | `jeruk Bali` (jenis) → `jeruk bali` | 3 |
| HK-20 | butir 20 | A | Kata tugas dalam nama dokumen resmi ditulis kecil: `Nomor N Tahun YYYY Tentang` → `tentang` | Kata tugas di posisi pertama | `Undang-Undang Nomor 20 Tahun 2003 Tentang Sistem...` → `... tentang Sistem...` | 1 |
| HK-20b | butir 20 | B | Unsur nama lembaga/dokumen berhuruf kecil (bukan kata tugas) | Butuh daftar nama lembaga | `Kementerian pendidikan` → `Kementerian Pendidikan` | 2 |
| HK-21 | butir 21 | B | Judul (karya, bab/subbab bergaya Title Case menurut profil) : kata tugas di tengah judul harus kecil, kata lain kapital | Profil format bergaya huruf kapital semua atau huruf kalimat; kata tugas di awal | `Pengaruh Media Terhadap Hasil Belajar` → `Pengaruh Media terhadap Hasil Belajar` | 1 |
| HK-22 | butir 22 | B | Singkatan gelar/pangkat huruf kecil (s.pd., m.pd, s.e.) | — | `Budi, s.pd.` → `Budi, S.Pd.` | 2 |
| HK-23a | butir 23 Catatan a | A | Kata *anda* berhuruf kecil | — | `anda dapat` → `Anda dapat` | 2 |
| HK-23b | butir 23 | C | Kata kekerabatan sebagai sapaan/acuan kapital; diikuti posesif kecil | — | `bapak dan ibu saya` (benar) | 3 |

Daftar kata tugas untuk HK-20/HK-21 (data `fungsi.tsv`): di, ke, dari, dan, yang, untuk, pada, dengan, atau,
dalam, terhadap, oleh, bagi, sebagai, tentang, serta, akan, antara, kepada, daripada, hingga, sampai, tanpa, demi,
melalui, menurut, secara, karena, agar, supaya, bahwa. Kata tunjuk *ini* dan *itu* bukan kata tugas dan dikeluarkan dari daftar (keputusan pemilik, Tugas 12).

### 2.2 Huruf Miring — `penggunaan-huruf/huruf-miring/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| HM-01 | butir 1 | C | Judul buku, film, album, siniar, nama media dalam teks dimiringkan | Daftar Pustaka dilewati | `buku Laskar Pelangi` (tegak) → miring | 3 |
| HM-02 | butir 2 | — | Penegasan huruf/kata dengan miring | Tidak diperiksa (pilihan penulis) | — | — |
| HM-03 | butir 3 | B | Kata asing/daerah tidak miring: token tidak ada di leksikon Indonesia tetapi ada di leksikon Inggris (SCOWL) atau daftar istilah asing | Nama diri (Catatan a: nama orang, lembaga, merek tidak dimiringkan), singkatan kapital, kata yang sudah diserap dengan bentuk sama (data, media, status), teks berbahasa Inggris tertandai, sitasi | `metode purposive sampling` (tegak) → *purposive sampling* | 1 |
| HM-03b | butir 3 | B | Nama ilmiah (genus kapital + spesies kecil) tidak miring | Butuh daftar genus atau pola akhiran Latin | `Oreochromis niloticus` tegak → miring | 2 |

### 2.3 Huruf Tebal — `penggunaan-huruf/huruf-tebal/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| HT-01 | butir 1–2 | — | Tebal untuk penegasan bagian yang sudah miring, serta judul bab/subbab | Tidak diperiksa; gaya judul diatur profil format SkripsiKit | — | — |

### 2.4 Huruf vokal, konsonan, gabungan huruf — `penggunaan-huruf/...`

Tidak ada aturan pola tersendiri. Dampaknya masuk lewat leksikon (LX) dan serapan (US): monoftong *eu*,
diftong *ai, au, ei, oi*; gabungan konsonan *kh, ng, ny, sy*. Catatan EYD V di halaman Huruf Tebal menyebut
huruf *dh* (contoh *Ramadhan*) tidak terdapat dalam EYD → aturan US-08.

## 3. Penulisan Kata

### 3.1 Kata Turunan — `penulisan-kata/kata-turunan/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| KT-01 | 1a | B | Awalan *di-* terpisah dari verba: `di` + token yang berupa dasar verba dan `di`+token ada di leksikon | Kata benda tempat/waktu (KD-01 sebaliknya); `di` + kata berawalan per-/peN- yang berupa nomina (di pertunjukan itu) | `data di analisis` → `data dianalisis`; `di kembangkan` → `dikembangkan` | 1 |
| KT-01b | 1a | B | Awalan lain terpisah (`ter`, `ber`, `se`, `ke` + dasar), dan akhiran terpisah (`kan`, `an`, `i` berdiri sendiri) | `se` sebagai singkatan tidak ada | `ter jadi` → `terjadi` | 2 |
| KT-02 | 1b | A | Bentuk terikat terpisah (spasi atau hubung) dari kata dasar huruf kecil. Daftar A (sama dengan `data/eyd/terikat.tsv`): non, pasca, pra, multi, sub, swa, infra, intra, dwi, tri, eka, nir, pramu, ultra | Kata berikut berhuruf kapital (KT-03) atau miring (KT-04); bentuk terikat diikuti *dan/atau* atau kata berkapital (`Usaha Mikro Kecil dan Menengah`, `mikro dan makro`); *antar/ekstra/semi/tuna/purna/poli* → B (data: bentuk kategori B, ditandai hanya bila bentuk serangkainya terkonfirmasi); *pro/anti/super/kontra/tele/trans/ko/bi/de/in* → B karena bisa berdiri sebagai kata (*pro dan kontra*); *mikro*/*makro* → hanya B (korpus UPI: dipakai sebagai kata mandiri), tidak pernah A | `non formal`, `non-formal` → `nonformal`; `sub bab` → `subbab`; `pasca panen` → `pascapanen` | 1 |
| KT-03 | 1c | A | Bentuk terikat + kata berhuruf awal kapital tanpa hubung (`pasca Covid-19`, `nonMuslim`) | Singkatan nama diri di dalam kata (sudah benar bila berhubung) | `pasca Reformasi` → `pasca-Reformasi`; `non ASEAN` → `non-ASEAN` | 2 |
| KT-04 | 1d | B | Bentuk terikat + kata asing miring tanpa hubung | Perlu deteksi miring | `pasca` *`pandemic`* → `pasca-`*`pandemic`* | 3 |
| KT-05 | 1e | A | *Maha* + nama/sifat Tuhan ditulis serangkai: `Yang Mahaesa`, `Maha Kuasa` kecil → `Yang Maha Esa`, `Yang Maha Kuasa` (perubahan dari PUEBI) | Kata umum dengan *maha-* (mahasiswa, mahaguru, mahakarya, mahabesar sebagai sifat bukan Tuhan) → hanya setelah *Yang/Tuhan/Allah* | `Tuhan Yang Mahaesa` → `Tuhan Yang Maha Esa` | 2 |
| KT-06 | 2a | A | Bentuk ulang dengan angka 2 atau tanpa hubung untuk daftar kata ulang umum | `X X` di luar daftar (bisa salah ketik ganda → B, pesan berbeda) | `anak2` → `anak-anak`; `masing masing` → `masing-masing` | 1 |
| KT-06b | 2a | B | Kata sama berulang tanpa hubung di luar daftar (`dan dan`, `yang yang`) | Pengulangan sengaja dalam kutipan | `dan dan` → `dan` | 2 |
| KT-07 | 2b | C | Bentuk ulang gabungan kata hanya unsur pertama | — | `rak buku-rak buku` → `rak-rak buku` | 3 |
| KT-08 | 3a | A | Gabungan kata yang semestinya terpisah ditulis serangkai (daftar `gabungan.tsv`, mis. ibukota, walikota, orangtua, tanggungjawab, kerjasama) | Nama diri/merek yang serangkai | `kerjasama` → `kerja sama` | 1 |
| KT-09 | 3c | A | Gabungan kata + awalan dan akhiran sekaligus ditulis terpisah (`pertanggung jawaban`, `penyalah gunaan`, `di tanda tangani`, `menggaris bawahi`, `diberi tahukan`, `pengambil alihan`) | Hanya dari daftar gabungan yang dikenal | `pertanggung jawaban` → `pertanggungjawaban` | 1 |
| KT-10 | 3d | A | Gabungan kata dengan satu imbuhan saja ditulis serangkai (`bertanggungjawab`, `tanggungjawabnya`, `bekerjasama`) | — | `bertanggungjawab` → `bertanggung jawab` | 1 |
| KT-11 | 3e | A | 30 gabungan serangkai ditulis terpisah (acapkali … syahbandar) | `apa lagi`, `barang kali` → B (bisa frasa sah) | `olah raga` → `olahraga`; `kosa kata` → `kosakata` | 1 |
| KT-12 | 3b | C | Gabungan yang dapat salah baca diberi hubung | — | `buku sejarah baru` (ambigu) | 3 |

### 3.2 Pemenggalan Kata — `penulisan-kata/pemenggalan-kata/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| PK-01 | 1–5 | B | Pemenggalan manual (tanda hubung + ganti baris ketik) di tengah paragraf | Word mengatur pemenggalan otomatis; profil SkripsiKit mematikan hyphenation | `mem-` ¶ `bantu` → gabung | 3 |

### 3.3 Kata Depan — `penulisan-kata/kata-depan/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| KD-01 | kaidah tunggal | A | *di/ke/dari* serangkai dengan kata tempat/arah/tanya dari daftar tertutup: atas, bawah, dalam, luar, antara, samping, depan, belakang, sini, sana, situ, mana, mana-mana, tengah, sekitar, seberang, sebelah, muka, tepi | *keluar* (verba: C), *kemari*, *kepada*, *daripada*, *kedua/ketiga...* (bilangan), *kedalaman*, *diantar* (verba), *dibawa*, *disamping* hanya sebagai kata depan (tidak ada verba *disamping*) | `dimana` → `di mana`; `diantara` → `di antara`; `kedepan` → `ke depan`; dengan *-nya* (NB-08, panel 3): `diantaranya` → `di antaranya`, `dibawahnya` → `di bawahnya`, `kedepannya` → `ke depannya` (bukan `diantarnya`, `dibawanya`: verba + *-nya*) | 1 |
| KD-02 | kaidah tunggal | B | *di/ke* serangkai dengan nomina tempat/waktu terbuka: `di`+X tidak ada di leksikon sebagai verba pasif, sedangkan X nomina | Bentuk pasif sah (*dikantongi*, *dirumahkan*) | `dirumah` → `di rumah`; `dikampus` → `di kampus` | 1 |
| KD-03 | kaidah tunggal | C | *keluar* (verba) vs *ke luar* (arah) | — | `pergi keluar kota` → `ke luar kota` | 2 |

### 3.4 Partikel — `penulisan-kata/partikel/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| PR-01 | butir 1 | A | `lah`, `kah`, `tah` berdiri sendiri setelah kata | — | `apa kah` → `apakah` | 2 |
| PR-02 | butir 2–3 | A | *pun* serangkai dengan kata ganti/tanya/tunjuk dari daftar tertutup (apa, siapa, mana, kapan, berapa, satu, itu, ini, dia, ia, mereka, kami, kita, aku, saya, kamu, Anda, beliau, sedikit) | 14 konjungsi serangkai: adapun, andaipun, ataupun, bagaimanapun, biarpun, jikapun, kalaupun, kendatipun, maupun, meskipun, sekalipun, sementangpun, sungguhpun, walaupun; kata yang memang berakhir *-pun* (rumpun, ampun, himpun, tampun) | `apapun` → `apa pun`; `siapapun` → `siapa pun`; `di manapun` → `di mana pun` | 1 |
| PR-02b | butir 3 | C | *sekalipun* (konjungsi) vs *sekali pun* (satu kali pun) | — | `belum sekalipun datang` → `sekali pun` | 3 |
| PR-03 | butir 4 | A | `satu persatu` → `satu per satu` | *per-* pecahan (*seperempat*) | `satu persatu` → `satu per satu` | 2 |
| PR-03b | butir 4 | B | *per* bermakna 'tiap/mulai/demi' serangkai (`perorang`, `perhari`, `pertanggal`) | Kata sah berawalan *per-* (*perorangan*, *perhatian*) → hanya dari daftar | `Rp50.000 perhari` → `per hari` | 2 |

### 3.5 Singkatan dan Akronim — `penulisan-kata/singkatan-dan-akronim/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| SA-01 | butir 1 | B | Gelar/sapaan disingkat tanpa titik sebelum nama (`Dr`, `Prof`, `Ir`, `dr`, `Sdr`, `H`) | `dr` dalam satuan? (tidak ada); akhir kalimat | `Prof Hasan` → `Prof. Hasan` | 2 |
| SA-01b | butir 1 | A | Gelar akademik dari daftar tertutup tanpa titik akhir (`S.Pd`, `M.Pd`, `S.Kom`, `M.Si`, `S.E`, `S.H`, `M.H`, `Ph.D`) | Diikuti titik akhir kalimat (jangan jadi dua titik) | `Rina, S.Pd` → `Rina, S.Pd.` | 2 |
| SA-03 | butir 3 | B | Singkatan huruf awal kapital ditulis dengan titik (`P.B.B.`, `K.T.P.`) | Inisial nama orang bertitik (A.H. Nasution) sah | `K.T.P.` → `KTP` | 3 |
| SA-04a | butir 4a | A | dkk, dll, dsb, dst, hlm, sda, ttd, ybs, yth tanpa titik | Bagian dari URL/kode; huruf kapital semua (DLL file) | `buku, majalah, dll` → `dll.`; `Wijaya dkk (2020)` → `dkk.` | 1 |
| SA-04b | butir 4b | A | `s/d`, `a/n`, `d/a`, `u/p`, `u/b`, `s.d` (tanpa titik akhir) → `s.d.`, `a.n.`, `d.a.`, `u.p.`, `u.b.` | — | `Senin s/d Jumat` → `Senin s.d. Jumat` | 1 |
| SA-04c | butir 4c | B | Singkatan alamat tanpa titik (`Jl`, `Gg`, `No`, `Kav`, `Km`, `Lt`, `Gd`) sebelum nama/angka | `km` satuan (huruf kecil, SA-05) | `Jl Merdeka No 5` → `Jl. Merdeka No. 5` | 2 |
| SA-05 | butir 5 | A | `Rp.` → `Rp` | — | `Rp. 5.000` → `Rp5.000` (lihat AB-06) | 1 |
| SA-05b | butir 5 | B | Satuan dengan titik (`kg.`, `cm.`, `km.`, `ml.`) diikuti huruf kecil/angka | Titik akhir kalimat | `5 kg. beras` → `5 kg beras` | 2 |
| SA-06 | butir 6–7 | B | Akronim nama diri ditulis kapital semua (`BAPPENAS`) atau akronim umum berhuruf awal kapital di tengah kalimat (`Puskesmas`) | Nama resmi yang memang kapital (merek), awal kalimat, `Puskesmas Sukamaju` (nama diri) | `pemilu` (benar); `PEMILU` → `pemilu` | 3 |
| SA-07 | butir 4a (singkatan) + gaya sitasi | B | Sitasi halaman (NB-11, panel 3): `hlm.20` tanpa spasi → `hlm. 20`; `hal.` + angka → `hlm.` (hanya bila langsung diikuti angka). Tanpa autofix | `hal` tanpa angka (kata *hal*, `hal ini`); `hlm` tanpa titik tetap SA-04a | `(2011, hlm.20)` → `(2011, hlm. 20)`; `(2011, hal. 20)` → `hlm. 20` | 1 |
| SA-08 | Latin *et alii* + gaya sitasi | B | `et.al.`, `et. al`, `et al` tanpa titik → `et al.` (NB-10, panel 3). Tanpa autofix, miring tidak diubah | `et al.` sudah benar (33 kejadian di korpus); bukan di zona Daftar Pustaka | `(Pengarang et.al. 2020)` → `(Pengarang et al. 2020)` | 1 |

### 3.6 Angka dan Bilangan — `penulisan-kata/angka-dan-bilangan/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| AB-01 | butir 2 | B | Bilangan yang dapat ditulis **satu kata** (1–9, 10 *sepuluh*, 11 *sebelas*, 100 *seratus*, 1000 *seribu*) ditulis angka sebelum kata benda hitungan. (EYD V: *satu kata*; PUEBI dahulu *satu atau dua kata*) | Satuan ukur/nilai (AB-02), deret/rincian beberapa bilangan dalam satu kalimat, tabel, statistik, nomor (bab, halaman, butir), tanggal, persentase | `terdapat 3 kelas` → `terdapat tiga kelas`; `15 responden` benar | 1 |
| AB-02 | butir 3 | — | Angka untuk ukuran dan nilai | Pengecualian AB-01 | `5 kilogram`, `7 persen` | — |
| AB-03 | butir 3 | A | Spasi antara angka dan `%` | — | `sebesar 25 %` → `25%` | 1 |
| AB-04 | butir 4 | B | Kalimat diawali angka: sarankan *Sebanyak/Sejumlah/Sebesar* atau susun ulang; bila satu kata → tulis huruf | Butir daftar bernomor, judul, tabel | `25 siswa menjawab...` → `Sebanyak 25 siswa menjawab...` | 1 |
| AB-06 | butir 3, contoh | B | Rupiah: spasi setelah `Rp`, akhiran `,-` | Pedoman kampus/instansi berbeda → profil dapat mematikan | `Rp 5.000,-` → `Rp5.000,00` atau `Rp5.000` | 1 |
| AB-07 | butir 9 | A | Bilangan tingkat: `ke 2`, `ke2` → `ke-2`; `ke-dua` → `kedua` | `ke` + kata lain | `tahap ke 2` → `tahap ke-2` | 1 |
| AB-07b | butir 9 | B | `ke` + angka Romawi (`abad ke-VII`) → `abad VII` atau `abad ke-7` | Nama resmi | `abad ke-XX` → `abad XX` | 3 |
| AB-08 | butir 10 | A | Angka + *-an* tanpa hubung | — | `tahun 1990an` → `tahun 1990-an` | 1 |
| AB-09 | Titik butir 8 | B | Pemisah ribuan pada jumlah: koma Inggris atau tanpa pemisah (≥ 5 digit) | Tahun, halaman, nomor rekening/NIP/telepon/kode (Titik butir 9), tabel | `13000 pulau` → `13.000 pulau`; `1,500,000` → `1.500.000` | 2 |
| AB-10 | Titik butir 9 | A | Titik pada tahun/halaman: `tahun 2.020`, `halaman 1.250` | — | `tahun 2.019` → `tahun 2019` | 2 |
| AB-11 | Koma butir 12 | B | Desimal dengan titik dalam teks bahasa Indonesia | Tabel/keluaran statistik, kode, versi perangkat lunak (1.2.3), nomor subbab | `nilai rata-rata 3.45` → `3,45` | 1 |

### 3.7 Kata Ganti — `penulisan-kata/kata-ganti/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| KG-01 | butir 1 | A | `nya`, `ku`, `mu` berdiri sendiri setelah kata | — | `buku nya` → `bukunya` | 2 |
| KG-02 | butir 1–2 | C | *ku-/kau-* sebagai bentuk terikat vs *kau* bebas | — | `ku baca` → `kubaca` | 3 |
| KG-03 | Hubung butir 5 | A | Singkatan kapital + *-mu/-ku/-nya* tanpa hubung | — | `KTPnya` → `KTP-nya` | 3 |

### 3.8 Kata Sandang — `penulisan-kata/kata-sandang/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| KS-01 | butir 1 | B | *si/sang* serangkai dengan kata berikut | Kata sah berawalan si/sang (*sipil*, *sangat*, *sangkar*) → hanya dari daftar | `sipengirim` → `si pengirim` | 3 |
| KS-02 | butir 2 | B | *sang* sebagai unsur nama Tuhan kapital | — | `sang Pencipta` → `Sang Pencipta` | 3 |

## 4. Penggunaan Tanda Baca

### 4.1 Tanda Titik — `penggunaan-tanda-baca/tanda-titik/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TT-01 | butir 1 | B | Paragraf isi (bukan judul, keterangan, butir daftar, sel tabel, persamaan) berakhir tanpa tanda baca akhir | Paragraf diakhiri titik dua sebelum daftar | `...sangat penting` ¶ → `...sangat penting.` | 2 |
| TT-03 | butir 3, 5 | A | Titik setelah angka/huruf yang sudah berkurung (`1).`, `a).`, `(1).`) | — | `1). Persiapan` → `1) Persiapan` | 2 |
| TT-06 | butir 6 | A | Titik setelah nomor terakhir pada label tabel/bagan/grafik/gambar | Nomor dihasilkan field SkripsiKit (tidak berisi titik); ketikan pengguna | `Tabel 4.1. Data Responden` → `Tabel 4.1 Data Responden` | 1 |
| TT-10 | butir 10 | A | Titik di akhir judul/subjudul/keterangan gambar/tabel | Judul berakhir singkatan bertitik (dkk., dll.); tanda tanya/seru sah | `1.1 Latar Belakang.` → `1.1 Latar Belakang` | 1 |
| TT-11 | butir 11 | B | Titik di akhir alamat penerima surat atau tanggal surat (Mode Tugas: proposal kegiatan) | — | `Bandung, 12 Mei 2026.` → tanpa titik | 3 |
| TT-12 | turunan butir 1 | A | Dua titik berurutan (bukan elipsis) atau titik ganda setelah singkatan di akhir kalimat | Elipsis `...` / `....` | `dll..` → `dll.`; `hasil..` → `hasil.` | 2 |

### 4.2 Tanda Koma — `penggunaan-tanda-baca/tanda-koma/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TK-01 | butir 1 | B | Rincian ≥ 3 unsur tanpa koma sebelum *dan/atau/serta* terakhir (`A, B dan C`) | Rincian dua unsur; nama resmi lembaga yang memang tanpa koma; tabel | `observasi, wawancara dan dokumentasi` → `observasi, wawancara, dan dokumentasi` | 1 |
| TK-02 | butir 2 | A | Tanpa koma sebelum *tetapi/melainkan/sedangkan* di tengah kalimat | *akan tetapi*; awal kalimat (lihat TK-02b) | `sudah diuji tetapi belum` → `sudah diuji, tetapi belum` | 1 |
| TK-02b | butir 2, 5 | B | *Tetapi/Sedangkan/Melainkan* di awal kalimat (konjungsi intrakalimat) | — | `Tetapi, hasilnya...` → `Akan tetapi, hasilnya...` / `Namun, hasilnya...` | 1 |
| TK-03 | butir 3 | B | Anak kalimat di depan (kalimat diawali *jika, kalau, apabila, bila, karena, agar, supaya, meskipun, walaupun, ketika, setelah, sebelum, sejak, seandainya*) tanpa koma | Kalimat sangat pendek; letak koma butuh analisis → saran tanpa autofix | `Jika data normal maka...` → `Jika data normal, ...` | 1 |
| TK-04 | butir 4 | B | Induk kalimat di depan, koma sebelum `, karena` (juga `, agar`, `, supaya`, `, jika`, `, kalau`, `, apabila`, `, bahwa`; putusan panel 3 hanya mengubah *karena* dan *sehingga*) | Koma penutup keterangan sisipan/aposisi (`..., misalnya, karena...`); sisipan atau keterangan di antara induk dan *karena* (putusan panel 3) | `nilai meningkat, karena dapat` → `nilai meningkat karena dapat` | 1 |
| TK-04b | butir 4 | C | `, sehingga` setelah induk kalimat (turun dari B oleh panel 3: sering dipakai penulis dan tidak ada bukti salah; mati bawaan) | Sama dengan TK-04 | `nilai meningkat, sehingga dapat` → `nilai meningkat sehingga dapat` | 3 |
| TK-05 | butir 5 | A | Ungkapan penghubung antarkalimat di awal kalimat tanpa koma: *Oleh karena itu, Oleh sebab itu, Dengan demikian, Sehubungan dengan itu, Meskipun demikian, Walaupun demikian, Akan tetapi, Namun, Selain itu, Dengan kata lain, Di samping itu* | *Jadi*, *Kemudian*, *Selanjutnya* → B (bisa verba/keterangan: `Jadi guru adalah...`) | `Oleh karena itu peneliti` → `Oleh karena itu, peneliti` | 1 |
| TK-05b | butir 5 | B | Ungkapan antarkalimat dipakai di tengah kalimat setelah koma (`, oleh karena itu`, `, namun`, `, dengan demikian`) | — | `..., namun hasilnya` → `..., tetapi hasilnya` atau pisah kalimat | 1 |
| TK-06 | butir 6 | C | Koma setelah seruan dan sapaan | Jarang di skripsi | `Wah bagus` → `Wah, bagus` | 3 |
| TK-07 | butir 7–8 | B | Koma pemisah petikan langsung; tanpa koma bila petikan diakhiri `?` atau `!` | — | `"Belum?", tanyanya` → `"Belum?" tanyanya` | 3 |
| TK-09 | butir 9 | B | Tempat dan tanggal tanpa koma (lembar pengesahan, surat) | — | `Bandung 12 Mei 2026` → `Bandung, 12 Mei 2026` | 2 |
| TK-10 | butir 10 | B | Salam pembuka/penutup surat, jabatan penanda tangan tanpa koma (Mode Tugas) | — | `Hormat kami` → `Hormat kami,` | 3 |
| TK-11 | butir 11 + Catatan | B | Nama orang + gelar akademik dari daftar tanpa koma | Catatan a: bisa nama diri (M.A. = Mas Agung) → selalu saran | `Siti Aminah S.Pd.` → `Siti Aminah, S.Pd.` | 2 |
| TK-12 | butir 12 | → AB-11 | Desimal dan rupiah-sen memakai koma | — | — | — |
| TK-13 | butir 13 | C | Keterangan tambahan/aposisi diapit koma | — | — | 3 |
| TK-14 | butir 14 | — | Koma setelah keterangan di awal kalimat **opsional** → jangan pernah ditandai | — | — | — |

### 4.3 Tanda Titik Koma — `penggunaan-tanda-baca/tanda-titik-koma/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TTK-01 | butir 2–3 | C | Rincian berupa frasa verba/berkoma memakai titik koma; unsur sebelum terakhir `; dan` | Gaya pedoman kampus berbeda | — | 3 |
| TTK-02 | butir 4 | B | Pemisah sumber dalam sitasi ketikan (`(A, 2020, B, 2021)`) | Field sitasi dilewati | `(Sari, 2020, Putra, 2021)` → `(Sari, 2020; Putra, 2021)` | 2 |

### 4.4 Tanda Titik Dua — `penggunaan-tanda-baca/tanda-titik-dua/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TD-01 | butir 2 | B | Titik dua setelah kata yang menuntut pelengkap: *meliputi, yaitu, yakni, ialah, adalah, terdiri atas/dari, antara lain, berupa, mencakup, seperti* | *sebagai berikut:* dan pernyataan lengkap (butir 1) sah | `meliputi: a. persiapan` → `meliputi a. persiapan` | 1 |
| TD-02 | butir 7 | B | Spasi di sekitar titik dua perbandingan | — | `skala 1 : 100` → `1:100` | 3 |
| TD-03 | butir 5 | B | Spasi sebelum titik dua (judul–subjudul, label). Tanpa autofix | Format tabel tanda tangan (Nama : ...) di halaman awal → mati di tabel; legenda rumus/hipotesis: token awal paragraf ≤ 3 karakter (huruf/angka/subskrip) diikuti ` :` (`Ho : Tidak terdapat pengaruh`), dan paragraf pendek di bawah *Keterangan*/*dengan* (putusan panel 3) | `Tujuan : ` → `Tujuan: ` | 2 |

### 4.5 Tanda Hubung — `penggunaan-tanda-baca/tanda-hubung/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TH-01 | butir 5 | A | *se-* + kata berhuruf awal kapital tanpa hubung | — | `seIndonesia`, `se Indonesia` → `se-Indonesia` | 2 |
| TH-02 | butir 5 | B | Huruf + angka pada jenjang (`S1`, `D3`) → `S-1`, `D-3` | Pedoman kampus sering memakai `S1`; profil dapat mematikan | `lulusan S1` → `lulusan S-1` | 2 |
| TH-03 | butir 5 | B | Imbuhan + singkatan kapital tanpa hubung (`diSK-kan`, `ber KTP`) | — | `ber KTP` → `ber-KTP` | 3 |
| TH-04 | butir 7 | B | Imbuhan Indonesia + kata asing tanpa hubung (`didownload`, `mengupdate`) | Sarankan padanan (*diunduh*, *memperbarui*) lebih dulu | `didownload` → `di-download` / `diunduh` | 2 |
| TH-05 | butir 3a | B | Tanggal dengan garis miring dalam teks | Tabel, kode | `12/05/2026` → `12-05-2026` | 3 |

### 4.6 Tanda Pisah — `penggunaan-tanda-baca/tanda-pisah/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TP-01 | butir 3 | B | Rentang angka/tanggal/tempat dengan tanda hubung atau spasi; EYD memakai tanda pisah tanpa spasi | Nomor halaman sitasi dalam field; tabel; skor (TH butir 3c: `2-1`) | `tahun 2019-2022` → `2019—2022` (atau `2019 s.d. 2022`) | 3 |
| TP-02 | butir 1–2 | B | `--` atau ` - ` sebagai tanda pisah | — | `itu -- saya yakin --` → `itu—saya yakin—` | 3 |

### 4.7 Tanda Tanya, Seru, Elipsis — `.../tanda-tanya/`, `.../tanda-seru/`, `.../tanda-elipsis/`

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TY-01 | Tanya butir 1 | B | Kalimat diawali kata tanya (*Apakah, Bagaimanakah, Mengapa, Berapa, Siapa, Kapan*) diakhiri titik (rumusan masalah) | *Bagaimana* sebagai keterangan dalam kalimat berita | `1. Apakah terdapat pengaruh ... .` → `...?` | 2 |
| TY-02 | turunan | A | Gabungan tanda akhir ganda (`?.`, `!.`, `??`, `!!`) | Elipsis + tanda tanya (`...?`) sah (Elipsis butir 4) | `diterima?.` → `diterima?` | 2 |
| TE-01 | Elipsis butir 1–4 | B | Elipsis tanpa spasi sebelumnya; elipsis akhir kalimat kurang titik keempat | Kutipan yang menyalin sumber apa adanya | `bahwa...` → `bahwa ...`; akhir kalimat `...` → `....` | 3 |

### 4.8 Tanda Petik, Petik Tunggal, Kurung, Kurung Siku, Garis Miring, Apostrof

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| TPT-01 | Petik butir 2 | C | Judul artikel/bab/puisi dalam kalimat diapit petik | — | — | 3 |
| TPT-02 | Petik tunggal | B | Makna/terjemahan kata diapit petik tunggal, bukan petik ganda atau kurung | Gaya kampus | `kata *ora* "dan"` → `'dan'` | 3 |
| TKR-01 | Kurung butir 1–4 | A | Spasi di dalam kurung atau tanpa spasi sebelum kurung buka (lihat SP-03) | Kode, rumus, sitasi field | `Uji Kemahiran(UKBI)` → `Uji Kemahiran (UKBI)` | 1 |
| TGM-01 | Garis miring butir 2 | B | Spasi di sekitar garis miring antarkata | Pecahan, rumus | `ketua / anggota` → `ketua/anggota` | 3 |
| TAP-01 | Apostrof (Catatan) | B | Apostrof penyingkat (`'kan`, `s'lalu`, `'21`) dalam ragam ilmiah | Transliterasi (*Qur'an*, *Jum'at* lewat LX) | `'21` → `2021` | 3 |

## 5. Spasi dan tipografi (diturunkan dari contoh EYD V)

EYD V tidak merumuskan aturan spasi tersendiri, tetapi seluruh contohnya konsisten. Aturan ini paling sering
muncul dan paling aman diperbaiki otomatis.

| ID | Rujukan | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| SP-01 | contoh Titik/Koma/Titik Koma/Titik Dua/Tanya/Seru | A | Spasi sebelum `,` `.` `;` `:` `?` `!` `)` | Elipsis berspasi di depan (TE-01), bilangan desimal `.5` dalam rumus, URL | `variabel X ,Y` → `variabel X, Y` | 1 |
| SP-02 | sama | A | Tanpa spasi setelah `,` `;` `:` (dan `.` antarkalimat) bila diikuti huruf | Angka (`12,5`, `1:10`, `10:30`), singkatan bertitik (`S.Pd.`, `a.n.`, `s.d.`, `A.H.`), URL/DOI, nama berkas, `Rp5.000,00` | `data,kemudian` → `data, kemudian` | 1 |
| SP-03 | contoh Kurung | A | Spasi setelah `(` / sebelum `)`; tanpa spasi sebelum `(` | Fungsi matematika `f(x)`, kode, `1)` penomoran | `( lihat Tabel 2 )` → `(lihat Tabel 2)` | 1 |
| SP-04 | — | A | Dua spasi antarkata di paragraf isi | Spasi ≥ 3 atau di awal paragraf (perataan manual halaman awal) → B | `hasil  penelitian` → `hasil penelitian` | 1 |
| SP-05 | contoh Tanda Pisah | B | Spasi di sekitar tanda pisah `—` | — | `itu — kita` → `itu—kita` | 3 |

## 6. Unsur Serapan — `unsur-serapan/umum/`, `unsur-serapan/khusus/`

Kaidah serapan menentukan bentuk huruf; keputusan kata per kata ada di daftar LX. Aturan pola berikut
menangkap bentuk yang belum ada di daftar dan **selalu dikonfirmasi leksikon** (hasil saran harus ada di
leksikon atau daftar baku; bila tidak, kategori turun ke B tanpa autofix).

| ID | §EYD | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| US-01 | -ive → -if; -ivity → -ivitas | A* | Token berakhir *-ifitas* → *-ivitas* (*A bila hasil ada di leksikon) | — | `efektifitas` → `efektivitas` | 1 |
| US-02 | -ization → -isasi | B | Verba *-isir* (*legalisir, lokalisir, netralisir, koordinir, organisir*) | — | `dilegalisir` → `dilegalisasi` | 2 |
| US-03 | qu/kw → ku | A* | *kw* + vokal di tengah/awal token huruf kecil | Nama diri, singkatan | `kwalitas` → `kualitas` | 1 |
| US-04 | th → t, ph → f, ch → k/s | B | Token berisi *th, ph* yang bentuk serapannya ada di leksikon | Kata Inggris yang memang dikutip (dimiringkan) | `tehnik` → `teknik`; `photo` → `foto` | 2 |
| US-05 | ct akhir → k; x → ks | B | `-ct` / `x` di tengah token huruf kecil dengan padanan di leksikon | Kata Inggris tertandai | `kontrakt` → `kontrak` | 3 |
| US-06 | c → k/s | B | `c` + a/o/u pada token tak dikenal yang padanannya (k) ada | Kata Indonesia dengan *c* sah (*cara, cocok*) | `cluster` (tegak, Indonesia) → `kluster` | 3 |
| US-07 | -is/-isis, -ik | → LX | *analisa, hipotesa, sintesa, praktek, tehnik* lewat daftar | — | — | — |
| US-08 | gabungan huruf (Huruf Tebal butir 1 contoh *Ramadhan*) | B | Transliterasi Arab tak baku *dh, dz, sh, ts, ' (ain)* pada kata yang punya bentuk baku | Teks transliterasi ilmiah (studi Islam memakai pedoman transliterasi sendiri, mis. SKB Menag-Mendikbud 1987) → profil PTKI dapat mematikan | `sholat` → `salat`; `ustadz` → `ustaz` | 1 |

## 7. Leksikon tidak baku (LX) dan peluluhan imbuhan (MF)

Aturan ini memakai data, bukan pola ejaan murni. Kaidah dasarnya: KBBI menentukan bentuk baku; EYD V mengatur
penulisan kata berimbuhan (Kata Turunan) dan serapan.

| ID | Rujukan | Kat. | Pola | Kecuali | Contoh | P |
|---|---|---|---|---|---|---|
| LX-A | KBBI (cek manual) + EYD Kata Turunan/Serapan | A | Token di `baku.tsv` dengan `kategori=A` dan `kbbi_manual=ya` | Nama diri (kapital di tengah kalimat), kutipan langsung, judul karya asing | `resiko` → `risiko`; `analisa` → `analisis` | 1 |
| LX-B | sama | B | Token di `baku.tsv` kategori B (ambigu/kontekstual) atau A yang belum dicek manual | sama | `sangsi` → `sanksi?`; `merubah` → `mengubah` | 1 |
| LX-R | KBBI ragam cakapan | B | Kata ragam cakapan (*tapi, nggak, udah, bikin*) di paragraf isi | Kutipan langsung, transkrip wawancara, gaya `SK Kutipan`, teks dalam petik | `tapi hasilnya` → `tetapi hasilnya` | 2 |
| MF-01 | Kata Turunan 1a; kaidah peluluhan | B (A bila hasil ada di daftar) | *meN-/peN-* + dasar berawal *k, p, t, s* tidak luluh: `mengk`+vokal, `memp`+vokal (bukan *memper-*), `ment`+vokal, `mens`+vokal | Gugus konsonan (*kr, kl, pr, pl, tr, sk, sp, st, sl, sw, sy*), awalan *per-* (*memperhatikan*), pengecualian lazim (*mengkaji, pengkajian, mempunyai*), kata ulang | `mempengaruhi` → `memengaruhi`; `mensosialisasikan` → `menyosialisasikan` | 1 |
| MF-02 | Kata Turunan 3c | A | *ketidak* + spasi/hubung + kata berakhiran *-an* | — | `ketidak puasan` → `ketidakpuasan` | 1 |
| MF-03 | Kata Turunan 1a | B | *peN-* vs *per-* (*pengrusakan, pengrajin*) lewat daftar | — | `pengrajin` → `perajin` | 2 |

## 8. Perubahan EYD V dibanding PUEBI yang perlu diuji khusus

| Perubahan | Aturan | Uji |
|---|---|---|
| *Maha* + nama/sifat Tuhan dipisah dan kapital (*Yang Maha Esa*) | KT-05 | `Tuhan Yang Mahaesa` ditandai; `mahasiswa` tidak |
| Bentuk terikat + kata berhuruf awal kapital/miring memakai hubung (*non-ASEAN, pasca-Orba, pasca-reshuffle*) | KT-03, KT-04 | `pasca Orba` ditandai |
| Bilangan **satu kata** ditulis huruf (PUEBI: satu atau dua kata) | AB-01 | `15 orang` tidak ditandai; `3 orang` ditandai |
| Monoftong *eu* masuk gabungan huruf vokal | — | tidak ada aturan |
| Huruf miring untuk siniar/film/album | HM-01 | (C) |
| Kaidah penulisan daftar pustaka tidak lagi dibahas | zona lewati | Daftar Pustaka tidak pernah ditandai |

## 9. Ringkasan jumlah

| Kelompok | Jumlah aturan | A | B | C | tidak diperiksa |
|---|---|---|---|---|---|
| Huruf (HK, HM, HT) | 28 | 6 | 13 | 7 | 2 |
| Kata (KT, PK, KD, PR, SA, AB, KG, KS) | 48 | 22 | 20 | 5 | 1 |
| Tanda baca (TT, TK, TTK, TD, TH, TP, TY, TE, TPT, TKR, TGM, TAP) | 41 | 9 | 26 | 4 | 2 |
| Spasi (SP) | 5 | 4 | 1 | 0 | 0 |
| Serapan (US) | 8 | 2 | 5 | 0 | 1 (→LX) |
| Leksikon & morfologi (LX, MF) | 6 | 2 | 4 | 0 | 0 |
| **Jumlah** | **136** | **45** | **69** | **16** | **6** |

Tabel ini menghitung baris katalog riset, bukan aturan yang dibangun; kategori akhir tiap aturan ada di
`data/eyd/rules.json` (sumber yang berlaku bila berbeda dengan katalog ini). Angka di atas termasuk baris rujukan silang (mis. TK-12 → AB-11) dan baris "tidak diperiksa" yang sengaja dicatat
agar pembangun tidak menambah aturan yang EYD V sebut opsional (TK-14, HM-02). Aturan yang benar-benar
diimplementasikan di v1 diusulkan: semua P1 dan P2 kategori A/B, ± 75 aturan.

## 10. Yang masih harus diperiksa pembangun

1. Daftar kata tugas judul (HK-21): EYD V tidak memberi daftar; daftar di §2.1 adalah usulan.
2. Batas "satu kata" pada AB-01 (apakah *sebelas, seratus, seribu* termasuk): contoh resmi hanya *tiga* dan
   *seribu*; uji dengan pemilik.
3. Pengecualian MF-01 (*mengkaji, pengkajian, mempunyai* dan lainnya) perlu dicek manual di KBBI Daring.
4. Rentang bilangan (TP-01): EYD V memakai tanda pisah tanpa spasi; banyak pedoman kampus memakai tanda hubung.
   Usul: kategori B dan dapat dimatikan profil kampus.
5. Semua aturan dengan "profil dapat mematikan" butuh kunci baru di profil format (mis. `eyd.overrides`).
