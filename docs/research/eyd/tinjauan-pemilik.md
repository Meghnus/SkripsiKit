# Tinjauan pemilik: korpus pemeriksa EYD

<!-- versi-data: 147e3b85 -->
Dibuat dengan `python tools/eyd_review.py make --seed 20261024`. Semua kalimat di sini adalah kalimat buatan
sendiri dari korpus uji (`tests/eyd/korpus/*.tsv`), bukan kalimat skripsi nyata.

## Petunjuk untuk pemilik

1. Baca kalimat di kolom **Kalimat** dan hasil yang diharapkan dari pemeriksa di kolom **Temuan**.
2. Isi kolom **Setuju?** dengan `ya` bila hasil itu benar menurut EYD V atau `tidak` bila keliru.
3. Bila `tidak`, tulis alasannya atau bentuk yang benar di kolom **Catatan**.
4. Jangan ubah kolom lain. Kolom **No** memuat nomor urut dan letak kalimat di korpus.
5. Jawab juga pertanyaan di akhir bagian 1.

Cara membaca kolom **Aturan** dan **Temuan**:

- Kolom **Temuan** memuat semua temuan yang diharapkan pada kalimat itu, termasuk temuan aturan lain. Label
  *harus ditandai* atau *tidak boleh ditandai* di kolom **Aturan** berlaku untuk aturan yang tertulis tepat di
  depannya.
- *harus ditandai*: kalimat itu memuat kesalahan yang harus ditemukan oleh aturan tersebut.
- *tidak boleh ditandai*: aturan tersebut tidak boleh menandai apa pun di kalimat itu.
- *tidak ada temuan*: pemeriksa tidak boleh menandai apa pun di kalimat itu.
- `KT-08: "ibukota" → "ibu kota"`: kata yang ditandai aturan KT-08 beserta sarannya; *(tanpa saran)* berarti
  pemeriksa hanya memberi tahu, *dihapus* berarti bagian yang ditandai dibuang, dan ⟨di sini⟩ berarti
  sesuatu perlu disisipkan pada titik itu.
- Kode aturan adalah tautan ke kaidah EYD V.

Tanda khusus di kolom **Kalimat**:

- `·` adalah spasi; tanda ini hanya muncul bila ada dua spasi atau lebih yang berurutan atau ada spasi di
  tepi kalimat.
- ⟨tab⟩ adalah tab, ⟨spasi tak putus⟩ adalah spasi yang menjaga dua kata tetap sebaris, dan ⟨objek⟩ adalah
  tempat nomor catatan kaki atau objek lain.
- Tanda di awal kalimat menunjukkan letaknya: ⟨judul⟩, ⟨butir⟩ (butir rincian), ⟨tabel⟩, ⟨keterangan⟩
  (keterangan gambar atau tabel), dan ⟨catatan kaki⟩. Kalimat tanpa tanda itu berada di bagian isi.

Bagian 2 (temuan pada skripsi nyata) disimpan dalam berkas terpisah di folder kerja karena memuat teks nyata.
Berkas itu tidak masuk ke repo.

## Bagian 1: contoh per aturan A

Bila korpus memilikinya, setiap aturan kategori A mendapat paling sedikit lima kalimat: tiga yang harus ditandai dan dua yang tidak boleh ditandai. Jumlah baris: 150.

### KT-08

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 1 · gabungan.tsv:8 | Seringkali data tidak lengkap. | KT-08: "Seringkali" → "Sering kali" | [KT-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 2 · gabungan.tsv:5 | Mereka mengucapkan terimakasih kepada dosen. | KT-08: "terimakasih" → "terima kasih" | [KT-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 3 · gabungan.tsv:4 | Ibukota negara itu dipindahkan. | KT-08: "Ibukota" → "Ibu kota" | [KT-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 4 · gabungan.tsv:10 | Kerja sama itu berjalan baik. | tidak ada temuan | [KT-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 5 · gabungan.tsv:12 | Terima kasih atas bantuannya. | tidak ada temuan | [KT-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |

### KT-09

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 6 · gabungan.tsv:18 | Dokumen itu sudah diberi tahukan kepada semua pihak. | KT-09: "diberi tahukan" → "diberitahukan" | [KT-09](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 7 · gabungan.tsv:16 | Surat itu di tanda tangani direktur. | KT-09: "di tanda tangani" → "ditandatangani" | [KT-09](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 8 · gabungan.tsv:15 | Terjadi penyalah gunaan dana desa. | KT-09: "penyalah gunaan" → "penyalahgunaan" | [KT-09](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 9 · gabungan.tsv:20 | Mereka sudah diberi tahu kemarin. | tidak ada temuan | [KT-09](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 10 · gabungan.tsv:21 | Dokumen itu pertanggung ⟨objek⟩ jawaban penuh. | tidak ada temuan | [KT-09](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |

### KT-10

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 11 · gabungan.tsv:24 | Peserta bertandatangan di lembar hadir. | KT-10: "bertandatangan" → "bertanda tangan" | [KT-10](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 12 · gabungan.tsv:23 | Kedua lembaga bekerjasama dengan baik. | KT-10: "bekerjasama" → "bekerja sama" | [KT-10](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 13 · gabungan.tsv:25 | Tanggungjawabnya cukup besar. | KT-10: "Tanggungjawabnya" → "Tanggung jawabnya" | [KT-10](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 14 · gabungan.tsv:27 | Kedua lembaga bekerja sama dengan baik. | tidak ada temuan | [KT-10](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 15 · gabungan.tsv:26 | Mahasiswa bertanggung jawab penuh. | tidak ada temuan | [KT-10](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |

### KT-11

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 16 · gabungan.tsv:31 | Kosa kata anak bertambah setiap tahun. | KT-11: "Kosa kata" → "Kosakata" | [KT-11](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 17 · dike.tsv:27 | Hasilnya lebih baik dari pada tahun lalu. | KT-11: "dari pada" → "daripada" | [KT-11](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 18 · gabungan.tsv:32 | Ia ingin tahu apa lagi yang perlu dibuat. | KT-11: "apa lagi" → "apalagi" | [KT-11](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 19 · gabungan.tsv:34 | Mereka berolah raga setiap pagi. | tidak ada temuan | [KT-11](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 20 · gabungan.tsv:36 | Mereka olah ⟨objek⟩ raga setiap pagi. | tidak ada temuan | [KT-11](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |

### KT-02

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 21 · gabungan.tsv:38 | Penulis menyusun sub bab baru. | KT-02: "sub bab" → "subbab" | [KT-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 22 · gabungan.tsv:42 | Siswa tuna netra dibantu guru. | KT-02: "tuna netra" → "tunanetra" | [KT-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 23 · gabungan.tsv:41 | Mahasiswa anti korupsi dibina rutin. | KT-02: "anti korupsi" → "antikorupsi" | [KT-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 24 · gabungan.tsv:70 | Rapat bi weekly diadakan setiap kamis. | HK-13: "kamis" → "Kamis"<br>HM-03: "weekly" (tanpa saran) | [KT-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 25 · gabungan.tsv:45 | Peneliti membandingkan mikro dan makro. | tidak ada temuan | [KT-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |

### LX-A

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 26 · konsonan.tsv:18 | Ia menyebut mahluk hidup di sana. | LX-A: "mahluk" → "makhluk" | [LX-A](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 27 · leksikal.tsv:8 | Sintesa senyawa dilakukan di laboratorium kampus. | LX-A: "Sintesa" → "Sintesis" | [LX-A](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 28 · konsonan.tsv:17 | Ia faham maksud dosen itu. | LX-A: "faham" → "paham" | [LX-A](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 29 · leksikal.tsv:9 | Penelitian dilakukan oleh Analisa Putri di Bandung. | tidak ada temuan | [LX-A](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 30 · leksikal.tsv:11 | Aplikasi aNalisa dipakai oleh mahasiswa baru. | tidak ada temuan | [LX-A](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |

### KD-01

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 31 · dike.tsv:9 | Peneliti tidak tahu darimana asalnya. | KD-01: "darimana" → "dari mana" | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) harus ditandai | ya |  |
| 32 · dike.tsv:11 | Barang itu ada dimana-mana. | KD-01: "dimana-mana" → "di mana-mana" | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) harus ditandai | ya |  |
| 33 · dike.tsv:4 | Responden tinggal dimana saja. | KD-01: "dimana" → "di mana" | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) harus ditandai | ya |  |
| 34 · dike.tsv:24 | Ia berjalan keluar kelas. | tidak ada temuan | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) tidak boleh ditandai | ya |  |
| 35 · dike.tsv:28 | Kedua kelompok menyetujui usul itu. | tidak ada temuan | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) tidak boleh ditandai | ya |  |

### KT-06

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 36 · gabungan.tsv:59 | Nilai rata rata mahasiswa naik. | KT-06: "rata rata" → "rata-rata" | [KT-06](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 37 · gabungan.tsv:57 | Mereka membawa buku2 baru. | KT-06: "buku2" → "buku-buku" | [KT-06](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 38 · gabungan.tsv:60 | Kebiasaan itu terjadi sehari hari. | KT-06: "sehari hari" → "sehari-hari" | [KT-06](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 39 · gabungan.tsv:65 | Ia menulis buku buku tebal. | tidak ada temuan | [KT-06](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 40 · gabungan.tsv:61 | Luas ruangan itu 25 m2 saja. | tidak ada temuan | [KT-06](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |

### PR-02

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 41 · partikel.tsv:11 | Saya kira itupun sudah cukup bagi penguji. | PR-02: "itupun" → "itu pun" | [PR-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/partikel/) harus ditandai | ya |  |
| 42 · partikel.tsv:7 | Berapapun biayanya akan ditanggung lembaga. | PR-02: "Berapapun" → "Berapa pun" | [PR-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/partikel/) harus ditandai | ya |  |
| 43 · partikel.tsv:9 | Data dikumpulkan di manapun responden berada. | PR-02: "manapun" → "mana pun" | [PR-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/partikel/) harus ditandai | ya |  |
| 44 · partikel.tsv:13 | Penulis mohon ampun atas segala kekurangan. | tidak ada temuan | [PR-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/partikel/) tidak boleh ditandai | ya |  |
| 45 · partikel.tsv:15 | Walaupun hujan, penelitian tetap berjalan. | tidak ada temuan | [PR-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/partikel/) tidak boleh ditandai | ya |  |

### SA-04a

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 46 · partikel.tsv:21 | Buku, majalah, dll disimpan di rak itu. | SA-04a: "dll" → "dll." | [SA-04a](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 47 · partikel.tsv:22 | Penelitian Wijaya dkk (2020) memakai survei. | SA-04a: "dkk" → "dkk." | [SA-04a](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 48 · partikel.tsv:26 | Daftar hadir dan ttd peserta dilampirkan. | SA-04a: "ttd" → "ttd." | [SA-04a](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 49 · partikel.tsv:29 | Buku, majalah, dll. disimpan di rak itu. | tidak ada temuan | [SA-04a](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) tidak boleh ditandai | ya |  |
| 50 · partikel.tsv:32 | Wijaya dkk. meneliti hal itu pada tahun lalu. | tidak ada temuan | [SA-04a](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) tidak boleh ditandai | ya |  |

### SA-04b

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 51 · partikel.tsv:40 | Surat a.n Rina Sari sudah diterima kantor. | SA-04b: "a.n" → "a.n." | [SA-04b](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 52 · partikel.tsv:36 | Berkas dikirim d/a kantor pusat di kota itu. | SA-04b: "d/a" → "d.a." | [SA-04b](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 53 · partikel.tsv:38 | Surat ditandatangani u/b ketua panitia kegiatan. | SA-04b: "u/b" → "u.b." | [SA-04b](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 54 · partikel.tsv:43 | Kecepatan angin mencapai 5 m/s saat pengukuran. | tidak ada temuan | [SA-04b](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) tidak boleh ditandai | ya |  |
| 55 · partikel.tsv:41 | Kegiatan berlangsung Senin s.d. Jumat pekan ini. | tidak ada temuan | [SA-04b](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) tidak boleh ditandai | ya |  |

### SA-05

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 56 · partikel.tsv:48 | Biaya total mencapai Rp. 1.500.000 untuk kegiatan. | SA-05: "Rp." → "Rp" | [SA-05](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 57 · partikel.tsv:49 | Iuran sebesar Rp.5.000 dibayar tiap bulan. | SA-05: "Rp." → "Rp" | [SA-05](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 58 · partikel.tsv:47 | Harganya Rp. 5.000 per buah di toko. | SA-05: "Rp." → "Rp" | [SA-05](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 59 · partikel.tsv:52 | Kode RP. 5 dipakai pada berkas lama. | tidak ada temuan | [SA-05](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) tidak boleh ditandai | ya |  |
| 60 · partikel.tsv:51 | Harganya Rp 5.000 per buah di toko. | AB-06: "Rp 5.000" → "Rp5.000" | [SA-05](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) tidak boleh ditandai | ya |  |

### MF-02

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 61 · meN.tsv:5 | Peneliti mencatat ketidak berhasilan program tersebut. | MF-02: "ketidak berhasilan" → "ketidakberhasilan" | [MF-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 62 · meN.tsv:6 | Hasilnya menunjukkan ketidak-berhasilan intervensi itu. | MF-02: "ketidak-berhasilan" → "ketidakberhasilan" | [MF-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 63 · meN.tsv:7 | Ada ketidak pastian dalam data kuesioner itu. | MF-02: "ketidak pastian" → "ketidakpastian" | [MF-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 64 · meN.tsv:8 | Ketidakpuasan responden terlihat jelas pada angket. | tidak ada temuan | [MF-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 65 · meN.tsv:12 | Peneliti mencatat ketidak, puasan responden itu. | tidak ada temuan | [MF-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |

### US-01

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 66 · leksikal.tsv:36 | Subjektifitas peneliti memengaruhi hasil pengamatan. | US-01: "Subjektifitas" → "Subjektivitas" | [US-01](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 67 · leksikal.tsv:38 | Pengukuran reaktifitas bahan itu memakai alat baru. | US-01: "reaktifitas" → "reaktivitas" | [US-01](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 68 · leksikal.tsv:37 | Uji kolektifitas kelompok itu dilakukan setiap bulan. | US-01: "kolektifitas" → "kolektivitas" | [US-01](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 69 · leksikal.tsv:75 | Kreativitas dan sensitivitas diukur lewat angket. | tidak ada temuan | [US-01](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 70 · leksikal.tsv:41 | Aktivitas dan efektivitas ditulis dengan benar. | tidak ada temuan | [US-01](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |

### US-03

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 71 · leksikal.tsv:44 | Berat panen diukur dalam kwintal per hektare. | US-03: "kwintal" → "kuintal" | [US-03](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 72 · leksikal.tsv:42 | Mereka memainkan kwartet di panggung kampus. | US-03: "kwartet" → "kuartet" | [US-03](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 73 · leksikal.tsv:45 | Pengamatan sekwensial dilakukan setiap pekan. | US-03: "sekwensial" → "sekuensial" | [US-03](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai | ya |  |
| 74 · leksikal.tsv:50 | Komunitas itu menyiarkan konten dakwah setiap pekan. | tidak ada temuan | [US-03](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 75 · leksikal.tsv:78 | Putar kunci searah jarum clockwise sampai berhenti. | HM-03: "clockwise" (tanpa saran) | [US-03](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |

### HK-11

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 76 · kapital.tsv:17 | Surat itu memakai aksara jawa pada bagian tepi. | HK-11: "jawa" → "Jawa" | [HK-11](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 77 · kapital.tsv:14 | Naskah ditulis dalam bahasa inggris dan bahasa arab. | HK-11: "inggris" → "Inggris"<br>HK-11: "arab" → "Arab" | [HK-11](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 78 · kapital.tsv:16 | Bangsa indonesia memiliki ragam budaya. | HK-11: "indonesia" → "Indonesia" | [HK-11](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 79 · kapital.tsv:20 | Orang tua siswa hadir dalam rapat itu. | tidak ada temuan | [HK-11](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |
| 80 · kapital.tsv:19 | Mereka belajar bahasa pemrograman yang baru. | tidak ada temuan | [HK-11](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |

### HK-13

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 81 · angka.tsv:33 | Ujian dilaksanakan pada 3 maret di aula. | HK-13: "maret" → "Maret" | [HK-13](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 82 · kapital.tsv:36 | Ujian diadakan pada hari jumat dan sabtu. | HK-13: "jumat" → "Jumat"<br>HK-13: "sabtu" → "Sabtu" | [HK-13](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 83 · kapital.tsv:37 | Kegiatan berlangsung pada bulan ramadan tahun 1445 hijriah. | HK-13: "ramadan" → "Ramadan"<br>HK-13: "hijriah" → "Hijriah" | [HK-13](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 84 · kapital.tsv:41 | Responden dengan rabun jauh dikeluarkan dari sampel. | tidak ada temuan | [HK-13](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |
| 85 · kapital.tsv:39 | Pengumpulan data memakan waktu satu minggu. | tidak ada temuan | [HK-13](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |

### HK-20

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 86 · kapital.tsv:45 | Peraturan Menteri Nomor 3 Tahun 2020 Tentang Standar Isi dikutip. | HK-20: "Tentang" → "tentang" | [HK-20](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 87 · kapital.tsv:46 | Keputusan Rektor Nomor 5 Tahun 2021 Tentang Pedoman Skripsi berlaku. | HK-20: "Tentang" → "tentang" | [HK-20](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 88 · kapital.tsv:44 | Undang-Undang Nomor 20 Tahun 2003 Tentang Sistem Pendidikan menjadi acuan. | HK-20: "Tentang" → "tentang" | [HK-20](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 89 · kapital.tsv:48 | Undang-Undang Nomor 20 Tahun 2003 tentang Sistem Pendidikan menjadi acuan. | tidak ada temuan | [HK-20](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |
| 90 · kapital.tsv:47 | Tentang pengertian itu dibahas pada bab dua. | tidak ada temuan | [HK-20](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |

### AB-03

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 91 · angka.tsv:58 | Nilai itu turun 12,5 % dibanding tahun lalu. | AB-03: "12,5 %" → "12,5%" | [AB-03](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 92 · angka.tsv:57 | Tingkat kelulusan mencapai 98 % pada tahun itu. | AB-03: "98 %" → "98%" | [AB-03](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 93 · angka.tsv:29 | Kenaikan itu sebesar 5 % dari tahun lalu. | AB-03: "5 %" → "5%" | [AB-03](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 94 · angka.tsv:59 | Kenaikan itu mencapai lima persen. | tidak ada temuan | [AB-03](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 95 · angka.tsv:30 | Kenaikan itu sebesar 5% dari tahun lalu. | tidak ada temuan | [AB-03](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |

### AB-07

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 96 · angka.tsv:78 | Tim itu meraih peringkat ke 3 nasional. | AB-07: "ke 3" → "ke-3" | [AB-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 97 · angka.tsv:76 | Kegiatan tahap ke 2 dimulai besok. | AB-07: "ke 2" → "ke-2" | [AB-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 98 · angka.tsv:80 | Pada hari ke-dua kegiatan dimulai. | AB-07: "ke-dua" → "kedua" | [AB-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 99 · angka.tsv:85 | Bantuan dikirim ke 3 sekolah. | tidak ada temuan | [AB-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 100 · angka.tsv:84 | Mereka pergi ke 2 kota besar. | tidak ada temuan | [AB-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |

### AB-08

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 101 · angka.tsv:90 | Era 2000an ditandai oleh internet. | AB-08: "2000an" → "2000-an" | [AB-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 102 · angka.tsv:91 | 1990an merupakan masa awal internet. | AB-08: "1990an" → "1990-an" | [AB-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 103 · angka.tsv:89 | Gerakan itu muncul pada 1980an. | AB-08: "1980an" → "1980-an" | [AB-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 104 · angka.tsv:92 | Pada tahun 1990-an teknologi berkembang. | tidak ada temuan | [AB-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 105 · angka.tsv:94 | Angka 1990 dan 2000 dibandingkan. | tidak ada temuan | [AB-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |

### TT-06

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 106 · judul.tsv:6 | ⟨keterangan⟩ Grafik 3. Tren | TT-06: "Grafik 3." → "Grafik 3" | [TT-06](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) harus ditandai | ya |  |
| 107 · judul.tsv:4 | ⟨keterangan⟩ Tabel 4.1. Data Responden | TT-06: "Tabel 4.1." → "Tabel 4.1" | [TT-06](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) harus ditandai | ya |  |
| 108 · judul.tsv:5 | ⟨keterangan⟩ Gambar 2. Alur | TT-06: "Gambar 2." → "Gambar 2" | [TT-06](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) harus ditandai | ya |  |
| 109 · judul.tsv:13 | Tabel menunjukkan bahwa data sudah lengkap | tidak ada temuan | [TT-06](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) tidak boleh ditandai | ya |  |
| 110 · judul.tsv:10 | ⟨keterangan⟩ Gambar 2 Alur Kerja | tidak ada temuan | [TT-06](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) tidak boleh ditandai | ya |  |

### TT-10

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 111 · judul.tsv:16 | ⟨keterangan⟩ Tabel 4.1 Data Responden Penelitian. | TT-10: "Penelitian." → "Penelitian" | [TT-10](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) harus ditandai | ya |  |
| 112 · judul.tsv:17 | ⟨keterangan⟩ Gambar 2 Alur kerja sistem informasi . | TT-10: "informasi ." → "informasi" | [TT-10](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) harus ditandai | ya |  |
| 113 · judul.tsv:15 | ⟨judul⟩ 1.1 Latar Belakang. | TT-10: "Belakang." → "Belakang" | [TT-10](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) harus ditandai | ya |  |
| 114 · judul.tsv:22 | ⟨judul⟩ Biodata Ahmad Fauzi S.Pd. | tidak ada temuan | [TT-10](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) tidak boleh ditandai | ya |  |
| 115 · judul.tsv:20 | ⟨judul⟩ Mengapa Hal Ini Terjadi! | tidak ada temuan | [TT-10](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) tidak boleh ditandai | ya |  |

### TK-02

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 116 · koma.tsv:20 | Kelas A memakai media sedangkan kelas B tidak. | TK-02: "media sedangkan" → "media, sedangkan" | [TK-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 117 · koma.tsv:92 | Model ini sangat sederhana tetapi juga efektif dipakai. | TK-02: "sederhana tetapi" → "sederhana, tetapi" | [TK-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 118 · koma.tsv:91 | Model ini sudah diuji tetapi hasilnya belum diterapkan. | TK-02: "diuji tetapi" → "diuji, tetapi" | [TK-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 119 · koma.tsv:99 | Sedangkan data sekunder diperoleh dari dokumen sekolah. | TK-02b: "Sedangkan" (tanpa saran) | [TK-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |
| 120 · koma.tsv:23 | Tetapi, hasilnya belum memuaskan. | TK-02b: "Tetapi" → "Akan tetapi" | [TK-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |

### TK-05

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 121 · koma.tsv:53 | Namun hasilnya belum signifikan. | TK-05: "Namun·" → "Namun,·" | [TK-05](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 122 · koma.tsv:55 | Data sudah lengkap. Dengan demikian analisis dapat dimulai. | TK-05: "Dengan demikian·" → "Dengan demikian,·" | [TK-05](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 123 · koma.tsv:54 | Selain itu siswa juga aktif bertanya. | TK-05: "Selain itu·" → "Selain itu,·" | [TK-05](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 124 · koma.tsv:56 | Jadi guru adalah pekerjaan yang mulia. | tidak ada temuan | [TK-05](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |
| 125 · koma.tsv:129 | Di samping itu terdapat sebuah masjid. | tidak ada temuan | [TK-05](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |

### SP-01

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 126 · sp.tsv:19 | nilai 𝑥 ,y | SP-01: "·," → "," | [SP-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 127 · sp.tsv:6 | Apakah hipotesis diterima ? | SP-01: "·?" → "?" | [SP-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 128 · sp.tsv:7 | Data dikumpulkan , lalu diolah ; kemudian dianalisis | SP-01: "·," → ","<br>SP-01: "·;" → ";" | [SP-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 129 · sp.tsv:9 | nilai .5 pada rumus | tidak ada temuan | [SP-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) tidak boleh ditandai | ya |  |
| 130 · sp.tsv:15 | lihat www.contoh.ac.id . | tidak ada temuan | [SP-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) tidak boleh ditandai | ya |  |

### SP-02

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 131 · sp.tsv:21 | tujuan;manfaat penelitian | SP-02: ";" → ";·" | [SP-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 132 · sp.tsv:22 | Keterangan:data primer | SP-02: ":" → ":·" | [SP-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 133 · sp.tsv:23 | hasilnya baik.Kemudian peneliti menulis | SP-02: "." → ".·" | [SP-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 134 · sp.tsv:24 | nilai 12,5 dan pukul 10:30 | tidak ada temuan | [SP-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) tidak boleh ditandai | ya |  |
| 135 · sp.tsv:27 | lihat https://contoh.ac.id/a,b | tidak ada temuan | [SP-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) tidak boleh ditandai | ya |  |

### SP-03

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 136 · sp.tsv:32 | ⟨judul⟩ Latar Belakang ( Masalah ) | SP-03: "(·" → "("<br>SP-03: "·)" → ")" | [SP-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) harus ditandai | ya |  |
| 137 · sp.tsv:30 | hasil uji ( Tabel 3) menunjukkan | SP-03: "(·" → "(" | [SP-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) harus ditandai | ya |  |
| 138 · sp.tsv:33 | Uji Kemahiran( UKBI) | SP-03: "(·" → "(" | [SP-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) harus ditandai | ya |  |
| 139 · sp.tsv:35 | sitasi ( ⟨objek⟩) dalam teks | tidak ada temuan | [SP-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) tidak boleh ditandai | ya |  |
| 140 · sp.tsv:37 | (⟨tab⟩lihat) tabel | tidak ada temuan | [SP-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) tidak boleh ditandai | ya |  |

### SP-04

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 141 · sp.tsv:41 | hasil⟨spasi tak putus⟩⟨spasi tak putus⟩penelitian | SP-04: "⟨spasi tak putus⟩⟨spasi tak putus⟩" → "⟨spasi tak putus⟩" | [SP-04](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 142 · sp.tsv:43 | ···Hasil penelitian | SP-04: "···Hasil" → "Hasil" | [SP-04](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 143 · sp.tsv:42 | hasil···penelitian | SP-04: "···" → "·" | [SP-04](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 144 · sp.tsv:45 | jumlah 10⟨spasi tak putus⟩⟨spasi tak putus⟩000 | tidak ada temuan | [SP-04](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) tidak boleh ditandai | ya |  |
| 145 · sp.tsv:47 | hasil··⟨objek⟩ tinggi | tidak ada temuan | [SP-04](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) tidak boleh ditandai | ya |  |

### TKR-01

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 146 · sp.tsv:54 | responden(lihat Lampiran 2) | TKR-01: "responden(" → "responden (" | [TKR-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) harus ditandai | ya |  |
| 147 · sp.tsv:51 | Uji Kemahiran(UKBI) | TKR-01: "Kemahiran(" → "Kemahiran (" | [TKR-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) harus ditandai | ya |  |
| 148 · sp.tsv:52 | organisasi dunia(PBB) | TKR-01: "dunia(" → "dunia (" | [TKR-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) harus ditandai | ya |  |
| 149 · sp.tsv:58 | hitung log(x) dulu | tidak ada temuan | [TKR-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) tidak boleh ditandai | ya |  |
| 150 · sp.tsv:56 | siswa(i) hadir | tidak ada temuan | [TKR-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) tidak boleh ditandai | ya |  |

### Pertanyaan untuk pemilik

Aturan US-03 mengganti *kw* dengan *ku* (misalnya *kwalitas* menjadi *kualitas*). Kini aturan itu melewati
*dakwah*, *takwa*, *takwil*, dan *takwim* beserta turunannya. Apakah kata lain yang lazim ditulis dengan *kw*,
yaitu *bakwan*, *kwetiau*, *taekwondo*, dan *kwartir*, juga perlu dilewati?

Tulis jawaban (`ya` atau `tidak`, boleh dengan alasan) sesudah tanda titik dua pada baris berikut.

**Jawaban:** ya, lewati keempatnya. KBBI V mencatat bakwan, kwetiau, taekwondo, dan kwartir sebagai bentuk baku (kuetiau dan kuartir justru bentuk tidak baku).

## Bagian 3: lima puluh kalimat acak

Baris di bagian ini diambil secara acak (benih 20261024) dari semua keluarga korpus, sebanding dengan ukuran tiap keluarga, dan tidak ada yang sama dengan baris bagian 1. Cara mengisinya sama dengan bagian 1. Jumlah baris: 50.

| No | Kalimat | Temuan | Aturan | Setuju? | Catatan |
|---:|---|---|---|---|---|
| 151 · angka.tsv:4 | Dalam penelitian ini terdapat 3 kelas yang diamati. | AB-01: "3" → "tiga" | [AB-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 152 · angka.tsv:11 | Kegiatan itu berlangsung selama 11 hari. | tidak ada temuan | [AB-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 153 · angka.tsv:34 | Besarnya nilai 2,5 kali lipat dari semula. | tidak ada temuan | [AB-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 154 · angka.tsv:37 | Sampel diambil dari t 3 kelompok. | tidak ada temuan | [AB-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 155 · angka.tsv:44 | Persamaan x + 2 = 5 kali lebih sederhana. | tidak ada temuan | [AB-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 156 · angka.tsv:66 | 1. Persiapan | tidak ada temuan | [AB-04](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) tidak boleh ditandai | ya |  |
| 157 · angka.tsv:79 | Bab ke2 membahas kajian teori. | AB-07: "ke2" → "ke-2" | [AB-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 158 · angka.tsv:82 | Hasil itu dicapai pada tahap ke 2. | AB-07: "ke 2" → "ke-2" | [AB-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/angka-dan-bilangan/) harus ditandai | ya |  |
| 159 · dike.tsv:18 | Rencana itu dibahas kedepannya. | KD-01: "kedepannya" → "ke depannya" | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) harus ditandai | ya |  |
| 160 · dike.tsv:30 | Paket diantar kurir. | tidak ada temuan | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) tidak boleh ditandai | ya |  |
| 161 · dike.tsv:31 | Barang diantarkan ke kantor. | tidak ada temuan | [KD-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) tidak boleh ditandai | ya |  |
| 162 · dike.tsv:42 | Keluarga itu tinggal di desa. | tidak ada temuan | [KD-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-depan/) tidak boleh ditandai | ya |  |
| 163 · dike.tsv:64 | Hasil dibahas di geografi. | tidak ada temuan | [KT-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 164 · gabungan.tsv:9 | Kerjasama itu berjalan baik. | KT-08: "Kerjasama" → "Kerja sama" | [KT-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 165 · gabungan.tsv:11 | Ibu kota negara dipindahkan. | tidak ada temuan | [KT-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 166 · gabungan.tsv:22 | Mahasiswa bertanggungjawab penuh. | KT-10: "bertanggungjawab" → "bertanggung jawab" | [KT-10](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 167 · judul.tsv:8 | ⟨keterangan⟩ Lampiran 1. Kuesioner Penelitian | TT-06: "Lampiran 1." → "Lampiran 1" | [TT-06](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik/) harus ditandai | ya |  |
| 168 · judul.tsv:28 | ⟨judul, gaya kapital tiap kata⟩ Dampak Kebijakan Pemerintah Di Daerah Terpencil | HK-21: "Di" → "di" | [HK-21](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 169 · kapital.tsv:10 | Studi keislaman itu membahas kekristenan di desa. | tidak ada temuan | [HK-07a](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |
| 170 · kapital.tsv:35 | Libur jatuh pada bulan agustus dan mei. | HK-13: "agustus" → "Agustus"<br>HK-13: "mei" → "Mei" | [HK-13](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) harus ditandai | ya |  |
| 171 · kapital.tsv:50 | Peraturan itu terbit pada Tahun 20 Tentang masalah gizi. | tidak ada temuan | [HK-20](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-kapital/) tidak boleh ditandai | ya |  |
| 172 · koma.tsv:8 | Sekolah ini memiliki guru, siswa serta tenaga kependidikan yang aktif. | TK-01: "siswa" → "siswa," | [TK-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 173 · koma.tsv:39 | Siswa perlu berlatih, agar mampu menulis dengan baik. | TK-04: ",·" → "·" | [TK-04](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai | ya |  |
| 174 · koma.tsv:49 | Nilai meningkat sehingga dapat diterima. | tidak ada temuan | [TK-04b](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |
| 175 · koma.tsv:60 | Namun demikian hasilnya belum signifikan. | tidak ada temuan | [TK-05](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |
| 176 · koma.tsv:64 | Data valid, akan tetapi sampelnya kecil. | TK-05b: "akan tetapi" (tanpa saran) | [TK-05b](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) harus ditandai<br>[TK-02](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |
| 177 · koma.tsv:75 | Peneliti menetapkan dua tujuan: menguji model dan mengukur dampaknya. | tidak ada temuan | [TD-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik-dua/) tidak boleh ditandai | ya |  |
| 178 · koma.tsv:82 | Ho : Tidak ada pengaruh | tidak ada temuan | [TD-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik-dua/) tidak boleh ditandai | ya |  |
| 179 · koma.tsv:90 | pukul 10 : 30 | tidak ada temuan | [TD-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik-dua/) tidak boleh ditandai | ya |  |
| 180 · koma.tsv:124 | Kegiatan ini dimeliputi: persiapan dan evaluasi. | tidak ada temuan | [TD-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-titik-dua/) tidak boleh ditandai | ya |  |
| 181 · koma.tsv:126 | Data dianalisis ulang, jika perlu, dengan uji lanjutan. | tidak ada temuan | [TK-04](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-koma/) tidak boleh ditandai | ya |  |
| 182 · konsonan.tsv:11 | Teks itu memuat fakta yang mudah dibaca. | tidak ada temuan | [LX-K](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 183 · konsonan.tsv:21 | Kwalitas layanan itu diperiksa tiap bulan. | LX-A: "Kwalitas" → "Kualitas" | [LX-A](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai<br>[LX-K](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 184 · leksikal.tsv:22 | Mereka membaca Al, Qur'an setiap pagi. | tidak ada temuan | [LX-B](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 185 · leksikal.tsv:23 | Mereka membaca Al ⟨objek⟩ Qur'an setiap pagi. | tidak ada temuan | [LX-B](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 186 · leksikal.tsv:24 | Mereka membaca Al⟨tab⟩Qur'an setiap pagi. | tidak ada temuan | [LX-B](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 187 · leksikal.tsv:48 | Mereka melihat kwalitas dan kwitansi itu. | LX-A: "kwalitas" → "kualitas"<br>LX-A: "kwitansi" → "kuitansi" | [LX-A](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) harus ditandai<br>[US-03](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 188 · leksikal.tsv:58 | Hadis shahih tentang dhuha dibahas dalam kajian. | US-08: "shahih" → "sahih"<br>US-08: "dhuha" → "duha" | [US-08](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-huruf/huruf-tebal/) harus ditandai | ya |  |
| 189 · leksikal.tsv:79 | Rizky Ramadhan hadir dalam seminar itu. | tidak ada temuan | [LX-B](https://ejaan.kemendikdasmen.go.id/eyd/unsur-serapan/umum/) tidak boleh ditandai | ya |  |
| 190 · meN.tsv:17 | Guru mempublikasi hasil lomba di papan sekolah. | MF-01: "mempublikasi" → "memublikasi" | [MF-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 191 · meN.tsv:20 | Penterapan metode itu berlangsung selama sebulan. | MF-01: "Penterapan" → "Penerapan" | [MF-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) harus ditandai | ya |  |
| 192 · meN.tsv:34 | Kami berjalan di pantai sambil mencatat data. | tidak ada temuan | [MF-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 193 · meN.tsv:38 | Mentari terbit saat peneliti tiba di lokasi. | tidak ada temuan | [MF-01](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/kata-turunan/) tidak boleh ditandai | ya |  |
| 194 · partikel.tsv:12 | Mereka datang karena ada rumpun ilmu baru. | tidak ada temuan | [PR-02](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/partikel/) tidak boleh ditandai | ya |  |
| 195 · partikel.tsv:34 | Kegiatan berlangsung Senin s/d Jumat pekan ini. | SA-04b: "s/d" → "s.d." | [SA-04b](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 196 · partikel.tsv:54 | (2011, hal. 20) | SA-07: "hal. 20" (tanpa saran) | [SA-07](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) harus ditandai | ya |  |
| 197 · partikel.tsv:69 | Pengarang et al. (2020) menulis hal itu. | tidak ada temuan | [SA-08](https://ejaan.kemendikdasmen.go.id/eyd/penulisan-kata/singkatan-dan-akronim/) tidak boleh ditandai | ya |  |
| 198 · sp.tsv:4 | variabel X ,Y | SP-01: "·," → "," | [SP-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) harus ditandai | ya |  |
| 199 · sp.tsv:16 | Ho : Tidak terdapat pengaruh | tidak ada temuan | [SP-01](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/) tidak boleh ditandai | ya |  |
| 200 · sp.tsv:36 | sumber (⟨objek⟩ ) dalam teks | tidak ada temuan | [SP-03](https://ejaan.kemendikdasmen.go.id/eyd/penggunaan-tanda-baca/tanda-kurung/) tidak boleh ditandai | ya |  |
