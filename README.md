<div align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/brand/png/symbol-dark-128.png">
    <img src="assets/brand/png/symbol-128.png" width="96" height="96" alt="Logo SkripsiKit">
  </picture>
  <h1>SkripsiKit</h1>
  <a href="https://github.com/Meghnus/SkripsiKit/releases/latest"><img src="https://img.shields.io/github/v/release/Meghnus/SkripsiKit?label=unduh&color=fcbd1d" alt="Unduh"></a>
  <a href="https://github.com/Meghnus/SkripsiKit/releases"><img src="https://img.shields.io/github/downloads/Meghnus/SkripsiKit/total?label=diunduh&color=142c52" alt="Diunduh"></a>
</div>

Add-in Microsoft Word (`.dotm`, makro VBA) untuk merapikan skripsi, tesis, makalah, dan proposal menurut
pedoman kampus di Indonesia, sekaligus memeriksa ejaan menurut EYD Edisi V. Hasilnya dokumen Word biasa:
formatnya tetap ada walau SkripsiKit dihapus.

SkripsiKit is a Microsoft Word add-in that formats Indonesian theses, papers and proposals to campus
guidelines and checks spelling against EYD Edisi V. Source-available, free for noncommercial use.

<a href="https://trakteer.id/artabangun" target="_blank"><img src="https://edge-cdn.trakteer.id/images/embed/trbtn-red-5.png" height="40" alt="Dukung Saya di Trakteer"></a>

## Fitur

- Judul BAB, sub-bab level 2 sampai 9, judul non-bab (Kata Pengantar, Daftar Pustaka), paragraf isi
  bertingkat, dan poin bernomor, lewat shortcut atau tab ribbon **SkripsiKit**.
- Caption gambar, tabel, dan lampiran; daftar isi, daftar gambar, daftar tabel, daftar lampiran.
- Nomor halaman: Romawi untuk bagian awal, angka mulai BAB I, halaman pertama BAB di posisi tersendiri,
  sisi luar untuk cetak bolak-balik, atau diatur per halaman.
- Setup Dokumen: profil Umum, 78 profil pedoman kampus, dan profil tugas (makalah, PKM, proposal kegiatan,
  hibah), masing-masing dengan sumber pedomannya di [docs/research/pedoman](docs/research/pedoman).
- Periksa EYD: kata baku, huruf kapital, tanda baca, kata depan, partikel, angka, dan gabungan kata. Saran
  muncul di gelembung, di menu klik kanan, dan di panel, juga saat mengetik.
- Cek Format: membandingkan dokumen dengan pedoman yang dipilih dan menunjukkan tempat yang berbeda, tanpa
  mengubah dokumen.
- Hapus Halaman Kosong: semua halaman kosong disebutkan dalam satu pesan, lalu dihapus setelah Anda setuju.
- Kerangka dengan sampul dan lembar pengesahan menurut pedoman kampus; logo kampus dipilih sekali, lalu diingat.
- Rapikan Daftar Pustaka: inden dan spasi menurut pedoman, sitasi Mendeley, Zotero, dan EndNote tetap tertaut.
- Petakan Ulang untuk dokumen lama, halaman lanskap, ekspor PDF.
- `Normal.dotm` tidak pernah diubah, dan pemasangannya tidak butuh hak admin.

Panduan lengkap: [Cara Pakai](docs/panduan/cara-pakai.html) dan [Cara Menghapus](docs/panduan/cara-menghapus.html).

## Memasang

Butuh Microsoft Word untuk Windows. Pengujian rutin memakai Word Microsoft 365.

SkripsiKit gratis sepenuhnya. Installer siap pakai ada di [Releases](https://github.com/Meghnus/SkripsiKit/releases/latest), versi lama di [Riwayat Rilis](https://meghnus.github.io/SkripsiKit/rilis.html)
dan di [situs SkripsiKit](https://meghnus.github.io/SkripsiKit/):

- `SkripsiKit-Setup.exe`: jalankan, ikuti petunjuknya. Installer belum ditandatangani kode, jadi Windows
  SmartScreen bisa muncul: klik **More info**, lalu **Run anyway**.
- `SkripsiKit-portable.zip`: ekstrak, lalu klik dua kali `install.bat`.

Buka Word, tab **SkripsiKit** muncul. Anda juga bisa membangun sendiri dari kode ini (lihat bagian
Developer).

## Laporan dan permintaan

Laporan masalah dan usulan profil kampus: buka [Issue](../../issues). Sertakan nama kampus, judul dan tahun
pedomannya, serta nomor halaman aturannya.

## Developer

Kebutuhan: Windows, Microsoft Word, Python 3.10 atau lebih baru, dan Inno Setup 6 (`ISCC.exe`) untuk
membuat `Setup.exe`.

```bash
pip install -r requirements-dev.txt
python tools/build.py                          # dist/SkripsiKit.dotm
python tools/run_tests.py                      # semua tes, 20-40 menit, menjalankan Word tersembunyi
python tools/run_tests.py --groups tests/test_pagenum.py
python tools/gen_docs.py                       # panduan dari docs/src
python tools/package.py                        # Setup.exe, zip portabel, zip kode sumber
```

Catatan:

- Selama build, "Trust access to the VBA project object model" (HKCU `AccessVBOM`) dinyalakan sebentar lalu
  dikembalikan. Pemakai tidak pernah membutuhkannya.
- Tes menjalankan Word tersembunyi miliknya sendiri. Jangan jalankan tes selagi Anda bekerja di Word, dan
  jangan jalankan build bersamaan dengan tes.
- Kode VBA hanya ASCII, akhir baris tiap berkas dipertahankan (sebagian besar CRLF), semua teks yang tampil
  lewat `T("kunci")` di `profiles/lang/id.json` dan `en.json`.
- Aturan lain untuk kontributor: [CONTRIBUTING.md](CONTRIBUTING.md).

Sedang dijajaki: versi untuk Word di Mac.

## Lisensi

- **Aplikasi** (installer, `SkripsiKit.dotm`, data pemeriksa EYD yang ikut terpasang, panduan): PolyForm
  Noncommercial 1.0.0 ([LICENSE-APP.txt](LICENSE-APP.txt)). Gratis untuk keperluan nonkomersial (skripsi
  Anda sendiri, belajar, mengajar, riset, kampus) dan boleh dibagikan.
- **Kode sumber** (repositori ini): Lisensi Kode Sumber SkripsiKit 1.1 ([LICENSE](LICENSE)). Boleh dipakai,
  diubah, dan dibagikan ulang secara gratis untuk keperluan nonkomersial, tetapi tidak boleh dijual.
- Penggunaan komersial, termasuk jasa joki, rental, atau jasa format skripsi berbayar, butuh lisensi
  komersial tertulis dari pemegang hak cipta (Meghnus). Ringkasan: [NOTICE.md](NOTICE.md).
- SkripsiKit dibuat untuk merapikan karya Anda sendiri. Perjokian akademik, berbayar maupun gratis,
  melanggar integritas akademik dan tidak boleh memakai SkripsiKit.

Komponen pihak ketiga (VBA-JSON, hunspell-id, SCOWL) tetap memakai lisensinya sendiri; daftarnya di
[NOTICE.md](NOTICE.md).
