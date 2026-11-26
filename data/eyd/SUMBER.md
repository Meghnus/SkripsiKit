# Sumber data pemeriksa EYD

Berkas ini mencatat asal setiap berkas di `data/eyd/`, versinya, sidik sha256 berkas pihak ketiga, dan
lisensinya. Lisensi data milik sendiri ada di `LICENSE-DATA.md`.

## Data milik sendiri (© Meghnus, PolyForm Noncommercial 1.0.0 atau lisensi komersial)

| Berkas | Asal | Cara dibuat |
|---|---|---|
| `baku.tsv` | `docs/research/eyd/baku-draft.tsv` | DIBUAT OTOMATIS: `python tools/eyd_data.py build`. Jangan disunting tangan. Kolom `sumber` = `id` baris draf. |
| `gabungan.tsv` | `docs/research/eyd/baku-draft.tsv` + `src/gabungan-tangan.tsv` | DIBUAT OTOMATIS oleh `build`. Baris tulisan tangan ada di `src/gabungan-tangan.tsv` (`sumber = manual:<id aturan>`). |
| `src/gabungan-aturan.tsv` | katalog aturan KT-08/09/10/11 | ditulis tangan: satu baris per baris draf `jenis=gabungan` |
| `src/gabungan-tangan.tsv` | contoh kaidah KT-09/KT-10 di katalog | ditulis tangan |
| `src/turun.tsv` | gerbang positif palsu (P5) | ditulis tangan; penurunan kata ke B |
| `src/keluarkan.tsv` | korpus skripsi nyata (P5a), putusan pengendali | ditulis tangan: `id` baris draf yang tidak pernah dikirim + alasan (mis. KB0326 *pada hal*) |
| `kata-depan.tsv`, `terikat.tsv`, `pun.tsv`, `singkatan.tsv`, `singkatan-titik.tsv`, `satuan.tsv`, `gelar.tsv`, `fungsi.tsv`, `bangsa-bahasa.tsv`, `hari-bulan.tsv`, `penghubung.tsv`, `konsonan.tsv`, `urutan.tsv`, `angka-konteks.tsv` | kaidah EYD Edisi V, https://ejaan.kemendikdasmen.go.id/eyd/ (bagian per berkas di baris `# sumber:`) | ditulis sendiri dari kaidah; bukan salinan daftar orang lain |
| `pustaka-judul.tsv` | keputusan pemilik (rancangan §10.13) | ditulis sendiri |

KBBI: data hanya memuat status baku/tidak baku (kolom `kbbi` = `ya` bila KBBI VI menyebut kata itu "bentuk
tidak baku dari" bentuk bakunya) dan tautan `https://kbbi.kemendikdasmen.go.id/entri/<kata>`. Tidak ada
definisi atau isi entri KBBI yang disalin. Pengecekan dilakukan per kata, manual, lewat aplikasi KBBI VI.

Tidak dipakai: tesaurus `th_id_ID`, data KBBI, Kateglo/Sastrawi, Wiktionary.

## Data pihak ketiga

Diunduh hanya dari sumber resmi oleh `python tools/eyd_data.py fetch` (khusus pengembang, butuh internet).
`fetch` memeriksa sha256 tiap unduhan terhadap nilai yang dipatok di `tools/eyd_data.py` sebelum menulis
apa pun, dan tidak pernah menjalankan isi unduhan. Berkas dikirim apa adanya dengan lisensinya sendiri.

- `id_ID.dic`, `id_ID.aff`: hunspell-id dari repositori kamus LibreOffice, disalin tanpa perubahan.
  Lisensi LGPL-3.0, teks lengkap di `LICENSE-hunspell-id.txt`.
- `en_US.txt`: diturunkan dari SCOWL: daftar `english-words` dan `american-words` ukuran 10, 20, 35, 40 dan
  50 (en_US ukuran 50, tanpa daftar varian, tanpa daftar khusus), hanya kata yang seluruhnya huruf kecil a–z
  (nama diri, posesif `'s` dan kata berdiakritik dibuang), diurutkan, satu kata per baris, UTF-8, LF.
  Lisensi SCOWL (permisif), teks di `LICENSE-SCOWL.txt`.

<!-- fetch:begin (ditulis oleh tools/eyd_data.py fetch) -->

| Berkas | sha256 | Sumber (URL, versi) | Lisensi |
|---|---|---|---|
| `id_ID.dic` | 775ff17a52801f3d2ee80120952fb44cc9bac6c3cf61740de775e439851a5803 | https://raw.githubusercontent.com/LibreOffice/dictionaries/40580c5dbb5b06fbf402b5864e736527b05cd2f5/id/id_ID.dic (commit `40580c5dbb5b06fbf402b5864e736527b05cd2f5`) | LGPL-3.0 |
| `id_ID.aff` | c625d5b237a489c452cf1f9c666600103e8093667dff89e7030a24217995dc79 | https://raw.githubusercontent.com/LibreOffice/dictionaries/40580c5dbb5b06fbf402b5864e736527b05cd2f5/id/id_ID.aff (commit `40580c5dbb5b06fbf402b5864e736527b05cd2f5`) | LGPL-3.0 |
| `en_US.txt` | 6dc6cc302ed4453fe306b1d6fcc27016235409d9a80c62a2ab6146566329c716 | https://downloads.sourceforge.net/wordlist/scowl-2020.12.07.tar.gz (SCOWL 2020.12.07, sha256 arsip 5587667caa20c4891390c2d42dbb4d5c4c3f41bee77af1457ece3ba23fb859cc) | lisensi SCOWL |
| `LICENSE-hunspell-id.txt` | 893dfedf2d41b0a723ac7e6bb16f6b28b6ecba1636f35c7ee810e33334fa038a | README-dict.adoc + LICENSE-dict, commit `40580c5dbb5b06fbf402b5864e736527b05cd2f5` | - |
| `LICENSE-SCOWL.txt` | c36263eb5eb5d800e741e165292218585bc353d10f3754a2f6037b9d33e0938f | berkas `Copyright` di arsip SCOWL 2020.12.07 | - |

Repositori hunspell-id di LibreOffice: https://github.com/LibreOffice/dictionaries (folder `id/`, commit `40580c5dbb5b06fbf402b5864e736527b05cd2f5`, pesan "id: sync dictionaries to version v2.3.0 (2022.09.21)").

<!-- fetch:end -->
