# Lisensi data pemeriksa EYD SkripsiKit

Berkas-berkas berikut di `data/eyd/` adalah data milik sendiri:

- `rules.json`
- `baku.tsv`, `gabungan.tsv`
- `kata-depan.tsv`, `terikat.tsv`, `pun.tsv`, `singkatan.tsv`, `singkatan-titik.tsv`, `satuan.tsv`,
  `gelar.tsv`, `fungsi.tsv`, `bangsa-bahasa.tsv`, `hari-bulan.tsv`, `penghubung.tsv`, `pustaka-judul.tsv`,
  `konsonan.tsv`, `urutan.tsv`, `angka-konteks.tsv`
- `src/gabungan-aturan.tsv`, `src/gabungan-tangan.tsv`, `src/turun.tsv`, `src/keluarkan.tsv`
- `SUMBER.md` dan berkas ini

Copyright (c) 2026 Meghnus

Berkas-berkas di atas boleh dipakai dengan salah satu dari dua lisensi berikut, sesuai pilihan pemakai:

1. **PolyForm Noncommercial License 1.0.0**, teksnya ada di berkas `LICENSE-APP.txt` di akar repositori (ringkasan
   di `NOTICE.md`): hanya untuk tujuan nonkomersial; atau
2. **lisensi komersial** dari pemegang hak cipta. Hubungi pemegang hak cipta untuk syaratnya.

Setiap berkas data milik sendiri mencantumkan hal ini di kepalanya (baris `#` pada TSV, kunci `licence`
pada `rules.json`).

**Isi KBBI tidak disertakan.** Data hanya mencatat status baku/tidak baku suatu kata menurut pengecekan
manual dan tautan ke entri KBBI Daring (`https://kbbi.kemendikdasmen.go.id/entri/<kata>`). Tidak ada definisi,
contoh, atau isi entri KBBI lain yang disalin. Kaidah EYD Edisi V diimplementasikan dengan kata-kata sendiri;
contoh resmi EYD V tidak disalin sebagai korpus atau contoh data.

**Berkas pihak ketiga tetap memakai lisensinya sendiri** dan tidak termasuk lisensi ganda di atas:

| Berkas | Asal | Lisensi | Teks lisensi |
|---|---|---|---|
| `id_ID.dic`, `id_ID.aff` | hunspell-id (repositori kamus LibreOffice) | LGPL-3.0 | `LICENSE-hunspell-id.txt` |
| `en_US.txt` | diturunkan dari SCOWL | lisensi SCOWL | `LICENSE-SCOWL.txt` |

Asal, versi, dan sidik sha256 semua berkas ada di `SUMBER.md`. Kontribusi pada data memerlukan CLA; lihat
`CONTRIBUTING.md` di akar repositori.

## English

The files listed above are Copyright (c) 2026 Meghnus. You may use them under the PolyForm Noncommercial
License 1.0.0 (text in the repository `LICENSE-APP.txt`, noncommercial purposes only) or under a commercial licence
from the copyright holder. KBBI content is not included: the data holds only a standard/non-standard
status per word and a link to the KBBI Daring entry, never a definition or other entry text. Third-party
files keep their own licences and are not covered by the dual licence: `id_ID.dic` and `id_ID.aff`
(hunspell-id, LGPL-3.0, see `LICENSE-hunspell-id.txt`) and `en_US.txt` (derived from SCOWL, see
`LICENSE-SCOWL.txt`). Sources, versions and sha256 checksums are in `SUMBER.md`. Contributions to the data
require the CLA described in the repository `CONTRIBUTING.md`.
