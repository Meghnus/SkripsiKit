# Berkontribusi pada SkripsiKit

Terima kasih atas minat Anda. Ada dua jenis kontribusi dengan syarat berbeda.

## 1. Kode (DCO)

Kode SkripsiKit berlisensi GPL-3.0 (berkas `LICENSE`). Setiap commit kode wajib membawa baris

    Signed-off-by: Nama Lengkap <surel@contoh.id>

(`git commit -s`). Dengan baris itu Anda menyatakan setuju dengan
[Developer Certificate of Origin 1.1](https://developercertificate.org/): Anda berhak menyerahkan kontribusi
itu di bawah lisensi proyek.

## 2. Data pemeriksa EYD (`data/eyd/`) — DCO + CLA

Data di `data/eyd/` milik pemegang hak cipta dan berlisensi ganda (GPL-3.0 atau lisensi komersial; lihat
`data/eyd/LICENSE-DATA.md`). Lisensi ganda hanya mungkin bila pemegang hak cipta boleh melisensikan ulang
setiap kontribusi. Karena itu kontribusi pada `data/eyd/` (dan pada `docs/research/eyd/baku-draft.tsv`,
sumber `baku.tsv`) selain `Signed-off-by:` juga wajib menyetujui CLA berikut, dengan menulis baris ini di
deskripsi pull request:

    Saya menyetujui CLA data SkripsiKit di CONTRIBUTING.md.

### CLA data SkripsiKit (Contributor Licence Agreement)

1. Anda menyatakan kontribusi itu karya Anda sendiri, atau Anda berhak menyerahkannya, dan tidak menyalin
   isi KBBI (definisi, contoh), daftar kata pihak lain, atau contoh resmi EYD V.
2. Anda tetap memegang hak cipta atas kontribusi Anda.
3. Anda memberi pemegang hak cipta data SkripsiKit (saat ini Meghnus) lisensi yang abadi, berlaku di seluruh
   dunia, tanpa biaya, tidak eksklusif, dan tidak dapat ditarik untuk memakai, mengubah, menggandakan,
   menyebarkan, dan **melisensikan ulang** kontribusi itu, termasuk di bawah GPL-3.0 dan di bawah lisensi
   komersial.
4. Kontribusi diberikan "apa adanya", tanpa jaminan.

**Pull request yang tidak memenuhi syarat ini (tanpa `Signed-off-by:`, atau tanpa CLA untuk data) tidak
digabungkan.**

## English

**Code:** every commit must carry a `Signed-off-by:` line (`git commit -s`), certifying the
[Developer Certificate of Origin 1.1](https://developercertificate.org/). Code is GPL-3.0.

**EYD data (`data/eyd/`, and `docs/research/eyd/baku-draft.tsv`):** the data is dual-licensed (GPL-3.0 or a
commercial licence from the copyright holder, see `data/eyd/LICENSE-DATA.md`), so besides the sign-off you
must accept the data CLA above by writing "Saya menyetujui CLA data SkripsiKit di CONTRIBUTING.md." in the
pull request description. Under the CLA you keep your copyright and grant the copyright holder of the
SkripsiKit data (currently Meghnus) a perpetual, worldwide, royalty-free, non-exclusive, irrevocable licence
to use, modify, copy, distribute and **relicense** your contribution, including under GPL-3.0 and under a
commercial licence. You confirm the contribution is your own work and copies no KBBI content, third-party
word lists or official EYD V examples. Contributions are given "as is", without warranty.

**Pull requests without the sign-off (or without the CLA for data) are not merged.**
