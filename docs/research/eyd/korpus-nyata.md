# Korpus skripsi nyata (uji negatif EYD, P5a)

Belum ada korpus. Berkas ini ditulis ulang oleh `python tools/eyd_nyata.py record` setelah pemilik
menyerahkan folder `.docx` dan berkas izin (Task 36 langkah 5).

Alur:

1. `python tools/eyd_nyata.py intake --src <folder pemilik> --out <folder kerja di luar repo> --izin <berkas izin> [--ganti <tsv>]`
   (folder kerja yang disarankan: `%LOCALAPPDATA%\SkripsiKit-dev\eyd-nyata-<tanggal>`).
2. Pemilik membaca `<out>/kandidat-nama.txt`, menambahkan nama ke TSV `--ganti` (`asli<TAB>pengganti`),
   lalu intake dijalankan lagi sampai pemilik menyatakan salinan sudah anonim.
3. `python tools/eyd_nyata.py record --out <folder kerja>` menulis berkas ini: sumber dan izin, tabel per
   berkas (hash pendek, kata terperiksa, jumlah penggantian), dan total (minimal 30.000 kata terperiksa).

Teks tidak disimpan di repo; salinan teranonim ada di folder kerja pemilik/pengembang.
