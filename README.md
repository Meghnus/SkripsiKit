# SkripsiKit

Add-in Microsoft Word (`.dotm`, makro VBA) untuk merapikan format skripsi Indonesia: judul bab, sub-bab,
caption, daftar isi, dan nomor halaman, lewat shortcut atau tab ribbon. Hasilnya dokumen Word biasa; format
tetap ada walau add-in dihapus.

SkripsiKit is a Word global add-in for Indonesian thesis formatting. Source-available, free for noncommercial use (PolyForm Noncommercial 1.0.0).

## Fitur

- Judul: BAB (Heading 1), sub-bab level 2-9, judul non-bab (Kata Pengantar, Daftar Pustaka), subjudul, teks biasa.
- Paragraf isi bertingkat dan poin bernomor (1. / a. / 1)).
- Caption gambar, tabel, lampiran, dan kustom; daftar isi, daftar gambar/tabel/lampiran.
- Generator nomor halaman: Romawi untuk bagian awal, angka mulai BAB I, halaman pertama bab di bawah tengah,
  kanan atas, atau otomatis per bab.
- Setup Dokumen: profil Umum plus 13 profil pedoman kampus; preset penomoran, spasi, margin, caption.
- Petakan Ulang judul untuk dokumen lama (dengan pratinjau), salin/tempel format, ubah format bab.
- Ekspor PDF, bahasa pemeriksa ejaan, dua gaya shortcut (Ctrl dan Alt), tombol matikan/nyalakan (Alt+Shift+0).
- `Normal.dotm` tidak pernah diubah; tidak butuh hak admin.

## Memasang

- **Setup.exe** (`SkripsiKit-Setup.exe`): jalankan, ikuti petunjuk. Pemasang belum ditandatangani kode
  (code signing), jadi Windows SmartScreen bisa muncul: klik **More info**, lalu **Run anyway**.
- **ZIP portabel** (`SkripsiKit-portable.zip`): ekstrak, klik dua kali `install.bat`.

Buka Word; tab **SkripsiKit** akan muncul. Panduan: [cara-pakai](docs/panduan/cara-pakai.html).

## Menghapus

Matikan sementara (Alt+Shift+0), Reset ke Default, atau uninstall total. Lihat
[cara-menghapus](docs/panduan/cara-menghapus.html). Dokumen yang sudah diformat tetap rapi.

## Developer

Requirements: Windows, Microsoft Word (dev machine: Word 2021 x64), Python 3.10+.

```bash
pip install -r requirements-dev.txt
python tools/build.py          # builds dist/SkripsiKit.dotm
python -m pytest tests -q      # full suite (~6 min, drives a hidden Word)
python tools/gen_docs.py       # regenerates docs/panduan/cara-pakai.html from profiles/ and modKeys.bas
python tools/package.py        # dist/SkripsiKit-portable.zip (+ Setup.exe if Inno Setup is installed)
```

Notes:

- The build temporarily enables "Trust access to the VBA project object model" (HKCU `AccessVBOM`) and restores
  it afterwards. End users never need it.
- `SkripsiKit-Setup.exe` needs **Inno Setup 6** (`ISCC.exe`); `python tools/package.py` builds it only when
  ISCC is found, otherwise it prints a notice and produces just the zip.
- Test harness rules (details in `tools/wordsession.py`): every hidden Word must be started through
  `wordsession.start_word()` (crash guard that repairs the VBE7 DEP fault and prevents a visible WER relaunch);
  run only **one Word automation at a time** (never run build and tests in parallel); never kill a Word that is
  not an `/Automation` instance. Tests that start an extra Word are marked `foreign_word` and run first.
- VBA sources are ASCII only with CRLF line endings; non-ASCII text in embedded JSON is written as `\uXXXX`.
- Manual cross-version checks: [tests/manual-checklist.md](tests/manual-checklist.md).

## Roadmap

1. Sub-project 1 (this repository): formatting core.
2. Sub-project 2: rule-based EYD/PUEBI spelling and punctuation checker.
3. Sub-project 3: paid AI features.
4. Ports to LibreOffice, WPS Office, and Google Docs.

## Lisensi

- **Aplikasi** (installer, `SkripsiKit.dotm`, panduan): PolyForm Noncommercial 1.0.0
  ([LICENSE-APP.txt](LICENSE-APP.txt)). Gratis untuk keperluan nonkomersial (skripsi Anda sendiri, belajar,
  mengajar, riset, kampus) dan boleh dibagikan.
- **Kode sumber** (repositori ini / paket Source Code): Lisensi Kode Sumber SkripsiKit ([LICENSE](LICENSE)).
  Boleh dipakai, diubah, dan dibagikan ulang secara gratis untuk keperluan nonkomersial; tidak boleh dijual.
- Penggunaan komersial, termasuk jasa joki, rental, atau jasa format skripsi berbayar, butuh lisensi
  komersial tertulis dari pemegang hak cipta. Ringkasan: [NOTICE.md](NOTICE.md).
- SkripsiKit untuk merapikan karya Anda sendiri. Perjokian akademik, berbayar maupun gratis, melanggar
  integritas akademik dan tidak boleh memakai SkripsiKit.
