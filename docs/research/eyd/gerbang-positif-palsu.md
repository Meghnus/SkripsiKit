# Gerbang positif palsu per aturan (P5b, P7)

Dicatat 2026-10-31 (Task 37, fase 1) dengan `python tools/eyd_gate.py --lang-report --report-json <berkas>`.
Gerbang: setiap aturan kategori A, sendiri-sendiri (bukan agregat), paling banyak 1 positif palsu per
1.000 kata pada korpus bersih dan pada korpus skripsi nyata. Aturan A yang melanggar diturunkan ke B
(`category: "B"` + `demoted`). Untuk aturan B laju ini target, bukan gerbang.

## Korpus bersih

- Letak: `tests/eyd/bersih/bersih-01 ... bersih-19*.txt`, 19 berkas, 655 paragraf diperiksa (ditambah 3
  paragraf abstrak berbahasa Inggris yang hanya dipakai uji bahasa).
- Ukuran: **20.981 kata** (hitungan mesin: token kata `SK_EYD_Tokens` pada paragraf yang diperiksa).
- Isi: tulisan sendiri bergaya skripsi dari 19 bidang (pendidikan, ekonomi, kesehatan, pertanian, hukum,
  komunikasi dakwah, informatika, psikologi, PAI, lingkungan, bahasa, manajemen, teknik sipil, sejarah,
  farmasi, pariwisata, statistika, sosiologi, akuntansi): bab pendahuluan, kajian pustaka, metode, hasil,
  pembahasan, simpulan, judul bab dan subbab, butir rincian, angka, persentase, rupiah, desimal, sitasi
  (nama, tahun), kutipan wawancara, istilah asing bercetak miring.
- Lisensi: setiap berkas punya `LICENSE-<nama>.txt`: © 2026 Meghnus, PolyForm Noncommercial 1.0.0 atau lisensi komersial dari
  pemilik (`data/eyd/LICENSE-DATA.md`); sumber: tulisan asli, tanpa URL sumber. Tidak ada teks berlisensi
  terbuka yang dipakai, tidak ada skripsi nyata, contoh EYD, atau data KBBI. Tempat, lembaga, tokoh, data,
  dan rujukan fiktif.
- Format: baris `#` = komentar; `== ` = judul (zona judul); `- ` = butir (zona poin); `[ket] ` = keterangan;
  `[en] ` = paragraf Inggris (dilewati seperti lapisan dokumen); `*...*` = cetak miring (temuan
  `cekMiring` di dalamnya dibuang, seperti lapisan dokumen).
- Cara periksa: satu `SK_EYD_CheckBatch` per berkas (urutan paragraf dan zona dipertahankan), pengaturan
  bawaan (tanpa Saran lanjutan, jadi aturan C tidak tampil).

Sebelum diukur, teks diperiksa sendiri dan enam kesalahan tulis yang benar-benar salah dibetulkan (bukan
karena temuan pemeriksa): *pondasi* jadi *fondasi*, *akses negatif* jadi *ekses negatif*, *leaflet* jadi
*selebaran*, *curhat* jadi *berbagi cerita*, *obrolan* jadi *percakapan*, dan nama model berbahasa Inggris
diberi cetak miring.

### Hasil per aturan (akhir, sesudah perubahan data di bawah)

Semua aturan A: 0 temuan, 0,00 per 1.000 kata, **lulus** (KT-08, KT-09, KT-10, KT-11, KT-02, LX-A, KD-01,
KT-06, PR-02, SA-04a, SA-04b, SA-05, MF-02, US-01, US-03, HK-11, HK-13, HK-20, AB-03, AB-07, AB-08, TT-06,
TT-10, TK-02, TK-05, SP-01, SP-02, SP-03, SP-04, TKR-01). Tidak ada aturan yang diturunkan.

| Aturan | Kat. | Temuan | Positif palsu | Per 1.000 kata | Catatan |
|---|---|---:|---:|---:|---|
| US-03 | A | 0 (sebelum: 11) | 0 (sebelum: 11) | 0,00 (sebelum: 0,53) | lulus juga sebelum perbaikan; 11 temuan itu semuanya kategori B |
| TK-01 | B | 8 | 8 | 0,38 | target; lihat di bawah |
| TK-04 | B | 3 | 3 | 0,14 | target; lihat di bawah |
| aturan B lain | B | 0 | 0 | 0,00 | termasuk LX-R, KT-01, AB-01, HM-03, LX-K, US-08 |

Laju KT-01 korpus bersih (F54): 0 temuan, 0,00 per 1.000 kata (168 konteks "di + kata huruf kecil"; tidak ada kata yang perlu masuk `kt01Bukan`).

### Laju yang diminta (bawaan dari tugas sebelumnya)

| Aturan | Temuan | Per 1.000 kata | Paparan di korpus bersih |
|---|---:|---:|---|
| KT-01 (B) | 0 | 0,00 | 168 konteks *di* + kata huruf kecil, 43 konteks *ke* + kata |
| KT-02 (A), bentuk dua huruf | 0 | 0,00 | `terikat.tsv` hanya memuat *ko* (B); *in*, *de*, *bi* tidak ada di daftar sehingga tidak bisa salah. Korpus memuat satu token *in* (dalam *in vitro*, bercetak miring, tidak ditandai) dan tidak ada *ko*/*de*/*bi*; paparan terlalu kecil untuk menilai *ko*, ukur lagi di korpus nyata |
| AB-01 (B) | 0 | 0,00 | 13 konteks angka kecil + kata, semuanya satuan (*6 mililiter*) atau deret (*4 dan 8*) |
| HM-03 (B) | 0 | 0,00 | 6 rentang miring; tidak ada kata Indonesia yang dianggap Inggris. Kelemahan yang diketahui (HM-03 tidak menandai kata asing yang tidak ada di daftar Inggris) adalah soal kata yang terlewat, tidak terukur di korpus bersih |
| LX-R (B) | 0 | 0,00 | korpus bersih memakai ragam baku |

## Perubahan data

1. **US-03: kata baku yang memang ditulis kw dilewati.** Pada korpus bersih US-03 menandai *dakwah* (10
   kali, saran *dakuah*) dan *pendakwah* (1 kali, saran *pendakuah*) di `bersih-06-komunikasi.txt`: 11 temuan,
   0,53 per 1.000 kata, semuanya kategori B karena sarannya tidak dikenal leksikon. Laju itu masih di bawah
   gerbang, tetapi skripsi komunikasi dakwah atau PAI memakai *dakwah* dan *takwa* puluhan kali, dan kedua kata
   itu baku. Perubahan: predikat US-03 mendapat `"notLike": ["*dakwa*", "*takwa*", "*takwil*", "*takwim*"]`.
   `*dakwa*` menutup keluarga *dakwah* (*pendakwah*, *berdakwah*) dan keluarga *dakwa* yang dipakai skripsi
   hukum pidana (*terdakwa*, *dakwaan*, *didakwa*, *mendakwa*; hasil tinjauan, tidak ada di korpus bersih);
   `*takwa*` menutup *ketakwaan*, *bertakwa*; *takwil* dan *takwim* juga serapan Arab yang baku. Tidak ada
   kesalahan qu→ku yang sungguhan (*kualitas*, *kuantitas*, *kuitansi*, *frekuensi*, *kuesioner*, ...) yang
   mengandung pola itu. Sesudahnya: 0 temuan. Ini perbaikan data, bukan penurunan kategori; US-03 tetap A.
   Baris regresi (`tests/eyd/korpus/leksikal.tsv`, `neg:US-03`):
   - Komunitas itu menyiarkan konten dakwah setiap pekan.
   - Para pendakwah muda aktif berdialog dengan pengikutnya.
   - Program itu menumbuhkan ketakwaan siswa madrasah.
   - Guru mengajak siswa bertakwa sejak dini.
   - Terdakwa mengajukan banding atas putusan itu.
   - Hakim membacakan dakwaan kepada terdakwa di ruang sidang.
   - Ulama itu menulis takwil atas ayat tersebut.

   Kata lain yang baku dan mengandung kw (*bakwan*, *kwetiau*, *taekwondo*, *kwartir*) ditambahkan ke `notLike`
   sesudah tinjauan pemilik 2026-11-26: KBBI V mencatat keempatnya sebagai bentuk baku, sedangkan *kuetiau* dan
   *kuartir* (yang ada di leksikon) adalah bentuk tidak baku. Baris regresinya ada di akhir `leksikal.tsv`.
2. Tidak ada `turun.tsv` baru (LX-A tanpa positif palsu), tidak ada tambahan `kt01Bukan` (KT-01 tanpa
   temuan), LX-R tetap menyala bawaan.

## Positif palsu aturan B yang masih ada (target, bukan gerbang)

Keduanya di bawah 1 per 1.000 kata. Memperbaikinya butuh perubahan mesin (native TK01, pola TK-04), bukan
data, jadi dicatat untuk perbaikan berikutnya dan tidak dijadikan baris korpus yang membekukan perilaku salah.

- **TK-01, 8 temuan (0,38).** Unsur rincian yang sendiri berisi *dan*/*atau*, dalam rincian yang ditutup
  *serta*, dianggap rincian tiga unsur: "... yaitu pengetahuan keuangan dasar, tabungan dan pinjaman,
  asuransi, serta investasi." (saran *tabungan,*). Pola yang sama: *keamanan dan keselamatan konsumen*,
  *keguruan dan ilmu pendidikan*, *sikap dan perilaku masyarakat*, *informasi dan komunikasi*. Tiga lainnya:
  "... adalah orang tua, diikuti teman sebaya dan dosen pembimbing.", "... dengan rumusan yang berbeda,
  biasanya disertai simpulan atau saran.", "... bekerja sebagai karyawan atau pegawai, dan tinggal di ...".
  Usul: TK01 melewati *dan*/*atau* bila kalimat itu masih memuat *serta* atau *, dan* sesudahnya.
- **TK-04, 3 temuan (0,14).** Koma sesudah penghubung antarkalimat di awal kalimat dianggap koma sebelum anak
  kalimat: "Sebaliknya, apabila guru hanya menyuruh tanpa memberi contoh, siswa ...", "Akan tetapi, apabila
  penyedia platform mengelola ...". Usul: lewati bila token sebelum koma adalah kata di awal kalimat atau
  penghubung antarkalimat (*akan tetapi*, *namun*, *sebaliknya*, *selain itu*). `notBefore` hanya menerima satu
  urutan, jadi ini perlu perubahan mesin kecil.

## Bahasa (P2)

Ambang `englishRatio` 0,6 dan `shortParaWords` 8 (disetel dengan pemindai ringan) diperiksa pada korpus
bersih dengan pemindai yang sama (`SK_EYD_LangProbe`, hitungan kata di luar cetak miring):

- Panggilan: 426 paragraf Indonesia dipanggil `id`, 229 paragraf pendek (judul, butir) dipanggil `?`, 3
  paragraf Inggris dipanggil `en`; **0 salah panggil**.
- Porsi kata Inggris tertinggi pada paragraf Indonesia yang cukup panjang untuk dipanggil: 0,028; terendah pada
  paragraf Inggris: 0,754. Ambang 0,6 punya jarak lebar di kedua sisi, jadi nilainya tidak diubah.
- Mulai dingin di PC pengembang (ms, waktu dinding termasuk panggilan COM, sesudah `SK_EYD_Reload`): data
  dan aturan 488; daftar Inggris (`en_US.txt`) 145; probe hangat 2.

## Korpus nyata

Belum ada: langkah 5 Task 36 (pemilik menyerahkan berkas) dan putusan Task 38 (`verdicts.json`) belum terjadi.
Jalur `--nyata`/`--verdicts`/`--apply`/`--lang-report` diuji dengan dokumen fiktif
(`tests/test_eyd_clean.py::test_real_corpus_path_on_fixture`): laporan JSON dan keluaran konsol tidak pernah
memuat kalimat dokumen; teks nyata hanya ditulis ke folder kerja (`gate-findings.json` dengan konteks 60
karakter untuk tinjauan pemilik, `bahasa.tsv`).

Laju LX-R korpus nyata (P7): belum diukur

Cara menilai korpus nyata (perbaikan tinjauan Task 37):

- Positif palsu = temuan yang diberi putusan "salah". Temuan tanpa putusan dihitung per aturan (kolom
  "Belum dinilai"). Aturan A dengan temuan tanpa putusan berstatus **BELUM DINILAI**, tidak pernah "lulus";
  lajunya hanya batas bawah. Aturan A yang batas bawahnya pun di atas 1 per 1.000 kata langsung GAGAL.
- Laju yang dibandingkan dengan gerbang adalah laju tanpa pembulatan; pembulatan hanya untuk tampilan.
- Korpus dengan 0 kata adalah galat, bukan lulus.
- Putusan yang tidak cocok dengan temuan sekarang (id `sha8:story:mulai:aturan` bergeser karena mesin atau
  data berubah sesudah tinjauan) dihitung dan diperingatkan; putusan itu tidak dipakai, jadi temuannya
  kembali "belum dinilai".
- Berkas yang pemeriksaannya gagal atau tidak lengkap (`SK_EYD_CheckDoc` null atau `complete` false)
  menghentikan gerbang dengan sha8 berkas itu; katanya tidak pernah dihitung.
- Kode keluar 1 bila ada aturan A yang GAGAL, atau (dengan `--verdicts`) BELUM DINILAI.
- Penyebut (kata) dihitung pada paragraf yang tidak dilewati; kata di dalam kutipan sebaris di paragraf
  biasa ikut dihitung walaupun temuannya dibuang. Ini sedikit melonggarkan laju dan dipilih dengan sadar
  (hitungan sama dengan `catatan.json` Task 36).
- LX-R adalah aturan B, jadi tinjauan Task 38 bagian 2 harus juga memuat temuan LX-R; tanpa itu P7 tidak
  bisa diputuskan (pengendali mengubah brief Task 38).
- `--apply` mencetak baris templat untuk temuan nyata dengan teks temuan dipotong paling banyak 40 karakter.

Fase 2 (sesudah keduanya ada):

```
python tools/eyd_gate.py --nyata "<out>" --verdicts "<out>\verdicts.json" --apply --lang-report --report-json "<out>\gerbang.json"
set SK_EYD_NYATA=<out>
python tools/run_tests.py --groups "tests/test_eyd_clean.py" "tests/test_eyd_korpus.py" -n 1
```

Lalu perbarui dokumen ini: tabel per aturan untuk korpus nyata, setiap penurunan dengan angkanya, baris
`Laju LX-R korpus nyata (P7): <laju> per 1.000 kata`, dan nilai `englishRatio`/`shortParaWords` bila
`bahasa.tsv` menunjukkan salah panggil. Contoh kalimat untuk dokumen ini dan baris korpus selalu ditulis
ulang sendiri, tidak pernah kalimat dari korpus nyata.
