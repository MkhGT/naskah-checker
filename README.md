# Pemeriksa Naskah JISINTA

Aplikasi web untuk memeriksa apakah naskah `.docx` sudah sesuai dengan template jurnal. Penulis mengunggah naskah,
lalu mendapat laporan per kriteria dan salinan naskah yang diberi komentar Word pada bagian yang perlu diperbaiki.
Naskah asli tidak diubah.

Aturan pemeriksaan dibaca dari `data/rules.json`, yang disusun dari `Template-Final.docx`.

## Menjalankan di komputer sendiri

```bash
pip install -r requirements.txt
python app.py        # buka http://127.0.0.1:5000
```

## Deploy ke server

Aplikasi ini hanya berupa web (Flask), jadi cukup dijalankan dengan gunicorn di belakang nginx atau Apache.

```bash
python3 -m venv venv
venv/bin/pip install -r requirements.txt
venv/bin/gunicorn wsgi:app --workers 2 --bind 127.0.0.1:8000 --timeout 120
```

`--timeout 120` dipasang karena pengecekan Crossref bisa memakan waktu beberapa detik.

Contoh blok nginx:

```nginx
location / {
    proxy_pass http://127.0.0.1:8000;
    proxy_set_header Host $host;
    proxy_set_header X-Forwarded-For $remote_addr;
    client_max_body_size 11m;
}
```

Pengaturan lewat environment variable:

| Variabel | Fungsi | Bawaan |
|---|---|---|
| `TEMPLATE_URL` | alamat unduhan template, tampil di kotak "Belum punya template?" pada halaman upload | kosong (tautan nonaktif) |
| `RETENTION_MINUTES` | lama naskah dan hasil disimpan di server | 30 |
| `JOBS_DIR` | folder penyimpanan sementara | `instance/jobs` |
| `CROSSREF_ENABLED` | `0` untuk mematikan verifikasi Crossref | `1` |
| `CROSSREF_MAILTO` | email untuk antrean "polite" Crossref | kosong |
| `FLASK_DEBUG` | `1` hanya untuk pengembangan lokal | `0` |

Folder `tests/` dan `tools/` dipakai untuk pengujian dan penelitian, tidak dibutuhkan di server.

## Alamat template

Tautan template di halaman upload bisa diisi dengan dua cara: set `TEMPLATE_URL`, atau ubah langsung bagian
`tpl-box` di `templates/index.html`.

## Struktur

| Modul | Berkas | Tugas |
|---|---|---|
| M1 | `checker/m1_upload.py` | validasi unggahan (ekstensi, isi zip, ukuran, makro, ukuran desimal), pengenalan aplikasi pembuat, penghapusan berkas |
| M2 | `checker/m2_parser.py`, `checker/tablegeom.py` | membaca paragraf, heading, tabel (baris, kolom, lebar, border, merge), gambar, caption, section, header/footer, abstrak, kata kunci, referensi |
| M3 | `checker/m3_rules.py`, `checker/m3_layout.py` | memeriksa kriteria 1-16 berdasarkan `rules.json` (`m3_layout.py` khusus header/footer) |
| M4 | `checker/m4_citations.py` | sitasi dan daftar pustaka (kriteria 17) |
| M5 | `checker/m5_crossref.py` | mencocokkan referensi dengan Crossref |
| M6 | `checker/m6_annotate.py` | menulis komentar Word pada salinan naskah |
| M7 | `checker/m7_report.py` | menyusun laporan JSON |
| Web | `app.py`, `templates/`, `static/` | halaman upload, laporan, unduhan |

## Kriteria pemeriksaan

| | Kriteria | Yang diperiksa |
|---|---|---|
| **A. Pengaturan dokumen** | | |
| K01 | Pengaturan dokumen | gabungan: kertas A4; margin 2,5 / 2 / 2,5 / 2 cm (atas / bawah / kiri / kanan); bagian identitas 1 kolom dan isi sesuai `body_columns`; maks. 12 (orisinal) / 16 (review) halaman. Semua section. Tiap bagian punya `severity` sendiri (batas halaman = peringatan) |
| **B. Identitas dokumen** | | |
| K02 | Header halaman pertama | tabel 1x2 border penuh, total 6,50", kolom 2,32" (logo) + 4,18"; tinggi baris minimal 0,81"; teks JURNAL INFORMATIKA DAN SISTEM INFORMASI UNTIRTA Cambria 14 pt tebal, tengah horizontal dan vertikal; opsi Different First Page aktif |
| K03 | Footer halaman pertama | tabel 1x2 border penuh, total 6,50", kolom 6,00" kosong + 0,50" berisi field PAGE rata kanan |
| K04 | Header halaman genap | tabel 1x3 border penuh, total 6,50", Cambria 10 pt; 4,00" (justify) `JISINTA: Jurnal Informatika dan Sistem Informasi UNTIRTA`, 1,25" (kanan) `E-ISSN 3163-7434`, 1,25" (kanan) `P-ISSN`; opsi Different Odd & Even aktif |
| K05 | Footer halaman genap | tabel 1x2 border penuh, total 6,50"; kolom 6,00" Cambria 8 pt berisi 2 paragraf (judul artikel tebal, daftar penulis) + kolom 0,50" field PAGE rata kanan dan tengah vertikal |
| K06 | Header halaman ganjil | Quattrocento Sans 9 pt justify; hanya border bawah 2,25 pt (tanpa atas/kiri/kanan); memuat kata JISINTA |
| K07 | Footer halaman ganjil | sama dengan footer halaman pertama |
| K08 | Judul | Cambria 16 pt, tebal, tengah, spasi sesudah 6 pt; maks. 15 kata; tanpa kata terlarang |
| K09 | Penulis dan afiliasi | penulis Cambria 10 pt, afiliasi Cambria 9 pt, tengah, spasi sesudah 6 pt; penanda angka cocok |
| K10 | Tabel informasi artikel | tabel 4x2 border penuh, kolom 1,80" + 4,70", seluruh isi Cambria 10 pt spasi 1,15; baris 1 label tebal `Informasi Artikel` / `ABSTRAK`; baris 2-3 kiri diawali `Riwayat Artikel` / `Kata Kunci` (3-5 kata kunci urut abjad, tanpa dan/dari, tanpa bentuk jamak); kanan baris 2-3 digabung untuk abstrak (justify, 100-250 kata, tanpa sitasi); baris 4 digabung 2 kolom untuk Penulis Korespondensi (nama, afiliasi/instansi, email per baris) |
| **C. Isi dokumen** | | |
| K11 | Struktur IMRaD | bagian wajib dan urutannya; bagian lain (mis. Tinjauan Pustaka) tidak dianggap sesuai |
| K12 | Format subjudul | nomor rata di 0, teks menjorok 0,25 in (gantung 0,25 in); spasi H1 6/6, H2 6/3, H3 6/2 pt; tebal/kapital per level |
| K13 | Format paragraf isi | Cambria 10 pt, spasi 1,15; indentasi 1,27 cm, rata kiri-kanan, istilah asing miring (naskah berbahasa Indonesia); tanpa spasi ganda dan tanpa baris kosong (Enter) di antara paragraf |
| K14 | Jumlah paragraf Pendahuluan | 3-6 |
| K15 | Caption, posisi, perataan gambar/tabel, isi tabel | caption tabel di atas, gambar di bawah, tengah, 8 pt; isi tabel Cambria 8 pt rata tengah, baris pertama tebal |
| K16 | Gambar dan tabel disitasi | dirujuk di teks |
| **D. Referensi** | | |
| K17 | Sitasi, daftar pustaka IEEE, Crossref | M4 + M5 |

Ambang dan istilah tiap kriteria ada di `params` pada `data/rules.json`, jadi bisa diubah tanpa menyentuh kode.

Catatan:
- K01: template contoh hanya punya satu section satu kolom, jadi jumlah kolom isi tidak bisa dibaca dari template.
  Nilai `body_columns` (di `params.columns.params`) mengikuti kebijakan jurnal.
- K12: "left 0 hanging 0,25 in" dibaca sebagai nomor rata di 0 dan teks menjorok 0,25 in, sama seperti template.
- Pembagian kriteria ke kelompok A-D adalah rancangan sendiri karena isi Tabel 3.3 asli tidak tersedia. Sesuaikan
  `rules.json` bila tabel aslinya berbeda.

## Pemeriksaan header/footer (K02-K07)

Setiap wilayah punya kriteria sendiri dan satu fungsi (`check_hf_region` di `checker/m3_layout.py`) yang membaca
`params` masing-masing di `rules.json`.

- `table`: jumlah baris/kolom, lebar total dan lebar tiap kolom (inci), `min_row_in` (tinggi baris minimal), dan
  `full_borders` (semua sisi sel bergaris, termasuk border yang berasal dari style tabel). Toleransi lebar:
  `width_tolerance_in` (bawaan 0,02").
- `cells`: aturan per kolom pada baris pertama: `text`, `font`, `size_pt`, `bold`, `alignment`, `valign`, `empty`,
  `page_field`, `paragraphs`, `logo`. `cell_defaults` berlaku untuk semua kolom.
- `article_lines` (K05): paragraf 1 harus sama dengan judul artikel (tebal) dan paragraf 2 memuat semua nama penulis.
- `paragraph` (K06): header berupa paragraf biasa; `bottom_border_pt` dibandingkan dengan `w:sz` (seperdelapan poin).
- `require_flag`: `different_first` (K02) dan `odd_even` (K04). Hanya header/footer section pertama yang dibaca.

## Pemeriksaan tabel informasi artikel (K10)

Tabel awal naskah yang baris pertamanya memuat "Informasi Artikel" atau "Abstrak" dianggap tabel informasi artikel.
Selain bentuk tabel (`params.table`), K10 memeriksa abstrak, kata kunci, dan penulis korespondensi.

- Merge: kolom kanan baris 2-3 harus digabung vertikal, baris 4 harus digabung dua kolom.
- Font, ukuran, dan spasi baris diperiksa untuk seluruh isi tabel, bukan per elemen. Abstrak dan kata kunci hanya
  diperiksa perataannya (`params.abstract.format`, `params.keywords.format`).
- Kata kunci bentuk jamak (`forbid_plural`) dideteksi dengan heuristik: kata ulang (data-data), awalan "para", dan
  bentuk jamak Inggris (networks). Hasilnya peringatan dan bisa keliru. Kata yang memang berakhiran s (mis. bayes, means) didaftarkan di `params.keywords.plural_exceptions` pada `rules.json`.
- Abstrak, kata kunci, "Informasi Artikel", dan "Penulis Korespondensi" yang berada di luar tabel tetap diberi
  temuan sendiri dengan lokasi paragraf, di samping temuan tabel tidak ditemukan.
- Penulis korespondensi ditulis per baris: label, lalu nama, afiliasi/instansi, dan email (`corresponding.lines`).
  Bila isinya tidak perlu diperiksa tetapi barisnya tetap wajib ada, set `corresponding.check_content` ke `false`: email, format per baris, dan teks bawaan template tidak diperiksa, sedangkan keberadaan label, letak di dalam tabel, dan bentuk baris 4 (digabung dua kolom) tetap diperiksa.
- K15: isi tabel di luar kotak identitas diperiksa lewat `table_content` (font, ukuran, perataan, `header_bold` untuk baris pertama).
- K13: `blank_space` memeriksa spasi ganda di dalam paragraf dan baris kosong (Enter) di antara paragraf. Baris kosong
  yang memuat jeda halaman, akhir section, atau tepat setelah tabel diabaikan. Komentar baris kosong dipasang pada
  paragraf tepat sebelumnya.
- Tiap pemeriksaan bisa dimatikan dari `rules.json` tanpa mengubah kode.

## Penempatan komentar Word (M6)

- Temuan yang punya lokasi dipasang pada paragraf itu; beberapa temuan pada satu paragraf digabung menjadi satu komentar.
- Temuan tanpa lokasi dipasang pada paragraf tujuan menurut jenis pemeriksanya (`default_anchors` di `m6_annotate.py`),
  satu komentar per kriteria:

| Kriteria | Tempat komentar |
|---|---|
| K01 kertas, margin | paragraf pertama section yang salah |
| K01 kolom | judul Pendahuluan (atau judul naskah) |
| K01 batas halaman | paragraf terakhir naskah |
| K02-K07 header/footer | paragraf pertama naskah, dengan catatan bahwa Word tidak mendukung komentar di header/footer |
| K08 judul, K09 penulis | judul / baris penulis; penulis hilang: judul |
| K10 tabel informasi artikel | sel yang bersangkutan (label, ABSTRAK, Kata Kunci, Penulis Korespondensi, atau sel pertama untuk bentuk/lebar/border tabel); tabel hilang: afiliasi terakhir |
| K11 struktur | judul bagian wajib berikutnya (tempat bagian hilang disisipkan); urutan salah: judul pertama yang tertukar |
| K12-K16 | paragraf, judul, atau caption yang bermasalah |
| K14 Pendahuluan hilang | judul bagian pertama |
| K17 referensi | judul Referensi atau entri yang bersangkutan; tanpa judul: paragraf terakhir |

- Paragraf kosong tidak bisa diberi komentar, jadi komentarnya dipindah ke paragraf bertulisan terdekat.

## Istilah asing dicetak miring (bagian K13)

Hanya berlaku untuk naskah berbahasa Indonesia (bahasa dideteksi otomatis). Yang diperiksa adalah paragraf isi dan daftar,
bukan heading, caption, tabel, abstrak, atau daftar pustaka.

- `langdetect` dipakai untuk menentukan bahasa naskah dan kalimat Inggris yang utuh. Pada kata atau frasa pendek ia kurang andal,
  jadi istilah pendek dicocokkan dengan leksikon di `data/foreign_en_strong.txt` dan `foreign_en_weak.txt`.
- Leksikon dibuat dengan `tools/build_lexicon.py` (hanya untuk pengembang, butuh `wordfreq` dan `Sastrawi`).
- Singkatan seperti `dfl` atau `pkg` tidak dianggap bahasa Inggris: kata <= 4 huruf hanya masuk leksikon bila ada di kamus
  Inggris, dan saat berjalan dicek lagi lewat daftar singkatan, bentuk kata yang tidak wajar, akronim di dokumen, URL/email/DOI,
  serta kata yang menempel pada karakter kode.
- Daftar singkatan khas bidang bisa ditambah di `rules.json` pada K13 -> `foreign_italic.abbreviations`.
- Kebijakan jurnal diatur lewat `force_terms` (selalu dianggap asing), `allowlist` (boleh tanpa miring), dan
  `extra_patterns` (pola tambahan seperti `et al`).
- Hasil deteksi bisa meleset, jadi temuannya berstatus peringatan.

## Privasi dan masa simpan

Naskah dan hasil pemeriksaan disimpan sementara di `JOBS_DIR/<id>/` (`asli.docx`, `berkomentar.docx`, `laporan.json`)
karena halaman laporan dan tombol unduh membacanya kembali.

- Masa simpan 30 menit sejak pemeriksaan selesai, bisa diubah dengan `RETENTION_MINUTES`. Tidak bisa dimatikan.
- Tombol "Hapus sekarang" di halaman laporan menghapus folder job seketika.
- Berkas yang sudah kedaluwarsa tidak dilayani (langsung dihapus dan dijawab 404). Penyapu di latar belakang
  membersihkan job kedaluwarsa tiap 60 detik, dan sisa job dari proses sebelumnya dihapus saat server dinyalakan.
- Hanya folder ber-ID job yang dihapus; berkas lain di `JOBS_DIR` tidak disentuh.
- Verifikasi Crossref hanya mengirim judul/DOI referensi, bukan isi naskah.
- Penghapusan berlaku di sistem berkas aplikasi. Cadangan server, snapshot disk, dan log web server/proxy ada di luar kendali aplikasi.

## Batasan

- Sistem dibuat dan diuji untuk `.docx` dari Microsoft Word. Berkas dengan ukuran desimal (umum pada ekspor Google Docs)
  ditolak dengan pesan yang jelas. Berkas dari aplikasi lain tanpa desimal tetap diperiksa, tetapi laporan memberi
  peringatan bahwa hasilnya bisa berbeda.
- Pada LibreOffice, 17 dari 18 kriteria (susunan lama, sebelum K01-K04 digabung) menghasilkan status yang sama dengan Word dalam uji sampel kecil; perbedaannya ada di
  pembacaan daftar pustaka Mendeley (K17).
- Jumlah halaman (K01) dibaca dari `docProps/app.xml`; bila tidak ada, diperkirakan dari jumlah kata.
- "Artikel jurnal" pada K17 dikenali dari pola `vol.` dan `no./pp.`, jadi entri non-IEEE bisa salah dikenali.
- Kurung siku dianggap sitasi hanya bila isinya angka 1-999 dan tidak terlihat seperti notasi matematika. Sitasi yang
  menempel pada kata tanpa spasi (`kata[1]`) tidak terbaca.
- Crossref membutuhkan internet. Bila gagal, referensi berstatus "Tidak terverifikasi" dan pemeriksaan lain tetap jalan.
  Referensi tanpa DOI dicari lewat pencarian bibliografis, jadi hasilnya perkiraan.
- Belum ada login dan perlindungan CSRF. Hasil hanya dilindungi ID acak dan masa simpan, jadi tambahkan
  pembatasan akses bila dipakai publik.

## Pengujian

```bash
pip install -r requirements-dev.txt
python -m pytest -q                  # semua tes
python -m pytest -q -m "not slow"    # tanpa tes varian yang lama
```

`tools/make_variants.py` membuat varian naskah berisi cacat yang disisipkan terkendali, dan `tools/run_batch.py`
mengukur hasil serta waktu pemeriksaan pada banyak berkas. Keduanya dipakai untuk evaluasi, bukan untuk server.

`tools/blackbox_test.py` menjalankan pengujian black box (partisi ekuivalensi dan analisis nilai batas) pada naskah
dasar: tiap kasus mengubah satu masukan (mis. abstrak 251 kata, margin atas 2,61 cm, tebal border 1,75 pt), lalu
membandingkan status kriteria terkait dengan hasil yang diharapkan.

```bash
python tools/blackbox_test.py "naskah/*-Base.docx" --out hasil_blackbox
python tools/blackbox_test.py naskah/T01-Base.docx --daftar      # lihat daftar kasus uji tanpa menjalankan
python tools/blackbox_test.py naskah/T01-Base.docx --only K10,K13
```

Keluarannya `blackbox_hasil.csv` (bukti per kasus), `blackbox_ringkasan.csv` (per kriteria), `blackbox_laporan.md`
(tabel untuk Bab 4), dan `blackbox_hasil.json`. Nilai batas mengikuti `params` di `rules.json`.

`tools/cek_lokasi_komentar.py` mengukur ketepatan letak komentar Word yang sebenarnya, dengan membaca dokumen berkomentar
(`word/comments.xml` dan jangkar `commentRangeStart`) lalu membandingkannya dengan manifest dari `make_variants.py`.
Metrik lokasi di `run_batch.py` hanya membandingkan `para_index` pada laporan JSON, bukan komentar yang menempel.

```bash
python tools/run_batch.py varian --simpan-berkomentar
python tools/cek_lokasi_komentar.py varian
```

Hasil per cacat: tepat, dekat (<= `--toleransi` paragraf, bawaan 3), meleset, atau tidak ada komentar. Cacat tanpa
paragraf target (header/footer, kertas, margin, jumlah halaman) dinilai terhadap kebijakan penempatan M6. Keluaran:
`lokasi_komentar_detail.csv`, `lokasi_komentar_ringkasan.csv`, `komentar_lain.csv` (komentar palsu pada kontrol dan
kriteria yang tidak disisipi cacat), dan `lokasi_komentar_laporan.md`.

Kode varian mengikuti nomor kriteria (`K02a` = cacat jenis a pada K02). Katalog lengkap ada di docstring
`tools/make_variants.py`. Ringkasnya:

- K01 pengaturan dokumen: kertas, margin, kolom, jumlah halaman.
- K02-K07: tinggi baris, lebar kolom, border, font, perataan, teks, field PAGE, opsi Different First Page / Odd & Even,
  dan header/footer yang diketik sebagai paragraf biasa. Hanya header/footer section pertama yang diubah.
- K10: abstrak, kata kunci (termasuk bentuk jamak dan kata hubung), penulis korespondensi, serta bentuk tabel
  (lebar, border, merge, label, font, spasi).
- Operator standar (`std`) masuk kolam varian majemuk dan EA/EB (3 + 6 + 8 cacat = 17 kriteria); operator tambahan
  (`ext`) hanya menjadi varian tunggal.
- Penomoran lama (K01-K18) tidak berlaku lagi. Operator penulis/kesimpulan lama dihapus, dan kriteria Kesimpulan
  tidak lagi diperiksa.