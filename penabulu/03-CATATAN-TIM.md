# Catatan tim: proposal konsultan komunikasi TFCCA untuk Penabulu

## Perubahan v2, 18 Desember 2026
Atas permintaan pengguna, v2 dibuat siap kirim tanpa bagian `[ISI TIM: ...]`. Skrip v1 disimpan sebagai `_build/build_proposal_v1.js`, berkas v1 tetap di `proposal/`.
1. Tim memakai orang yang datanya ada di repo: Muhammad Muchson Attoyib sebagai ketua tim dan manajer program, Lu'lu' Al Adhliyani sebagai koordinator pelatihan (data dari `tanoto/assets/8-cv-project-manager/` dan `10-cv-koordinator-lapangan-lulu/`), Ahmad Nauval Firaki (VP Business Development) sebagai penanggung jawab kerja sama, tidak dibebankan ke anggaran.
2. Ahli komunikasi dan narasi, praktisi visual, dan penyunting ditulis sebagai praktisi dari jaringan pakar Sanggabiz, nama dan CV disampaikan sebelum kontrak. Belum ada orang di repo dengan pengalaman komunikasi lima tahun yang bisa dibuktikan. Ini titik lemah terhadap syarat TOR nomor 2.
3. Karena ketua tim bukan ahli komunikasi, ahli komunikasi ikut memandu seluruh tiga hari pelatihan strategi (tahap 3 naik dari 3 menjadi 9 hari). Total menjadi Rp 201.220.800.
4. PPN 11 persen dipertahankan tanpa catatan. Status PKP tetap perlu dicek sebelum kontrak.
5. Lampiran baru: `proposal/Profil Tim dan Portofolio - Sanggabiz.pdf` (skrip `_build/profil_tim.html` dan `_build/render_profil.js`). Company profile asli 50 MB, terlalu besar untuk email.

Dokumen kerja internal, tidak dikirim ke Penabulu. Dibuat 16 Desember 2026. Proposal: `proposal/v1 Proposal Konsultan Komunikasi TFCCA - Sanggabiz untuk Penabulu.docx` dan PDF-nya. Skrip: `_build/build_proposal.js`. Contoh aset: `aset/Lembar Story of Change (contoh).pdf`, dibuat dengan `_build/render_aset.js`.

## 1. Keputusan yang dipakai di v1
| Hal | Keputusan | Dasar |
|---|---|---|
| Gaya silabus | C, bab di proposal Word | Pilihan pengguna, 16 Desember 2026 |
| Bentuk pelamar | Tim Sanggabiz | Pilihan pengguna, 16 Desember 2026 |
| Batch pelatihan strategi | 3 batch per bentang laut | Teks lingkup dan luaran TOR. Tabel volume TOR menulis 2 batch. Asumsi ditulis di bab 1 proposal |
| Susunan pelatihan produksi konten | 3 hari, dengan satu pekan praktik antara hari 2 dan hari 3 | TOR tidak menentukan jumlah hari. Pekan praktik membuat hari 3 membahas produk nyata |
| Contoh aset | Lembar Story of Change | TOR meminta worksheet dan templat, sesi Story of Change ada di TOR |
| Bahasa | Indonesia | TOR dan pengumuman berbahasa Indonesia |

## 2. Daftar isian sebelum kirim
1. Nama, CV, dan lama pengalaman setiap anggota tim. Ketua tim wajib minimal 5 tahun di komunikasi.
2. Anggota yang membawa pengalaman konservasi atau pesisir. Ini nilai tambah di TOR.
3. Portofolio komunikasi anggota tim dengan tautan.
4. Status PKP Sanggabiz. Bila bukan PKP, hapus baris PPN di `build_proposal.js` lalu bangun ulang.
5. Tarif harian (bagian 3). Pastikan ketua tim setuju.
6. Konfirmasi PPh Pasal 23 dengan bagian keuangan.
7. Kontak ketua tim di bab 9.
8. Pembagian lembaga per batch dan termin pembayaran bila Penabulu sudah memberi kabar.

## 3. Hitungan anggaran
Rumus `STANDAR-HARGA.md` bagian 2: biaya langsung D, fee 10 persen, PPN 11 persen bila PKP.

| Peran | Hari | Tarif harian | Jumlah |
|---|---|---|---|
| Ketua tim, ahli strategi komunikasi | 32 | 2.000.000 | 64.000.000 |
| Fasilitator cerita dan penulisan | 22 | 1.500.000 | 33.000.000 |
| Spesialis foto, video, dan visual | 14 | 1.500.000 | 21.000.000 |
| Penelaah mutu dan penyunting | 12 | 1.500.000 | 18.000.000 |
| Koordinator pelatihan | 23 | 600.000 | 13.800.000 |
| Lisensi ruang daring, 5 bulan | | 300.000 | 1.500.000 |
| Pulsa dan internet tim, 30 orang-bulan | | 150.000 | 4.500.000 |
| Biaya langsung (D) | | | 155.800.000 |
| Fee 10 persen | | | 15.580.000 |
| Sebelum pajak | | | 171.380.000 |
| PPN 11 persen | | | 18.851.800 |
| Total | | | 190.231.800 |

Dasar tarif:
1. Tarif harian konsultan belum ada di `STANDAR-HARGA.md`. Angka di atas [E], dicatat di log harga.
2. Pembanding [P]: ringkasan pencarian menyebut billing rate acuan INKINDO 2025 untuk tenaga ahli S1 berpengalaman 5 tahun sekitar Rp 30.500.000 per bulan, sekitar Rp 1.400.000 per hari kerja bila 22 hari. Sumbernya blog, tabel asli INKINDO belum dibaca. Billing rate sudah memuat biaya kantor, jadi bukan gaji bersih.
3. Tarif ketua tim di atas pembanding karena memegang pelatihan dan menjadi mitra utama Administrator. Tarif ahli di sekitar pembanding. Koordinator memakai standar fasilitator Rp 600.000 per hari (`STANDAR-HARGA.md` 4A).
4. Klien adalah lembaga nirlaba dengan hibah penguatan kapasitas Rp 2.999.727.500 untuk seluruh kegiatan (situs Penabulu). Penawaran Rp 190 juta sekitar 6,3 persen dari hibah itu. TOR tidak menyebut pagu. Bila Penabulu menyebut pagu lebih rendah, kurangi hari kerja ketua tim di tahap 3 lebih dulu (ketua tim memandu sebagian sesi, sisanya fasilitator), bukan memotong tarif.

Hari kerja per tahap ada di `TAHAP` dalam `build_proposal.js`. Hari pelatihan dan persiapannya 83 hari orang, ditambah 20 hari kerja dukungan teknis.

## 4. Metode di balik program (tidak ditulis di dokumen klien)
- Alur ADDIE: koordinasi awal, desain materi, pelaksanaan, evaluasi dan laporan.
- Andragogi: bahan latihan dari kegiatan lembaga sendiri, hasil sesi menjadi produk lembaga.
- Evaluasi: pre-test dan post-test (pemahaman), draf strategi dan produk peserta (hasil kerja), telaah lanjutan di quality control (penerapan).
- Siklus PDCA per triwulan untuk dukungan teknis: rencana kerja, telaah, laporan, perbaikan.

## 5. Daftar cek klaim
| Klaim di proposal | Sumber | Status |
|---|---|---|
| 55 lembaga, tiga bentang laut | TOR | Dibaca langsung |
| 10 sesi per batch, 20 hari kerja, Januari sampai Juni 2027 | TOR | Dibaca langsung |
| Keputusan akhir produk di Administrator | TOR | Dibaca langsung |
| TechPath dan Futuremakers bersama Plan Indonesia, 16 video pembelajaran | Company Profile Sanggabiz 2026, slide 8, 14, 17 | Dari compro |
| Prakerja sekitar 4.000 peserta 2023 dan 2024 | Compro slide 26 | Dari compro |
| LingoTalk 350+ kelas, 1.000+ peserta, 28+ lembaga | Compro slide 28 | Dari compro |
| OJK Yogyakarta, simulasi strategi komunikasi digital dan daftar cek konten patuh aturan | Compro slide 22 | Dari compro |
| Indosat, Juli 2024, 30 peserta | Compro slide 24 | Dari compro |
| Pelatihan akuntansi untuk yayasan, 2023 | Compro slide 27 | Dari compro |
| Sanggabiz melibatkan perempuan dan penyandang disabilitas | Compro slide 2 | Dari compro |
| Telaah produk paling lama tiga hari kerja | Usulan kami | Ditandai ISI TIM, perlu disepakati |
| Masukan tertulis paling lambat dua minggu setelah batch | Usulan kami | Pastikan tim sanggup |

## 6. Pertanyaan ke Penabulu (boleh dikirim sebelum batas waktu)
1. Pelatihan strategi komunikasi 3 batch atau 2 batch.
2. Jumlah peserta per lembaga.
3. Pembagian lembaga per zona waktu untuk pelatihan produksi konten.
4. Apakah Penabulu yang mengirim undangan dan mengatur ruang daring.
5. Ketentuan termin pembayaran dan pagu.

## 7. Draf email pengiriman
Kepada: pengadaan@penabulu.id
Tembusan: dwi.premadha@penabulu.id, indah.mahdaniah@penabulu.id, desi.trihastuti@penabulu.id
Subjek: PENABULU-TFCCA-KONSULTAN KOMUNIKASI-[ISI TIM: nama ketua tim] (Tim Sanggabiz)

Isi:

Yth. Tim Pengadaan Yayasan Penabulu,

Bersama email ini kami, tim konsultan Sanggabiz, mengajukan proposal untuk Konsultan Penguatan Kapasitas dan Dukungan Teknis Komunikasi Program TFCCA periode Januari sampai Juni 2027.

Lampiran:
1. Proposal teknis dan anggaran, termasuk rincian materi, metode pelatihan, dan perhitungan pajak (PDF)
2. CV anggota tim (PDF)
3. Portofolio pekerjaan serupa (PDF)

Proposal kami memakai tiga batch untuk pelatihan strategi komunikasi sesuai bagian lingkup TOR. Kami siap menyesuaikan bila Penabulu menetapkan jumlah batch yang berbeda.

Terima kasih atas kesempatannya. Kami siap berdiskusi lebih lanjut.

Hormat kami,
[ISI TIM: nama, jabatan, nomor WhatsApp]
Tim Konsultan Sanggabiz
