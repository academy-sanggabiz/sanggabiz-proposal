# Catatan Tim: Silabus Pak DAH

Dokumen kerja untuk tim, boleh teknis. Dibuat 2 Desember 2026.

## 1. Yang diambil dari flyer (tersurat)
- Nama program: Pak DAH, Pelatihan Optimalisasi Kerja Sama untuk Pembangunan Daerah. Kolaborasi Sanggabiz dan INSPIRA.
- Bentuk: bimbingan teknis 2 sampai 3 hari. Daring, luring, atau hybrid. Kurikulum bisa disesuaikan.
- Peserta semua level: anggota TKKSD dan OPD pelaksana kerja sama.
- Level dan output utama:

| Level | Durasi | Output utama di flyer |
|---|---|---|
| Basic | 2 hari | Entri dan validasi data Google Sheets berbasis format |
| Intermediate | 3 hari | Dashboard kerja sama dengan indikator IKU-A, IKU-B, dan output visualisasi |
| Advanced | 3 hari | Evaluasi berbasis dampak, analisa tren, insight, dan narasi rekomendasi |

- Judul 22 sesi dipakai sesuai flyer. Dua judul ditulis ulang tanpa mengubah isi: "Analisa Tren dan GAP Antar OPD" menjadi "Analisis Tren dan Selisih Antar-OPD", "Teknik Interpretasi Tren (Pivot, Time Series)" menjadi "Teknik Membaca Tren dengan Pivot dan Grafik Waktu", "Penyusunan Insight" menjadi "Penyusunan Temuan".
- Definisi IKU dari gambar dashboard di flyer, dikutip apa adanya:
  > IKU-A: Persentase kerja sama yang dilaksanakan sejak penandatanganan PKS
  >
  > IKU-B: Persentase dokumen kerja sama yang ditindaklanjuti dengan implementasi kerja sama sejak dokumen ditandatangani pada periode evaluasi
- Fasilitas: templat Google Sheet untuk 1 OPD, templat dashboard Looker Studio, templat narasi evaluasi OPD yang mengacu laporan Pemkot Yogyakarta, sertifikat dan forum koordinasi, rekaman dan video tutorial di Google Drive.
- Pemandu: tim Pemkot Yogyakarta dan konsultan digital Sanggabiz.

## 2. Keputusan rancangan (tafsiran Claude, koreksi bila keliru)
1. Satu hari 08.00 - 16.00 dengan 360 menit materi: pembukaan 15 menit, rehat 2 x 15 menit, ishoma 60 menit, penutupan 15 menit. Menit per sesi di `_build/data_silabus.py` dan diperiksa otomatis berjumlah 360 per hari.
2. Satu kasus berjalan sepanjang level: data kerja sama OPD milik peserta. Peserta yang tidak membawa data memakai data contoh buatan Sanggabiz. Hasil Basic (database) menjadi bahan Intermediate (dashboard), hasil Intermediate menjadi bahan Advanced (laporan).
3. Asisten AI disebut di flyer ("Belajar menggunakan AI"). Di silabus AI dipakai di Intermediate Sesi 4 dan 7 serta Advanced Sesi 2, selalu dengan langkah cek ulang hasil.
4. Evaluasi ditulis sebagai tabel Kapan, Yang kami lihat, Tanda berhasil, tanpa nama kerangka. Di balik itu: reaksi (survei harian), pembelajaran (kuis awal dan akhir), perilaku (isi database di forum 2 minggu setelah kelas). Dampak tidak dijanjikan.
5. Kolom tabel sesi: Sesi, Yang dipelajari, Kegiatan peserta, Alat dan media, Hasil. Kolom "Tujuan pembelajaran" dan kode Bloom dari gaya B tidak dipakai karena `ATURAN-PROPOSAL.md` bagian 0.
6. Contoh aset (slide 15) adalah database Google Sheet dan dashboard Looker Studio dengan 8 baris data rekaan Dinas Pariwisata. Hitungan: IKU-A 6 dari 8 dokumen berjalan = 75 persen. IKU-B 2 dari 3 dokumen tahun 2026 berjalan = 66,7 persen. Rumus IKU-B ini tafsiran kami atas definisi di flyer.

## 3. Klaim flyer yang tidak dipakai di silabus
| Klaim di flyer | Alasan tidak dipakai | Yang perlu dilakukan |
|---|---|---|
| "Belajar menggunakan AI: hemat waktu hingga 80%" | Tidak ada sumber atau hitungan | Pakai lagi hanya bila ada data uji |
| "Sudah diadopsi oleh beberapa wilayah" | Nama wilayah tidak disebut | Isi nama wilayah bila ada |
| "Database serta dashboard yang ... murah" | Kata "murah" dihindari di dokumen klien | Diganti "memakai layanan Google yang gratis" |
| Angka di gambar dashboard (Mitra 236, 357 dokumen, PAD Rp37.223.325.036) | Belum jelas apakah data asli Pemkot Yogyakarta | Konfirmasi ke INSPIRA sebelum dipakai |
| "10+ template siap pakai" | Baru 3 templat yang disebut namanya | Daftar lengkap templat diisi tim |

Catatan kecil: flyer memuat salah ketik "sisttematis". Perbaiki bila flyer dicetak ulang.

## 4. Perlu dicek
1. Rujukan aturan: PP 28 Tahun 2018 tentang Kerja Sama Daerah dan Permendagri 22 Tahun 2020. Pastikan belum ada aturan pengganti sebelum dikirim.
2. Judul lengkap dan tahun laporan Pemkot Yogyakarta "Measure What Matters", serta izin memakainya sebagai bahan kelas.
3. Rumus IKU-A dan IKU-B yang dipakai Pemkot Yogyakarta.
4. Apakah Looker Studio dan Google Drive bisa diakses dari jaringan kantor Pemda peserta.

## 5. Isian tim
- `[ISI TIM: nama dan jabatan pemandu]` dari Pemkot Yogyakarta, Sanggabiz, dan INSPIRA (slide 20, stabilo kuning).
- Logo INSPIRA untuk sampul. Saat ini nama INSPIRA ditulis sebagai teks.
- Harga per level per peserta atau per kelas, mengikuti `STANDAR-HARGA.md` dan fee 10 persen di `ARAHAN-PRIYO.md`. Silabus v1 belum memuat anggaran.
- Kapasitas kelas per angkatan.

## 6. Langkah berikutnya
1. Tim meninjau v1.
2. Contoh modul sesuai `ATURAN-PROPOSAL.md` bagian 3 butir 7. Usul: Basic Sesi 4 sampai 6 (Google Sheet dan validasi), karena paling menunjukkan cara kerja kita dan alatnya sudah jelas.
3. Membuat templat Google Sheet dan dashboard Looker Studio yang dijanjikan di flyer, mengikuti `ATURAN-PROPOSAL.md` bagian 9.
4. Halaman anggaran bila ada calon Pemda.
