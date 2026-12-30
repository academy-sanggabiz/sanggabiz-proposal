# Catatan tim: PT Hino Motors Sales Indonesia, Inventory Data Automation & Dashboard Development

Dibuat 30 Desember 2026. Proposal terbaru: `proposal/v2 ...pptx` dan PDF. Versi v1 disimpan, skripnya `_build/build_deck_v1.py`. Sumber: TNA HMSI, 8 halaman, dikirim pengguna lewat chat. Berkas TNA tidak disimpan di repo karena repo ini publik dan TNA memuat nomor telepon serta surel kontak klien.

Batas ukuran file penawaran dari HMSI adalah 5 MB. Kirim PDF. File pptx sekitar 12 MB karena slide pembuka memuat foto.

## Keputusan pengguna, 30 Desember 2026

1. Gaya silabus B (slide PPT), slide 1 sampai 8 dari rujukan.
2. Tempat di kantor HMSI, Jatake. Ruang, proyektor, internet, dan konsumsi dari HMSI.
3. Sanggabiz bukan PKP, jadi tidak ada baris PPN.

## Daftar isian sebelum dikirim

1. Nama dan pengalaman trainer utama serta asisten (slide 21, stabilo kuning).
2. Termin pembayaran dan masa berlaku penawaran. Belum ditulis di proposal.
3. Tanggal pelaksanaan. TNA tidak menyebutnya.
4. Bagikan demo dashboard dari halamannya di claude.ai supaya bisa dibuka tanpa akun Sanggabiz, lalu coba tautannya di jendela privat. Selama belum dibagikan, tautan di slide 19 hanya terbuka untuk pemilik akun.
5. Pastikan alat AI yang dipakai trainer dan yang diizinkan HMSI.
6. Bila dikirim Januari 2027, ganti bulan di sampul dan tahun di kepala halaman.

## Asumsi yang perlu dicek ke HMSI

1. Konsumsi dan ruang disediakan HMSI. TNA tidak menyebutnya.
2. Lima hari memakai 08.00 - 17.00 WIB. Hitungan 40 jam mencakup rehat 15 menit dua kali sehari. TNA menulis "40 jam efektif".
3. Tim inti ditulis 4 - 6 orang. TNA juga menyebut 1 - 2 wakil dari empat kelompok, yang bisa berarti sampai 8 orang.
4. TNA menyebut prototype terintegrasi pada Hari 5, dan delapan modul terintegrasi pada minggu 2. Kami menulis modul yang datanya siap tampil dulu di Hari 5.
5. Struktur folder di TNA memuat master data di dua tempat (`01_RAW_DATA/Master_Data` dan `02_MASTER_DATA`). Perlu dipilih satu saat rapat awal.
6. Asesmen di TNA baru dari satu orang. Kedalaman materi disesuaikan setelah asesmen 20 peserta.
7. Sesi akhir dibuat tatap muka. TNA hanya menulis satu sesi final review dan handover.
8. Perjanjian kerahasiaan dan cara akses data saat pendampingan online belum dibahas.
9. HMSI belum menyebut pagu.

## Perubahan v2, masukan Muchson 30 Desember 2026

Kutipan chat, tidak diubah:

> udah lumayan lu, tambahkan link nyata dashboard yang kita kembangkan mungkin, semacam di amarta tapi semua datanya dummy
> bisa gak otak atik dashboard amarta dan buat dumy nya ? atau semacam pakek data amarta tapi nama perushaan di samartkana, dan nama orang jangan di tampilkan di hide gitu.
> karena udah bisa power querty, saran ku ada AI di dalamnya lu, jadi pelngembangan dashboard dll itu pakek ai agent yang ngerancang langsung dashboardnya
> tambahkan bau2 AI ya, ai di setiap langkah kalau emang masuk akal

Yang dikerjakan:

1. Demo interaktif: https://claude.ai/artifact/R2b3dNVtDzBVPsuTLXgrkE. Susunannya mengikuti dashboard Amartha (kartu angka, grafik, daftar dengan pencarian dan status), isinya inventory. Tidak ada data Amartha yang dipakai, karena data itu tentang peserta beasiswa dan tidak cocok untuk contoh inventory.
2. Bagian AI di demo adalah simulasi dari aturan hitung, bukan AI sungguhan. Ini ditulis di halaman demo dan di slide 19.
3. Slide 12 berisi peran AI di enam langkah dan pemeriksaan oleh tim. Silabus, live project, dan pendampingan ikut disesuaikan.
4. TNA tidak meminta AI. Hasil akhir tetap di Excel dan tetap bisa di-refresh tanpa AI.
5. Anggaran tidak berubah. Akun AI peserta ditulis sebagai kebutuhan dari HMSI. Bila Sanggabiz yang menyediakan, biayanya belum masuk.

## Hitungan internal

Biaya langsung Rp 72.050.000. Fee 10 persen Rp 7.205.000. Total Rp 79.255.000. PPh Pasal 23 dipotong klien dan tidak menambah harga.

| Baris | Dasar | Tingkat bukti |
|---|---|---|
| Manajer proyek 0,75 orang-bulan x 8.000.000 | Standar 4A. Program sekitar 7 minggu, keterlibatan paruh waktu | [E] |
| Trainer utama 16 jam x 1.000.000 | Standar 4A. Rentang itu untuk acara setengah hari, perlu tarif pembanding trainer Power Query | [R] dan [PP] |
| Trainer utama per hari 2.000.000 (persiapan, live project, serah terima) | Log harga 16 Desember 2026, tarif harian ketua tim. Lebih rendah dari tarif mengajar karena pekerjaan project | [E] |
| Asisten 1.000.000 per hari | Batas atas fasilitator 4A, karena perlu menguasai Power Query | [E] |
| Sesi online 1.000.000 per sesi | Setengah hari trainer utama, termasuk persiapan | [E] |
| Perbaikan di antara sesi, 8 orang-hari | Dua hari per minggu selama empat minggu | [E] |
| Modul 5.000.000, evaluasi 3.000.000, dokumen 3.000.000 | Standar 4D. Baris dokumen memakai acuan bahan ajar | [E] |
| Kit 75.000 | Standar 4C | [PP] |
| Transport 150.000 per orang-hari, 12 orang-hari | Angka Resinda. Dua orang x 5 hari, ditambah satu kunjungan akhir dua orang | [E] |
| Kesekretariatan 750.000 | 4E | [PP] |

Baris [E] perlu dicek dengan calon trainer sebelum dikirim. Risiko biaya terbesar ada di pendampingan: bila data ERP belum rapi, 10 orang-hari asisten bisa kurang.

## Metode dan bentuk

1. Alur program mengikuti ADDIE. Materi disusun dari kebutuhan akhir (dashboard) ke belakang. Istilah ini tidak ditulis di dokumen klien.
2. Visual dibuat sebagai bentuk asli PowerPoint supaya bisa diedit, bukan SVG, karena `tools/gabung_proposal.py` belum membawa SVG.
3. Contoh dashboard di v2 adalah demo web di `demo-dashboard/index.html`, belum berupa workbook Excel. Gambar rancangan v1 tetap ada di `_build/assets/`.
4. Contoh modul delapan bagian (`ATURAN-PROPOSAL.md` bagian 3 butir 7) belum dibuat.
5. Ukuran huruf judul sampul diperkecil karena judul klien panjang.

## Membuat ulang

```
node hino-hmsi/_build/render_demo.js
python3 hino-hmsi/_build/build_deck.py
```

PDF diekspor dari LibreOffice dengan gambar 150 dpi. Huruf Inter dan Montserrat (`tanoto/fonts/`) perlu terpasang.
