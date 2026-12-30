# Catatan tim: PT Hino Motors Sales Indonesia, Inventory Data Automation & Dashboard Development

Dibuat 30 Desember 2026. Proposal: `proposal/v1 ...pptx` dan PDF. Sumber: TNA HMSI, 8 halaman, dikirim pengguna lewat chat. Berkas TNA tidak disimpan di repo karena repo ini publik dan TNA memuat nomor telepon serta surel kontak klien.

Batas ukuran file penawaran dari HMSI adalah 5 MB. Kirim PDF. File pptx sekitar 12 MB karena slide pembuka memuat foto.

## Keputusan pengguna, 30 Desember 2026

1. Gaya silabus B (slide PPT), slide 1 sampai 8 dari rujukan.
2. Tempat di kantor HMSI, Jatake. Ruang, proyektor, internet, dan konsumsi dari HMSI.
3. Sanggabiz bukan PKP, jadi tidak ada baris PPN.

## Daftar isian sebelum dikirim

1. Nama dan pengalaman trainer utama serta asisten (slide 19, stabilo kuning).
2. Termin pembayaran dan masa berlaku penawaran. Belum ditulis di proposal.
3. Tanggal pelaksanaan. TNA tidak menyebutnya.
4. Bila dikirim Januari 2027, ganti bulan di sampul dan tahun di kepala halaman.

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
3. Contoh dashboard adalah gambar rancangan dengan angka rekaan, belum berupa workbook Excel. Angkanya dibuat saling cocok antar panel.
4. Contoh modul delapan bagian (`ATURAN-PROPOSAL.md` bagian 3 butir 7) belum dibuat.
5. Ukuran huruf judul sampul diperkecil karena judul klien panjang.

## Membuat ulang

```
python3 hino-hmsi/_build/render_dashboard.py
python3 hino-hmsi/_build/build_deck.py
```

PDF diekspor dari LibreOffice dengan gambar 150 dpi. Huruf Inter dan Montserrat (`tanoto/fonts/`) perlu terpasang.
