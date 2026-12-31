# Catatan tim: PT Hino Motors Sales Indonesia, Inventory Data Automation & Dashboard Development

Dibuat 30 Desember 2026. Proposal terbaru: `proposal/v9 ...pptx` dan PDF (31 Desember 2026). Versi v1 sampai v8 disimpan, skripnya `_build/build_deck_v1.py` sampai `_build/build_deck_v8.py`. Sumber: TNA HMSI, 8 halaman, dikirim pengguna lewat chat. Berkas TNA tidak disimpan di repo karena repo ini publik dan TNA memuat nomor telepon serta surel kontak klien.

Batas ukuran file penawaran dari HMSI adalah 5 MB. Kirim PDF. File pptx sekitar 12 MB karena slide pembuka memuat foto.

## Keputusan pengguna, 30 Desember 2026

1. Gaya silabus B (slide PPT), slide 1 sampai 8 dari rujukan.
2. Tempat di kantor HMSI, Jatake. Ruang, proyektor, internet, dan konsumsi dari HMSI.
3. Sanggabiz bukan PKP, jadi tidak ada baris PPN.

## Daftar isian sebelum dikirim

1. Konfirmasi kesediaan Muchson dan Yoga sebagai pengajar, serta peran Amanatul dan Dwi Andi sebagai pendukung (slide 18).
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

## Perubahan v3, arahan pengguna 31 Desember 2026

Kutipan chat, tidak diubah:

> Untuk trainernya pake bu DA, pak Yoga, mas Muchson, dan mbak Amanatul pake profile yang aku kirimkan pada pdf ini. Untuk harga full day 8 jam trainer aja offline 20 juta maks 16 orang, tapi exclude transportasi, konsumsi, akomodasi

Jawaban pengguna atas pertanyaan lanjutan:

1. Satu kelas 20 orang. Batas 16 orang dikecualikan untuk HMSI.
2. Live project tetap memakai tarif lama, Rp 3.000.000 per hari untuk satu trainer dan satu asisten.
3. Tarif Rp 20.000.000 sudah termasuk fee, jadi fee 10 persen dihitung dari komponen lain saja.

Tafsiran Claude, koreksi bila keliru:

1. "bu DA" adalah Dwi Andi Rohmatika. Profil diringkas dari PDF, tanpa kalimat tentang retail dan kesiapan kerja karena tidak terkait HMSI.
2. Peran tiap trainer di slide 21 disusun Claude dari profilnya. PDF tidak menyebut pengalaman Power Query, ERP, atau inventory, jadi pengalaman itu tidak ditulis. Bila ada, tambahkan karena klien akan mencarinya.
3. Rp 20.000.000 dibaca sebagai tarif satu hari untuk seluruh tim trainer, bukan per orang.
4. Transport menjadi baris terpisah di anggaran: empat orang x 2 hari training, dua orang x 3 hari live project, dan dua orang di sesi akhir, jadi 16 orang-hari. Konsumsi dari HMSI. Penginapan tidak termasuk.

Yang mungkin ditanyakan klien: trainer training Rp 20.000.000 per hari, sedangkan trainer live project Rp 2.000.000 per hari. Siapkan penjelasannya, misalnya training diisi empat trainer dan mencakup 20 peserta.

## Perubahan v4, 31 Desember 2026

Pengguna mengirim CV Amanatul Amriyah, Yoga Pratama Samsugiharja, dan Muhammad Muchson Attoyibi, dengan pesan (tidak diubah): "Ini CV trainernya, bisa di generate ulang dari data di atas". CV tidak disimpan di repo karena memuat nomor telepon, surel, dan alamat.

1. Profil trainer menjadi dua slide (21 dan 22). Semua butir berasal dari CV, kecuali Dwi Andi Rohmatika yang memakai PDF profil sebelumnya.
2. Sebutan bidang diganti dari label PDF (SME Data Analyst, SME Digital Marketing) menjadi sebutan yang sesuai isi CV dan kebutuhan HMSI.
3. Peran diubah dari v3: Muchson memegang AI karena CV-nya memuat pelatihan AI. Yoga memegang KPI karena CV-nya memuat penyusunan KPI dan Lean Six Sigma. Pembagian ini usulan Claude.
4. Ketiga CV tidak menyebut Power Query, data ERP, atau inventory suku cadang. Yang ada: Excel (Muchson dan Amanatul) dan Power BI (Amanatul). Bila klien bertanya, jawab sesuai kenyataan.
5. CV Amanatul mencatat pengalaman sampai 2024. Tambahkan kegiatan setelah itu bila ada.
6. Anggaran tidak berubah dari v3.

## Perubahan v5, arahan pengguna 31 Desember 2026

Kutipan chat, tidak diubah:

> Hmmm kalo misal in total semuanya 60 juta masih bisa ga ya anggarannya?
> Kemungkinan yang akan ngajar pak yoga dan mas Muchson. Bukan pagunya, tapi coba di harga yang paling awal 70 juta kayaknya masih bisa masuk.

Tafsiran Claude: total dibuat di bawah Rp 70.000.000 dengan susunan harga v1, cakupan tetap penuh.

1. Total Rp 69.355.000. Biaya langsung Rp 63.050.000, fee 10 persen Rp 6.305.000.
2. Dua trainer training Rp 9.000.000 per hari, sama dengan jumlah trainer utama dan asisten di v1. Tarif Rp 20.000.000 per hari tidak dipakai di versi ini.
3. Yang dihemat dari v1: manajer proyek 0,5 orang-bulan, modul Rp 4.000.000, sesi online Rp 750.000 per sesi, perbaikan 6 hari, uji terima 1 hari, dokumen dan evaluasi masing-masing Rp 2.500.000. Angka ini [E].
4. Profil diperbarui dari gambar "Founding Team" yang dikirim pengguna. Amanatul dan Dwi Andi menjadi tim pendukung. Peran mereka usulan Claude. Waktu Amanatul masuk ke baris perbaikan query dan dashboard.
5. Perjalanan antarkota dan penginapan tidak termasuk. CV Yoga beralamat di Yogyakarta, jadi biaya ini kemungkinan ada. Perkiraan memakai log harga 21 Desember 2026 (kereta Rp 1.000.000 pulang pergi, kamar Rp 600.000 per malam) [E]: satu orang untuk lima hari kerja berturut-turut dengan 5 malam sekitar Rp 4.000.000, ditambah sesi akhir 1 malam sekitar Rp 1.600.000.
6. Nama di gambar tertulis "Attoyib", di CV dan PDF "Attoyibi". Dipakai versi CV.

## Perubahan v6, arahan pengguna 31 Desember 2026

Kutipan chat, tidak diubah: "Coba buat supaya ga sewordy itu banget dong utamanya setelah pengenalan Sanggabiz"

1. Slide 9 sampai akhir ditulis ulang menjadi frasa pendek. Jumlah kata di bagian itu turun dari sekitar 3.100 menjadi 1.300, dihitung dari teks PDF.
2. Jumlah slide dari 26 menjadi 23. Silabus tiap hari menjadi satu slide, dan profil tim menjadi satu slide.
3. Harga dan cakupan sama dengan v5. Rundown lengkap, rincian modul, dan profil panjang tetap ada di v5 bila klien memintanya.

## Perubahan v7, arahan D. A. Rohmatika (CEO) 31 Desember 2026

Arahan: copywriting ditulis ulang karena bahasanya terasa buatan AI dan aneh. Kutipan lengkap ada di `ATURAN-PENULISAN.md` bagian 3a.

1. Semua teks slide 9 sampai 23 dan subjudul sampul ditulis ulang. Istilah mengikuti TNA HMSI: data cleaning, data model, Key User, UAT, rekonsiliasi.
2. Susunan slide, cakupan, dan harga sama dengan v6. Nama beberapa baris anggaran disesuaikan.
3. Slide 2 sampai 8 tidak diubah karena berasal dari rujukan standar. Ada salah ketik bawaan di sana: "Recruitmen", "Orang-di Indonesia", "Asessment", "Improvment", dan "Goverment".

## Perubahan v8, arahan pengguna 31 Desember 2026

Kutipan chat, tidak diubah: "Halaman 4-5 dicut aja, terus itu yang bagian framework bagian define, design, deliver, dan discuss di rapiin lagi sampingannya. Apakah itu gambar?"

1. Slide "Why We Exist" dan "Impact Progress" dibuang. Jumlah slide menjadi 21, dan semua nomor setelah slide 3 maju dua.
2. Empat tahap di slide Framework (sekarang slide 4) disusun ulang menjadi baris sejajar yang bisa diedit. Lingkaran Cambridge tetap gambar dari rujukan.
3. Berlaku untuk proposal HMSI saja. Rujukan standar slide 1 sampai 8 belum diubah.

## Perubahan v9, arahan pengguna 31 Desember 2026

Kutipan chat, tidak diubah: "coba bentuk designnya kamu buat seperti yang kamu kerjakan di PT Atrindo Asia Global terbaru, untuk susunan desain isinya yang menarik dan cantik + terbaca dengan rapi dan jelas,"

1. Acuannya proposal Atrindo v5 di cabang `claude/confident-tesla-uzbk1c`. Yang ditiru: ikon di bulatan warna, kartu berwarna, balok waktu, dan garis alur. Isinya tetap milik HMSI.
2. Jumlah slide 23. Tambahannya jadwal training 2 hari (slide 11) dan ringkasan investasi (slide 21). Tabel rincian per baris tetap ada di slide 22 sesuai arahan Pak Priyo.
3. Harga dan cakupan tidak berubah. Jam jadwal diambil dari rundown v5.
4. Foto trainer beresolusi rendah (170 sampai 230 piksel). Ganti dengan foto asli bila ada.
5. Ikon dari Lucide, lisensi ISC, bebas dipakai komersial. Berkasnya di `_build/assets/ikon/`, diubah ke PNG dengan `_build/render_ikon.js`.

## Hitungan internal

Hitungan v3: tim trainer training Rp 40.000.000 (sudah memuat fee). Komponen lain Rp 54.650.000. Fee 10 persen dari komponen lain Rp 5.465.000. Total Rp 100.115.000. Selisih dari v2 Rp 20.860.000.

Hitungan v1 dan v2: biaya langsung Rp 72.050.000. Fee 10 persen Rp 7.205.000. Total Rp 79.255.000. PPh Pasal 23 dipotong klien dan tidak menambah harga.

| Baris | Dasar | Tingkat bukti |
|---|---|---|
| Manajer proyek 0,75 orang-bulan x 8.000.000 | Standar 4A. Program sekitar 7 minggu, keterlibatan paruh waktu | [E] |
| Tim trainer training 2 hari x 20.000.000 (v3) | Arahan pengguna 31 Desember 2026. Setara Rp 2.500.000 per jam untuk tim | Tarif internal |
| Trainer utama 16 jam x 1.000.000 (v1 dan v2, tidak dipakai lagi) | Standar 4A. Rentang itu untuk acara setengah hari, perlu tarif pembanding trainer Power Query | [R] dan [PP] |
| Trainer utama per hari 2.000.000 (persiapan, live project, serah terima) | Log harga 16 Desember 2026, tarif harian ketua tim. Lebih rendah dari tarif mengajar karena pekerjaan project | [E] |
| Asisten 1.000.000 per hari | Batas atas fasilitator 4A, karena perlu menguasai Power Query | [E] |
| Sesi online 1.000.000 per sesi | Setengah hari trainer utama, termasuk persiapan | [E] |
| Perbaikan di antara sesi, 8 orang-hari | Dua hari per minggu selama empat minggu | [E] |
| Modul 5.000.000, evaluasi 3.000.000, dokumen 3.000.000 | Standar 4D. Baris dokumen memakai acuan bahan ajar | [E] |
| Kit 75.000 | Standar 4C | [PP] |
| Transport 150.000 per orang-hari, 12 orang-hari | Angka Resinda. v3: 16 orang-hari, lihat bagian perubahan v3 | [E] |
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
