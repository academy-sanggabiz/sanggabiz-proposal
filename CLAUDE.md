# Panduan untuk Claude di repo ini

Repo ini berisi proposal dan dokumen kerja Sanggabiz.

1. Sebelum menulis apa pun (dokumen, README, laporan, pesan commit, deskripsi PR, jawaban di chat), baca `ATURAN-PENULISAN.md` dan ikuti. Aturan itu berlaku juga untuk balasan Claude kepada pengguna.
2. Untuk proposal, baca juga `ATURAN-PROPOSAL.md` (metode, silabus, anggaran, tempat, bahasa) dan `FORMAT-STANDAR-PROPOSAL.md` (bentuk halaman standar).
2a. Sebelum menulis atau mengubah angka harga apa pun, baca `STANDAR-HARGA.md`: rentang harga acuan dengan sumbernya, rumus keuntungan dan pajak, dan daftar harga yang tidak kami ambil. Harga baru dari vendor dicatat di log harga pada berkas itu. Baca juga `ARAHAN-PRIYO.md` (arahan Pak Priyo soal proses bisnis, fee 10 persen, rincian per baris, honor pembicara, dan konsumsi). Arahan baru dari Pak Priyo atau pimpinan ditambahkan ke berkas itu dengan tanggal.
2b. Proposal ditulis untuk meyakinkan dan mudah dipahami orang awam, bukan untuk memuat semua hal teknis. Tanpa istilah akademik, alat dan media ditulis umum, cukup satu contoh aset yang didesain sebaik mungkin. Lihat `ATURAN-PROPOSAL.md` bagian 0 dan 10.
2c. Pengetahuan umum yang bisa dipakai lintas proposal disimpan di folder `pengetahuan/` (misalnya `pengetahuan/BISINDO-LAYANAN-KEUANGAN.md`). Baca bila proposal menyentuh topik yang sama, dan tambahkan temuan baru dengan tanggal dan sumber.
2d. Untuk proyek yang membuka acara tatap muka berbayar bagi mitra (misalnya kreator online), baca `STANDAR-PENETRASI-OFFLINE.md`.
2e. Untuk proposal kerja sama pembukaan kelas bersama mitra (kreator, pakar, komunitas, lembaga), ikuti `STANDAR-PROPOSAL-KERJA-SAMA-KELAS.md`: konsep tanpa angka uang lebih dulu, proposal lengkap setelah ide besar disepakati.
2f. Proposal PPT selalu diawali slide 1 sampai 8 dari rujukan terbaru, sebelum silabus. Lihat `FORMAT-STANDAR-PROPOSAL.md` bagian "Standar proposal PPT".
2g. Standar sejak 31 Desember 2026: setiap proposal baru memuat peran AI di langkah yang masuk akal, dan demo berdata rekaan bila ada produk yang bisa dicoba. Rujukannya proposal HMSI terbaru (v3) di `hino-hmsi/`. Lihat `FORMAT-STANDAR-PROPOSAL.md` bagian "Unsur AI di proposal".
3. Sebelum commit, jalankan `python3 tools/cek-gaya.py` pada file yang ditulis atau diubah. Perbaiki semua temuan, kecuali di kutipan dan salinan sumber.
4. Setiap proyek proposal punya foldernya sendiri (`tanoto/`, `slb-kaltim/`). Jangan mencampur aturan atau aset antarproyek.
5. Kutipan chat dan dokumen sumber ditulis apa adanya. Tafsiran dipisah dan diberi label.
6. Bagian yang harus diisi tim ditandai `[ISI TIM: ...]` dengan stabilo kuning di dokumen.
6a. Setiap kali diminta membuat silabus, tanyakan dulu gaya silabus yang dipakai sebelum mulai. Daftar gaya ada di `FORMAT-STANDAR-PROPOSAL.md` bagian "Gaya silabus yang sudah ada".
7. Versi lama dokumen tidak dihapus saat membuat versi baru (lihat `ATURAN-PROPOSAL.md` bagian 8).
