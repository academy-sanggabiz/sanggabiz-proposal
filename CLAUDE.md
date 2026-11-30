# Panduan untuk Claude di repo ini

Repo ini berisi proposal dan dokumen kerja Sanggabiz.

1. Sebelum menulis apa pun (dokumen, README, laporan, pesan commit, deskripsi PR, jawaban di chat), baca `ATURAN-PENULISAN.md` dan ikuti. Aturan itu berlaku juga untuk balasan Claude kepada pengguna.
2. Untuk proposal, baca juga `ATURAN-PROPOSAL.md` (metode, silabus, anggaran, tempat, bahasa) dan `FORMAT-STANDAR-PROPOSAL.md` (bentuk halaman standar).
2a. Sebelum menulis atau mengubah angka harga apa pun, baca `STANDAR-HARGA.md`: rentang harga acuan dengan sumbernya, rumus keuntungan dan pajak, dan daftar harga yang tidak kami ambil. Harga baru dari vendor dicatat di log harga pada berkas itu. Baca juga `ARAHAN-PRIYO.md` (arahan Pak Priyo soal proses bisnis, fee 10 persen, rincian per baris, honor pembicara, dan konsumsi). Arahan baru dari Pak Priyo atau pimpinan ditambahkan ke berkas itu dengan tanggal.
2b. Untuk proyek yang membuka acara tatap muka berbayar bagi mitra (misalnya kreator online), baca `STANDAR-PENETRASI-OFFLINE.md`.
3. Sebelum commit, jalankan `python3 tools/cek-gaya.py` pada file yang ditulis atau diubah. Perbaiki semua temuan, kecuali di kutipan dan salinan sumber.
4. Setiap proyek proposal punya foldernya sendiri (`tanoto/`, `slb-kaltim/`). Jangan mencampur aturan atau aset antarproyek.
5. Kutipan chat dan dokumen sumber ditulis apa adanya. Tafsiran dipisah dan diberi label.
6. Bagian yang harus diisi tim ditandai `[ISI TIM: ...]` dengan stabilo kuning di dokumen.
6a. Setiap kali diminta membuat silabus, tanyakan dulu gaya silabus yang dipakai sebelum mulai. Daftar gaya ada di `FORMAT-STANDAR-PROPOSAL.md` bagian "Gaya silabus yang sudah ada".
7. Versi lama dokumen tidak dihapus saat membuat versi baru (lihat `ATURAN-PROPOSAL.md` bagian 8).
