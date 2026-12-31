# Catatan tim: PT Atrindo Asia Global, pelatihan manajer

Dibuat 31 Desember 2026. Proposal: `proposal/v6 ...pptx` dan PDF, 21 slide. v1 sampai v5 disimpan sebagai arsip dengan skrip `_build/build_deck_v1.py` sampai `build_deck_v5.py`. Slide 1 sampai 6 dari rujukan standar, isi mulai slide 7. Gaya silabus: B dengan bentuk Tipe 4, dipilih Claude dari permintaan "layout biasanya".

## Permintaan klien (ditulis apa adanya)

> - Format dan Durasi: Offline (tatap muka), estimasi 2–3 hari
> - Peserta: 5–7 orang dengan jabatan Manager
> - Area Lokasi: Jakarta Selatan (kantor pusat kami di Wisma Pede, Tebet)
> - 7 Topik Wajib: People Management, Risk Management, Future Market, Growth Mindset, Sales Management, Leadership, Managerial / Business Knowledge
> - Untuk tanggal pelaksanaan saat ini masih belum ditetapkan.

Dokumen yang diminta: rincian biaya 2 dan 3 hari dengan yang termasuk dan belum, silabus tujuh topik, profil trainer, dan waktu persiapan. Arahan tim: pakai kerangka dan profil Ibu Dwi Andi (DA), yang menjadi trainer utama.

## Arahan revisi v2 (31 Desember 2026, ditulis apa adanya)

> Harganya 20juta/8 jam offline exclude transportasi, konsumsi, akomodasi. Terus untuk yang PPN kita non PKP jadi dikenakan PPH 0,5%. Buat lebih cantik dong isiannya, ga wordy banget

## Arahan revisi v3 dari Bu DA (31 Desember 2026, ditulis apa adanya)

> Dari Strategi Menuju Eksekusi
> Bahasa-bahasa nya very AI dan aneh 🥲 Tolong di redo copywriting nya Gaes

Judul sampul memakai kalimat Bu DA. Teks slide 9 sampai 23 dan contoh action plan ditulis ulang. Harga, jadwal, dan tata letak tetap.

## Arahan revisi v4 (31 Desember 2026, ditulis apa adanya)

> Halaman 3-4 dicut aja

Slide "What Our Experts Have Done" dan "Why We Exist" dibuang. Isi lain sama dengan v3. Tafsiran Claude: ini khusus proposal Atrindo, jadi standar slide 1 sampai 8 di `FORMAT-STANDAR-PROPOSAL.md` tidak diubah.

## Arahan revisi v5 (31 Desember 2026, ditulis apa adanya)

> Halaman 4-5 dicut aja, terus itu yang bagian framework bagian define, design, deliver, dan discuss di rapiin lagi sampingannya. Apakah itu gambar?

Nomor halaman dibaca menurut v3. Slide "Why We Exist" dan "Impact Progress" dibuang, dan "What Our Experts Have Done" yang dibuang di v4 dikembalikan. Slide Framework disusun ulang karena keterangannya tidak sejajar di berkas rujukan. Rujukan standar belum diubah.

## Arahan revisi v6 (31 Desember 2026, ditulis apa adanya)

> perbaiki ukuran keterbacaan font di page 7 ke bawah utamanya bagian body dengan disesuaikan seperti ukuran font di page 5

Body slide 7 sampai 21 menjadi 24 pt atau lebih, sama dengan body slide 5. Tata letak disusun ulang supaya muat. Pada jadwal 3 hari, Business Knowledge menjadi 09.30 - 10.30 dan studi kasus KPI 10.45 - 12.00.

## Harga v2 sampai v6

| | 2 hari | 3 hari |
|---|---|---|
| Rp 20.000.000 per hari (8 jam) | 40.000.000 | 60.000.000 |
| PPh final 0,5%, di dalam harga | 200.000 | 300.000 |

Tafsiran Claude:
1. Delapan jam dihitung 09.00 - 17.00 termasuk istirahat.
2. Modul, sertifikat, dan laporan evaluasi masuk harga, karena arahan hanya mengecualikan transportasi, konsumsi, dan akomodasi.
3. PPh 0,5 persen ditanggung Sanggabiz dari harga itu, tidak ditambahkan ke tagihan.
4. Baris fee 10 persen tidak dipakai karena harga ditetapkan tim sebagai paket. Ini berbeda dari `STANDAR-HARGA.md` bagian 2.
5. Fasilitator pendamping dihapus. Bu DA mengajar sendiri.

## Dicek sebelum dikirim

1. **PPh final 0,5 persen.** Menurut ringkasan pencarian berita Juni 2026, PP 20 Tahun 2026 mengeluarkan PT biasa dari tarif ini. PT yang terdaftar sebelumnya boleh memakai sampai jangka waktunya habis. Teks peraturan belum dibaca. Cek ke bagian pajak apakah Sanggabiz masih berhak.
2. Jadwal Bu DA, dan persetujuannya atas penempatan tujuh topik ke R.E.A.L.
3. Waktu persiapan 4 minggu dan laporan 7 hari kerja adalah usulan Claude.
4. Ruang dan proyektor ditulis di luar harga karena acara di kantor Atrindo. Klien belum mengonfirmasi.

## Daftar cek klaim

1. Bidang usaha Atrindo (pengendalian hama) berasal dari ringkasan pencarian profil Glints dan JobStreet, 31 Desember 2026. Halamannya belum dibuka langsung.
2. Angka 400+, 100+, 50+, foto, dan testimoni diambil dari Rate Card 2026. Testimoni dikutip satu kalimat utuh.
3. Slide 6 menyebut "Other 200 Clients", sedangkan rate card "100 Clients". Samakan bila perlu.
4. Future Market dan Risk Management tidak tercantum sebagai topik di rate card. Materinya perlu disiapkan khusus.
5. Isi contoh action plan adalah rekaan dan sudah diberi keterangan.
6. Ikon dari Lucide, lisensi ISC, bebas dipakai komersial.

## Cara membuat ulang

Jalankan `node atrindo/_build/render_lembar.js` dan `node atrindo/_build/render_ikon.js`, lalu `python3 atrindo/_build/build_deck.py`.
