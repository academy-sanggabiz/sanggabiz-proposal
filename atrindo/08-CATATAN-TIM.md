# Catatan tim: PT Atrindo Asia Global, pelatihan manajer

Dibuat 31 Desember 2026. Proposal: `proposal/v3 ...pptx` dan PDF, 23 slide. v1 dan v2 disimpan sebagai arsip dengan skrip `_build/build_deck_v1.py` dan `build_deck_v2.py`. Slide 1 sampai 8 dari rujukan standar, isi mulai slide 9. Gaya silabus: B dengan bentuk Tipe 4, dipilih Claude dari permintaan "layout biasanya".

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

## Harga v2 dan v3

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
3. Slide 8 menyebut "Other 200 Clients", sedangkan rate card "100 Clients". Samakan bila perlu.
4. Future Market dan Risk Management tidak tercantum sebagai topik di rate card. Materinya perlu disiapkan khusus.
5. Isi contoh action plan adalah rekaan dan sudah diberi keterangan.
6. Ikon dari Lucide, lisensi ISC, bebas dipakai komersial.

## Cara membuat ulang

Jalankan `node atrindo/_build/render_lembar.js` dan `node atrindo/_build/render_ikon.js`, lalu `python3 atrindo/_build/build_deck.py`.
