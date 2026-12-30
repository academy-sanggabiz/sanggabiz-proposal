# Studi Formatif SBCC, Proyek AIR SETARA, Plan Indonesia (RfP-IDN/XII/2026/915)

Berkas induk proyek ini. Semua hasil belajar, keputusan, hitungan, dan pekerjaan yang tersisa dicatat di sini. Saat ada temuan baru, tambahkan di bagian yang sesuai dan catat di bagian 14.

Dibuat 30 Desember 2026. Aturan yang berlaku: `../ATURAN-PENULISAN.md`, `../ATURAN-PROPOSAL.md`, `../STANDAR-HARGA.md`, `../ARAHAN-PRIYO.md`.

Label sumber: **[RFP]** dibaca langsung dari PDF RfP. **[WEB]** dibaca langsung dari halaman pengumuman. **[CARI]** ringkasan hasil pencarian web yang halaman aslinya belum dibuka. **[E]** perkiraan Sanggabiz. **[TAFSIR]** bacaan Claude yang perlu dicek tim.

## 1. Yang harus dikerjakan sekarang

| Tenggat | Pekerjaan |
|---|---|
| **30 Desember 2026, 17.00 WIB** | Kirim pertanyaan klarifikasi (draf di bagian 11) |
| 31 Desember 2026 | Putuskan ikut atau tidak, lihat syarat tim di bagian 8 |
| 2 Januari 2027 | SBCC Specialist dan tim kreatif terkunci, CV dan portofolio masuk |
| 4 Januari 2027 | Jawaban klarifikasi dari Plan. Sesuaikan proposal |
| **5 Januari 2027, 17.00 WIB** | Kirim proposal. RfP memuat dua tanggal, 5 Januari di halaman 1 dan 6 Januari di bagian 11 serta di situs. Pakai 5 Januari |

Kirim ke `Yayasan.Procurement@plan-international.org` dengan subjek `Proposal RfP-IDN/XII/2026/915 – Social and Behavior Change Communication Formative Study` [RFP]. Proposal teknis dan finansial berupa dua berkas terpisah [RFP].

## 2. Isi folder

| Berkas | Isi |
|---|---|
| `sumber/` | PDF RfP, teksnya, dan salinan pengumuman web |
| `proposal/` | **v2 proposal teknis (PPT dan PDF, 26 slide) adalah yang dipakai.** v1 proposal teknis (Word) disimpan sebagai arsip. Proposal finansial masih v1 |
| `alat-studi/` | Alat kerja yang ditampilkan di proposal: kuesioner rumah tangga, formulir uji materi, panduan FGD dan lembar persetujuan, buku kerja analisis (data simulasi) |
| `_build/` | Skrip v1 (`build.py`) dan v2 (`v2/`), foto, tangkapan layar, contoh lembar balik |

Membangun ulang:

```
cd plan-air-setara/_build && python3 build.py      # v1 dan proposal finansial
bash plan-air-setara/_build/v2/bangun.sh            # v2, dari akar repo
```

Cara memperbarui v2:
1. Teks slide ada di `_build/v2/build_deck.py`, teks sampul di `_build/v2/sampul.json`.
2. Contoh lembar balik ada di `kie.html` dan `kie_kader.html`, dijadikan gambar dengan `node render.js`.
3. Alat studi dibuat dengan `buat_form.py`, `buat_form_uji.py`, `buat_panduan.py`, `buat_analisis.py`. Tiap skrip meminta nama berkas keluaran.
4. Layar ponsel diambil dari formulir yang benar-benar berjalan di ODK Web Forms (paket npm `@getodk/web-forms`). XLSForm diubah dengan `pyxform`, lalu diisi otomatis dengan skrip di `_build/v2/alat/`. Belum dicoba di KoboToolbox sungguhan. Unggah sekali sebelum proposal dikirim, karena slide 13 menyebut KoboToolbox.

Lisensi foto (Wikimedia Commons). Sebut nama pembuatnya setiap kali foto dipakai:

| Foto di `_build/v2/foto/` | Pembuat | Lisensi | Lokasi asli |
|---|---|---|---|
| `tts-lanskap.jpg` | ErwinFCG | CC BY-SA 4.0 | Timor Tengah Selatan |
| `warga-timor-berdiskusi.jpg` | Frieds Koa | CC BY-SA 4.0 | Timor Tengah Selatan, upacara adat Suku Koa, bukan FGD |
| `belu-kebun.jpg` | Fulgens duan | CC BY-SA 4.0 | Belu |
| `manggarai-wae-rebo.jpg` | Fitri Mayeni | CC BY-SA 4.0 | Wae Rebo, Manggarai |
| `cuci-tangan-ember.jpg` | Mayordeeliteman | CC BY-SA 4.0 | Nigeria |
| `cuci-tangan-sabun.jpg` | Serenity | CC BY-SA 3.0 | Tidak disebut |
| `bilas-tangan.jpg` | Justmee3001 | CC BY-SA 4.0 | Nigeria |
| `membuat-tippy-tap-uganda.jpg` | Emmanuel Sabote | CC0 | Uganda |
| `ilustrasi-keran-jeriken-tanzania.jpg` | SuSanA Secretariat | CC BY 2.0 | Tanzania |
| `techpath-1.jpg` sampai `techpath-3.jpg` | Sanggabiz, dari company profile | Milik sendiri | Bojonegoro |

Lisensi BY-SA meminta karya turunannya memakai lisensi yang sama. Contoh lembar balik aman untuk proposal, tetapi materi final untuk Plan harus memakai foto sendiri.

## 3. Ringkasan RfP [RFP]

| Hal | Isi |
|---|---|
| Pemberi kerja | Yayasan Plan International Indonesia (YPII) |
| Proyek | AIR SETARA, didukung Danantara Indonesia Trust (DIT) |
| Pekerjaan | Studi formatif SBCC untuk perilaku air, sanitasi, dan higiene (WASH), lalu desain media KIE |
| Lokasi | Kabupaten Timor Tengah Selatan (Soe), Belu (Atambua), Manggarai, NTT |
| Waktu | Mulai minggu ke-2 Januari 2027, sampai minggu ke-20 |
| Bentuk pelamar | Konsultan individu atau lembaga, dikerjakan sebagai tim |
| Anggaran klien | Tidak disebut |
| Pembayaran | Berbasis keluaran, rinciannya di kontrak |
| Masa berlaku penawaran | Paling sedikit 30 hari sejak batas akhir |
| Kepatuhan | Safeguarding, pencegahan eksploitasi dan pelecehan, etika, kerahasiaan, konflik kepentingan |

### 3.1 Delapan tujuan khusus
1. Memetakan praktik saat ini: 5 Pilar STBM, PHBS sekolah, kebersihan menstruasi, pemakaian dan pemeliharaan sarana, perilaku menghadapi kekeringan dan banjir.
2. Menganalisis pendorong dan penghambat tiap audiens, dari individu sampai kebijakan dan lingkungan.
3. Mengenali tokoh berpengaruh, sumber informasi tepercaya, dan saluran yang efektif.
4. Memetakan norma, nilai, keyakinan, tabu (terutama menstruasi), dan mitos.
5. Mengkaji perilaku bersama dan tata kelola sarana air bersih.
6. Mengkaji program promosi yang sudah ada (STBM, UKS, Posyandu, Puskesmas).
7. Merumuskan strategi SBCC yang memuat GEDSI.
8. Mengembangkan desain media KIE yang siap disebarkan.

### 3.2 Perilaku yang dikaji
1. Stop buang air besar sembarangan, pemeliharaan toilet, pengelolaan tinja balita.
2. Cuci tangan pakai sabun di rumah, sekolah, Puskesmas.
3. Pengolahan air minum dan makanan yang aman.
4. Pengelolaan sampah rumah tangga.
5. Pengelolaan limbah cair rumah tangga.
6. Sanitasi dan kebersihan menstruasi di sekolah dan Puskesmas.
7. Tata kelola sarana air bersih secara bersama dan penghematan air.

### 3.3 Kelompok sasaran

| Lokus | Sasaran |
|---|---|
| Desa | Orang tua, kepala keluarga, remaja, lansia, penyandang disabilitas, kader, Pokja STBM atau AMPL, KPSPAM atau BUMDes, pemerintah desa, tokoh agama, adat, masyarakat |
| Sekolah | Siswa termasuk yang disabilitas, guru, kepala sekolah, komite, orang tua, pengelola UKS |
| Puskesmas | Tenaga kesehatan, kader, pengasuh dan warga yang berkunjung |
| Orang muda 18 sampai 29 tahun | Di desa, Karang Taruna, OMK dan remaja gereja, remaja masjid, kader muda, termasuk yang disabilitas |

### 3.4 Keluaran

**Strategi SBCC dan rencana implementasi:** kerangka perubahan perilaku, profil dan segmentasi audiens, integrasi GEDSI, pesan kunci dan pendukung, tujuan komunikasi, komunikator, saluran dan produk per audiens, jadwal dan frekuensi, risiko dan mitigasi, pemantauan dan keberlanjutan.

**Desain media KIE:** sesuai strategi, bebas stereotip gender, menampilkan perempuan, anak, dan disabilitas secara aktif, ada format mudah akses (teks besar, visual jelas, audio), bahasa dan budaya setempat, diuji coba dan direvisi, diserahkan sebagai berkas induk yang bisa diedit dan dicetak ulang.

### 3.5 Jadwal

| Minggu | Kegiatan | Tempat |
|---|---|---|
| 1 | Inception | Jarak jauh |
| 1 sampai 2 | Instrumen dan protokol: panduan wawancara dan FGD, lembar observasi, kuesioner, formulir persetujuan | Jarak jauh |
| 3 sampai 7 | Pengumpulan data di tiga kabupaten secara paralel | Lapangan |
| 5 | Draf 1, saat data satu kabupaten lengkap | Jarak jauh |
| 7 | Draf 2, saat data tiga kabupaten lengkap | Jarak jauh |
| 8 | Draf final | Jarak jauh |
| 9 | Presentasi temuan | Kupang |
| 10 | Finalisasi strategi | Jarak jauh |
| 8 sampai 20 | Produksi KIE termasuk uji coba | Jarak jauh |

### 3.6 Penilaian

| Komponen | Poin |
|---|---|
| Pemahaman TOR dan metodologi | 25 |
| Pengalaman organisasi dan portofolio | 15 |
| Kompetensi tim | 20 |
| Rencana kerja dan kesiapan tiga lokasi | 10 |
| Harga: (harga terendah yang lulus teknis dibagi harga kita) x 30 | 30 |

Lulus teknis paling sedikit 49 dari 70 poin [RFP].

### 3.7 Berkas yang diminta
1. Surat pengantar, profil badan usaha, dokumen legalitas.
2. Pemahaman TOR, metodologi, agenda dan jadwal, strategi inklusi, manajemen risiko.
3. Komposisi tim, CV personel kunci, pembagian peran, ketersediaan fasilitator di tiap lokasi.
4. Portofolio relevan dan referensi klien bila ada.
5. Penawaran biaya rinci dalam Rupiah: honor per orang per hari, persiapan materi, perjalanan, akomodasi, transport lokal, biaya lain, pajak, total, asumsi, pengecualian.

## 4. SBCC itu apa dan kerjanya seperti apa

SBCC (Social and Behavior Change Communication) adalah cara menyusun komunikasi agar orang benar-benar mengubah kebiasaannya, dengan memperhitungkan orang di sekitarnya, aturan, dan sarana yang tersedia. Contoh: poster cuci tangan tidak banyak berguna bila di rumah tidak ada air mengalir, atau bila air dijatah saat kemarau.

Studi formatif adalah penelitian **sebelum** kampanye dibuat. Hasilnya menjawab: siapa melakukan apa, mengapa, siapa yang didengar, dan lewat saluran apa.

Urutan kerja yang lazim [TAFSIR]:

| Tahap | Yang dilakukan | Hasil |
|---|---|---|
| 1. Kaji dokumen | Data kabupaten, laporan STBM, program yang sudah ada | Daftar hal yang sudah dan belum diketahui |
| 2. Rancang instrumen | Kuesioner, panduan wawancara, lembar observasi, persetujuan | Alat lapangan dalam bahasa setempat |
| 3. Lapangan | Survei rumah tangga, FGD, wawancara, pengamatan | Data per kabupaten |
| 4. Analisis | Mengelompokkan penghambat dan pendorong, memilah audiens | Profil audiens |
| 5. Strategi | Memilih perilaku prioritas, pesan, komunikator, saluran, jadwal | Dokumen strategi |
| 6. Materi KIE | Menulis, menggambar, uji coba, revisi | Berkas induk siap cetak |
| 7. Pemantauan | Menetapkan yang diukur dan kapan | Kerangka pemantauan |

Dua alat baca yang disebut RfP:
1. **COM-B**: sebuah perilaku terjadi bila orang mampu (capability), punya kesempatan (opportunity), dan mau (motivation).
2. **Model sosial ekologi**: perilaku dipengaruhi lapisan diri sendiri, keluarga dan teman, komunitas, lembaga, lalu kebijakan.

KAP (pengetahuan, sikap, praktik) adalah bentuk survei yang biasa dipakai untuk menggambarkan keadaan awal.

## 5. Proyek AIR SETARA dan wilayahnya

| Temuan | Sumber | Label |
|---|---|---|
| Proyek meningkatkan akses WASH yang inklusif dan tahan iklim lewat sarana, edukasi dan komunikasi perubahan perilaku, serta tata kelola | RfP | [RFP] |
| Sasaran 156 desa, sekitar 230.000 penerima manfaat (60.000 rumah tangga), 86.700 siswa di 867 sekolah, 79 fasilitas kesehatan, berjalan sampai 2030 | Berita ANTARA dan kumparan tentang Danantara Indonesia Trust | [CARI] |
| TTS: akses sanitasi layak 70,72 persen, air minum layak 75,48 persen rumah tangga | Media yang mengutip BPS 2025. Label tahun di tabel BPS NTT berbeda (2024) | [CARI] |
| Air minum layak 2024: Belu 86,36 persen, Manggarai 95,54 persen | Tabel BPS NTT | [CARI] |
| Manggarai mendeklarasikan 100 persen stop BABS dan cuci tangan pakai sabun pada 4 Agustus 2022 | Tulisan Plan Indonesia di kumparan | [CARI] |
| Belu disebut sudah 100 persen stop BABS, TTS sekitar 99 persen, tahun data tidak disebut | Jurnal Politeknik Negeri Jember | [CARI] |
| Belu masuk wilayah kekeringan ekstrem, laporan 21 Oktober 2026 | Media Indonesia mengutip Stasiun Klimatologi NTT | [CARI] |

Data ini belum dibuka di sumber aslinya. Sebelum angka masuk proposal, cek di `ntt.bps.go.id` dan situs DIT atau Plan. Angka stunting TTS berbeda antar sumber, jadi tidak dipakai.

Belum ditemukan: data sanitasi layak Belu dan Manggarai, penelitian tabu menstruasi di tiga kabupaten, daftar desa sasaran.

Bahasa setempat [TAFSIR, cek dengan mitra lokal]: TTS banyak memakai Uab Meto (Dawan). Belu memakai Tetun, juga Bunak dan Kemak. Manggarai memakai bahasa Manggarai.

## 6. Hal yang ganjil di RfP

| No | Temuan | Sikap kita |
|---|---|---|
| 1 | Batas kirim 5 Januari (halaman 1) dan 6 Januari (bagian 11 dan situs) | Kirim 5 Januari, tanyakan |
| 2 | "TOR terlampir" disebut, PDF yang diunduh hanya 6 halaman dengan nomor subbab 1.2 dan 1.3 di bagian 4 | Tanyakan apakah ada TOR terpisah |
| 3 | Bagian 7 (personel S1 Teknik, pelatihan pemda) tidak sama dengan bagian 6 (SBCC Specialist S2). Bagian 7 mirip syarat pekerjaan pelatihan | Penuhi keduanya sebisanya, tanyakan mana yang berlaku |
| 4 | Jumlah desa, sekolah, Puskesmas, sampel, dan produk KIE tidak disebut | Tulis asumsi kita dengan angka, supaya harga bisa dibandingkan |
| 5 | Draf 1 di minggu 5 meminta data satu kabupaten lengkap, padahal lapangan paralel sampai minggu 7 | Satu kabupaten dijadwalkan selesai lebih dulu pada minggu 4 |
| 6 | Izin etik penelitian tidak disebut, padahal responden memuat anak | Tanyakan. Komisi etik tidak masuk harga v1 |
| 7 | Lapangan jatuh pada musim hujan (Januari sampai Maret), padahal perilaku kekeringan ikut dikaji | Pakai kalender musim dalam wawancara, siapkan cadangan hari lapangan |

## 7. Rancangan studi yang kami usulkan [E]

| Unsur | Per kabupaten | Total |
|---|---|---|
| Desa | 4 | 12 |
| Sekolah | 2 (satu SD, satu SMP) | 6 |
| Puskesmas | 1 | 3 |
| Survei KAP rumah tangga | 120 | 360 |
| FGD (8 sampai 10 orang) | 8 | 24 |
| Wawancara mendalam dan informan kunci | 15 | 45 |
| Pengamatan sarana (sekolah, Puskesmas, titik air) | 7 | 21 |
| Sesi uji coba KIE | 3 | 9 |

Dasar sampel: 120 rumah tangga per kabupaten memberi gambaran dengan selisih kira-kira 11 poin persen (tingkat keyakinan 95 persen, proporsi 50 persen, efek rancangan 1,5). Cukup untuk membaca pola, tidak untuk membandingkan antar desa. Bila Plan meminta data dasar yang lebih presisi, sampel dan biaya naik.

Produk KIE yang diasumsikan: 6 produk induk (lembar balik, 2 poster, lembar saku menstruasi, infografis tata kelola air, paket pesan audio), masing-masing disesuaikan untuk 3 kabupaten. Cetak tidak termasuk.

## 8. Kesiapan Sanggabiz, dinilai terus terang

| Syarat | Yang kita punya di repo | Celah |
|---|---|---|
| SBCC Specialist S2, 5 tahun studi formatif atau strategi SBCC di WASH, kesehatan, atau pendidikan | Tidak ada | **Wajib dicari.** Calon: dosen kesehatan masyarakat di Kupang, konsultan promosi kesehatan |
| Tim kreatif 3 tahun berportofolio KIE: penulis, desainer, ilustrator | Desain modul dan video pembelajaran (compro) | Portofolio KIE kesehatan atau WASH belum ada |
| Pengalaman dan pemahaman tiga kabupaten | Tidak ada. Compro menyebut pelatihan UMKM di Labuan Bajo, itu Manggarai Barat | Koordinator lokal di tiap kabupaten |
| Pengalaman organisasi | Pelaksana TechPath tahap pertama bersama Plan Indonesia di Bojonegoro, menurut `../jogja-berdaya/05-RISET-PROGRAM-SERUPA.md`. Konfirmasi sebelum kirim | Belum ada studi formatif |
| GEDSI | Compro: layanan Sanggabiz melibatkan ibu dan penyandang disabilitas | Belum ada ahli GEDSI bernama |
| Legalitas | Belum ada di repo | Akta, NIB, NPWP |

**Rekomendasi [TAFSIR]:** ikut hanya bila sampai 2 Januari sudah ada SBCC Specialist yang bersedia namanya dicantumkan dan sebaiknya satu mitra lokal NTT (universitas atau lembaga riset). Tanpa keduanya, nilai tim dan pengalaman hampir pasti di bawah batas lulus 49 poin. Plan mendorong pelamar perempuan, jadi SBCC Specialist perempuan sebagai ketua tim menambah daya tarik, bukan syarat.

Perkiraan nilai teknis bila kedua celah terisi: 52 sampai 58 dari 70 [E].

## 9. Anggaran v1 [E]

Rincian lengkap ada di proposal finansial dan di `_build/build.py`. Setelah mengubah skrip, salin total barunya ke tabel ini:

| Kelompok | Jumlah (Rp) |
|---|---|
| Honorarium | 389.400.000 |
| Persiapan instrumen dan materi | 24.000.000 |
| Perjalanan | 47.800.000 |
| Akomodasi dan uang harian | 38.400.000 |
| Transport lokal | 45.600.000 |
| Biaya lain (responden, FGD, transkrip, akses disabilitas) | 64.250.000 |
| Biaya langsung | 609.450.000 |
| Fee 10 persen | 60.945.000 |
| PPN 11 persen | 73.743.450 |
| **Total** | **744.138.450** |

Dasar:
1. Susunan baris mengikuti permintaan RfP. Fee 10 persen dan PPN mengikuti `../STANDAR-HARGA.md` bagian 2.
2. Tarif harian mengikuti proposal Penabulu (ketua 2.000.000, tenaga ahli 1.500.000 per hari), diturunkan untuk peran lapangan. Semuanya [E].
3. Tiket Jakarta atau Yogyakarta ke Kupang Rp 2.500.000 sekali jalan [CARI, kisaran Rp 2.000.000 sampai 3.850.000]. Penerbangan dalam NTT, hotel, sewa mobil, dan uang harian [E], belum ada penawaran.
4. Harga memberi 30 poin dengan rumus harga terendah. Bila pesaing menawar Rp 500 juta, nilai harga kita sekitar 20 dari 30.

Cara menurunkan harga tanpa mengubah tarif, urut dari yang paling aman:
1. Survei 90 rumah tangga per kabupaten.
2. Produk induk KIE 4, bukan 6.
3. Kunjungan lapangan tenaga ahli dikurangi, digantikan pendampingan daring.
4. Bila bukan PKP, baris PPN dihapus.

## 10. Daftar isian tim

1. Nama, CV, dan kesediaan SBCC Specialist.
2. Analis data, ahli GEDSI dan perlindungan anak, tiga koordinator kabupaten.
3. Penulis, desainer, ilustrator, dan tautan portofolio.
4. Mitra lokal NTT bila ada.
5. Akta, NIB, NPWP, status PKP.
6. Penanda tangan surat pengantar dan nomor WhatsApp.
7. Referensi klien. Minta izin Plan Bojonegoro sebelum menyebut nama kontak.
8. Kebijakan safeguarding Sanggabiz. Bila belum ada, tulis bahwa tim mengikuti kebijakan YPII.
9. Keputusan harga (bagian 9) dan persetujuan Pak Priyo atau Muchson.

## 11. Draf pertanyaan klarifikasi (kirim sebelum 30 Desember, 17.00 WIB)

Subjek: `Klarifikasi RfP-IDN/XII/2026/915 – Social and Behavior Change Communication Formative Study`

> Yth. Tim Pengadaan Yayasan Plan International Indonesia,
>
> Kami dari Sanggabiz sedang menyusun proposal untuk RfP-IDN/XII/2026/915. Mohon penjelasan atas hal berikut.
>
> 1. Batas pengiriman proposal tertulis 5 Januari 2027 di halaman pertama dan 6 Januari 2027 di bagian 11. Tanggal mana yang berlaku?
> 2. Apakah ada dokumen TOR terpisah selain PDF RfP enam halaman? Bila ada, mohon dikirimkan.
> 3. Berapa jumlah desa, sekolah, dan Puskesmas yang menjadi lokasi studi per kabupaten? Apakah daftar desa sasaran sudah ditetapkan?
> 4. Apakah studi ini juga diharapkan menghasilkan data dasar kuantitatif? Bila ya, apakah ada ketentuan jumlah sampel?
> 5. Berapa jumlah dan jenis produk KIE yang diharapkan, dan dalam bahasa apa saja? Apakah biaya cetak dan penggandaan termasuk?
> 6. Apakah persetujuan komisi etik diperlukan? Bila ya, siapa yang mengurus dan membiayainya?
> 7. Persyaratan pada bagian 6 dan bagian 7 berbeda. Apakah keduanya berlaku untuk seluruh tim?
> 8. Apakah ada pagu anggaran, dan bagaimana termin pembayaran berbasis keluaran?
> 9. Untuk presentasi di Kupang pada minggu ke-9, apakah biaya tempat dan peserta ditanggung YPII?
> 10. Apakah laporan akhir diminta dalam Bahasa Indonesia dan Bahasa Inggris?
>
> Terima kasih.
>
> Hormat kami,
> [ISI TIM: nama, jabatan, nomor WhatsApp]
> Sanggabiz

## 12. Draf surel pengiriman proposal

Kepada: `Yayasan.Procurement@plan-international.org`

> Yth. Tim Pengadaan Yayasan Plan International Indonesia,
>
> Bersama surel ini kami mengajukan proposal untuk RfP-IDN/XII/2026/915. Terlampir proposal teknis dan proposal finansial sebagai dua berkas terpisah, beserta CV tim dan dokumen legalitas. Penawaran berlaku 45 hari sejak batas akhir pemasukan.
>
> Hormat kami,
> [ISI TIM: nama, jabatan, nomor WhatsApp]

## 13. Sebelum kirim

1. Semua bagian berstabilo kuning terisi.
2. Jawaban klarifikasi 4 Januari sudah dimasukkan ke asumsi.
3. Proposal teknis tidak memuat harga.
4. CV dan legalitas terlampir.
5. Angka wilayah di bab latar sudah dicek ke sumber asli, atau dihapus.
6. Janji baru di v2 disetujui ketua tim: kunjungan ulang 1 dari 10 rumah, dua pembaca transkrip, ambang 8 dari 10 orang saat uji materi, laporan setiap Jumat. Semuanya [E] dan belum punya baris biaya sendiri.
7. Tahun di slide 2 sampai 8 mengikuti rujukan standar, tidak diubah.

## 14. Riwayat

| Tanggal | Perubahan |
|---|---|
| 30 Desember 2026 | Berkas dibuat. RfP diunduh dan dibaca penuh. Proposal teknis dan finansial v1 disusun |
| 30 Desember 2026 | Proposal teknis v2 berbentuk PPT. Arahan tim: lebih dalam tanpa menambah teks, tangkapan layar nyata, gambar dari internet, tanpa tulisan "belum diuji coba". Alat studi dibuat sungguhan di `alat-studi/` |

## 15. Sumber

1. RfP-IDN/XII/2026/915, `sumber/`.
2. Pengumuman: https://planindonesia.org/procurement/call-for-proposal-rfp-idn-xii-2026-915-social-and-behavior-change-communication-formative-study/
3. [CARI] https://www.antaranews.com/berita/5789753/danantara-indonesia-trust-luncurkan-program-air-bersih-hingga-beasiswa
4. [CARI] https://kumparan.com/kumparanbisnis/danantara-luncurkan-program-beasiswa-dan-program-air-bersih-28OH6helaRV
5. [CARI] https://www.nttonlinenow.com/new-2016/2026/04/30/5-fakta-tentang-krisis-air-bersih-dan-sanitasi-di-timor-tengah-selatan/
6. [CARI] https://ntt.bps.go.id/en/statistics-table/2/MTc5MiMy/persentase-rumah-tangga-dengan-akses-air-minum-layak.html
7. [CARI] https://kumparan.com/plan-indonesia/manggarai-jadi-kabupaten-pertama-capai-100-cuci-tangan-pakai-sabun-dan-stop-bab-1yb10ymFnf8
8. [CARI] https://publikasi.polije.ac.id/j-remi/article/download/4085/2324/22168
9. [CARI] https://mediaindonesia.com/nusantara/947064/kekeringan-ekstrem-landa-8-wilayah-ntt-embung-di-kupang-mulai-mengering
10. [CARI] Harga tiket: https://www.traveloka.com/en-en/flight/route/Jakarta-Kupang.JKTA.KOE
