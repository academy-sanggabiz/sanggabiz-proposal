# Pelatihan Inclusive WASH in Schools, Proyek AIR SETARA, Plan Indonesia (RfP-IDN/XII/2026/909)

Berkas induk proyek ini. Semua hasil belajar, keputusan, hitungan, dan pekerjaan yang tersisa ada di sini. Temuan baru ditambahkan di bagian yang sesuai, lalu dicatat di bagian 13.

Dibuat 30 Desember 2026. Aturan yang berlaku: `../ATURAN-PENULISAN.md`, `../ATURAN-PROPOSAL.md`, `../STANDAR-HARGA.md`, `../ARAHAN-PRIYO.md`.

Label sumber: **[RFP]** dibaca langsung dari PDF. **[WEB]** halaman aslinya dibaca langsung. **[CARI]** ringkasan pencarian, halaman asli belum dibuka. **[E]** perkiraan Sanggabiz. **[TAFSIR]** bacaan Claude, perlu dicek tim.

## 1. Yang harus dikerjakan sekarang

| Tenggat | Pekerjaan |
|---|---|
| **30 Desember 2026, 17.00 WIB** | Kirim pertanyaan klarifikasi, naskah di `01-PERTANYAAN-KLARIFIKASI.md` |
| 2 Januari 2027 | Empat ahli bersedia, CV masuk. Dua orang harus siap di TTS dan dua orang di Belu pada tanggal yang sama |
| 4 Januari 2027 | Jawaban klarifikasi dari YPII. Sesuaikan asumsi dan harga |
| **5 Januari 2027, 17.00 WIB** | Kirim proposal teknis dan finansial sebagai dua berkas |

Alamat: `Yayasan.Procurement@plan-international.org`. Subjek: `Proposal RfP-IDN/XII/2026/909 – Inclusive WASH in Schools` [RFP].

## 2. Isi folder

| Berkas | Isi |
|---|---|
| `sumber/` | PDF RfP 14 halaman (TOR ada di dalamnya) dan teksnya. Halaman pengadaan hanya menyediakan satu berkas ini |
| `proposal/` | v1 proposal teknis dan finansial, docx dan PDF |
| `alat-bantu/` | Alat Cek WASH Sekolah (Excel): lembar cek 28 butir, rekap, rencana aksi |
| `_build/` | Skrip pembuat proposal dan alat, serta gambar |

Membangun ulang dari `_build/`: jalankan `sh render_alat.sh`, lalu `python3 build_proposal.py`. Huruf Montserrat perlu terpasang supaya PDF sesuai.

Proyek AIR SETARA punya tender lain, RfP 915 tentang studi perubahan perilaku. Berkasnya di folder `plan-air-setara/` pada cabang `claude/magical-ritchie-9c39bp`. Jangan mencampur isi, tetapi samakan nama ahli, tarif, dan legalitas bila keduanya dikirim.

## 3. Ringkasan RfP [RFP]

| Hal | Isi |
|---|---|
| Pemberi kerja | Yayasan Plan International Indonesia (YPII), didukung Danantara Indonesia Trust |
| Pekerjaan | Merancang dan memfasilitasi pelatihan tiga hari per kabupaten, 08.00 sampai 17.00 |
| TTS (Soe) dan Belu (Atambua) | 15 sampai 17 Februari 2027, bersamaan, tentatif |
| Manggarai | 23 sampai 25 Februari 2027, tentatif |
| Peserta | Bappeda, Dinas Kesehatan, Dinas Pendidikan, Puskesmas, kepala sekolah dan guru, komite, komunitas remaja, tim AIR SETARA. Jumlah belum disebut |
| Tempat | Hotel di tiap kabupaten |
| Pelamar | Konsultan individu atau lembaga. Perempuan dan usaha yang dipimpin perempuan didorong ikut |
| Penawaran | Berlaku paling sedikit 30 hari. Pagu tidak disebut |

### 3.1 Keluaran
D1 catatan awal. D2 paket modul, agenda, presentasi, instrumen, pre-test dan post-test, templat rencana aksi. D3 pelatihan di tiga lokasi dan dokumentasi. D4 rencana aksi sekolah dan hasil tes. D5 laporan akhir, per lokasi dan gabungan.

### 3.2 Tujuh modul wajib
1. Konsep, prinsip, standar, dan indikator WASH in Schools.
2. GEDSI, universal design, dan partisipasi anak.
3. Fasilitas air, sanitasi, dan higiene yang inklusif dan aksesibel.
4. Menstrual Hygiene Management (MHM), privasi, keamanan, pengurangan stigma.
5. Climate-Resilient WASH dan mitigasi risiko iklim.
6. Tata kelola, operasi dan pemeliharaan (O&M), pembiayaan, keberlanjutan.
7. Asesmen kebutuhan dan penyusunan rencana aksi.

### 3.3 Penilaian

| Komponen | Poin |
|---|---|
| Pemahaman TOR dan metodologi | 25 |
| Pengalaman organisasi dan portofolio | 15 |
| Kompetensi tim | 20 |
| Rencana kerja dan kesiapan tiga lokasi | 10 |
| Harga: (harga terendah yang lulus teknis dibagi harga kita) x 30 | 30 |

Lulus teknis paling sedikit 49 dari 70.

### 3.4 Syarat personel
S1 bidang relevan, pengalaman paling sedikit lima tahun di WASH, pendidikan, GEDSI, disabilitas, perlindungan anak, atau bidang terkait. Rekam jejak menyusun dan memfasilitasi pelatihan bagi pemda, sekolah, atau organisasi masyarakat. Pengalaman di NTT menjadi nilai tambah.

### 3.5 Hal ganjil di RfP

| Temuan | Sikap kita |
|---|---|
| TOR menulis "RAB detail terlampir", tetapi tidak ada di PDF | Ditanyakan |
| Jumlah peserta dan sekolah tidak disebut | Asumsi 40 peserta per kabupaten, ditulis di proposal finansial |
| Tidak jelas siapa menanggung tempat, konsumsi, dan transport peserta | Dianggap ditanggung YPII dan ditulis di "Tidak termasuk" |
| Jam ditulis WIB atau WITA | NTT memakai WITA |
| Batas klarifikasi 30 Desember, jawaban 4 Januari, kirim 5 Januari | Siapkan proposal penuh sebelum jawaban datang |

## 4. Proyek AIR SETARA itu apa

Tiga strategi proyek [RFP]:
1. **Sarana:** membangun dan memperbaiki sarana air dan sanitasi yang tahan iklim dan inklusif di desa, sekolah, dan Puskesmas.
2. **Kebiasaan:** edukasi dan komunikasi perubahan perilaku sanitasi dan higiene.
3. **Tata kelola:** menguatkan pemda, koordinasi, kebijakan, perencanaan, dan partisipasi warga.

Pelatihan ini berada di antara ketiganya. Sekolah yang mendapat sarana harus punya orang, jadwal, dan biaya untuk merawatnya.

| Fakta | Label |
|---|---|
| Sasaran 156 desa, sekitar 230.000 penerima manfaat atau 60.000 rumah tangga, 86.700 siswa di 867 sekolah, 79 fasilitas kesehatan | [CARI] berita 15 Oktober 2026 |
| Air Setara adalah satu dari tiga program Danantara Indonesia Trust, bersama Asa Nusantara dan Bakti Sehat Nusantara | [CARI] |
| Plan merekrut konsultan WASH Assistant di TTS, Belu, dan Manggarai untuk survei teknis, desain, dan anggaran sarana. Proyek tampaknya masih di tahap awal | [CARI] dan [TAFSIR] |

Angka sasaran tidak dipakai di proposal karena halaman aslinya belum dibaca.

### 4.1 Pekerjaan Plan sebelumnya yang jadi pijakan [WEB]

| Program | Isi yang berguna |
|---|---|
| Buku Panduan STBM di Sekolah/Madrasah, 13 September 2022, bersama Kemenkes, Kemendikbudristek, Kemenag, Kemendagri | Menggabungkan lima pilar STBM dengan kebersihan menstruasi, gender, dan hak anak. **Modul kita harus sejalan dengan buku ini** |
| WINNER, 40 sekolah percontohan di NTB dan NTT termasuk Belu, September 2020 | 94 persen sekolah punya sarana STBM yang aksesibel dan menerapkan MKM. Pendidik sebaya dilatih |
| Water for Women, 2018 sampai 2024, Manggarai, Sumbawa, dan Kota Kupang | Manggarai mencapai pilar 1 dan 2 STBM. Mitra lokal: Konsorsium Disabilitas Kabupaten Manggarai |
| Studi Plan dan SMERU 2018 | 79 persen pelajar perempuan tidak pernah mengganti pembalut di sekolah. Dipakai di proposal |
| Kemendikdasmen, dikutip Plan pada Maret 2026 | 29,93 persen sekolah di NTT dalam kondisi rusak, tertinggi di Indonesia |

## 5. WASH in Schools, dasar singkat

WASH adalah air, sanitasi, dan higiene. Di sekolah ada empat layanan: air minum, toilet, cuci tangan pakai sabun, dan kebersihan menstruasi. "Inklusif" berarti semua anak bisa memakainya sendiri dengan aman.

| Aspek | Yang dilihat |
|---|---|
| Air | Sumber terlindung, tersedia, cukup sampai puncak kemarau |
| Toilet | Terpisah, terkunci dari dalam, berfungsi, bersih, terang |
| Cuci tangan | Air mengalir dan sabun, terjangkau siswa kecil |
| Menstruasi | Ruang berganti, air, tempat sampah tertutup, pembalut darurat, pendidikan bagi siswa perempuan dan laki-laki |
| Akses disabilitas | Jalur landai, ruang gerak, pegangan, keran mudah dijangkau |
| Iklim | Tandon cadangan, air hujan, aman dari bencana, langkah darurat |
| Pengelolaan | Penanggung jawab, jadwal, anggaran di RKAS, suara siswa |

Tujuh aspek ini menjadi susunan Alat Cek WASH Sekolah [TAFSIR].

Rujukan yang masih perlu dibaca di naskah aslinya sebelum modul ditulis:
1. Buku Panduan STBM di Sekolah/Madrasah 2022.
2. Permendikbudristek 22 Tahun 2023 tentang standar sarana. Menurut UNICEF, aturan ini tidak lagi memuat ukuran serinci aturan 2007 [CARI].
3. Permen PUPR 14/PRT/M/2017 tentang kemudahan bangunan. Ramp luar bangunan paling curam 1:12 menurut buku saku Pemprov DKI [CARI]. Ukuran toilet aksesibel belum terkonfirmasi, jadi tidak ditulis di proposal.
4. Indikator WASH sekolah WHO dan UNICEF (JMP) dan panduan sanitasi sekolah di Dapodik.

## 6. Konteks waktu dan tempat

| Hal | Akibat bagi pelatihan |
|---|---|
| Februari musim hujan di NTT | Air tampak cukup. Pemeriksaan harus bertanya tentang bulan kering. Longsor dan penundaan pesawat perlu cadangan hari |
| Rabu Abu sekitar 10 Februari 2027, awal Ramadan sekitar 8 Februari 2027 (perkiraan kalender) | Menu, jeda ibadah, dan jam makan peserta disesuaikan |
| Idulfitri sekitar 10 Maret 2027 | Laporan akhir dijadwalkan minggu 15 Maret |
| Bahasa setempat: Uab Meto di TTS, Tetun di Belu, Manggarai di Manggarai [TAFSIR] | Fasilitator setempat di setiap kabupaten |

## 7. Rancangan yang kami tawarkan

1. Hari 1 mengenali, hari 2 memeriksa, hari 3 merencanakan. Praktik memeriksa sekolah pada sore hari kedua.
2. Hasil utama: satu rencana aksi per sekolah.
3. Kelompok campuran per wilayah. Dinas dan Bappeda memberi masukan saat pameran.
4. Pembeda dari penyedia lain: alat Excel yang sudah jadi, kalender air 12 bulan, perbaikan bahan antara TTS dan Belu dengan Manggarai, serta narasumber penyandang disabilitas.
5. Metode kerja (catatan internal, tidak ditulis di dokumen klien): ADDIE untuk alur, belajar dari pengalaman untuk kegiatan, Kirkpatrick tingkat 1 sampai 3 untuk evaluasi.
6. Silabus memakai gaya C, dokumen portrait. Gaya ditanyakan ke pengguna pada 30 Desember dan belum dijawab, jadi mengikuti bentuk berkas yang diminta RfP. Bila tim ingin versi slide, isinya bisa dipindah.

## 8. Kesiapan Sanggabiz

| Syarat | Yang ada | Celah |
|---|---|---|
| Ahli WASH, GEDSI, iklim, tata kelola | Tidak ada di compro atau repo | **Wajib dicari, empat orang.** Calon: dosen kesehatan masyarakat atau teknik lingkungan di Kupang, mantan staf program WASH di NTT |
| Portofolio WASH | Tidak ada | Proposal menulis apa adanya: keahlian teknis dibawa para ahli |
| Pengalaman dengan Plan | TechPath Bojonegoro, Desember 2025 sampai Maret 2026, 69 peserta (compro) | Konfirmasi izin menyebut sebagai referensi |
| Mengelola pelatihan | LingoTalk, Prakerja, OJK (compro) | Tidak ada |
| Legalitas | Belum ada di repo | Akta, NIB, NPWP, status PKP |

**Penilaian [TAFSIR]:** pengalaman dan tim bernilai 35 dari 70 poin teknis. Tanpa empat CV yang memenuhi syarat, batas lulus 49 hampir pasti tidak tercapai, karena metodologi dan rencana kerja paling banyak menyumbang 35.

## 9. Anggaran v1 [E]

| Kelompok | Jumlah (Rp) |
|---|---|
| Honorarium | 102.000.000 |
| Persiapan materi | 18.000.000 |
| Perjalanan | 15.700.000 |
| Akomodasi dan uang harian | 22.900.000 |
| Transport lokal | 15.100.000 |
| Biaya lain | 7.000.000 |
| Biaya langsung | 180.700.000 |
| Fee 10 persen | 18.070.000 |
| PPN 11 persen | 21.864.700 |
| **Total** | **220.634.700** |

Dasar hitungan:
1. Tarif harian mengikuti log Penabulu di `../STANDAR-HARGA.md`: ketua tim Rp 2.000.000, ahli Rp 1.500.000. Fasilitator Rp 600.000 dan kit Rp 75.000 mengikuti angka standar.
2. Tiket, hotel, mobil, uang harian, bahan praktik, dan asuransi belum punya penawaran. Cek harga sebelum kirim.
3. Uang harian 37 orang-hari: TTS 2 orang x 5, Belu 2 x 6, Manggarai 2 x 6, Kupang ketua tim 3.
4. Ketua tim tetap di Kupang 18 sampai 21 Februari. Tiga malam di sana lebih hemat daripada pulang ke Jawa.
5. Asumsi dua ahli dari Jawa dan dua dari Kupang. Semua dari NTT menghemat sekitar Rp 10 juta tiket.
6. Bila bukan PKP, hapus PPN. Total menjadi Rp 198.770.000 dan nilai harga naik.
7. Bila YPII mencetak bahan, keluarkan Rp 9.000.000.

## 10. Yang harus diisi tim

1. Empat ahli, tiga fasilitator setempat, satu koordinator, dua pengganti: nama, CV, kesediaan tanggal.
2. Penanda tangan dan nomor WhatsApp.
3. Akta, NIB, NPWP, status PKP.
4. Referensi klien yang sudah memberi izin.
5. Izin memakai foto TechPath Bojonegoro (diambil dari compro) dalam dokumen untuk Plan.
6. Persetujuan harga dari Pak Priyo atau Muchson.
7. Uji Alat Cek di Excel dan Google Sheets oleh anggota tim. Hitungannya sudah diperiksa di LibreOffice.

## 11. Sebelum kirim

1. Tidak ada stabilo kuning tersisa.
2. Proposal teknis tidak memuat harga.
3. Jawaban klarifikasi 4 Januari sudah masuk ke asumsi.
4. CV dan legalitas terlampir.
5. Nomor RfP ada di kedua berkas.

## 12. Arahan pengguna untuk proyek ini

30 Desember 2026, kutipan tidak diubah:
> kurang detial menjelaskan, bukan berarti banyak text tapi kalau ngomong teknis butuh sesuatu berikan screnshot nyata dan masukkan ke porposal

> kalau ada tulisan belum di uji coba ya jangan di tulis

Komentar itu semula tentang dokumen lain. Pengguna kemudian menulis bahwa yang dimaksud adalah pekerjaan WASH. Penerapannya: gambar rancangan fasilitas yang sudah ada dan tangkapan layar alat yang benar-benar bisa dibuka, bukan ilustrasi buatan sendiri. Hal yang belum diuji dicatat di berkas ini (bagian 10 butir 7), tidak di proposal.

## 13. Riwayat

| Tanggal | Perubahan |
|---|---|
| 30 Desember 2026 | RfP diunduh dan dibaca penuh. Proposal teknis dan finansial v1, serta Alat Cek WASH Sekolah v1 dibuat |

## 14. Sumber

1. RfP dan TOR: https://planindonesia.org/procurement/rfp-idn-xii-2026-909-pelatihan-wash-in-schools-proyek-air-setara/
2. [WEB] Panduan STBM sekolah: https://planindonesia.org/kementerian-kesehatan-bersama-plan-indonesia-luncurkan-buku-panduan-stbm-di-sekolah-madrasah-demi-mempercepat-target-sdg-2030-2/
3. [WEB] WINNER: https://planindonesia.org/plan-indonesia-tingkatkan-kualitas-sanitasi-sekolah-di-nusa-tenggara-timur-dan-nusa-tenggara-barat/
4. [WEB] Water for Women Manggarai: https://planindonesia.org/6-tahun-wujudkan-akses-air-dan-sanitasi-yang-berketahanan-iklim-dan-inklusif-di-kabupaten-manggarai-ntt/
5. [WEB] Kondisi sekolah NTT: https://planindonesia.org/hadirkan-harapan-plan-indonesia-lee-management-dan-zap-clinic-renovasi-sekolah-bangun-akses-air-bersih-di-ntt/
6. [CARI] Sasaran AIR SETARA: https://www.antaranews.com/berita/5789753/danantara-indonesia-trust-luncurkan-program-air-bersih-hingga-beasiswa
7. [CARI] WASH dan renovasi sekolah: https://www.unicef.org/indonesia/id/media/25121/file/ringkasan-kebijakan-wash-program-renovasi-sekolah.pdf
8. [CARI] Buku saku disabilitas DKI: https://dcktrp.jakarta.go.id/web-dcktrp-be/storage/ppid/informasi_publik/Buku%20Saku%20Disabilitas%20(Final).pdf
9. Gambar rancangan fasilitas: Wikimedia Commons, SuSanA Secretariat, CC BY 2.0. Rincian per gambar di `_build/assets/SUMBER-FOTO.md`.
