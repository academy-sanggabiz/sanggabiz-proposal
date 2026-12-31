# FORMAT STANDAR PROPOSAL SANGGABIZ

Empat bentuk halaman yang sudah dipakai Sanggabiz dan menjadi standar bila dibutuhkan. Contoh gambarnya ada di `reference/format-standar/`. Tidak semua proposal memakai keempatnya. Pakai sesuai isi.

## Unsur yang sama di semua halaman
| Unsur | Isi |
|---|---|
| Kepala halaman | Logo Sanggabiz di kiri atas dengan bingkai tipis, tahun di kanan atas, garis hitam tipis di bawahnya |
| Kaki halaman | Garis hitam tipis, lalu tiga butir kontak dengan ikon bulat teal: WhatsApp (0877-7413-4288), situs (www.sanggabiz.com), surel (partnership@sanggabiz.com) |
| Judul halaman | Huruf kapital, tebal, rata tengah, warna teal-cyan `#34BDCF` |
| Warna pendukung | Biru `#0071CE`, abu `#D9D9D9`, ungu muda `#E2A9F1` untuk label, hitam untuk garis tabel |
| Latar | Putih. Pengecualian: halaman strategi dan metode berlatar biru penuh |
| Tabel | Garis hitam tipis, baris judul abu muda `#F2F2F2` dengan huruf tebal, kolom pertama tebal |

## Tipe 1: Kurikulum pembelajaran
Contoh: `01-kurikulum-pembelajaran.png` dan varian slide `04-materi-dan-silabus-per-bab.png`.
- Satu tabel, satu baris per modul. Lima kolom: **Topik atau modul**, **Aktivitas pembelajaran (andragogi)**, **Alat atau media pelatihan**, **Indikator capaian peserta**, **Output konkret**.
- Isi sel berupa kalimat ringkas yang menggambarkan kegiatan nyata, bukan istilah umum.
- Varian slide per bab (contoh 04): halaman landscape, judul dua warna (hitam dan teal `#0E8A8A`), logo Sanggabiz dan logo klien di kanan atas. Tabel berkepala teal `#15908F` dengan huruf putih tebal. Kolom: **Bab dan fokus** (sel gabungan berlatar teal muda `#D7ECEC`, berisi judul bab dan kalimat "Fokus" miring), **Topik**, **Outline materi** (butir), **Tujuan pembelajaran**, **Format materi** (teal tebal, misalnya "Teori, Video"). Baris selang-seling putih dan `#F2F8F9`.
- Dipakai untuk: silabus program multi-bab atau multi-modul.
- Sejak 3 November 2026: label kolom memakai bahasa sehari-hari, tanpa kata "andragogi" atau istilah akademik lain di dokumen klien (`ATURAN-PROPOSAL.md` bagian 0 dan 10).

## Tipe 2: Timeline kegiatan (gantt)
Contoh: `02-timeline-gantt.png`.
- Judul "TIMELINE KEGIATAN". Di bawahnya blok biru `#0071CE` berisi satu kalimat durasi program (angka durasi ditebalkan) dengan foto kegiatan di kanan.
- Tabel gantt: kolom **No**, **Tahapan kegiatan**, lalu satu kolom sempit per bulan (atau minggu). Sel aktif diisi warna gelap dengan huruf putih "V". Satu tahapan boleh aktif di beberapa bulan.
- Tahapan memuat jumlah sasaran bila ada, misalnya "Sosialisasi tatap muka (luring 500 peserta)".
- Dipakai untuk: program yang berlangsung lebih dari satu hari.

## Tipe 3: Strategi dan metode pelaksanaan
Contoh: `03-strategi-dan-metode-pelaksanaan.png`.
- Latar biru penuh `#0071CE`. Judul putih, tebal, huruf kapital, kiri atas. Kaki halaman tetap strip putih dengan kontak.
- Alur bernomor 1 sampai 8 berbentuk zig-zag. Tiap tahap adalah kotak abu `#D9D9D9` bersudut bulat dengan lingkaran nomor teal `#33BCCF`, judul tahap, deretan ikon kegiatan dengan teks di bawahnya, dan label ungu muda `#E2A9F1` berisi jumlah peserta atau dokumen keluaran (misalnya "#200 Peserta").
- Panah putih menghubungkan kotak mengikuti urutan.
- Dipakai untuk: gambaran pelaksanaan end to end yang rinci pada program besar.

## Tipe 4: Silabus satu hari (standar silabus Sanggabiz)
Ditetapkan 12 November 2026 sebagai standar silabus. Rujukan: `reference/format-standar/05-silabus-satu-hari-rujukan.pptx` dan gambar per halaman di `reference/format-standar/05-silabus-satu-hari/`. Berkas rujukan berasal dari proposal In-House Training Pelayanan Inklusif PT BPR NBP 27. Contoh penerapan: `asia-pramulia/proposal/` dengan skrip `asia-pramulia/_build/build_deck.py`.

Bentuk umum: landscape 16:9. Kepala halaman berisi logo Sanggabiz kiri dan tahun kanan, dengan garis ungu `#8B5CF6`. Kaki halaman berisi garis hitam dan tiga kontak dengan ikon bulat. Judul huruf kapital tebal rata tengah, warna `#111111`, dengan satu baris subjudul abu di bawahnya. Font Inter untuk isi dan Montserrat untuk label. Warna utama teal `#15908F` (kepala tabel), teal muda `#D7ECEC` (kolom pertama), selang-seling `#F2F8F9`, navy `#13314F` dan `#145B78` (kepala kartu), ungu muda `#FBF3FE` dengan garis `#E2A9F1` (kotak catatan).

Urutan halaman:
| Halaman | Isi |
|---|---|
| Silabus satu hari | Judul "SILABUS PELATIHAN: ...", subjudul (program, klien, kota, jumlah peserta, jam), dua baris gambaran, tiga kartu angka (angka besar teal, label kapital, satu kalimat), lalu tabel rundown tiga kolom: Waktu (WIB), Kegiatan, Yang terjadi. Baris rehat miring dan abu |
| Rincian modul | Dua modul per halaman. Tabel lima kolom: Modul (label teal, judul tebal navy, jam), Yang dipelajari (butir), Kegiatan peserta (butir yang menggambarkan kejadian nyata), Alat dan media ("Alat:" dan "Media:" teal tebal), Hasil (satu kalimat) |
| Yang didapat klien | Tiga kartu berkepala navy: untuk peserta, untuk atasan atau manajemen, cara kami memastikan hasilnya. Di bawahnya satu kotak catatan ungu muda dengan kalimat pembuka tebal |
| Contoh aset | Gambar aset yang dibawa pulang peserta dengan label kecil teal, ditambah tiga kotak keterangan: Apa ini, catatan, Dipakai di |
| Rincian anggaran | Tabel per baris dengan volume dan harga satuan, dikelompokkan per tahap, satu baris Fee 10 persen, total sudah termasuk pajak. Di kanan: kartu total, kartu "Sudah termasuk", kartu "Disediakan klien", dan catatan efisiensi. Angka mengikuti `STANDAR-HARGA.md` |

Halaman tambahan yang boleh dipakai bila program membutuhkannya: halaman alur (kartu per sesi yang menunjukkan hasil yang diteruskan ke sesi berikutnya) dan halaman daftar alat bantu (tabel Alat, Isi, Bentuk).

Cara membuat: salin bentuk dari berkas rujukan, lalu ganti isinya. Jangan menggambar ulang dari nol, supaya ukuran dan warnanya sama persis. Lihat `asia-pramulia/_build/build_deck.py` sebagai contoh.

## Tipe 4, catatan penerapan di pest-control
Catatan penggabungan 30 November 2026: standar Tipe 4 ditulis di dua sesi berbeda pada hari yang sama. Rincian utamanya di bagian sebelum ini. Bagian ini mencatat bentuk yang dipakai di `pest-control/`. Tim perlu menyatukan keduanya bila ada perbedaan.

Contoh: `05-silabus-dan-alat-bantu-IHT-Asia-Pramulia.pptx` (dan PDF-nya). Ditetapkan tim sebagai standar silabus pelatihan pada 12 November 2026, menggantikan bentuk spreadsheet untuk pelatihan korporat satu hari. Dipakai pertama di `pest-control/`.
- Slide 16:9 berlatar putih. Kepala: logo Sanggabiz kiri, tahun kanan, garis ungu `#8B5CF6`. Kaki: garis hitam tipis dan tiga kontak dengan lingkaran cyan `#34BDCF`.
- Judul huruf kapital Montserrat tebal, hitam, rata tengah. Subjudul Inter kecil abu. Isi memakai Inter.
- Urutan halaman: (1) ringkasan dengan tiga kotak angka (topik, kasus atau peserta, alat) dan tabel rundown, (2) alur empat sesi berupa kartu berkepala biru tua `#145B78` dengan butir Topik, Pertanyaan, Diteruskan, dan kotak kasus pelatihan berlatar ungu muda, (3) satu slide per sesi berisi tabel kepala teal `#15908F`, (4) hasil untuk peserta, manajemen, dan cara memastikan hasil, ditambah kotak fasilitator, (5) toolkit alat bantu, (6) contoh alat bantu dengan tangkapan layar lembar kerja dan tiga kotak samping (Apa ini, Data kasus, Dipakai di).
- Tabel sesi: kolom Topik (latar teal muda `#D7ECEC`, nomor topik, judul, jam), Yang dipelajari, Kegiatan peserta, Alat dan media, Hasil. Di `pest-control/` kolom kedua diberi "Tujuan" dengan kata kerja Bloom, kegiatan diberi menit, dan kolom Hasil memuat Output dan Ukuran, agar memenuhi `ATURAN-PROPOSAL.md` bagian 3.
- Satu kasus latihan dipakai sepanjang hari dan hasil satu sesi diteruskan ke sesi berikutnya. Data kasus ditulis sebagai buatan Sanggabiz, bukan data klien.
- Alat bantu berupa lembar kerja Excel dengan rumus hidup yang dibawa pulang peserta.

## Standar proposal PPT: slide 1 sampai 8 lebih dulu
Ditetapkan 23 Desember 2026. Rujukan terbaru: `reference/standar-proposal-ppt/RUJUKAN Proposal PPT Sanggabiz - Resinda v5 (mentahan).pptx` (20 slide, 20 x 11,25 inci). Kutipan chat, tidak diubah:

> simpen dong proposal nya mentahan ya, disimpen semua sebagai rujukan terbaru, terus abis itu kamu pelajari dan gunakan gaya proosal page 1 - 8 100% sama tanpa mengubah apapun, baru di slide 9 masukkan propsal yang kamu buat tadi. jadi gabungkan keduanya agar sesuai standart terbaru ini ? paham ? untuk propsal ppt kedepan ingat juga kalau slide 1-8 harusa da sebelum silabus diberikan,

Cara menerapkan (tafsiran Claude, koreksi bila keliru):
1. Setiap proposal PPT diawali slide 1 sampai 8 dari rujukan, tanpa mengubah apa pun. Pengecualian: teks sampul (judul, keterangan program, tanggal, peserta, nama klien, bulan pengajuan) diganti sesuai klien.
2. Isi slide pembuka: (1) sampul, (2) layanan Sanggabiz, (3) pengalaman para ahli, (4) alasan Sanggabiz ada, (5) kemajuan dampak, (6) kerangka pelatihan, (7) bidang pelatihan, (8) klien.
3. Isi khusus klien mulai slide 9. Urutan yang dipakai di Resinda: yang kami pahami, alur program, silabus per hari, rincian modul, gambaran kegiatan bergambar, yang didapat klien, contoh bawaan peserta, anggaran, langkah berikutnya.
4. Cara membuat: susun slide isi 16:9 (13,33 x 7,5 inci), lalu gabungkan dengan `python3 tools/gabung_proposal.py ISI.pptx KELUARAN.pptx --lewati 0 --sampul sampul.json`. Jangan menggambar ulang slide 1 sampai 8.
5. Slide 6 memuat kerangka Define, Design, Deliver, Discuss. `ATURAN-PROPOSAL.md` bagian 1 butir 2 melarang kerangka itu. Untuk proposal PPT, arahan 23 Desember 2026 di atas yang diikuti sampai tim memutuskan lain.

## Unsur AI di proposal
Ditetapkan sebagai standar pada 31 Desember 2026 oleh pengguna akun academy, dari usulan Muchson (Head Academy Sanggabiz) 30 Desember 2026. Kutipan chat, tidak diubah:

> tambahkan bau2 AI ya, ai di setiap langkah kalau emang masuk akal
> kayaknya itu bisa jadi standart proposal kedepan deh, apapun ada bau AI nya kwwkw

> gak usah dulu, sekarang push semua ke repo ya, dan jadikan standart baru kita

Cara menerapkan (tafsiran Claude, koreksi bila keliru):
1. Untuk setiap proposal baru, periksa langkah mana yang terbantu AI. Tulis hanya yang masuk akal untuk kegiatan itu.
2. Pakai satu halaman berisi tiga kolom: langkah, yang dibantu AI, dan yang diperiksa manusia. Lalu masukkan kegiatannya ke silabus.
3. Tulis cara menjaga data klien dan alat AI yang diizinkan klien. Jangan menjanjikan angka hasil dari AI tanpa dasar.
4. Bila ada produk yang bisa dicoba, sertakan tautan demo dengan data rekaan. Beri tahu bila bagian AI di demo hanya simulasi.
5. Rujukan isi (slide 7 dan seterusnya, karena versi ini tanpa slide 4 dan 5 standar): `hino-hmsi/proposal/v9 Proposal Inventory Data Automation - PT HMSI.pptx`. Slide 10 untuk peran AI, slide 11 sampai 15 untuk AI di dalam jadwal dan silabus, slide 16 dan 17 untuk demo, slide 18 untuk profil trainer. Skripnya `hino-hmsi/_build/build_deck.py`.
6. Slide 1 sampai 8 tetap diambil dari rujukan Resinda pada bagian "Standar proposal PPT".
7. Rujukan demo dashboard: `hino-hmsi/demo-dashboard/index.html`. Untuk klien lain, salin ke folder proyeknya lalu ganti isi dan data rekaannya.

## Gaya silabus yang sudah ada
Arahan tim, 26 November 2026: **setiap kali diminta membuat silabus, tanyakan dulu gaya mana yang dipakai.** Jangan memilih sendiri. Pilihan saat ini:

| Gaya | Bentuk | Contoh | Cocok untuk |
|---|---|---|---|
| A. Gaya Plan | Excel berjenjang: tab Timeline, satu tab per chapter dengan kepala modul (rujukan SKKNI, prasyarat, tools, aspek kompetensi, tujuan berkode Bloom), tab Detail Kelas berisi rundown menit | `plan-bojonegoro/silabus/` dan spesifikasinya di `plan-bojonegoro/01-SPESIFIKASI-SILABUS.md` | Program panjang banyak pertemuan, klien yang meminta rujukan SKKNI atau silabus sebagai lampiran |
| B. Gaya slide | PowerPoint 16:9 landscape: sampul teal tua, kebutuhan dan hasil, alur program dan metode, satu slide tabel per modul (Modul & fokus, Topik, Outline materi, Tujuan pembelajaran, Format), rundown, persiapan dan evaluasi Kirkpatrick, hasil yang dibawa pulang | `reference/gaya-silabus/` (deck MyFundAction). Penerapan terbaru dengan visual SVG dan contoh modul: `mmpp-empathy-leadership/silabus/v3 ...pptx`, skrip `mmpp-empathy-leadership/_build/` (`build_visual.py`, `build_modul_contoh.py`, `build_silabus.py`). Penerapan untuk program berjenjang banyak hari: `pak-dah/silabus/` dengan isi sesi di `pak-dah/_build/data_silabus.py` | Pelatihan 1 sampai 3 hari, silabus yang dikirim atau dipresentasikan langsung ke klien |
| C. Gaya dokumen portrait | Silabus sebagai bab di proposal Word A4, memakai Tipe 1 di atas | Proposal docx di `slb-kaltim/proposal/` dan `pim-wla/proposal/` | Proposal lengkap dalam satu dokumen |

Gaya baru yang dipakai tim ditambahkan ke tabel ini dengan contohnya.

## Visual SVG di slide
Arahan tim, 26 November 2026: slide yang isinya bisa digambar dibuat sebagai visual, bukan teks.
1. Yang divisualkan: kebutuhan ke hasil, data riset, alur program, ringkasan modul, rundown hari, alat kerja, persiapan, evaluasi, hasil yang dibawa pulang.
2. Yang tetap tabel: silabus per modul dan aktivitas per topik, karena isinya rinci dan dibaca baris per baris.
3. Visual dibuat sebagai SVG dengan warna keluarga teal dan biru di atas, huruf Arial. Di pptx, SVG ditanam bersama PNG cadangan supaya tetap tajam di PowerPoint dan tetap tampil di aplikasi lain. Contoh dan alat bantunya: `mmpp-empathy-leadership/_build/svgkit.py` dan `build_visual.py`.
4. Grafik angka hanya dari data yang ada dan menyebut sumbernya di dalam gambar (`ATURAN-PROPOSAL.md` bagian 7).

## Standar minimal modul
Setiap modul peserta yang kita buat, termasuk contoh modul di proposal, memuat delapan bagian berikut. Contoh: `mmpp-empathy-leadership/modul-contoh/` (M3 dan M4).

| No | Bagian | Isi minimal |
|---|---|---|
| 1 | Sampul dan status | Judul modul, program, klien, versi, label DRAF atau CONTOH |
| 2 | Peta modul | Tujuan berkode Bloom, durasi per topik, posisi di program, yang dibawa pulang, ukuran keberhasilan, alasan modul ini penting |
| 3 | Konsep inti bergambar | Satu halaman per konsep dengan satu diagram |
| 4 | Contoh lengkap | Contoh utuh dari konteks klien. Diberi label rekaan bila belum dari asesmen. Sertakan kesalahan yang sering terjadi |
| 5 | Lembar kerja | Diisi peserta di kelas, dengan waktu pengerjaan |
| 6 | Alat ukur | Lembar cek atau rubrik dengan target |
| 7 | Refleksi dan tindak lanjut | Pertanyaan refleksi dan satu hal yang dicoba minggu itu |
| 8 | Catatan fasilitator dan rujukan | Alur menit, bahan, kesalahan umum peserta dan cara meluruskan, penyesuaian setelah asesmen, sumber |

Format: Word A4 portrait dengan PDF, kepala halaman berisi nama modul dan status, kaki halaman berisi kontak Sanggabiz.

## Catatan
- Format ini memakai warna cyan dan biru. Compro Sanggabiz memakai navy `#0B396D` dan kuning `#FFC00C`. Pilih satu keluarga warna per dokumen dan konsisten. Proposal SLB Kaltim memakai keluarga compro.
- Format standar belum dipasang di proposal SLB Kaltim. Dipakai bila nanti diperlukan.
