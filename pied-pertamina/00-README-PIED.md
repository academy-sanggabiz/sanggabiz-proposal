# Artefak PIED 2026: desain, cetak, dan distribusi kolase berpigura

> Aturan: `../ATURAN-PENULISAN.md`, `../ATURAN-PROPOSAL.md`, `../FORMAT-STANDAR-PROPOSAL.md`, `../STANDAR-HARGA.md`, `../ARAHAN-PRIYO.md`. Cek dengan `python3 ../tools/cek-gaya.py pied-pertamina`.

Dibuat 18 Desember 2026. Klien: Pertamina Foundation. Lanjutan dari dua kegiatan Pertamina Inclusive Educators Development (PIED) yang diselenggarakan Sanggabiz: Kota Balikpapan, 13 November 2026, dan Kabupaten Tuban, 26 November 2026.

Pekerjaan: satu kolase foto kegiatan 60 x 40 cm dalam pigura list aluminium silver berkaca dengan gantungan, untuk setiap sekolah yang anak didiknya menerima Beasiswa Sobat Istimewa. 18 sekolah di Balikpapan (nama menyusul) dan 21 sekolah di Tuban.

Status: **draf v10, belum dikirim.** v10 memakai desain portrait 40 x 60 cm, pengantaran kurir dengan BAST, totalnya Rp 14.806.000. Draf BAST dan surat pemberitahuan ada di `dokumen/`. v9 menaikkan harga cetak dan pigura untuk cadangan pigura rusak, totalnya Rp 17.435.000. v8 memakai pengantaran lima hari kerja per kota dengan petugas lokal bermobil, pigura dalam 60 x 40 cm dan luar 68 x 48 cm, totalnya Rp 15.950.000. v7 membuat pengantaran lima hari kerja di setiap kota dengan tim sendiri, total tetap Rp 15.972.000. v6 menjawab masukan Pertamina Foundation (penggantian pigura rusak, desain seragam per kota dengan label nama sekolah, ukuran cetakan dan ukuran luar pigura), totalnya Rp 15.972.000. v5 mengikuti perubahan tim pada v4, memperbaiki penjumlahan pengantaran, dan memakai satu petugas per kota, totalnya Rp 14.685.000. v4 menyesuaikan anggaran dengan pagu Rp 250.000 per pigura dan batas Rp 15.000.000 termasuk fee, totalnya Rp 14.982.000. v3 memakai daftar 39 sekolah dari Lampiran I Pertamina Foundation, desain kolase polaroid, dan isi yang diringkas. v2 mengikuti bentuk proposal EO Workshop Pembelajaran Berdiferensiasi SLB dan SD Balikpapan (v3): sampul navy, huruf Montserrat, satu bab per halaman, dan tabel anggaran berkode. v1 berbentuk laporan dan tetap disimpan. Isian tim ada di `02-CATATAN-TIM.md` bagian 3. Harga cetak dan pigura belum punya penawaran vendor.

Proyek ini terpisah dari `../slb-kaltim/` (proposal awal pelatihan guru SLB Balikpapan). Jangan mencampur aset dan angka.

## Isi folder
| Berkas | Fungsi |
|---|---|
| `01-RISET-HARGA.md` | Harga cetak, pigura, kemasan, dan sewa mobil di Balikpapan dan Tuban, dengan sumber dan pertanyaan untuk vendor |
| `02-CATATAN-TIM.md` | **Mulai dari sini.** Permintaan asli, keputusan, isian tim, hitungan anggaran, daftar cek klaim |
| `proposal/` | Proposal docx A4 portrait. Pakai berkas berawalan versi terbaru |
| `_build/build_kolase.py` | Membuat contoh desain kolase per kota dan gambar tiruannya di dalam pigura |
| `_build/build_kolase_polaroid.py` | **Desain kolase polaroid per daerah** (Balikpapan dan Tuban), mengikuti contoh bingkai artefak dari Pertamina Foundation. Dengan `--cetak` membuat berkas 7087 x 4724 px |
| `_build/build_alur.py` | Gambar alur empat tahap. Dengan `--compro` memakai warna navy dan kuning untuk v2 |
| `_build/build_proposal.js` | Membuat proposal v10 |
| `_build/build_proposal_v9.js` | Arsip skrip proposal v9 |
| `_build/build_kolase_portrait.py` | Membuat desain portrait 40 x 60 cm per kota dan berkas cetak per sekolah |
| `_build/build_dokumen_serah_terima.js` | Membuat draf BAST per sekolah dan draf surat pemberitahuan Pertamina Foundation |
| `dokumen/` | Draf BAST dan surat pemberitahuan |
| `_build/build_proposal_v8.js` | Arsip skrip proposal v8 |
| `_build/build_proposal_v7.js` | Arsip skrip proposal v7 |
| `_build/build_proposal_v6.js` | Arsip skrip proposal v6 |
| `_build/build_proposal_v5.js` | Arsip skrip proposal v5 |
| `_build/build_proposal_v4.js` | Arsip skrip proposal v4 |
| `_build/build_proposal_v3.js` | Arsip skrip proposal v3 |
| `_build/build_proposal_v2.js` | Arsip skrip proposal v2 |
| `_build/build_proposal_v1.js` | Arsip skrip proposal v1 bentuk laporan |
| `_build/assets/` | Logo Sanggabiz, foto dari laporan PDF (`foto-*`), dan 30 foto terpilih per kota (`polaroid-*`) dari PDF Kolase Dokumentasi PIED, ditambah foto Bupati dan foto bersama Tuban kiriman pengguna. Semua resolusi rendah |
| `_build/out/` | Hasil gambar: `kolase-polaroid-*.jpg` dan `pigura-polaroid-*.jpg` (desain terbaru), `kolase-*.jpg` dan `pigura-*.jpg` (contoh lama), `alur-kerja.png`, `alur-kerja-compro.png` |
