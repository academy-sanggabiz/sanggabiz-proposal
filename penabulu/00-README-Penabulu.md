# Penabulu: proposal konsultan komunikasi TFCCA

Panggilan: Konsultan Penguatan Kapasitas dan Dukungan Teknis Komunikasi Program TFCCA. Batas kirim 18 Desember 2026, pukul 17.00 WIB. Ringkasan lengkap TOR dan temuan ada di `../pengetahuan/PENABULU-TFCCA.md`. Salinan TOR ada di `sumber/`.

## Isi folder
| Berkas | Isi |
|---|---|
| `proposal/v2 Proposal ... .docx` dan `.pdf` | Versi siap kirim, 18 Desember 2026, tanpa bagian isian. v1 disimpan sebagai arsip |
| `proposal/Profil Tim dan Portofolio - Sanggabiz.pdf` | Lampiran CV tim inti dan portofolio |
| `aset/Lembar Story of Change (contoh).pdf` | Satu contoh alat kerja, A4 landscape |
| `03-CATATAN-TIM.md` | Keputusan, daftar isian, hitungan anggaran, daftar cek klaim, pertanyaan ke Penabulu, draf email |
| `preview/` | Gambar per halaman untuk pemeriksaan cepat |
| `_build/` | Skrip pembuat proposal dan aset |

## Status
v1 selesai 16 Desember 2026. Masih ada bagian `[ISI TIM: ...]`: nama dan CV tim, portofolio anggota, status PKP, kontak. Lihat `03-CATATAN-TIM.md` bagian 2.

## Cara membangun ulang
```
cd penabulu/_build
NODE_PATH=$(npm root -g) node render_aset.js
NODE_PATH=$(npm root -g) node build_proposal.js
cd ../proposal && soffice --headless --convert-to pdf "v1 Proposal Konsultan Komunikasi TFCCA - Sanggabiz untuk Penabulu.docx"
```
