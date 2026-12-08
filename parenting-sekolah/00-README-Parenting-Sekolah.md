# Seminar Parenting untuk Wali Murid

Proposal penawaran satu templat untuk banyak sekolah: seminar parenting 2 jam dengan psikolog, masuk ke pertemuan wali murid pada Januari 2027. Anggaran Rp 2.970.000 sampai Rp 4.950.000 per sekolah.

## Isi folder
| Berkas | Keterangan |
|---|---|
| `proposal/v1 Proposal Seminar Parenting untuk Sekolah.docx` | Proposal untuk sekolah, Word A4 portrait (gaya C), 10 halaman, dan PDF-nya |
| `proposal/v1 Proposal Seminar Parenting untuk Sekolah.pptx` | Isi yang sama dalam 15 slide 16:9 untuk diunggah dan diedit di Canva. Teks berupa kotak teks biasa, tabel dibuat dari kotak, huruf Montserrat |
| `aset/Kartu Saku Orang Tua - 5 Langkah Ngobrol dengan Anak (contoh).pdf` | Satu aset contoh, A6 dua sisi, siap cetak |
| `_build/` | `kartu_saku.html`, `alur.html`, `render_aset.js`, `build_proposal.js`, `build_pptx.py` (membaca `data.json`, hasil ekstrak dari `build_proposal.js`) |
| `08-CATATAN-TIM.md` | Isian, cek klaim, dan hitungan internal anggaran |

## Cara membuat ulang
```
cd parenting-sekolah/_build
NODE_PATH=$(npm root -g) node render_aset.js
NODE_PATH=$(npm root -g) node build_proposal.js
python3 build_pptx.py
python3 ../../tools/cek-gaya.py ../proposal/*.docx
```

## Riwayat
- 8 Desember 2026: v1 dibuat atas permintaan tim. Acuan bentuk: proposal Al Azhar 67 (kontennya jauh lebih besar), `aqiqah-alkautsar/` untuk bentuk docx.
- 8 Desember 2026: versi pptx 15 slide ditambahkan atas permintaan tim untuk Canva.
