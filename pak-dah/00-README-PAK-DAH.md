# Pak DAH: Pelatihan Optimalisasi Kerja Sama untuk Pembangunan Daerah

> Aturan: `../ATURAN-PENULISAN.md`, `../ATURAN-PROPOSAL.md`, `../FORMAT-STANDAR-PROPOSAL.md`, `../STANDAR-HARGA.md`, `../ARAHAN-PRIYO.md`. Cek dengan `python3 tools/cek-gaya.py pak-dah` dari akar repo.
>
> Proyek terpisah dari folder proyek lain. Jangan mencampur aturan, aset, atau klaim.

Dibuat: 2 Desember 2026. Status: **silabus v1 siap ditinjau tim.** Belum ada klien tertentu. Silabus ini produk umum untuk semua Pemda.

Pak DAH adalah program kolaborasi Sanggabiz dan INSPIRA untuk anggota TKKSD dan OPD pelaksana kerja sama. Sumbernya flyer di `sumber/`. Silabus dibuat dengan gaya B (gaya slide) sesuai pilihan tim pada 2 Desember 2026.

## Isi folder
| File | Fungsi |
|---|---|
| `silabus/v1 Kurikulum dan Silabus - Pak DAH ....pptx` | Deck 20 slide 16:9 dengan visual SVG. Versi PDF di sebelahnya |
| `02-CATATAN-TIM.md` | Mulai dari sini: ringkasan isi flyer, keputusan rancangan, klaim yang perlu dicek, isian tim, langkah berikutnya |
| `sumber/Flyer Sanggabiz Inspira Pak DAH.pdf` | Flyer asli, tidak diubah |
| `_build/data_silabus.py` | Isi semua sesi: judul, menit, yang dipelajari, kegiatan, alat, hasil. Ubah di sini lalu bangun ulang |
| `_build/build_visual.py` | Membuat SVG dan PNG ke `_build/visual/` |
| `_build/build_silabus.py` | Membuat deck pptx |
| `_build/svgkit.py` | Salinan alat SVG dari `mmpp-empathy-leadership/_build/` dengan ikon tambahan |

## Cara membangun ulang
Dari akar repo:

```bash
python3 pak-dah/_build/build_visual.py
python3 pak-dah/_build/build_silabus.py
cd pak-dah/silabus && soffice --headless --convert-to pdf *.pptx
```

## Urutan slide v1
1 sampul, 2 kebutuhan dan hasil, 3 jenjang program, 4 alur program dan cara belajar, 5 peta sesi per hari, 6 dan 7 silabus Basic, 8 sampai 10 silabus Intermediate, 11 sampai 13 silabus Advanced, 14 pola satu hari, 15 contoh hasil peserta (database dan dashboard dengan data rekaan), 16 fasilitas peserta, 17 persiapan, 18 cara memastikan hasil, 19 hasil yang dibawa pulang, 20 pemandu dan rujukan.
