# PROYEK MODERNPRENEUR

Proposal kerja sama Sanggabiz dengan Modernpreneur (Mas Putra, founder) untuk membuka program offline berbayar. Sejak 21 Desember 2026 disepakati dua kelas online (Januari dan Ramadan 2027) lalu satu kelas offline di Jakarta (April 2027).

## Isi folder

| Berkas | Isi |
|---|---|
| `01-DATA-AUDIENS-DAN-MOM.md` | Ringkasan MoM 27 November 2026 dan data followers @masputra.ip, dengan tafsiran terpisah |
| `02-RISET-HARGA-JAKARTA.md` | Harga tempat, SBM, platform tiket, iklan Meta, UMP DKI, pendukung acara di Jakarta |
| `03-RISET-PASAR-OFFLINE.md` | Harga tiket acara pembanding, pola pemain lain dari online ke offline, patokan konversi, fakta pasar Jakarta |
| `04-CATATAN-TIM.md` | Keputusan yang perlu dikonfirmasi, isian, cek klaim, hitungan internal, tempat cadangan |
| `05-RENCANA-TEKNIS-KELAS-ONLINE.md` | Rencana teknis dua kelas online (Januari dan Ramadan 2027) sebelum kelas offline: konsep produk offline lima tahap dan kaitannya dengan topik online, penyaringan peserta, titik keputusan, pembagian kerja, linimasa, susunan acara, persiapan teknis kelas offline |
| `proposal/` | Hitungan ROI per event v13 dalam Excel (`v13 Hitungan ROI per Event Modernpreneur 2027.xlsx`, dari `_build/build_roi.py`, bentuk mengikuti contoh spreadsheet target penjualan B2C tim). v13 proposal lengkap untuk pertemuan kedua: target 60, 40, dan 30 peserta, tiga tingkat harga, honor Mas Putra dan jasa pengelolaan Sanggabiz dibayar lebih dulu, laba kelas online 50:50 dengan risiko bersama, laba kelas offline 70:30 dengan honor dijamin (`build_proposal.js`). v12 skema 60:40 dengan rugi ditanggung Sanggabiz. v11 konsep tanpa angka uang (`build_konsep.js`). v1 sampai v10: arsip |
| `preview/` | PDF pratinjau proposal |
| `sumber/` | MoM dan laporan data followers asli |
| `_build/` | Skrip grafik (`build_charts.py`), proposal v13 (`build_proposal.js`), spreadsheet ROI v13 (`build_roi.py`), konsep v11 (`build_konsep.js`), visual (`visual.js`, keluaran per versi di `visual/`, `visual-v4/` sampai `visual-v8/`, `visual-v12/`, `visual-v13/`), arsip `build_proposal_v1.js` sampai `build_proposal_v8.js` dan `build_proposal_v12.js` |

## Cara membuat ulang

```bash
cd modernpreneur/_build
python3 build_charts.py
NODE_PATH=$(npm root -g) node build_proposal.js
```

Standar umum yang lahir dari proyek ini: `../STANDAR-PENETRASI-OFFLINE.md`.

Cara menyusun proposal kerja sama yang lahir dari proyek ini dibakukan di `../STANDAR-PROPOSAL-KERJA-SAMA-KELAS.md`.
