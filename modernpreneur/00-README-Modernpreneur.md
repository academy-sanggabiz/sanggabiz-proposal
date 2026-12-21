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
| `proposal/` | v12 proposal lengkap untuk pertemuan kedua: dua kelas online (Januari dan Ramadan) dan satu kelas offline, Sanggabiz sebagai penyelenggara, honor narasumber Mas Putra, laba dibagi 60:40 (`build_proposal.js`). v11 konsep tanpa angka uang (`build_konsep.js`). v1 sampai v10: arsip |
| `preview/` | PDF pratinjau proposal |
| `sumber/` | MoM dan laporan data followers asli |
| `_build/` | Skrip grafik (`build_charts.py`), proposal v12 (`build_proposal.js`), konsep v11 (`build_konsep.js`), visual (`visual.js`, keluaran per versi di `visual/`, `visual-v4/` sampai `visual-v8/`, `visual-v12/`), arsip `build_proposal_v1.js` sampai `build_proposal_v8.js` |

## Cara membuat ulang

```bash
cd modernpreneur/_build
python3 build_charts.py
NODE_PATH=$(npm root -g) node build_proposal.js
```

Standar umum yang lahir dari proyek ini: `../STANDAR-PENETRASI-OFFLINE.md`.

Cara menyusun proposal kerja sama yang lahir dari proyek ini dibakukan di `../STANDAR-PROPOSAL-KERJA-SAMA-KELAS.md`.
