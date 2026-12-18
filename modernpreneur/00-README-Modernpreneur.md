# PROYEK MODERNPRENEUR

Proposal kerja sama Sanggabiz dengan Modernpreneur (Mas Putra, founder) untuk membuka program offline berbayar, dimulai dengan pilot di Jakarta pada Januari sampai Juni 2027.

## Isi folder

| Berkas | Isi |
|---|---|
| `01-DATA-AUDIENS-DAN-MOM.md` | Ringkasan MoM 27 November 2026 dan data followers @masputra.ip, dengan tafsiran terpisah |
| `02-RISET-HARGA-JAKARTA.md` | Harga tempat, SBM, platform tiket, iklan Meta, UMP DKI, pendukung acara di Jakarta |
| `03-RISET-PASAR-OFFLINE.md` | Harga tiket acara pembanding, pola pemain lain dari online ke offline, patokan konversi, fakta pasar Jakarta |
| `04-CATATAN-TIM.md` | Keputusan yang perlu dikonfirmasi, isian, cek klaim, hitungan internal, tempat cadangan |
| `05-RENCANA-TEKNIS-KELAS-ONLINE.md` | Rencana teknis dua kelas online (Januari dan Ramadan 2027) sebelum kelas offline: konsep produk offline lima tahap dan kaitannya dengan topik online, penyaringan peserta, titik keputusan, pembagian kerja, linimasa, susunan acara, persiapan teknis kelas offline |
| `proposal/` | v11 konsep untuk diskusi awal: dikerjakan dan diputuskan bersama, data peserta milik bersama, hal lain dibahas setelah ide besar disepakati (`build_konsep.js`). v8 proposal lengkap dengan angka. v1 sampai v7, konsep v9 dan v10: arsip |
| `preview/` | PDF pratinjau proposal |
| `sumber/` | MoM dan laporan data followers asli |
| `_build/` | Skrip grafik (`build_charts.py`), proposal v8 (`build_proposal.js`), visual ringkasan (`visual.js`, keluaran per versi di `visual/`, `visual-v4/` sampai `visual-v8/`), arsip `build_proposal_v1.js` sampai `build_proposal_v7.js` |

## Cara membuat ulang

```bash
cd modernpreneur/_build
python3 build_charts.py
NODE_PATH=$(npm root -g) node build_proposal.js
```

Standar umum yang lahir dari proyek ini: `../STANDAR-PENETRASI-OFFLINE.md`.

Cara menyusun proposal kerja sama yang lahir dari proyek ini dibakukan di `../STANDAR-PROPOSAL-KERJA-SAMA-KELAS.md`.
