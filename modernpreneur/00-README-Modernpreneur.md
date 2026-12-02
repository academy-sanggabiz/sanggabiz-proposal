# PROYEK MODERNPRENEUR

Proposal kerja sama Sanggabiz dengan Modernpreneur (Mas Putra, founder) untuk membuka program offline berbayar, dimulai dengan pilot di Jakarta pada Januari sampai Juni 2027.

## Isi folder

| Berkas | Isi |
|---|---|
| `01-DATA-AUDIENS-DAN-MOM.md` | Ringkasan MoM 27 November 2026 dan data followers @masputra.ip, dengan tafsiran terpisah |
| `02-RISET-HARGA-JAKARTA.md` | Harga tempat, SBM, platform tiket, iklan Meta, UMP DKI, pendukung acara di Jakarta |
| `03-RISET-PASAR-OFFLINE.md` | Harga tiket acara pembanding, pola pemain lain dari online ke offline, patokan konversi, fakta pasar Jakarta |
| `04-CATATAN-TIM.md` | Keputusan yang perlu dikonfirmasi, isian, cek klaim, hitungan internal, tempat cadangan |
| `proposal/` | Proposal docx. v5 (aktif): uji pasar lewat dua kelas online, lalu tatap muka. v1 sampai v4: arsip |
| `preview/` | PDF pratinjau proposal |
| `sumber/` | MoM dan laporan data followers asli |
| `_build/` | Skrip grafik (`build_charts.py`), proposal v5 (`build_proposal.js`), visual ringkasan (`visual.js`, keluaran v5 di `visual-v5/`, v4 di `visual-v4/`, v3 di `visual/`), arsip `build_proposal_v1.js` sampai `build_proposal_v4.js` |

## Cara membuat ulang

```bash
cd modernpreneur/_build
python3 build_charts.py
NODE_PATH=$(npm root -g) node build_proposal.js
```

Standar umum yang lahir dari proyek ini: `../STANDAR-PENETRASI-OFFLINE.md`.
