# PROYEK MODERNPRENEUR

Proposal kerja sama Sanggabiz dengan Modernpreneur (Mas Putra, founder) untuk membuka program offline berbayar, dimulai dengan pilot di Jakarta pada Januari sampai Juni 2027.

## Isi folder

| Berkas | Isi |
|---|---|
| `01-DATA-AUDIENS-DAN-MOM.md` | Ringkasan MoM 27 November 2026 dan data followers @masputra.ip, dengan tafsiran terpisah |
| `02-RISET-HARGA-JAKARTA.md` | Harga tempat, SBM, platform tiket, iklan Meta, UMP DKI, pendukung acara di Jakarta |
| `03-RISET-PASAR-OFFLINE.md` | Harga tiket acara pembanding, pola pemain lain dari online ke offline, patokan konversi, fakta pasar Jakarta |
| `04-CATATAN-TIM.md` | Keputusan yang perlu dikonfirmasi, isian, cek klaim, hitungan internal, tempat cadangan |
| `proposal/` | Proposal docx. v7 (aktif): perjalanan pelatihan offline, Fase 0 satu kelas online sebagai patokan dan pintu pendaftaran tatap muka. v1 sampai v6: arsip |
| `preview/` | PDF pratinjau proposal |
| `sumber/` | MoM dan laporan data followers asli |
| `_build/` | Skrip grafik (`build_charts.py`), proposal v7 (`build_proposal.js`), visual ringkasan (`visual.js`, keluaran per versi di `visual/`, `visual-v4/` sampai `visual-v7/`), arsip `build_proposal_v1.js` sampai `build_proposal_v6.js` |

## Cara membuat ulang

```bash
cd modernpreneur/_build
python3 build_charts.py
NODE_PATH=$(npm root -g) node build_proposal.js
```

Standar umum yang lahir dari proyek ini: `../STANDAR-PENETRASI-OFFLINE.md`.
