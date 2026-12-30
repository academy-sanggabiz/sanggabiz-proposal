#!/usr/bin/env python3
"""Gambar contoh Master Inventory Dashboard untuk proposal HMSI. Semua angka rekaan Sanggabiz.

Angka diturunkan dari satu set data supaya antar panel cocok. Jalankan dari akar repo:
    python3 hino-hmsi/_build/render_dashboard.py
"""
import os
import subprocess

DIR = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(DIR, "assets", "contoh-dashboard.png")

# nilai stok (Rp miliar), permintaan rata-rata per bulan (Rp miliar), fill rate (%)
DEPO = [("Depo A", 42.0, 15.0, 95.2), ("Depo B", 31.5, 10.5, 94.1), ("Depo C", 24.3, 7.1, 92.6),
        ("Depo D", 18.2, 4.6, 90.3), ("Depo E", 12.0, 2.8, 88.5)]
AGING = [("0 - 90 hari", 70.4, "#9ED8D4"), ("91 - 180 hari", 28.2, "#4DB3AF"),
         ("181 - 365 hari", 17.9, "#15807F"), ("Lebih dari 365 hari", 11.5, "#0B4650")]
BULAN = ["Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
MASUK = [41.0, 39.4, 42.2, 40.1, 43.0, 37.3]
KELUAR = [38.5, 41.2, 39.0, 40.6, 41.9, 38.8]
LAMBAT = [("Excess", 14.1), ("Slow moving", 9.8), ("Non-moving", 6.2)]
PO = [("Sesuai jadwal", 214, "#0ca30c", "●"), ("Jatuh tempo minggu ini", 61, "#fab219", "▲"),
      ("Terlambat", 37, "#d03b3b", "■")]

STOK = sum(d[1] for d in DEPO)
MINTA = sum(d[2] for d in DEPO)
FILL = sum(d[2] * d[3] for d in DEPO) / MINTA
assert abs(STOK - sum(a[1] for a in AGING)) < 0.01
assert abs(sum(KELUAR) / 6 - MINTA) < 0.01


def k(v, n=1):
    return f"{v:.{n}f}".replace(".", ",")


def baris(nama, nilai, maks, label):
    return (f'<div class="r"><span class="n">{nama}</span><span class="t"><i style="width:{nilai / maks * 78:.1f}%"></i>'
            f'<b>{label}</b></span></div>')


kpi = "".join(f'<div class="k"><small>{a}</small><strong>{b}</strong><em>{c}</em></div>' for a, b, c in [
    ("Stock on Hand", f"Rp {k(STOK)} M", "186.400 pcs, 5 depo"),
    ("Stock Month", f"{k(STOK / MINTA)} bulan", f"permintaan Rp {k(MINTA)} M per bulan"),
    ("Fill Rate", f"{k(FILL)}%", "Desember, semua depo"),
    ("PO Outstanding", f"{sum(p[1] for p in PO)} PO", f"{PO[2][1]} terlambat")])
aging = "".join(f'<i style="flex:{v};background:{c};color:{"#0b2b33" if i < 2 else "#fff"}">{k(v / STOK * 100, 0)}%</i>'
                for i, (_, v, c) in enumerate(AGING))
aging_l = "".join(f'<span><i style="background:{c}"></i>{n}<b>Rp {k(v)} M</b></span>' for n, v, c in AGING)
gerak = "".join(f'<div><p><i class="m" style="height:{a / 45 * 108:.0f}px"></i><i class="u" style="height:{b / 45 * 108:.0f}px"></i></p>'
                f'<s>{n}</s></div>' for n, a, b in zip(BULAN, MASUK, KELUAR))
po = "".join(f'<div class="po"><span style="color:{c}">{ik}</span>{n}<b>{v}</b></div>' for n, v, c, ik in PO)

HTML = f"""<meta charset="utf8"><style>
*{{box-sizing:border-box;margin:0;font-family:Inter,sans-serif}}
#d{{width:1100px;height:568px;background:#EEF3F5;padding:12px;color:#1c2b33;font-size:14px}}
.h{{background:#13314F;color:#fff;border-radius:6px;padding:9px 16px;display:flex;justify-content:space-between;align-items:center}}
.h b{{font-size:19px}} .h span{{font-size:13px}}
.g{{display:grid;gap:10px;margin-top:10px}}
.k,.c{{background:#fff;border-radius:6px;padding:10px 14px}}
.k small{{display:block;font-size:13px;color:#51626c}} .k strong{{font-size:25px;color:#13314F}} .k em{{display:block;font-style:normal;font-size:12.5px;color:#51626c}}
h4{{font-size:14.5px;color:#13314F;margin-bottom:8px}} h4 small{{font-weight:400;color:#51626c;font-size:12.5px}}
.r{{display:flex;align-items:center;height:26px}} .n{{width:88px}} .t{{flex:1;display:flex;align-items:center;gap:7px}}
.t i{{height:14px;background:#009491;border-radius:0 4px 4px 0}} .t b{{font-weight:600;font-size:13px;white-space:nowrap}}
.a{{display:flex;gap:2px;height:32px;margin-bottom:9px}} .a i{{font-style:normal;font-weight:600;font-size:13px;display:flex;align-items:center;justify-content:center}}
.a i:last-child{{border-radius:0 4px 4px 0}}
.l{{display:grid;gap:5px}} .l span{{display:flex;align-items:center;gap:8px}} .l b{{margin-left:auto}}
.l i,.q i{{width:12px;height:12px;border-radius:3px;display:inline-block}}
.v{{display:flex;justify-content:space-between;border-bottom:1px solid #C9D3D8;}} .v div{{text-align:center;position:relative}}
.v p{{display:flex;gap:2px;align-items:flex-end;height:112px}} .v p i{{width:17px;border-radius:4px 4px 0 0}} .v s{{text-decoration:none;font-size:12.5px;position:absolute;left:0;right:0;top:116px}}
.m{{background:#009491}} .u{{background:#8B5CF6}} .q{{display:flex;gap:16px;margin-top:25px;font-size:13px}} .q i{{margin-right:6px;vertical-align:-1px}}
.po{{display:flex;gap:9px;align-items:center;height:29px}} .po b{{margin-left:auto;font-size:16px}}
</style><div id="d">
<div class="h"><b>MASTER INVENTORY DASHBOARD</b><span style="border:1px solid #fff;border-radius:4px;padding:2px 8px">CONTOH, DATA REKAAN</span><span>Data per 31 Desember &nbsp;|&nbsp; Depo: Semua &nbsp;|&nbsp; Nilai dalam Rp miliar (M)</span></div>
<div class="g" style="grid-template-columns:repeat(4,1fr)">{kpi}</div>
<div class="g" style="grid-template-columns:1fr 1fr 1fr">
<div class="c" style="height:214px"><h4>Stock Aging <small>nilai stok per umur</small></h4><div class="a">{aging}</div><div class="l">{aging_l}</div></div>
<div class="c"><h4>Stock Movement <small>6 bulan terakhir</small></h4><div class="v">{gerak}</div>
<div class="q"><span><i class="m"></i>Masuk {k(sum(MASUK), 0)}</span><span><i class="u"></i>Keluar {k(sum(KELUAR), 0)}</span><span>Selisih +{k(sum(MASUK) - sum(KELUAR), 0)}</span></div></div>
<div class="c"><h4>Stock Distribution <small>nilai stok per depo</small></h4>{"".join(baris(d[0], d[1], 42, k(d[1])) for d in DEPO)}</div>
</div>
<div class="g" style="grid-template-columns:1fr 1fr 1fr">
<div class="c" style="height:178px"><h4>Stock Month <small>bulan, per depo</small></h4>{"".join(baris(d[0], d[1] / d[2], 4.4, k(d[1] / d[2])) for d in DEPO)}</div>
<div class="c"><h4>Excess dan Slow Moving <small>nilai stok</small></h4>{"".join(baris(n, v, 14.1, k(v)) for n, v in LAMBAT)}</div>
<div class="c"><h4>PO Outstanding <small>jumlah PO per status</small></h4>{po}</div>
</div></div>"""

src = os.path.join(DIR, "contoh_dashboard.html")
open(src, "w", encoding="utf8").write(HTML)
js = ("const {chromium}=require('playwright');(async()=>{const b=await chromium.launch();"
      "const p=await b.newPage({deviceScaleFactor:2});await p.goto('file://'+process.argv[1]);"
      "await p.locator('#d').screenshot({path:process.argv[2]});await b.close()})()")
subprocess.run(["node", "-e", js, src, OUT], check=True)
print("tersimpan:", OUT)
