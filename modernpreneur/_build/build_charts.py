"""Membuat grafik audiens untuk proposal Modernpreneur.

Semua angka dari Laporan Data Followers @masputra.ip (Data Instagram, ditarik 27 November 2026),
disimpan di modernpreneur/sumber/. Jalankan: python3 build_charts.py
"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
for f in (ROOT / "tanoto" / "fonts").glob("*.ttf"):
    fm.fontManager.addfont(str(f))
plt.rcParams["font.family"] = "Montserrat"

NAVY, GOLD, INK, MUTED, GRID, PALE = "#0B396D", "#FFC00C", "#1D1D1F", "#5C5F66", "#D9DCE1", "#B9C7D8"
OUT = Path(__file__).resolve().parent / "assets"
SUMBER = "Sumber: Data Instagram @masputra.ip, ditarik 27 November 2026 (basis 67.796 akun terklasifikasi)"


def rp(n):
    return f"{n:,}".replace(",", ".")


def clean(ax):
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color(GRID)


# Grafik 1: usia followers
usia = ["13-17", "18-24", "25-34", "35-44", "45-54", "55-64", "65+"]
jumlah = [332, 11642, 34644, 15507, 4271, 917, 482]
inti = {"25-34", "35-44"}
fig, ax = plt.subplots(figsize=(6.6, 2.9), dpi=220)
bars = ax.bar(usia, jumlah, width=0.55, color=[NAVY if u in inti else PALE for u in usia])
for b, v in zip(bars, jumlah):
    ax.text(b.get_x() + b.get_width() / 2, v + 600, rp(v), ha="center", va="bottom",
            fontsize=8, fontweight="semibold", color=INK)
ax.set_ylim(0, 40000)
ax.set_yticks([])
ax.tick_params(axis="x", labelsize=8.5, colors=INK, length=0)
clean(ax)
ax.set_title("Usia followers (tahun). Usia 25-44 tahun berjumlah 50.151 akun, 74,0 persen",
             loc="left", fontsize=8.5, fontweight="medium", color=INK, pad=10)
fig.text(0.125, -0.02, SUMBER, ha="left", va="top", fontsize=6.6, color=MUTED)
fig.savefig(OUT / "grafik-usia-followers.png", bbox_inches="tight", facecolor="white")
plt.close(fig)

# Grafik 2: Jabodetabek dibanding kota besar lain
kota = ["Jabodetabek", "Bandung", "Surabaya", "Makassar", "Semarang", "Medan"]
nilai = [11073, 2679, 1724, 1282, 1104, 997]
fig, ax = plt.subplots(figsize=(6.6, 2.9), dpi=220)
y = list(range(len(kota)))[::-1]
# Jabodetabek ditumpuk per kota
jabo = [("Jakarta", 5763), ("Bekasi", 1672), ("Depok", 1621), ("Tangerang", 1034), ("Bogor", 669), ("Cibinong", 314)]
left = 0
warna = [NAVY, "#1F5A99", "#3C76B3", "#5E92C7", "#86AFD8", "#AFCBE6"]
for (nm, v), c in zip(jabo, warna):
    ax.barh(y[0], v, left=left, color=c, height=0.6, edgecolor="white", linewidth=0.8)
    if v >= 1500:
        ax.text(left + v / 2, y[0], nm if nm != "Jakarta" else f"Jakarta {rp(v)}", ha="center", va="center",
                fontsize=6.4 if nm != "Jakarta" else 7.4, color="white", fontweight="semibold")
    left += v
for yy, v in zip(y[1:], nilai[1:]):
    ax.barh(yy, v, color=PALE, height=0.6)
for yy, v in zip(y, nilai):
    ax.text(v + 150, yy, rp(v), va="center", fontsize=8, fontweight="semibold", color=INK)
ax.set_yticks(y)
ax.set_yticklabels(kota, fontsize=8.5, color=INK)
ax.tick_params(axis="y", length=0)
ax.set_xticks([])
ax.set_xlim(0, 12600)
clean(ax)
ax.spines["bottom"].set_visible(False)
ax.set_title("Followers per wilayah (akun). Jabodetabek 16,3 persen, lebih dari empat kali Bandung",
             loc="left", fontsize=8.5, fontweight="medium", color=INK, pad=10)
fig.text(0.125, -0.02, "Sumber: Data Instagram @masputra.ip, ditarik 27 November 2026. "
         "Jabodetabek = Jakarta, Bekasi, Depok, Tangerang, Bogor, Cibinong",
         ha="left", va="top", fontsize=6.6, color=MUTED)
fig.savefig(OUT / "grafik-wilayah-followers.png", bbox_inches="tight", facecolor="white")
plt.close(fig)
print("selesai")
