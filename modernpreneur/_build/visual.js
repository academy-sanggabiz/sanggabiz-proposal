// Visual SVG untuk Ringkasan untuk Pimpinan (proposal v2 dan seterusnya).
// Semua angka diterima dari build_proposal.js, jadi gambar selalu sama dengan tabel anggaran.
const fs = require("fs");
const path = require("path");

const NAVY = "#0B396D", NAVY_L = "#DCE6F2", GOLD = "#FFC00C", GOLD_L = "#FFF4CC", INK = "#1D1D1F", MUTED = "#5C5F66",
  LINE = "#C9D2DE", BG = "#F5F8FC", GO = "#1F7A4D", GO_L = "#E3F2EA", MID = "#B7791F", MID_L = "#FDF1DC", STOP = "#B42318", STOP_L = "#FCE8E6", WHITE = "#FFFFFF";
const FONT = "Arial, 'Liberation Sans', Helvetica, sans-serif";

const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
function wrap(text, width, size, bold) {
  const per = size * (bold ? 0.58 : 0.53);
  const maxc = Math.max(4, Math.floor(width / per));
  const out = [];
  for (const para of String(text).split("\n")) {
    let cur = "";
    for (const w of para.split(" ")) {
      const t = (cur + " " + w).trim();
      if (t.length <= maxc) cur = t; else { if (cur) out.push(cur); cur = w; }
    }
    out.push(cur);
  }
  return out;
}
function text(x, y, s, o = {}) {
  const size = o.size || 15, lh = o.lh || size * 1.3;
  const lines = o.width ? wrap(s, o.width, size, o.bold) : String(s).split("\n");
  const anchor = o.anchor || "start";
  return lines.map((l, i) => `<text x="${x}" y="${y + i * lh}" font-size="${size}" fill="${o.fill || INK}" font-weight="${o.bold ? 700 : 400}" text-anchor="${anchor}">${esc(l)}</text>`).join("\n");
}
const nLines = (s, width, size, bold) => wrap(s, width, size, bold).length;
const rect = (x, y, w, h, fill, o = {}) => `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${o.r ?? 10}" fill="${fill}"${o.stroke ? ` stroke="${o.stroke}" stroke-width="${o.sw || 1.5}"` : ""}/>`;
const svg = (w, h, body) => `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${FONT}">\n<rect width="${w}" height="${h}" fill="${WHITE}"/>\n${body}\n</svg>\n`;
const arrow = (x1, y, x2, color = MUTED) => `<line x1="${x1}" y1="${y}" x2="${x2 - 9}" y2="${y}" stroke="${color}" stroke-width="2.5"/><polygon points="${x2},${y} ${x2 - 11},${y - 6} ${x2 - 11},${y + 6}" fill="${color}"/>`;
function person(cx, cy, color) {
  return `<circle cx="${cx}" cy="${cy - 6}" r="5" fill="${color}"/><path d="M ${cx - 9} ${cy + 9} Q ${cx - 9} ${cy + 1} ${cx} ${cy + 1} Q ${cx + 9} ${cy + 1} ${cx + 9} ${cy + 9} Z" fill="${color}"/>`;
}
function coin(cx, cy, color) {
  return `<circle cx="${cx}" cy="${cy}" r="11" fill="${color}"/><text x="${cx}" y="${cy + 4}" font-size="9.5" font-weight="700" fill="${WHITE}" text-anchor="middle">Rp</text>`;
}
const sumber = (w, h, s) => text(20, h - 14, s, { size: 11.5, fill: MUTED });

// ---------- V0: keadaan lapangan dalam angka ----------
function keadaanLapangan(kartu) {
  const W = 1100, H = 205;
  const cards = kartu || [
    ["11.073", "followers di Jabodetabek", "Empat kali Bandung, kota berikutnya"],
    ["74 persen", "followers berusia 25 - 44 tahun", "Usia karyawan dan profesional"],
    ["Rp 0,6 - 1 juta", "harga workshop sehari di Jakarta", "Seminar Rp 100 - 350 ribu"],
    ["Rp 15 juta ke atas", "harga program premium", "Kelas coach Rp 2,5 - 6,5 juta"],
  ];
  const cw = 252, gap = 16;
  let b = "";
  cards.forEach(([big, label, note], i) => {
    const x = 20 + i * (cw + gap);
    b += rect(x, 14, cw, 152, BG);
    b += `<rect x="${x}" y="14" width="6" height="152" rx="3" fill="${i < 2 ? NAVY : GOLD}"/>`;
    b += text(x + 22, 58, big, { size: 23, bold: true, fill: NAVY });
    b += text(x + 22, 90, label, { size: 14.5, bold: true, width: cw - 36 });
    b += text(x + 22, 132, note, { size: 13, fill: MUTED, width: cw - 36 });
  });
  b += sumber(W, H, "Sumber: data Instagram @masputra.ip 27 November 2026, halaman harga acara Jakarta 2025 - 2026 (rujukan [2] dan [8])");
  return svg(W, H, b);
}

// ---------- V1: alur fase dan titik keputusan ----------
function alur(d) {
  const W = 1100, H = 470;
  let b = "";
  const fase = [
    { x: 20, w: 230, judul: "Fase 0", sub: "Validasi bersama", tgl: "7 Des 2026 - 9 Jan 2027", isi: "Survei, pendaftaran minat, kursi prioritas bertanda jadi, uji iklan. Tempat belum dipesan", uang: `Uang keluar: ${d.f0}` },
    { x: 435, w: 230, judul: "Fase 1", sub: "Workshop sehari", tgl: "Sabtu 30 Januari 2027", isi: "40 kursi. Peserta pulang membawa satu penawaran jasa dari keahliannya", uang: `Anggaran: ${d.f1}` },
    { x: 850, w: 230, judul: "Fase 2", sub: "Coaching kelompok", tgl: "17 Apr, 8 Mei, 22 Mei 2027", isi: "12 kursi, 3 pertemuan dan pendampingan grup 6 minggu", uang: `Anggaran: ${d.f2}` },
  ];
  const top = 20, fh = 250;
  fase.forEach((f) => {
    b += rect(f.x, top, f.w, fh, BG, { stroke: LINE });
    b += `<rect x="${f.x}" y="${top}" width="${f.w}" height="64" rx="10" fill="${NAVY}"/><rect x="${f.x}" y="${top + 50}" width="${f.w}" height="14" fill="${NAVY}"/>`;
    b += text(f.x + 16, top + 28, f.judul, { size: 14, bold: true, fill: GOLD });
    b += text(f.x + 16, top + 50, f.sub, { size: 17, bold: true, fill: WHITE });
    b += text(f.x + 16, top + 90, f.tgl, { size: 13.5, bold: true, fill: NAVY });
    b += text(f.x + 16, top + 116, f.isi, { size: 13.5, width: f.w - 30, lh: 18 });
    b += `<line x1="${f.x + 16}" y1="${top + 198}" x2="${f.x + f.w - 16}" y2="${top + 198}" stroke="${LINE}"/>`;
    b += text(f.x + 16, top + 222, f.uang, { size: 13.5, bold: true, width: f.w - 30, lh: 17 });
  });
  const gates = [
    { x: 262, tgl: "Rapat 11 Januari", ukur: "Kursi prioritas Jabodetabek", r: d.g1 },
    { x: 677, tgl: "Rapat 3 April", ukur: "Kursi coaching", r: d.g2 },
  ];
  gates.forEach((g) => {
    const gw = 161, gx = g.x;
    b += rect(gx, top + 10, gw, 230, WHITE, { stroke: NAVY, sw: 2 });
    b += text(gx + gw / 2, top + 36, "Titik keputusan", { size: 12, bold: true, fill: MUTED, anchor: "middle" });
    b += text(gx + gw / 2, top + 56, g.tgl, { size: 14, bold: true, fill: NAVY, anchor: "middle" });
    b += text(gx + gw / 2, top + 76, g.ukur, { size: 12, fill: MUTED, anchor: "middle", width: gw - 16 });
    const rows = [[GO, GO_L, "Lanjut", g.r[0]], [MID, MID_L, "Ubah cara", g.r[1]], [STOP, STOP_L, "Berhenti", g.r[2]]];
    rows.forEach(([c, cl, lab, val], i) => {
      const y = top + 108 + i * 42;
      b += rect(gx + 10, y, gw - 20, 36, cl, { r: 7 });
      b += `<circle cx="${gx + 24}" cy="${y + 18}" r="6" fill="${c}"/>`;
      b += text(gx + 36, y + 15, lab, { size: 12, bold: true, fill: c });
      b += text(gx + 36, y + 30, val, { size: 12.5, fill: INK });
    });
  });
  b += arrow(250, 145, 262);
  b += arrow(423, 145, 435);
  b += arrow(665, 145, 677);
  b += arrow(838, 145, 850);
  // pita bawah: uang tiket
  b += rect(20, 300, 1060, 112, GOLD_L);
  b += coin(48, 330, NAVY);
  b += text(70, 326, "Aturan uang", { size: 15, bold: true, fill: NAVY });
  b += text(70, 348, "Uang tiket dan tanda jadi masuk ke rekening Modernpreneur. Tempat baru dibayar setelah titik keputusan lolos. Bila berhenti, tanda jadi dikembalikan penuh. Fase 0 tidak ditagih.", { size: 13.5, width: 980, lh: 19 });
  b += text(70, 392, `Bila program berlaba, ${d.bagi} laba menjadi bagian Sanggabiz.`, { size: 13.5, width: 980 });
  b += sumber(W, H, "Angka keputusan dihitung dari titik impas di Bab 2.2. Tanggal Ramadan dan hari raya 2027 masih perkiraan");
  return svg(W, H, b);
}

// ---------- V2: siapa keluar apa ----------
function siapaKeluar(d) {
  const W = 1100;
  const cols = d.cols || ["Fase 0  Validasi", "Fase 1  Workshop", "Fase 2  Coaching"];
  const rows = [
    { pihak: "Modernpreneur", warna: NAVY, sel: d.mp },
    { pihak: "Sanggabiz", warna: "#8A6500", sel: d.sb },
  ];
  const x0 = 20, labW = 150, cw = 300, gap = 10;
  let b = "", y = 14;
  cols.forEach((c, i) => {
    const x = x0 + labW + gap + i * (cw + gap);
    b += rect(x, y, cw, 40, NAVY, { r: 8 });
    b += text(x + cw / 2, y + 26, c, { size: 15, bold: true, fill: WHITE, anchor: "middle" });
  });
  y += 52;
  rows.forEach((r) => {
    // tinggi baris mengikuti teks terpanjang
    const hOrang = Math.max(...r.sel.map((s) => nLines(s.orang, cw - 56, 13.5))) * 18;
    const hUang = Math.max(...r.sel.map((s) => nLines(s.uang, cw - 56, 13.5, true))) * 18;
    const rh = 30 + hOrang + 22 + hUang + 14;
    b += rect(x0, y, labW, rh, r.warna === NAVY ? NAVY_L : GOLD_L, { r: 8 });
    b += text(x0 + 14, y + 28, r.pihak, { size: 15.5, bold: true, fill: r.warna, width: labW - 20 });
    r.sel.forEach((s, i) => {
      const x = x0 + labW + gap + i * (cw + gap);
      b += rect(x, y, cw, rh, BG, { r: 8, stroke: LINE });
      b += person(x + 24, y + 26, r.warna);
      b += text(x + 44, y + 26, s.orang, { size: 13.5, width: cw - 56, lh: 18 });
      const yu = y + 30 + hOrang + 12;
      b += coin(x + 24, yu + 6, r.warna);
      b += text(x + 44, yu + 10, s.uang, { size: 13.5, bold: true, width: cw - 56, lh: 18 });
    });
    y += rh + 10;
  });
  const H = y + 34;
  b += sumber(W, H, d.sumber || "Rincian per baris di Bab 3.3, 4.3, dan 5.2. Fase 1 dan 2 hanya keluar bila titik keputusan sebelumnya lolos");
  return svg(W, H, b);
}

// ---------- V3: hasil tiap pihak bila berhenti di setiap titik ----------
function hasil(d) {
  const W = 1100, rowH = 74, top = 64, H = top + d.rows.length * rowH + 58;
  const lab = 300, x0 = 20 + lab, chartW = 1060 - lab - 150;
  const vals = d.rows.flatMap((r) => [r.mp, r.sb]);
  const mn = Math.min(0, ...vals), mx = Math.max(0, ...vals);
  const span = mx - mn, sc = chartW / span, zero = x0 + (-mn) * sc;
  let b = "";
  b += rect(x0 + 0, 14, 16, 16, NAVY, { r: 3 }) + text(x0 + 24, 27, "Modernpreneur", { size: 13.5, bold: true });
  b += rect(x0 + 160, 14, 16, 16, GOLD, { r: 3 }) + text(x0 + 184, 27, "Sanggabiz, dibanding tarif jasa penuh", { size: 13.5, bold: true });
  b += `<line x1="${zero}" y1="${top - 12}" x2="${zero}" y2="${top + d.rows.length * rowH}" stroke="${INK}" stroke-width="1.5"/>`;
  b += text(zero, top + d.rows.length * rowH + 18, "Rp 0", { size: 12, fill: MUTED, anchor: "middle" });
  b += text(x0, top + d.rows.length * rowH + 18, "rugi", { size: 12, fill: STOP });
  b += text(x0 + chartW, top + d.rows.length * rowH + 18, "untung", { size: 12, fill: GO, anchor: "end" });
  d.rows.forEach((r, i) => {
    const y = top + i * rowH;
    if (i % 2 === 0) b += `<rect x="20" y="${y - 6}" width="1060" height="${rowH}" fill="${BG}"/>`;
    b += text(32, y + 20, r.label, { size: 14, bold: true, width: lab - 30 });
    b += text(32, y + 40, r.ket, { size: 12.5, fill: MUTED, width: lab - 30 });
    [[r.mp, NAVY, 10], [r.sb, GOLD, 36]].forEach(([v, c, dy]) => {
      const w = Math.max(2, Math.abs(v) * sc), x = v < 0 ? zero - w : zero;
      b += `<rect x="${x}" y="${y + dy - 6}" width="${w}" height="20" rx="3" fill="${c}"/>`;
      const t = d.fmt(v);
      b += v < 0 ? text(x - 6, y + dy + 9, t, { size: 12.5, bold: true, anchor: "end", fill: INK })
        : text(x + w + 6, y + dy + 9, t, { size: 12.5, bold: true, fill: INK });
    });
  });
  b += sumber(W, H, d.sumber || "Perkiraan hitungan Sanggabiz dari anggaran dan harga opsi di proposal ini, 30 November 2026. Rincian di Bab 6.3");
  return svg(W, H, b);
}

// ---------- V4: titik impas ----------
function titikImpas(d) {
  const W = 1100, H = 330;
  let b = "";
  const scale = (y, title, max, cap, marks, unit) => {
    const x0 = 230, x1 = 1060, sc = (x1 - x0) / max;
    b += text(20, y + 6, title, { size: 15, bold: true, fill: NAVY, width: 190 });
    b += rect(x0, y - 8, (x1 - x0), 16, "#EEF1F5", { r: 8 });
    b += rect(x0, y - 8, cap * sc, 16, NAVY_L, { r: 8 });
    b += text(x0 + cap * sc - 6, y - 16, `kapasitas ${cap} ${unit}`, { size: 12, fill: MUTED, anchor: "end" });
    for (let t = 0; t <= max; t += max > 20 ? 10 : 2) if (!marks.some((m) => m.n === t)) b += text(x0 + t * sc, y + 28, String(t), { size: 11.5, fill: MUTED, anchor: "middle" });
    marks.forEach((m, i) => {
      const x = x0 + m.n * sc;
      b += `<line x1="${x}" y1="${y - 14}" x2="${x}" y2="${y + 14}" stroke="${m.c}" stroke-width="3"/>`;
      b += `<circle cx="${x}" cy="${y}" r="7" fill="${m.c}" stroke="${WHITE}" stroke-width="2"/>`;
      const ly = y + 50 + (i % 2) * 34;
      b += `<line x1="${x}" y1="${y + 36}" x2="${x}" y2="${ly - 12}" stroke="${m.c}" stroke-width="1" stroke-dasharray="3 3"/>`;
      b += text(x, ly, `${m.n} ${unit}`, { size: 13, bold: true, fill: m.c, anchor: "middle" });
      b += text(x, ly + 15, m.lab, { size: 11.5, fill: INK, anchor: "middle" });
    });
  };
  scale(44, "Workshop sehari", 50, 40, d.w, "orang");
  scale(196, "Coaching kelompok", 14, 12, d.c, "orang");
  b += sumber(W, H, "Impas vendor: uang tiket menutup tempat, makan, cetak, iklan, dokumentasi. Impas penuh: termasuk jasa tim dan fee. Hitungan Bab 4.4 dan 5.3");
  return svg(W, H, b);
}

// ---------- v5: alur dua baris (kelas online lalu offline) ----------
function kartuFase(b, f, top, fh) {
  b.push(rect(f.x, top, f.w, fh, BG, { stroke: LINE }));
  b.push(`<rect x="${f.x}" y="${top}" width="${f.w}" height="60" rx="10" fill="${f.warna || NAVY}"/><rect x="${f.x}" y="${top + 46}" width="${f.w}" height="14" fill="${f.warna || NAVY}"/>`);
  b.push(text(f.x + 14, top + 24, f.judul, { size: 13, bold: true, fill: GOLD }));
  b.push(text(f.x + 14, top + 46, f.sub, { size: 16, bold: true, fill: WHITE }));
  b.push(text(f.x + 14, top + 84, f.tgl, { size: 13, bold: true, fill: NAVY }));
  b.push(text(f.x + 14, top + 106, f.isi, { size: 13, width: f.w - 26, lh: 17 }));
  b.push(`<line x1="${f.x + 14}" y1="${top + fh - 46}" x2="${f.x + f.w - 14}" y2="${top + fh - 46}" stroke="${LINE}"/>`);
  b.push(text(f.x + 14, top + fh - 24, f.uang, { size: 13, bold: true, width: f.w - 26, lh: 16 }));
}
function kartuGerbang(b, g, top) {
  const gw = g.w || 170, gx = g.x;
  b.push(rect(gx, top + 6, gw, 222, WHITE, { stroke: NAVY, sw: 2 }));
  b.push(text(gx + gw / 2, top + 28, "Titik keputusan", { size: 11.5, bold: true, fill: MUTED, anchor: "middle" }));
  b.push(text(gx + gw / 2, top + 47, g.tgl, { size: 13.5, bold: true, fill: NAVY, anchor: "middle" }));
  b.push(text(gx + gw / 2, top + 65, g.ukur, { size: 11.5, fill: MUTED, anchor: "middle", width: gw - 14, lh: 14 }));
  const lab = g.label || ["Lanjut", "Ubah cara", "Berhenti"];
  const rows = [[GO, GO_L, lab[0], g.r[0]], [MID, MID_L, lab[1], g.r[1]], [STOP, STOP_L, lab[2], g.r[2]]];
  rows.forEach(([c, cl, lab, val], i) => {
    const y = top + 98 + i * 42;
    b.push(rect(gx + 8, y, gw - 16, 36, cl, { r: 7 }));
    b.push(`<circle cx="${gx + 21}" cy="${y + 18}" r="6" fill="${c}"/>`);
    b.push(text(gx + 33, y + 15, lab, { size: 11.5, bold: true, fill: c }));
    b.push(text(gx + 33, y + 30, val, { size: 12, fill: INK }));
  });
}
function alurOnlineOffline(d) {
  const W = 1100, fh = 236;
  const b = [];
  const pita = (y, label, warna) => { b.push(rect(20, y, 1060, 26, warna, { r: 6 })); b.push(text(32, y + 18, label, { size: 13.5, bold: true, fill: NAVY })); };
  pita(12, d.pita1 || "FASE 0  Uji pasar lewat kelas online, untuk seluruh Indonesia", NAVY_L);
  const t1 = 50;
  kartuFase(b, { x: 20, w: 280, ...d.k1 }, t1, fh);
  b.push(arrow(300, t1 + 118, 316));
  kartuGerbang(b, { x: 316, ...d.gA }, t1);
  b.push(arrow(486, t1 + 118, 502));
  kartuFase(b, { x: 502, w: 280, ...d.k2 }, t1, fh);
  b.push(arrow(782, t1 + 118, 798));
  kartuGerbang(b, { x: 798, ...d.gB }, t1);
  b.push(text(984, t1 + 100, "Bila offline belum lolos, kelas online tetap bisa dijual ulang sebagai produk sendiri", { size: 12.5, fill: MUTED, width: 96, lh: 16 }));
  const t2 = 352;
  pita(t2 - 38, d.pita2 || "FASE 1 DAN 2  Kelas tatap muka di Jakarta", GOLD_L);
  // penghubung dari titik keputusan B ke workshop
  b.push(`<path d="M 883 ${t1 + 228} L 883 ${t2 - 46} " stroke="${MUTED}" stroke-width="2.5" fill="none"/>`);
  b.push(`<path d="M 883 ${t2 - 46} L 160 ${t2 - 46}" stroke="${MUTED}" stroke-width="2.5" fill="none" stroke-dasharray="0"/>`);
  b.push(`<line x1="160" y1="${t2 - 46}" x2="160" y2="${t2 - 40}" stroke="${MUTED}" stroke-width="2.5"/>`);
  b.push(`<polygon points="160,${t2 + 2} 154,${t2 - 10} 166,${t2 - 10}" fill="${MUTED}"/>`);
  b.push(`<line x1="160" y1="${t2 - 12}" x2="160" y2="${t2 - 10}" stroke="${MUTED}" stroke-width="2.5"/>`);
  kartuFase(b, { x: 20, w: 280, ...d.w }, t2, fh);
  b.push(arrow(300, t2 + 118, 316));
  kartuGerbang(b, { x: 316, ...d.gC }, t2);
  b.push(arrow(486, t2 + 118, 502));
  kartuFase(b, { x: 502, w: 280, ...d.c }, t2, fh);
  // aturan uang
  b.push(rect(798, t2, 282, fh, GOLD_L));
  b.push(coin(822, t2 + 26, NAVY));
  b.push(text(842, t2 + 31, "Aturan uang", { size: 14.5, bold: true, fill: NAVY }));
  b.push(text(814, t2 + 60, d.aturan, { size: 12.5, width: 254, lh: 17 }));
  const H = t2 + fh + 40;
  b.push(sumber(W, H, d.sumber));
  return svg(W, H, b.join("\n"));
}

// ---------- v5: titik impas untuk beberapa skala ----------
function titikImpasN(scales, catatan) {
  const W = 1100, rowH = 152, H = 40 + scales.length * rowH + 20;
  let b = "";
  scales.forEach((sk, si) => {
    const y = 44 + si * rowH;
    const x0 = 230, x1 = 1060, sc = (x1 - x0) / sk.max;
    b += text(20, y + 6, sk.judul, { size: 15, bold: true, fill: NAVY, width: 200 });
    b += rect(x0, y - 8, (x1 - x0), 16, "#EEF1F5", { r: 8 });
    if (sk.cap) {
      b += rect(x0, y - 8, sk.cap * sc, 16, NAVY_L, { r: 8 });
      b += text(x0 + sk.cap * sc - 6, y - 16, sk.capLabel || `kapasitas ${sk.cap} ${sk.unit}`, { size: 12, fill: MUTED, anchor: "end" });
    }
    for (let t = 0; t <= sk.max; t += sk.step) if (!sk.marks.some((m) => m.n === t)) b += text(x0 + t * sc, y + 28, String(t), { size: 11.5, fill: MUTED, anchor: "middle" });
    sk.marks.forEach((m, i) => {
      const x = x0 + m.n * sc;
      b += `<line x1="${x}" y1="${y - 14}" x2="${x}" y2="${y + 14}" stroke="${m.c}" stroke-width="3"/>`;
      b += `<circle cx="${x}" cy="${y}" r="7" fill="${m.c}" stroke="${WHITE}" stroke-width="2"/>`;
      const ly = y + 50 + (i % 2) * 34;
      b += `<line x1="${x}" y1="${y + 36}" x2="${x}" y2="${ly - 12}" stroke="${m.c}" stroke-width="1" stroke-dasharray="3 3"/>`;
      b += text(x, ly, `${m.n} ${sk.unit}`, { size: 13, bold: true, fill: m.c, anchor: "middle" });
      b += text(x, ly + 15, m.lab, { size: 11.5, fill: INK, anchor: "middle" });
    });
  });
  b += sumber(W, H, catatan);
  return svg(W, H, b);
}

// ---------- v7: alur satu kelas online, patokan, lalu tatap muka ----------
function alurSatuKelas(d) {
  const W = 1100, fh = 236;
  const b = [];
  const pita = (y, label, warna) => { b.push(rect(20, y, 1060, 26, warna, { r: 6 })); b.push(text(32, y + 18, label, { size: 13.5, bold: true, fill: NAVY })); };
  pita(12, d.pita1, NAVY_L);
  const t1 = 50;
  kartuFase(b, { x: 20, w: 280, ...d.k1 }, t1, fh);
  b.push(arrow(300, t1 + 118, 316));
  // kartu patokan
  const px = 316, pw = 300;
  b.push(rect(px, t1, pw, fh, GOLD_L));
  b.push(text(px + 14, t1 + 26, d.patokanJudul, { size: 15, bold: true, fill: NAVY }));
  d.patokan.forEach((t, i) => {
    const y = t1 + 56 + i * 29;
    b.push(`<circle cx="${px + 20}" cy="${y - 4}" r="4" fill="${NAVY}"/>`);
    b.push(text(px + 32, y, t, { size: 12.5 }));
  });
  b.push(arrow(616, t1 + 118, 632));
  kartuGerbang(b, { x: 632, ...d.gB }, t1);
  b.push(text(818, t1 + 90, d.catatanKanan, { size: 12.5, fill: MUTED, width: 250, lh: 17 }));
  const t2 = 352;
  pita(t2 - 38, d.pita2, GOLD_L);
  b.push(`<path d="M 717 ${t1 + 228} L 717 ${t2 - 6} L 160 ${t2 - 6}" stroke="${MUTED}" stroke-width="2.5" fill="none"/>`);
  b.push(`<polygon points="160,${t2 + 4} 153,${t2 - 7} 167,${t2 - 7}" fill="${MUTED}"/>`);
  kartuFase(b, { x: 20, w: 280, ...d.w }, t2, fh);
  b.push(arrow(300, t2 + 118, 316));
  kartuGerbang(b, { x: 316, ...d.gC }, t2);
  b.push(arrow(486, t2 + 118, 502));
  kartuFase(b, { x: 502, w: 280, ...d.c }, t2, fh);
  b.push(rect(798, t2, 282, fh, GOLD_L));
  if (!d.aturanJudul) b.push(coin(822, t2 + 26, NAVY));
  b.push(text(d.aturanJudul ? 814 : 842, t2 + 31, d.aturanJudul || "Aturan uang", { size: 14.5, bold: true, fill: NAVY }));
  b.push(text(814, t2 + 60, d.aturan, { size: 12.5, width: 254, lh: 17 }));
  const H = t2 + fh + 40;
  b.push(sumber(W, H, d.sumber));
  return svg(W, H, b.join("\n"));
}

// ---------- render ----------
async function renderAll(specs, outDir) {
  fs.mkdirSync(outDir, { recursive: true });
  const { chromium } = require("playwright");
  const browser = await chromium.launch();
  const page = await browser.newPage({ deviceScaleFactor: 2 });
  const out = {};
  for (const [name, s] of Object.entries(specs)) {
    const svgPath = path.join(outDir, name + ".svg"), pngPath = path.join(outDir, name + ".png");
    fs.writeFileSync(svgPath, s);
    const m = s.match(/viewBox="0 0 (\d+(?:\.\d+)?) (\d+(?:\.\d+)?)"/);
    const w = Math.ceil(+m[1]), h = Math.ceil(+m[2]);
    await page.setViewportSize({ width: w, height: h });
    await page.setContent(`<html><body style="margin:0">${s}</body></html>`);
    await page.screenshot({ path: pngPath, clip: { x: 0, y: 0, width: w, height: h } });
    out[name] = { svg: svgPath, png: pngPath, w, h };
  }
  await browser.close();
  return out;
}

// ---------- v12: alur dua kelas online dan satu kelas offline ----------
function alurTigaKelas(d) {
  const W = 1100, x0 = 20, cw = 300, gap = 80, top = 20, inner = cw - 32;
  const hs = d.kelas.map((k) => 84 + nLines(k.tgl, inner, 13.5, true) * 18 + 10 + nLines(k.isi, inner, 13.5) * 18 + 30 + nLines(k.hasil, inner, 13.5, true) * 18 + 64);
  const ch = Math.max(...hs);
  let b = "";
  d.kelas.forEach((k, i) => {
    const x = x0 + i * (cw + gap), warna = k.offline ? "#8A6500" : NAVY;
    b += rect(x, top, cw, ch, BG, { r: 10, stroke: LINE });
    b += rect(x, top, cw, 58, k.offline ? GOLD : NAVY, { r: 10 });
    b += `<rect x="${x}" y="${top + 40}" width="${cw}" height="18" fill="${k.offline ? GOLD : NAVY}"/>`;
    b += text(x + 16, top + 26, k.label, { size: 17, bold: true, fill: k.offline ? INK : WHITE });
    b += text(x + 16, top + 47, k.topik, { size: 13, fill: k.offline ? INK : NAVY_L });
    let y = top + 84;
    b += text(x + 16, y, k.tgl, { size: 13.5, bold: true, fill: warna, width: inner, lh: 18 });
    y += nLines(k.tgl, inner, 13.5, true) * 18 + 10;
    b += text(x + 16, y, k.isi, { size: 13.5, width: inner, lh: 18 });
    y += nLines(k.isi, inner, 13.5) * 18 + 12;
    b += text(x + 16, y, "Peserta pulang membawa", { size: 12.5, fill: MUTED });
    y += 18;
    b += text(x + 16, y, k.hasil, { size: 13.5, bold: true, width: inner, lh: 18 });
    b += rect(x + 14, top + ch - 46, cw - 28, 32, k.offline ? GOLD_L : NAVY_L, { r: 6 });
    b += text(x + cw / 2, top + ch - 25, k.harga, { size: 14, bold: true, fill: warna, anchor: "middle" });
  });
  d.gerbang.forEach((g, i) => {
    const gx = x0 + (i + 1) * cw + i * gap + 6, gw = gap - 12, gy = top + ch / 2 - 62;
    b += rect(gx, gy, gw, 124, GO_L, { r: 8, stroke: GO });
    b += text(gx + gw / 2, gy + 22, "Titik", { size: 12.5, bold: true, fill: GO, anchor: "middle" });
    b += text(gx + gw / 2, gy + 38, "keputusan", { size: 12.5, bold: true, fill: GO, anchor: "middle" });
    b += text(gx + gw / 2, gy + 62, g.tgl, { size: 12.5, bold: true, fill: INK, anchor: "middle" });
    b += text(gx + gw / 2, gy + 84, g.ukur, { size: 11, fill: MUTED, anchor: "middle", width: gw - 6, lh: 13 });
  });
  const ay = top + ch + 18, ah = 30 + nLines(d.aturan, 1020, 13.5) * 19 + 12;
  b += rect(x0, ay, 1060, ah, GOLD_L, { r: 10 });
  b += `<rect x="${x0}" y="${ay}" width="6" height="${ah}" rx="3" fill="${GOLD}"/>`;
  b += text(x0 + 22, ay + 24, d.aturanJudul, { size: 14.5, bold: true, fill: NAVY });
  b += text(x0 + 22, ay + 48, d.aturan, { size: 13.5, width: 1020, lh: 19 });
  const H = ay + ah + 36;
  b += sumber(W, H, d.sumber);
  return svg(W, H, b);
}

// ---------- v12: ke mana uang program pada satu skenario ----------
function aliranUang(d) {
  const W = 1100, x0 = 20, bw = 1060, top = 54;
  const total = d.segmen.reduce((a, s) => a + s.v, 0);
  let b = text(x0, 30, d.judul, { size: 16, bold: true, fill: NAVY });
  let x = x0;
  d.segmen.forEach((s) => {
    const w = (s.v / total) * bw;
    b += `<rect x="${x}" y="${top}" width="${w}" height="46" fill="${s.c}"/>`;
    if (w > 70) b += text(x + w / 2, top + 29, d.fmtPendek(s.v), { size: 14, bold: true, fill: s.t || WHITE, anchor: "middle" });
    x += w;
  });
  const cols = 2, colW = bw / cols;
  d.segmen.forEach((s, i) => {
    const cx = x0 + (i % cols) * colW, cy = top + 76 + Math.floor(i / cols) * 46;
    b += rect(cx, cy - 13, 18, 18, s.c, { r: 4 });
    b += text(cx + 28, cy + 1, `${s.label}: ${d.fmt(s.v)}`, { size: 14, bold: true });
    b += text(cx + 28, cy + 19, s.ket, { size: 12.5, fill: MUTED, width: colW - 40 });
  });
  const ky = top + 76 + Math.ceil(d.segmen.length / cols) * 46 + 10, kw = 520, kh = 26 + Math.max(...d.kartu.map((k) => nLines(k.isi, kw - 40, 13.5))) * 19 + 46;
  d.kartu.forEach((k, i) => {
    const kx = x0 + i * (kw + 20);
    b += rect(kx, ky, kw, kh, i ? GOLD_L : NAVY_L, { r: 10 });
    b += text(kx + 20, ky + 28, k.judul, { size: 14.5, bold: true, fill: i ? "#8A6500" : NAVY });
    b += text(kx + 20, ky + 58, k.angka, { size: 22, bold: true, fill: INK });
    b += text(kx + 20, ky + 84, k.isi, { size: 13.5, width: kw - 40, lh: 19 });
  });
  const H = ky + kh + 36;
  b += sumber(W, H, d.sumber);
  return svg(W, H, b);
}

// ---------- v12: hasil dua pihak per skenario ----------
function hasilDuaPihak(d) {
  const W = 1100, rowH = 74, top = 64, H = top + d.rows.length * rowH + 58;
  const lab = 300, x0 = 20 + lab, chartW = 1060 - lab - 150;
  const vals = d.rows.flatMap((r) => [r.mp, r.sb]);
  const mn = Math.min(0, ...vals), mx = Math.max(0, ...vals);
  const sc = chartW / (mx - mn), zero = x0 + (-mn) * sc;
  let b = "";
  b += rect(x0, 14, 16, 16, NAVY, { r: 3 }) + text(x0 + 24, 27, d.legendMp, { size: 13.5, bold: true });
  b += rect(x0 + 360, 14, 16, 16, GOLD, { r: 3 }) + text(x0 + 384, 27, d.legendSb, { size: 13.5, bold: true });
  b += `<line x1="${zero}" y1="${top - 12}" x2="${zero}" y2="${top + d.rows.length * rowH}" stroke="${INK}" stroke-width="1.5"/>`;
  b += text(zero, top + d.rows.length * rowH + 18, "Rp 0", { size: 12, fill: MUTED, anchor: "middle" });
  d.rows.forEach((r, i) => {
    const y = top + i * rowH;
    if (i % 2 === 0) b += `<rect x="20" y="${y - 6}" width="1060" height="${rowH}" fill="${BG}"/>`;
    b += text(32, y + 20, r.label, { size: 14, bold: true, width: lab - 30 });
    b += text(32, y + 40, r.ket, { size: 12.5, fill: MUTED, width: lab - 30 });
    [[r.mp, NAVY, 10], [r.sb, GOLD, 36]].forEach(([v, c, dy]) => {
      const w = Math.max(2, Math.abs(v) * sc), x = v < 0 ? zero - w : zero;
      b += `<rect x="${x}" y="${y + dy - 6}" width="${w}" height="20" rx="3" fill="${c}"/>`;
      const t = d.fmt(v);
      b += v < 0 ? text(x - 6, y + dy + 9, t, { size: 12.5, bold: true, anchor: "end" }) : text(x + w + 6, y + dy + 9, t, { size: 12.5, bold: true });
    });
  });
  b += sumber(W, H, d.sumber);
  return svg(W, H, b);
}

module.exports = { keadaanLapangan, alur, siapaKeluar, hasil, titikImpas, alurOnlineOffline, titikImpasN, alurSatuKelas, alurTigaKelas, aliranUang, hasilDuaPihak, renderAll };
