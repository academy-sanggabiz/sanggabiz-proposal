// Membuat proposal docx Modernpreneur versi 3 (versi 2 ditambah visual SVG di ringkasan). Arsip: build_proposal_v1.js, build_proposal_v2.js
// Semua angka anggaran dan proyeksi dihitung di berkas ini. Ringkasan hitungan dicetak ke layar untuk catatan tim.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Footer,
  AlignmentType, BorderStyle, WidthType, ShadingType, HeightRule, PageNumber, LevelFormat,
  VerticalAlign, TabStopType,
} = require("docx");

const NAVY_HEX = "#0B396D";
const NAVY = "0B396D", GOLD = "FFC00C", INK = "1D1D1F", MUTED = "5C5F66", LIGHT = "EEF3F9", LINE = "C9D2DE";
const FONT = "Montserrat";
const W = 9638;
const A = (f) => path.join(__dirname, "assets", f);

// ---------- penolong teks ----------
function runs(text, base = {}) {
  const out = [];
  const re = /(\[ISI TIM:[^\]]*\])|(\*\*[^*]+\*\*)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    if (m[1]) out.push(new TextRun({ text: m[1], ...base, bold: true, shading: { type: ShadingType.CLEAR, fill: "FFF200", color: "auto" }, color: INK }));
    else out.push(new TextRun({ text: m[2].slice(2, -2), ...base, bold: true }));
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const p = (text, o = {}) => new Paragraph({
  children: runs(text, o.run || {}), alignment: o.align || AlignmentType.LEFT,
  spacing: { after: o.after ?? 110, before: o.before ?? 0, line: o.line ?? 290 },
  keepNext: o.keepNext,
});
const h1 = (text, pb = true) => new Paragraph({ heading: "Heading1", children: [new TextRun({ text })], pageBreakBefore: pb, keepNext: true });
const h2 = (text) => new Paragraph({ heading: "Heading2", children: [new TextRun({ text })], keepNext: true });
const h3 = (text) => new Paragraph({ children: [new TextRun({ text, bold: true, size: 20, color: NAVY })], spacing: { before: 180, after: 90 }, keepNext: true });
const bullet = (text) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(text), spacing: { after: 70, line: 290 } });
let numCount = 0;
const numRefs = [];
function numList(items) {
  const ref = "n" + (numCount++);
  numRefs.push(ref);
  return items.map((t) => new Paragraph({ numbering: { reference: ref, level: 0 }, children: runs(t), spacing: { after: 70, line: 290 } }));
}
const spacer = (n = 120) => new Paragraph({ spacing: { after: n }, children: [] });
const rp = (n) => Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
const fmt = (n) => (n < 0 ? "-Rp " : "Rp ") + rp(Math.abs(n));
const jt = (n) => {
  const v = Math.sign(n) * Math.round(Math.abs(n) / 100000) / 10;
  const s = Math.abs(v).toFixed(1).replace(".", ",").replace(",0", "");
  return (v < 0 ? "minus Rp " : "Rp ") + s + " juta";
};
const caption = (t) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 160 }, children: [new TextRun({ text: t, size: 16, color: MUTED })] });

function callout(title, text) {
  const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ cantSplit: true, children: [new TableCell({
      width: { size: W, type: WidthType.DXA }, shading: { fill: LIGHT, type: ShadingType.CLEAR, color: "auto" },
      borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: GOLD } },
      margins: { top: 110, bottom: 110, left: 180, right: 160 },
      children: [
        new Paragraph({ spacing: { after: 50 }, children: [new TextRun({ text: title, bold: true, size: 17, color: NAVY, characterSpacing: 20 })] }),
        ...(Array.isArray(text) ? text : [text]).map((t) => new Paragraph({ spacing: { after: 40, line: 280 }, children: runs(t, { size: 18 }) })),
      ],
    })] })],
  });
}

// ---------- penolong tabel ----------
const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const borders = { top: thin, bottom: thin, left: thin, right: thin };
function cell(content, width, o = {}) {
  const lines = Array.isArray(content) ? content : [content];
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, borders, columnSpan: o.span,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    verticalAlign: o.valign || VerticalAlign.TOP,
    margins: { top: 60, bottom: 60, left: 90, right: 90 },
    children: lines.map((t) => new Paragraph({
      alignment: o.align || AlignmentType.LEFT, spacing: { after: 20, line: 250 },
      children: runs(String(t), { size: o.size || 16, bold: o.bold, color: o.color || INK }),
    })),
  });
}
function table(widths, header, rows, o = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const head = new TableRow({
    tableHeader: true, cantSplit: true,
    children: header.map((t, i) => cell(t, widths[i], { fill: NAVY, color: "FFFFFF", bold: true, size: 15, align: o.align && o.align[i] })),
  });
  const body = rows.map((r, ri) => {
    if (r && r.group) return new TableRow({ cantSplit: true, children: [cell(r.group, total, { fill: "DCE6F2", bold: true, span: widths.length, size: o.size })] });
    if (r && r.total) return new TableRow({ cantSplit: true, children: [
      cell(r.total, widths.slice(0, -1).reduce((a, b) => a + b, 0), { fill: r.fill || LIGHT, bold: true, span: widths.length - 1, size: o.size }),
      cell(r.value, widths[widths.length - 1], { fill: r.fill || LIGHT, bold: true, align: AlignmentType.RIGHT, size: o.size }),
    ] });
    return new TableRow({
      cantSplit: true,
      children: r.map((c, i) => {
        const obj = c && typeof c === "object" && !Array.isArray(c);
        return cell(obj && c.text !== undefined ? c.text : c, widths[i], {
          fill: obj && c.bg ? c.bg : (o.firstBold && i === 0 ? LIGHT : (ri % 2 ? "F7F9FC" : undefined)),
          align: o.align && o.align[i], size: o.size, bold: (obj && c.bold === true) || (o.firstBold && i === 0),
        });
      }),
    });
  });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}
const img = (file, w, h) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, children: [new ImageRun({ type: "png", data: fs.readFileSync(A(file)), transformation: { width: w, height: h } })] });

// =====================================================================
// ANGKA v2. Harga mengikuti STANDAR-HARGA.md dan riset di 02-RISET-HARGA-JAKARTA.md dan 03-RISET-PASAR-OFFLINE.md
// Prinsip v2: biaya besar baru keluar setelah angka pendaftar melewati titik impas.
// =====================================================================
const FEE = 0.10;
const PLATFORM = 0.035; // Loket, tarif standar termasuk PPN
const BAGI_HASIL = 0.20; // bagian Sanggabiz dari laba bersih program bila positif (usulan)

// Baris: [tahap, uraian, volume, satuan, harga satuan, jenis] jenis "L" = uang keluar ke vendor, "J" = jasa tim Sanggabiz
const FASE0 = [
  ["Pendataan", "Analisis data pelanggan dan followers, laporan segmen", 1, "paket", 3000000, "J"],
  ["Pendataan", "Survei minat dan wawancara 10 pelanggan", 1, "paket", 1500000, "J"],
  ["Pendaftaran", "Halaman pendaftaran minat dan kursi prioritas", 1, "paket", 1000000, "J"],
  ["Pendaftaran", "Desain konten validasi: 5 desain, 2 video pendek dari bahan Mas Putra", 1, "paket", 1000000, "J"],
  ["Pendaftaran", "Admin pendaftaran dan layanan WhatsApp", 0.25, "orang-bulan", 6000000, "J"],
  ["Pendaftaran", "Pengelolaan uji iklan dan laporan biaya per pendaftar", 1, "paket", 750000, "J"],
  ["Pendaftaran", "Dana uji iklan Meta, sasaran Jabodetabek", 1, "paket", 1000000, "L"],
  ["Keputusan", "Laporan validasi dan bahan rapat keputusan", 1, "paket", 1000000, "J"],
  ["Lintas tahap", "Manajer proyek (Desember 2026 sampai awal Januari 2027)", 0.25, "orang-bulan", 10000000, "J"],
];
const FASE1 = [
  ["Persiapan", "Rancangan workshop: alur, jadwal acara, halaman pendaftaran", 1, "paket", 2000000, "J"],
  ["Persiapan", "Penyusunan buku kerja peserta dari materi Mas Putra", 1, "paket", 3000000, "J"],
  ["Pemasaran dan penjualan", "Pengelolaan iklan dan laporan penjualan", 1, "bulan", 1500000, "J"],
  ["Pemasaran dan penjualan", "Dana iklan Meta, sasaran Jabodetabek", 1, "paket", 3000000, "L"],
  ["Pemasaran dan penjualan", "Desain konten promosi", 1, "paket", 2000000, "J"],
  ["Pemasaran dan penjualan", "Admin penjualan dan layanan peserta lewat WhatsApp", 0.5, "orang-bulan", 6000000, "J"],
  ["Pemasaran dan penjualan", "Kemitraan komunitas dan masjid kantor (10 mitra dihubungi)", 1, "paket", 1000000, "J"],
  ["Hari acara", "Paket meeting sehari penuh: ruang, 2 rehat kopi, 1 makan (40 peserta, 10 tim dan cadangan)", 50, "orang", 350000, "L"],
  ["Hari acara", "Buku kerja dan perlengkapan peserta", 40, "set", 75000, "L"],
  ["Hari acara", "X-banner 60 x 160 cm", 2, "unit", 150000, "L"],
  ["Hari acara", "MC", 1, "acara", 1500000, "J"],
  ["Hari acara", "Kru: registrasi, logistik, operator, pendamping peserta", 5, "orang-hari", 350000, "J"],
  ["Hari acara", "Dokumentasi foto, video sorotan, 5 reels", 1, "paket", 3000000, "L"],
  ["Hari acara", "Transport lokal tim dan kebutuhan hari acara", 1, "hari acara", 300000, "J"],
  ["Setelah acara", "Survei peserta, rekap data hadir dan sumber pendaftar", 1, "paket", 1000000, "J"],
  ["Lintas tahap", "Manajer proyek (Januari 2027)", 0.4, "orang-bulan", 10000000, "J"],
];
const FASE2 = [
  ["Persiapan", "Rancangan program coaching kelompok", 1, "paket", 2000000, "J"],
  ["Persiapan", "Penyusunan buku kerja coaching", 1, "paket", 3000000, "J"],
  ["Pemasaran dan penjualan", "Desain konten promosi coaching", 1, "paket", 2000000, "J"],
  ["Pemasaran dan penjualan", "Admin penjualan dan layanan peserta", 0.25, "orang-bulan", 6000000, "J"],
  ["Hari acara", "Paket meeting sehari penuh (12 peserta, 3 tim, 3 pertemuan)", 45, "orang-hari", 350000, "L"],
  ["Hari acara", "Buku kerja coaching", 12, "set", 75000, "L"],
  ["Hari acara", "Kru (2 orang, 3 pertemuan)", 6, "orang-hari", 350000, "J"],
  ["Hari acara", "Dokumentasi foto pertemuan pertama", 1, "paket", 1500000, "L"],
  ["Hari acara", "Transport lokal tim dan kebutuhan hari acara", 3, "hari acara", 300000, "J"],
  ["Setelah acara", "Survei peserta dan rekap data", 1, "paket", 1000000, "J"],
  ["Setelah acara", "Admin grup pendampingan selama 6 minggu", 1, "paket", 1500000, "J"],
  ["Setelah acara", "Laporan program dan usulan putaran berikutnya", 1, "paket", 2500000, "J"],
  ["Lintas tahap", "Manajer proyek (Februari sampai Juni 2027)", 0.4, "orang-bulan", 10000000, "J"],
];
const sum = (rows, jenis) => rows.filter((r) => !jenis || r[5] === jenis).reduce((a, r) => a + r[2] * r[4], 0);
const F0L = sum(FASE0, "L"), F0J = sum(FASE0, "J");
const F1L = sum(FASE1, "L"), F1J = sum(FASE1, "J"), F1D = F1L + F1J, F1T = F1D * (1 + FEE);
const F2L = sum(FASE2, "L"), F2J = sum(FASE2, "J"), F2D = F2L + F2J, F2T = F2D * (1 + FEE);

const HARGA = {
  W: { nama: "Workshop sehari", normal: 1500000, awal: 1200000, tandaJadi: 250000 },
  C: { nama: "Coaching kelompok", normal: 10000000, awal: 8000000, tandaJadi: 1000000 },
};
const avg = (k) => (HARGA[k].normal + HARGA[k].awal) / 2; // asumsi separuh pembeli memakai harga kursi prioritas
const bersih1 = (k) => avg(k) * (1 - PLATFORM);
const rev = (k, n) => n * bersih1(k);
const impas = (biaya, k) => Math.ceil(biaya / bersih1(k));
const BE = {
  W_uang: impas(F1L, "W"), W_penuh: impas(F1T, "W"),
  C_uang: impas(F2L, "C"), C_penuh: impas(F2T, "C"),
};
const GATE = { W_lanjut: 25, W_ubah: 15, minat_lanjut: 170, minat_ubah: 100, C_lanjut: 5, C_ubah: 3, Cminat_lanjut: 15, Cminat_ubah: 8 };

function skenario(nW, nC) {
  const h1 = nW ? rev("W", nW) - F1T : 0;
  const h2 = nC ? rev("C", nC) - F2T : 0;
  const labaProgram = -F0L + h1 + h2;
  const bagi = labaProgram > 0 ? labaProgram * BAGI_HASIL : 0;
  const mp = labaProgram - bagi;
  const sb = -F0J + (nW ? F1D * FEE : 0) + (nC ? F2D * FEE : 0) + bagi; // dibanding tarif jasa penuh
  return { nW, nC, h1, h2, labaProgram, bagi, mp, sb, pendapatan: rev("W", nW) + rev("C", nC) };
}
const SK = {
  "Berhenti di Fase 0": { ...skenario(0, 0), mp: -F0L, sb: -F0J },
  "Batas bawah": skenario(GATE.W_lanjut, 0),
  Dasar: skenario(30, 7),
  Optimis: skenario(40, 10),
};
// program impas penuh bila workshop 30 orang: berapa kursi coaching
const impasCoaching30 = (() => { for (let n = 1; n <= 12; n++) if (skenario(30, n).labaProgram >= 0) return n; return 99; })();

console.log(JSON.stringify({ F0L, F0J, F1L, F1J, F1D, F1T, F2L, F2J, F2D, F2T, BE, impasCoaching30,
  SK: Object.fromEntries(Object.entries(SK).map(([k, v]) => [k, Object.fromEntries(Object.entries(v).map(([a, b]) => [a, Math.round(b)]))])) }, null, 1));

// =====================================================================
// ISI DOKUMEN
// =====================================================================
const none = (c) => ({ style: BorderStyle.NONE, size: 0, color: c });
const cover = [
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({
      height: { value: 12300, rule: HeightRule.EXACT },
      children: [new TableCell({
        width: { size: W, type: WidthType.DXA }, shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" },
        borders: { top: none(NAVY), bottom: none(NAVY), left: none(NAVY), right: none(NAVY) },
        margins: { top: 500, bottom: 400, left: 560, right: 560 },
        children: [
          new Paragraph({ spacing: { after: 2400 }, children: [new ImageRun({ type: "png", data: fs.readFileSync(A("logo_white.png")), transformation: { width: 150, height: 30 } })] }),
          new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "PROPOSAL KERJA SAMA", font: FONT, bold: true, size: 20, color: GOLD, characterSpacing: 60 })] }),
          new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: "Kelas Offline Modernpreneur di Jakarta", font: FONT, bold: true, size: 52, color: "FFFFFF" })] }),
          new Paragraph({ spacing: { after: 2200 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } }, children: [new TextRun({ text: "Mulai dari validasi bersama. Biaya besar baru keluar setelah pendaftar melewati titik impas", font: FONT, size: 24, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Disiapkan untuk Mas Putra, Founder Modernpreneur", font: FONT, size: 22, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Diajukan oleh Sanggabiz", font: FONT, bold: true, size: 22, color: "FFFFFF" })] }),
          new Paragraph({ children: [new TextRun({ text: "Versi 3, 30 November 2026", font: FONT, size: 22, color: "DCE6F2" })] }),
        ],
      })],
    })],
  }),
  spacer(300),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [3212, 3213, 3213],
    rows: [new TableRow({ children: [
      ["Fase 0", `Validasi bersama 5 minggu. Uang keluar Modernpreneur ${fmt(F0L)}`],
      ["3 titik keputusan", "Lanjut, ubah cara, atau berhenti, berdasar angka pendaftar"],
      ["Desember - Juni", "Workshop 30 Januari 2027, coaching April - Mei 2027"],
    ].map(([a, b], i) => new TableCell({
      width: { size: 3212 + (i ? 1 : 0), type: WidthType.DXA },
      borders: { top: { style: BorderStyle.SINGLE, size: 18, color: GOLD }, bottom: none("FFFFFF"), left: none("FFFFFF"), right: none("FFFFFF") },
      margins: { top: 120, bottom: 60, left: 120, right: 160 },
      children: [
        new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: a, bold: true, size: 26, color: NAVY })] }),
        new Paragraph({ children: [new TextRun({ text: b, size: 17, color: MUTED })] }),
      ],
    })) })],
  }),
];

const S = SK.Dasar, SB0 = SK["Berhenti di Fase 0"], SBB = SK["Batas bawah"], SO = SK.Optimis;

// ---------- Ringkasan (v3: visual SVG dengan PNG cadangan, dibuat oleh visual.js) ----------
const V = require("./visual");
const visSpecs = {
  "v0-keadaan-lapangan": V.keadaanLapangan(),
  "v1-alur-dan-titik-keputusan": V.alur({
    f0: `${jt(F0L)} (iklan)`, f1: jt(F1T), f2: jt(F2T), bagi: `${Math.round(BAGI_HASIL * 100)} persen`,
    g1: [`${GATE.W_lanjut} atau lebih`, `${GATE.W_ubah} - ${GATE.W_lanjut - 1}`, `di bawah ${GATE.W_ubah}`],
    g2: [`${GATE.C_lanjut} atau lebih`, `${GATE.C_ubah} - ${GATE.C_lanjut - 1}`, `di bawah ${GATE.C_ubah}`],
  }),
  "v2-siapa-keluar-apa": V.siapaKeluar({
    mp: [
      { orang: "Mas Putra sekitar 8 jam, tim sekitar 4 jam", uang: `${jt(F0L)} untuk uji iklan` },
      { orang: "Mas Putra 1 hari acara dan sekitar 10 jam persiapan", uang: `${jt(F1T)}, sebagian besar dari uang tiket` },
      { orang: "Mas Putra 3 hari pertemuan dan grup 6 minggu", uang: `${jt(F2T)}, sebagian besar dari uang coaching` },
    ],
    sb: [
      { orang: "Sekitar 1 orang-bulan dari 5 peran", uang: `Rp 0 tunai. Waktu tim ${jt(F0J)} tidak ditagih` },
      { orang: "Sekitar 1,2 orang-bulan, MC, 5 kru hari acara", uang: `Menerima ${jt(F1T)}, lalu membayar vendor ${jt(F1L)}` },
      { orang: "Sekitar 0,9 orang-bulan, 2 kru tiap pertemuan", uang: `Menerima ${jt(F2T)}, lalu membayar vendor ${jt(F2L)}` },
    ],
  }),
  "v3-hasil-tiap-pihak": V.hasil({
    fmt: (v) => jt(v).replace("minus ", "-"),
    rows: [
      { label: "Berhenti di Fase 0", ket: "Angka validasi tidak tercapai", mp: SB0.mp, sb: SB0.sb },
      { label: "Batas bawah", ket: `Workshop ${SBB.nW} orang, coaching batal`, mp: SBB.mp, sb: SBB.sb },
      { label: "Skenario dasar", ket: `Workshop ${S.nW}, coaching ${S.nC}`, mp: S.mp, sb: S.sb },
      { label: "Skenario optimis", ket: `Workshop ${SO.nW}, coaching ${SO.nC}`, mp: SO.mp, sb: SO.sb },
    ],
  }),
  "v4-titik-impas": V.titikImpas({
    w: [
      { n: BE.W_uang, lab: "impas vendor", c: "#B7791F" },
      { n: GATE.W_lanjut, lab: "batas lanjut", c: "#1F7A4D" },
      { n: 30, lab: "skenario dasar", c: NAVY_HEX },
      { n: BE.W_penuh, lab: "impas penuh", c: "#B42318" },
    ],
    c: [
      { n: BE.C_uang, lab: "impas vendor", c: "#B7791F" },
      { n: BE.C_penuh, lab: "impas penuh dan batas lanjut", c: "#B42318" },
      { n: 7, lab: "skenario dasar", c: NAVY_HEX },
    ],
  }),
};
function visImg(vis, name) {
  const v = vis[name], w = 640, h = Math.round(640 * v.h / v.w);
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new ImageRun({
    type: "svg", data: fs.readFileSync(v.svg), transformation: { width: w, height: h },
    fallback: { type: "png", data: fs.readFileSync(v.png) },
  })] });
}
const tanya = (judul, inti) => [h3(judul), p(inti, { after: 60, run: { bold: true, size: 18 } })];
function buatRingkasan(vis) {
  return [
    h1("Ringkasan untuk Pimpinan", false),
    p("Kami tidak mengusulkan langsung menyewa tempat. Program dibuka dengan lima minggu validasi bersama. Tempat baru dipesan bila peserta Jakarta yang membayar tanda jadi sudah melewati titik impas. Bila belum, program dihentikan atau caranya diubah, dan tanda jadi dikembalikan penuh."),
    ...tanya("Keadaan lapangan", "Audiens terbesar ada di Jabodetabek, dan pasar Jakarta sudah terbiasa membayar kelas berjenjang."),
    visImg(vis, "v0-keadaan-lapangan"),
    ...tanya("Kita melakukan apa", "Tiga fase. Setiap fase baru jalan bila angka di titik keputusan sebelumnya terpenuhi."),
    visImg(vis, "v1-alur-dan-titik-keputusan"),
    ...tanya("Keluar berapa, oleh siapa", `Fase 0 hanya ${jt(F0L)} uang Modernpreneur dan waktu tim Sanggabiz. Uang besar baru keluar setelah lolos titik keputusan.`),
    visImg(vis, "v2-siapa-keluar-apa"),
    ...tanya("Dapat berapa", `Bila berhenti di Fase 0, Modernpreneur hanya kehilangan ${jt(-SB0.mp)}. Kerugian terbesar setelah lolos Fase 0 sekitar ${jt(-SBB.mp)}. Laba datang bila coaching terisi.`),
    visImg(vis, "v3-hasil-tiap-pihak"),
    ...tanya("Titik impas", `Workshop menutup biaya vendornya mulai ${BE.W_uang} peserta. Program impas penuh bila workshop terisi 30 dan coaching ${impasCoaching30}.`),
    visImg(vis, "v4-titik-impas"),
    p("Harga program high-ticket Modernpreneur yang sudah berjalan adalah angka terpenting yang belum kami terima, karena menentukan harga coaching.", { before: 80, run: { size: 17 } }),
    h3("Keputusan yang kami minta"),
    ...numList([
      "Persetujuan Fase 0 validasi bersama dan pembagian peran di Bab 3.",
      "Data pelanggan dan audiens sesuai daftar di Bab 3.4, dengan perjanjian kerahasiaan.",
      "Persetujuan angka keputusan di Bab 2.2 sebelum pendaftaran dibuka.",
    ]),
  ];
}

// ---------- Bab 1 Keadaan lapangan ----------
const bab1 = [
  h1("1. Keadaan Lapangan"),
  h2("1.1 Audiens Modernpreneur"),
  p("Data Instagram @masputra.ip per 27 November 2026 mencatat 68.170 followers, dengan 67.796 akun terbaca usianya [2]. Tiga dari empat followers berusia 25 - 44 tahun, usia karyawan dan profesional yang menjadi sasaran program."),
  img("grafik-usia-followers.png", 540, 250),
  caption("Gambar 1. Usia followers @masputra.ip"),
  img("grafik-wilayah-followers.png", 540, 240),
  caption("Gambar 2. Followers per wilayah"),
  p("Yang lain dari data yang sama: puncak aktivitas setiap hari pukul 18.00 - 21.00 WIB. Konten kolaborasi dengan kreator lain pada 13 November 2026 ditonton 135.855 kali. Instagram tidak mencatat profesi, sehingga segmen karyawan, profesional, dan pemilik usaha masih berupa dugaan dari perilaku konten."),
  h2("1.2 Kenapa Jakarta lebih dulu"),
  ...numList([
    "Jakarta 5.763 followers, ditambah Bekasi, Depok, Tangerang, Bogor, dan Cibinong menjadi 11.073. Bandung sebagai kota berikutnya 2.679 [2].",
    "Penduduk DKI Jakarta 10,72 juta jiwa [3]. Sekitar 3,3 juta berusia 25 - 44 tahun (hitungan kami dari tabel BPS DKI) [4]. Sekitar 84 persen beragama Islam [5].",
    "Rata-rata upah buruh DKI Rp 5,9 juta per bulan, tertinggi di Indonesia [6]. 63 persen pekerja DKI bekerja di sektor formal [7].",
    "Satu acara di Jakarta bisa dijangkau dari seluruh Jabodetabek lewat KRL dan MRT.",
  ]),
  h2("1.3 Harga kelas serupa di Jakarta"),
  table([2300, 4300, 3038], ["Jenis", "Contoh", "Harga"], [
    ["Seminar", "Sekolah Seller Jakarta Pusat, KONEK 2025, Indonesia Summit 2026, Hijrahfest Ramadan", "Rp 97 ribu - 350 ribu"],
    ["Workshop sehari", "Remote Skills Academy offline workshop", "Rp 599 ribu - 999 ribu"],
    ["Kelas coach dan personal branding", "NCA NLP Coaching Workshop, Certrova Trainerpreneur, SITRA ITS Personal Branding, Berkarya Training", "Rp 2,5 juta - 6,5 juta"],
    ["Program premium", "Program NextLevel, Smart Business Coach, private workshop iklan", "Rp 15 juta - 17 juta"],
  ], { firstBold: true }),
  p("Sumber semua contoh di rujukan [8]. Kami belum menemukan kelas tatap muka bertema monetisasi keahlian untuk profesional Muslim di Jakarta yang mencantumkan harga terbuka.", { before: 60, run: { size: 16, color: MUTED } }),
  h2("1.4 Cara pemain lain memulai"),
  table([2300, 7338], ["Pemain", "Yang mereka lakukan"], [
    ["Komunitas TDA", "Tumbuh lewat pertemuan rutin per kota. Pertemuan di Balikpapan dihadiri sekitar 30 orang [9]"],
    ["YukNgaji", "Kajian perdana di Makassar dihadiri 26 orang. Kini 33 regional [10]"],
    ["Hijrahfest", "Tiket Rp 80 - 85 ribu habis seminggu sebelum acara pertama 2018. Kini punya edisi Ramadan dan format ringkas di Grand Slipi [11]"],
    ["Satu Persen dan KPMI Jakarta", "Acara bersama komunitas lain dengan dukungan sponsor bank [12]"],
  ], { firstBold: true }),
  p("Polanya sama: satu kota, mulai terbatas, harga berjenjang dengan potongan pendaftar awal, dan mitra komunitas. Pola ini kami pakai di proposal ini dan kami jadikan standar kerja Sanggabiz untuk membuka pasar tatap muka.", { before: 80 }),
];

// ---------- Bab 2 Cara kerja ----------
const bab2 = [
  h1("2. Cara Kerja: Tiga Fase dan Titik Keputusan"),
  h2("2.1 Alur"),
  table([1500, 2700, 2700, 2738], ["Fase", "Yang terjadi", "Uang yang keluar", "Titik keputusan"], [
    ["Fase 0\n7 Des - 9 Jan", "Survei, pendaftaran minat, kursi prioritas dengan tanda jadi, uji iklan. Tempat belum dipesan", `Modernpreneur ${fmt(F0L)} untuk iklan. Sanggabiz waktu tim, tidak ditagih`, "Rapat Senin 11 Januari 2027"],
    ["Fase 1\n11 - 30 Jan", "Penjualan sisa kursi, workshop sehari Sabtu 30 Januari 2027, penawaran coaching di akhir workshop", `${fmt(F1T)}, sebagian besar dari uang tiket`, "Cek penjualan Sabtu 16 Januari 2027 (H-14)"],
    ["Fase 2\nFeb - Jun", "Penjualan coaching selama Ramadan, coaching 17 April, 8 Mei, 22 Mei 2027, pendampingan grup 6 minggu", `${fmt(F2T)}, sebagian besar dari uang coaching`, "Rapat Sabtu 3 April 2027"],
  ], { firstBold: true }),
  h2("2.2 Angka keputusan"),
  p(`Angka di bawah dihitung dari titik impas. Workshop menutup biaya vendornya (tempat, makan, cetak, iklan, dokumentasi) mulai ${BE.W_uang} peserta pada harga rata-rata ${fmt(avg("W"))}. Kami memasang batas lanjut ${GATE.W_lanjut} kursi supaya ada ruang aman. Coaching menutup biaya penuhnya mulai ${BE.C_penuh} peserta.`),
  table([3300, 2113, 2113, 2112], ["Ukuran", "Lanjut", "Ubah cara", "Berhenti"], [
    [{ text: "Rapat 11 Januari: kursi prioritas workshop berbayar tanda jadi, domisili Jabodetabek", bold: true }, `${GATE.W_lanjut} atau lebih`, `${GATE.W_ubah} - ${GATE.W_lanjut - 1}`, `Di bawah ${GATE.W_ubah}`],
    ["Rapat 11 Januari: pendaftar minat gratis domisili Jabodetabek", `${GATE.minat_lanjut} atau lebih`, `${GATE.minat_ubah} - ${GATE.minat_lanjut - 1}`, `Di bawah ${GATE.minat_ubah}`],
    ["Rapat 11 Januari: peminat program coaching berbayar dari survei", `${GATE.Cminat_lanjut} orang atau lebih`, `${GATE.Cminat_ubah} - ${GATE.Cminat_lanjut - 1}`, `Di bawah ${GATE.Cminat_ubah}`],
    [{ text: "16 Januari (H-14): kursi workshop lunas", bold: true }, `${GATE.W_lanjut} atau lebih`, `${BE.W_uang} - ${GATE.W_lanjut - 1}: ruang dan pesanan makan disesuaikan`, `Di bawah ${BE.W_uang}: geser ke April, tanda jadi bisa diminta kembali`],
    [{ text: "3 April: kursi coaching lunas atau bertanda jadi", bold: true }, `${GATE.C_lanjut} atau lebih`, `${GATE.C_ubah} - ${GATE.C_lanjut - 1}: pindah ke ruang yang lebih hemat`, `Di bawah ${GATE.C_ubah}: batal, uang dikembalikan`],
  ], { size: 16, align: [AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.CENTER] }),
  p(`Ukuran yang dicetak tebal menentukan keputusan. Ukuran lain membantu memilih cara bila hasilnya di kolom "ubah cara". Angka pendaftar minat ${GATE.minat_lanjut} berasal dari ${GATE.W_lanjut} kursi dibagi perkiraan 15 persen pendaftar minat yang akhirnya membayar. Angka 15 persen ini perkiraan kami dan akan diganti dengan angka nyata dari Fase 0.`, { before: 80 }),
  h2("2.3 Yang dimaksud ubah cara"),
  ...numList([
    "Memakai ruang yang lebih terbatas atau ruang kerja bersama dengan harga per jam, misalnya untuk 20 - 25 orang.",
    "Menggeser workshop ke April setelah Idul Fitri dan memakai Ramadan untuk membangun minat lewat siaran langsung.",
    "Mengganti tema atau harga sesuai jawaban survei.",
    "Menggandeng komunitas atau sponsor untuk menanggung konsumsi.",
  ]),
];

// ---------- Bab 3 Fase 0 ----------
const fase0Kegiatan = [
  ["Minggu 1", "Serah data pelanggan dan audiens (Bab 3.4). Setujui survei dan halaman pendaftaran", "Analisis data, siapkan survei, halaman pendaftaran minat dan kursi prioritas, minta penawaran tertulis dan tahan tanggal hotel tanpa uang muka"],
  ["Minggu 2", "Kirim survei dan undangan ke pelanggan lama lewat WhatsApp dan email. Satu siaran langsung Instagram pukul 19.00 WIB", "Desain konten, jawab pertanyaan di WhatsApp, wawancara 10 pelanggan"],
  ["Minggu 3", "Rekam 2 video pendek untuk iklan dan unggahan. Buka kursi prioritas", "Jalankan uji iklan Rp 1 juta, catat biaya per pendaftar, hubungi 10 komunitas dan masjid kantor"],
  ["Minggu 4", "Siaran langsung kedua dan pengingat tenggat kursi prioritas", "Rekap harian pendaftar, admin pembayaran tanda jadi"],
  ["Minggu 5", "Rapat keputusan Senin 11 Januari 2027", "Laporan validasi: pendaftar per kota, jawaban survei, biaya per pendaftar, usulan lanjut, ubah, atau berhenti"],
];
const bab3 = [
  h1("3. Fase 0: Validasi Bersama"),
  p("Fase 0 menjawab satu pertanyaan: berapa orang di Jabodetabek yang benar-benar mau membayar untuk kelas tatap muka Mas Putra. Bukti terkuatnya uang tanda jadi, bukan jumlah like atau isian formulir."),
  h2("3.1 Kursi prioritas"),
  table([2600, 7038], ["Hal", "Isi"], [
    ["Apa", "Pendaftar membayar tanda jadi untuk mengunci kursi workshop dengan harga khusus"],
    ["Harga", `Tanda jadi ${fmt(HARGA.W.tandaJadi)}, dipotong dari harga kursi prioritas ${fmt(HARGA.W.awal)}. Harga normal setelah Fase 0 ${fmt(HARGA.W.normal)}`],
    ["Jaminan", "Bila workshop tidak jadi diadakan atau digeser tanggalnya, tanda jadi dikembalikan penuh. Ditulis jelas di halaman pendaftaran"],
    ["Uang masuk ke", "Rekening atau akun penjualan tiket milik Modernpreneur"],
  ], { firstBold: true }),
  h2("3.2 Siapa mengerjakan apa"),
  table([1400, 4000, 4238], ["Waktu", "Modernpreneur", "Sanggabiz"], fase0Kegiatan, { firstBold: true }),
  h2("3.3 Siapa keluar apa"),
  table([2400, 3600, 3638], ["", "Modernpreneur", "Sanggabiz"], [
    ["Orang", "Mas Putra sekitar 8 jam: 2 siaran langsung, rekam 2 video, menyetujui survei, rapat keputusan. Admin atau tim Modernpreneur sekitar 4 jam: ekspor data dan kirim pesan ke pelanggan", "Sekitar 1 orang-bulan: manajer proyek, analis data, desainer, admin pendaftaran, pengelola iklan"],
    ["Uang", `${fmt(F0L)} dana uji iklan Meta, dibayar langsung ke Meta. Biaya platform tiket 3,5 persen dipotong dari tanda jadi yang masuk`, `Rp 0 tunai. Waktu tim senilai ${fmt(F0J)} ditanggung Sanggabiz sebagai investasi bersama dan tidak ditagih, apa pun hasilnya`],
    ["Yang didapat", "Data pembeli nyata di Jakarta, jawaban survei, uang tanda jadi yang menjadi bagian harga tiket", "Bukti apakah kerja sama layak dilanjutkan"],
  ], { firstBold: true }),
  p("Rincian nilai waktu tim Sanggabiz di Fase 0:", { before: 120, after: 60 }),
  anggaranSederhana(FASE0),
  h2("3.4 Data yang kami minta dari Modernpreneur"),
  p("Data diserahkan setelah perjanjian kerahasiaan ditandatangani. Nama dan kontak boleh disamarkan. Data diolah sesuai Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi [13]."),
  table([600, 4300, 4738], ["No", "Data", "Untuk apa"], [
    ["1", "Daftar pelanggan: kota, produk yang dibeli, tanggal, nilai", "Menghitung pembeli nyata di Jabodetabek"],
    ["2", "Jumlah kontak WhatsApp dan email, serta berapa yang biasanya membuka dan membalas", "Memperkirakan penjualan dari daftar sendiri"],
    ["3", "Harga, jumlah klien, dan cara jual program high-ticket", "Menentukan harga coaching"],
    ["4", "Riwayat kelas online: pendaftar, hadir, membeli", "Mengganti perkiraan konversi dengan angka Modernpreneur sendiri"],
    ["5", "Data Instagram 90 hari per unggahan, termasuk klik tautan", "Memilih tema dan konten promosi"],
    ["6", "Testimoni klien dengan izin publikasi", "Bahan promosi"],
  ], { align: [AlignmentType.CENTER] }),
];
function anggaranSederhana(rows) {
  const widths = [500, 4838, 800, 1300, 1100, 1100];
  const out = rows.map((r, i) => [String(i + 1), r[1], String(r[2]).replace(".", ","), r[3], rp(r[4]), rp(r[2] * r[4])]);
  out.push({ total: "Waktu tim Sanggabiz (ditanggung Sanggabiz)", value: rp(sum(rows, "J")) });
  out.push({ total: "Uang keluar Modernpreneur (dana iklan)", value: rp(sum(rows, "L")) });
  return table(widths, ["No", "Uraian", "Vol", "Satuan", "Harga satuan", "Jumlah (Rp)"], out,
    { size: 15, align: [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] });
}

// ---------- anggaran per fase ----------
function anggaran(rows, judul) {
  const widths = [500, 4338, 800, 1300, 1300, 1400];
  const out = [];
  let tahap = null, no = 0;
  for (const r of rows) {
    if (r[0] !== tahap) { tahap = r[0]; out.push({ group: tahap }); }
    no += 1;
    out.push([String(no), r[1], String(r[2]).replace(".", ","), r[3], rp(r[4]), rp(r[2] * r[4])]);
  }
  const D = rows.reduce((a, r) => a + r[2] * r[4], 0);
  out.push({ total: "Jumlah", value: rp(D) });
  out.push({ total: "Fee 10 persen", value: rp(D * FEE) });
  out.push({ total: `Total ${judul}`, value: rp(D * (1 + FEE)), fill: "DCE6F2" });
  return table(widths, ["No", "Uraian", "Vol", "Satuan", "Harga satuan", "Jumlah (Rp)"], out,
    { size: 15, align: [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] });
}
function siapaKeluar(fase, orangMp, orangSb, L, J) {
  return table([2400, 3600, 3638], ["", "Modernpreneur", "Sanggabiz"], [
    ["Orang", orangMp, orangSb],
    ["Uang", `Membayar ${fmt((L + J) * (1 + FEE))}: biaya vendor ${fmt(L)} dan jasa tim ${fmt(J)} ditambah fee 10 persen. Biaya vendor dibayar dari uang tiket yang sudah masuk. Uang muka tempat ditalangi Modernpreneur`, `Menjalankan seluruh pekerjaan di tabel anggaran. Tidak ada uang Sanggabiz yang keluar untuk vendor`],
  ], { firstBold: true });
}

// ---------- Bab 4 Fase 1 ----------
const bab4 = [
  h1("4. Fase 1: Workshop Sehari"),
  p(`Workshop hanya jalan bila rapat 11 Januari menyatakan lanjut. Sabtu 30 Januari 2027, pukul 08.30 - 16.30 WIB, 40 kursi. Harga kursi prioritas ${fmt(HARGA.W.awal)}, harga normal ${fmt(HARGA.W.normal)}. Peserta pulang membawa satu penawaran jasa dari keahliannya yang siap ditawarkan.`),
  h2("4.1 Jalannya workshop"),
  p("Contoh ini memakai tema peta keahlian. Tema akhir dipilih dari survei Fase 0 (Bab 7).", { after: 80 }),
  table([1500, 3000, 3500, 1638], ["Waktu", "Sesi", "Yang dikerjakan peserta", "Yang dibawa pulang"], [
    ["08.30 - 09.00", "Registrasi", "Daftar ulang, kuis singkat 5 soal", ""],
    ["09.00 - 10.30", "Memetakan keahlian", "Menulis 10 keahlian dari riwayat kerja, lalu memilih 3 yang paling dicari orang", "Peta keahlian"],
    ["10.45 - 12.00", "Menyusun penawaran", "Menulis siapa yang dibantu, masalahnya, hasil yang dijanjikan, dan harganya", "Draf penawaran"],
    ["12.00 - 13.00", "Salat zuhur dan makan siang", "", ""],
    ["13.00 - 14.30", "Halaman jual dan konten pertama", "Mengisi templat halaman jual dan tiga ide konten", "Halaman jual sederhana"],
    ["15.00 - 16.00", "Uji tawar berpasangan", "Menawarkan jasanya 3 menit ke pasangan, lalu memperbaiki dari masukan", "Penawaran yang sudah diuji"],
    ["16.00 - 16.30", "Rencana 30 hari", "Menulis tiga langkah 30 hari, kuis akhir, survei, informasi program coaching", "Rencana 30 hari"],
  ], { firstBold: true, size: 15 }),
  p("Alat dan media: presentasi, buku kerja cetak, templat halaman jual, kartu tugas, pengatur waktu, ponsel peserta. Jeda salat asar pukul 14.30 - 15.00.", { before: 60, run: { size: 17 } }),
  h2("4.2 Siapa keluar apa"),
  siapaKeluar("Fase 1",
    "Mas Putra 1 hari acara dan sekitar 10 jam menyiapkan materi, siaran langsung, dan konten. Tim Modernpreneur mengirim undangan ke pelanggan",
    "Manajer proyek 0,4 orang-bulan, admin penjualan 0,5 orang-bulan, pengelola iklan, desainer, MC, 5 kru hari acara",
    F1L, F1J),
  h2("4.3 Anggaran Fase 1"),
  anggaran(FASE1, "Fase 1"),
  h2("4.4 Hasil Fase 1 menurut jumlah peserta"),
  table([2400, 1810, 1810, 1810, 1808], ["Peserta", `${BE.W_uang} (impas vendor)`, `${GATE.W_lanjut} (batas lanjut)`, "30 (dasar)", "40 (penuh)"], [
    ["Pendapatan bersih", ...[BE.W_uang, GATE.W_lanjut, 30, 40].map((n) => jt(rev("W", n)))],
    ["Biaya vendor", ...[1, 1, 1, 1].map(() => jt(F1L))],
    ["Sisa setelah biaya vendor", ...[BE.W_uang, GATE.W_lanjut, 30, 40].map((n) => jt(rev("W", n) - F1L))],
    ["Hasil setelah jasa tim dan fee", ...[BE.W_uang, GATE.W_lanjut, 30, 40].map((n) => jt(rev("W", n) - F1T))],
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p("Biaya platform tiket 3,5 persen sudah dipotong [14]. Harga rata-rata memakai perkiraan separuh pembeli mendapat harga kursi prioritas.", { before: 60, run: { size: 16, color: MUTED } }),
];

// ---------- Bab 5 Fase 2 ----------
const bab5 = [
  h1("5. Fase 2: Coaching Kelompok"),
  p(`Coaching ditawarkan di akhir workshop dan selama Ramadan, lalu berjalan setelah Idul Fitri: Sabtu 17 April, 8 Mei, dan 22 Mei 2027, masing-masing 09.00 - 15.00 WIB, ditambah pendampingan grup 6 minggu. Kapasitas 12 kursi. Harga opsi kami ${fmt(HARGA.C.normal)}, pendaftar awal ${fmt(HARGA.C.awal)}, dengan tanda jadi ${fmt(HARGA.C.tandaJadi)}. Harga akhir mengikuti program high-ticket Modernpreneur yang sudah berjalan: [ISI TIM: harga program high-ticket Modernpreneur].`),
  p("Setiap peserta datang dengan penawaran dari workshop dan pulang dengan klien atau pembeli pertama sebagai target. Pertemuan pertama membahas paket dan harga, pertemuan kedua cara menjual lewat percakapan, pertemuan ketiga meninjau hasil penjualan peserta."),
  h2("5.1 Siapa keluar apa"),
  siapaKeluar("Fase 2",
    "Mas Putra 3 hari pertemuan sebagai coach dan menjawab di grup pendampingan. Menawarkan coaching di workshop",
    "Manajer proyek 0,4 orang-bulan, admin penjualan, 2 kru setiap pertemuan, admin grup pendampingan 6 minggu",
    F2L, F2J),
  h2("5.2 Anggaran Fase 2"),
  anggaran(FASE2, "Fase 2"),
  h2("5.3 Hasil Fase 2 menurut jumlah peserta"),
  table([2400, 1810, 1810, 1810, 1808], ["Peserta", `${GATE.C_ubah}`, `${GATE.C_lanjut} (batas lanjut)`, "7 (dasar)", "10 (optimis)"], [
    ["Pendapatan bersih", ...[GATE.C_ubah, GATE.C_lanjut, 7, 10].map((n) => jt(rev("C", n)))],
    ["Hasil setelah semua biaya", ...[GATE.C_ubah, GATE.C_lanjut, 7, 10].map((n) => jt(rev("C", n) - F2T))],
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p("Kepekaan harga: setiap tambahan satu peserta coaching menambah sekitar " + jt(bersih1("C")) + " pendapatan bersih. Bila harga coaching Rp 15 juta, setiap peserta menambah sekitar " + jt(15000000 * 0.9 * (1 - PLATFORM)) + ".", { before: 80 }),
];

// ---------- Bab 6 Rekap ----------
const bab6 = [
  h1("6. Rekap: Siapa Keluar Apa, Siapa Dapat Apa"),
  h2("6.1 Aturan uang"),
  ...numList([
    "Semua uang tiket dan tanda jadi masuk ke rekening atau akun penjualan milik Modernpreneur.",
    "Modernpreneur membayar anggaran Fase 1 dan Fase 2 setelah fase itu lolos titik keputusan. Termin: 50 persen saat fase dimulai, 50 persen setelah acara.",
    `Bila seluruh program menghasilkan laba setelah semua biaya, ${Math.round(BAGI_HASIL * 100)} persen laba itu menjadi bagian Sanggabiz. Bagian ini mengganti waktu tim Fase 0 yang tidak ditagih dan membuat kedua pihak sama-sama terdorong mengisi kursi.`,
    "Fase 0 tidak ditagih. Bila berhenti di Fase 0, Modernpreneur hanya kehilangan dana uji iklan, dan Sanggabiz kehilangan waktu timnya.",
  ]),
  h2("6.2 Orang yang terlibat"),
  table([2400, 3600, 3638], ["Fase", "Modernpreneur", "Sanggabiz"], [
    ["Fase 0", "Mas Putra sekitar 8 jam, tim sekitar 4 jam", "Sekitar 1 orang-bulan dari 5 peran"],
    ["Fase 1", "Mas Putra 1 hari acara dan sekitar 10 jam persiapan", "Sekitar 1,2 orang-bulan ditambah MC dan 5 kru hari acara"],
    ["Fase 2", "Mas Putra 3 hari pertemuan dan menjawab grup 6 minggu", "Sekitar 0,9 orang-bulan ditambah 2 kru setiap pertemuan"],
  ], { firstBold: true }),
  h2("6.3 Hasil tiap pihak"),
  table([2400, 1810, 1810, 1810, 1808], ["", "Berhenti di Fase 0", "Batas bawah", "Dasar", "Optimis"], [
    ["Peserta workshop / coaching", "0 / 0", `${SBB.nW} / ${SBB.nC}`, `${S.nW} / ${S.nC}`, `${SO.nW} / ${SO.nC}`],
    ["Pendapatan bersih Modernpreneur", jt(0), jt(SBB.pendapatan), jt(S.pendapatan), jt(SO.pendapatan)],
    ["Uang dibayar Modernpreneur", jt(F0L), jt(F0L + F1T), jt(F0L + F1T + F2T), jt(F0L + F1T + F2T)],
    ["Laba program", jt(SB0.mp), jt(SBB.labaProgram), jt(S.labaProgram), jt(SO.labaProgram)],
    [{ text: "Hasil Modernpreneur", bold: true }, { text: jt(SB0.mp), bold: true }, { text: jt(SBB.mp), bold: true }, { text: jt(S.mp), bold: true }, { text: jt(SO.mp), bold: true }],
    [{ text: "Hasil Sanggabiz terhadap tarif penuh", bold: true }, { text: jt(SB0.sb), bold: true }, { text: jt(SBB.sb), bold: true }, { text: jt(S.sb), bold: true }, { text: jt(SO.sb), bold: true }],
  ], { firstBold: true, size: 15, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p("Batas bawah berarti workshop jalan dengan jumlah minimum dan coaching tidak terisi. Hasil Sanggabiz terhadap tarif penuh adalah fee dan bagi hasil dikurangi waktu tim Fase 0 yang tidak ditagih.", { before: 60, run: { size: 16, color: MUTED } }),
  p("Pajak: [ISI TIM: tulis \"sudah termasuk pajak\" atau tambah baris PPN sesuai status PKP Sanggabiz].", { before: 60, run: { size: 17 } }),
];

// ---------- Bab 7 Pemasaran dan opsi ----------
const bab7 = [
  h1("7. Pemasaran dan Opsi Program"),
  h2("7.1 Urutan kanal"),
  table([2600, 4400, 2638], ["Kanal", "Yang dilakukan", "Siapa"], [
    ["Pelanggan lama", "Undangan pertama dan kursi prioritas lewat WhatsApp dan email", "Modernpreneur mengirim, Sanggabiz menyiapkan pesan"],
    ["Instagram @masputra.ip", "Unggahan dan siaran langsung pada 18.00 - 21.00 WIB", "Mas Putra tampil, Sanggabiz menyiapkan desain dan jadwal"],
    ["Kolaborasi kreator", "Satu konten bersama per fase, karena kolaborasi terbukti menjangkau orang baru", "Modernpreneur memilih kreator"],
    ["Komunitas dan masjid kantor", "Undangan dan potongan kelompok untuk 10 komunitas di Jakarta", "Sanggabiz"],
    ["Iklan Meta", "Menjangkau ulang orang yang pernah berinteraksi dengan akun Mas Putra di Jabodetabek", "Sanggabiz"],
  ], { firstBold: true }),
  p(`Biaya iklan Meta di Indonesia sekitar Rp 27 ribu per 1.000 tayangan dan Rp 1.700 per klik [15]. Dana uji ${fmt(F0L)} setara sekitar 36 ribu tayangan atau 580 klik. Hampir separuh pendaftaran acara biasanya terjadi di minggu terakhir [16], sehingga tenggat kursi prioritas dibuat jelas.`, { before: 80 }),
  h2("7.2 Opsi tema"),
  p("Tema belum diuji ke audiens. Survei Fase 0 memilih satu dari opsi ini.", { after: 80 }),
  table([600, 3600, 5438], ["No", "Tema", "Yang dibawa pulang peserta"], [
    ["1", "Peta keahlian: dari pengalaman kerja ke penawaran berbayar", "Daftar keahlian yang bisa dijual dan satu draf penawaran"],
    ["2", "Personal branding profesional Muslim", "Profil dan rencana konten 30 hari"],
    ["3", "Produk digital pertama dari keahlian", "Rancangan satu produk digital, harga, dan halaman jual"],
    ["4", "Menjual jasa konsultasi dan coaching bernilai tinggi", "Paket layanan, harga, dan alur percakapan jual"],
    ["5", "Kerja Berkah: produktivitas dan karier karyawan Muslim", "Rencana kerja mingguan dan target karier"],
  ], { align: [AlignmentType.CENTER] }),
  h2("7.3 Opsi format untuk putaran berikutnya"),
  ...numList([
    "Kelas malam hari kerja pukul 19.00 - 21.00 WIB, sesuai jam aktif audiens, bila survei menunjukkan Sabtu sulit.",
    "Kelas untuk kantor lewat pengurus masjid kantor atau bagian SDM. [ISI TIM: daftar klien korporat Sanggabiz yang bisa didekati]",
    "Kota kedua, Bandung, setelah Jakarta mencapai skenario dasar.",
  ]),
];

// ---------- Bab 8 Tempat, jadwal, risiko ----------
function gantt() {
  const cols = ["Des", "Jan", "Feb", "Mar", "Apr", "Mei", "Jun"];
  const rows = [
    ["Fase 0: data, survei, pendaftaran minat, kursi prioritas, uji iklan", [0, 1]],
    ["Rapat keputusan 11 Januari 2027", [1]],
    ["Fase 1: penjualan dan workshop Sabtu 30 Januari 2027", [1]],
    ["Penjualan coaching (termasuk selama Ramadan)", [1, 2, 3]],
    ["Rapat keputusan coaching 3 April 2027", [4]],
    ["Fase 2: coaching 17 April, 8 Mei, 22 Mei 2027", [4, 5]],
    ["Pendampingan grup 6 minggu dan laporan program", [5, 6]],
  ];
  const wNo = 450, wAct = 5000, wC = Math.floor((W - wNo - wAct) / cols.length);
  const widths = [wNo, wAct, ...cols.map(() => wC)];
  const total = widths.reduce((a, b) => a + b, 0);
  const head = new TableRow({ tableHeader: true, children: ["No", "Kegiatan", ...cols].map((t, i) => cell(t, widths[i], { fill: LIGHT, bold: true, size: 14, align: i === 1 ? AlignmentType.LEFT : AlignmentType.CENTER })) });
  const body = rows.map(([name, on], ri) => new TableRow({ cantSplit: true, children: [
    cell(String(ri + 1), wNo, { align: AlignmentType.CENTER, size: 15 }),
    cell(name, wAct, { size: 15 }),
    ...cols.map((_, ci) => on.includes(ci) ? cell("V", wC, { fill: NAVY, color: "FFFFFF", bold: true, align: AlignmentType.CENTER, size: 15 }) : cell("", wC)),
  ] }));
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}
const bab8 = [
  h1("8. Tempat, Jadwal, dan Risiko"),
  h2("8.1 Tempat"),
  table([2600, 7038], ["Hal", "Keterangan"], [
    ["Nama dan alamat", "Sofyan Hotel Tebet, Jl. Dr. Soepomo SH No. 23, Tebet, Jakarta Selatan"],
    ["Ruang", "[ISI TIM: nama ruang, ukuran, kapasitas susunan kelas dan meja bundar]"],
    ["Paket", "Sehari penuh 8 jam dengan 2 rehat kopi dan 1 makan, Rp 350.000 per orang. Setengah hari Rp 250.000 per orang [17]"],
    ["Cara memesan", "Tanggal ditahan tanpa uang muka selama Fase 0. Uang muka baru dibayar setelah rapat 11 Januari. [ISI TIM: penawaran tertulis, syarat uang muka, dan batas pembatalan]"],
    ["Ruang salat dan akses", "[ISI TIM: musala, akses kursi roda, jarak dari stasiun KRL terdekat]"],
  ], { firstBold: true }),
  h2("8.2 Jadwal"),
  p("Jadwal menghindari Ramadan 1448 H yang diperkirakan mulai 8 Februari 2027, libur Idul Fitri sekitar 10 - 12 Maret, dan Idul Adha sekitar 17 Mei 2027 [18]. Tanggal resmi menunggu sidang isbat. Fase 0 berlangsung saat libur akhir tahun, sehingga pengingat ke pelanggan dikirim dua kali."),
  gantt(),
  h2("8.3 Risiko"),
  table([3000, 6638], ["Risiko", "Cara menangani"], [
    ["Pendaftar tidak mencapai angka keputusan", "Program berhenti atau diubah caranya di rapat 11 Januari. Kerugian terbatas pada dana uji iklan dan waktu tim Fase 0"],
    ["Hotel menahan tanggal dengan syarat uang muka", "Pilih tempat yang memberi tahan tanggal tanpa uang muka. Tempat cadangan sudah disiapkan"],
    ["Tanda jadi harus dikembalikan", "Uang tanda jadi tidak dipakai sampai rapat keputusan. Biaya platform 3,5 persen ditanggung Modernpreneur"],
    ["Peserta berbayar tidak hadir", "Pengingat H-3 dan H-1. Acara dengan 10 - 49 peserta punya median ketidakhadiran sekitar 32 persen, dan acara berbayar lebih rendah daripada acara gratis [19]"],
    ["Coaching tidak terisi", "Rapat 3 April menentukan. Bila di bawah batas, coaching dibatalkan sebelum tempat dibayar"],
    ["Data pelanggan bocor", "Perjanjian kerahasiaan, akses terbatas, data disamarkan, dihapus setelah kerja sama selesai"],
  ], { firstBold: true }),
];

// ---------- Bab 9 Langkah ----------
const bab9 = [
  h1("9. Langkah Berikutnya"),
  table([600, 5400, 2000, 1638], ["No", "Langkah", "Siapa", "Target"], [
    ["1", "Rapat pembahasan proposal dan angka keputusan", "Kedua pihak", "Pekan 1 Desember 2026"],
    ["2", "Perjanjian kerahasiaan dan surat kesepakatan Fase 0", "Kedua pihak", "4 Desember 2026"],
    ["3", "Serah data pelanggan dan audiens", "Modernpreneur", "7 Desember 2026"],
    ["4", "Survei dan halaman pendaftaran siap", "Sanggabiz", "11 Desember 2026"],
    ["5", "Pendaftaran minat dan kursi prioritas dibuka", "Kedua pihak", "14 Desember 2026"],
    ["6", "Rapat keputusan", "Kedua pihak", "11 Januari 2027"],
  ], { align: [AlignmentType.CENTER] }),
  spacer(200),
  p("Kontak Sanggabiz: [ISI TIM: nama penanggung jawab, jabatan, nomor WhatsApp]. WhatsApp kantor 0877-7413-4288, partnership@sanggabiz.com, www.sanggabiz.com."),
];

// ---------- Rujukan ----------
const rujukan = [
  "Minutes of Meetings Sanggabiz dan Modernpreneur, Jumat 27 November 2026, Google Meet.",
  "Laporan Data Followers @masputra.ip, data Instagram ditarik 27 November 2026.",
  "ANTARA, Survei catat penduduk Jakarta didominasi generasi milenial (SUPAS 2025). https://www.antaranews.com/berita/5555849/survei-catat-penduduk-jakarta-didominasi-generasi-milenial",
  "BPS Provinsi DKI Jakarta, Jumlah penduduk menurut kelompok umur 2025. https://jakarta.bps.go.id/en/statistics-table/2/MTExIzI=/jumlah-penduduk-provinsi-dki-jakarta-menurut-kelompok-umur-dan-jenis-kelamin.html",
  "DataIndonesia.id, Jumlah penduduk Jakarta menurut agama Semester I 2025. https://dataindonesia.id/varia/detail/jumlah-penduduk-jakarta-menurut-agama-pada-semester-i2025-islam-terbanyak",
  "GoodStats, Upah buruh tertinggi per Agustus 2025. https://data.goodstats.id/statistic/jakarta-jadi-provinsi-dengan-upah-buruh-tertinggi-per-agustus-2025-npvsb",
  "BPS Provinsi DKI Jakarta, Keadaan Ketenagakerjaan Agustus 2025. https://jakarta.bps.go.id/en/pressrelease/2025/11/05/1243/keadaan-ketenagakerjaan-provinsi-dki-jakarta-agustus-2025.html",
  "Halaman harga: https://sekolahseller.com/mc-jakpus, https://www.whatsnewindonesia.com/jakarta/event/business-social-and-workshop/konek-2025, https://www.idntimes.com/business/economy/harga-tiket-indonesia-summit-2026-dan-cara-belinya-q9t01-00-g9v5v-vwpgzm, https://caritiket.id/event/hijrahfest-ramadan-2026, https://remoteskills.academy/program/alumni-offline-workshop/, https://ncacenter.net/pelatihan/nlp-coaching-workshop-jakarta-2025-12-3025/, https://www.certrova.co.id/pelatihan/pelatihan-trainerpreneur-3-days-workshop-trainerpreneur-teknik-menjadi-trainer-motivator/, https://sitra.its.ac.id/dashboard/detail/25B4F6A7-033B-46CB-BBED-EF091FA85996, https://www.berkarya-training.com/training-personal-branding/, https://www.program-nextlevel.com/trainfortrainer, https://smartbusinesscoach.co.id/60-hours-professional-business-coach-mentoring-program/, https://privatedigitalmarketing.id/private-workshop-jakarta/",
  "TDA, Profil https://tangandiatas.com/profil-tda/ dan Portal Kaltim, Kopdar TDA Balikpapan, 15 Januari 2022 https://www.portalkaltim.com/2022/01/15/pererat-tali-persaudaraan-tda-balikpapan-gelar-kopdar-awal-tahun-2022/",
  "YukNgaji https://yukngaji.id/regionals/ dan Jurnal UNM https://ojs.unm.ac.id/JSB/article/download/25962/13142",
  "Repository UIN Jakarta tentang Hijrahfest 2018 https://repository.uinjkt.ac.id/dspace/handle/123456789/58541 dan https://caritiket.id/event/link-up-jakarta-by-hijrahfest",
  "Satu Persen https://satupersen.net/page/community dan Barometer Bali, DBS RISE 2025 KPMI Jakarta https://barometerbali.com/2025/03/13/dbs-rise-2025-komunitas-pengusaha-muslim-jakarta-meneguhkan-bisnis-berbasis-syariah/",
  "Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi. https://peraturan.bpk.go.id/Details/229798/uu-no-27-tahun-2022",
  "Loket, Pricing. https://www.loket.com/pricing",
  "Adsumo, Biaya Meta Ads Indonesia, Oktober 2026. https://adsumo.co/insights/biaya-meta-ads/cpm dan https://adsumo.co/insights/biaya-meta-ads/cpc",
  "Remo, mengutip Livestorm. https://remo.co/blog/event-industry-statistics",
  "Paket meeting Sofyan Hotel Tebet. https://amicalestay.com/packages-meeting-kecapi-ab-sofyan-hotel-tebet/",
  "Metro TV, Prediksi awal Ramadan dan Lebaran 2027 versi BRIN https://www.metrotvnews.com/read/KYVC0XgP-prediksi-awal-ramadan-dan-lebaran-2027-versi-brin dan Mamikos, Kalender Hijriyah 2027 Kemenag https://mamikos.com/info/?p=344108",
  "PheedLoop, Event Data Lab Report 5, 29 April 2026. https://pheedloop.com/blog/event-data-lab-report-5",
];
const lampiran = [
  h1("Rujukan"),
  ...rujukan.map((t, i) => new Paragraph({ spacing: { after: 70, line: 250 }, indent: { left: 420, hanging: 420 }, children: [new TextRun({ text: `[${i + 1}]\t${t}`, size: 15 })], tabStops: [{ type: TabStopType.LEFT, position: 420 }] })),
  p("Angka audiens dari data Instagram resmi. Angka pasar dan harga dari halaman publik yang dikumpulkan 30 November 2026. Harga vendor dikunci dengan penawaran tertulis sebelum kontrak. Perkiraan jumlah peserta dan konversi ditulis sebagai perkiraan dan diganti dengan angka nyata dari Fase 0.", { before: 140, run: { size: 16, color: MUTED } }),
];

// ---------- dokumen ----------
const footer = new Footer({
  children: [new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } },
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [
      new TextRun({ text: "Sanggabiz  |  Kelas Offline Modernpreneur di Jakarta, versi 3", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const isiSetelahRingkasan = [...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6, ...bab7, ...bab8, ...bab9, ...lampiran];
async function main() {
const vis = await V.renderAll(visSpecs, path.join(__dirname, "visual"));
const isi = [...buatRingkasan(vis), ...isiSetelahRingkasan];
const numRef = (ref) => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 340 } } } }] });
const doc = new Document({
  creator: "Sanggabiz", title: "Kelas Offline Modernpreneur di Jakarta",
  styles: {
    default: { document: { run: { font: FONT, size: 19, color: INK } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true, color: NAVY },
        paragraph: { spacing: { before: 0, after: 200 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: GOLD, space: 6 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 22, bold: true, color: NAVY }, paragraph: { spacing: { before: 240, after: 110 }, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 260 } } } }] },
    ...numRefs.map(numRef),
  ] },
  sections: [
    { properties: { page: { ...page, margin: { top: 700, bottom: 700, left: 1134, right: 1134 } } }, children: cover },
    { properties: { page }, footers: { default: footer }, children: isi },
  ],
});

const outDir = path.join(__dirname, "..", "proposal");
fs.mkdirSync(outDir, { recursive: true });
const out = path.join(outDir, "v3 Proposal Kerja Sama Kelas Offline Modernpreneur - Jakarta.docx");
const buf = await Packer.toBuffer(doc);
fs.writeFileSync(out, buf);
console.log("ditulis:", out);
}
main();
