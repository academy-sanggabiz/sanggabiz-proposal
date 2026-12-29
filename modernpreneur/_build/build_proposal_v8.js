// Membuat proposal docx Modernpreneur versi 8 (Mas Putra tidak keluar uang di depan: uji iklan ditalangi Sanggabiz, sisa iklan dari uang tiket, Zoom memakai akun yang sudah ada). Arsip: build_proposal_v1.js sampai build_proposal_v7.js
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
// ANGKA v7. Fase 0 satu kelas online sebagai patokan dan pintu pendaftaran tatap muka. Fase 1 dan 2 memakai hitungan v4.
// Harga mengikuti STANDAR-HARGA.md dan riset di 02-RISET-HARGA-JAKARTA.md dan 03-RISET-PASAR-OFFLINE.md
// =====================================================================
const FEE = 0.10;
const PLATFORM = 0.035; // Loket, tarif standar termasuk PPN
const BAGI_HASIL = 0.20; // bagian Sanggabiz dari laba Fase 1 dan 2 bila positif (usulan)
const BAGI_ONLINE = 0.50; // bagian Sanggabiz dari sisa pendapatan kelas online setelah biaya iklan (usulan)
const IKLAN_UJI = 500000, IKLAN_LANJUT = 1000000; // v8: uji ditalangi Sanggabiz, lanjutan dari uang tiket

// Baris: [tahap, uraian, volume, satuan, harga satuan, jenis, fungsi volume per peserta atau kode kelas]
// jenis "L" = uang keluar ke vendor, "J" = jasa tim Sanggabiz. Kode kelas Fase 0: P persiapan, 1 kelas 1, 2 kelas 2, B bersama
const FASE0 = [
  ["Persiapan", "Analisis data pelanggan dan followers, laporan segmen", 1, "paket", 3000000, "J"],
  ["Persiapan", "Survei minat dan wawancara 10 pelanggan", 1, "paket", 1500000, "J"],
  ["Persiapan", "Halaman penjualan kelas online dan formulir pendaftaran dengan tautan terpisah per jaringan", 1, "paket", 1000000, "J"],
  ["Kelas online", "Rancangan kelas dan lembar kerja digital", 1, "paket", 1500000, "J"],
  ["Kelas online", "Desain konten promosi: 5 desain, 2 video pendek dari bahan Mas Putra", 1, "paket", 1000000, "J"],
  ["Kelas online", "Dana iklan Meta tahap uji, 5 - 7 hari. Ditalangi Sanggabiz", 1, "paket", IKLAN_UJI, "L"],
  ["Kelas online", "Dana iklan Meta tahap lanjutan, hanya bila hasil uji memenuhi batas. Dibayar dari uang tiket yang sudah masuk", 1, "paket", IKLAN_LANJUT, "L"],
  ["Kelas online", "Moderator dan operator Zoom", 1, "sesi", 750000, "J"],
  ["Kelas online", "Rekaman dan penyuntingan untuk tayangan ulang", 1, "sesi", 500000, "J"],
  ["Pengadaan kelas tatap muka", "Halaman kursi prioritas dan pencatatan tanda jadi", 1, "paket", 500000, "J"],
  ["Pengadaan kelas tatap muka", "Laporan patokan dan bahan rapat keputusan 1 Februari", 1, "paket", 1000000, "J"],
  ["Bersama", "Admin penjualan dan layanan WhatsApp", 0.4, "orang-bulan", 6000000, "J"],
  ["Bersama", "Pengelolaan iklan dan laporan biaya per pembeli", 1, "kelas", 750000, "J"],
  ["Lintas tahap", "Manajer proyek (Desember 2026 sampai Januari 2027)", 0.4, "orang-bulan", 10000000, "J"],
];
const TIM_W = 8, TIM_C = 3, KAP_W = 40, KAP_C = 12;
const FASE1 = [
  ["Persiapan", "Rancangan workshop: alur, jadwal acara, halaman pendaftaran", 1, "paket", 2000000, "J"],
  ["Persiapan", "Penyusunan buku kerja peserta dari materi kelas online", 1, "paket", 3000000, "J"],
  ["Pemasaran dan penjualan", "Pengelolaan iklan dan laporan penjualan", 1, "bulan", 1500000, "J"],
  ["Pemasaran dan penjualan", "Dana iklan Meta, sasaran Jabodetabek", 1, "paket", 3000000, "L"],
  ["Pemasaran dan penjualan", "Desain konten promosi, memakai ulang bahan kelas online", 1, "paket", 1000000, "J"],
  ["Pemasaran dan penjualan", "Admin penjualan dan layanan peserta lewat WhatsApp", 0.25, "orang-bulan", 6000000, "J"],
  ["Pemasaran dan penjualan", "Kemitraan komunitas dan masjid kantor (10 mitra dihubungi)", 1, "paket", 1000000, "J"],
  ["Hari acara", `Paket meeting sehari penuh: ruang, 2 rehat kopi, 1 makan. Dihitung per peserta ditambah ${TIM_W} tim`, KAP_W + TIM_W, "orang", 350000, "L", (n) => n + TIM_W],
  ["Hari acara", "Buku kerja dan perlengkapan peserta, dihitung per peserta", KAP_W, "set", 75000, "L", (n) => n],
  ["Hari acara", "X-banner 60 x 160 cm", 2, "unit", 150000, "L"],
  ["Hari acara", "MC", 1, "acara", 750000, "J"],
  ["Hari acara", "Kru: registrasi, logistik, operator, pendamping peserta", 4, "orang-hari", 350000, "J"],
  ["Hari acara", "Dokumentasi foto, video sorotan, 5 reels", 1, "paket", 3000000, "L"],
  ["Hari acara", "Transport lokal tim dan kebutuhan hari acara", 1, "hari acara", 300000, "J"],
  ["Setelah acara", "Survei peserta, rekap data hadir dan sumber pendaftar", 1, "paket", 1000000, "J"],
  ["Lintas tahap", "Manajer proyek (Februari sampai April 2027)", 0.3, "orang-bulan", 10000000, "J"],
];
const FASE2 = [
  ["Persiapan", "Rancangan program coaching kelompok", 1, "paket", 2000000, "J"],
  ["Persiapan", "Penyusunan buku kerja coaching", 1, "paket", 3000000, "J"],
  ["Pemasaran dan penjualan", "Desain konten promosi coaching, memakai ulang templat workshop", 1, "paket", 1000000, "J"],
  ["Pemasaran dan penjualan", "Admin penjualan dan layanan peserta", 0.25, "orang-bulan", 6000000, "J"],
  ["Hari acara", `Paket meeting sehari penuh, 3 pertemuan. Dihitung per peserta ditambah ${TIM_C} tim`, (KAP_C + TIM_C) * 3, "orang-hari", 350000, "L", (n) => (n + TIM_C) * 3],
  ["Hari acara", "Buku kerja coaching, dihitung per peserta", KAP_C, "set", 75000, "L", (n) => n],
  ["Hari acara", "Kru (1 orang, 3 pertemuan)", 3, "orang-hari", 350000, "J"],
  ["Hari acara", "Dokumentasi foto pertemuan pertama", 1, "paket", 1500000, "L"],
  ["Hari acara", "Transport lokal tim dan kebutuhan hari acara", 3, "hari acara", 300000, "J"],
  ["Setelah acara", "Survei peserta dan rekap data", 1, "paket", 1000000, "J"],
  ["Setelah acara", "Admin grup pendampingan selama 6 minggu", 1, "paket", 1500000, "J"],
  ["Setelah acara", "Laporan program dan usulan putaran berikutnya", 1, "paket", 2500000, "J"],
  ["Lintas tahap", "Manajer proyek (April sampai Juni 2027)", 0.3, "orang-bulan", 10000000, "J"],
];
const sum = (rows, jenis) => rows.filter((r) => !jenis || r[5] === jenis).reduce((a, r) => a + r[2] * r[4], 0);
const biayaN = (rows, jenis, n) => rows.filter((r) => r[5] === jenis).reduce((a, r) => a + (typeof r[6] === "function" ? r[6](n) : r[2]) * r[4], 0);
// Fase 0: biaya bila hanya kelas 1 yang jalan (persiapan, kelas 1, separuh baris bersama)
const F0L = sum(FASE0, "L"), F0J = sum(FASE0, "J");
const F1L = sum(FASE1, "L"), F1J = sum(FASE1, "J"), F1D = F1L + F1J, F1T = F1D * (1 + FEE);
const F2L = sum(FASE2, "L"), F2J = sum(FASE2, "J"), F2D = F2L + F2J, F2T = F2D * (1 + FEE);
const L1 = (n) => biayaN(FASE1, "L", n), T1 = (n) => (L1(n) + F1J) * (1 + FEE);
const L2 = (n) => biayaN(FASE2, "L", n), T2 = (n) => (L2(n) + F2J) * (1 + FEE);

const HARGA = {
  K1: { nama: "Kelas online", normal: 149000, awal: 99000 },
  W: { nama: "Workshop sehari", normal: 1500000, awal: 1200000, tandaJadi: 250000 },
  C: { nama: "Coaching kelompok", normal: 10000000, awal: 8000000, tandaJadi: 1000000 },
};
const avg = (k) => (HARGA[k].normal + HARGA[k].awal) / 2; // asumsi separuh pembeli memakai harga awal
const bersih1 = (k) => avg(k) * (1 - PLATFORM);
const rev = (k, n) => n * bersih1(k);
const cari = (f, max) => { for (let n = 1; n <= max; n++) if (f(n)) return n; return 999; };
const BE = {
  K1_vendor: cari((n) => rev("K1", n) >= F0L, 1000),
  W_uang: cari((n) => rev("W", n) >= L1(n), 200), W_penuh: cari((n) => rev("W", n) >= T1(n), 200),
  C_uang: cari((n) => rev("C", n) >= L2(n), 50), C_penuh: cari((n) => rev("C", n) >= T2(n), 50),
};
const GATE = { K1_lanjut: 100, K1_ubah: 50, K1_jabo: 20, W_lanjut: 25, W_ubah: 15, C_lanjut: 5, C_ubah: 3 };
const TGL = { kelas: "Selasa 19 Januari 2027", rapat: "Senin 1 Februari 2027" };
const JAM = { F0: 14, F1: 18, F2: 24 };
const HONOR_STANDAR = 1000000;

function skenario(nama, nK1, nW, nC) {
  const pOnline = rev("K1", nK1);
  const sisaOnline = pOnline - F0L;
  // v8: bila uang tiket tidak menutup biaya iklan, selisihnya ditanggung Sanggabiz. Modernpreneur tidak pernah menombok di Fase 0
  const sbOnline = sisaOnline > 0 ? sisaOnline * BAGI_ONLINE : sisaOnline;
  const mpOnline = sisaOnline > 0 ? sisaOnline - sbOnline : 0;
  const h1 = nW ? rev("W", nW) - T1(nW) : 0;
  const h2 = nC ? rev("C", nC) - T2(nC) : 0;
  const labaOffline = h1 + h2;
  const bagi = labaOffline > 0 ? labaOffline * BAGI_HASIL : 0;
  const mp = mpOnline + labaOffline - bagi;
  const fee = (nW ? (L1(nW) + F1J) * FEE : 0) + (nC ? (L2(nC) + F2J) * FEE : 0);
  const sb = sbOnline - F0J + fee + bagi; // dibanding tarif jasa penuh
  const jam = JAM.F0 + (nW ? JAM.F1 : 0) + (nC ? JAM.F2 : 0);
  return { nama, nK1, nW, nC, pOnline, sisaOnline, sbOnline, mpOnline, h1, h2, labaOffline, bagi, mp, sb, jam, perJam: mp / jam,
    pendapatan: pOnline + rev("W", nW) + rev("C", nC) };
}
const SK = [
  skenario("Berhenti setelah kelas online", 40, 0, 0),
  skenario("Kelas online saja, tatap muka belum lolos", 120, 0, 0),
  skenario("Batas bawah tatap muka", 120, GATE.W_lanjut, 0),
  skenario("Dasar", 120, 30, 7),
  skenario("Optimis", 200, 40, 10),
];
const [S_K1, S_ON, S_BB, S, SO] = SK;
const ONK = skenario("Kelas online konservatif", 60, 0, 0);
const impasCoaching30 = cari((n) => skenario("", 120, 30, n).labaOffline >= 0, 12);

console.log(JSON.stringify({ F0L, F0J, F1L, F1J, F1T, F2L, F2J, F2T, BE, impasCoaching30,
  SK: SK.concat([ONK]).map((v) => Object.fromEntries(Object.entries(v).map(([a, b]) => [a, typeof b === "number" ? Math.round(b) : b]))) }, null, 1));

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
          new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: "Perjalanan Pelatihan Offline Modernpreneur di Jakarta", font: FONT, bold: true, size: 48, color: "FFFFFF" })] }),
          new Paragraph({ spacing: { after: 2000 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } }, children: [new TextRun({ text: "Program Modernpreneur dibawa ke kelas tatap muka bersama Sanggabiz. Perjalanan diawali satu kelas online sebagai patokan dan pintu pendaftaran kelas tatap muka, lalu workshop dan coaching di Jakarta", font: FONT, size: 24, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Disiapkan untuk Mas Putra, Founder Modernpreneur", font: FONT, size: 22, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Diajukan oleh Sanggabiz", font: FONT, bold: true, size: 22, color: "FFFFFF" })] }),
          new Paragraph({ children: [new TextRun({ text: "Versi 8, 8 Desember 2026", font: FONT, size: 22, color: "DCE6F2" })] }),
        ],
      })],
    })],
  }),
  spacer(300),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [3212, 3213, 3213],
    rows: [new TableRow({ children: [
      ["Tujuan", "Pelatihan tatap muka Modernpreneur di Jakarta, April - Juni 2027"],
      ["Langkah awal", "Satu kelas online sebagai patokan, 19 Januari 2027"],
      ["3 titik keputusan", "Lanjut, ubah cara, atau berhenti, berdasar angka pembeli"],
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

const rbJam = (v) => (v < 0 ? "minus " : "") + "Rp " + rp(Math.round(Math.abs(v) / 10000) * 10000);
const tanya = (judul, inti) => [h3(judul), p(inti, { after: 60, run: { bold: true, size: 18 } })];

// ---------- visual ----------
const V = require("./visual");
const aturanUang = `Uang tiket masuk ke rekening Modernpreneur. Kelas online: Mas Putra tidak keluar uang di depan. Sisa setelah biaya iklan dibagi 50:50, jasa tim tidak ditagih. Tatap muka: jasa tim dan fee ditagih setelah lolos titik keputusan, ${Math.round(BAGI_HASIL * 100)} persen laba untuk Sanggabiz. Tanda jadi dikembalikan bila kelas batal.`;
const PATOKAN = [
  "Jumlah pembeli dan asal kotanya",
  "Pembeli dari jaringan Sanggabiz",
  "Harga yang diterima pembeli",
  "Biaya iklan per pembeli",
  "Kehadiran dan nilai kepuasan",
  "Tanda jadi kursi tatap muka Jakarta",
];
const visSpecs = {
  "v0-keadaan-lapangan": V.keadaanLapangan([
    ["68.170", "followers, 95,75 persen di Indonesia", "Kelas online menjangkau semua kota"],
    ["11.073", "followers di Jabodetabek", "Dasar kelas tatap muka di Jakarta"],
    ["Rp 100 - 300 ribu", "kelas online dan webinar berbayar", "Satu Persen, workshop lewat Zoom"],
    ["Rp 0,6 - 4 juta", "workshop sehari di Jakarta", "Pendampingan premium Rp 15 - 17 juta"],
  ]),
  "v1-alur": V.alurSatuKelas({
    pita1: "LANGKAH AWAL (FASE 0)  Satu kelas online bersama Sanggabiz: patokan dan pintu pendaftaran tatap muka",
    pita2: "TUJUAN (FASE 1 DAN 2)  Pelatihan tatap muka Modernpreneur di Jakarta",
    k1: { judul: "Fase 0", sub: "Kelas online", tgl: "Selasa 19 Januari 2027, 2 jam", isi: `Lewat Zoom. ${fmt(HARGA.K1.awal)} - ${fmt(HARGA.K1.normal)}. Di akhir kelas dibuka kursi prioritas tatap muka Jakarta`, uang: "Mas Putra tidak keluar uang di depan. Sisa dibagi 50:50" },
    patokanJudul: "Dijadikan patokan tatap muka",
    patokan: PATOKAN,
    gB: { tgl: "1 Februari", ukur: "Tanda jadi kursi tatap muka, Jabodetabek", r: [`${GATE.W_lanjut} atau lebih`, `${GATE.W_ubah} - ${GATE.W_lanjut - 1}`, `di bawah ${GATE.W_ubah}`] },
    catatanKanan: "Bila tatap muka belum lolos, kelas online tetap bisa diulang dengan tema atau harga lain, lalu diuji lagi",
    w: { judul: "Fase 1", sub: "Workshop tatap muka", tgl: "Sabtu 17 April 2027", isi: "40 kursi di Jakarta. Peserta pulang membawa penawaran yang sudah diuji", uang: `Anggaran ${jt(T1(30))} bila 30 peserta` },
    gC: { tgl: "8 Mei", ukur: "Kursi coaching", r: [`${GATE.C_lanjut} atau lebih`, `${GATE.C_ubah} - ${GATE.C_lanjut - 1}`, `di bawah ${GATE.C_ubah}`] },
    c: { judul: "Fase 2", sub: "Coaching kelompok", tgl: "22 Mei, 5 Juni, 19 Juni 2027", isi: "12 kursi, 3 pertemuan dan pendampingan grup 6 minggu", uang: `Anggaran ${jt(T2(7))} bila 7 peserta` },
    aturan: aturanUang,
    sumber: "Angka keputusan dihitung dari titik impas di Bab 2.2. Tanggal Ramadan dan hari raya 2027 masih perkiraan",
  }),
  "v2-siapa-keluar-apa": V.siapaKeluar({
    cols: ["Fase 0  Kelas online", "Fase 1  Workshop", "Fase 2  Coaching"],
    sumber: "Rincian per baris di Bab 3.5, 4.3, dan 5.2. Fase 1 dan 2 hanya keluar bila titik keputusan sebelumnya lolos",
    mp: [
      { orang: `Mas Putra sekitar ${JAM.F0} jam: materi, mengajar 1 malam, konten`, uang: "Rp 0 di depan. Uang tiket masuk ke rekeningnya" },
      { orang: `Mas Putra sekitar ${JAM.F1} jam: 1 hari acara dan persiapan`, uang: `${jt(T1(30))} bila 30 peserta, dari uang tiket` },
      { orang: `Mas Putra sekitar ${JAM.F2} jam: 3 pertemuan dan grup`, uang: `${jt(T2(7))} bila 7 peserta, dari uang coaching` },
    ],
    sb: [
      { orang: "Sekitar 1,1 orang-bulan dari 6 peran", uang: `Menalangi uji iklan ${fmt(IKLAN_UJI)}. Jasa tim ${jt(F0J)} tidak ditagih` },
      { orang: "Sekitar 1 orang-bulan, MC, 4 kru hari acara", uang: `Menerima ${jt(T1(30))}, lalu membayar vendor ${jt(L1(30))}` },
      { orang: "Sekitar 0,8 orang-bulan, 1 kru tiap pertemuan", uang: `Menerima ${jt(T2(7))}, lalu membayar vendor ${jt(L2(7))}` },
    ],
  }),
  "v3-hasil-tiap-pihak": V.hasil({
    fmt: (v) => jt(v).replace("minus ", "-"),
    sumber: "Perkiraan hitungan Sanggabiz dari anggaran dan harga opsi di proposal ini, 8 Desember 2026. Rincian di Bab 6.3",
    rows: [
      { label: "Berhenti setelah kelas online", ket: `${S_K1.nK1} pembeli, tanda jadi di bawah batas`, mp: S_K1.mp, sb: S_K1.sb },
      { label: "Kelas online saja", ket: `${S_ON.nK1} pembeli, tatap muka belum lolos`, mp: S_ON.mp, sb: S_ON.sb },
      { label: "Batas bawah tatap muka", ket: `Workshop ${S_BB.nW} orang, coaching batal`, mp: S_BB.mp, sb: S_BB.sb },
      { label: "Skenario dasar", ket: `Online ${S.nK1}, workshop ${S.nW}, coaching ${S.nC}`, mp: S.mp, sb: S.sb },
      { label: "Skenario optimis", ket: `Online ${SO.nK1}, workshop ${SO.nW}, coaching ${SO.nC}`, mp: SO.mp, sb: SO.sb },
    ],
  }),
  "v4-titik-impas": V.titikImpasN([
    { judul: "Kelas online", max: 250, step: 50, unit: "orang", marks: [
      { n: BE.K1_vendor, lab: "menutup biaya iklan", c: "#B7791F" },
      { n: GATE.K1_lanjut, lab: "patokan lanjut", c: "#1F7A4D" },
      { n: 120, lab: "skenario dasar", c: NAVY_HEX },
    ] },
    { judul: "Workshop tatap muka", max: 50, step: 10, cap: KAP_W, unit: "orang", marks: [
      { n: BE.W_uang, lab: "impas vendor", c: "#B7791F" },
      { n: GATE.W_lanjut, lab: "batas lanjut", c: "#1F7A4D" },
      { n: 30, lab: "skenario dasar", c: NAVY_HEX },
      { n: BE.W_penuh, lab: "impas penuh", c: "#B42318" },
    ] },
    { judul: "Coaching kelompok", max: 14, step: 2, cap: KAP_C, unit: "orang", marks: [
      { n: BE.C_uang, lab: "impas vendor", c: "#B7791F" },
      { n: BE.C_penuh, lab: "impas penuh", c: "#B42318" },
      { n: GATE.C_lanjut, lab: "batas lanjut", c: "#1F7A4D" },
      { n: 7, lab: "skenario dasar", c: NAVY_HEX },
    ] },
  ], "Impas vendor: uang tiket menutup biaya ke pihak lain. Impas penuh: termasuk jasa tim dan fee. Hitungan Bab 3.7, 4.4, dan 5.3"),
};
function visImg(vis, name) {
  const v = vis[name], w = 640, h = Math.round(640 * v.h / v.w);
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new ImageRun({
    type: "svg", data: fs.readFileSync(v.svg), transformation: { width: w, height: h },
    fallback: { type: "png", data: fs.readFileSync(v.png) },
  })] });
}

// ---------- Ringkasan ----------
function buatRingkasan(vis) {
  return [
    h1("Ringkasan untuk Pimpinan", false),
    // Paragraf pembuka mengikuti suntingan tim pada v6 (4 Desember 2026), disesuaikan dari dua kelas online menjadi satu
    p(`Proposal ini adalah perjalanan membawa program Modernpreneur ke pelatihan tatap muka di Jakarta. Program online Modernpreneur sudah berjalan lebih dari enam tahun. Karena itu perjalanan diawali uji kecocokan lewat satu kelas online, sebelum tempat disewa. Uji ini menjawab tiga hal: apakah cara kerja bersama Sanggabiz cocok untuk audiens Modernpreneur, apakah programnya menarik audiens Sanggabiz dan Modernpreneur, dan berapa pembeli di Jabodetabek yang siap ikut kelas tatap muka. Bagi Modernpreneur, uji kecocokan ini membiayai dirinya sendiri (program bersama Sanggabiz) mulai ${BE.K1_vendor} pembeli kelas online.`),
    ...tanya("Keadaan lapangan", "Audiens tersebar di seluruh Indonesia, dengan kelompok terbesar di Jabodetabek. Harga kelas online dan workshop di pasar sudah berjenjang."),
    visImg(vis, "v0-keadaan-lapangan"),
    ...tanya("Kita melakukan apa", "Tujuannya workshop dan coaching tatap muka di Jakarta. Langkah awalnya satu kelas online. Hasilnya dijadikan patokan, dan kursi tatap muka dijual di akhir kelas itu. Setiap langkah baru jalan bila angka di titik keputusan sebelumnya terpenuhi."),
    visImg(vis, "v1-alur"),
    ...tanya("Keluar berapa, oleh siapa", `Di Fase 0 Mas Putra tidak keluar uang di depan. Yang Mas Putra berikan adalah waktu, materi, dan akses ke audiens. Sanggabiz menalangi uji iklan ${fmt(IKLAN_UJI)}, sisa iklan dibayar dari uang tiket yang sudah masuk, dan Zoom memakai akun yang sudah ada.`),
    visImg(vis, "v2-siapa-keluar-apa"),
    ...tanya("Dapat berapa", `Kelas online saja menghasilkan ${jt(S_ON.mp)} bagi Modernpreneur pada skenario dasar. Bila tatap muka juga jalan, hasilnya ${jt(S.mp)}, setara ${rbJam(S.perJam)} per jam waktu Mas Putra.`),
    visImg(vis, "v3-hasil-tiap-pihak"),
    ...tanya("Titik impas", `Kelas online menutup biaya iklannya mulai ${BE.K1_vendor} pembeli. Workshop impas penuh mulai ${BE.W_penuh} peserta, coaching mulai ${BE.C_penuh} peserta.`),
    visImg(vis, "v4-titik-impas"),
    h3("Keputusan yang kami minta"),
    ...numList([
      "Persetujuan perjalanan tiga fase, dengan Fase 0 satu kelas online tanpa uang di depan dari Mas Putra dan bagi hasil 50:50 atas sisa pendapatannya.",
      "Data pelanggan dan audiens sesuai daftar di Bab 3.8, dengan perjanjian kerahasiaan.",
      "Persetujuan angka keputusan di Bab 2.2 sebelum penjualan kelas online dibuka.",
    ]),
  ];
}

// ---------- Bab 1 Keadaan lapangan ----------
const bab1 = [
  h1("1. Keadaan Lapangan"),
  h2("1.1 Audiens Modernpreneur"),
  p("Data Instagram @masputra.ip per 27 November 2026 mencatat 68.170 followers, dengan 67.796 akun terbaca usianya [2]. 95,75 persen tinggal di Indonesia, dan tiga dari empat berusia 25 - 44 tahun, usia karyawan dan profesional yang menjadi sasaran program."),
  img("grafik-usia-followers.png", 540, 250),
  caption("Gambar 1. Usia followers @masputra.ip"),
  img("grafik-wilayah-followers.png", 540, 240),
  caption("Gambar 2. Followers per wilayah"),
  p("Puncak aktivitas setiap hari pukul 18.00 - 21.00 WIB, sehingga kelas online dijadwalkan pukul 19.30 - 21.30 WIB. Konten kolaborasi dengan kreator lain pada 13 November 2026 ditonton 135.855 kali. Instagram tidak mencatat profesi, sehingga segmen karyawan, profesional, dan pemilik usaha masih berupa dugaan dari perilaku konten."),
  h2("1.2 Kenapa perjalanan diawali kelas online"),
  ...numList([
    "Program online Modernpreneur sudah terbukti laku. Yang belum teruji adalah menjalankannya bersama Sanggabiz: cara promosi, pembagian kerja, dan apakah program ini juga menarik audiens Sanggabiz. Satu kelas online menguji hal itu dengan biaya terbatas sebelum tempat disewa.",
    "Kelas online menjangkau seluruh followers, bukan hanya 16 persen yang tinggal di Jabodetabek, ditambah jaringan dan alumni Sanggabiz. Data pembeli per kota menunjukkan berapa yang benar-benar siap ikut tatap muka di Jakarta.",
    "Untuk tatap muka, Jabodetabek tetap pilihan pertama: 11.073 followers, empat kali Bandung di urutan berikutnya [2]. Penduduk DKI 10,72 juta jiwa, sekitar 3,3 juta berusia 25 - 44 tahun, sekitar 84 persen Muslim, rata-rata upah buruh Rp 5,9 juta per bulan [3] [4] [5] [6].",
    "Pembeli kelas online menjadi calon peserta pertama kelas tatap muka. Mereka sudah mengenal materi dan cara mengajar Mas Putra.",
  ]),
  h2("1.3 Harga kelas serupa"),
  table([2300, 3500, 1900, 1938], ["Jenis", "Contoh", "Harga", "Pembanding untuk"], [
    ["Kelas online dan webinar", "Satu Persen (webinar dan kelas online), workshop iklan lewat Zoom", "Rp 100 ribu - 297 ribu", "Kelas online"],
    ["Seminar tatap muka", "Sekolah Seller Jakarta Pusat, KONEK 2025, Indonesia Summit 2026, Hijrahfest Ramadan", "Rp 97 ribu - 350 ribu", "Tidak dipakai"],
    ["Workshop sehari", "Remote Skills Academy offline workshop (satu contoh, halaman belum terkonfirmasi)", "Rp 599 ribu - 999 ribu", "Workshop"],
    ["Personal branding 8 jam", "SITRA ITS Personal Branding Accelerator, offline", "Rp 4 juta", "Workshop"],
    ["Kelas untuk menjadi coach atau trainer", "NCA NLP Coaching Workshop, Certrova Trainerpreneur, 2 - 3 hari bersertifikat", "Rp 2,5 juta - 5,5 juta", "Bukan pembanding. Produknya berbeda"],
    ["Program pendampingan premium", "Program NextLevel, Smart Business Coach, private workshop iklan", "Rp 15 juta - 17 juta", "Coaching"],
  ], { firstBold: true }),
  p("Sumber di rujukan [8] dan [20]. Survei Jakpat Februari 2025 mencatat rata-rata biaya per kursus pengembangan diri Rp 201 ribu sampai Rp 399 ribu, dan biaya menjadi alasan utama 35 persen responden belum ikut kursus [21].", { before: 60, run: { size: 16, color: MUTED } }),
  p(`Posisi harga kita. Kelas online ${fmt(HARGA.K1.awal)} - ${fmt(HARGA.K1.normal)} sengaja di bawah harga rata-rata kursus supaya keputusan membeli ringan dan jumlah pembeli cukup untuk dijadikan patokan. Workshop ${fmt(HARGA.W.awal)} - ${fmt(HARGA.W.normal)} berada di antara workshop sehari biasa dan kelas personal branding 8 jam. Coaching ${fmt(HARGA.C.awal)} - ${fmt(HARGA.C.normal)} dibandingkan dengan program pendampingan dan berada di bawahnya. Penerimaan harga kelas online dan tanda jadi tatap muka diuji di Fase 0.`, { before: 80 }),
  h2("1.4 Cara pemain lain memulai"),
  table([2300, 7338], ["Pemain", "Yang mereka lakukan"], [
    ["Komunitas TDA", "Tumbuh lewat pertemuan rutin per kota. Pertemuan di Balikpapan dihadiri sekitar 30 orang [9]"],
    ["YukNgaji", "Kajian perdana di Makassar dihadiri 26 orang. Kini 33 regional [10]"],
    ["Hijrahfest", "Tiket Rp 80 - 85 ribu habis seminggu sebelum acara pertama 2018. Kini punya edisi Ramadan dan format ringkas [11]"],
    ["Satu Persen", "Menjual webinar dan kelas online, lalu membuat acara tatap muka bersama komunitas lain dengan dukungan sponsor [12] [20]"],
  ], { firstBold: true }),
  p("Polanya sama: mulai terbatas, harga berjenjang, dan acara tatap muka dibangun di atas audiens yang sudah membeli. Pola ini kami pakai di proposal ini.", { before: 80 }),
];

// ---------- Bab 2 Cara kerja ----------
const bab2 = [
  h1("2. Cara Kerja: Perjalanan Menuju Kelas Tatap Muka"),
  h2("2.1 Alur"),
  table([1700, 3000, 2600, 2338], ["Langkah", "Yang terjadi", "Uang yang keluar", "Titik keputusan"], [
    ["Fase 0, kelas online\n7 Des - 19 Jan", "Persiapan data dan survei, penjualan, kelas online 2 jam lewat Zoom. Kursi prioritas tatap muka dibuka di akhir kelas", `Mas Putra Rp 0 di depan. Iklan ${fmt(F0L)}: uji ${fmt(IKLAN_UJI)} ditalangi Sanggabiz, sisanya dari uang tiket. Jasa tim tidak ditagih`, TGL.rapat],
    ["Fase 1, workshop\nFeb - 17 Apr", "Penjualan sisa kursi selama Ramadan dan Syawal, workshop sehari Sabtu 17 April 2027", `${fmt(T1(30))} bila 30 peserta, dibayar dari uang tiket`, "Cek penjualan Sabtu 3 April 2027 (H-14)"],
    ["Fase 2, coaching\nApr - Jun", "Penjualan coaching di workshop, 3 pertemuan dan pendampingan grup 6 minggu", `${fmt(T2(7))} bila 7 peserta, dibayar dari uang coaching`, "Sabtu 8 Mei 2027"],
  ], { firstBold: true }),
  h2("2.2 Angka keputusan"),
  p(`Keputusan utama Fase 0 adalah jumlah tanda jadi kursi tatap muka dari Jabodetabek, karena itulah bukti nyata bahwa kelas tatap muka akan terisi. Workshop menutup biaya vendornya mulai ${BE.W_uang} peserta dan biaya penuhnya mulai ${BE.W_penuh} peserta. Batas lanjut ${GATE.W_lanjut} tanda jadi berada di antara kedua titik impas itu. Angka lain dari kelas online dipakai sebagai patokan (Bab 3.3). Coaching menutup biaya penuhnya mulai ${BE.C_penuh} peserta.`),
  table([3300, 2113, 2113, 2112], ["Ukuran", "Lanjut", "Ubah cara", "Berhenti"], [
    [{ text: "1 Februari: tanda jadi kursi tatap muka dari Jabodetabek", bold: true }, `${GATE.W_lanjut} atau lebih`, `${GATE.W_ubah} - ${GATE.W_lanjut - 1}`, `Di bawah ${GATE.W_ubah}`],
    ["1 Februari: pembeli kelas online", `${GATE.K1_lanjut} atau lebih`, `${GATE.K1_ubah} - ${GATE.K1_lanjut - 1}`, `Di bawah ${GATE.K1_ubah}`],
    ["1 Februari: pembeli kelas online yang tinggal di Jabodetabek", `${GATE.K1_jabo} atau lebih`, `10 - ${GATE.K1_jabo - 1}`, "Di bawah 10"],
    ["1 Februari: pembeli dari jaringan Sanggabiz (tautan pendaftaran terpisah)", "20 atau lebih", "Di bawah 20: promosi lewat jaringan Sanggabiz ditinjau", "Tidak menghentikan program"],
    ["1 Februari: nilai kepuasan kelas online (skala 1 - 5)", "4,5 atau lebih", "4,0 - 4,4", "Di bawah 4,0"],
    [{ text: "3 April (H-14): kursi workshop lunas", bold: true }, `${GATE.W_lanjut} atau lebih`, `${GATE.W_ubah} - ${GATE.W_lanjut - 1}: ruang dan pesanan makan disesuaikan`, `Di bawah ${GATE.W_ubah}: tunda, tanda jadi bisa diminta kembali`],
    [{ text: "8 Mei: kursi coaching lunas atau bertanda jadi", bold: true }, `${GATE.C_lanjut} atau lebih`, `${GATE.C_ubah} - ${GATE.C_lanjut - 1}: pindah ke ruang yang lebih hemat`, `Di bawah ${GATE.C_ubah}: batal, uang dikembalikan`],
  ], { size: 16, align: [AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.CENTER] }),
  p(`Ukuran yang dicetak tebal menentukan keputusan. Ukuran lain membantu memilih cara bila hasilnya di kolom "ubah cara". Angka ${GATE.K1_lanjut} pembeli setara 0,15 persen followers. Perkiraan vendor acara menyebut 1 - 3 persen followers organik membeli tiket [25], sehingga batas ini kami anggap hati-hati.`, { before: 80 }),
  h2("2.3 Yang dimaksud ubah cara"),
  ...numList([
    "Tanda jadi tatap muka 15 - 24: workshop tetap jalan dengan ruang yang lebih terbatas, atau dibuat setengah hari.",
    "Tanda jadi di bawah 15: tatap muka ditunda. Kelas online diulang dengan tema atau harga lain, lalu patokannya diukur lagi.",
    "Pembeli kelas online di bawah 100: tema, harga, atau jam kelas ditinjau dari jawaban survei sebelum kelas online berikutnya.",
    "Menggandeng komunitas atau sponsor untuk menanggung konsumsi tatap muka.",
  ]),
];

// ---------- Bab 3 Fase 0 ----------
function anggaran(rows, judul, o = {}) {
  const widths = [500, 4338, 800, 1300, 1300, 1400];
  const out = [];
  let tahap = null, no = 0;
  for (const r of rows) {
    if (r[0] !== tahap) { tahap = r[0]; out.push({ group: tahap }); }
    no += 1;
    out.push([String(no), r[1], String(r[2]).replace(".", ","), r[3], rp(r[4]), rp(r[2] * r[4])]);
  }
  const D = rows.reduce((a, r) => a + r[2] * r[4], 0);
  if (o.fase0) {
    out.push({ total: `Dana iklan: ${rp(IKLAN_UJI)} ditalangi Sanggabiz, ${rp(IKLAN_LANJUT)} dari uang tiket`, value: rp(sum(rows, "L")) });
    out.push({ total: "Jasa tim Sanggabiz, tidak ditagih (diganti bagi hasil)", value: rp(sum(rows, "J")) });
  } else {
    out.push({ total: "Jumlah", value: rp(D) });
    out.push({ total: "Fee 10 persen", value: rp(D * FEE) });
    out.push({ total: `Total ${judul}`, value: rp(D * (1 + FEE)), fill: "DCE6F2" });
  }
  return table(widths, ["No", "Uraian", "Vol", "Satuan", "Harga satuan", "Jumlah (Rp)"], out,
    { size: 15, align: [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] });
}
function siapaKeluar(orangMp, orangSb, uangMp, uangSb) {
  return table([2400, 3600, 3638], ["", "Modernpreneur", "Sanggabiz"], [["Orang", orangMp, orangSb], ["Uang", uangMp, uangSb]], { firstBold: true });
}
const bab3 = [
  h1("3. Fase 0: Satu Kelas Online sebagai Patokan dan Pintu Pendaftaran"),
  p("Program online Modernpreneur sudah berjalan, jadi Fase 0 tidak menguji apakah orang mau membeli kelas Mas Putra. Satu kelas online di Fase 0 punya dua tugas: memberi angka patokan untuk merencanakan kelas tatap muka, dan menjadi tempat pertama kursi tatap muka dijual. Yang diuji adalah kerja sama yang baru."),
  ...numList([
    "Apakah program yang dijalankan bersama Sanggabiz, dari promosi sampai pelaksanaan, tetap cocok dan memuaskan audiens Modernpreneur.",
    "Apakah program ini juga menarik audiens Sanggabiz: jaringan mitra, alumni pelatihan, dan klien korporat.",
    "Berapa pembeli di Jabodetabek yang siap membayar tanda jadi untuk kelas tatap muka.",
    "Apakah pembagian kerja kedua tim berjalan lancar sebelum dipakai untuk acara tatap muka yang lebih besar.",
  ]),
  h2("3.1 Kelas online"),
  table([2400, 7238], ["Hal", "Isi"], [
    ["Waktu", `${TGL.kelas}, 19.30 - 21.30 WIB`],
    ["Tema (contoh)", "Peta keahlian: dari pengalaman kerja ke penawaran berbayar. Tema akhir dipilih dari survei"],
    ["Harga", `${fmt(HARGA.K1.awal)} pendaftar awal, ${fmt(HARGA.K1.normal)} normal`],
    ["Sasaran", "Followers dan pelanggan Modernpreneur di seluruh Indonesia, ditambah jaringan dan alumni Sanggabiz dengan tautan pendaftaran terpisah"],
    ["Yang dibawa pulang", "Daftar keahlian yang bisa dijual, satu masalah pasar yang dipilih, dan draf penawaran pertama"],
    ["Penawaran di akhir kelas", "Kursi prioritas workshop tatap muka Jakarta dengan tanda jadi, tenggat 31 Januari 2027"],
    ["Media", "Zoom, lembar kerja digital, tayangan ulang 7 hari"],
  ], { firstBold: true }),
  h2("3.2 Kursi prioritas tatap muka"),
  table([2600, 7038], ["Hal", "Isi"], [
    ["Apa", "Pembeli kelas online dan followers lain yang tinggal di Jabodetabek membayar tanda jadi untuk mengunci kursi workshop tatap muka"],
    ["Harga", `Tanda jadi ${fmt(HARGA.W.tandaJadi)}, dipotong dari harga kursi prioritas ${fmt(HARGA.W.awal)}. Harga normal ${fmt(HARGA.W.normal)}`],
    ["Kapan", `Dibuka di akhir kelas online ${TGL.kelas}, ditutup 31 Januari 2027`],
    ["Jaminan", "Bila workshop tidak jadi diadakan atau digeser tanggalnya, tanda jadi dikembalikan penuh. Ditulis jelas di halaman pendaftaran"],
    ["Uang masuk ke", "Rekening atau akun penjualan milik Modernpreneur"],
  ], { firstBold: true }),
  h2("3.3 Angka patokan dari kelas online"),
  p("Angka dari kelas online dicatat dan dipakai untuk merencanakan kelas tatap muka. Dengan begitu perencanaan tatap muka memakai angka audiens sendiri, bukan perkiraan umum.", { after: 80 }),
  table([2700, 3400, 3538], ["Patokan", "Cara mengukur", "Dipakai untuk"], [
    ["Jumlah pembeli dan asal kota", "Formulir pendaftaran dan data platform tiket", "Memilih kota tatap muka dan menentukan kapasitas ruang"],
    ["Pembeli dari jaringan Sanggabiz", "Tautan pendaftaran terpisah untuk tiap jaringan", "Menilai peran promosi Sanggabiz dan pembagian kerja pemasaran"],
    ["Harga yang diterima", "Perbandingan pembeli harga pendaftar awal dan harga normal, jawaban survei", "Menetapkan harga workshop dan coaching"],
    ["Biaya iklan per pembeli", "Laporan iklan Meta dibagi pembeli dari iklan", "Menentukan dana iklan workshop"],
    ["Kehadiran dan kepuasan", "Daftar hadir Zoom dan survei di akhir kelas", "Menilai kecocokan materi dan cara mengajar dengan audiens"],
    ["Tanda jadi kursi tatap muka", "Pembayaran tanda jadi sampai 31 Januari 2027", "Keputusan lanjut ke workshop, ukuran ruang, dan pesanan makan"],
  ], { firstBold: true }),
  h2("3.4 Siapa mengerjakan apa"),
  table([1600, 3900, 4138], ["Waktu", "Modernpreneur", "Sanggabiz"], [
    ["7 - 18 Des", "Serah data pelanggan dan audiens (Bab 3.8). Menyetujui tema, harga, dan halaman penjualan", "Analisis data, survei minat, wawancara 10 pelanggan, rancangan kelas, halaman penjualan dengan tautan terpisah per jaringan"],
    ["21 Des - 18 Jan", "Mengirim undangan ke pelanggan lama. Dua siaran langsung Instagram pukul 19.00 WIB. Menyiapkan materi kelas", "Mengirim undangan ke jaringan dan alumni Sanggabiz. Desain konten, iklan, admin WhatsApp, pengingat ke pendaftar, uji teknis Zoom"],
    ["19 Jan", "Mas Putra mengajar kelas online dan menawarkan kursi prioritas tatap muka", "Moderator, operator Zoom, rekaman, survei kepuasan, halaman kursi prioritas"],
    ["20 - 31 Jan", "Mengingatkan pembeli lewat Instagram dan WhatsApp", "Admin tanda jadi, rekap angka patokan"],
    ["1 Feb", "Rapat keputusan", "Laporan patokan dan usulan lanjut, ubah, atau berhenti"],
  ], { firstBold: true }),
  h2("3.5 Siapa keluar apa"),
  siapaKeluar(
    `Mas Putra sekitar ${JAM.F0} jam: menyiapkan materi, mengajar satu malam, siaran langsung, rapat. Tim Modernpreneur sekitar 4 jam: ekspor data dan kirim pesan ke pelanggan`,
    "Sekitar 1,1 orang-bulan dari 6 peran: manajer proyek, analis data, desainer, admin penjualan, pengelola iklan, moderator dan operator",
    `Rp 0 di depan. Uang tiket masuk ke rekening Modernpreneur. Biaya platform 3,5 persen dipotong dari tiket. Iklan dijalankan dari akun iklan Meta milik Modernpreneur, sehingga data audiens tetap miliknya`,
    `Menalangi uji iklan ${fmt(IKLAN_UJI)}, kembali dari uang tiket. Jasa tim senilai ${fmt(F0J)} tidak ditagih. Sebagai gantinya, Sanggabiz mendapat 50 persen sisa pendapatan kelas online setelah biaya iklan`),
  h2("3.6 Aturan uang Fase 0"),
  ...numList([
    "Uang tiket kelas online masuk ke rekening Modernpreneur.",
    "Mas Putra tidak keluar uang di depan. Kelas memakai akun Zoom berbayar yang sudah dimiliki Sanggabiz atau Modernpreneur.",
    `Iklan dijalankan dua tahap. Tahap uji ${fmt(IKLAN_UJI)} selama 5 - 7 hari ditalangi Sanggabiz. Tahap lanjutan ${fmt(IKLAN_LANJUT)} hanya dijalankan bila biaya iklan per pembeli di tahap uji paling banyak sepertiga harga pendaftar awal, dan dibayar dari uang tiket yang sudah masuk.`,
    "Dari uang tiket, talangan uji iklan dikembalikan dulu kepada Sanggabiz. Sisanya setelah seluruh biaya iklan dibagi 50 persen Modernpreneur dan 50 persen Sanggabiz, paling lambat 7 hari setelah kelas online.",
    `Bila uang tiket tidak menutup biaya iklan, selisihnya ditanggung Sanggabiz. Biaya iklan tertutup mulai sekitar ${BE.K1_vendor} pembeli.`,
    "Uang tanda jadi kursi tatap muka tidak dibagi. Uang itu menjadi bagian harga workshop dan dikembalikan bila workshop batal.",
  ]),
  p("Rincian biaya Fase 0:", { before: 100, after: 60 }),
  anggaran(FASE0, "Fase 0", { fase0: true }),
  p("Zoom: kelas memakai akun berbayar yang sudah ada dengan kapasitas minimal 100 peserta, sehingga tidak ada biaya lisensi baru. Bila harus membeli, harga resmi Zoom Workplace Pro USD 15,99 per bulan untuk 100 peserta [22]. [ISI TIM: akun Zoom yang dipakai, milik Sanggabiz atau Modernpreneur]. Batas sepertiga harga pendaftar awal untuk iklan tahap lanjutan adalah usulan awal kami.", { before: 60, run: { size: 16, color: MUTED } }),
  h2("3.7 Hasil Fase 0 menurut jumlah pembeli"),
  table([2600, 1760, 1760, 1760, 1758], ["", "40 pembeli", "Konservatif", "Dasar", "Optimis"], [
    ["Pembeli kelas online", `${S_K1.nK1}`, `${ONK.nK1}`, `${S_ON.nK1}`, `${SO.nK1}`],
    ["Pendapatan bersih", jt(S_K1.pOnline), jt(ONK.pOnline), jt(S_ON.pOnline), jt(SO.pOnline)],
    ["Sisa setelah biaya iklan", jt(S_K1.sisaOnline), jt(ONK.sisaOnline), jt(S_ON.sisaOnline), jt(SO.sisaOnline)],
    ["Bagian Modernpreneur", jt(S_K1.mpOnline), jt(ONK.mpOnline), jt(S_ON.mpOnline), jt(SO.mpOnline)],
    ["Bagian Sanggabiz", jt(S_K1.sbOnline), jt(ONK.sbOnline), jt(S_ON.sbOnline), jt(SO.sbOnline)],
    ["Sanggabiz dibanding tarif jasa penuh", jt(S_K1.sbOnline - F0J), jt(ONK.sbOnline - F0J), jt(S_ON.sbOnline - F0J), jt(SO.sbOnline - F0J)],
  ], { firstBold: true, size: 15, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p(`Jumlah pembeli adalah perkiraan kami. Skenario dasar ${S_ON.nK1} pembeli setara 0,18 persen followers. Angka nyata dari kelas online menggantikan perkiraan ini untuk perencanaan tatap muka.`, { before: 60, run: { size: 16, color: MUTED } }),
  h2("3.8 Data yang kami minta dari Modernpreneur"),
  p("Data diserahkan setelah perjanjian kerahasiaan ditandatangani. Nama dan kontak boleh disamarkan. Data diolah sesuai Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi [13]."),
  table([600, 4300, 4738], ["No", "Data", "Untuk apa"], [
    ["1", "Daftar pelanggan: kota, produk yang dibeli, tanggal, nilai", "Menghitung pembeli nyata di Jabodetabek"],
    ["2", "Jumlah kontak WhatsApp dan email, serta berapa yang biasanya membuka dan membalas", "Memperkirakan penjualan kelas online dari daftar sendiri"],
    ["3", "Harga, jumlah pembeli, dan hasil penjualan kursus online yang sudah berjalan", "Pembanding untuk angka patokan kelas online"],
    ["4", "Harga, jumlah klien, dan cara jual program high-ticket", "Menentukan harga coaching"],
    ["5", "Data Instagram 90 hari per unggahan, termasuk klik tautan", "Memilih tema dan konten promosi"],
    ["6", "Testimoni klien dengan izin publikasi", "Bahan promosi"],
  ], { align: [AlignmentType.CENTER] }),
];

// ---------- Bab 4 Fase 1 ----------
const bab4 = [
  h1("4. Fase 1: Workshop Tatap Muka"),
  p(`Workshop hanya jalan bila rapat 1 Februari menyatakan lanjut. Sabtu 17 April 2027, pukul 08.30 - 16.30 WIB, 40 kursi, di Jakarta. Harga kursi prioritas ${fmt(HARGA.W.awal)}, harga normal ${fmt(HARGA.W.normal)}. Workshop melanjutkan kelas online: peserta mempraktikkan penawarannya langsung di depan orang lain dan pulang membawa penawaran yang sudah diuji. Kapasitas ruang, harga, dan dana iklan workshop mengikuti angka patokan dari kelas online. Penjualan sisa kursi berjalan selama Ramadan dan Syawal lewat siaran langsung dan konten.`),
  h2("4.1 Jalannya workshop"),
  table([1500, 3000, 3500, 1638], ["Waktu", "Sesi", "Yang dikerjakan peserta", "Yang dibawa pulang"], [
    ["08.30 - 09.00", "Registrasi", "Daftar ulang, kuis singkat 5 soal", ""],
    ["09.00 - 10.30", "Mempertajam penawaran", "Memperbaiki draf penawaran dari kelas online bersama satu pasangan", "Penawaran versi 2"],
    ["10.45 - 12.00", "Menentukan harga dan paket", "Menyusun tiga pilihan paket dan harganya", "Daftar paket dan harga"],
    ["12.00 - 13.00", "Salat zuhur dan makan siang", "", ""],
    ["13.00 - 14.30", "Halaman jual dan konten pertama", "Mengisi templat halaman jual dan tiga ide konten", "Halaman jual sederhana"],
    ["15.00 - 16.00", "Uji tawar berpasangan", "Menawarkan jasanya 3 menit ke dua orang berbeda, lalu memperbaiki dari masukan", "Penawaran yang sudah diuji"],
    ["16.00 - 16.30", "Rencana 30 hari", "Menulis tiga langkah 30 hari, kuis akhir, survei, informasi program coaching", "Rencana 30 hari"],
  ], { firstBold: true, size: 15 }),
  p("Alat dan media: presentasi, buku kerja cetak, templat halaman jual, kartu tugas, pengatur waktu, ponsel peserta. Jeda salat asar pukul 14.30 - 15.00.", { before: 60, run: { size: 17 } }),
  h2("4.2 Siapa keluar apa"),
  siapaKeluar(
    `Mas Putra 1 hari acara dan sekitar 10 jam menyiapkan materi, siaran langsung, dan konten. Tim Modernpreneur mengirim undangan ke pembeli kelas online`,
    "Manajer proyek 0,3 orang-bulan, admin penjualan 0,25 orang-bulan, pengelola iklan, desainer, MC, 4 kru hari acara",
    `Membayar ${fmt(T1(30))} bila 30 peserta: biaya vendor ${fmt(L1(30))} dan jasa tim ${fmt(F1J)} ditambah fee 10 persen. Biaya vendor dibayar dari uang tiket yang sudah masuk. Uang muka tempat ditalangi Modernpreneur`,
    "Menjalankan seluruh pekerjaan di tabel anggaran. Tidak ada uang Sanggabiz yang keluar untuk vendor"),
  h2("4.3 Anggaran Fase 1"),
  p("Tabel dihitung pada kapasitas penuh 40 kursi. Baris tempat dan buku kerja mengikuti jumlah peserta yang membayar.", { after: 80, run: { size: 17 } }),
  anggaran(FASE1, "Fase 1 pada 40 kursi"),
  h2("4.4 Hasil Fase 1 menurut jumlah peserta"),
  table([2400, 1810, 1810, 1810, 1808], ["Peserta", `${BE.W_uang} (impas vendor)`, `${GATE.W_lanjut} (batas lanjut)`, "30 (dasar)", "40 (penuh)"], [
    ["Pendapatan bersih", ...[BE.W_uang, GATE.W_lanjut, 30, 40].map((n) => jt(rev("W", n)))],
    ["Biaya vendor", ...[BE.W_uang, GATE.W_lanjut, 30, 40].map((n) => jt(L1(n)))],
    ["Sisa setelah biaya vendor", ...[BE.W_uang, GATE.W_lanjut, 30, 40].map((n) => jt(rev("W", n) - L1(n)))],
    ["Hasil setelah jasa tim dan fee", ...[BE.W_uang, GATE.W_lanjut, 30, 40].map((n) => jt(rev("W", n) - T1(n)))],
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p("Biaya platform tiket 3,5 persen sudah dipotong [14]. Harga rata-rata memakai perkiraan separuh pembeli mendapat harga kursi prioritas.", { before: 60, run: { size: 16, color: MUTED } }),
];

// ---------- Bab 5 Fase 2 ----------
const bab5 = [
  h1("5. Fase 2: Coaching Kelompok"),
  p(`Coaching ditawarkan di akhir workshop. Tiga pertemuan Sabtu 22 Mei, 5 Juni, dan 19 Juni 2027, masing-masing 09.00 - 15.00 WIB, ditambah pendampingan grup 6 minggu. Kapasitas 12 kursi. Harga opsi kami ${fmt(HARGA.C.normal)}, pendaftar awal ${fmt(HARGA.C.awal)}, dengan tanda jadi ${fmt(HARGA.C.tandaJadi)}. Harga akhir mengikuti program high-ticket Modernpreneur yang sudah berjalan: [ISI TIM: harga program high-ticket Modernpreneur].`),
  p("Setiap peserta datang dengan penawaran dari workshop dan menargetkan klien atau pembeli pertama. Pertemuan pertama membahas paket dan harga, pertemuan kedua cara menjual lewat percakapan, pertemuan ketiga meninjau hasil penjualan peserta."),
  h2("5.1 Siapa keluar apa"),
  siapaKeluar(
    "Mas Putra 3 hari pertemuan sebagai coach dan menjawab di grup pendampingan. Menawarkan coaching di workshop",
    "Manajer proyek 0,3 orang-bulan, admin penjualan, 1 kru setiap pertemuan, admin grup pendampingan 6 minggu",
    `Membayar ${fmt(T2(7))} bila 7 peserta: biaya vendor ${fmt(L2(7))} dan jasa tim ${fmt(F2J)} ditambah fee 10 persen. Dibayar dari uang coaching`,
    "Menjalankan seluruh pekerjaan di tabel anggaran. Tidak ada uang Sanggabiz yang keluar untuk vendor"),
  h2("5.2 Anggaran Fase 2"),
  p("Tabel dihitung pada kapasitas penuh 12 kursi. Baris tempat dan buku kerja mengikuti jumlah peserta.", { after: 80, run: { size: 17 } }),
  anggaran(FASE2, "Fase 2 pada 12 kursi"),
  h2("5.3 Hasil Fase 2 menurut jumlah peserta"),
  table([2400, 1810, 1810, 1810, 1808], ["Peserta", `${GATE.C_ubah}`, `${GATE.C_lanjut} (batas lanjut)`, "7 (dasar)", "10 (optimis)"], [
    ["Pendapatan bersih", ...[GATE.C_ubah, GATE.C_lanjut, 7, 10].map((n) => jt(rev("C", n)))],
    ["Hasil setelah semua biaya", ...[GATE.C_ubah, GATE.C_lanjut, 7, 10].map((n) => jt(rev("C", n) - T2(n)))],
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
];

// ---------- Bab 6 Rekap ----------
const bab6 = [
  h1("6. Rekap: Siapa Keluar Apa, Siapa Dapat Apa"),
  h2("6.1 Aturan uang"),
  ...numList([
    "Semua uang tiket, tanda jadi, dan pembayaran coaching masuk ke rekening atau akun penjualan milik Modernpreneur.",
    "Fase 0 kelas online: Mas Putra tidak keluar uang di depan. Talangan uji iklan Sanggabiz dikembalikan dulu dari uang tiket, sisanya setelah biaya iklan dibagi 50:50. Jasa tim Sanggabiz tidak ditagih. Uang tanda jadi tatap muka tidak dibagi dan menjadi bagian harga workshop.",
    "Fase 1 dan 2 tatap muka: Modernpreneur membayar anggaran setelah fase itu lolos titik keputusan. Termin 50 persen saat fase dimulai, 50 persen setelah acara.",
    `Bila Fase 1 dan 2 menghasilkan laba setelah semua biaya, ${Math.round(BAGI_HASIL * 100)} persen laba itu menjadi bagian Sanggabiz.`,
  ]),
  h2("6.2 Orang yang terlibat"),
  table([2400, 3600, 3638], ["Fase", "Modernpreneur", "Sanggabiz"], [
    ["Fase 0 kelas online", `Mas Putra sekitar ${JAM.F0} jam, tim sekitar 4 jam`, "Sekitar 1,1 orang-bulan dari 6 peran"],
    ["Fase 1 workshop", `Mas Putra sekitar ${JAM.F1} jam`, "Sekitar 1 orang-bulan ditambah MC dan 4 kru hari acara"],
    ["Fase 2 coaching", `Mas Putra sekitar ${JAM.F2} jam`, "Sekitar 0,8 orang-bulan ditambah 1 kru setiap pertemuan"],
  ], { firstBold: true }),
  h2("6.3 Hasil tiap pihak"),
  table([2200, 1488, 1488, 1488, 1488, 1486], ["", "Berhenti setelah kelas online", "Kelas online saja", "Batas bawah tatap muka", "Dasar", "Optimis"], [
    ["Pembeli kelas online", ...SK.map((v) => `${v.nK1}`)],
    ["Peserta workshop / coaching", ...SK.map((v) => `${v.nW} / ${v.nC}`)],
    ["Pendapatan bersih", ...SK.map((v) => jt(v.pendapatan))],
    [{ text: "Hasil Modernpreneur", bold: true }, ...SK.map((v) => ({ text: jt(v.mp), bold: true }))],
    [{ text: "Hasil Sanggabiz terhadap tarif penuh", bold: true }, ...SK.map((v) => ({ text: jt(v.sb), bold: true }))],
    ["Jam kerja Mas Putra", ...SK.map((v) => `${v.jam} jam`)],
    ["Hasil Modernpreneur per jam Mas Putra", ...SK.map((v) => rbJam(v.perJam))],
  ], { firstBold: true, size: 14, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p("Hasil Sanggabiz terhadap tarif penuh adalah bagi hasil, fee, dan bagian laba dikurangi nilai jasa tim yang tidak ditagih di Fase 0.", { before: 60, run: { size: 16, color: MUTED } }),
  h2("6.4 Nilai waktu Mas Putra"),
  p(`Honor Mas Putra sebagai pengajar dan coach tidak masuk anggaran, karena pendapatan tiket menjadi milik Modernpreneur. Supaya nilai yang ia dapat terlihat jujur, hasil Modernpreneur dibagi jam kerja Mas Putra. Pada skenario dasar hasilnya ${rbJam(S.perJam)} per jam, dan pada skenario optimis ${rbJam(SO.perJam)} per jam. Bila hanya kelas online yang jalan, hasilnya ${rbJam(S_ON.perJam)} per jam. Sebagai pembanding, honor narasumber praktisi yang kami pakai di proposal pelatihan adalah ${fmt(HONOR_STANDAR)} per jam.`),
  h2("6.5 Pilihan bila hasil masih dirasa tipis"),
  table([600, 5000, 4038], ["No", "Pilihan", "Pengaruh"], [
    ["1", "Admin WhatsApp penjualan dipegang tim Modernpreneur", "Jasa tim Fase 1 dan 2 turun Rp 3.000.000. Modernpreneur menambah sekitar 0,25 orang-bulan per fase"],
    ["2", "Kelas online diulang setiap bulan sebagai produk tetap", "Rancangan, desain, dan halaman jual sudah ada, sehingga biaya putaran berikutnya lebih rendah"],
    ["3", "Harga coaching mengikuti program high-ticket Modernpreneur, misalnya Rp 15 juta", `Setiap peserta coaching menambah sekitar ${jt(15000000 * 0.9 * (1 - PLATFORM) - bersih1("C"))} dibanding harga opsi sekarang`],
    ["4", "Sponsor atau mitra komunitas menanggung konsumsi workshop", "Biaya vendor turun sebesar porsi makan dalam paket hotel. [ISI TIM: harga sewa ruang tanpa makan]"],
  ], { align: [AlignmentType.CENTER] }),
  p("Pajak: [ISI TIM: tulis \"sudah termasuk pajak\" atau tambah baris PPN sesuai status PKP Sanggabiz].", { before: 80, run: { size: 17 } }),
];

// ---------- Bab 7 Pemasaran dan opsi ----------
const bab7 = [
  h1("7. Pemasaran dan Opsi Program"),
  h2("7.1 Urutan kanal"),
  table([2600, 4400, 2638], ["Kanal", "Yang dilakukan", "Siapa"], [
    ["Pelanggan lama", "Undangan pertama kelas online dengan harga pendaftar awal lewat WhatsApp dan email", "Modernpreneur mengirim, Sanggabiz menyiapkan pesan"],
    ["Jaringan dan alumni Sanggabiz", "Undangan kelas online ke mitra, alumni pelatihan, dan klien korporat Sanggabiz, dengan tautan pendaftaran terpisah supaya hasilnya terukur. [ISI TIM: jumlah kontak jaringan dan alumni Sanggabiz]", "Sanggabiz"],
    ["Instagram @masputra.ip", "Unggahan dan siaran langsung pada 18.00 - 21.00 WIB", "Mas Putra tampil, Sanggabiz menyiapkan desain dan jadwal"],
    ["Pembeli kelas sebelumnya", "Penawaran kelas berikutnya di akhir setiap kelas, dengan harga khusus dan tenggat", "Mas Putra menawarkan, Sanggabiz mengurus pendaftaran"],
    ["Kolaborasi kreator", "Satu konten bersama per fase, karena kolaborasi terbukti menjangkau orang baru", "Modernpreneur memilih kreator"],
    ["Komunitas dan masjid kantor", "Undangan dan potongan kelompok untuk kelas tatap muka di Jakarta", "Sanggabiz"],
    ["Iklan Meta", "Dua tahap: uji 5 - 7 hari, lalu lanjutan bila hasil uji memenuhi batas. Menjangkau ulang orang yang pernah berinteraksi dengan akun Mas Putra, dari akun iklan Modernpreneur", "Sanggabiz mengelola, akun milik Modernpreneur"],
  ], { firstBold: true }),
  p(`Biaya iklan Meta di Indonesia sekitar Rp 27 ribu per 1.000 tayangan dan Rp 1.700 per klik [15]. Dana ${fmt(1500000)} untuk kelas online setara sekitar 55 ribu tayangan atau 880 klik. Hampir separuh pendaftaran acara biasanya terjadi di minggu terakhir [16], sehingga tenggat harga pendaftar awal dibuat jelas. Peserta webinar yang hadir langsung biasanya 40 - 60 persen dari pendaftar [23], sehingga tayangan ulang disediakan.`, { before: 80 }),
  h2("7.2 Opsi tema"),
  p("Tema belum diuji ke audiens. Survei Fase 0 memilih satu dari opsi ini untuk kelas online.", { after: 80 }),
  table([600, 3600, 5438], ["No", "Tema", "Yang dibawa pulang peserta"], [
    ["1", "Peta keahlian: dari pengalaman kerja ke penawaran berbayar", "Daftar keahlian yang bisa dijual dan satu draf penawaran"],
    ["2", "Personal branding profesional Muslim", "Profil dan rencana konten 30 hari"],
    ["3", "Produk digital pertama dari keahlian", "Rancangan satu produk digital, harga, dan halaman jual"],
    ["4", "Menjual jasa konsultasi dan coaching bernilai tinggi", "Paket layanan, harga, dan alur percakapan jual"],
    ["5", "Kerja Berkah: produktivitas dan karier karyawan Muslim", "Rencana kerja mingguan dan target karier"],
  ], { align: [AlignmentType.CENTER] }),
  h2("7.3 Opsi untuk putaran berikutnya"),
  ...numList([
    "Kelas online bulanan dengan tema bergantian, sebagai pintu masuk tetap ke kelas tatap muka.",
    "Kelas untuk kantor lewat pengurus masjid kantor atau bagian SDM. [ISI TIM: daftar klien korporat Sanggabiz yang bisa didekati]",
    "Kota kedua untuk tatap muka, dipilih dari data pembeli kelas online per kota.",
  ]),
];

// ---------- Bab 8 Tempat, jadwal, risiko ----------
function gantt() {
  const cols = ["Des", "Jan", "Feb", "Mar", "Apr", "Mei", "Jun"];
  const rows = [
    ["Persiapan: data, survei, rancangan kelas, halaman penjualan", [0]],
    ["Penjualan kelas online", [0, 1]],
    ["Kelas online, Selasa 19 Januari 2027, dan penjualan kursi prioritas sampai 31 Januari", [1]],
    ["Rapat keputusan tatap muka, 1 Februari 2027", [2]],
    ["Penjualan workshop selama Ramadan dan Syawal", [2, 3, 4]],
    ["Workshop tatap muka, Sabtu 17 April 2027", [4]],
    ["Penjualan coaching, rapat keputusan 8 Mei 2027", [4, 5]],
    ["Coaching 22 Mei, 5 Juni, 19 Juni 2027 dan pendampingan grup", [5, 6]],
    ["Laporan program", [6]],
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
    ["Kelas online", "Zoom milik Modernpreneur atau lisensi baru. Tayangan ulang 7 hari untuk pembeli"],
    ["Tatap muka", "Sofyan Hotel Tebet, Jl. Dr. Soepomo SH No. 23, Tebet, Jakarta Selatan"],
    ["Ruang", "[ISI TIM: nama ruang, ukuran, kapasitas susunan kelas dan meja bundar]"],
    ["Paket", "Sehari penuh 8 jam dengan 2 rehat kopi dan 1 makan, Rp 350.000 per orang [17]"],
    ["Cara memesan", "Tanggal ditahan tanpa uang muka sampai rapat 1 Februari. [ISI TIM: penawaran tertulis, minimum peserta, batas konfirmasi jumlah, dan batas pembatalan]"],
    ["Ruang salat dan akses", "[ISI TIM: musala, akses kursi roda, jarak dari stasiun KRL terdekat]"],
  ], { firstBold: true }),
  h2("8.2 Jadwal"),
  p("Jadwal menghindari Ramadan 1448 H yang diperkirakan mulai 8 Februari 2027, libur Idul Fitri sekitar 10 - 12 Maret, dan Idul Adha sekitar 17 Mei 2027 [18]. Tanggal resmi menunggu sidang isbat. Penjualan kelas online melewati libur akhir tahun, sehingga pengingat ke pelanggan dikirim dua kali."),
  gantt(),
  h2("8.3 Risiko"),
  table([3000, 6638], ["Risiko", "Cara menangani"], [
    ["Kelas online sepi", "Iklan tahap lanjutan tidak dijalankan bila hasil uji di bawah batas. Kerugian terbatas pada talangan uji iklan dan waktu tim Sanggabiz. Tatap muka tidak dipesan sebelum rapat 1 Februari"],
    ["Pembeli online banyak, tetapi sedikit yang di Jakarta", "Tatap muka ditunda. Kelas online diteruskan sebagai produk sendiri, kota tatap muka dipilih dari data pembeli"],
    ["Jarak sekitar tiga bulan antara tanda jadi dan workshop", "Pembeli kursi prioritas masuk grup WhatsApp dengan materi singkat selama Ramadan. Tanda jadi bisa diminta kembali bila workshop digeser"],
    ["Hotel meminta uang muka atau minimum peserta", "Pilih tempat yang memberi tahan tanggal tanpa uang muka. Tempat cadangan sudah disiapkan"],
    ["Peserta berbayar tidak hadir", "Pengingat H-3 dan H-1. Acara dengan 10 - 49 peserta punya median ketidakhadiran sekitar 32 persen, dan acara berbayar lebih rendah daripada acara gratis [19]"],
    ["Coaching tidak terisi", "Rapat 8 Mei menentukan. Bila di bawah batas, coaching dibatalkan sebelum tempat dibayar"],
    ["Data pelanggan bocor", "Perjanjian kerahasiaan, akses terbatas, data disamarkan, dihapus setelah kerja sama selesai"],
  ], { firstBold: true }),
];

// ---------- Bab 9 Langkah ----------
const bab9 = [
  h1("9. Langkah Berikutnya"),
  table([600, 5400, 2000, 1638], ["No", "Langkah", "Siapa", "Target"], [
    ["1", "Rapat pembahasan proposal, bagi hasil, dan angka keputusan", "Kedua pihak", "Pekan 2 Desember 2026"],
    ["2", "Perjanjian kerahasiaan dan surat kesepakatan Fase 0", "Kedua pihak", "9 Desember 2026"],
    ["3", "Serah data pelanggan dan audiens", "Modernpreneur", "11 Desember 2026"],
    ["4", "Tema, harga, dan halaman penjualan kelas online disetujui", "Kedua pihak", "18 Desember 2026"],
    ["5", "Penjualan kelas online dibuka", "Kedua pihak", "21 Desember 2026"],
    ["6", "Kelas online dan pembukaan kursi prioritas tatap muka", "Kedua pihak", "19 Januari 2027"],
    ["7", "Rapat keputusan tatap muka", "Kedua pihak", "1 Februari 2027"],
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
  "Satu Persen, Community https://satupersen.net/page/community",
  "Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi. https://peraturan.bpk.go.id/Details/229798/uu-no-27-tahun-2022",
  "Loket, Pricing. https://www.loket.com/pricing",
  "Adsumo, Biaya Meta Ads Indonesia, Oktober 2026. https://adsumo.co/insights/biaya-meta-ads/cpm dan https://adsumo.co/insights/biaya-meta-ads/cpc",
  "Remo, mengutip Livestorm. https://remo.co/blog/event-industry-statistics",
  "Paket meeting Sofyan Hotel Tebet. https://amicalestay.com/packages-meeting-kecapi-ab-sofyan-hotel-tebet/",
  "Metro TV, Prediksi awal Ramadan dan Lebaran 2027 versi BRIN https://www.metrotvnews.com/read/KYVC0XgP-prediksi-awal-ramadan-dan-lebaran-2027-versi-brin dan Mamikos, Kalender Hijriyah 2027 Kemenag https://mamikos.com/info/?p=344108",
  "PheedLoop, Event Data Lab Report 5, 29 April 2026. https://pheedloop.com/blog/event-data-lab-report-5",
  "Satu Persen, Pricing: webinar mulai Rp 100.000, kelas online mulai Rp 125.000. https://satupersen.net/pricing",
  "Jakpat melalui GoodStats, biaya kursus pengembangan diri di Indonesia, Februari 2025. https://data.goodstats.id/statistic/biaya-kursus-pengembangan-diri-di-indonesia-bahasa-asing-paling-mahal-fotografi-paling-murah-ccaWM",
  "Zoom, Zoom Workplace Pro (halaman Indonesia). https://www.zoom.com/id/products/collaboration-tools/zoom-workplace-pro/",
  "ON24, 2025 Webinar Benchmarks Report. https://www.on24.com/blog/key-takeaways-from-the-2025-webinar-benchmarks-report/",
  "Searcle, Webinar funnel conversion benchmarks for high-ticket offers 2024-2025. https://www.searcle.ai/insights/webinar-funnel-conversion-benchmarks-high-ticket-offer-2024-2025",
  "Ticket Fairy, 2026 Channel ROI Showdown (perkiraan vendor). https://www.ticketfairy.com/blog/2026-channel-roi-showdown-prioritizing-marketing-tactics-that-sell-the-most-tickets/",
];
const lampiran = [
  h1("Rujukan"),
  ...rujukan.map((t, i) => new Paragraph({ spacing: { after: 70, line: 250 }, indent: { left: 420, hanging: 420 }, children: [new TextRun({ text: `[${i + 1}]\t${t}`, size: 15 })], tabStops: [{ type: TabStopType.LEFT, position: 420 }] })),
  p("Angka audiens dari data Instagram resmi. Angka pasar dan harga dari halaman publik yang dikumpulkan 30 November dan 2 Desember 2026. Harga vendor dikunci dengan penawaran tertulis sebelum kontrak. Perkiraan jumlah pembeli dan konversi ditulis sebagai perkiraan dan diganti dengan angka nyata dari Fase 0.", { before: 140, run: { size: 16, color: MUTED } }),
];

// ---------- dokumen ----------
const footer = new Footer({
  children: [new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } },
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [
      new TextRun({ text: "Sanggabiz  |  Perjalanan Pelatihan Offline Modernpreneur, versi 8", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const isiSetelahRingkasan = [...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6, ...bab7, ...bab8, ...bab9, ...lampiran];
const numRef = (ref) => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 340 } } } }] });
async function main() {
  const vis = await V.renderAll(visSpecs, path.join(__dirname, "visual-v8"));
  const isi = [...buatRingkasan(vis), ...isiSetelahRingkasan];
  const doc = new Document({
    creator: "Sanggabiz", title: "Perjalanan Pelatihan Offline Modernpreneur di Jakarta",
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
  const out = path.join(outDir, "v8 Proposal Perjalanan Pelatihan Offline Modernpreneur - Jakarta.docx");
  fs.writeFileSync(out, await Packer.toBuffer(doc));
  console.log("ditulis:", out);
}
main();
