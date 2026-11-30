// Membuat proposal docx Modernpreneur. Jalankan: NODE_PATH=$(npm root -g) node build_proposal.js
// Semua angka anggaran dan proyeksi dihitung di berkas ini. Ringkasan hitungan dicetak ke layar untuk catatan tim.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Footer,
  AlignmentType, BorderStyle, WidthType, ShadingType, HeightRule, PageNumber, LevelFormat,
  VerticalAlign, TabStopType,
} = require("docx");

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
  const v = Math.round(n / 100000) / 10;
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
// ANGKA. Semua harga mengikuti STANDAR-HARGA.md dan riset di 02-RISET-HARGA-JAKARTA.md dan 03-RISET-PASAR-OFFLINE.md
// =====================================================================
const FEE = 0.10;
const PLATFORM = 0.035; // Loket, tarif standar termasuk PPN

// Baris anggaran: [tahap, uraian, volume, satuan, harga satuan, jenis] jenis "L" = biaya langsung acara, "J" = jasa tim
const FASE1 = [
  ["1. Pendataan dan segmentasi", "Analisis data audiens dan pelanggan, laporan segmen", 1, "paket", 3000000, "J"],
  ["1. Pendataan dan segmentasi", "Survei minat dan wawancara 10 pelanggan", 1, "paket", 1500000, "J"],
  ["2. Desain program dan penawaran", "Rancangan Temu Audiens: alur acara, lembar kerja, halaman pendaftaran", 1, "paket", 1500000, "J"],
  ["3. Pemasaran dan penjualan", "Pengelolaan iklan dan laporan analitik", 1, "bulan", 1500000, "J"],
  ["3. Pemasaran dan penjualan", "Dana iklan Meta, sasaran Jabodetabek", 1, "paket", 2000000, "L"],
  ["3. Pemasaran dan penjualan", "Desain konten promosi: 10 desain, 3 video pendek dari bahan Mas Putra", 1, "paket", 2000000, "J"],
  ["3. Pemasaran dan penjualan", "Admin penjualan dan layanan peserta lewat WhatsApp", 0.5, "orang-bulan", 6000000, "J"],
  ["3. Pemasaran dan penjualan", "Kemitraan komunitas dan masjid kantor (10 mitra dihubungi)", 1, "paket", 1000000, "J"],
  ["4. Teknis acara", "Paket meeting setengah hari: ruang, 1 rehat kopi, 1 makan (60 peserta, 10 tim dan cadangan)", 70, "orang", 250000, "L"],
  ["4. Teknis acara", "Cetak lembar kerja", 60, "eksemplar", 10000, "L"],
  ["4. Teknis acara", "Name tag peserta", 60, "buah", 10000, "L"],
  ["4. Teknis acara", "X-banner 60 x 160 cm", 2, "unit", 150000, "L"],
  ["4. Teknis acara", "MC", 1, "acara", 1500000, "J"],
  ["4. Teknis acara", "Kru hari-H: registrasi, logistik, operator", 4, "orang-hari", 350000, "J"],
  ["4. Teknis acara", "Dokumentasi foto 4 jam", 1, "paket", 1500000, "L"],
  ["4. Teknis acara", "Transport lokal tim dan kebutuhan hari-H", 1, "paket", 500000, "J"],
  ["5. Tindak lanjut dan monev", "Survei peserta, rekap data hadir dan sumber pendaftar", 1, "paket", 1000000, "J"],
  ["6. Laporan", "Laporan Fase 1 dan bahan rapat keputusan", 1, "paket", 1000000, "J"],
  ["Lintas tahap", "Manajer proyek (Desember 2026 sampai Januari 2027)", 0.4, "orang-bulan", 10000000, "J"],
];
const FASE2 = [
  ["2. Desain program dan penawaran", "Rancangan workshop sehari: alur, rundown, halaman pendaftaran", 1, "paket", 2000000, "J"],
  ["2. Desain program dan penawaran", "Penyusunan workbook workshop dari materi Mas Putra", 1, "paket", 3000000, "J"],
  ["2. Desain program dan penawaran", "Rancangan program coaching kelompok", 1, "paket", 2000000, "J"],
  ["2. Desain program dan penawaran", "Penyusunan workbook coaching", 1, "paket", 3000000, "J"],
  ["3. Pemasaran dan penjualan", "Pengelolaan iklan dan laporan analitik (Maret sampai Mei)", 3, "bulan", 1500000, "J"],
  ["3. Pemasaran dan penjualan", "Dana iklan Meta untuk workshop, sasaran Jabodetabek", 1, "paket", 4000000, "L"],
  ["3. Pemasaran dan penjualan", "Desain konten promosi workshop", 1, "paket", 2000000, "J"],
  ["3. Pemasaran dan penjualan", "Desain konten promosi coaching", 1, "paket", 2000000, "J"],
  ["3. Pemasaran dan penjualan", "Admin penjualan dan layanan peserta (0,25 orang-bulan selama 4 bulan)", 1, "orang-bulan", 6000000, "J"],
  ["3. Pemasaran dan penjualan", "Kemitraan komunitas dan masjid kantor", 1, "paket", 1000000, "J"],
  ["4. Teknis acara", "Workshop: paket meeting sehari penuh (40 peserta, 10 tim dan cadangan)", 50, "orang", 350000, "L"],
  ["4. Teknis acara", "Workshop: workbook dan seminar kit", 40, "set", 75000, "L"],
  ["4. Teknis acara", "Workshop: X-banner 60 x 160 cm", 2, "unit", 150000, "L"],
  ["4. Teknis acara", "Workshop: MC", 1, "acara", 1500000, "J"],
  ["4. Teknis acara", "Workshop: kru hari-H", 5, "orang-hari", 350000, "J"],
  ["4. Teknis acara", "Workshop: dokumentasi foto, video sorotan, 5 reels", 1, "paket", 3000000, "L"],
  ["4. Teknis acara", "Coaching: paket meeting sehari penuh (12 peserta, 3 tim, 3 pertemuan)", 45, "orang-hari", 350000, "L"],
  ["4. Teknis acara", "Coaching: workbook", 12, "set", 75000, "L"],
  ["4. Teknis acara", "Coaching: kru hari-H (2 orang, 3 pertemuan)", 6, "orang-hari", 350000, "J"],
  ["4. Teknis acara", "Coaching: dokumentasi foto pertemuan pertama", 1, "paket", 1500000, "L"],
  ["4. Teknis acara", "Transport lokal tim dan kebutuhan hari-H", 4, "hari acara", 300000, "J"],
  ["5. Tindak lanjut dan monev", "Survei peserta dan rekap data per acara", 2, "paket", 1000000, "J"],
  ["5. Tindak lanjut dan monev", "Admin grup pendampingan coaching selama 6 minggu", 1, "paket", 1500000, "J"],
  ["6. Laporan", "Laporan pilot dan rekomendasi putaran berikutnya", 1, "paket", 2500000, "J"],
  ["Lintas tahap", "Manajer proyek (Februari sampai Juni 2027)", 0.8, "orang-bulan", 10000000, "J"],
];
const sum = (rows, jenis) => rows.filter((r) => !jenis || r[5] === jenis).reduce((a, r) => a + r[2] * r[4], 0);
const F1L = sum(FASE1, "L"), F1J = sum(FASE1, "J"), F1D = F1L + F1J, F1T = F1D * (1 + FEE);
const F2L = sum(FASE2, "L"), F2J = sum(FASE2, "J"), F2D = F2L + F2J, F2T = F2D * (1 + FEE);
const PD = F1D + F2D, PT = F1T + F2T;

// Harga tiket (opsi tengah, bisa diubah setelah survei)
const HARGA = {
  A1: { nama: "Temu Audiens", normal: 299000, eb: 199000 },
  A2: { nama: "Workshop sehari", normal: 1250000, eb: 850000 },
  A3: { nama: "Coaching kelompok", normal: 10000000, eb: 8000000 },
};
const avg = (k) => (HARGA[k].normal + HARGA[k].eb) / 2; // asumsi separuh pembeli memakai harga early bird
const SKEN = {
  Konservatif: { A1: 35, A2: 20, A3: 4 },
  Dasar: { A1: 50, A2: 30, A3: 7 },
  Optimis: { A1: 60, A2: 40, A3: 10 },
};
const bersih = (k, n) => n * avg(k) * (1 - PLATFORM);
const hasil = {};
for (const [s, n] of Object.entries(SKEN)) {
  const r1 = bersih("A1", n.A1), r2 = bersih("A2", n.A2) + bersih("A3", n.A3);
  // Skema A (jasa penuh): Modernpreneur membayar seluruh anggaran, pendapatan tiket milik Modernpreneur
  const aMp = r1 + r2 - PT, aSb = (F1T - F1D) + (F2T - F2D);
  // Skema rekomendasi: Fase 1 jasa penuh. Fase 2: biaya langsung dari tiket, jasa tim dibayar 60 persen sebagai biaya tetap,
  // laba setelah biaya langsung dan biaya tetap dibagi 50:50. Sisa 40 persen jasa tim adalah investasi Sanggabiz.
  const tetap = 0.6 * F2J;
  const laba2 = r2 - F2L - tetap;
  const bagi = laba2 > 0 ? laba2 * 0.5 : 0;
  const rMp = (r1 - F1T) + (laba2 > 0 ? bagi : laba2);
  const rSb = (F1T - F1D) + tetap + bagi - F2J; // dibanding tarif jasa penuh
  hasil[s] = { n, r1, r2, total: r1 + r2, aMp, aSb, laba2, tetap, bagi, rMp, rSb, f2Pool: r2 - F2L - F2J };
}
// Titik impas biaya langsung per acara
const L_A1 = FASE1.filter((r) => r[5] === "L").reduce((a, r) => a + r[2] * r[4], 0);
const L_A2 = FASE2.filter((r) => r[5] === "L" && (r[1].startsWith("Workshop") || r[1].includes("workshop"))).reduce((a, r) => a + r[2] * r[4], 0);
const L_A3 = FASE2.filter((r) => r[5] === "L" && r[1].startsWith("Coaching")).reduce((a, r) => a + r[2] * r[4], 0);
const be = (L, k) => Math.ceil(L / (avg(k) * (1 - PLATFORM)));
const BE = { A1: be(L_A1, "A1"), A2: be(L_A2, "A2"), A3: be(L_A3, "A3") };
// Kepekaan: hasil pilot (skema jasa penuh, sebelum dibagi) menurut harga dan jumlah peserta coaching, A1 dan A2 skenario dasar
const KEPEKAAN_HARGA = [7500000, 10000000, 15000000];
const KEPEKAAN_N = [4, 7, 10];
const kepekaan = (harga, n) => {
  const d = SKEN.Dasar;
  const r = bersih("A1", d.A1) + bersih("A2", d.A2) + n * harga * 0.9 * (1 - PLATFORM); // 0,9: rata-rata dengan early bird 20 persen di bawah harga normal
  return r - PT;
};

console.log(JSON.stringify({ F1L, F1J, F1D, F1T, F2L, F2J, F2D, F2T, PD, PT, L_A1, L_A2, L_A3, BE,
  hasil: Object.fromEntries(Object.entries(hasil).map(([k, v]) => [k, Object.fromEntries(Object.entries(v).map(([a, b]) => [a, typeof b === "number" ? Math.round(b) : b]))])),
  kepekaan: KEPEKAAN_HARGA.map((h) => KEPEKAAN_N.map((n) => Math.round(kepekaan(h, n)))) }, null, 1));

const H = hasil.Dasar, HK = hasil.Konservatif, HO = hasil.Optimis;
const impas = (harga) => { for (let n = 1; n <= 30; n++) if (kepekaan(harga, n) >= 0) return n; return 99; };
console.log('impas coaching', impas(10000000), impas(15000000));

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
          new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: "Program Offline Modernpreneur: Pilot Jakarta 2027", font: FONT, bold: true, size: 52, color: "FFFFFF" })] }),
          new Paragraph({ spacing: { after: 2200 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } }, children: [new TextRun({ text: "Penyelenggaraan dan pemasaran acara tatap muka berbayar untuk tema Digital Monetization of Expertise", font: FONT, size: 24, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Disiapkan untuk Mas Putra, Founder Modernpreneur", font: FONT, size: 22, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Diajukan oleh Sanggabiz", font: FONT, bold: true, size: 22, color: "FFFFFF" })] }),
          new Paragraph({ children: [new TextRun({ text: "Versi 1, 30 November 2026", font: FONT, size: 22, color: "DCE6F2" })] }),
        ],
      })],
    })],
  }),
  spacer(300),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [3212, 3213, 3213],
    rows: [new TableRow({ children: [
      ["1 kota", "Jakarta, tempat 11.073 followers Jabodetabek tinggal"],
      ["3 acara bertingkat", "Temu Audiens, workshop sehari, coaching kelompok"],
      ["Januari - Juni 2027", "Dua fase dengan satu titik keputusan di tengah"],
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

const daftarIsi = [
  h1("Daftar Isi", false),
  ...[
    "Ringkasan untuk Pimpinan",
    "1. Latar Belakang dan Tujuan",
    "2. Keadaan Lapangan",
    "3. Strategi Masuk Pasar Offline Jakarta",
    "4. Strategi Pemasaran Berbasis Data",
    "5. Opsi Program: Format dan Tema",
    "6. Proses Kerja dan Pembagian Peran",
    "7. Tempat dan Jadwal",
    "8. Anggaran",
    "9. Proyeksi Pendapatan dan Skema Kerja Sama",
    "10. Ukuran Keberhasilan dan Risiko",
    "11. Langkah Berikutnya",
    "Lampiran A. Rujukan",
  ].map((t) => p(t, { after: 70 })),
  spacer(200),
  callout("CARA MEMBACA ANGKA DI PROPOSAL INI", [
    "Angka audiens berasal dari data Instagram @masputra.ip yang ditarik 27 November 2026. Angka pasar dan harga berasal dari sumber publik di Lampiran A, sebagian besar dari halaman harga dan berita yang belum dikonfirmasi tertulis dengan vendor.",
    "Jumlah peserta dan tingkat konversi adalah asumsi kami, ditulis dengan label asumsi. Asumsi ini diganti dengan data pelanggan Modernpreneur setelah data diterima (Bab 4.4).",
    "Tema, format, dan harga tiket ditulis sebagai opsi karena belum diuji ke audiens. Pilihan akhir diambil setelah survei minat pada Fase 1.",
  ]),
];

// ---------- Ringkasan untuk pimpinan ----------
const ringkasan = [
  h1("Ringkasan untuk Pimpinan"),
  p(`Modernpreneur sudah punya audiens online yang besar dan pembeli program high-ticket, tetapi belum punya cara menjual dan menjalankan acara tatap muka. Kami mengusulkan pilot enam bulan di Jakarta: tiga acara bertingkat yang masing-masing menjual acara berikutnya. Sanggabiz menjalankan riset data, pemasaran, penjualan, dan teknis acara. Mas Putra memegang materi dan panggung.`),
  table([2000, 7638], ["Pertanyaan", "Jawaban singkat"], [
    ["Kita melakukan apa", `Fase 1 (Desember 2026 - Januari 2027): membaca data pelanggan, survei minat, lalu satu Temu Audiens berbayar untuk 60 orang di Jakarta pada 30 Januari 2027. Fase 2 (Februari - Juni 2027): workshop sehari untuk 40 orang pada 24 April 2027 dan coaching kelompok 12 orang dalam tiga pertemuan pada Mei - Juni 2027. Di antara dua fase ada rapat keputusan: lanjut, ubah, atau berhenti.`],
    ["Keluar berapa", `Nilai pekerjaan seluruh pilot ${fmt(PT)} termasuk fee 10 persen. Fase 1 ${fmt(F1T)}, Fase 2 ${fmt(F2T)}. Dari jumlah itu, biaya langsung acara (tempat, konsumsi, cetak, iklan, dokumentasi) ${fmt(F1L + F2L)}, dan jasa tim ${fmt(F1J + F2J)} sebelum fee.`],
    ["Dapat berapa", `Pendapatan tiket bersih setelah biaya platform: skenario konservatif ${jt(HK.total)}, dasar ${jt(H.total)}, optimis ${jt(HO.total)}. Selain uang, pilot menghasilkan daftar pembeli offline Jakarta, data konversi nyata, materi dan prosedur acara yang bisa dipakai ulang.`],
    ["Keadaan lapangan", "Jabodetabek menampung 11.073 followers, empat kali Bandung di urutan kedua. 74 persen followers berusia 25-44 tahun. Pasar Jakarta sudah punya tangga harga: seminar Rp 100 - 350 ribu, workshop sehari sekitar Rp 600 ribu - 1 juta, kelas coach dan personal branding Rp 2,5 - 6,5 juta, program premium Rp 15 juta ke atas. Data profesi, daya beli, dan riwayat pembelian audiens belum ada dan perlu diminta ke Modernpreneur."],
  ], { firstBold: true, size: 16 }),
  h3("Hasil pilot per skenario"),
  p("Kolom hasil memakai skema rekomendasi kami di Bab 9: Fase 1 dibayar sebagai jasa, Fase 2 memakai skema berbagi risiko. Hasil Sanggabiz dihitung terhadap tarif jasa penuh. Angka negatif berarti Sanggabiz menanggung sebagian biaya timnya sendiri.", { after: 80 }),
  table([2300, 1834, 1834, 1834, 1836], ["Ukuran", "Konservatif", "Dasar", "Optimis", "Keterangan"], [
    ["Peserta berbayar (Temu Audiens / workshop / coaching)", `${HK.n.A1} / ${HK.n.A2} / ${HK.n.A3}`, `${H.n.A1} / ${H.n.A2} / ${H.n.A3}`, `${HO.n.A1} / ${HO.n.A2} / ${HO.n.A3}`, "Asumsi, lihat corong Bab 4.3"],
    ["Pendapatan tiket bersih", jt(HK.total), jt(H.total), jt(HO.total), "Setelah biaya platform 3,5 persen"],
    ["Biaya pilot penuh termasuk fee", jt(PT), jt(PT), jt(PT), "Bab 8"],
    ["Hasil Modernpreneur", jt(HK.rMp), jt(H.rMp), jt(HO.rMp), "Skema rekomendasi"],
    ["Hasil Sanggabiz", jt(HK.rSb), jt(H.rSb), jt(HO.rSb), "Dibanding tarif jasa penuh"],
  ], { firstBold: true, size: 16, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.LEFT] }),
  spacer(100),
  callout("YANG PERLU DIKETAHUI PIMPINAN", [
    `Pilot tidak menutup seluruh biayanya di enam bulan pertama pada ketiga skenario. Fase 1 adalah biaya validasi pasar, dengan selisih sekitar ${jt(F1T - H.r1)} bagi Modernpreneur pada skenario dasar. Fase 2 sendiri ${H.f2Pool < 0 ? "hampir impas" : "impas"} pada skenario dasar (${jt(H.f2Pool)}) dan menghasilkan ${jt(HO.f2Pool)} pada skenario optimis.`,
    `Tuas terbesar adalah harga dan jumlah peserta coaching. Satu kursi coaching pada harga opsi Rp 10 juta menambah sekitar ${jt(avg("A3") * (1 - PLATFORM))} pendapatan bersih, setara ${Math.round(avg("A3") / avg("A2"))} kursi workshop. Tabel kepekaan ada di Bab 9.3.`,
    "Risiko dibatasi dengan titik keputusan. Bila hasil Fase 1 di bawah ambang Bab 3.3, Fase 2 tidak dijalankan dan biaya Fase 2 tidak keluar.",
  ]),
  h3("Keputusan yang kami minta"),
  ...numList([
    "Persetujuan pilot dua fase dan skema kerja sama (Bab 9).",
    "Data pelanggan dan audiens sesuai daftar di Bab 4.4, dengan perjanjian kerahasiaan.",
    "Pilihan tema dan harga dari opsi di Bab 5, atau persetujuan agar pilihan diambil dari hasil survei minat.",
    "Tanggal Temu Audiens, usulan kami Sabtu 30 Januari 2027.",
  ]),
];

// ---------- Bab 1 ----------
const bab1 = [
  h1("1. Latar Belakang dan Tujuan"),
  h2("1.1 Hasil rapat 27 November 2026"),
  p("Rapat Sanggabiz dan Mas Putra pada Jumat 27 November 2026 menghasilkan gambaran berikut [1]."),
  table([2600, 7038], ["Hal", "Isi"], [
    ["Bisnis sekarang", "Lebih dari enam tahun menjual produk digital Islami, mayoritas kepada profesional Muslim. Pendapatan utama dari program high-ticket dan kursus online. Materi kursus disajikan lewat halaman berbasis Notion di platform sendiri"],
    ["Tema program", "Digital Monetization of Expertise: membantu orang yang punya keahlian menjadikannya penghasilan atau bisnis"],
    ["Sasaran peserta", "Profesional mid-career, freelancer, dan pemilik usaha yang sudah punya keahlian dan siap menjualnya"],
    ["Yang ingin dikembangkan", "Workshop dan coaching tatap muka berbayar. Akses komunitas alumni bisa menyusul, tetapi belum prioritas"],
    ["Kendala", "Audiens terbangun di kanal online. Audiens tersebar di Jabodetabek dan Jawa Barat. Belum ada tim dan mitra penyelenggara acara. Pemasaran acara offline perlu diperkuat"],
    ["Prioritas", "Kejelasan skema kerja sama, pembagian tanggung jawab, dan kesepakatan komersial. Komponen tambahan seperti admin komunitas masuk hitungan biaya"],
  ], { firstBold: true }),
  h2("1.2 Tujuan pilot"),
  p("Pilot ini menjawab satu pertanyaan bisnis: apakah audiens online Modernpreneur di Jakarta mau membayar untuk acara tatap muka, dan berapa yang bisa diubah menjadi pembeli coaching. Ukurannya:"),
  ...numList([
    "Tiga acara terselenggara di Jakarta antara Januari dan Juni 2027.",
    `Paling sedikit ${H.n.A1 + H.n.A2 + H.n.A3} transaksi tiket pada skenario dasar, dengan kehadiran peserta berbayar 85 persen atau lebih.`,
    "Data konversi nyata dari setiap kanal promosi: berapa orang melihat, mendaftar, membayar, dan hadir.",
    "Satu paket kerja yang bisa diulang: rundown, workbook, daftar vendor, templat promosi, dan prosedur hari-H.",
    "Rekomendasi tertulis untuk putaran berikutnya: ulang di Jakarta, naikkan harga atau kapasitas, atau buka kota kedua.",
  ]),
];

// ---------- Bab 2 ----------
const bab2 = [
  h1("2. Keadaan Lapangan"),
  h2("2.1 Audiens Modernpreneur"),
  p("Data Instagram @masputra.ip per 27 November 2026 mencatat 68.170 followers, dengan 67.796 akun terklasifikasi untuk demografi [2]. Inti audiens adalah usia produktif: 25-34 tahun 51,10 persen dan 35-44 tahun 22,87 persen."),
  img("grafik-usia-followers.png", 560, 260),
  caption("Gambar 1. Usia followers @masputra.ip"),
  p("Sebanyak 95,75 persen followers tinggal di Indonesia dan 96,43 persen memakai bahasa Indonesia. Jabodetabek menampung 11.073 akun, sekitar 16,3 persen, dengan Jakarta sendiri 5.763 akun."),
  img("grafik-wilayah-followers.png", 560, 250),
  caption("Gambar 2. Followers per wilayah"),
  table([3000, 6638], ["Ukuran", "Angka dan arti untuk acara offline"], [
    ["Gender", "Perempuan 28.243 akun (41,66 persen), laki-laki 23.859 (35,19 persen), sisanya tidak teridentifikasi. Acara perlu nyaman untuk peserta laki-laki dan perempuan, termasuk ruang salat dan jeda waktu salat"],
    ["Jam aktif", "Puncak setiap hari 18.00 - 21.00 WIB, rata-rata sekitar 22.000 followers aktif, tertinggi hari Selasa. Ini jam utama untuk unggahan promosi dan siaran langsung"],
    ["Jangkauan 28 hari", "164.149 views, 76,2 persen dari non-followers. Konten bersama @cindygesi pada 13 November 2026 mencapai 135.855 views. Kolaborasi dengan kreator lain terbukti menjangkau orang baru"],
    ["Pertumbuhan", "Net followers -155 dalam 28 hari dan 710 kunjungan profil. Jangkauan besar belum banyak berubah menjadi followers baru. Untuk acara berbayar, daftar kontak pelanggan lebih menentukan"],
    ["Profesi", "Instagram tidak menyediakan data profesi. Laporan Mas Putra memberi indikasi empat segmen: karyawan Muslim 25-40 tahun, profesional berpengalaman (coach, trainer, konsultan, freelancer), pasangan dan keluarga muda, dan early career 18-24 tahun. Ini indikasi, bukan data resmi"],
  ], { firstBold: true }),
  h2("2.2 Kenapa Jakarta lebih dulu"),
  ...numList([
    "**Massa audiens.** Jakarta 5.763 akun, Bekasi 1.672, Depok 1.621, Tangerang 1.034, Bogor 669, Cibinong 314. Bandung sebagai kota tunggal terbesar berikutnya 2.679 akun [2].",
    "**Pasar sasaran besar.** Penduduk DKI Jakarta 10,72 juta jiwa menurut SUPAS 2025 [3]. Penduduk usia 25-44 tahun sekitar 3,3 juta jiwa, hitungan kami dari tabel BPS DKI [4]. Sekitar 84 persen penduduk beragama Islam [5].",
    "**Daya beli tertinggi.** Rata-rata upah buruh DKI Rp 5.903.603 per bulan pada Agustus 2025, tertinggi di Indonesia [6]. UMP DKI 2026 Rp 5.729.876 [7]. Tiket Rp 1 juta setara sekitar 17 persen upah rata-rata itu.",
    "**Pekerja formal.** Dari 5,13 juta penduduk bekerja di DKI pada Agustus 2025, 63,37 persen bekerja di sektor formal [8]. Ini sejalan dengan segmen karyawan dan profesional di data audiens.",
    "**Tempat dan transportasi.** Pilihan tempat acara di Jakarta banyak dan harganya terbuka. Jaringan KRL dan MRT menghubungkan Bekasi, Depok, Tangerang, dan Bogor ke Jakarta, sehingga satu acara di Jakarta bisa melayani seluruh Jabodetabek.",
  ]),
  h2("2.3 Harga acara serupa di Jakarta"),
  p("Kami belum menemukan acara tatap muka dengan tema persis monetisasi keahlian untuk profesional Muslim di Jakarta yang mencantumkan harga terbuka. Pembanding terdekat membentuk tangga harga berikut [9]."),
  table([2100, 3900, 1900, 1738], ["Lapis", "Contoh", "Harga", "Format"], [
    ["Seminar dan festival", "Sekolah Seller Jakarta Pusat (50 kursi), KONEK 2025 Marketeers, Indonesia Summit 2026, Hijrahfest Ramadan 2025 dan 2026", "Rp 97 ribu - 350 ribu. Early bird lazim", "Setengah hari sampai dua hari"],
    ["Workshop sehari", "Remote Skills Academy offline workshop Jakarta", "Rp 599 ribu early bird, Rp 999 ribu normal", "Sehari"],
    ["Kelas coach, trainer, personal branding", "NCA NLP Coaching Workshop, Certrova Trainerpreneur, SITRA ITS Personal Branding Accelerator, Berkarya Training", "Rp 2,5 juta - 6,5 juta. NCA memakai tiga tingkat early bird", "8 jam sampai 3 hari"],
    ["Program premium", "Program NextLevel Train for Trainer, Smart Business Coach mentoring, private workshop iklan", "Rp 15 juta - 17 juta", "2 hari atau program bulanan"],
  ], { firstBold: true }),
  p("Tafsiran kami: Modernpreneur bisa menempatkan Temu Audiens di lapis seminar, workshop di lapis workshop sehari, dan coaching di antara lapis kelas coach dan program premium. Harga program high-ticket Modernpreneur yang sudah berjalan menjadi patokan terbaik untuk coaching. Angka itu belum kami terima: [ISI TIM: harga dan jumlah klien program high-ticket Modernpreneur].", { before: 100 }),
  h2("2.4 Belajar dari pemain lain"),
  table([2200, 4400, 3038], ["Pemain", "Yang mereka lakukan", "Pelajaran untuk pilot"], [
    ["Komunitas TDA", "Tumbuh lewat kopdar per wilayah. Kopdar TDA Balikpapan dihadiri sekitar 30 orang, pemateri dari anggota sendiri. 35.007 anggota di 102 daerah (data 2022) [10]", "Mulai dari pertemuan terbatas yang rutin di satu kota"],
    ["YukNgaji", "Kajian perdana di Makassar dihadiri 26 orang. Kini 33 regional dengan pusat kegiatan sendiri [11]", "Acara pertama tidak perlu besar. Yang penting berulang"],
    ["Hijrahfest", "Mulai 2018 di JCC, tiket Rp 80 - 85 ribu habis seminggu sebelum acara. Kini punya edisi Ramadan dan format ringkas Link Up! di Grand Slipi [12]", "Kalender Muslim (Ramadan) bisa jadi momen acara. Format ringkas menjaga hubungan di antara acara besar"],
    ["Satu Persen", "Membuat acara offline bersama komunitas lain dengan dukungan sponsor bank digital [13]", "Kemitraan komunitas dan sponsor menekan biaya dan menambah peserta"],
    ["KPMI Jakarta", "Seri acara pengusaha Muslim di hotel Jakarta Selatan, didukung Bank Syariah Indonesia [14]", "Sponsor syariah relevan untuk audiens Mas Putra"],
    ["RevoU", "Short course offline 1 - 2 hari, semua di satu lokasi coworking di Jakarta [15]", "Satu tempat tetap memudahkan peserta dan menekan biaya pencarian tempat"],
  ], { firstBold: true }),
  p("Pola yang sama muncul berulang: satu kota, acara terbatas yang rutin, harga berjenjang dengan early bird, dan mitra komunitas. Kami menjadikan pola ini standar kerja Sanggabiz untuk membuka pasar offline (Bab 3).", { before: 100 }),
  h2("2.5 Yang belum kita ketahui"),
  ...numList([
    "Berapa pelanggan Modernpreneur yang tinggal di Jabodetabek, dan berapa ukuran daftar WhatsApp dan email.",
    "Harga dan tingkat penjualan program high-ticket yang sudah berjalan.",
    "Profesi dan penghasilan audiens. Data Instagram tidak memuatnya.",
    "Tema dan format yang paling diminati untuk acara tatap muka.",
    "Angka konversi dari followers ke pembeli tiket di Indonesia. Patokan yang ada berasal dari vendor global dan blog, sehingga kami memakainya sebagai asumsi.",
  ]),
  p("Kelima hal ini dijawab di Fase 1 lewat data Modernpreneur dan survei minat, sebelum biaya terbesar keluar."),
];

// ---------- Bab 3 ----------
const bab3 = [
  h1("3. Strategi Masuk Pasar Offline Jakarta"),
  h2("3.1 Tujuh prinsip"),
  p("Prinsip berikut adalah standar kerja Sanggabiz untuk membuka pasar offline di satu kota, disusun dari pola di Bab 2.4 dan pengalaman kami menyelenggarakan pelatihan tatap muka."),
  table([600, 2700, 6338], ["No", "Prinsip", "Penerapan di pilot ini"], [
    ["1", "Satu kota dulu", "Jakarta saja selama pilot. Kota kedua dibahas setelah evaluasi Juli 2027"],
    ["2", "Validasi sebelum sewa besar", "Survei minat dan Temu Audiens 60 kursi sebelum workshop dan coaching. Uang muka tempat sekecil mungkin"],
    ["3", "Tangga acara", "Temu Audiens Rp 199 - 299 ribu, lalu workshop sehari, lalu coaching kelompok. Setiap acara menawarkan acara berikutnya"],
    ["4", "Jual ke daftar sendiri dulu", "Urutan kanal: pelanggan lama, followers Jabodetabek, kolaborasi kreator dan komunitas, lalu iklan berbayar"],
    ["5", "Tempat dan waktu mengikuti peserta", "Hari Sabtu, satu tempat tetap di Jakarta Selatan, jadwal menghindari Ramadan dan libur Idul Fitri, jeda salat tercantum di rundown"],
    ["6", "Angka keputusan ditulis sebelum mulai", "Titik impas dan ambang lanjut di Bab 3.3 disepakati sebelum promosi dibuka"],
    ["7", "Setiap acara menghasilkan data", "Sumber pendaftar, kehadiran, survei, dan penjualan lanjutan dicatat di satu lembar data milik Modernpreneur"],
  ], { firstBold: false, align: [AlignmentType.CENTER] }),
  h2("3.2 Tangga acara"),
  table([1800, 2700, 1500, 1700, 1938], ["Acara", "Isi", "Kapasitas", "Harga (opsi tengah)", "Fungsi bisnis"], [
    ["1. Temu Audiens", "Sabtu siang, sekitar 4 jam. Paparan Mas Putra, latihan singkat memetakan keahlian, tanya jawab, temu sesama peserta", "60 orang", `Early bird ${fmt(HARGA.A1.eb)}, normal ${fmt(HARGA.A1.normal)}`, "Menguji minat, membangun daftar pembeli offline, menjual workshop"],
    ["2. Workshop sehari", "Sabtu 08.30 - 16.30. Peserta pulang membawa penawaran berbayar pertama yang siap diuji", "40 orang", `Early bird ${fmt(HARGA.A2.eb)}, normal ${fmt(HARGA.A2.normal)}`, "Pendapatan dan seleksi calon peserta coaching"],
    ["3. Coaching kelompok", "Tiga pertemuan Sabtu, ditambah pendampingan grup 6 minggu", "12 orang", `Early bird ${fmt(HARGA.A3.eb)}, normal ${fmt(HARGA.A3.normal)}`, "Sumber laba utama. Patokan harga mengikuti program high-ticket yang sudah ada"],
  ], { firstBold: true }),
  h2("3.3 Dua fase dan titik keputusan"),
  p("Pilot dibagi dua supaya biaya terbesar baru keluar setelah ada bukti. Rapat keputusan diadakan pada pekan pertama Februari 2027, setelah Temu Audiens dan sebelum Ramadan."),
  table([3200, 2146, 2146, 2146], ["Ukuran Fase 1", "Lanjut ke Fase 2", "Lanjut dengan perubahan", "Berhenti atau ubah tema"], [
    ["Tiket Temu Audiens terjual", "50 atau lebih", "35 - 49", "Di bawah 35"],
    ["Kehadiran peserta berbayar", "85 persen atau lebih", "70 - 84 persen", "Di bawah 70 persen"],
    ["Peserta yang mendaftar daftar tunggu workshop", "40 persen atau lebih dari peserta hadir", "20 - 39 persen", "Di bawah 20 persen"],
    ["Kepuasan peserta (skala 1 - 5)", "4,5 atau lebih", "4,0 - 4,4", "Di bawah 4,0"],
    ["Responden survei yang bersedia membayar Rp 750 ribu atau lebih untuk workshop", "30 persen atau lebih", "15 - 29 persen", "Di bawah 15 persen"],
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.CENTER] }),
  p("Ambang di atas adalah usulan awal kami dan disepakati bersama sebelum promosi Fase 1 dibuka.", { before: 80, run: { color: MUTED, size: 17 } }),
];

// ---------- Bab 4 ----------
const bab4 = [
  h1("4. Strategi Pemasaran Berbasis Data"),
  h2("4.1 Segmen sasaran dan pesan"),
  p("Segmen di bawah memakai indikasi dari laporan audiens Mas Putra [2]. Setelah data pelanggan diterima, segmen dihitung ulang dengan angka nyata."),
  table([2300, 2300, 3000, 2038], ["Segmen (indikasi)", "Dasar data", "Pesan utama", "Acara yang paling cocok"], [
    ["Karyawan Muslim 25 - 40 tahun", "Usia 25-34 tahun 51,10 persen. Responsif pada konten Kerja Berkah dan penghasilan tambahan", "Keahlian dari pekerjaan sekarang bisa jadi penghasilan tambahan yang halal dan tertata", "Temu Audiens, workshop"],
    ["Profesional berpengalaman: coach, trainer, konsultan, freelancer", "Mengikuti konten Modernpreneur dan topik expertise menjadi bisnis", "Ubah layanan per jam menjadi program bernilai tinggi", "Workshop, coaching"],
    ["Pemilik usaha", "Disebut di MoM sebagai sasaran program", "Keahlian pemilik usaha bisa dijual terpisah dari bisnis utamanya", "Workshop, coaching"],
    ["Pasangan dan keluarga muda", "Followers perempuan 41,66 persen, konten keluarga berkinerja tinggi", "Penghasilan dari keahlian yang bisa diatur bersama keluarga", "Temu Audiens"],
  ], { firstBold: true }),
  h2("4.2 Kanal dan jadwal promosi"),
  table([2600, 4400, 2638], ["Kanal", "Yang dilakukan", "Penanggung jawab"], [
    ["Pelanggan lama (WhatsApp, email)", "Undangan pertama dan harga early bird khusus, 4 minggu sebelum acara", "Modernpreneur mengirim, Sanggabiz menyiapkan pesan dan mencatat respons"],
    ["Instagram @masputra.ip", "Unggahan dan siaran langsung pada 18.00 - 21.00 WIB. Pengumuman kota Jakarta secara terbuka", "Mas Putra tampil, Sanggabiz menyiapkan desain dan jadwal"],
    ["Kolaborasi kreator", "Satu konten kolaborasi per acara. Kolaborasi 13 November 2026 menjangkau 135.855 views", "Modernpreneur memilih kreator, Sanggabiz mengatur produksi"],
    ["Komunitas dan masjid kantor", "Kemitraan dengan 10 komunitas profesional, komunitas wirausaha Muslim, dan pengurus masjid kantor di Jakarta: kuota diskon kelompok dan materi undangan", "Sanggabiz"],
    ["Iklan Meta", `Menjangkau ulang orang yang pernah berinteraksi dengan akun Mas Putra dan pengunjung halaman pendaftaran, wilayah Jabodetabek. Dana ${fmt(2000000)} untuk Temu Audiens dan ${fmt(4000000)} untuk workshop`, "Sanggabiz"],
    ["Referral peserta", "Peserta yang sudah membayar mendapat tautan ajak teman dengan potongan", "Sanggabiz"],
  ], { firstBold: true }),
  p(`Dengan CPM iklan Meta di Indonesia sekitar Rp 27 ribu per 1.000 tayangan dan CPC sekitar Rp 1.700 per klik [16], dana ${fmt(2000000)} setara sekitar 73 ribu tayangan atau 1.170 klik. Angka ini rata-rata pasar dan bisa berbeda untuk akun Mas Putra.`, { before: 100 }),
  p("Hampir separuh pendaftaran acara terjadi dalam tujuh hari terakhir sebelum acara [17]. Promosi dibuka 5 - 6 minggu sebelum acara, dengan dorongan terakhir di minggu terakhir. Ketersediaan kursi dan arus kas memperhitungkan pola ini."),
  h2("4.3 Corong penjualan (asumsi)"),
  p("Angka di tabel ini asumsi kami untuk skenario dasar, disusun dari patokan konversi pada sumber [18] dan [19]. Angka diganti setelah data Modernpreneur dan hasil Temu Audiens tersedia."),
  table([2300, 2600, 2400, 2338], ["Acara", "Sumber calon peserta", "Asumsi konversi", "Target dasar"], [
    ["Temu Audiens", "11.073 followers Jabodetabek dan pelanggan lama", "0,45 persen followers Jabodetabek membeli tiket. Patokan vendor untuk media sosial organik 1 - 3 persen [18], kami pakai jauh di bawahnya", `${H.n.A1} tiket`],
    ["Workshop sehari", "Peserta Temu Audiens yang hadir, daftar tunggu, iklan", "30 persen dari sekitar 42 peserta hadir (13 orang), ditambah 17 dari daftar dan iklan", `${H.n.A2} tiket`],
    ["Coaching kelompok", "Peserta Temu Audiens dan workshop yang hadir (sekitar 68 orang)", "10 persen membeli. Patokan penawaran high-ticket kepada peserta yang hadir 5 - 15 persen [19]", `${H.n.A3} kursi`],
  ], { firstBold: true }),
  h2("4.4 Data yang kami minta dari Modernpreneur"),
  p("Sesuai catatan rapat, strategi pemasaran yang terarah butuh data yang lebih rinci daripada data Instagram. Data diserahkan setelah perjanjian kerahasiaan ditandatangani dan diolah sesuai Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi [20]."),
  table([600, 3300, 3400, 2338], ["No", "Data", "Untuk apa", "Bentuk"], [
    ["1", "Daftar pelanggan: kota, produk yang dibeli, tanggal, nilai transaksi", "Menghitung pembeli nyata di Jabodetabek dan nilai belanja rata-rata", "Ekspor tabel. Nama dan kontak boleh disamarkan"],
    ["2", "Ukuran daftar WhatsApp dan email, tingkat buka dan balas", "Memperkirakan penjualan dari daftar sendiri", "Angka ringkas"],
    ["3", "Harga, jumlah klien, dan cara jual program high-ticket", "Menentukan harga coaching dan target konversi", "Angka ringkas"],
    ["4", "Riwayat webinar atau kelas online: pendaftar, hadir, membeli", "Menghitung konversi dari data Modernpreneur sendiri", "Angka per acara"],
    ["5", "Insight Instagram 90 hari per unggahan dan per Story, termasuk klik tautan", "Memilih tema dan format konten promosi", "Ekspor dari Meta Business Suite"],
    ["6", "Testimoni dan hasil klien, termasuk izin publikasi", "Bahan promosi dan bukti sosial", "Teks, foto, atau video"],
    ["7", "Akses survei: izin menyebar formulir survei minat ke pelanggan dan followers", "Memilih tema, harga, hari, dan jam", "Formulir disiapkan Sanggabiz"],
  ], { align: [AlignmentType.CENTER] }),
];

// ---------- Bab 5 ----------
const bab5 = [
  h1("5. Opsi Program: Format dan Tema"),
  p("Tema dan format di bab ini belum diuji ke audiens, sehingga ditulis sebagai opsi. Pilihan akhir diambil dari survei minat di Fase 1 dan persetujuan Mas Putra."),
  h2("5.1 Opsi format"),
  table([2300, 3500, 1900, 1938], ["Format", "Bentuk", "Status di pilot", "Catatan"], [
    ["Temu Audiens", "Sabtu siang sekitar 4 jam, 60 orang", "Dipakai di Fase 1", "Pintu masuk dan uji minat"],
    ["Workshop sehari", "Sabtu 08.30 - 16.30, 40 orang", "Dipakai di Fase 2", "Produk inti"],
    ["Coaching kelompok", "Tiga pertemuan Sabtu dan pendampingan grup 6 minggu, 12 orang", "Dipakai di Fase 2", "Sumber laba utama"],
    ["Kelas malam hari kerja", "19.00 - 21.00 WIB sesuai jam aktif audiens, 20 - 30 orang", "Opsi putaran berikutnya", "Cocok bila survei menunjukkan Sabtu sulit bagi karyawan"],
    ["Kelas untuk kantor", "Program internal untuk karyawan Muslim di perusahaan, misalnya lewat pengurus masjid kantor", "Opsi putaran berikutnya", "Dijual lewat jaringan klien korporat Sanggabiz. [ISI TIM: daftar klien korporat yang bisa didekati]"],
  ], { firstBold: true }),
  h2("5.2 Opsi tema"),
  table([600, 2900, 3400, 2738], ["No", "Tema (judul kerja)", "Hasil untuk peserta", "Segmen dan acara"], [
    ["1", "Peta Keahlian: dari pengalaman kerja ke penawaran berbayar", "Daftar keahlian yang bisa dijual, satu masalah pasar, dan draf penawaran", "Semua segmen. Temu Audiens dan workshop"],
    ["2", "Personal branding profesional Muslim", "Profil dan rencana konten 30 hari di Instagram atau LinkedIn", "Karyawan dan profesional. Workshop"],
    ["3", "Produk digital pertama dari keahlian", "Rancangan satu produk digital, harga, dan halaman jual", "Profesional dan freelancer. Workshop"],
    ["4", "Menjual layanan konsultasi dan coaching bernilai tinggi", "Paket layanan, harga, dan alur percakapan penjualan", "Profesional berpengalaman dan pemilik usaha. Coaching"],
    ["5", "Kerja Berkah: produktivitas dan karier karyawan Muslim", "Rencana kerja mingguan dan target karier", "Karyawan. Temu Audiens atau kelas untuk kantor"],
  ], { align: [AlignmentType.CENTER] }),
  h2("5.3 Metode belajar"),
  p("Peserta adalah orang dewasa yang belajar dari pengalaman sendiri, sehingga workshop memakai prinsip andragogi: peserta mengerjakan kasus miliknya, fasilitator memandu [21]. Tujuan tiap sesi ditulis dengan kata kerja Taksonomi Bloom revisi supaya hasilnya bisa diukur [22]. Evaluasi memakai empat level Kirkpatrick: reaksi, pembelajaran, perilaku, dan dampak (Bab 10.1) [23]. Alur penyiapan program mengikuti ADDIE: analisis data, desain, pengembangan workbook, pelaksanaan, evaluasi [24]."),
  h2("5.4 Contoh rundown workshop sehari"),
  p("Contoh ini memakai tema 1. Silabus lengkap per sesi disusun setelah tema dipilih, pada tahap desain program.", { after: 80 }),
  table([1500, 3000, 3200, 1938], ["Waktu", "Sesi", "Yang dikerjakan peserta", "Output"], [
    ["08.30 - 09.00", "Registrasi", "Daftar ulang, mengisi pre-test singkat 5 butir", "Data awal peserta"],
    ["09.00 - 10.30", "Sesi 1. Memetakan keahlian", "Mengidentifikasi 10 keahlian dari riwayat kerja, memilih 3 yang paling dicari pasar", "Lembar peta keahlian"],
    ["10.30 - 10.45", "Rehat kopi", "", ""],
    ["10.45 - 12.00", "Sesi 2. Merumuskan penawaran", "Menulis sasaran, masalah, hasil yang dijanjikan, dan harga untuk satu penawaran", "Draf penawaran"],
    ["12.00 - 13.00", "Salat zuhur dan makan siang", "", ""],
    ["13.00 - 14.30", "Sesi 3. Menyusun halaman penawaran dan tiga konten pertama", "Menyusun halaman jual sederhana dan tiga ide konten dari templat", "Halaman penawaran, rencana konten"],
    ["14.30 - 15.00", "Salat asar dan rehat kopi", "", ""],
    ["15.00 - 16.00", "Sesi 4. Uji penawaran berpasangan", "Mempresentasikan penawaran 3 menit ke pasangan, menerima umpan balik dengan lembar nilai", "Penawaran yang sudah diperbaiki"],
    ["16.00 - 16.30", "Rencana 30 hari dan penutup", "Menulis tiga langkah 30 hari, post-test, survei kepuasan, informasi program coaching", "Rencana 30 hari"],
  ], { firstBold: true }),
];

// ---------- Bab 6 ----------
const bab6 = [
  h1("6. Proses Kerja dan Pembagian Peran"),
  p("Proposal dan anggaran disusun dari proses kerja program. Setiap baris anggaran di Bab 8 berasal dari salah satu tahap di bawah."),
  table([2300, 3800, 3538], ["Tahap", "Modernpreneur", "Sanggabiz"], [
    ["1. Pendataan dan segmentasi", "Menyerahkan data sesuai Bab 4.4, memberi izin survei", "Menganalisis data, menyusun dan menyebar survei, wawancara 10 pelanggan, laporan segmen"],
    ["2. Desain program dan penawaran", "Menyusun materi, menyetujui tema, harga, dan alur", "Menyusun alur acara, rundown, workbook, halaman pendaftaran, instrumen tes dan survei"],
    ["3. Pemasaran dan penjualan", "Tampil di konten dan siaran langsung, mengirim undangan ke pelanggan lama, memegang akun penjualan tiket dan rekening penerima", "Rencana promosi, desain konten, iklan, admin WhatsApp, kemitraan komunitas, laporan penjualan mingguan"],
    ["4. Teknis acara", "Mas Putra sebagai pembicara dan coach", "Tempat, vendor, konsumsi, cetak, kru, MC, dokumentasi, registrasi, prosedur hari-H"],
    ["5. Tindak lanjut dan monev", "Menyampaikan penawaran program berikutnya, melatih di sesi coaching", "Survei kepuasan, pre-test dan post-test, rekap data, admin grup pendampingan"],
    ["6. Laporan", "Mengambil keputusan putaran berikutnya", "Laporan Fase 1, laporan pilot, dan rekomendasi"],
  ], { firstBold: true }),
  h2("6.1 Tim Sanggabiz"),
  table([2600, 4400, 2638], ["Peran", "Tugas", "Waktu"], [
    ["Manajer proyek", "Penanggung jawab tunggal, rapat mingguan dengan Modernpreneur, keputusan hari-H", "1,2 orang-bulan selama pilot"],
    ["Spesialis iklan dan analitik", "Iklan Meta, pelacakan sumber pendaftar, laporan mingguan", "4 bulan aktif"],
    ["Desainer konten", "Desain statis dan video pendek dari bahan Mas Putra", "Per acara"],
    ["Admin penjualan", "Menjawab WhatsApp, konfirmasi pembayaran, pengingat hadir", "1,5 orang-bulan selama pilot"],
    ["Kru hari-H", "Registrasi, logistik, operator, pendamping peserta", "15 orang-hari"],
  ], { firstBold: true }),
  p("Nama dan pengalaman anggota tim: [ISI TIM: nama, peran, dan pengalaman acara offline anggota tim].", { before: 80 }),
];

// ---------- Bab 7 ----------
function gantt() {
  const cols = ["Des", "Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul"];
  const rows = [
    ["Kesepakatan, perjanjian kerahasiaan, serah data", [0]],
    ["Analisis data, survei minat, wawancara pelanggan", [0, 1]],
    ["Promosi dan penjualan Temu Audiens (60 kursi)", [1]],
    ["Temu Audiens, Sabtu 30 Januari 2027", [1]],
    ["Rapat keputusan Fase 2", [2]],
    ["Desain workshop dan coaching, workbook", [2, 3]],
    ["Promosi dan presale workshop (Ramadan dan Syawal)", [2, 3, 4]],
    ["Workshop sehari, Sabtu 24 April 2027 (40 kursi)", [4]],
    ["Penjualan coaching kelompok (12 kursi)", [4]],
    ["Coaching: 22 Mei, 5 Juni, 19 Juni 2027", [5, 6]],
    ["Pendampingan grup 6 minggu", [5, 6]],
    ["Laporan pilot dan rekomendasi", [6, 7]],
  ];
  const wNo = 450, wAct = 4400, wC = Math.floor((W - wNo - wAct) / cols.length);
  const widths = [wNo, wAct, ...cols.map(() => wC)];
  const total = widths.reduce((a, b) => a + b, 0);
  const head = new TableRow({ tableHeader: true, children: ["No", "Tahapan kegiatan", ...cols].map((t, i) => cell(t, widths[i], { fill: LIGHT, bold: true, size: 14, align: i === 1 ? AlignmentType.LEFT : AlignmentType.CENTER })) });
  const body = rows.map(([name, on], ri) => new TableRow({ cantSplit: true, children: [
    cell(String(ri + 1), wNo, { align: AlignmentType.CENTER, size: 15 }),
    cell(name, wAct, { size: 15 }),
    ...cols.map((_, ci) => on.includes(ci)
      ? cell("V", wC, { fill: NAVY, color: "FFFFFF", bold: true, align: AlignmentType.CENTER, size: 15 })
      : cell("", wC)),
  ] }));
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}
const bab7 = [
  h1("7. Tempat dan Jadwal"),
  h2("7.1 Tempat"),
  table([2600, 7038], ["Hal", "Keterangan"], [
    ["Nama", "Sofyan Hotel Tebet"],
    ["Alamat", "Jl. Dr. Soepomo SH No. 23, Tebet, Jakarta Selatan"],
    ["Ruang", "[ISI TIM: nama ruang, ukuran (panjang x lebar), kapasitas susunan kelas dan meja bundar]"],
    ["Paket", "Setengah hari 6 jam: 1 rehat kopi dan 1 makan, Rp 250.000 per orang. Sehari penuh 8 jam: 2 rehat kopi dan 1 makan, Rp 350.000 per orang [25]"],
    ["Alasan dipilih", "Harga paket di tengah rentang hotel Jakarta yang kami temukan (Rp 250.000 - 400.000 untuk setengah hari) [25]. Lokasi di Jakarta Selatan dapat dijangkau dari Bekasi, Depok, dan Bogor. Satu tempat untuk ketiga acara memudahkan peserta"],
    ["Status harga", "Harga dari halaman paket yang tidak bertanggal. [ISI TIM: minta penawaran tertulis untuk Januari, April, Mei, dan Juni 2027]"],
    ["Ruang salat dan akses", "[ISI TIM: cek musala, akses kursi roda, dan jarak dari stasiun KRL terdekat]"],
  ], { firstBold: true }),
  h2("7.2 Jadwal"),
  p("Jadwal menghindari Ramadan 1448 H, yang menurut perkiraan dimulai 8 Februari 2027, dan libur Idul Fitri sekitar 10 - 12 Maret 2027. Coaching menghindari Idul Adha sekitar 17 Mei 2027 [26]. Tanggal resmi menunggu sidang isbat."),
  gantt(),
];

// ---------- Bab 8 ----------
function anggaran(rows, judul) {
  const widths = [500, 4038, 800, 1300, 1500, 1500];
  const out = [];
  let tahap = null, no = 0;
  for (const r of rows) {
    if (r[0] !== tahap) { tahap = r[0]; out.push({ group: tahap }); }
    no += 1;
    out.push([String(no), r[1] + (r[5] === "L" ? "" : ""), String(r[2]).replace(".", ","), r[3], rp(r[4]), rp(r[2] * r[4])]);
  }
  const D = rows.reduce((a, r) => a + r[2] * r[4], 0);
  out.push({ total: "Jumlah biaya langsung acara dan jasa tim", value: rp(D) });
  out.push({ total: "Fee 10 persen", value: rp(D * FEE) });
  out.push({ total: `Total ${judul}`, value: rp(D * (1 + FEE)), fill: "DCE6F2" });
  return table(widths, ["No", "Uraian", "Vol", "Satuan", "Harga satuan (Rp)", "Jumlah (Rp)"], out,
    { size: 15, align: [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] });
}
const bab8 = [
  h1("8. Anggaran"),
  p("Anggaran disusun per tahap proses kerja (Bab 6). Setiap komponen ditulis dengan volume dan harga satuan. Harga personel dan perlengkapan mengikuti standar harga Sanggabiz. Harga tempat, katering, iklan, dan pendukung acara Jakarta diambil dari sumber publik di Lampiran A dan akan dikunci dengan penawaran tertulis. Keuntungan Sanggabiz hanya lewat baris fee 10 persen."),
  table([4800, 2419, 2419], ["Ringkasan", "Fase 1", "Fase 2"], [
    ["Biaya langsung acara (tempat, konsumsi, cetak, iklan, dokumentasi)", rp(F1L), rp(F2L)],
    ["Jasa tim Sanggabiz", rp(F1J), rp(F2J)],
    ["Fee 10 persen", rp(F1D * FEE), rp(F2D * FEE)],
    [{ text: "Total per fase", bold: true }, { text: rp(F1T), bold: true }, { text: rp(F2T), bold: true }],
    [{ text: "Total pilot", bold: true }, { text: rp(PT), bold: true }, ""],
  ], { firstBold: false, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p("Pajak: [ISI TIM: tulis \"sudah termasuk pajak\" atau tambah baris PPN sesuai status PKP Sanggabiz]. Biaya platform tiket (Loket 3,5 persen termasuk PPN [27]) tidak masuk anggaran karena langsung dipotong dari pendapatan tiket.", { before: 100, run: { size: 17 } }),
  h2("8.1 Fase 1: validasi dan Temu Audiens"),
  anggaran(FASE1, "Fase 1"),
  h2("8.2 Fase 2: workshop dan coaching"),
  anggaran(FASE2, "Fase 2"),
  h3("Dasar hitung"),
  ...numList([
    "Konsumsi dan paket meeting dihitung untuk peserta ditambah tim dan cadangan: 70 orang untuk Temu Audiens 60 kursi, 50 orang untuk workshop 40 kursi, 15 orang per pertemuan coaching 12 kursi.",
    "Admin penjualan dihitung dari UMP DKI 2026 Rp 5.729.876 [7], dibulatkan ke Rp 6.000.000 per orang-bulan.",
    "Kru hari-H Rp 350.000 per orang-hari. Pembanding pasar Jakarta Rp 300.000 - 700.000 untuk usher seminar [28].",
    "MC Rp 1.500.000 per acara, sama dengan tarif awal paket MC dua jam di Jakarta [28].",
    "Dokumentasi foto 4 jam Rp 1.500.000, dalam rentang tarif fotografer acara Jakarta Rp 750.000 - 2.400.000 [28].",
    "Dana iklan dibayarkan ke Meta apa adanya dan dilaporkan dengan bukti tagihan.",
    "Honor Mas Putra sebagai pembicara dan coach tidak masuk anggaran karena pendapatan tiket menjadi milik Modernpreneur.",
  ]),
];

// ---------- Bab 9 ----------
const skemaRow = (s) => [s, jt(hasil[s].total), jt(hasil[s].aMp), jt(hasil[s].aSb), jt(hasil[s].rMp), jt(hasil[s].rSb)];
const bab9 = [
  h1("9. Proyeksi Pendapatan dan Skema Kerja Sama"),
  h2("9.1 Pendapatan per skenario"),
  p(`Harga rata-rata dihitung dengan asumsi separuh pembeli memakai harga early bird. Pendapatan bersih sudah dipotong biaya platform 3,5 persen.`),
  table([2300, 1500, 1500, 1500, 1400, 1438], ["Acara", "Harga rata-rata", "Konservatif", "Dasar", "Optimis", "Impas biaya langsung"], [
    ["Temu Audiens", rp(avg("A1")), `${HK.n.A1} orang, ${jt(bersih("A1", HK.n.A1))}`, `${H.n.A1} orang, ${jt(bersih("A1", H.n.A1))}`, `${HO.n.A1} orang, ${jt(bersih("A1", HO.n.A1))}`, `${BE.A1} orang, melebihi kapasitas`],
    ["Workshop sehari", rp(avg("A2")), `${HK.n.A2} orang, ${jt(bersih("A2", HK.n.A2))}`, `${H.n.A2} orang, ${jt(bersih("A2", H.n.A2))}`, `${HO.n.A2} orang, ${jt(bersih("A2", HO.n.A2))}`, `${BE.A2} orang`],
    ["Coaching kelompok", rp(avg("A3")), `${HK.n.A3} orang, ${jt(bersih("A3", HK.n.A3))}`, `${H.n.A3} orang, ${jt(bersih("A3", H.n.A3))}`, `${HO.n.A3} orang, ${jt(bersih("A3", HO.n.A3))}`, `${BE.A3} orang`],
    [{ text: "Total pendapatan bersih", bold: true }, "", { text: jt(HK.total), bold: true }, { text: jt(H.total), bold: true }, { text: jt(HO.total), bold: true }, ""],
  ], { firstBold: true, size: 15, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p(`Temu Audiens tidak menutup biaya langsungnya sendiri, walaupun kursi penuh. Selisihnya (${jt(L_A1 - bersih("A1", H.n.A1))} pada skenario dasar) adalah biaya mendapatkan pembeli offline pertama dan daftar calon peserta workshop. Selisih ini bisa ditekan dengan sponsor atau mitra komunitas yang menanggung konsumsi, seperti pola Satu Persen dan KPMI di Bab 2.4.`, { before: 100 }),
  h2("9.2 Dua skema kerja sama"),
  table([2000, 3819, 3819], ["Hal", "Skema A: jasa penuh", "Skema B: berbagi risiko (rekomendasi untuk Fase 2)"], [
    ["Pendapatan tiket", "Seluruhnya milik Modernpreneur", "Masuk ke rekening Modernpreneur"],
    ["Biaya langsung acara", "Dibayar Modernpreneur", "Dibayar dari pendapatan tiket. Modernpreneur menalangi uang muka tempat"],
    ["Jasa tim Sanggabiz", "Dibayar penuh ditambah fee 10 persen", `60 persen dibayar sebagai biaya tetap (${fmt(0.6 * F2J)}). 40 persen sisanya investasi Sanggabiz`],
    ["Laba", "Seluruhnya milik Modernpreneur", "Laba setelah biaya langsung dan biaya tetap dibagi 50 persen Modernpreneur, 50 persen Sanggabiz"],
    ["Risiko Modernpreneur", "Menanggung seluruh selisih bila penjualan rendah", "Menanggung biaya langsung dan biaya tetap bila penjualan rendah"],
    ["Risiko Sanggabiz", "Hanya risiko pelaksanaan", "Kehilangan 40 persen nilai jasa tim bila tidak ada laba"],
    ["Cocok bila", "Modernpreneur ingin seluruh laba dan siap menanggung biaya", "Kedua pihak ingin pembagian risiko yang setara dan dorongan yang sama untuk menjual"],
  ], { firstBold: true }),
  p("Fase 1 kami usulkan memakai skema A karena nilainya terbatas dan hasil utamanya data untuk keputusan bersama. Skema B dipakai di Fase 2, saat penjualan menjadi pekerjaan utama dan kedua pihak sama-sama diuntungkan bila kursi terisi.", { before: 100 }),
  h3("Hasil tiap pihak"),
  p("Hasil Sanggabiz dihitung terhadap tarif jasa penuh. Angka negatif bagi Sanggabiz berarti sebagian waktu tim tidak terbayar.", { after: 80 }),
  table([1600, 1700, 1600, 1600, 1600, 1538], ["Skenario", "Pendapatan bersih", "Skema A: Modernpreneur", "Skema A: Sanggabiz (fee)", "Rekomendasi: Modernpreneur", "Rekomendasi: Sanggabiz"], [
    skemaRow("Konservatif"), skemaRow("Dasar"), skemaRow("Optimis"),
  ], { firstBold: true, size: 15, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p(`Fase 2 sendiri, sebelum dibagi, menghasilkan ${jt(HK.f2Pool)} (konservatif), ${jt(H.f2Pool)} (dasar), dan ${jt(HO.f2Pool)} (optimis) setelah biaya langsung dan jasa tim penuh. Artinya Fase 2 skenario dasar hampir impas. Sebagian besar selisih pilot berasal dari Fase 1.`, { before: 100 }),
  h2("9.3 Kepekaan terhadap harga coaching"),
  p("Tabel ini menunjukkan hasil pilot sebelum dibagi (pendapatan bersih dikurangi seluruh anggaran termasuk fee), dengan Temu Audiens dan workshop pada skenario dasar. Harga rata-rata coaching dihitung 90 persen dari harga normal karena sebagian pembeli memakai early bird.", { after: 80 }),
  table([2638, 2333, 2333, 2334], ["Harga normal coaching", ...KEPEKAAN_N.map((n) => `${n} peserta`)],
    KEPEKAAN_HARGA.map((h) => [fmt(h), ...KEPEKAAN_N.map((n) => jt(kepekaan(h, n)))]),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p(`Dengan harga normal Rp 15 juta, pilot menutup seluruh biayanya mulai ${impas(15000000)} peserta coaching. Dengan harga Rp 10 juta, kapasitas 12 kursi ${impas(10000000) > 12 ? "belum cukup" : "cukup"} untuk menutup seluruh biaya pilot. Rp 15 juta berada di lapis program premium pasar Jakarta (Bab 2.3). Karena itu harga program high-ticket Modernpreneur yang sudah berjalan adalah data paling penting yang kami minta.`, { before: 100 }),
  h2("9.4 Putaran berikutnya"),
  p("Pekerjaan sekali jalan tidak diulang di putaran kedua: analisis data dan segmentasi, penyusunan dua workbook, dan sebagian rancangan acara. Nilainya sekitar Rp 13,25 juta sebelum fee: analisis dan survei Rp 4,5 juta, dua workbook Rp 6 juta, dan separuh biaya rancangan acara Rp 2,75 juta. Daftar pembeli offline dari pilot juga menurunkan kebutuhan iklan. Anggaran putaran kedua disusun dari data aktual pilot."),
];

// ---------- Bab 10 ----------
const bab10 = [
  h1("10. Ukuran Keberhasilan dan Risiko"),
  h2("10.1 Ukuran keberhasilan"),
  table([2300, 3800, 3538], ["Level", "Ukuran", "Cara mengukur"], [
    ["Reaksi (Kirkpatrick 1)", "Kepuasan peserta 4,5 dari 5 atau lebih", "Survei di akhir setiap acara"],
    ["Pembelajaran (Kirkpatrick 2)", "Skor post-test naik dibanding pre-test. 90 persen peserta workshop menyelesaikan draf penawaran", "Pre-test dan post-test 5 butir, pemeriksaan workbook"],
    ["Perilaku (Kirkpatrick 3)", "30 persen peserta workshop meluncurkan penawaran pertama dalam 30 hari", "Survei 30 hari lewat WhatsApp"],
    ["Dampak (Kirkpatrick 4)", "Penjualan coaching sesuai skenario. Peserta coaching mendapat klien pertama", "Data penjualan dan laporan peserta coaching"],
    ["Bisnis pilot", "Tiket terjual, kehadiran, biaya per pembeli, konversi antaracara", "Laporan penjualan mingguan dan laporan pilot"],
  ], { firstBold: true }),
  h2("10.2 Risiko dan cara menanganinya"),
  table([2900, 1300, 5438], ["Risiko", "Peluang", "Penanganan"], [
    ["Tiket Temu Audiens tidak terjual sesuai target", "Sedang", "Penjualan dibuka ke pelanggan lama lebih dulu. Pada H-14, bila di bawah 40 persen titik impas, ruang dikecilkan atau acara dipindah tanggal sesuai kebijakan hotel"],
    ["Peserta tidak hadir", "Sedang", "Tiket berbayar, pengingat H-3 dan H-1, cadangan kursi. Acara 10 - 49 peserta punya median ketidakhadiran sekitar 32 persen [29]"],
    ["Harga hotel berubah dari halaman publik", "Sedang", "Minta penawaran tertulis sebelum promosi. Cadangan tempat disiapkan di catatan tim"],
    ["Bentrok dengan Ramadan, libur, atau acara besar", "Rendah", "Jadwal menghindari Ramadan dan Idul Fitri. Tanggal dicek ulang setelah sidang isbat"],
    ["Penjualan coaching di bawah skenario", "Sedang", "Penawaran coaching disampaikan di workshop dengan kuota dan tenggat. Konsultasi singkat 15 menit untuk peserta yang tertarik"],
    ["Data pelanggan bocor", "Rendah", "Perjanjian kerahasiaan, akses terbatas, data disamarkan, dihapus setelah kerja sama selesai"],
    ["Mas Putra berhalangan", "Rendah", "Tanggal dikunci sejak awal. Rencana cadangan: pindah tanggal dengan pemberitahuan dua minggu"],
  ], { firstBold: true }),
];

// ---------- Bab 11 ----------
const bab11 = [
  h1("11. Langkah Berikutnya"),
  table([600, 5600, 1900, 1538], ["No", "Langkah", "Siapa", "Target"], [
    ["1", "Rapat pembahasan proposal dan skema kerja sama", "Kedua pihak", "Pekan 1 Desember 2026"],
    ["2", "Perjanjian kerahasiaan dan surat kesepakatan Fase 1", "Kedua pihak", "Pekan 2 Desember 2026"],
    ["3", "Serah data sesuai Bab 4.4", "Modernpreneur", "Pekan 2 Desember 2026"],
    ["4", "Penawaran tertulis hotel dan penguncian tanggal 30 Januari 2027", "Sanggabiz", "Pekan 2 Desember 2026"],
    ["5", "Survei minat dan laporan segmen", "Sanggabiz", "Pekan 4 Desember 2026"],
    ["6", "Pembukaan penjualan Temu Audiens", "Kedua pihak", "Pekan 1 Januari 2027"],
  ], { align: [AlignmentType.CENTER] }),
  spacer(200),
  p("Kontak Sanggabiz: [ISI TIM: nama penanggung jawab, jabatan, nomor WhatsApp]. WhatsApp kantor 0877-7413-4288, partnership@sanggabiz.com, www.sanggabiz.com."),
];

// ---------- Lampiran ----------
const rujukan = [
  "Minutes of Meetings Sanggabiz dan Modernpreneur, Jumat 27 November 2026, Google Meet.",
  "Laporan Data Followers @masputra.ip, data Instagram ditarik 27 November 2026.",
  "ANTARA, Survei catat penduduk Jakarta didominasi generasi milenial (SUPAS 2025, rilis Mei 2026). https://www.antaranews.com/berita/5555849/survei-catat-penduduk-jakarta-didominasi-generasi-milenial",
  "BPS Provinsi DKI Jakarta, Jumlah penduduk menurut kelompok umur dan jenis kelamin 2025. https://jakarta.bps.go.id/en/statistics-table/2/MTExIzI=/jumlah-penduduk-provinsi-dki-jakarta-menurut-kelompok-umur-dan-jenis-kelamin.html",
  "DataIndonesia.id, Jumlah penduduk Jakarta menurut agama Semester I 2025. https://dataindonesia.id/varia/detail/jumlah-penduduk-jakarta-menurut-agama-pada-semester-i2025-islam-terbanyak",
  "GoodStats, Jakarta jadi provinsi dengan upah buruh tertinggi per Agustus 2025. https://data.goodstats.id/statistic/jakarta-jadi-provinsi-dengan-upah-buruh-tertinggi-per-agustus-2025-npvsb",
  "Bisnis.com, UMP DKI Jakarta 2026 naik 6,17 persen, 24 Desember 2025. https://ekonomi.bisnis.com/read/20251224/12/1939424/sah-ump-dki-jakarta-2026-naik-617-tembus-rp572-juta",
  "BPS Provinsi DKI Jakarta, Keadaan Ketenagakerjaan Agustus 2025, 5 November 2025. https://jakarta.bps.go.id/en/pressrelease/2025/11/05/1243/keadaan-ketenagakerjaan-provinsi-dki-jakarta-agustus-2025.html",
  "Halaman harga acara: Sekolah Seller https://sekolahseller.com/mc-jakpus. KONEK 2025 https://www.whatsnewindonesia.com/jakarta/event/business-social-and-workshop/konek-2025. Indonesia Summit 2026 https://www.idntimes.com/business/economy/harga-tiket-indonesia-summit-2026-dan-cara-belinya-q9t01-00-g9v5v-vwpgzm. Hijrahfest Ramadan https://caritiket.id/event/hijrahfest-ramadan-2026. Remote Skills Academy https://remoteskills.academy/program/alumni-offline-workshop/. NCA Center https://ncacenter.net/pelatihan/nlp-coaching-workshop-jakarta-2025-12-3025/. Certrova https://www.certrova.co.id/pelatihan/pelatihan-trainerpreneur-3-days-workshop-trainerpreneur-teknik-menjadi-trainer-motivator/. SITRA ITS https://sitra.its.ac.id/dashboard/detail/25B4F6A7-033B-46CB-BBED-EF091FA85996. Berkarya Training https://www.berkarya-training.com/training-personal-branding/. Program NextLevel https://www.program-nextlevel.com/trainfortrainer. Smart Business Coach https://smartbusinesscoach.co.id/60-hours-professional-business-coach-mentoring-program/. Private Digital Marketing https://privatedigitalmarketing.id/private-workshop-jakarta/",
  "TDA, Profil TDA https://tangandiatas.com/profil-tda/ dan Portal Kaltim, Kopdar TDA Balikpapan, 15 Januari 2022 https://www.portalkaltim.com/2022/01/15/pererat-tali-persaudaraan-tda-balikpapan-gelar-kopdar-awal-tahun-2022/",
  "YukNgaji, Regionals https://yukngaji.id/regionals/ dan Jurnal UNM tentang kajian perdana YukNgaji Makassar https://ojs.unm.ac.id/JSB/article/download/25962/13142",
  "Repository UIN Jakarta tentang Hijrahfest 2018 https://repository.uinjkt.ac.id/dspace/handle/123456789/58541 dan Link Up! Jakarta by Hijrahfest https://caritiket.id/event/link-up-jakarta-by-hijrahfest",
  "Satu Persen, Community https://satupersen.net/page/community",
  "Barometer Bali, DBS RISE 2025 Komunitas Pengusaha Muslim Jakarta, 13 Maret 2025. https://barometerbali.com/2025/03/13/dbs-rise-2025-komunitas-pengusaha-muslim-jakarta-meneguhkan-bisnis-berbasis-syariah/",
  "RevoU, Short Courses. https://www.revou.co/short-courses",
  "Adsumo, Biaya Meta Ads: CPM dan CPC Indonesia, Oktober 2026. https://adsumo.co/insights/biaya-meta-ads/cpm dan https://adsumo.co/insights/biaya-meta-ads/cpc",
  "Remo, mengutip Livestorm, Event industry statistics 2026. https://remo.co/blog/event-industry-statistics",
  "Ticket Fairy, 2026 Channel ROI Showdown (perkiraan vendor). https://www.ticketfairy.com/blog/2026-channel-roi-showdown-prioritizing-marketing-tactics-that-sell-the-most-tickets/",
  "Searcle, Webinar funnel conversion benchmarks for high-ticket offers 2024-2025. https://www.searcle.ai/insights/webinar-funnel-conversion-benchmarks-high-ticket-offer-2024-2025",
  "Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi. https://peraturan.bpk.go.id/Details/229798/uu-no-27-tahun-2022",
  "Konsep Andragogi dalam Pembelajaran Kursus dan Pelatihan Jarak Jauh: Studi Literatur. Jurnal Pendidikan Luar Sekolah, Universitas Negeri Surabaya. https://ejournal.unesa.ac.id/index.php/jurnal-pendidikan-luar-sekolah/article/view/42812",
  "Taksonomi Bloom Revisi. Universitas Atma Jaya Yogyakarta. https://dpm.uajy.ac.id/wp-content/uploads/2011/08/taksonomi_Bloom_revisi.pdf",
  "Penerapan Model Kirkpatrick untuk Evaluasi Pelatihan. Jurnal Diklat Teknis. https://media.neliti.com/media/publications/275133-penerapan-model-kirkpatrick-untuk-evalua-ced0cdda.pdf",
  "Model ADDIE. Jurnal Ilmiah Pendidikan Agama Islam, UIN Sunan Gunung Djati. https://journal.uinsgd.ac.id/index.php/jipai/article/download/11042/pdf",
  "Paket meeting Sofyan Hotel Tebet https://amicalestay.com/packages-meeting-kecapi-ab-sofyan-hotel-tebet/. Pembanding: Ambhara Hotel https://ambharahotel.com/meeting-hotel-jakarta-selatan.html, Liberty Hotel Thamrin https://libertyhotelthamrin.com/meeting-and-event/, Azka Hotel https://blog.salakhospitality.com/tingkatkan-produktivitas-bisnis-azka-hotel-luncurkan-promo-meeting-package-terbaik-di-jakarta-timur/",
  "Metro TV, Prediksi awal Ramadan dan Lebaran 2027 versi BRIN https://www.metrotvnews.com/read/KYVC0XgP-prediksi-awal-ramadan-dan-lebaran-2027-versi-brin dan Mamikos, Kalender Hijriyah 2027 Kemenag https://mamikos.com/info/?p=344108",
  "Loket, Pricing. https://www.loket.com/pricing",
  "Tarif pendukung acara Jakarta: usher https://www.kudaekaproduction.com/usher-adalah/, MC https://easyentertainment.co.id/sewa-mc/, fotografer https://fotofusi.com/id/layanan/foto-event dan https://www.sejasa.com/mitra-kami/fotografi-event/jakarta/jakarta-pusat",
  "PheedLoop, Event Data Lab Report 5, 29 April 2026. https://pheedloop.com/blog/event-data-lab-report-5",
];
const lampiran = [
  h1("Lampiran A. Rujukan"),
  ...rujukan.map((t, i) => new Paragraph({ spacing: { after: 70, line: 250 }, indent: { left: 420, hanging: 420 }, children: [new TextRun({ text: `[${i + 1}]\t${t}`, size: 15 })], tabStops: [{ type: TabStopType.LEFT, position: 420 }] })),
  p("Catatan: angka audiens berasal dari data Instagram resmi. Sumber [3] sampai [29] adalah halaman publik yang dikumpulkan 30 November 2026. Harga dari halaman vendor dikunci dengan penawaran tertulis sebelum kontrak.", { before: 140, run: { size: 16, color: MUTED } }),
];

// ---------- dokumen ----------
const footer = new Footer({
  children: [new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } },
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [
      new TextRun({ text: "Sanggabiz  |  Program Offline Modernpreneur, Pilot Jakarta 2027", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const isi = [...daftarIsi, ...ringkasan, ...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6, ...bab7, ...bab8, ...bab9, ...bab10, ...bab11, ...lampiran];
const numRef = (ref) => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 340 } } } }] });
const doc = new Document({
  creator: "Sanggabiz", title: "Program Offline Modernpreneur: Pilot Jakarta 2027",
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
const out = path.join(outDir, "v1 Proposal Kerja Sama Program Offline Modernpreneur - Pilot Jakarta 2027.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("ditulis:", out); });
