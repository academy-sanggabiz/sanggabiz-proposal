// Membuat proposal docx artefak PIED, v10. Jalankan dari akar repo:
//   python3 -I pied-pertamina/_build/build_kolase_polaroid.py && python3 -I pied-pertamina/_build/build_alur.py --compro
//   NODE_PATH=$(npm root -g) node pied-pertamina/_build/build_proposal.js
// Bentuk halaman mengikuti "v3 Proposal EO Workshop Pembelajaran Berdiferensiasi - SLB dan SD Balikpapan"
// (sampul biru tua penuh, Montserrat, judul bab bergaris kuning, satu bab per halaman, tabel anggaran
// berkolom Kode, Uraian, Volume, Frekuensi, Harga, Jumlah). Arsip: build_proposal_v1.js, build_proposal_v2.js, build_proposal_v3.js, build_proposal_v4.js, build_proposal_v5.js, build_proposal_v6.js, build_proposal_v7.js, build_proposal_v8.js, build_proposal_v9.js.
// v3: daftar 39 sekolah dari Lampiran I Pertamina Foundation, desain kolase polaroid, isi tiap subbab diringkas.
// v4: anggaran disesuaikan dengan batas Rp 250.000 per pigura dan total paling banyak Rp 15.000.000 termasuk fee.
// v5: mengikuti salinan v4 yang diubah tim (desain, pigura Balikpapan, baris pengantaran, catatan pajak), dengan penjumlahan kelompok D diperbaiki dan petugas satu orang per kota.
// v6: masukan Pertamina Foundation 29 Desember 2026 (penggantian pigura rusak, desain seragam per kota dengan label nama sekolah, ukuran cetakan dan ukuran luar pigura dipisah), total sekitar Rp 16.000.000.
// v7: pengantaran lima hari kerja di setiap kota, masing-masing oleh tim sendiri. Total tetap.
// v8: harga cetak dan pigura kembali ke v5, satu petugas lokal bermobil per kota selama lima hari, pigura dalam 60 x 40 cm dan luar 68 x 48 cm.
// v9: harga cetak dan pigura dinaikkan untuk cadangan pigura rusak, total paling banyak Rp 17.500.000.
// v10: arahan tim 30 Desember 2026. Portrait 40 x 60 cm (luar 48 x 68 cm), desain foto bersama besar, kurir lokal dengan BAST, surat pemberitahuan dari Pertamina Foundation, pengantaran sekitar Rp 2 juta.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  AlignmentType, BorderStyle, WidthType, ShadingType, HeightRule, LevelFormat, VerticalAlign,
} = require("docx");

const VERSI = "v10";
const OUT = path.join(__dirname, "..", "proposal", `${VERSI} Proposal Desain Cetak dan Distribusi Artefak PIED 2026 - Balikpapan dan Tuban.docx`);
const A = (f) => path.join(__dirname, "assets", f);
const O = (f) => path.join(__dirname, "out", f);

const NAVY = "0B396D", GOLD = "FFC00C", INK = "1D1D1F", MUTED = "5C5F66", GROUP = "DCE6F2", ALT = "F5F8FC", LINE = "C9D2DE";
const FONT = "Montserrat";
const W = 9638; // lebar isi A4, margin 2 cm

// ---------- penolong teks ----------
function runs(text, base = {}) {
  const out = [];
  const re = /(\[ISI TIM:[^\]]*\])|(\*\*[^*]+\*\*)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    if (m[1]) out.push(new TextRun({ text: m[1], ...base, bold: true, color: INK, shading: { type: ShadingType.CLEAR, fill: "FFF200", color: "auto" } }));
    else out.push(new TextRun({ text: m[2].slice(2, -2), ...base, bold: true }));
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const p = (text, o = {}) => new Paragraph({
  children: runs(text, o.run || {}), alignment: o.align || AlignmentType.LEFT,
  spacing: { after: o.after ?? 120, before: o.before ?? 0, line: 300 }, keepNext: o.keepNext,
});
const h1 = (text, pb = true) => new Paragraph({ heading: "Heading1", children: [new TextRun(text)], pageBreakBefore: pb, keepNext: true });
const h2 = (text) => new Paragraph({ heading: "Heading2", children: [new TextRun(text)], keepNext: true });
const bullet = (text) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(text), spacing: { after: 70, line: 290 } });
const caption = (text) => new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 17, color: INK })], spacing: { before: 60, after: 200 } });
const n = (v) => Math.round(v).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
const img = (file, w, h, type = "png") => new ImageRun({ type, data: fs.readFileSync(file), transformation: { width: w, height: h } });
const centerImg = (file, w, h, type) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, keepNext: true, children: [img(file, w, h, type)] });
const spacer = (s = 120) => new Paragraph({ spacing: { after: s }, children: [] });

// ---------- penolong tabel ----------
const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const borders = { top: thin, bottom: thin, left: thin, right: thin };
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: none, bottom: none, left: none, right: none };
function cell(content, width, o = {}) {
  const lines = Array.isArray(content) ? content : [content];
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, borders: o.borders || borders, columnSpan: o.span,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    verticalAlign: o.valign || VerticalAlign.TOP,
    margins: { top: o.tight ? 40 : 70, bottom: o.tight ? 40 : 70, left: 90, right: 90 },
    children: lines.map((t) => new Paragraph({
      alignment: o.align || AlignmentType.LEFT, spacing: { after: 20, line: 260 }, keepNext: o.keepNext,
      children: runs(String(t), { size: o.size || 17, bold: o.bold, color: o.color || INK }),
    })),
  });
}
const headCell = (t, w, o = {}) => cell(t, w, { fill: NAVY, color: "FFFFFF", bold: true, size: 16, span: o.span, align: o.align, valign: VerticalAlign.CENTER });
// Tabel umum: header biru tua, baris selang-seling, baris kelompok biru muda.
function table(widths, header, rows, o = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const head = new TableRow({ tableHeader: true, cantSplit: true, children: header.map((t, i) => headCell(t, widths[i], { align: o.align && o.align[i] })) });
  let k = 0;
  const body = rows.map((r) => {
    if (r.group) { k = 0; return new TableRow({ cantSplit: true, children: [cell(r.group, total, { fill: GROUP, bold: true, color: NAVY, span: widths.length, keepNext: true })] }); }
    if (r.sum) {
      return new TableRow({ cantSplit: true, children: [
        cell(r.sum, total - widths[widths.length - 1], { fill: GROUP, bold: true, span: widths.length - 1 }),
        cell(r.val, widths[widths.length - 1], { fill: GROUP, bold: true, align: AlignmentType.RIGHT }),
      ] });
    }
    k += 1;
    return new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, widths[i], {
      fill: k % 2 === 0 ? ALT : undefined, align: o.align && o.align[i], bold: o.bold && o.bold[i],
    })) });
  });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}

// ---------- data ----------
// Lampiran I Daftar Sekolah Sasaran PIED 2026 dari Pertamina Foundation, urutan sesuai sumber.
const BALIKPAPAN = [
  "SLB Dharma Kencana Balikpapan", "SLB Tunas Bangsa Balikpapan", "SLB Negeri Balikpapan", "SDN 013 Balikpapan Kota",
  "SDN 002 Balikpapan Barat", "SDN 015 Balikpapan Kota", "SDN 011 Balikpapan Kota", "SDN 005 Balikpapan Barat",
  "SDN 006 Balikpapan Selatan", "SDN 008 Balikpapan Selatan", "SD Negeri 026 Balikpapan Tengah", "SDN 005 Balikpapan Timur",
  "SDN 001 Balikpapan Barat", "SDN 009 Balikpapan Timur", "SDN 010 Balikpapan Kota", "SD-IT As\u2019adiyah Manuntung Balikpapan",
  "SDN 019 Balikpapan Tengah", "SDN 009 Balikpapan Utara",
];
const TUBAN = [
  "SD Negeri Purworejo", "SD Negeri Remen 1", "MI Manbail Huda Kaliuntu", "SD Negeri Beji 2", "SD Negeri Mentoso",
  "SD Negeri Remen 2", "MI Al Falahiyah Sumurgeneng", "MI Hidayatul Mubtadiin Sugihwaras", "SD Dawung I", "SD Negeri Beji 1",
  "SD Negeri Belikanget", "SD Negeri Jenu", "SD Negeri Karangasem", "SD Negeri Karangtinoto I", "SD Negeri Panyuran I",
  "SD Negeri Pulogede I", "SD Negeri Rawasan", "SD Negeri Sekardadi", "SD Negeri Sugihwaras 2", "SD Negeri Sumurgeneng 2",
  "SDK Santo Petrus",
];
const N_BPP = BALIKPAPAN.length, N_TBN = TUBAN.length, N_ALL = N_BPP + N_TBN;

// Anggaran satu opsi. [uraian, volume, satuan volume, frekuensi, satuan frekuensi, harga]
// Dasar harga: ../01-RISET-HARGA.md dan ../02-CATATAN-TIM.md bagian 4.
const ANGGARAN = [
  { kode: "A", group: "Desain Kolase" },
  ["Desain kolase per kota dan label nama sekolah, dua kali revisi", 2, "desain", 1, "paket", 300000],
  ["Cetak uji warna 40 x 60 cm", 2, "lembar", 1, "kali", 70000],
  { kode: "B", group: `Cetak dan Pigura, Kota Balikpapan (${N_BPP} sekolah)` },
  ["Cetak foto 40 x 60 cm, kertas doff kualitas lab", N_BPP, "lembar", 1, "kali", 80000, "cetak"],
  ["Pigura aluminium silver berkaca dan gantungan, pasang cetakan", N_BPP, "unit", 1, "kali", 205000, "pigura"],
  ["Kemasan pelindung sudut dan plastik gelembung", N_BPP, "unit", 1, "kali", 10000, "kemasan"],
  { kode: "C", group: `Cetak dan Pigura, Kabupaten Tuban (${N_TBN} sekolah)` },
  ["Cetak foto 40 x 60 cm, kertas doff kualitas lab", N_TBN, "lembar", 1, "kali", 70000, "cetak"],
  ["Pigura aluminium silver berkaca dan gantungan, pasang cetakan", N_TBN, "unit", 1, "kali", 170000, "pigura"],
  ["Kemasan pelindung sudut dan plastik gelembung", N_TBN, "unit", 1, "kali", 10000, "kemasan"],
  { kode: "D", group: "Pengantaran dan Serah Terima" },
  ["Kurir mobil ke sekolah, membawa kembali BAST dan foto serah terima, Kota Balikpapan", N_BPP, "sekolah", 1, "kali", 50000],
  ["Kurir mobil ke sekolah, membawa kembali BAST dan foto serah terima, Kabupaten Tuban", N_TBN, "sekolah", 1, "kali", 60000],
];
const angka = (v) => String(v).replace(".", ",");
let SUBTOTAL = 0;
const BARANG = {};
const kelompok = [];
for (const r of ANGGARAN) {
  if (r.group) { kelompok.push({ kode: r.kode, nama: r.group, rows: [], total: 0 }); continue; }
  const g = kelompok[kelompok.length - 1];
  const j = r[1] * r[3] * r[5];
  g.rows.push([`${g.kode}.${g.rows.length + 1}`, r[0], angka(r[1]), r[2], angka(r[3]), r[4], n(r[5]), n(j)]);
  g.total += j; SUBTOTAL += j;
  if (r[6]) BARANG[r[6]] = (BARANG[r[6]] || 0) + j;
}
const FEE = Math.round(SUBTOTAL * 0.10);
const TOTAL = SUBTOTAL + FEE;
const TOTAL_BARANG = BARANG.cetak + BARANG.pigura + BARANG.kemasan;
const PER_PIGURA = Math.round(TOTAL_BARANG / N_ALL / 100) * 100;
const totalKel = (k) => kelompok.find((g) => g.kode === k).total;

function tabelAnggaran() {
  const wd = [680, 3290, 420, 860, 420, 720, 1500, 1748];
  const total = wd.reduce((a, b) => a + b, 0);
  const C = AlignmentType.CENTER, R = AlignmentType.RIGHT;
  const head = new TableRow({ tableHeader: true, cantSplit: true, children: [
    headCell("Kode", wd[0], { align: C }), headCell("Uraian", wd[1]),
    headCell("Volume", wd[2] + wd[3], { span: 2, align: C }), headCell("Frekuensi", wd[4] + wd[5], { span: 2, align: C }),
    headCell("Harga (Rp)", wd[6], { align: R }), headCell("Jumlah (Rp)", wd[7], { align: R }),
  ] });
  const rows = [head];
  const sumRow = (label, val, fill = GROUP) => new TableRow({ cantSplit: true, children: [
    cell("", wd[0], { fill, tight: true }), cell(label, total - wd[0] - wd[7], { fill, bold: true, span: 6, align: R, tight: true, size: 16 }), cell(val, wd[7], { fill, bold: true, align: R, tight: true, size: 16 }),
  ] });
  for (const g of kelompok) {
    rows.push(new TableRow({ cantSplit: true, children: [
      cell(g.kode, wd[0], { fill: GROUP, bold: true, align: C, keepNext: true, tight: true, size: 16 }),
      cell(g.nama, total - wd[0], { fill: GROUP, bold: true, span: 7, keepNext: true, tight: true, size: 16 }),
    ] }));
    g.rows.forEach((r) => rows.push(new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, wd[i], {
      align: [C, null, C, null, C, null, R, R][i] || AlignmentType.LEFT, tight: true, size: 16,
    })) })));
    rows.push(sumRow(g.nama, n(g.total), "FFFFFF"));
  }
  rows.push(sumRow("Subtotal", n(SUBTOTAL)));
  rows.push(sumRow("Fee Manajemen (10%)", n(FEE), "FFFFFF"));
  rows.push(sumRow("Total", n(TOTAL)));
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: wd, rows });
}

// ---------- sampul ----------
const sampul = [
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({
      height: { value: 12300, rule: HeightRule.EXACT },
      children: [new TableCell({
        width: { size: W, type: WidthType.DXA }, shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" },
        borders: { top: { style: BorderStyle.NONE, size: 0, color: NAVY }, bottom: { style: BorderStyle.NONE, size: 0, color: NAVY }, left: { style: BorderStyle.NONE, size: 0, color: NAVY }, right: { style: BorderStyle.NONE, size: 0, color: NAVY } },
        margins: { top: 500, bottom: 400, left: 560, right: 560 },
        children: [
          new Paragraph({ spacing: { after: 2600 }, children: [img(A("logo_white.png"), 150, 30)] }),
          new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "PROPOSAL DESAIN, CETAK, DAN DISTRIBUSI ARTEFAK", bold: true, size: 20, color: GOLD })] }),
          new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: "PERTAMINA INCLUSIVE EDUCATORS DEVELOPMENT (PIED)", bold: true, size: 52, color: "FFFFFF" })] }),
          new Paragraph({ spacing: { after: 2200 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } },
            children: [new TextRun({ text: "Kolase dokumentasi berpigura untuk sekolah penerima Beasiswa Sobat Istimewa di Kota Balikpapan dan Kabupaten Tuban", size: 24, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Diajukan oleh Sanggabiz", bold: true, size: 22, color: "FFFFFF" })] }),
          new Paragraph({ children: [new TextRun({ text: "Desember 2026", size: 22, color: "DCE6F2" })] }),
        ],
      })],
    })],
  }),
  spacer(300),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [3212, 3213, 3213],
    rows: [new TableRow({ children: [
      [`${N_ALL} sekolah`, `${N_BPP} di Kota Balikpapan dan ${N_TBN} di Kabupaten Tuban`],
      ["40 x 60 cm", "Ukuran cetakan foto tegak, dalam pigura aluminium silver berkaca"],
      ["Sampai serah terima", "Desain, cetak, pigura, pengantaran, dan laporan"],
    ].map(([a, b], i) => new TableCell({
      width: { size: 3212 + (i ? 1 : 0), type: WidthType.DXA },
      borders: { top: { style: BorderStyle.SINGLE, size: 18, color: GOLD }, bottom: none, left: none, right: none },
      margins: { top: 120, bottom: 60, left: 120, right: 160 },
      children: [
        new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: a, bold: true, size: 26, color: NAVY })] }),
        new Paragraph({ children: [new TextRun({ text: b, size: 17, color: MUTED })] }),
      ],
    })) })],
  }),
];

// ---------- 1. Pendahuluan ----------
const bab1 = [
  h1("1. Pendahuluan", false),
  h2("1.1 Latar Belakang"),
  p(`Sanggabiz menyelenggarakan dua kegiatan Pertamina Inclusive Educators Development (PIED) 2026 bersama Pertamina Foundation: Kota Balikpapan pada 13 November 2026 dan Kabupaten Tuban pada 26 November 2026. Sebagai lanjutan, dokumentasi kedua kegiatan dibuat menjadi kolase berpigura dan diserahkan kepada ${N_ALL} sekolah sasaran, satu pigura untuk setiap sekolah.`),
  h2("1.2 Lingkup Pekerjaan Sanggabiz"),
  bullet(`Desain dua kolase, satu untuk Kota Balikpapan dan satu untuk Kabupaten Tuban.`),
  bullet(`Cetak foto dan pemasangan pigura untuk ${N_ALL} sekolah.`),
  bullet(`Pengantaran pigura ke setiap sekolah melalui kurir lokal, dengan BAST yang sudah ditandatangani Sanggabiz.`),
  bullet(`Laporan distribusi berisi foto serah terima dan BAST.`),
  h2("1.3 Tujuan"),
  p(`**Tujuan umum.** Menyerahkan satu kolase dokumentasi PIED 2026 berpigura kepada setiap sekolah sasaran di Kota Balikpapan dan Kabupaten Tuban.`),
  p(`**Tujuan khusus.**`, { after: 60 }),
  bullet(`${N_ALL} pigura tiba utuh dan diterima kepala sekolah atau wakilnya.`),
  bullet(`Setiap serah terima punya foto dan BAST yang ditandatangani dan distempel sekolah.`),
  bullet(`Laporan distribusi selesai paling lambat empat minggu setelah proposal disetujui.`),
  h2("1.4 Indikator Keberhasilan"),
  table([2300, 3400, 3938], ["Indikator", "Target", "Cara mengukur"], [
    ["Persetujuan desain", "2 desain disetujui", "Persetujuan tertulis Pertamina Foundation"],
    ["Kondisi pigura", `${N_ALL} pigura utuh saat diserahkan`, "Foto serah terima"],
    ["Penerimaan", `${N_ALL} sekolah menerima`, "BAST berstempel sekolah"],
    ["Ketepatan waktu", "Selesai dalam empat minggu", "Tanggal penyerahan laporan"],
  ]),
  h2("1.5 Tentang Sanggabiz"),
  p(`Sanggabiz adalah mitra solusi bisnis yang menyediakan layanan department-as-a-service, termasuk pengelolaan program pelatihan dari perencanaan sampai pelaporan.`),
  table([2300, W - 2300], ["Hal", "Keterangan"], [
    ["Skala", "400+ proyek dan layanan, 500+ pakar dan trainer, 6.000+ mitra engagement"],
    ["Klien", "Lembaga pendidikan, BUMN, yayasan, dan pemerintah daerah, antara lain Universitas Muhammadiyah Yogyakarta, Yakes Pertamina, dan Pemerintah Kota Yogyakarta"],
    ["PIED 2026", "Penyelenggara PIED Kota Balikpapan dan Kabupaten Tuban"],
  ]),
];

// ---------- 2. Artefak dan Sekolah Penerima ----------
const tabelSekolah = () => {
  const rows = [];
  for (let i = 0; i < Math.max(N_BPP, N_TBN); i++) {
    rows.push([BALIKPAPAN[i] ? String(i + 1) : "", BALIKPAPAN[i] || "", TUBAN[i] ? String(i + 1) : "", TUBAN[i] || ""]);
  }
  return table([600, 4219, 600, 4219], ["No", `Kota Balikpapan, ${N_BPP} sekolah`, "No", `Kabupaten Tuban, ${N_TBN} sekolah`], rows,
    { align: [AlignmentType.CENTER, null, AlignmentType.CENTER, null] });
};
const bab2 = [
  h1("2. Artefak dan Sekolah Penerima"),
  h2("2.1 Spesifikasi Artefak"),
  table([2300, W - 2300], ["Bagian", "Spesifikasi"], [
    ["Ukuran cetakan", "40 x 60 cm, posisi tegak (portrait)"],
    ["Ukuran dalam pigura", "40 x 60 cm, sama dengan ukuran cetakan. Tepi cetakan sekitar 0,5 cm tertutup list, jadi desain memberi ruang aman di tepi"],
    ["Ukuran luar pigura", "48 x 68 cm, lebar list 4 cm"],
    ["Desain", "Dua desain, satu untuk Kota Balikpapan dan satu untuk Kabupaten Tuban. Isi desain sama untuk semua sekolah di kota yang sama, mengikuti desain final yang disetujui Pertamina Foundation"],
    ["Isi desain", "Foto bersama mengisi dua pertiga bagian atas, dengan logo Pertamina di kanan atas. Tepat di bawahnya enam foto pendukung (pejabat, kegiatan, dan anak penerima beasiswa). Sepertiga bagian bawah berlatar putih, berisi judul kegiatan, deskripsi kegiatan, dan nama sekolah"],
    ["Label nama sekolah", "Dicetak di bagian paling bawah desain dan disesuaikan untuk setiap sekolah penerima"],
    ["Cetak", "Kertas foto doff kualitas lab, 300 dpi"],
    ["Pigura", "List aluminium silver dengan kaca bening"],
    ["Bagian belakang", "Papan penutup dan gantungan"],
    ["Kemasan", "Pelindung sudut dan plastik gelembung"],
  ], { bold: [true, false] }),
  spacer(160),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W / 2, W / 2],
    rows: [new TableRow({ children: ["pigura-portrait-balikpapan.jpg", "pigura-portrait-tuban.jpg"].map((f) => new TableCell({
      width: { size: W / 2, type: WidthType.DXA }, borders: noBorders, margins: { left: 60, right: 60 },
      children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [img(O(f), 225, 273, "jpg")] })],
    })) })],
  }),
  caption("Gambar 1. Desain Kota Balikpapan (kiri) dan Kabupaten Tuban (kanan), cetakan 40 x 60 cm di dalam pigura"),
  new Paragraph({ heading: "Heading2", children: [new TextRun("2.2 Sekolah Penerima")], pageBreakBefore: true, keepNext: true }),
  p(`Satu pigura untuk setiap sekolah, ${N_ALL} pigura seluruhnya. Daftar mengikuti Lampiran I Daftar Sekolah Sasaran PIED 2026 dari Pertamina Foundation.`, { keepNext: true }),
  tabelSekolah(),
];

// ---------- 3. Gambaran Pekerjaan ----------
const bab3 = [
  h1("3. Gambaran Pekerjaan"),
  h2("3.1 Gambaran Program"),
  table([2300, W - 2300], ["Hal", "Keterangan"], [
    ["Fokus", "Artefak dokumentasi PIED 2026 untuk sekolah sasaran"],
    ["Sekolah", `${N_ALL} sekolah: ${N_BPP} di Kota Balikpapan dan ${N_TBN} di Kabupaten Tuban`],
    ["Artefak", "Cetakan 40 x 60 cm dalam pigura aluminium silver berkaca, ukuran luar 48 x 68 cm"],
    ["Hasil", `${N_ALL} pigura diterima sekolah, foto serah terima, BAST, dan laporan distribusi`],
  ]),
  h2("3.2 Alur Pekerjaan"),
  centerImg(O("alur-kerja-compro.png"), 500, 187),
  caption("Gambar 3. Empat tahap pekerjaan"),
  p(`**Desain.** Dua desain dikirim dalam bentuk PDF dengan dua kali kesempatan revisi. Desain final yang disetujui Pertamina Foundation dipakai untuk semua sekolah di kota tersebut. Yang berbeda hanya label nama sekolah.`),
  p(`**Cetak dan pigura.** Setelah desain disetujui, kolase dicetak dan dipasang pada pigura, lalu diperiksa satu per satu.`),
  p(`**Distribusi.** Pigura diantar kurir lokal bersama BAST yang sudah ditandatangani Sanggabiz dan surat pemberitahuan dari Pertamina Foundation.`),
  p(`**Laporan.** Daftar ${N_ALL} sekolah, tanggal serah terima, nama penerima, foto, dan BAST.`),
  h2("3.3 Pemeriksaan Mutu"),
  table([2300, 4300, 3038], ["Aspek", "Yang diperiksa", "Waktu"], [
    ["Desain", "Isi kolase dan ejaan label", "Minggu 1"],
    ["Mutu cetak", "Warna dan ketajaman foto", "Minggu 2"],
    ["Kondisi pigura", "Kaca, sudut list, dan gantungan", "Minggu 2"],
  ]),
];

// ---------- 4. Jadwal dan Serah Terima ----------
const bab4 = [
  h1("4. Jadwal dan Serah Terima"),
  h2("4.1 Waktu Pelaksanaan"),
  p(`Pekerjaan selesai dalam empat minggu sejak proposal disetujui.`),
  table([2300, 2000, W - 4300], ["Tahap", "Waktu", "Keterangan"], [
    ["Desain dan persetujuan", "Minggu 1", "Dua desain dikirim Senin, 4 Januari 2027, untuk disetujui"],
    ["Cetak dan pigura", "Minggu 2", `${N_ALL} pigura dicetak, dipasang, dan diperiksa`],
    ["Distribusi", "Minggu 3", `Pengantaran ke ${N_BPP} sekolah di Balikpapan dan ${N_TBN} sekolah di Tuban`],
    ["Laporan", "Minggu 4", "Laporan distribusi diserahkan kepada Pertamina Foundation"],
  ], { bold: [true, false, false] }),
  h2("4.2 Pengantaran oleh Kurir"),
  p(`Pigura diantar kurir lokal di setiap kota dengan mobil tertutup selama 5 hari kerja. Pengantaran ke ${N_BPP} sekolah di Kota Balikpapan dan ${N_TBN} sekolah di Kabupaten Tuban berjalan bersamaan.`),
  h2("4.3 Serah Terima dan BAST"),
  table([1300, W - 1300], ["Urutan", "Kegiatan"], [
    ["1", "Sebelum pigura diserahkan ke kurir, BAST rangkap dua untuk setiap sekolah sudah ditandatangani Sanggabiz"],
    ["2", "Kurir menyerahkan pigura, BAST, dan surat pemberitahuan kepada kepala sekolah atau wakilnya"],
    ["3", "Pihak sekolah memeriksa kondisi pigura"],
    ["4", "Sekolah menandatangani dan menstempel BAST. Satu rangkap untuk sekolah, satu dibawa kembali kurir"],
    ["5", "Kurir memotret serah terima dan mengirim foto serta BAST ke Sanggabiz pada hari yang sama"],
  ], { align: [AlignmentType.CENTER, null] }),
  h2("4.4 Surat Pemberitahuan dari Pertamina Foundation"),
  bullet(`Pertamina Foundation menerbitkan surat pemberitahuan pemberian pigura kepada setiap sekolah penerima, dan bila diperlukan permohonan izin kepada dinas pendidikan setempat.`),
  bullet(`Sanggabiz menyiapkan draf surat dan daftar sekolah untuk ditandatangani Pertamina Foundation.`),
  bullet(`Surat dikirim ke sekolah sebelum pengantaran, dan salinannya dibawa kurir bersama pigura.`),
  h2("4.5 Penggantian Pigura yang Rusak"),
  bullet(`Kerusakan selama produksi dan pengantaran, sampai pigura diterima sekolah dalam kondisi baik, menjadi tanggung jawab Sanggabiz.`),
  bullet(`Biaya cetak ulang, pigura pengganti, dan pengiriman ulang ditanggung Sanggabiz, tanpa tambahan biaya bagi Pertamina Foundation.`),
  bullet(`Pigura pengganti diterima sekolah paling lambat 7 hari kerja sejak kerusakan ditemukan.`),
  bullet(`Pigura dianggap diterima dalam kondisi baik setelah sekolah menandatangani BAST.`),
];

// ---------- 5. Anggaran ----------
const bab5 = [
  h1("5. Anggaran"),
  h2("5.1 Dasar Penyusunan"),
  bullet(`Cetak, pigura, dan kemasan dihitung satu set per sekolah: ${N_BPP} untuk Balikpapan dan ${N_TBN} untuk Tuban.`),
  bullet(`Harga cetak dan pigura sudah termasuk cadangan untuk mengganti pigura yang rusak sebelum diterima sekolah.`),
  bullet(`Desain dihitung dua, satu per kota.`),
  bullet(`Pengantaran dihitung per sekolah memakai kurir lokal dengan mobil, termasuk membawa kembali BAST dan foto serah terima.`),
  bullet(`Fee manajemen 10 persen dari subtotal, mencakup koordinasi jadwal dengan sekolah dan laporan distribusi.`),
  h2("5.2 Ringkasan Anggaran"),
  table([4200, 2900, W - 7100], ["Komponen", "Jumlah (Rp)", "Rata-rata per pigura (Rp)"], [
    ["Desain kolase dan cetak uji warna", n(totalKel("A")), n(Math.round(totalKel("A") / N_ALL))],
    ["Cetak foto", n(BARANG.cetak), n(Math.round(BARANG.cetak / N_ALL))],
    ["Pigura dan pemasangan cetakan", n(BARANG.pigura), n(Math.round(BARANG.pigura / N_ALL))],
    ["Kemasan", n(BARANG.kemasan), n(Math.round(BARANG.kemasan / N_ALL))],
    ["Pengantaran dan serah terima", n(totalKel("D")), n(Math.round(totalKel("D") / N_ALL))],
    ["Fee manajemen (10%)", n(FEE), n(Math.round(FEE / N_ALL))],
    ["Total", n(TOTAL), n(Math.round(TOTAL / N_ALL))],
  ], { bold: [true, false, false], align: [null, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  new Paragraph({ heading: "Heading2", children: [new TextRun("5.3 Rincian Anggaran")], pageBreakBefore: true, keepNext: true }),
  tabelAnggaran(),
  new Paragraph({ spacing: { before: 160, after: 40 }, children: [new TextRun({ text: "Catatan *)", bold: true, size: 18 })] }),
  p(`Anggaran sudah termasuk pajak PPh 0,5 persen.`, { after: 40, run: { size: 18 } }),
];

// ---------- 6. Penutup ----------
const bab6 = [
  h1("6. Penutup"),
  p(`Artefak ini melengkapi rangkaian PIED 2026 di Kota Balikpapan dan Kabupaten Tuban. Kami berharap proposal ini menjadi dasar diskusi lebih lanjut, dan jadwal pelaksanaan dapat kami sesuaikan dengan arahan Bapak/Ibu.`),
];

const doc = new Document({
  creator: "Sanggabiz",
  title: "Proposal Desain, Cetak, dan Distribusi Artefak PIED 2026",
  styles: {
    default: { document: { run: { font: FONT, size: 19, color: INK } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true, color: NAVY },
        paragraph: { spacing: { before: 0, after: 200 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: GOLD, space: 6 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 22, bold: true, color: NAVY },
        paragraph: { spacing: { before: 240, after: 110 }, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 500, hanging: 260 } } } }] }] },
  sections: [
    { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 1134, right: 1134 } } }, children: sampul },
    { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } },
      children: [...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6] },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(OUT, buf);
  console.log("tersimpan:", OUT);
  console.log("subtotal", n(SUBTOTAL), "fee", n(FEE), "total", n(TOTAL), "barang per pigura", n(PER_PIGURA), BARANG);
  for (const g of kelompok) console.log(g.kode, g.nama, n(g.total));
});
