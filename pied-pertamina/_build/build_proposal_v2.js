// ARSIP skrip proposal v2. Jalankan: NODE_PATH=$(npm root -g) node pied-pertamina/_build/build_proposal_v2.js
//   python3 -I pied-pertamina/_build/build_kolase.py && python3 -I pied-pertamina/_build/build_alur.py --compro
//   NODE_PATH=$(npm root -g) node pied-pertamina/_build/build_proposal.js
// Bentuk halaman mengikuti "v3 Proposal EO Workshop Pembelajaran Berdiferensiasi - SLB dan SD Balikpapan"
// (sampul biru tua penuh, Montserrat, judul bab bergaris kuning, satu bab per halaman, tabel anggaran
// berkolom Kode, Uraian, Volume, Frekuensi, Harga, Jumlah). Arsip v1: build_proposal_v1.js.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  AlignmentType, BorderStyle, WidthType, ShadingType, HeightRule, LevelFormat, VerticalAlign,
} = require("docx");

const VERSI = "v2";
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
const N_BPP = 18;
// Lampiran A laporan PIED Kabupaten Tuban: sekolah, jenjang, jumlah murid penerima Beasiswa Sobat Istimewa
const TUBAN = [
  ["SD Negeri Remen 2", "SD", 2], ["SD Negeri Beji 1", "SD", 1], ["SD Negeri Mentoso", "SD", 2], ["SD Negeri Purworejo", "SD", 4],
  ["SD Negeri Beji 2", "SD", 2], ["SD Negeri Sumurgeneng 2", "SD", 1], ["SD Negeri Belikanget", "SD", 1], ["SD Dawung I", "SD", 1],
  ["SD Negeri Rawasan", "SD", 1], ["SD Negeri Remen 1", "SD", 3], ["SD Negeri Karangasem", "SD", 1], ["SD Negeri Sekardadi", "SD", 1],
  ["SD Negeri Jenu", "SD", 1], ["SD Negeri Karangtinoto I", "SD", 1], ["SD Negeri Sugihwaras 2", "SD", 1], ["SD Negeri Panyuran I", "SD", 1],
  ["SDK Santo Petrus", "SD", 1], ["SD Negeri Pulogede I", "SD", 1],
  ["MI Al Falahiyah Sumurgeneng", "MI", 1], ["MI Hidayatul Mubtadiin Sugihwaras", "MI", 1], ["MI Manbail Huda Kaliuntu", "MI", 2],
];
const N_TBN = TUBAN.length, N_ALL = N_BPP + N_TBN;
const SD = TUBAN.filter((s) => s[1] === "SD"), MI = TUBAN.filter((s) => s[1] === "MI");
const murid = (arr) => arr.reduce((a, s) => a + s[2], 0);

// Anggaran satu opsi. [uraian, volume, satuan volume, frekuensi, satuan frekuensi, harga]
// Dasar harga: ../01-RISET-HARGA.md dan ../02-CATATAN-TIM.md bagian 4.
const ANGGARAN = [
  { kode: "A", group: "Desain Kolase" },
  ["Pilih foto dan desain kolase per kota, dua kali revisi", 2, "desain", 1, "paket", 1500000],
  ["Nama sekolah dan berkas cetak 300 dpi", N_ALL, "berkas", 1, "kali", 25000],
  ["Cetak uji warna 60 x 40 cm", 2, "lembar", 1, "kali", 90000],
  { kode: "B", group: `Cetak dan Pigura, Kota Balikpapan (${N_BPP} sekolah)` },
  ["Cetak foto 60 x 40 cm, kertas doff kualitas lab", N_BPP, "lembar", 1, "kali", 90000],
  ["Pigura aluminium silver 60 x 40 cm, kaca, papan belakang, gantungan, pasang cetakan", N_BPP, "unit", 1, "kali", 225000],
  ["Kemasan: pelindung sudut, plastik gelembung, kardus", N_BPP, "unit", 1, "kali", 25000],
  ["Paku beton dan kait untuk dinding sekolah", N_BPP, "set", 1, "kali", 10000],
  { kode: "C", group: `Cetak dan Pigura, Kabupaten Tuban (${N_TBN} sekolah)` },
  ["Cetak foto 60 x 40 cm, kertas doff kualitas lab", N_TBN, "lembar", 1, "kali", 80000],
  ["Pigura aluminium silver 60 x 40 cm, kaca, papan belakang, gantungan, pasang cetakan", N_TBN, "unit", 1, "kali", 200000],
  ["Kemasan: pelindung sudut, plastik gelembung, kardus", N_TBN, "unit", 1, "kali", 25000],
  ["Paku beton dan kait untuk dinding sekolah", N_TBN, "set", 1, "kali", 10000],
  { kode: "D", group: "Distribusi dan Serah Terima, Kota Balikpapan" },
  ["Koordinasi jadwal, surat pengantar, dan tanda terima", N_BPP, "sekolah", 1, "kali", 50000],
  ["Sewa mobil dengan sopir", 1, "unit", 2, "hari", 750000],
  ["Bahan bakar dan parkir", 1, "unit", 2, "hari", 200000],
  ["Petugas serah terima dan dokumentasi", 1, "orang", 2, "hari", 300000],
  { kode: "E", group: "Distribusi dan Serah Terima, Kabupaten Tuban" },
  ["Koordinasi jadwal, surat pengantar, dan tanda terima", N_TBN, "sekolah", 1, "kali", 50000],
  ["Sewa mobil dengan sopir", 1, "unit", 3, "hari", 600000],
  ["Bahan bakar dan parkir", 1, "unit", 3, "hari", 250000],
  ["Petugas serah terima dan dokumentasi", 1, "orang", 3, "hari", 300000],
  { kode: "F", group: "Manajemen Proyek dan Laporan" },
  ["Project manager, empat minggu paruh waktu", 1, "orang", 0.5, "bulan", 8000000],
  ["Laporan distribusi, foto dan tanda terima 39 sekolah", 1, "paket", 1, "kali", 1000000],
];
const angka = (v) => String(v).replace(".", ",");
let SUBTOTAL = 0;
const kelompok = [];
for (const r of ANGGARAN) {
  if (r.group) { kelompok.push({ kode: r.kode, nama: r.group, rows: [], total: 0 }); continue; }
  const g = kelompok[kelompok.length - 1];
  const j = r[1] * r[3] * r[5];
  g.rows.push([`${g.kode}.${g.rows.length + 1}`, r[0], angka(r[1]), r[2], angka(r[3]), r[4], n(r[5]), n(j)]);
  g.total += j; SUBTOTAL += j;
}
const FEE = Math.round(SUBTOTAL * 0.10);
const TOTAL = SUBTOTAL + FEE;
const PER_SEKOLAH = Math.round(TOTAL / N_ALL / 1000) * 1000;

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
      ["60 x 40 cm", "Kolase foto kegiatan dalam pigura aluminium silver berkaca"],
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
  p(`Pertamina Foundation menjalankan Pertamina Inclusive Educators Development (PIED) 2026 untuk menguatkan guru di sekolah penerima manfaat Beasiswa Sobat Istimewa. Sanggabiz menjadi penyelenggara dua kegiatannya. Kegiatan di Kota Balikpapan berlangsung pada 13 November 2026 di Atwork Coworking Space dan dihadiri 54 guru dari 24 sekolah, ditambah 24 guru dari Tuban secara daring. Kegiatan di Kabupaten Tuban berlangsung pada 26 November 2026 di Ruang Rapat lantai 2 Dinas Pendidikan Kabupaten Tuban dan dihadiri 29 guru dari 20 sekolah, ditambah 22 guru dari Balikpapan secara daring.`),
  p(`Foto dan video kedua kegiatan sudah diserahkan kepada Pertamina Foundation, tetapi sejauh ini hanya panitia dan guru yang hadir yang menyimpannya. Sebagai lanjutan, dokumentasi itu dibuat menjadi kolase berpigura dan diantar ke setiap sekolah yang anak didiknya menerima beasiswa. Pigura dipajang di ruang guru atau ruang kepala sekolah. Warga sekolah dan orang tua murid dapat melihat bahwa sekolah ini ikut dalam program Pertamina Foundation, dan guru yang hadir punya pengingat atas materi pendampingan anak berkebutuhan khusus yang mereka terima.`),
  centerImg(O("pigura-tuban.jpg"), 440, 314, "jpg"),
  caption("Gambar 1. Contoh kolase PIED Kabupaten Tuban di dalam pigura 60 x 40 cm"),
  h2("1.2 Lingkup Pekerjaan Sanggabiz"),
  p(`Sanggabiz mengerjakan artefak dari desain sampai serah terima di sekolah. Pekerjaan kami:`),
  bullet(`memilih foto dari dokumentasi tiap kota dan menyusun dua desain kolase, satu untuk Balikpapan dan satu untuk Tuban,`),
  bullet(`mencetak nama setiap sekolah pada kolasenya, lalu mencetak dan memasang pigura di vendor lokal di tiap kota,`),
  bullet(`menghubungi ${N_ALL} sekolah untuk mengatur jadwal, mengantar pigura, dan membantu memasang di dinding bila sekolah siap,`),
  bullet(`mengumpulkan foto serah terima dan tanda terima, lalu menyusun laporan distribusi.`),
  p(`Logo resmi dan daftar sekolah Balikpapan disediakan oleh Pertamina Foundation.`),
  h2("1.3 Tujuan"),
  p(`**Tujuan umum.** Menyerahkan satu kolase dokumentasi PIED 2026 berpigura kepada setiap sekolah penerima Beasiswa Sobat Istimewa di Kota Balikpapan dan Kabupaten Tuban.`),
  p(`**Tujuan khusus.** Sanggabiz memastikan:`, { after: 60 }),
  bullet(`${N_ALL} kolase tercetak dengan nama sekolah yang benar,`),
  bullet(`${N_ALL} pigura tiba utuh dan diterima kepala sekolah atau wakilnya,`),
  bullet(`setiap serah terima punya foto dan tanda terima berstempel sekolah,`),
  bullet(`laporan distribusi diserahkan paling lambat empat minggu setelah proposal disetujui.`),
  h2("1.4 Indikator Keberhasilan"),
  table([2300, 3400, 3938], ["Indikator", "Target", "Cara mengukur"], [
    ["Ketepatan nama", `${N_ALL} dari ${N_ALL} berkas cetak benar`, "Lembar cek ejaan dan persetujuan desain oleh Pertamina Foundation"],
    ["Kondisi pigura", `${N_ALL} pigura utuh saat diserahkan`, "Pemeriksaan sebelum dikemas dan foto serah terima"],
    ["Penerimaan", `${N_ALL} sekolah menerima`, "Tanda terima bertanda tangan dan berstempel sekolah"],
    ["Ketepatan waktu", "Laporan diserahkan dalam empat minggu", "Tanggal penyerahan laporan"],
  ]),
  h2("1.5 Tentang Sanggabiz"),
  p(`Sanggabiz adalah mitra solusi bisnis yang menyediakan layanan department-as-a-service: keuangan, sumber daya manusia, layanan pelanggan, pemasaran, manajemen proyek, administrasi, dan operasional. Di bidang pelatihan, kami mengelola program dari perencanaan sampai pelaporan.`),
  table([2300, W - 2300], ["Hal", "Keterangan"], [
    ["Skala", "400+ proyek dan layanan, 500+ pakar dan trainer, 6.000+ mitra engagement"],
    ["Pengalaman multikota", "Pelatihan MSME Rumah BUMN di lebih dari sembilan kota, termasuk Samarinda"],
    ["Klien", "Lembaga pendidikan, BUMN, yayasan, dan pemerintah daerah, antara lain Universitas Muhammadiyah Yogyakarta, Yakes Pertamina, dan Pemerintah Kota Yogyakarta"],
    ["PIED 2026", "Penyelenggara PIED Kota Balikpapan (13 November 2026) dan Kabupaten Tuban (26 November 2026), termasuk advokasi sekolah, logistik, dokumentasi, dan laporan"],
  ]),
  spacer(160),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W / 2, W / 2],
    rows: [new TableRow({ children: [["balikpapan-034.jpg", "foto-balikpapan"], ["tuban-022.jpg", "foto-tuban"]].map(([f, d]) => new TableCell({
      width: { size: W / 2, type: WidthType.DXA }, borders: noBorders, margins: { left: 60, right: 60 },
      children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [img(A(`${d}/${f}`), 255, 170, "jpg")] })],
    })) })],
  }),
  caption("Gambar 2. Dokumentasi PIED Kota Balikpapan dan Kabupaten Tuban yang diselenggarakan Sanggabiz"),
];

// ---------- 2. Artefak, Sekolah, dan Waktu ----------
const tabelTuban = () => {
  const rows = [{ group: `A. SD. ${SD.length} sekolah, ${murid(SD)} murid penerima` }];
  SD.forEach((s, i) => rows.push([String(i + 1), s[0], "SD", String(s[2]), "1"]));
  rows.push({ group: `B. MI. ${MI.length} sekolah, ${murid(MI)} murid penerima` });
  MI.forEach((s, i) => rows.push([String(SD.length + i + 1), s[0], "MI", String(s[2]), "1"]));
  rows.push(["", `**Jumlah ${N_TBN} sekolah**`, "", `**${murid(TUBAN)}**`, `**${N_TBN}**`]);
  return table([600, 4638, 1200, 1700, 1500], ["No", "Asal sekolah", "Jenjang", "Murid penerima", "Pigura"], rows,
    { align: [null, null, null, AlignmentType.RIGHT, AlignmentType.RIGHT], bold: [false, true, false, false, true] });
};
const bab2 = [
  h1("2. Artefak dan Sekolah Penerima"),
  h2("2.1 Spesifikasi Artefak"),
  p(`Setiap kota mendapat satu desain kolase dari kegiatannya sendiri. Di sisi kiri tertulis nama program, kota, tanggal, tempat, dan angka kehadiran. Di sisi kanan tersusun tujuh foto: satu foto bersama berukuran besar dan enam foto sambutan, sesi materi, serta diskusi guru. Di bagian bawah tercetak nama sekolah penerima dan ucapan terima kasih karena telah mendampingi anak didik penerima Beasiswa Sobat Istimewa.`),
  table([2300, W - 2300], ["Bagian", "Spesifikasi"], [
    ["Ukuran", "60 x 40 cm, posisi mendatar"],
    ["Desain", "Satu desain per kota. Tujuh foto kegiatan, nama program, tanggal dan tempat, angka kehadiran, logo Pertamina Foundation, nama sekolah penerima, dan ucapan terima kasih"],
    ["Cetak", "Kertas foto doff kualitas lab, 300 dpi, dari berkas foto asli resolusi penuh. Permukaan doff mengurangi pantulan di balik kaca"],
    ["Pigura", "List aluminium warna silver, sudut rapat, lebar list sekitar 2 cm sesuai contoh vendor"],
    ["Kaca", "Kaca bening 2 mm di depan cetakan"],
    ["Bagian belakang", "Papan penutup dan gantungan kawat, siap digantung"],
    ["Kemasan", "Pelindung sudut, plastik gelembung, dan kardus untuk setiap pigura"],
    ["Pemasangan", "Paku beton dan kait disertakan. Petugas kami membantu memasang di dinding bila sekolah sudah menyiapkan tempatnya"],
  ], { bold: [true, false] }),
  spacer(160),
  centerImg(O("kolase-balikpapan.jpg"), 345, 230, "jpg"),
  caption("Gambar 3. Desain kolase PIED Kota Balikpapan dengan tata letak yang sama. Nama sekolah diisi setelah daftar sekolah diterima"),
  p(`Foto pada Gambar 1 dan 3 diambil dari laporan kegiatan sehingga resolusinya lebih rendah. Berkas cetak memakai foto asli dari folder dokumentasi, dan kotak logo diganti logo resmi Pertamina Foundation.`, { run: { size: 17, color: MUTED } }),
  h2("2.2 Sekolah Penerima"),
  p(`Satu pigura untuk setiap sekolah, ${N_ALL} pigura seluruhnya: ${N_BPP} sekolah di Kota Balikpapan dan ${N_TBN} sekolah di Kabupaten Tuban.`),
  p(`**Kota Balikpapan, ${N_BPP} sekolah.** Daftar sekolah menyusul dari Pertamina Foundation. Nama sekolah dicetak di kolase, jadi daftar ini kami perlukan sebelum tahap cetak dimulai. [ISI TIM: tabel ${N_BPP} sekolah Balikpapan setelah daftar diterima]`),
  p(`**Kabupaten Tuban, ${N_TBN} sekolah.** Daftar mengacu pada sekolah sasaran di laporan kegiatan PIED Kabupaten Tuban, 26 November 2026. Jumlah murid penerima mengikuti daftar Beasiswa Sobat Istimewa pada laporan tersebut, termasuk murid yang sudah lulus.`, { keepNext: true }),
  tabelTuban(),
];

// ---------- 3. Gambaran Pekerjaan ----------
const bab3 = [
  h1("3. Gambaran Pekerjaan"),
  h2("3.1 Gambaran Program"),
  table([2300, W - 2300], ["Hal", "Keterangan"], [
    ["Fokus", "Membuat dan mengantar artefak dokumentasi PIED 2026 ke sekolah penerima beasiswa"],
    ["Sekolah", `${N_ALL} sekolah: ${N_BPP} di Kota Balikpapan dan ${N_TBN} di Kabupaten Tuban`],
    ["Artefak", "Kolase foto 60 x 40 cm, pigura list aluminium silver, kaca bening, gantungan di belakang"],
    ["Hasil", `${N_ALL} pigura terpasang atau diterima sekolah, foto serah terima, tanda terima, dan laporan distribusi`],
  ]),
  h2("3.2 Alur Pekerjaan"),
  centerImg(O("alur-kerja-compro.png"), 500, 187),
  caption("Gambar 4. Empat tahap pekerjaan dan hasil tiap tahap"),
  p(`**Desain.** Dua desain dikirim ke Pertamina Foundation dalam bentuk PDF dengan dua kali kesempatan revisi.`),
  p(`**Cetak dan pigura.** Setelah desain disetujui, kami menyiapkan ${N_ALL} berkas cetak dengan nama sekolah masing-masing, lalu vendor di Balikpapan dan di Tuban mencetak dan memasang pigura. Pigura berkaca tidak perlu dikirim antarpulau.`),
  p(`**Distribusi.** Petugas dan sopir dari kota masing-masing menghubungi setiap sekolah untuk menyepakati hari dan jam serah terima, lalu mengirim surat pengantar. Rute pengantaran dikunci setelah alamat setiap sekolah dicek.`),
  p(`**Laporan.** Laporan memuat daftar ${N_ALL} sekolah, tanggal serah terima, nama dan jabatan penerima, foto serah terima, dan pindaian tanda terima berstempel sekolah.`),
  h2("3.3 Pemeriksaan dan Laporan"),
  table([1900, 2600, 3038, 2100], ["Aspek", "Yang diperiksa", "Alat", "Waktu"], [
    ["Desain", "Ejaan nama sekolah dan isi kolase", "Lembar cek dan persetujuan Pertamina Foundation", "Minggu 1 dan 2"],
    ["Mutu cetak", "Warna dan ketajaman foto", "Cetak uji di tiap kota", "Minggu 2"],
    ["Kondisi pigura", "Kebersihan kaca, sudut list, kekuatan gantungan", "Pemeriksaan sebelum dikemas", "Minggu 2"],
  ]),
];

// ---------- 4. Jadwal Serah Terima ----------
const bab4 = [
  h1("4. Jadwal dan Serah Terima"),
  h2("4.1 Waktu Pelaksanaan"),
  p(`Pekerjaan selesai dalam empat minggu sejak proposal disetujui. Serah terima dijadwalkan pada hari sekolah aktif, menyesuaikan kalender sekolah setelah libur semester. [ISI TIM: tanggal mulai dan tanggal distribusi setelah disepakati dengan Pertamina Foundation]`),
  table([2300, 2000, W - 4300], ["Tahap", "Waktu", "Keterangan"], [
    ["Desain dan persetujuan", "Minggu 1", "Dua desain kolase dikirim dalam bentuk PDF. Persetujuan paling lambat tiga hari kerja"],
    ["Cetak dan pigura", "Minggu 2", "Cetak uji, cetak, dan pigura di vendor Balikpapan dan Tuban, lalu pemeriksaan setiap pigura"],
    ["Distribusi", "Minggu 3", `Balikpapan dua hari untuk ${N_BPP} sekolah. Tuban tiga hari untuk ${N_TBN} sekolah. Kedua kota berjalan bersamaan`],
    ["Laporan", "Minggu 4", "Laporan distribusi diserahkan kepada Pertamina Foundation"],
  ], { bold: [true, false, false] }),
  h2("4.2 Pembagian Hari Pengantaran"),
  p(`Pengantaran di kedua kota berjalan bersamaan pada minggu ketiga. Urutan sekolah disusun per wilayah supaya jarak tempuh sependek mungkin.`),
  table([2300, 2000, 1800, W - 6100], ["Kota", "Hari", "Sekolah", "Keterangan"], [
    ["Kota Balikpapan", "Hari 1 dan 2", "9 sekolah per hari", "Sekolah dalam kota, dikelompokkan per kecamatan"],
    ["Kabupaten Tuban", "Hari 1 sampai 3", "7 sekolah per hari", "Sebagian besar di sekitar Kecamatan Jenu, beberapa di kecamatan lain"],
  ], { bold: [true, false, false, false] }),
  h2("4.3 Urutan Serah Terima di Setiap Sekolah"),
  table([1500, 1200, 4438, 2500], ["Urutan", "Durasi", "Kegiatan", "Pelaksana"], [
    ["1", "5 menit", "Tiba di sekolah, melapor ke tata usaha, menurunkan pigura", "Petugas dan sopir"],
    ["2", "10 menit", "Membuka kemasan bersama pihak sekolah dan memeriksa pigura", "Petugas"],
    ["3", "10 menit", "Serah terima kepada kepala sekolah atau wakilnya, tanda tangan dan stempel tanda terima", "Petugas dan kepala sekolah"],
    ["4", "15 menit", "Membantu memasang pigura di dinding bila tempatnya sudah disiapkan", "Petugas"],
    ["5", "5 menit", "Foto serah terima dan foto pigura terpasang", "Petugas"],
  ], { align: [AlignmentType.CENTER, AlignmentType.CENTER, null, null] }),
  p(`Satu sekolah membutuhkan sekitar 45 menit ditambah waktu perjalanan. Hari pengantaran dimulai pukul 08.00 dan selesai sebelum jam pulang sekolah, yaitu WITA untuk Balikpapan dan WIB untuk Tuban.`, { before: 100 }),
];

// ---------- 5. Anggaran ----------
const bab5 = [
  h1("5. Anggaran"),
  h2("5.1 Dasar Penyusunan"),
  bullet(`Cetak, pigura, kemasan, dan paku dihitung satu set per sekolah: ${N_BPP} untuk Balikpapan dan ${N_TBN} untuk Tuban. Desain dihitung dua, satu per kota.`),
  bullet(`Distribusi dihitung dua hari di Balikpapan dan tiga hari di Tuban, dengan satu mobil, satu sopir, dan satu petugas di tiap kota. Petugas dan sopir berasal dari kota masing-masing, tanpa biaya perjalanan tim dari Yogyakarta.`),
  bullet(`Harga cetak dan pigura mengikuti harga pasar. Harga Balikpapan sedikit di atas Tuban karena harga bahan dan jasa di Kalimantan Timur lebih tinggi.`),
  bullet(`Fee manajemen 10 persen dari subtotal, sama dengan dua kegiatan PIED sebelumnya.`),
  h2("5.2 Rincian Anggaran"),
  tabelAnggaran(),
  new Paragraph({ spacing: { before: 160, after: 40 }, children: [new TextRun({ text: "Catatan *)", bold: true, size: 18 })] }),
  p(`Rata-rata biaya sekitar Rp ${n(PER_SEKOLAH)} per sekolah, sudah termasuk desain, cetak, pigura, pengantaran, dan laporan.`, { after: 40, run: { size: 18 } }),
  p(`[ISI TIM: tulis "Anggaran di atas sudah termasuk pajak" atau tambahkan baris PPN sesuai status PKP. Harga cetak dan pigura dikunci setelah penawaran tertulis dari tiga vendor di setiap kota]`, { after: 40, run: { size: 18 } }),
  p(`Anggaran bersifat estimatif dan masih dapat dinegosiasikan sesuai kesepakatan bersama.`, { run: { size: 18 } }),
];

// ---------- 6. Penutup ----------
const bab6 = [
  h1("6. Penutup"),
  p(`Kami mengerjakan desain, cetak, pigura, pengantaran, dan laporan artefak ini sebagai lanjutan dari dua kegiatan PIED 2026. Untuk memulai, kami memerlukan persetujuan proposal, daftar ${N_BPP} sekolah Balikpapan, dan logo resmi Pertamina Foundation. Kami berharap proposal ini menjadi dasar diskusi lebih lanjut. Jadwal dan jumlah sekolah dapat kami sesuaikan dengan arahan Bapak/Ibu.`),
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
  console.log("subtotal", n(SUBTOTAL), "fee", n(FEE), "total", n(TOTAL), "per sekolah", n(PER_SEKOLAH));
  for (const g of kelompok) console.log(g.kode, g.nama, n(g.total));
  console.log("murid Tuban", murid(TUBAN), "SD", SD.length, murid(SD), "MI", MI.length, murid(MI));
});
