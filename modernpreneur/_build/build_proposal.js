// Membuat proposal docx Modernpreneur versi 13: dua kelas online (Januari dan Ramadan) lalu satu kelas offline di Jakarta. Honor Mas Putra dan jasa pengelolaan Sanggabiz dibayar lebih dulu, laba kelas online dibagi 50:50 dengan risiko bersama, laba kelas offline 70:30 (Sanggabiz:Modernpreneur) dengan honor dijamin. Arsip: build_proposal_v1.js sampai build_proposal_v12.js
// Semua angka harga, anggaran, dan hasil dihitung di berkas ini. Ringkasan hitungan dicetak ke layar untuk catatan tim.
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
// ANGKA v13
// Harga mengikuti STANDAR-HARGA.md, 02-RISET-HARGA-JAKARTA.md, dan 03-RISET-PASAR-OFFLINE.md
// Skema dan target dari catatan tim bagian 21 - 23
// =====================================================================
const PLATFORM_TXT = "3,5";
const PLATFORM = 0.035; // Loket, tarif standar termasuk PPN. Dipakai juga untuk kelas online sebagai angka aman
const BAGI = { K1: 0.5, K2: 0.5, W: 0.7 }; // bagian Sanggabiz dari laba kelas
const pct = (k) => [Math.round(BAGI[k] * 100), Math.round((1 - BAGI[k]) * 100)];
const HONOR_JAM = 1000000; // STANDAR-HARGA.md 4A, standar narasumber pakar
const ZOOM_BATAS = 100, ZOOM_TAMBAH = 900000; // [E] tambahan kapasitas di atas 100 peserta, cek harga resmi
const HARGA = {
  K1: { nama: "Kelas online 1", tingkat: [
    { nama: "Early bird", harga: 99000, n: 20, ket: "20 kursi pertama, 5 - 10 Januari" },
    { nama: "Pre-sale", harga: 129000, n: 25, ket: "11 - 19 Januari" },
    { nama: "Harga normal", harga: 149000, n: 15, ket: "20 - 26 Januari" },
  ] },
  K2: { nama: "Kelas online 2", tingkat: [
    { nama: "Early bird", harga: 139000, n: 15, ket: "15 kursi, alumni kelas online 1 lebih dulu, 30 Januari - 5 Februari" },
    { nama: "Pre-sale", harga: 169000, n: 15, ket: "6 - 13 Februari" },
    { nama: "Harga normal", harga: 199000, n: 10, ket: "14 - 20 Februari" },
  ] },
  W: { nama: "Kelas offline", tandaJadi: 500000, tingkat: [
    { nama: "Early bird", harga: 1750000, n: 10, ket: "10 kursi untuk alumni kelas online, 30 Januari - 28 Februari" },
    { nama: "Pre-sale", harga: 2000000, n: 12, ket: "1 - 21 Maret, berhenti 3 - 15 Maret selama libur Lebaran" },
    { nama: "Harga normal", harga: 2500000, n: 8, ket: "22 Maret - 10 April" },
  ] },
};
const TARGET = { K1: 60, K2: 40, W: 30 };
const avg = (k) => { const t = HARGA[k].tingkat; return t.reduce((a, x) => a + x.harga * x.n, 0) / t.reduce((a, x) => a + x.n, 0); };
const kotor = (k, n) => n * avg(k);
const bersih = (k, n) => kotor(k, n) * (1 - PLATFORM);
const sebaran = (k) => HARGA[k].tingkat.map((t) => t.n).join(", ");

// Kelas offline: pendamping praktik 1 per 10 peserta, minimal 2. Tim di lokasi: Mas Putra, manajer proyek, MC, 3 kru, dokumentasi, ditambah pendamping
const pendamping = (n) => Math.max(2, Math.ceil(n / 10));
const timLokasi = (n) => 7 + pendamping(n);
const KAP_W = 40;

// Baris anggaran: [kelompok, uraian, volume(n), satuan, harga satuan, kode]
// H = honor Mas Putra, L = dibayar ke pihak lain, S = jasa pengelolaan Sanggabiz (tarif paruh waktu dan freelance, [E])
const ROWS = {
  K1: [
    ["Narasumber", "Honor narasumber Mas Putra, kelas 90 menit (1,5 jam)", () => 1.5, "jam", HONOR_JAM, "H"],
    ["Promosi", "Dana iklan Meta tahap uji, 5 - 7 hari", () => 1, "paket", 500000, "L"],
    ["Promosi", "Dana iklan Meta tahap lanjutan, hanya bila hasil uji memenuhi batas", () => 1, "paket", 1000000, "L"],
    ["Kelas", `Tambahan kapasitas Zoom 1 bulan, hanya bila peserta lebih dari ${ZOOM_BATAS}`, (n) => (n > ZOOM_BATAS ? 1 : 0), "bulan", ZOOM_TAMBAH, "L"],
    ["Jasa", "Admin pendaftaran dan layanan WhatsApp, 3 minggu paruh waktu", () => 1, "paket", 1000000, "S"],
    ["Jasa", "Halaman pendaftaran dan formulir penyaring", () => 1, "paket", 500000, "S"],
    ["Jasa", "Desain konten promosi", () => 1, "paket", 1000000, "S"],
    ["Jasa", "Pengelolaan iklan", () => 1, "kelas", 500000, "S"],
    ["Jasa", "Operator Zoom dan moderator", () => 1, "sesi", 500000, "S"],
  ],
  K2: [
    ["Narasumber", "Honor narasumber Mas Putra, kelas 90 menit (1,5 jam)", () => 1.5, "jam", HONOR_JAM, "H"],
    ["Promosi", "Dana iklan Meta tahap uji, 5 - 7 hari", () => 1, "paket", 500000, "L"],
    ["Promosi", "Dana iklan Meta tahap lanjutan, hanya bila hasil uji memenuhi batas", () => 1, "paket", 1000000, "L"],
    ["Kelas", `Tambahan kapasitas Zoom 1 bulan, hanya bila peserta lebih dari ${ZOOM_BATAS}`, (n) => (n > ZOOM_BATAS ? 1 : 0), "bulan", ZOOM_TAMBAH, "L"],
    ["Jasa", "Admin pendaftaran dan layanan WhatsApp, 3 minggu paruh waktu", () => 1, "paket", 1000000, "S"],
    ["Jasa", "Desain konten promosi bersama program B2C Ramadan", () => 1, "paket", 750000, "S"],
    ["Jasa", "Pengelolaan iklan", () => 1, "kelas", 500000, "S"],
    ["Jasa", "Operator Zoom dan moderator", () => 1, "sesi", 500000, "S"],
  ],
  W: [
    ["Narasumber", "Honor narasumber Mas Putra, hari kelas (6 jam mengajar)", () => 6, "jam", HONOR_JAM, "H"],
    ["Narasumber", "Honor narasumber Mas Putra, sesi tindak lanjut lewat Zoom", () => 1, "jam", HONOR_JAM, "H"],
    ["Promosi", "Dana iklan Meta, sasaran Jabodetabek, Maret - April", () => 1, "paket", 3000000, "L"],
    ["Hari kelas", "Paket meeting sehari penuh: ruang, 2 rehat kopi, 1 makan siang. Peserta ditambah tim di lokasi", (n) => n + timLokasi(n), "orang", 380000, "L"],
    ["Hari kelas", "Pendamping praktik landing page, 1 orang untuk 10 peserta", (n) => pendamping(n), "orang-hari", 600000, "L"],
    ["Hari kelas", "MC", () => 1, "acara", 750000, "L"],
    ["Hari kelas", "Kru lepas: registrasi, logistik, operator", () => 3, "orang-hari", 350000, "L"],
    ["Hari kelas", "Buku kerja, kartu alat kerja, tanda nama, pulpen, e-sertifikat", (n) => n, "set", 85000, "L"],
    ["Hari kelas", "X-banner 60 x 160 cm", () => 2, "unit", 150000, "L"],
    ["Hari kelas", "Modem dan kuota internet cadangan", () => 1, "paket", 350000, "L"],
    ["Hari kelas", "Terminal listrik tambahan untuk laptop peserta", () => 1, "paket", 300000, "L"],
    ["Hari kelas", "Dokumentasi foto, video sorotan, 5 reels", () => 1, "paket", 3000000, "L"],
    ["Hari kelas", "Transport lokal tim dan kebutuhan hari kelas", () => 1, "paket", 500000, "L"],
    ["Hari kelas", "Perjalanan manajer proyek Yogyakarta - Jakarta, kereta pulang pergi", () => 1, "orang", 1000000, "L"],
    ["Hari kelas", "Menginap manajer proyek, 1 malam", () => 1, "kamar", 600000, "L"],
    ["Jasa", "Admin penjualan dan layanan peserta, 1,5 bulan paruh waktu", () => 1.5, "bulan", 1500000, "S"],
    ["Jasa", "Desain konten promosi", () => 1, "paket", 1000000, "S"],
    ["Jasa", "Pengelolaan iklan", () => 1, "bulan", 1500000, "S"],
    ["Jasa", "Koordinator acara: tempat, vendor, dan tenaga lepas", () => 1, "paket", 3000000, "S"],
    ["Jasa", "Desain buku kerja dan alat kerja dari materi Mas Putra", () => 1, "paket", 2500000, "S"],
    ["Jasa", "Admin grup pendampingan 14 hari", () => 1, "paket", 750000, "S"],
  ],
};
const biaya = (k, n, kode) => ROWS[k].filter((r) => !kode || r[5] === kode).reduce((a, r) => a + r[2](n) * r[4], 0);
const JASA = { K1: biaya("K1", 1, "S"), K2: biaya("K2", 1, "S"), W: biaya("W", 1, "S") };
const JASA_TOTAL = JASA.K1 + JASA.K2 + JASA.W;

// Tim inti Sanggabiz pada tarif penuh, hanya untuk catatan internal (tidak dicetak di proposal)
const TIM_TOTAL = 36200000;

const cari = (f, max) => { for (let n = 1; n <= max; n++) if (f(n)) return n; return 999; };
const BE_L = {}, BE_H = {}, BE = {};
for (const k of ["K1", "K2", "W"]) {
  BE_L[k] = cari((n) => bersih(k, n) - biaya(k, n, "L") >= 0, 500);
  BE_H[k] = cari((n) => bersih(k, n) - biaya(k, n, "L") - biaya(k, n, "H") >= 0, 500);
  BE[k] = cari((n) => bersih(k, n) - biaya(k, n) >= 0, 500);
}
const GATE = { K1_lanjut: BE.K1, K1_ubah: BE_H.K1, TJ_lanjut: HARGA.W.tingkat[0].n, TJ_ubah: 6, LUNAS_lanjut: BE.W, LUNAS_ubah: BE_H.W };

// Skenario dengan urutan pembayaran v13:
// 1 biaya pihak lain, 2 honor Mas Putra dan jasa Sanggabiz, 3 sisa dibagi.
// Online: bila uang kurang, honor dan jasa turun sebanding. Kekurangan biaya pihak lain dibawa ke kelas berikutnya.
// Offline: honor Mas Putra dijamin Sanggabiz, jasa Sanggabiz turun lebih dulu.
function skenario(nama, ket, n1, n2, nw) {
  const urut = [["K1", n1], ["K2", n2], ["W", nw]].filter(([, n]) => n > 0);
  let carry = 0, sbLaba = 0, mpLaba = 0, honor = 0, jasa = 0, pBersih = 0, bVendor = 0, labaTotal = 0;
  const per = {};
  for (const [k, n] of urut) {
    const L = biaya(k, n, "L"), H = biaya(k, n, "H"), J = biaya(k, n, "S"), b = bersih(k, n);
    const carryIn = carry;
    let avail = b - L + carry; carry = 0;
    let hP = 0, jP = 0, sisa = 0;
    if (k !== "W") {
      if (avail >= H + J) { hP = H; jP = J; sisa = avail - H - J; }
      else if (avail > 0) { hP = avail * H / (H + J); jP = avail * J / (H + J); }
      else carry = avail;
    } else {
      hP = H; avail -= H;
      if (avail >= J) { jP = J; sisa = avail - J; } else jP = avail;
    }
    const s = sisa * BAGI[k], m = sisa * (1 - BAGI[k]);
    sbLaba += s; mpLaba += m; honor += hP; jasa += jP; pBersih += b; bVendor += L; labaTotal += sisa;
    per[k] = { n, kotor: kotor(k, n), fee: kotor(k, n) * PLATFORM, bersih: b, vendor: L, carryIn, honorPenuh: H, honor: hP, jasaPenuh: J, jasa: jP, laba: sisa, sb: s, mp: m };
  }
  const sbAkhir = carry;
  return { nama, ket, n1, n2, nw, per, honor, jasa, mpLaba, sbLaba, sbAkhir, mp: honor + mpLaba, sb: jasa + sbLaba + sbAkhir, pBersih, bVendor, labaTotal };
}
const SK = [
  skenario("Berhenti setelah kelas online 1", "25 pembeli, kelas lain tidak dibuka", 25, 0, 0),
  skenario("Dua kelas online saja", "60 dan 40 pembeli, kelas offline ditunda", 60, 40, 0),
  skenario("Kelas offline di batas lanjut", `60 dan 40 pembeli, ${BE.W} peserta offline`, 60, 40, BE.W),
  skenario("Target", "60 dan 40 pembeli, 30 peserta offline", 60, 40, 30),
  skenario("Optimis", "100 dan 60 pembeli, 40 peserta offline", 100, 60, 40),
];
const [S_B, S_ON, S_BB, S, SO] = SK;
const HPP = Object.fromEntries(["K1", "K2", "W"].map((k) => [k, biaya(k, TARGET[k]) / TARGET[k]]));

console.log(JSON.stringify({
  avg: { K1: avg("K1"), K2: avg("K2"), W: avg("W") }, JASA, JASA_TOTAL, BE_L, BE_H, BE, GATE, HPP,
  biayaTarget: { K1: biaya("K1", 60), K2: biaya("K2", 40), W: biaya("W", 30), WL: biaya("W", 30, "L") },
  SK: SK.map((v) => ({ nama: v.nama, mp: Math.round(v.mp), sb: Math.round(v.sb), honor: Math.round(v.honor), jasa: Math.round(v.jasa), mpLaba: Math.round(v.mpLaba), sbLaba: Math.round(v.sbLaba), sbAkhir: Math.round(v.sbAkhir), sbVsTimPenuh: Math.round(v.sb - TIM_TOTAL) })),
}, null, 1));

// =====================================================================
// ISI DOKUMEN
// =====================================================================
const none = (c) => ({ style: BorderStyle.NONE, size: 0, color: c });
const VERSI = "Versi 13, 21 Desember 2026";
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
          new Paragraph({ spacing: { after: 2200 }, children: [new ImageRun({ type: "png", data: fs.readFileSync(A("logo_white.png")), transformation: { width: 150, height: 30 } })] }),
          new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "PROPOSAL KERJA SAMA", font: FONT, bold: true, size: 20, color: GOLD, characterSpacing: 60 })] }),
          new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: "Program Modernpreneur 2027: Dua Kelas Online dan Satu Kelas Offline di Jakarta", font: FONT, bold: true, size: 46, color: "FFFFFF" })] }),
          new Paragraph({ spacing: { after: 1800 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } }, children: [new TextRun({ text: "Kelas yang memandu karyawan berpengalaman mengemas keahliannya menjadi jasa coaching atau training yang dijalankan secara digital. Dua kelas online menyiapkan bahan dan peserta, kelas offline membangun sarana bisnisnya", font: FONT, size: 24, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Disiapkan untuk Mas Putra, Founder Modernpreneur, untuk pertemuan kedua", font: FONT, size: 22, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Diajukan oleh Sanggabiz", font: FONT, bold: true, size: 22, color: "FFFFFF" })] }),
          new Paragraph({ children: [new TextRun({ text: VERSI, font: FONT, size: 22, color: "DCE6F2" })] }),
        ],
      })],
    })],
  }),
  spacer(300),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [3212, 3213, 3213],
    rows: [new TableRow({ children: [
      ["60 dan 40 peserta", "Dua kelas online: 26 Januari dan 20 Februari 2027 (Ramadan), lewat Zoom"],
      ["30 peserta", "Satu kelas offline: Sabtu 17 April 2027 di Jakarta, dengan pendampingan 14 hari"],
      ["50 : 50 dan 70 : 30", "Laba kelas online dibagi rata, laba kelas offline 70 persen Sanggabiz. Setelah honor Mas Putra dan jasa Sanggabiz"],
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

const V = require("./visual");
function visImg(vis, name) {
  const v = vis[name], w = 640, h = Math.round(640 * v.h / v.w);
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new ImageRun({
    type: "svg", data: fs.readFileSync(v.svg), transformation: { width: w, height: h },
    fallback: { type: "png", data: fs.readFileSync(v.png) },
  })] });
}
const tanya = (judul, inti) => [h3(judul), p(inti, { after: 60, run: { bold: true, size: 18 } })];
const hrg = (k) => "Rp " + HARGA[k].tingkat.map((t) => rp(t.harga)).join(" / ");
const hrgPanjang = (k) => HARGA[k].tingkat.map((t) => `${t.nama} ${fmt(t.harga)}`).join(", ");
const ATURAN = "Uang tiket masuk ke rekening Sanggabiz. Dari pendapatan bersih dibayar lebih dulu biaya ke pihak lain, lalu honor Mas Putra dan jasa pengelolaan Sanggabiz. Sisanya dibagi. Kelas online: risiko ditanggung bersama, laba dibagi rata. Kelas offline: modal dan risiko dipegang Sanggabiz, honor Mas Putra dijamin, laba dibagi 70 persen Sanggabiz dan 30 persen Modernpreneur. Mas Putra tidak pernah mengeluarkan uang.";
const visSpecs = {
  "v13-alur": V.alurTigaKelas({
    kelas: [
      { label: "Kelas online 1", topik: "Expertise to Profitable Authority", tgl: "Selasa 26 Januari 2027, 19.30 - 21.00 WIB, Zoom", isi: "Memilih keahlian yang bisa dijual dan menentukan calon kliennya", hasil: `Peta keahlian dan profil calon klien. Target ${TARGET.K1} peserta`, harga: hrg("K1") },
      { label: "Kelas online 2", topik: "Diamond Offer, Ide Cuan Tambahan di Ramadan", tgl: "Sabtu 20 Februari 2027, 16.00 - 17.30 WIB, Zoom", isi: "Mengemas keahlian menjadi satu penawaran jasa coaching atau training", hasil: `Draf penawaran jasa. Target ${TARGET.K2} peserta`, harga: hrg("K2") },
      { offline: true, label: "Kelas offline", topik: "Lima tahap bisnis jasa digital", tgl: "Sabtu 17 April 2027, 08.00 - 17.00 WIB, Jakarta", isi: "Menguji penawaran, positioning, membangun landing page, menyiapkan konten, mencari calon klien. Pendampingan 14 hari setelahnya", hasil: `Landing page aktif, 3 konten siap unggah, daftar 20 calon klien. Target ${TARGET.W} peserta`, harga: hrg("W") },
    ],
    gerbang: [
      { tgl: "29 Jan", ukur: "pembeli kelas 1" },
      { tgl: "2 Mar", ukur: "early bird offline" },
    ],
    aturanJudul: "Aturan uang",
    aturan: ATURAN,
    sumber: "Harga ditulis early bird / pre-sale / harga normal. Kelas berikutnya hanya dibuka bila titik keputusan sebelumnya terpenuhi. Titik keputusan ketiga H-14 kelas offline, 3 April 2027",
  }),
  "v13-aliran-uang": V.aliranUang({
    judul: `Target: pendapatan bersih ${jt(S.pBersih)} dari tiga kelas`,
    segmen: [
      { label: "Biaya ke pihak lain", v: S.bVendor, c: "#9AA5B4", ket: "Iklan, tempat, konsumsi, pendamping, kru, cetak, dokumentasi" },
      { label: "Honor narasumber Mas Putra", v: S.honor, c: "#4F7DB3", ket: "Dibayar H+3 setiap kelas" },
      { label: "Jasa pengelolaan Sanggabiz", v: S.jasa, c: "#E8A800", t: "#1D1D1F", ket: "Admin, desain, iklan, operator, koordinator acara, buku kerja" },
      { label: "Bagian laba Modernpreneur", v: S.mpLaba, c: NAVY_HEX, ket: "50 persen laba kelas online, 30 persen laba kelas offline" },
      { label: "Bagian laba Sanggabiz", v: S.sbLaba, c: "#FFC00C", t: "#1D1D1F", ket: "50 persen laba kelas online, 70 persen laba kelas offline" },
    ],
    fmt: (v) => jt(v), fmtPendek: (v) => jt(v).replace("Rp ", "").replace(" juta", " jt"),
    kartu: [
      { judul: "Modernpreneur menerima", angka: jt(S.mp), isi: `Honor ${jt(S.honor)} ditambah bagian laba ${jt(S.mpLaba)}. Tanpa uang di depan, materi tetap milik Mas Putra.` },
      { judul: "Sanggabiz menerima", angka: jt(S.sb), isi: `Jasa pengelolaan ${jt(S.jasa)} ditambah bagian laba ${jt(S.sbLaba)}. Membiayai manajer proyek, modal di depan, dan risiko kelas offline.` },
    ],
    sumber: `Perkiraan Sanggabiz, 21 Desember 2026. ${TARGET.K1} dan ${TARGET.K2} pembeli kelas online, ${TARGET.W} peserta kelas offline. Rincian di Bab 5 dan 6`,
  }),
  "v13-hasil": V.hasilDuaPihak({
    legendMp: "Modernpreneur: honor ditambah bagian laba",
    legendSb: "Sanggabiz: jasa ditambah bagian laba",
    rows: SK.map((v) => ({ label: v.nama, ket: v.ket, mp: v.mp, sb: v.sb })),
    fmt: (v) => jt(v),
    sumber: "Perkiraan Sanggabiz, 21 Desember 2026. Jumlah pembeli adalah perkiraan, bukan janji. Rincian di Bab 6.2",
  }),
};

// ---------- Ringkasan ----------
function buatRingkasan(vis) {
  return [
    h1("Ringkasan", false),
    p("Proposal ini menjabarkan program Modernpreneur bersama Sanggabiz untuk 2027: dua kelas online, lalu satu kelas offline di Jakarta. Produk utamanya adalah kelas offline, yaitu kelas yang memandu karyawan level menengah mengemas keahliannya menjadi jasa coaching atau training yang dijalankan secara digital. Dua kelas online menyiapkan bahan dan peserta untuk kelas itu."),
    p("Kurikulum dan materi datang dari Mas Putra. Pemasaran, pendaftaran, dan penyelenggaraan dikerjakan Sanggabiz. Masing-masing dibayar untuk kerjanya lebih dulu, lalu sisanya dibagi. Di kelas online risiko ditanggung bersama dan laba dibagi rata. Di kelas offline modal dan risiko dipegang Sanggabiz, honor Mas Putra dijamin, dan laba dibagi 70 persen Sanggabiz dan 30 persen Modernpreneur."),
    ...tanya("Programnya", "Setiap kelas menghasilkan bahan untuk kelas berikutnya. Kelas berikutnya baru dibuka bila angka di titik keputusan terpenuhi."),
    visImg(vis, "v13-alur"),
    h3("Inti kerja sama"),
    table([2400, 7238], ["Hal", "Usulan"], [
      ["Target peserta", `Kelas online 1 ${TARGET.K1} peserta, kelas online 2 ${TARGET.K2} peserta, kelas offline ${TARGET.W} peserta (kapasitas ${KAP_W})`],
      ["Harga tiket", `Tiga tingkat: early bird, pre-sale, harga normal. Kelas online 1 ${hrg("K1")}. Kelas online 2 ${hrg("K2")}. Kelas offline ${hrg("W")}`],
      ["Honor Mas Putra", `${fmt(HONOR_JAM)} per jam mengajar: ${fmt(1.5 * HONOR_JAM)} untuk setiap kelas online dan ${fmt(7 * HONOR_JAM)} untuk kelas offline beserta sesi tindak lanjutnya. Honor kelas offline dijamin`],
      ["Jasa pengelolaan Sanggabiz", `${fmt(JASA_TOTAL)} untuk tiga kelas: admin, desain promosi, pengelolaan iklan, operator Zoom, koordinator acara, dan desain buku kerja. Rinciannya per baris di Bab 5`],
      ["Pembagian laba", "Kelas online 50 persen Sanggabiz dan 50 persen Modernpreneur. Kelas offline 70 persen Sanggabiz dan 30 persen Modernpreneur. Dihitung dan dibayar per kelas"],
      ["Uang dan laporan", "Uang tiket masuk ke rekening Sanggabiz. Mas Putra mendapat akses baca laporan penjualan dan pembukuan per kelas dengan bukti bayar"],
    ], { firstBold: true }),
    ...tanya("Ke mana uang program", `Bila ketiga kelas mencapai target, Modernpreneur menerima ${jt(S.mp)} dan Sanggabiz ${jt(S.sb)}.`),
    visImg(vis, "v13-aliran-uang"),
    ...tanya("Hasil kedua pihak di setiap kemungkinan", `Bila hanya kelas online 1 yang berjalan dengan ${S_B.n1} pembeli, Modernpreneur menerima ${jt(S_B.mp)} dan Sanggabiz ${jt(S_B.sb)}, tanpa ada yang menombok. Pada skenario optimis, hasilnya ${jt(SO.mp)} dan ${jt(SO.sb)}.`),
    visImg(vis, "v13-hasil"),
    h3("Keputusan yang kami minta di pertemuan ini"),
    ...numList([
      "Persetujuan tiga kelas, target peserta, harga tiga tingkat, dan tanggalnya.",
      "Persetujuan honor narasumber, jasa pengelolaan, pembagian laba 50:50 dan 70:30, serta pembagian risiko di Bab 4.",
      "Persetujuan angka di titik keputusan (Bab 7), supaya pendaftaran kelas online 1 bisa dibuka Selasa 5 Januari 2027.",
    ]),
  ];
}

// ---------- Bab 1 ----------
const bab1 = [
  h1("1. Produk dan Pesertanya"),
  h2("1.1 Kelas offline sebagai tujuan"),
  p("Kelas offline mengajarkan cara mengemas keahlian profesional menjadi jasa layanan digital. Fokusnya alur kerja dan proses bisnis yang dijalankan secara digital, dari menentukan jasa sampai mendapat calon klien. Peserta menyusun sarana bisnisnya sendiri lewat lima tahap:"),
  table([600, 2300, 3900, 2838], ["No", "Tahap", "Yang dikerjakan peserta", "Yang dibawa pulang"], [
    ["1", "Validasi produk dan pasar", "Menentukan jasa yang dijual dan siapa calon kliennya, lalu mengujinya ke sesama peserta", "Penawaran jasa yang sudah diuji"],
    ["2", "Digital positioning", "Menyusun cara memperkenalkan diri dan keahliannya di ranah digital", "Pernyataan positioning dan satu cerita hasil kerja"],
    ["3", "Infrastruktur bisnis", "Membangun landing page dari templat dan alur dari pesan masuk sampai pembayaran", "Landing page yang aktif"],
    ["4", "Kesiapan konten", "Menulis konten yang menjawab keraguan calon klien", "3 konten siap unggah dan kalender 30 hari"],
    ["5", "Akuisisi prospek", "Menyusun daftar calon klien dan pesan pembuka, lalu menjalankannya selama 14 hari", "Daftar 20 calon klien dan catatan responsnya"],
  ], { align: [AlignmentType.CENTER] }),
  p("Lima tahap ini sejalan dengan modul M.O.D.E.R.N milik Mas Putra: Map dan Offer di tahap 1, Domain di tahap 2, Ecosystem di tahap 3, Release di tahap 4 dan 5, dan Nurture di pendampingan setelah kelas.", { before: 120 }),
  h2("1.2 Siapa pesertanya"),
  p("Peserta adalah karyawan level menengah yang ingin berkarier atau menambah penghasilan sebagai coach atau trainer. Syarat utamanya, peserta sudah punya keahlian atau pengalaman di bidangnya. Kami usulkan pengalaman kerja minimal tiga tahun, ditulis di halaman pendaftaran dan ditanyakan di formulir."),
  p("Audiens Mas Putra cocok dengan sasaran ini. Data Instagram @masputra.ip per 27 November 2026 mencatat 68.170 followers, tiga dari empat berusia 25 - 44 tahun, dan 11.073 tinggal di Jabodetabek [1]. Kelas online menjangkau seluruh followers, lalu kelas offline di Jakarta mengambil peserta yang paling siap."),
  h2("1.3 Pembeda dari kelas lain"),
  p("Kelas coach dan trainer yang ada di Jakarta umumnya mengajarkan cara melatih dan memberi sertifikat [3]. Kelas ini mengajarkan hal yang terjadi sesudahnya: mengemas keahlian menjadi jasa, menjualnya, dan menjalankannya secara digital. Peserta pulang dengan sarana yang sudah jadi, bukan hanya catatan."),
];

// ---------- Bab 2 ----------
const bab2 = [
  h1("2. Tiga Kelas"),
  h2("2.1 Gambaran"),
  table([1700, 2100, 2500, 3338], ["Kelas", "Waktu", "Hasil peserta", "Yang dibuka di akhir kelas"], [
    ["Kelas online 1", "Selasa 26 Januari 2027, 19.30 - 21.00 WIB", "Peta keahlian dan profil calon klien", "Early bird kelas online 2 dan daftar minat kelas offline"],
    ["Kelas online 2", "Sabtu 20 Februari 2027, 16.00 - 17.30 WIB", "Draf penawaran jasa coaching atau training", `Sisa kursi early bird kelas offline dengan tanda jadi ${fmt(HARGA.W.tandaJadi)}, tenggat Ahad 28 Februari`],
    ["Kelas offline", "Sabtu 17 April 2027, 08.00 - 17.00 WIB, Jakarta", "Landing page aktif, konten, daftar calon klien", "Grup pendampingan 14 hari dan sesi tindak lanjut lewat Zoom"],
  ], { firstBold: true }),
  h2("2.2 Kelas online 1: Expertise to Profitable Authority"),
  p("Kelas 90 menit lewat Zoom untuk menentukan keahlian mana yang bisa menjadi penghasilan dan siapa yang paling membutuhkannya. Januari adalah bulan orang menyusun rencana tahun ini, dan jam 19.30 WIB jatuh di puncak aktivitas followers Mas Putra (18.00 - 21.00 WIB) [1]. Peserta mengisi lembar peta keahlian di kelas, dan dua atau tiga peserta dibedah langsung oleh Mas Putra."),
  h2("2.3 Kelas online 2: Diamond Offer, Ide Cuan Tambahan di Ramadan"),
  p("Kelas 90 menit di pekan kedua Ramadan, dikemas sebagai sesi program B2C Sanggabiz \"Ide Cuan Tambahan di Ramadan\". Peserta mengemas keahliannya menjadi satu penawaran jasa: hasil yang dituju, bentuk layanan, dan alasan calon klien memilihnya. Jam 16.00 WIB dipilih karena malam hari di bulan Ramadan terpakai untuk berbuka dan tarawih. Pilihan jam ditanyakan dulu di survei kelas online 1."),
  p("Peserta yang tidak ikut kelas online 1 tetap bisa mengikuti. Lembar peta keahlian dikirim saat mendaftar, dan 10 menit pertama kelas berisi ringkasannya. Sepuluh hari terakhir Ramadan dihindari karena iktikaf dan persiapan mudik."),
  h2("2.4 Kelas offline"),
  p("Kelas sehari penuh di Jakarta untuk paling banyak 40 peserta. Peserta membawa laptop dan dua bahan dari kelas online: peta keahlian dan draf penawaran. Peserta yang tidak ikut kelas online mengerjakan keduanya sebagai tugas sebelum kelas."),
  table([1500, 2400, 5738], ["Waktu", "Tahap", "Kegiatan"], [
    ["08.00 - 08.45", "Registrasi", "Daftar ulang, cek laptop dan internet, duduk per kelompok bidang keahlian"],
    ["08.45 - 10.15", "1. Validasi", "Mas Putra membedah contoh penawaran. Peserta menguji draf penawarannya berpasangan, lalu memperbaikinya"],
    ["10.15 - 10.30", "Rehat", ""],
    ["10.30 - 12.00", "2. Positioning", "Peserta menyusun pernyataan positioning, bio profil, dan satu cerita hasil kerja"],
    ["12.00 - 13.00", "Ishoma", ""],
    ["13.00 - 14.45", "3. Infrastruktur", "Peserta membangun landing page dari templat, dibantu pendamping per kelompok. Tombol WhatsApp dan alur pembayaran dipasang"],
    ["14.45 - 15.15", "Rehat dan salat Asar", ""],
    ["15.15 - 16.15", "4. Konten", "Peserta menulis tiga konten pertama dan mengisi kalender konten 30 hari"],
    ["16.15 - 16.50", "5. Akuisisi prospek", "Peserta menyusun daftar 20 calon klien dan pesan pembuka, lalu menetapkan target 14 hari"],
    ["16.50 - 17.00", "Penutup", "Komitmen 14 hari dan foto bersama"],
  ], { firstBold: true }),
  p("Setelah kelas, peserta masuk grup pendampingan 14 hari. Sesi tindak lanjut 60 menit lewat Zoom digelar Selasa 4 Mei 2027 pukul 19.30 WIB untuk membahas respons calon klien dan memperbaiki penawaran.", { before: 120 }),
  p("Alat kerja yang dibawa pulang: templat landing page, naskah balasan WhatsApp dari pesan pertama sampai pembayaran, kalender konten 30 hari, dan lembar pencatat calon klien. Silabus rinci tiap kelas kami susun setelah proposal ini disepakati."),
  h2("2.5 Target peserta dan asal pembeli"),
  p(`Target dibuat hati-hati. ${TARGET.K1} pembeli kelas online 1 setara 0,09 persen followers Mas Putra. Angka asal pembeli di bawah adalah perkiraan, dan kami cocokkan dengan riwayat webinar Mas Putra sebelum pendaftaran dibuka.`),
  table([1700, 2900, 1000, 4038], ["Kelas", "Siapa", "Target", "Perkiraan asal pembeli"], [
    ["Kelas online 1", "Karyawan dan profesional 25 - 44 tahun yang punya keahlian, dari seluruh Indonesia", String(TARGET.K1), "Sekitar 45 dari followers dan pelanggan Mas Putra, 15 dari jaringan dan alumni Sanggabiz"],
    ["Kelas online 2", "Sama dengan kelas online 1, ditambah peserta program B2C Ramadan", String(TARGET.K2), "Sekitar 15 alumni kelas online 1, 15 pembeli baru dari followers, 10 dari program B2C Ramadan dan jaringan Sanggabiz"],
    ["Kelas offline", "Karyawan level menengah berpengalaman yang tinggal di Jabodetabek", String(TARGET.W), "Sekitar 12 alumni kelas online, 10 pelanggan lama Mas Putra di Jabodetabek, 8 dari iklan Jabodetabek dan jaringan Sanggabiz"],
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.LEFT] }),
  p("Kelas offline paling bergantung pada pelanggan lama Mas Putra, karena alumni kelas online diperkirakan hanya mengisi sekitar 12 kursi. [ISI TIM: jumlah pelanggan program Mas Putra yang tinggal di Jabodetabek dan riwayat webinar: pendaftar, hadir, membeli]", { before: 120 }),
];

// ---------- Bab 3 Harga ----------
const selHarga = (k, i) => { const t = HARGA[k].tingkat[i]; return [fmt(t.harga), t.ket]; };
const bab3 = [
  h1("3. Harga Kelas"),
  h2("3.1 Tiga tingkat harga"),
  p("Ketiga kelas memakai tiga tingkat harga: early bird, pre-sale, dan harga normal. Early bird dibatasi kuota supaya pembeli yang cepat memutuskan dan alumni mendapat harga terbaik, sementara harga rata-rata tetap bisa diperkirakan."),
  table([1700, 2400, 2000, 2000, 1538], ["Kelas", "Early bird", "Pre-sale", "Harga normal", "Harga rata-rata"],
    ["K1", "K2", "W"].map((k) => [HARGA[k].nama, selHarga(k, 0), selHarga(k, 1), selHarga(k, 2), fmt(avg(k))]),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.RIGHT] }),
  p(`Harga rata-rata dihitung dari perkiraan sebaran pembeli pada target: ${sebaran("K1")} orang untuk kelas online 1, ${sebaran("K2")} untuk kelas online 2, dan ${sebaran("W")} untuk kelas offline, berurutan dari early bird sampai harga normal. Harga sudah termasuk pajak bila ada. [ISI TIM: perlakuan PPN atas tiket kelas]`, { before: 120 }),
  h2("3.2 Pembanding di pasar Jakarta"),
  table([3600, 2400, 3638], ["Produk", "Harga", "Bentuk"], [
    ["Satu Persen, webinar dan kelas online", "Mulai Rp 100.000 dan Rp 125.000", "Online"],
    ["Remote Skills Academy, workshop alumni", "Rp 599.000 - 999.000", "Tatap muka 1 hari, Jakarta"],
    ["SITRA ITS, Personal Branding Accelerator", "Rp 3.500.000 online, Rp 4.000.000 offline", "8 jam"],
    ["NCA Center, NLP Coaching Workshop", "Rp 2.500.000 - 3.500.000", "2 hari, Jakarta"],
    ["Infojasa, Training for Trainer", "Rp 4.000.000", "2 hari, Jakarta"],
    ["Certrova, Trainerpreneur", "Rp 3.500.000 - 5.500.000", "3 hari, Jakarta Barat"],
    ["Uma Hapsari, kelas offline bisnis", "Rp 6.900.000", "Sehari penuh, Jakarta Selatan"],
  ], { firstBold: true }),
  caption("Sumber: halaman harga publik 2025 - 2026, dikumpulkan 30 November dan 2 Desember 2026 [2] [3]"),
  p(`Harga normal kelas online 1 setara harga kelas online di pasar. Kelas coach dan trainer dijual sekitar Rp 1,2 - 2 juta per hari. Harga rata-rata kelas offline ini ${fmt(avg("W"))}, sedikit di atas rentang itu, karena peserta pulang dengan landing page yang jadi di hari kelas, pendampingan 14 hari, dan sesi tindak lanjut. Alumni kelas online bisa masuk dengan harga early bird ${fmt(HARGA.W.tingkat[0].harga)}.`),
  h2("3.3 Tanda jadi kelas offline"),
  ...numList([
    `Kursi early bird dan pre-sale bisa diamankan dengan tanda jadi ${fmt(HARGA.W.tandaJadi)}. Tanda jadi adalah bagian dari harga, bukan biaya tambahan. Pelunasan paling lambat Sabtu 3 April 2027.`,
    "Kursi harga normal dibayar penuh.",
    "Bila kelas batal atau digeser oleh penyelenggara, uang peserta dikembalikan penuh.",
    "Bila peserta berhalangan, kursi bisa dialihkan ke orang lain sampai H-3.",
  ]),
];

// ---------- Bab 4 Skema ----------
const [sbOn, mpOn] = pct("K1"), [sbOff, mpOff] = pct("W");
const bayarRows = [
  ["Honor kelas online 1", `${fmt(1.5 * HONOR_JAM)}, penuh mulai ${BE.K1} pembeli`, "Jumat 29 Januari 2027 (H+3)", fmt(S.per.K1.honor)],
  [`${mpOn} persen laba kelas online 1`, "Sesuai laba", "Selasa 9 Februari 2027 (H+14), bersama laporan", fmt(S.per.K1.mp)],
  ["Honor kelas online 2", `${fmt(1.5 * HONOR_JAM)}, penuh mulai ${BE.K2} pembeli`, "Selasa 23 Februari 2027 (H+3)", fmt(S.per.K2.honor)],
  [`${mpOn} persen laba kelas online 2`, "Sesuai laba", "Jumat 5 Maret 2027, sebelum libur Lebaran", fmt(S.per.K2.mp)],
  ["Honor kelas offline", `${fmt(6 * HONOR_JAM)}, dijamin`, "Selasa 20 April 2027 (H+3)", fmt(6 * HONOR_JAM)],
  ["Honor sesi tindak lanjut", `${fmt(HONOR_JAM)}, dijamin`, "Jumat 7 Mei 2027 (H+3)", fmt(HONOR_JAM)],
  [`${mpOff} persen laba kelas offline`, "Sesuai laba", "Jumat 14 Mei 2027, setelah semua biaya selesai", fmt(S.per.W.mp)],
];
const bab4 = [
  h1("4. Skema Kerja Sama"),
  h2("4.1 Peran masing-masing"),
  table([2700, 3700, 3238], ["Pekerjaan", "Sanggabiz", "Modernpreneur (Mas Putra)"], [
    ["Materi", "Mendesain slide, lembar kerja, buku kerja, dan alat kerja dari materi Mas Putra", "Kurikulum, isi materi, dan contoh kasus. Materi tetap milik Mas Putra"],
    ["Mengajar", "MC, moderator, operator Zoom, pendamping praktik", "Pembicara utama di ketiga kelas"],
    ["Pendaftaran dan pembayaran", "Halaman pendaftaran, formulir penyaring, pembayaran, layanan WhatsApp", "Memeriksa isi dan syarat peserta"],
    ["Promosi", "Konten, iklan, jaringan dan alumni Sanggabiz, program B2C Ramadan", "Unggahan dan siaran langsung Instagram, pesan ke pelanggan lama"],
    ["Kelas offline", "Tempat, konsumsi, perlengkapan, tenaga lepas, dokumentasi", "Hadir sehari penuh dan sesi tindak lanjut"],
    ["Modal di depan", "Iklan, uang muka tempat, dan pembayaran vendor", "Tidak ada"],
    ["Data dan laporan", "Lembar data bersama, laporan per kelas", "Ikut membaca laporan dan memutuskan di titik keputusan"],
  ], { firstBold: true }),
  h2("4.2 Urutan pembayaran setiap kelas"),
  ...numList([
    "Uang tiket masuk ke rekening Sanggabiz sebagai penyelenggara. Mas Putra mendapat akses baca laporan penjualan sejak pendaftaran dibuka.",
    `Pendapatan bersih adalah uang tiket setelah biaya platform pembayaran ${PLATFORM_TXT} persen.`,
    "Pertama, biaya ke pihak lain dikembalikan ke Sanggabiz yang menalanginya: iklan, Zoom, tempat, konsumsi, pendamping, kru, cetak, dan dokumentasi.",
    "Kedua, honor narasumber Mas Putra dan jasa pengelolaan Sanggabiz dibayar.",
    `Ketiga, sisanya adalah laba kelas. Laba kelas online dibagi ${sbOn} persen Sanggabiz dan ${mpOn} persen Modernpreneur. Laba kelas offline dibagi ${sbOff} persen Sanggabiz dan ${mpOff} persen Modernpreneur.`,
    "Biaya di luar Bab 5 hanya dibebankan ke program setelah disetujui kedua pihak. Pembukuan setiap kelas dibuka kepada Mas Putra lengkap dengan bukti bayar.",
  ]),
  h2("4.3 Pembagian risiko"),
  table([2600, 3519, 3519], ["Hal", "Kelas online", "Kelas offline"], [
    ["Yang menalangi biaya", "Sanggabiz", "Sanggabiz"],
    ["Bila peserta di bawah titik impas", "Honor Mas Putra dan jasa Sanggabiz turun bersama, sebanding besarnya", "Honor Mas Putra tetap dibayar penuh. Jasa Sanggabiz yang turun lebih dulu"],
    ["Bila uang tiket tidak menutup biaya ke pihak lain", "Kekurangan ditutup dari kelas berikutnya. Bila program berhenti, ditanggung Sanggabiz", "Ditanggung Sanggabiz"],
    ["Pembagian laba", `${sbOn} : ${mpOn}`, `${sbOff} persen Sanggabiz, ${mpOff} persen Modernpreneur`],
    ["Alasannya", "Risiko ditanggung bersama, jadi laba dibagi rata", "Modal tempat dan risiko rugi dipegang Sanggabiz, jadi bagiannya lebih besar"],
  ], { firstBold: true }),
  p("Mas Putra tidak pernah mengeluarkan uang. Yang dipertaruhkan hanya honor kelas online bila pesertanya sedikit. Di sisi lain, Sanggabiz tidak memasang tarif penuh untuk timnya: jasa pengelolaan dihitung dengan tarif paruh waktu dan tenaga lepas, dan manajer proyek dibayar dari bagian laba Sanggabiz.", { before: 120 }),
  h2("4.4 Skema pembayaran Mas Putra"),
  p(`Honor kelas online dibayar penuh bila pembeli mencapai titik impas (${BE.K1} dan ${BE.K2} pembeli). Honor kelas offline dijamin berapa pun pesertanya. Kolom terakhir menunjukkan besarnya bila ketiga kelas mencapai target.`),
  table([2700, 2200, 2838, 1900], ["Komponen", "Besar", "Waktu bayar", "Pada target"], [
    ...bayarRows,
    { total: "Jumlah yang diterima Modernpreneur pada target", value: fmt(S.mp) },
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.RIGHT] }),
  p("Honor narasumber dipotong PPh Pasal 21 sesuai ketentuan, dan bukti potong diberikan. [ISI TIM: bentuk usaha Modernpreneur untuk perlakuan pajak bagian laba]", { before: 120 }),
  h2("4.5 Jasa pengelolaan Sanggabiz"),
  table([1800, 5938, 1900], ["Kelas", "Pekerjaan", "Jasa"], [
    ...["K1", "K2", "W"].map((k) => [HARGA[k].nama, ROWS[k].filter((r) => r[5] === "S").map((r, i) => { const t = r[1].split(",")[0]; return i ? t[0].toLowerCase() + t.slice(1) : t; }).join(", "), fmt(JASA[k])]),
    { total: "Jumlah", value: fmt(JASA_TOTAL) },
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.RIGHT] }),
  p("Di luar jasa ini, Sanggabiz membiayai sendiri manajer proyek, laporan, dan modal di depan dari bagian labanya.", { before: 120 }),
  h2("4.6 Yang dipakai bersama"),
  ...numList([
    "Materi tetap milik Mas Putra.",
    "Buku kerja dan alat kerja yang didesain Sanggabiz dari materi Mas Putra boleh dipakai Mas Putra setelah program.",
    "Daftar peserta yang setuju dihubungi dipakai kedua pihak, dijaga dengan perjanjian kerahasiaan data.",
    "Foto, video, dan testimoni kelas boleh dipakai kedua pihak untuk promosi.",
  ]),
];

// ---------- Bab 5 Anggaran ----------
const KEL = [["L", "Biaya ke pihak lain"], ["H", "Honor narasumber Mas Putra"], ["S", "Jasa pengelolaan Sanggabiz"]];
function tabelAnggaran(k, n) {
  const out = [];
  let no = 0;
  for (const [kode, judul] of KEL) {
    const rs = ROWS[k].filter((r) => r[5] === kode && r[2](n) > 0);
    out.push({ group: judul });
    rs.forEach((r) => out.push([String(++no), r[1], String(r[2](n)).replace(".", ","), r[3], fmt(r[4]), fmt(r[2](n) * r[4])]));
    out.push({ total: `Jumlah ${judul.toLowerCase().replace("mas putra", "Mas Putra").replace("sanggabiz", "Sanggabiz")}`, value: fmt(biaya(k, n, kode)), fill: "F7F9FC" });
  }
  out.push({ total: "Biaya program", value: fmt(biaya(k, n)) });
  return table([500, 4300, 900, 1200, 1300, 1438], ["No", "Uraian", "Vol", "Satuan", "Harga satuan", "Jumlah"], out,
    { align: [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] });
}
const bab5 = [
  h1("5. Anggaran Setiap Kelas"),
  p("Tabel di bab ini berisi biaya program, yaitu biaya yang dibayar dari pendapatan sebelum laba dibagi. Angka ditampilkan pada jumlah peserta target. Baris tempat, pendamping, dan perlengkapan kelas offline mengikuti jumlah peserta yang membayar. Tarif jasa pengelolaan adalah tarif paruh waktu dan tenaga lepas."),
  h2(`5.1 Kelas online 1 (${TARGET.K1} pembeli)`),
  tabelAnggaran("K1", TARGET.K1),
  h2(`5.2 Kelas online 2 (${TARGET.K2} pembeli)`),
  tabelAnggaran("K2", TARGET.K2),
  p(`Zoom memakai akun berbayar yang sudah ada, cukup untuk ${ZOOM_BATAS} peserta. Iklan tahap lanjutan hanya dijalankan bila hasil iklan tahap uji memenuhi batas.`, { before: 100 }),
  h2(`5.3 Kelas offline (${TARGET.W} peserta)`),
  tabelAnggaran("W", TARGET.W),
  p(`Paket meeting dihitung untuk ${TARGET.W} peserta ditambah ${timLokasi(TARGET.W)} orang tim di lokasi. Harga Rp 380.000 adalah angka atas pembanding paket sehari penuh di Jakarta (Rp 350.000 - 380.000) [4]. Semua harga vendor dikunci dengan penawaran tertulis sebelum dibayar.`, { before: 100 }),
];

// ---------- Bab 6 Hasil ----------
const kolomKelas = ["K1", "K2", "W"];
const barisHasil = [
  ["Peserta membayar", (o) => String(o.n), (o) => o.n],
  ["Uang tiket", (o) => fmt(o.kotor), (o) => o.kotor],
  [`Biaya platform pembayaran ${PLATFORM_TXT} persen`, (o) => fmt(-o.fee), (o) => -o.fee],
  ["Pendapatan bersih", (o) => fmt(o.bersih), (o) => o.bersih],
  ["Biaya ke pihak lain", (o) => fmt(-o.vendor), (o) => -o.vendor],
  ["Honor narasumber Mas Putra", (o) => fmt(-o.honor), (o) => -o.honor],
  ["Jasa pengelolaan Sanggabiz", (o) => fmt(-o.jasa), (o) => -o.jasa],
  ["Laba kelas", (o) => fmt(o.laba), (o) => o.laba],
  [`Bagian laba Sanggabiz (${sbOn} / ${sbOn} / ${sbOff} persen)`, (o) => fmt(o.sb), (o) => o.sb],
  [`Bagian laba Modernpreneur (${mpOn} / ${mpOn} / ${mpOff} persen)`, (o) => fmt(o.mp), (o) => o.mp],
  ["Diterima Modernpreneur (honor dan bagian laba)", (o) => fmt(o.honor + o.mp), (o) => o.honor + o.mp],
  ["Diterima Sanggabiz (jasa dan bagian laba)", (o) => fmt(o.jasa + o.sb), (o) => o.jasa + o.sb],
];
const bab6 = [
  h1("6. Hasil untuk Kedua Pihak"),
  h2("6.1 Hitungan bila ketiga kelas mencapai target"),
  table([3238, 1600, 1600, 1600, 1600], ["", "Kelas online 1", "Kelas online 2", "Kelas offline", "Jumlah"],
    barisHasil.map(([lab, f, v], i) => {
      const t = kolomKelas.reduce((a, k) => a + v(S.per[k]), 0);
      return [{ text: lab, bold: i >= 7 }, ...kolomKelas.map((k) => ({ text: f(S.per[k]), bold: i >= 7 })), { text: i === 0 ? String(t) : fmt(t), bold: true }];
    }),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  h2("6.2 Lima kemungkinan"),
  p("Jumlah pembeli di bawah adalah perkiraan untuk merencanakan, bukan janji. Angka nyata dari kelas online 1 menggantikan perkiraan ini."),
  table([3000, 3238, 1700, 1700], ["Kemungkinan", "Pembeli", "Modernpreneur", "Sanggabiz"],
    SK.map((v) => [v.nama, v.ket, fmt(v.mp), fmt(v.sb)]),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p(`Bila kelas online 1 tidak terjual sama sekali, iklan tahap lanjutan tidak dijalankan dan Sanggabiz menanggung iklan tahap uji ${fmt(500000)}. Mas Putra tidak menanggung apa pun selain waktunya.`, { before: 120 }),
  h2("6.3 Yang didapat Mas Putra"),
  ...numList([
    `Honor ${fmt(HONOR_JAM)} per jam mengajar, sesuai standar honor narasumber pakar yang kami pakai.`,
    "Laba kelas online dibagi rata, karena di kelas itu audiens Mas Putra paling berperan dan risikonya ditanggung bersama.",
    "Tidak mengurus pemasaran, pendaftaran, admin, tempat, dan tenaga lepas, serta tidak mengeluarkan uang di depan.",
    "Buku kerja dan alat kerja yang sudah didesain, foto dan video kelas untuk konten, testimoni alumni, dan daftar peserta yang setuju dihubungi.",
    "Alumni yang siap ditawari program lanjutan. Cara menawarkannya dibahas terpisah.",
  ]),
];

// ---------- Bab 7 Keputusan ----------
const bab7 = [
  h1("7. Biaya per Peserta, Titik Impas, dan Titik Keputusan"),
  h2("7.1 Biaya per peserta (HPP)"),
  p("HPP adalah seluruh biaya kelas dibagi jumlah peserta: biaya ke pihak lain, honor Mas Putra, dan jasa Sanggabiz. Sebagian besar biaya tetap, sehingga HPP turun bila peserta bertambah."),
  table([2000, 1900, 1900, 1900, 1938], ["Kelas", "Harga rata-rata", "Uang masuk per peserta", "HPP pada target", "Sisa per peserta"],
    kolomKelas.map((k) => [`${HARGA[k].nama} (${TARGET[k]})`, fmt(avg(k)), fmt(avg(k) * (1 - PLATFORM)), fmt(HPP[k]), fmt(avg(k) * (1 - PLATFORM) - HPP[k])]),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p(`Biaya kelas offline yang ikut jumlah peserta sekitar ${fmt(380000 + 85000 + Math.round(avg("W") * PLATFORM / 1000) * 1000)} per orang: paket meeting, buku kerja dan perlengkapan, serta biaya platform. Ditambah satu pendamping untuk setiap 10 peserta.`, { before: 120 }),
  h2("7.2 Titik impas"),
  p("Titik impas dihitung bertingkat, sesuai urutan pembayaran di Bab 4.2. Impas penuh berarti semua biaya, honor, dan jasa sudah tertutup."),
  table([2000, 1900, 1900, 1900, 1938], ["Kelas", "Biaya ke pihak lain tertutup", "Ditambah honor Mas Putra", "Impas penuh", "Target"],
    kolomKelas.map((k) => [HARGA[k].nama, `${BE_L[k]} peserta`, `${BE_H[k]} peserta`, `${BE[k]} peserta`, `${TARGET[k]} peserta`]),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.CENTER] }),
  p("Kelas online dirancang untuk impas dengan sedikit laba. Tugasnya mengisi kelas offline dan membayar kerja kedua pihak. Laba utama program ada di kelas offline.", { before: 120 }),
  h2("7.3 Titik keputusan"),
  p("Angka di bawah kami usulkan dari titik impas. Angka ini disepakati bersama sebelum pendaftaran kelas online 1 dibuka."),
  table([1500, 2300, 2000, 2000, 1838], ["Kapan", "Yang dilihat", "Lanjut", "Ubah cara", "Berhenti dulu"], [
    ["Jumat 29 Januari 2027", "Pembeli kelas online 1 dan daftar minat kelas offline", `${GATE.K1_lanjut} pembeli atau lebih`, `${GATE.K1_ubah} - ${GATE.K1_lanjut - 1}: kelas 2 tetap dibuka, promosi dipertajam lewat program B2C`, `Di bawah ${GATE.K1_ubah}: kelas 2 tidak dibuka`],
    ["Selasa 2 Maret 2027", "Kursi early bird kelas offline dengan tanda jadi", `${GATE.TJ_lanjut} kursi terisi: tempat dipesan`, `${GATE.TJ_ubah} - ${GATE.TJ_lanjut - 1}: ruang lebih ringkas atau digeser ke Mei`, `Di bawah ${GATE.TJ_ubah}: ditunda, tanda jadi dikembalikan`],
    ["Sabtu 3 April 2027 (H-14)", "Kursi lunas", `${GATE.LUNAS_lanjut} atau lebih`, `${GATE.LUNAS_ubah} - ${GATE.LUNAS_lanjut - 1}: ruang lebih ringkas, pendamping dikurangi`, `Di bawah ${GATE.LUNAS_ubah}: ditunda, uang dikembalikan`],
  ], { firstBold: true }),
];

// ---------- Bab 8 Tempat, jadwal, risiko ----------
const jadwal = [
  ["Pertemuan kedua: kesepakatan target, harga, honor, jasa, pembagian laba, dan titik keputusan", "Desember 2026", "Kedua pihak"],
  ["Halaman pendaftaran dan materi promosi siap", "Senin 4 Januari 2027", "Sanggabiz"],
  ["Kelas online 1: early bird 5 - 10 Januari, pre-sale 11 - 19 Januari, harga normal 20 - 26 Januari", "5 - 26 Januari 2027", "Kedua pihak"],
  ["Kelas online 1", "Selasa 26 Januari 2027", "Kedua pihak"],
  ["Titik keputusan 1", "Jumat 29 Januari 2027", "Kedua pihak"],
  ["Kelas online 2 bersama program B2C Ramadan: early bird 30 Januari - 5 Februari, pre-sale 6 - 13 Februari, harga normal 14 - 20 Februari", "30 Januari - 20 Februari 2027", "Kedua pihak"],
  ["Early bird kelas offline untuk alumni kelas online, dengan tanda jadi", "30 Januari - 28 Februari 2027", "Sanggabiz"],
  ["Kelas online 2", "Sabtu 20 Februari 2027", "Kedua pihak"],
  ["Titik keputusan 2, tempat dipesan sebelum libur Lebaran", "Selasa 2 Maret 2027", "Kedua pihak"],
  ["Pre-sale kelas offline, berhenti 3 - 15 Maret selama libur Lebaran", "1 - 21 Maret 2027", "Sanggabiz"],
  ["Harga normal kelas offline", "22 Maret - 10 April 2027", "Sanggabiz"],
  ["Titik keputusan 3 (H-14) dan batas pelunasan", "Sabtu 3 April 2027", "Kedua pihak"],
  ["Kelas offline", "Sabtu 17 April 2027", "Kedua pihak"],
  ["Sesi tindak lanjut lewat Zoom dan laporan akhir", "4 - 14 Mei 2027", "Kedua pihak"],
];
const bab8 = [
  h1("8. Tempat, Jadwal, dan Risiko"),
  h2("8.1 Tempat kelas offline"),
  table([2600, 7038], ["Hal", "Keterangan"], [
    ["Usulan tempat", "Sofyan Hotel Tebet, Jl. Dr. Soepomo SH No. 23, Tebet, Jakarta Selatan [4]"],
    ["Kebutuhan ruang", "Susunan meja kelompok untuk 40 peserta, colokan listrik di setiap meja, internet yang kuat untuk 40 laptop"],
    ["Ruang", "[ISI TIM: nama ruang, ukuran, kapasitas susunan meja kelompok, kecepatan internet hasil uji]"],
    ["Cara memesan", "Tanggal ditahan tanpa uang muka sampai titik keputusan 2 Maret. [ISI TIM: penawaran tertulis, minimum peserta, batas konfirmasi jumlah, batas pembatalan]"],
    ["Ruang salat dan akses", "[ISI TIM: musala, akses kursi roda, jarak dari stasiun KRL terdekat]"],
  ], { firstBold: true }),
  h2("8.2 Jadwal"),
  p("1 Ramadan 1448 H diperkirakan Senin 8 Februari 2027, dan libur Idul Fitri ditetapkan 10 - 11 Maret 2027 dengan cuti bersama 9, 12, dan 15 Maret [5]. Tanggal resmi menunggu sidang isbat."),
  table([5638, 2400, 1600], ["Kegiatan", "Waktu", "Pelaku"], jadwal, { firstBold: false }),
  h2("8.3 Risiko"),
  table([3000, 6638], ["Risiko", "Cara menangani"], [
    ["Kelas online sepi", "Iklan tahap lanjutan tidak dijalankan bila hasil uji di bawah batas. Honor dan jasa turun bersama, dan tidak ada pihak yang menombok. Kelas berikutnya tidak dibuka sebelum titik keputusan"],
    ["Kelas offline kurang peminat", "Early bird untuk alumni, pesan langsung ke pelanggan lama Mas Putra, dan iklan Jabodetabek bisa ditambah setelah 2 Maret dengan persetujuan kedua pihak"],
    ["Peserta belum punya keahlian yang bisa dijual", "Syarat peserta di halaman pendaftaran dan tiga pertanyaan penyaring di formulir: bidang keahlian, lama pengalaman, status kerja"],
    ["Kehadiran turun di bulan Ramadan", "Jam menjelang berbuka, rekaman tersedia 7 hari, pengingat di luar jam sahur dan berbuka"],
    ["Praktik landing page tersendat", "Templat siap pakai, pendamping 1 untuk 10 peserta, internet tempat diuji sebelum dipesan, modem cadangan"],
    ["Hotel meminta uang muka atau minimum peserta", "Tempat dipesan setelah titik keputusan 2 Maret. Tempat cadangan sudah disiapkan"],
    ["Peserta mengira ini kelas sertifikasi", "Halaman pendaftaran menulis terus terang: kelas ini tentang mengemas dan menjual jasa"],
    ["Data peserta bocor", "Perjanjian kerahasiaan, akses terbatas, mengikuti Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi [6]"],
  ], { firstBold: true }),
];

const bab9 = [
  h1("9. Langkah Berikutnya"),
  table([600, 5400, 2000, 1638], ["No", "Langkah", "Siapa", "Target"], [
    ["1", "Pembahasan proposal di pertemuan kedua", "Kedua pihak", "[ISI TIM: tanggal pertemuan kedua]"],
    ["2", "Riwayat webinar dan jumlah pelanggan lama di Jabodetabek, untuk mencocokkan target", "Mas Putra", "Rabu 30 Desember 2026"],
    ["3", "Surat kesepakatan dan perjanjian kerahasiaan data", "Kedua pihak", "Rabu 30 Desember 2026"],
    ["4", "Kerangka materi kelas online 1 dan tiga contoh kasus", "Mas Putra", "Rabu 30 Desember 2026"],
    ["5", "Halaman pendaftaran, formulir, dan materi promosi", "Sanggabiz", "Senin 4 Januari 2027"],
    ["6", "Early bird kelas online 1 dibuka", "Kedua pihak", "Selasa 5 Januari 2027"],
  ], { align: [AlignmentType.CENTER] }),
  spacer(200),
  p("Kontak Sanggabiz: [ISI TIM: nama penanggung jawab, jabatan, nomor WhatsApp]. WhatsApp kantor 0877-7413-4288, partnership@sanggabiz.com, www.sanggabiz.com."),
];

const rujukan = [
  "Laporan Data Followers @masputra.ip, data Instagram ditarik 27 November 2026.",
  "Satu Persen, Pricing https://satupersen.net/pricing dan Remote Skills Academy https://remoteskills.academy/program/alumni-offline-workshop/",
  "Halaman harga kelas coach, trainer, dan personal branding: https://sitra.its.ac.id/dashboard/detail/25B4F6A7-033B-46CB-BBED-EF091FA85996, https://ncacenter.net/pelatihan/nlp-coaching-workshop-jakarta-2025-12-3025/, https://www.infojasa.co.id/jasa-pelatihan/training-for-trainer-pelatihan-tot/, https://www.certrova.co.id/pelatihan/pelatihan-trainerpreneur-3-days-workshop-trainerpreneur-teknik-menjadi-trainer-motivator/, https://www.umahapsari.com/offline-class",
  "Paket meeting sehari penuh: Sofyan Hotel Tebet https://amicalestay.com/packages-meeting-kecapi-ab-sofyan-hotel-tebet/ dan Azka Hotel https://blog.salakhospitality.com/tingkatkan-produktivitas-bisnis-azka-hotel-luncurkan-promo-meeting-package-terbaik-di-jakarta-timur/",
  "Metro TV, Kapan Ramadan 2027 https://www.metrotvnews.com/read/kBVCM5Xl-kapan-ramadan-2027-ini-perkiraan-awal-puasa-1448-h, NU Online https://nu.or.id/nasional/ini-daftar-lengkap-18-hari-libur-nasional-dan-8-cuti-bersama-tahun-2027-OcKZm, dan Antara https://www.antaranews.com/berita/5749784/jadwal-libur-lebaran-2027-ada-potensi-libur-panjang-10-hari",
  "Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi. https://peraturan.bpk.go.id/Details/229798/uu-no-27-tahun-2022",
  "Loket, Pricing (biaya platform 3,5 persen termasuk PPN). https://www.loket.com/pricing",
  "Adsumo, Biaya Meta Ads Indonesia, Oktober 2026. https://adsumo.co/insights/biaya-meta-ads/cpm",
];
const lampiran = [
  h1("Rujukan"),
  ...rujukan.map((t, i) => new Paragraph({ spacing: { after: 70, line: 250 }, indent: { left: 420, hanging: 420 }, children: [new TextRun({ text: `[${i + 1}]\t${t}`, size: 15 })], tabStops: [{ type: TabStopType.LEFT, position: 420 }] })),
  p("Harga pembanding dan harga vendor dari halaman publik yang dikumpulkan 30 November dan 2 Desember 2026. Harga vendor dikunci dengan penawaran tertulis sebelum dibayar. Jumlah pembeli adalah perkiraan dan diganti angka nyata setelah kelas online 1.", { before: 140, run: { size: 16, color: MUTED } }),
];

// ---------- dokumen ----------
const footer = new Footer({
  children: [new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } },
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [
      new TextRun({ text: "Sanggabiz  |  Program Modernpreneur 2027, versi 13", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const numRef = (ref) => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 340 } } } }] });
async function main() {
  const vis = await V.renderAll(visSpecs, path.join(__dirname, "visual-v13"));
  const isi = [...buatRingkasan(vis), ...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6, ...bab7, ...bab8, ...bab9, ...lampiran];
  const doc = new Document({
    creator: "Sanggabiz", title: "Program Modernpreneur 2027: Dua Kelas Online dan Satu Kelas Offline di Jakarta",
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
  const out = path.join(outDir, "v13 Proposal Program Modernpreneur 2027 - Dua Kelas Online dan Satu Kelas Offline.docx");
  fs.writeFileSync(out, await Packer.toBuffer(doc));
  console.log("ditulis:", out);
}
main();
