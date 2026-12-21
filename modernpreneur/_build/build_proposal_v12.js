// Membuat proposal docx Modernpreneur versi 12: dua kelas online (Januari dan Ramadan) lalu satu kelas offline di Jakarta. Sanggabiz sebagai penyelenggara, honor narasumber untuk Mas Putra, laba program dibagi 60:40 (Sanggabiz:Modernpreneur). Arsip: build_proposal_v1.js sampai build_proposal_v8.js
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
// ANGKA v12
// Harga mengikuti STANDAR-HARGA.md, 02-RISET-HARGA-JAKARTA.md, dan 03-RISET-PASAR-OFFLINE.md
// =====================================================================
const PLATFORM_TXT = "3,5";
const PLATFORM = 0.035; // Loket, tarif standar termasuk PPN. Dipakai juga untuk kelas online sebagai angka aman
const BAGI_SB = 0.60, BAGI_MP = 0.40;
const HONOR_JAM = 1000000; // STANDAR-HARGA.md 4A, standar narasumber pakar
const ZOOM_BATAS = 100, ZOOM_TAMBAH = 900000; // [E] tambahan kapasitas di atas 100 peserta, cek harga resmi
const HARGA = {
  K1: { nama: "Kelas online 1", awal: 99000, normal: 149000 },
  K2: { nama: "Kelas online 2", awal: 149000, normal: 199000 },
  W: { nama: "Kelas offline", awal: 1750000, normal: 2250000, tandaJadi: 500000 },
};
const avg = (k) => (HARGA[k].awal + HARGA[k].normal) / 2; // asumsi separuh pembeli memakai harga awal
const kotor = (k, n) => n * avg(k);
const bersih = (k, n) => kotor(k, n) * (1 - PLATFORM);

// Kelas offline: pendamping praktik 1 per 10 peserta, minimal 2. Tim di lokasi: Mas Putra, manajer proyek, MC, 3 kru, dokumentasi, ditambah pendamping
const pendamping = (n) => Math.max(2, Math.ceil(n / 10));
const timLokasi = (n) => 7 + pendamping(n);
const KAP_W = 40;

// Baris anggaran: [kelompok, uraian, volume(n), satuan, harga satuan, kode]. H = honor Mas Putra, L = dibayar ke pihak lain
const ROWS = {
  K1: [
    ["Narasumber", "Honor narasumber Mas Putra, kelas 90 menit (1,5 jam)", () => 1.5, "jam", HONOR_JAM, "H"],
    ["Promosi", "Dana iklan Meta tahap uji, 5 - 7 hari. Ditalangi Sanggabiz", () => 1, "paket", 500000, "L"],
    ["Promosi", "Dana iklan Meta tahap lanjutan, hanya bila hasil uji memenuhi batas", () => 1, "paket", 1000000, "L"],
    ["Kelas", `Tambahan kapasitas Zoom 1 bulan, hanya bila peserta lebih dari ${ZOOM_BATAS}`, (n) => (n > ZOOM_BATAS ? 1 : 0), "bulan", ZOOM_TAMBAH, "L"],
  ],
  K2: [
    ["Narasumber", "Honor narasumber Mas Putra, kelas 90 menit (1,5 jam)", () => 1.5, "jam", HONOR_JAM, "H"],
    ["Promosi", "Dana iklan Meta tahap uji, 5 - 7 hari. Ditalangi Sanggabiz", () => 1, "paket", 500000, "L"],
    ["Promosi", "Dana iklan Meta tahap lanjutan, hanya bila hasil uji memenuhi batas", () => 1, "paket", 1000000, "L"],
    ["Kelas", `Tambahan kapasitas Zoom 1 bulan, hanya bila peserta lebih dari ${ZOOM_BATAS}`, (n) => (n > ZOOM_BATAS ? 1 : 0), "bulan", ZOOM_TAMBAH, "L"],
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
  ],
};
const biaya = (k, n, kode) => ROWS[k].filter((r) => !kode || r[5] === kode).reduce((a, r) => a + r[2](n) * r[4], 0);
const laba = (k, n) => (n > 0 ? bersih(k, n) - biaya(k, n) : 0);

// Tim inti Sanggabiz: tidak dibebankan ke program, dibayar dari bagian 60 persen. Nilai pada tarif standar
const TIM = {
  K1: [["Manajer proyek", 0.3, "orang-bulan", 10000000], ["Admin pendaftaran dan WhatsApp", 0.3, "orang-bulan", 6000000], ["Halaman pendaftaran dan formulir penyaring", 1, "paket", 1000000], ["Desain konten promosi", 1, "paket", 1000000], ["Lembar kerja dan slide", 1, "paket", 1000000], ["Pengelolaan iklan", 1, "kelas", 750000], ["MC, moderator, operator Zoom", 1, "sesi", 750000], ["Rekaman dan tayangan ulang", 1, "sesi", 500000], ["Laporan dan bahan rapat keputusan", 1, "paket", 500000]],
  K2: [["Manajer proyek", 0.25, "orang-bulan", 10000000], ["Admin pendaftaran dan WhatsApp", 0.25, "orang-bulan", 6000000], ["Desain konten promosi bersama program B2C Ramadan", 1, "paket", 750000], ["Lembar kerja dan slide", 1, "paket", 750000], ["Pengelolaan iklan", 1, "kelas", 750000], ["MC, moderator, operator Zoom", 1, "sesi", 750000], ["Rekaman dan tayangan ulang", 1, "sesi", 500000], ["Laporan dan bahan rapat keputusan", 1, "paket", 500000]],
  W: [["Manajer proyek", 0.5, "orang-bulan", 10000000], ["Admin penjualan dan layanan peserta", 0.4, "orang-bulan", 6000000], ["Desain konten promosi", 1, "paket", 1000000], ["Pengelolaan iklan", 1, "bulan", 1500000], ["Alat kerja: templat landing page, naskah WhatsApp, kalender konten, lembar calon klien", 1, "paket", 3000000], ["Buku kerja peserta", 1, "paket", 1500000], ["Survei tempat dan koordinasi vendor", 1, "paket", 1000000], ["Grup pendampingan 14 hari", 1, "paket", 1000000], ["Laporan akhir program", 1, "paket", 1500000]],
};
const timNilai = (k) => TIM[k].reduce((a, r) => a + r[1] * r[3], 0);
const TIM_TOTAL = timNilai("K1") + timNilai("K2") + timNilai("W");

// Jam kerja Mas Putra: mengajar, persiapan, gladi, siaran langsung, konten promosi
const JAM = { K1: 10, K2: 9, W: 22 };
const ajar = { K1: 1.5, K2: 1.5, W: 7 };

const cari = (f, max) => { for (let n = 1; n <= max; n++) if (f(n)) return n; return 999; };
const BE = { K1: cari((n) => laba("K1", n) >= 0, 500), K2: cari((n) => laba("K2", n) >= 0, 500), W: cari((n) => laba("W", n) >= 0, 80) };
const GATE = { K1_lanjut: 80, K1_ubah: 40, TJ_lanjut: 20, TJ_ubah: 12, LUNAS_lanjut: BE.W, LUNAS_ubah: 12 };

// Skenario dengan aturan rugi: rugi satu kelas ditanggung Sanggabiz dulu, lalu dikurangkan dari laba kelas berikutnya sebelum dibagi
function skenario(nama, ket, n1, n2, nw) {
  const urut = [["K1", n1], ["K2", n2], ["W", nw]].filter(([, n]) => n > 0);
  let carry = 0, sb = 0, mpLaba = 0, honor = 0, jam = 0, timDipakai = 0, labaTotal = 0, pBersih = 0, bVendor = 0;
  const per = {};
  for (const [k, n] of urut) {
    const l = laba(k, n), h = biaya(k, n, "H");
    labaTotal += l; honor += h; jam += JAM[k]; timDipakai += timNilai(k); pBersih += bersih(k, n); bVendor += biaya(k, n, "L");
    const dibagi = l + carry;
    let s = 0, m = 0;
    if (dibagi > 0) { s = dibagi * BAGI_SB; m = dibagi * BAGI_MP; carry = 0; } else carry = dibagi;
    sb += s; mpLaba += m;
    per[k] = { n, kotor: kotor(k, n), fee: kotor(k, n) * PLATFORM, bersih: bersih(k, n), vendor: biaya(k, n, "L"), honor: h, laba: l, sb: s, mp: m };
  }
  sb += carry; // sisa rugi di akhir ditanggung Sanggabiz
  const mp = honor + mpLaba;
  return { nama, ket, n1, n2, nw, per, labaTotal, honor, mpLaba, mp, sb, jam, perJam: mp / jam, timDipakai, sbBersihTim: sb - timDipakai, pBersih, bVendor };
}
const SK = [
  skenario("Berhenti setelah kelas online 1", "40 pembeli, kelas lain tidak dibuka", 40, 0, 0),
  skenario("Dua kelas online saja", "120 dan 80 pembeli, offline belum lolos", 120, 80, 0),
  skenario("Batas bawah kelas offline", `120 dan 80 pembeli, ${GATE.TJ_lanjut} peserta offline`, 120, 80, GATE.TJ_lanjut),
  skenario("Dasar", "120 dan 80 pembeli, 30 peserta offline", 120, 80, 30),
  skenario("Optimis", "200 dan 130 pembeli, 40 peserta offline", 200, 130, 40),
];
const [S_B, S_ON, S_BB, S, SO] = SK;
const SEPI = skenario("Kelas online 1 sepi", "15 pembeli", 15, 0, 0);
const N_DASAR = { K1: 120, K2: 80, W: 30 };

console.log(JSON.stringify({
  BE, TIM: { K1: timNilai("K1"), K2: timNilai("K2"), W: timNilai("W"), total: TIM_TOTAL },
  biaya30: { WL: biaya("W", 30, "L"), WH: biaya("W", 30, "H") },
  SK: SK.concat([SEPI]).map((v) => ({ nama: v.nama, laba: Math.round(v.labaTotal), honor: v.honor, mpLaba: Math.round(v.mpLaba), mp: Math.round(v.mp), sb: Math.round(v.sb), perJam: Math.round(v.perJam), timDipakai: v.timDipakai, sbBersihTim: Math.round(v.sbBersihTim), per: Object.fromEntries(Object.entries(v.per).map(([k, o]) => [k, Object.fromEntries(Object.entries(o).map(([a, b]) => [a, Math.round(b)]))])) })),
}, null, 1));

// =====================================================================
// ISI DOKUMEN
// =====================================================================
const rbJam = (v) => "Rp " + rp(Math.round(v / 10000) * 10000);
const none = (c) => ({ style: BorderStyle.NONE, size: 0, color: c });
const VERSI = "Versi 12, 21 Desember 2026";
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
      ["2 kelas online", "26 Januari dan 20 Februari 2027 (Ramadan), lewat Zoom"],
      ["1 kelas offline", "Sabtu 17 April 2027 di Jakarta, sehari penuh dengan pendampingan 14 hari"],
      ["60 : 40", "Laba program untuk Sanggabiz dan Modernpreneur, setelah honor narasumber Mas Putra"],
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
const hrg = (k) => `${fmt(HARGA[k].awal)} - ${fmt(HARGA[k].normal)}`;
const segS = S;
const visSpecs = {
  "v12-alur": V.alurTigaKelas({
    kelas: [
      { label: "Kelas online 1", topik: "Expertise to Profitable Authority", tgl: "Selasa 26 Januari 2027, 19.30 - 21.00 WIB, Zoom", isi: "Memilih keahlian yang bisa dijual dan menentukan calon kliennya", hasil: "Peta keahlian dan profil calon klien", harga: hrg("K1") },
      { label: "Kelas online 2", topik: "Diamond Offer, Ide Cuan Tambahan di Ramadan", tgl: "Sabtu 20 Februari 2027, 16.00 - 17.30 WIB, Zoom", isi: "Mengemas keahlian menjadi satu penawaran jasa coaching atau training", hasil: "Draf penawaran jasa", harga: hrg("K2") },
      { offline: true, label: "Kelas offline", topik: "Lima tahap bisnis jasa digital", tgl: "Sabtu 17 April 2027, 08.00 - 17.00 WIB, Jakarta", isi: "Menguji penawaran, positioning, membangun landing page, menyiapkan konten, mencari calon klien. Pendampingan 14 hari setelahnya", hasil: "Landing page aktif, 3 konten siap unggah, daftar 20 calon klien", harga: hrg("W") },
    ],
    gerbang: [
      { tgl: "29 Jan", ukur: "pembeli kelas 1" },
      { tgl: "2 Mar", ukur: "tanda jadi offline" },
    ],
    aturanJudul: "Aturan uang",
    aturan: `Uang tiket masuk ke rekening Sanggabiz sebagai penyelenggara. Dari pendapatan bersih dibayar honor narasumber Mas Putra dan biaya ke pihak lain. Sisanya laba program, dibagi 60 persen Sanggabiz dan 40 persen Modernpreneur. Tim inti Sanggabiz tidak dibebankan ke program. Bila ada kelas yang rugi, Sanggabiz menanggungnya. Mas Putra tidak keluar uang di depan.`,
    sumber: "Kelas berikutnya hanya dibuka bila titik keputusan sebelumnya terpenuhi. Titik keputusan ketiga H-14 kelas offline, 3 April 2027",
  }),
  "v12-aliran-uang": V.aliranUang({
    judul: `Skenario dasar: pendapatan bersih ${jt(segS.pBersih)} dari tiga kelas`,
    segmen: [
      { label: "Biaya ke pihak lain", v: segS.bVendor, c: "#9AA5B4", ket: "Tempat, konsumsi, iklan, dokumentasi, pendamping, kru" },
      { label: "Honor narasumber Mas Putra", v: segS.honor, c: "#4F7DB3", ket: "Dibayar H+3 setiap kelas, berapa pun pesertanya" },
      { label: "Bagian laba Modernpreneur, 40 persen", v: segS.mpLaba, c: NAVY_HEX, ket: "Dibayar H+14 bersama laporan setiap kelas" },
      { label: "Bagian laba Sanggabiz, 60 persen", v: segS.sb, c: "#FFC00C", t: "#1D1D1F", ket: "Membiayai tim inti Sanggabiz dan menanggung risiko rugi" },
    ],
    fmt: (v) => jt(v), fmtPendek: (v) => jt(v).replace("Rp ", "").replace(" juta", " jt"),
    kartu: [
      { judul: "Modernpreneur menerima", angka: jt(segS.mp), isi: `Honor ${jt(segS.honor)} ditambah 40 persen laba ${jt(segS.mpLaba)}. Tanpa uang di depan dan tanpa menanggung rugi.` },
      { judul: "Sanggabiz menerima", angka: jt(segS.sb), isi: `Dipakai untuk tim inti yang bernilai ${jt(TIM_TOTAL)} pada tarif standar, modal di depan, dan risiko rugi.` },
    ],
    sumber: "Perkiraan Sanggabiz, 21 Desember 2026. 120 dan 80 pembeli kelas online, 30 peserta kelas offline. Rincian di Bab 5 dan 6",
  }),
  "v12-hasil": V.hasilDuaPihak({
    legendMp: "Modernpreneur: honor ditambah 40 persen laba",
    legendSb: "Sanggabiz: 60 persen laba",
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
    p("Dalam kerja sama ini Sanggabiz bertindak sebagai penyelenggara. Kami menanggung biaya di depan, tim inti, dan risiko rugi. Mas Putra mengajar, menerima honor narasumber di setiap kelas, dan mendapat 40 persen laba program."),
    ...tanya("Programnya", "Setiap kelas menghasilkan bahan untuk kelas berikutnya. Kelas berikutnya baru dibuka bila angka di titik keputusan terpenuhi."),
    visImg(vis, "v12-alur"),
    h3("Inti kerja sama"),
    table([2400, 7238], ["Hal", "Usulan"], [
      ["Harga tiket", `Kelas online 1 ${hrg("K1")}. Kelas online 2 ${hrg("K2")}. Kelas offline ${hrg("W")}, dengan tanda jadi ${fmt(HARGA.W.tandaJadi)}`],
      ["Honor Mas Putra", `${fmt(HONOR_JAM)} per jam mengajar: ${fmt(1.5 * HONOR_JAM)} untuk setiap kelas online, ${fmt(7 * HONOR_JAM)} untuk kelas offline dan sesi tindak lanjutnya. Total ${fmt(S.honor)}, dibayar penuh berapa pun jumlah peserta`],
      ["Pembagian laba", "Laba program dibagi 60 persen Sanggabiz dan 40 persen Modernpreneur, dihitung dan dibayar per kelas"],
      ["Ditanggung Sanggabiz", `Tim inti (manajer proyek, admin, desain, iklan, operator) senilai ${jt(TIM_TOTAL)} pada tarif standar, modal di depan, dan rugi bila ada`],
      ["Uang dan laporan", "Uang tiket masuk ke rekening Sanggabiz. Mas Putra mendapat akses baca laporan penjualan dan pembukuan per kelas dengan bukti bayar"],
    ], { firstBold: true }),
    ...tanya("Ke mana uang program", `Pada skenario dasar, Modernpreneur menerima ${jt(S.mp)} dan Sanggabiz ${jt(S.sb)}.`),
    visImg(vis, "v12-aliran-uang"),
    ...tanya("Hasil kedua pihak di setiap kemungkinan", `Bila hanya kelas online 1 yang berjalan dengan 40 pembeli, Modernpreneur tetap menerima ${jt(S_B.mp)}. Bila ketiga kelas berjalan, hasilnya ${jt(S.mp)} pada skenario dasar dan ${jt(SO.mp)} pada skenario optimis.`),
    visImg(vis, "v12-hasil"),
    h3("Keputusan yang kami minta di pertemuan ini"),
    ...numList([
      "Persetujuan tiga kelas, harga tiket, dan tanggalnya.",
      "Persetujuan honor narasumber dan pembagian laba 60:40, termasuk aturan rugi di Bab 4.2.",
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
    ["Kelas online 1", "Selasa 26 Januari 2027, 19.30 - 21.00 WIB", "Peta keahlian dan profil calon klien", "Daftar minat kelas online 2 dan kelas offline, tanpa bayar"],
    ["Kelas online 2", "Sabtu 20 Februari 2027, 16.00 - 17.30 WIB", "Draf penawaran jasa coaching atau training", `Kursi kelas offline dengan tanda jadi ${fmt(HARGA.W.tandaJadi)}, tenggat Ahad 28 Februari`],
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
];

// ---------- Bab 3 Harga ----------
const bab3 = [
  h1("3. Harga Kelas"),
  h2("3.1 Harga yang kami usulkan"),
  table([1700, 1400, 1400, 5138], ["Kelas", "Harga awal", "Harga normal", "Keterangan"], [
    ["Kelas online 1", fmt(HARGA.K1.awal), fmt(HARGA.K1.normal), "Harga awal untuk pelanggan Modernpreneur dan jaringan Sanggabiz, 5 - 17 Januari. Setara harga kelas online di pasar (mulai Rp 125.000) [2]"],
    ["Kelas online 2", fmt(HARGA.K2.awal), fmt(HARGA.K2.normal), "Harga awal untuk alumni kelas online 1 dan pendaftar sampai 13 Februari. Lebih tinggi karena hasilnya penawaran yang siap dijual"],
    ["Kelas offline", fmt(HARGA.W.awal), fmt(HARGA.W.normal), `Harga awal untuk yang membayar tanda jadi ${fmt(HARGA.W.tandaJadi)} sampai 28 Februari, pelunasan sampai 3 April. Harga normal mulai 16 Maret`],
  ], { firstBold: true }),
  p(`Hitungan di proposal ini memakai anggapan separuh pembeli memakai harga awal, sehingga harga rata-rata ${fmt(avg("K1"))}, ${fmt(avg("K2"))}, dan ${fmt(avg("W"))}. Harga sudah termasuk pajak bila ada. [ISI TIM: perlakuan PPN atas tiket kelas]`, { before: 120 }),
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
  p(`Kelas coach dan trainer dijual sekitar Rp 1,2 - 2 juta per hari. Kelas offline ini berada di rentang itu dan menambahkan landing page yang jadi di hari kelas, pendampingan 14 hari, dan sesi tindak lanjut. Harga kelas online dijaga ringan karena tugasnya membuka jalan ke kelas offline.`),
  h2("3.3 Tanda jadi kelas offline"),
  ...numList([
    `Tanda jadi ${fmt(HARGA.W.tandaJadi)} adalah bagian dari harga, bukan biaya tambahan.`,
    "Bila kelas batal atau digeser oleh penyelenggara, tanda jadi dikembalikan penuh.",
    "Bila peserta berhalangan, kursi bisa dialihkan ke orang lain sampai H-3.",
  ]),
];

// ---------- Bab 4 Skema ----------
const bayarRows = [
  ["Honor kelas online 1", fmt(1.5 * HONOR_JAM), "Jumat 29 Januari 2027 (H+3)", fmt(1.5 * HONOR_JAM)],
  ["40 persen laba kelas online 1", "Sesuai laba", "Selasa 9 Februari 2027 (H+14), bersama laporan", fmt(S.per.K1.mp)],
  ["Honor kelas online 2", fmt(1.5 * HONOR_JAM), "Selasa 23 Februari 2027 (H+3)", fmt(1.5 * HONOR_JAM)],
  ["40 persen laba kelas online 2", "Sesuai laba", "Jumat 5 Maret 2027, sebelum libur Lebaran", fmt(S.per.K2.mp)],
  ["Honor kelas offline", fmt(6 * HONOR_JAM), "Selasa 20 April 2027 (H+3)", fmt(6 * HONOR_JAM)],
  ["Honor sesi tindak lanjut", fmt(HONOR_JAM), "Jumat 7 Mei 2027 (H+3)", fmt(HONOR_JAM)],
  ["40 persen laba kelas offline", "Sesuai laba", "Jumat 14 Mei 2027, setelah semua biaya selesai", fmt(S.per.W.mp)],
];
const timRows = ["K1", "K2", "W"].map((k) => [HARGA[k].nama, TIM[k].map((r) => r[0]).join(", "), fmt(timNilai(k))]);
const bab4 = [
  h1("4. Skema Kerja Sama"),
  h2("4.1 Peran masing-masing"),
  table([2700, 3700, 3238], ["Pekerjaan", "Sanggabiz", "Modernpreneur (Mas Putra)"], [
    ["Materi", "Merapikan slide, lembar kerja, buku kerja, dan alat kerja", "Menyusun isi materi dan contoh kasus"],
    ["Mengajar", "MC, moderator, operator Zoom, pendamping praktik", "Pembicara utama di ketiga kelas"],
    ["Pendaftaran dan pembayaran", "Halaman pendaftaran, formulir penyaring, pembayaran, layanan WhatsApp", "Memeriksa isi dan syarat peserta"],
    ["Promosi", "Konten, iklan, jaringan dan alumni Sanggabiz, program B2C Ramadan", "Unggahan dan siaran langsung Instagram, pesan ke pelanggan lama"],
    ["Kelas offline", "Tempat, konsumsi, perlengkapan, kru, dokumentasi", "Hadir sehari penuh dan sesi tindak lanjut"],
    ["Data dan laporan", "Lembar data bersama, laporan per kelas", "Ikut membaca laporan dan memutuskan di titik keputusan"],
  ], { firstBold: true }),
  h2("4.2 Aturan uang"),
  ...numList([
    "Uang tiket masuk ke rekening Sanggabiz sebagai penyelenggara. Mas Putra mendapat akses baca laporan penjualan sejak pendaftaran dibuka.",
    `Pendapatan bersih adalah uang tiket setelah biaya platform pembayaran ${PLATFORM_TXT} persen.`,
    "Dari pendapatan bersih dibayar biaya program, yaitu honor narasumber Mas Putra dan biaya ke pihak lain yang tertulis di Bab 5.",
    "Sisanya adalah laba program, dibagi 60 persen Sanggabiz dan 40 persen Modernpreneur. Laba dihitung dan dibayar per kelas.",
    "Tim inti Sanggabiz tidak dibebankan ke program. Biayanya dibayar dari bagian 60 persen.",
    "Bila satu kelas rugi, Sanggabiz menanggungnya lebih dulu, lalu dikurangkan dari laba kelas berikutnya sebelum dibagi. Bila sampai akhir program masih ada rugi, sisanya ditanggung Sanggabiz. Mas Putra tidak pernah menombok.",
    "Biaya di luar Bab 5 hanya dibebankan ke program setelah disetujui kedua pihak.",
    "Pembukuan setiap kelas dibuka kepada Mas Putra lengkap dengan bukti bayar.",
  ]),
  h2("4.3 Skema pembayaran Mas Putra"),
  p("Honor dibayar penuh setiap kali kelas berjalan, berapa pun jumlah pesertanya. Bagian laba dibayar setelah laporan kelas selesai. Kolom terakhir menunjukkan besarnya pada skenario dasar."),
  table([2900, 1500, 3138, 2100], ["Komponen", "Besar", "Waktu bayar", "Skenario dasar"], [
    ...bayarRows,
    { total: "Jumlah yang diterima Modernpreneur pada skenario dasar", value: fmt(S.mp) },
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.LEFT, AlignmentType.RIGHT] }),
  p("Honor narasumber dipotong PPh Pasal 21 sesuai ketentuan, dan bukti potong diberikan. [ISI TIM: bentuk usaha Modernpreneur untuk perlakuan pajak bagian laba]", { before: 120 }),
  h2("4.4 Yang ditanggung Sanggabiz"),
  p("Pekerjaan berikut dikerjakan tim inti Sanggabiz dan tidak dipotong dari uang program. Nilainya kami tulis dengan tarif standar supaya terlihat apa yang dibiayai dari bagian 60 persen."),
  table([1800, 5938, 1900], ["Kelas", "Pekerjaan tim inti", "Nilai tarif standar"], [
    ...timRows,
    { total: "Jumlah", value: fmt(TIM_TOTAL) },
  ], { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.RIGHT] }),
  p(`Selain tim, Sanggabiz menalangi biaya di depan: uji iklan setiap kelas online dan uang muka tempat kelas offline setelah titik keputusan 2 Maret. Sanggabiz juga menanggung rugi bila ada.`, { before: 120 }),
];

// ---------- Bab 5 Anggaran ----------
function tabelAnggaran(k, n) {
  const rows = ROWS[k].filter((r) => r[2](n) > 0).map((r, i) => [String(i + 1), r[1], String(r[2](n)).replace(".", ","), r[3], fmt(r[4]), fmt(r[2](n) * r[4])]);
  return table([500, 4300, 900, 1200, 1300, 1438], ["No", "Uraian", "Vol", "Satuan", "Harga satuan", "Jumlah"], [
    ...rows,
    { total: "Biaya program", value: fmt(biaya(k, n)) },
  ], { align: [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT] });
}
const bab5 = [
  h1("5. Anggaran Setiap Kelas"),
  p("Tabel di bab ini berisi biaya program, yaitu biaya yang dipotong dari pendapatan sebelum laba dibagi. Angka ditampilkan pada jumlah peserta skenario dasar. Baris tempat, pendamping, dan perlengkapan kelas offline mengikuti jumlah peserta yang membayar."),
  h2(`5.1 Kelas online 1 (${N_DASAR.K1} pembeli)`),
  tabelAnggaran("K1", N_DASAR.K1),
  h2(`5.2 Kelas online 2 (${N_DASAR.K2} pembeli)`),
  tabelAnggaran("K2", N_DASAR.K2),
  p("Zoom memakai akun berbayar yang sudah ada. Tambahan kapasitas hanya dibeli bila pembeli lebih dari 100 orang.", { before: 100 }),
  h2(`5.3 Kelas offline (${N_DASAR.W} peserta)`),
  tabelAnggaran("W", N_DASAR.W),
  p(`Paket meeting dihitung untuk ${N_DASAR.W} peserta ditambah ${timLokasi(N_DASAR.W)} orang tim di lokasi. Harga Rp 380.000 adalah angka atas pembanding paket sehari penuh di Jakarta (Rp 350.000 - 380.000) [4]. Semua harga vendor dikunci dengan penawaran tertulis sebelum dibayar.`, { before: 100 }),
];

// ---------- Bab 6 Hasil ----------
const kolomKelas = ["K1", "K2", "W"];
const barisHasil = [
  ["Peserta membayar", (o) => String(o.n)],
  ["Uang tiket", (o) => fmt(o.kotor)],
  [`Biaya platform pembayaran ${PLATFORM_TXT} persen`, (o) => fmt(-o.fee)],
  ["Pendapatan bersih", (o) => fmt(o.bersih)],
  ["Biaya ke pihak lain", (o) => fmt(-o.vendor)],
  ["Honor narasumber Mas Putra", (o) => fmt(-o.honor)],
  ["Laba program", (o) => fmt(o.laba)],
  ["Bagian Sanggabiz, 60 persen", (o) => fmt(o.sb)],
  ["Bagian Modernpreneur, 40 persen", (o) => fmt(o.mp)],
  ["Diterima Modernpreneur (honor dan bagian laba)", (o) => fmt(o.honor + o.mp)],
];
const tot = (f) => kolomKelas.reduce((a, k) => a + f(S.per[k]), 0);
const totals = ["", fmt(tot((o) => o.kotor)), fmt(-tot((o) => o.fee)), fmt(tot((o) => o.bersih)), fmt(-tot((o) => o.vendor)), fmt(-tot((o) => o.honor)), fmt(tot((o) => o.laba)), fmt(tot((o) => o.sb)), fmt(tot((o) => o.mp)), fmt(tot((o) => o.honor + o.mp))];
const bab6 = [
  h1("6. Hasil untuk Kedua Pihak"),
  h2("6.1 Contoh hitungan skenario dasar"),
  table([3238, 1600, 1600, 1600, 1600], ["", "Kelas online 1", "Kelas online 2", "Kelas offline", "Jumlah"],
    barisHasil.map(([lab, f], i) => [{ text: lab, bold: i >= 6 }, ...kolomKelas.map((k) => ({ text: f(S.per[k]), bold: i >= 6 })), { text: i === 0 ? String(tot((o) => o.n)) : totals[i], bold: true }]),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  h2("6.2 Lima kemungkinan"),
  p("Jumlah pembeli di bawah adalah perkiraan untuk merencanakan, bukan janji. Angka nyata dari kelas online 1 menggantikan perkiraan ini."),
  table([2900, 2238, 1500, 1500, 1500], ["Kemungkinan", "Pembeli", "Laba program", "Modernpreneur", "Sanggabiz"],
    SK.map((v) => [v.nama, v.ket, fmt(v.labaTotal), fmt(v.mp), fmt(v.sb)]),
    { firstBold: true, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  p(`Bila kelas online 1 sepi, misalnya hanya ${SEPI.n1} pembeli, kelas itu rugi ${jt(-SEPI.labaTotal).replace("minus ", "")}. Rugi ini ditanggung Sanggabiz, dan Mas Putra tetap menerima honor ${fmt(SEPI.honor)}.`, { before: 120 }),
  h2("6.3 Nilai waktu Mas Putra"),
  p(`Honor dibayar ${fmt(HONOR_JAM)} per jam mengajar, sesuai standar honor narasumber pakar yang kami pakai. Waktu Mas Putra di luar mengajar juga kami hitung: persiapan materi, gladi, siaran langsung, dan konten promosi, sekitar ${S.jam} jam untuk ketiga kelas. Pada skenario dasar, seluruh penerimaan Modernpreneur setara ${rbJam(S.perJam)} per jam waktu Mas Putra, dan ${rbJam(SO.perJam)} pada skenario optimis.`),
  p("Selain uang, Modernpreneur mendapat data peserta bersama, foto dan video kelas untuk konten, testimoni alumni, dan alumni yang siap ditawari program lanjutan. Cara menawarkan program lanjutan kepada alumni dibahas terpisah."),
];

// ---------- Bab 7 Keputusan ----------
const bab7 = [
  h1("7. Titik Impas dan Titik Keputusan"),
  h2("7.1 Titik impas"),
  p("Titik impas adalah jumlah peserta membayar yang menutup seluruh biaya program, termasuk honor Mas Putra."),
  table([3200, 3200, 3238], ["Kelas", "Impas mulai", "Kapasitas atau perkiraan dasar"], [
    ["Kelas online 1", `${BE.K1} pembeli`, `Perkiraan dasar ${N_DASAR.K1} pembeli`],
    ["Kelas online 2", `${BE.K2} pembeli`, `Perkiraan dasar ${N_DASAR.K2} pembeli`],
    ["Kelas offline", `${BE.W} peserta`, `Kapasitas ${KAP_W}, perkiraan dasar ${N_DASAR.W}`],
  ], { firstBold: true }),
  h2("7.2 Titik keputusan"),
  p("Angka di bawah kami usulkan dari titik impas. Angka ini disepakati bersama sebelum pendaftaran kelas online 1 dibuka."),
  table([1500, 2300, 2000, 2000, 1838], ["Kapan", "Yang dilihat", "Lanjut", "Ubah cara", "Berhenti dulu"], [
    ["Jumat 29 Januari 2027", "Pembeli kelas online 1 dan daftar minat kelas offline", `${GATE.K1_lanjut} pembeli atau lebih`, `${GATE.K1_ubah} - ${GATE.K1_lanjut - 1}: promosi kelas 2 dipertajam lewat program B2C`, `Di bawah ${GATE.K1_ubah}: kelas 2 tidak dibuka`],
    ["Selasa 2 Maret 2027", "Tanda jadi kelas offline", `${GATE.TJ_lanjut} atau lebih: tempat dipesan`, `${GATE.TJ_ubah} - ${GATE.TJ_lanjut - 1}: ruang lebih ringkas atau digeser ke Mei`, `Di bawah ${GATE.TJ_ubah}: ditunda, tanda jadi dikembalikan`],
    ["Sabtu 3 April 2027 (H-14)", "Kursi lunas", `${GATE.LUNAS_lanjut} atau lebih`, `${GATE.LUNAS_ubah} - ${GATE.LUNAS_lanjut - 1}: dorong ke daftar sendiri, kurangi pendamping`, `Di bawah ${GATE.LUNAS_ubah}: ditunda`],
  ], { firstBold: true }),
];

// ---------- Bab 8 Tempat, jadwal, risiko ----------
const jadwal = [
  ["Pertemuan kedua: kesepakatan harga, honor, pembagian laba, dan titik keputusan", "Desember 2026", "Kedua pihak"],
  ["Halaman pendaftaran dan materi promosi siap", "Senin 4 Januari 2027", "Sanggabiz"],
  ["Pendaftaran kelas online 1 dibuka untuk daftar sendiri, lalu publik 11 Januari", "Selasa 5 Januari 2027", "Kedua pihak"],
  ["Kelas online 1", "Selasa 26 Januari 2027", "Kedua pihak"],
  ["Titik keputusan 1", "Jumat 29 Januari 2027", "Kedua pihak"],
  ["Pendaftaran kelas online 2, bersamaan dengan program B2C Ramadan", "1 - 19 Februari 2027", "Kedua pihak"],
  ["Kelas online 2 dan pembukaan tanda jadi kelas offline", "Sabtu 20 Februari 2027", "Kedua pihak"],
  ["Titik keputusan 2, tempat dipesan sebelum libur Lebaran", "Selasa 2 Maret 2027", "Kedua pihak"],
  ["Penjualan kelas offline berhenti selama libur Lebaran, dibuka lagi 16 Maret", "3 - 15 Maret 2027", "Sanggabiz"],
  ["Titik keputusan 3 (H-14)", "Sabtu 3 April 2027", "Kedua pihak"],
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
    ["Kelas online sepi", "Iklan tahap lanjutan tidak dijalankan bila hasil uji di bawah batas. Rugi ditanggung Sanggabiz. Kelas berikutnya tidak dibuka sebelum titik keputusan"],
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
    ["2", "Surat kesepakatan dan perjanjian kerahasiaan data", "Kedua pihak", "Rabu 30 Desember 2026"],
    ["3", "Kerangka materi kelas online 1 dan tiga contoh kasus", "Mas Putra", "Rabu 30 Desember 2026"],
    ["4", "Halaman pendaftaran, formulir, dan materi promosi", "Sanggabiz", "Senin 4 Januari 2027"],
    ["5", "Pendaftaran kelas online 1 dibuka", "Kedua pihak", "Selasa 5 Januari 2027"],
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
      new TextRun({ text: "Sanggabiz  |  Program Modernpreneur 2027, versi 12", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const numRef = (ref) => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 340 } } } }] });
async function main() {
  const vis = await V.renderAll(visSpecs, path.join(__dirname, "visual-v12"));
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
  const out = path.join(outDir, "v12 Proposal Program Modernpreneur 2027 - Dua Kelas Online dan Satu Kelas Offline.docx");
  fs.writeFileSync(out, await Packer.toBuffer(doc));
  console.log("ditulis:", out);
}
main();
