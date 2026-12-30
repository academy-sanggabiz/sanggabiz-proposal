// Membuat dua draf pendukung pengantaran pigura PIED 2026. Jalankan dari akar repo:
//   NODE_PATH=$(npm root -g) node pied-pertamina/_build/build_dokumen_serah_terima.js
// Hasil di pied-pertamina/dokumen/:
//   1. Draf BAST Pigura PIED 2026.docx: satu halaman BAST per sekolah (39 halaman), dicetak rangkap dua.
//      Sanggabiz menandatangani sebelum pigura diserahkan ke kurir (arahan tim 30 Desember 2026).
//   2. Draf Surat Pemberitahuan Pertamina Foundation.docx: surat dari Pertamina Foundation ke sekolah,
//      untuk diperiksa dan ditandatangani Pertamina Foundation.
// Daftar sekolah dibaca dari build_proposal.js supaya hanya ada satu sumber.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign,
} = require("docx");

const DIR = path.join(__dirname, "..", "dokumen");
fs.mkdirSync(DIR, { recursive: true });

const js = fs.readFileSync(path.join(__dirname, "build_proposal.js"), "utf8");
const daftar = (nama) => [...js.match(new RegExp(`const ${nama} = \\[([\\s\\S]*?)\\];`))[1].matchAll(/"([^"]+)"/g)]
  .map((m) => m[1].replace("\\u2019", "\u2019"));
const KOTA = [
  { kota: "Kota Balikpapan", tanggal: "13 November 2026", sekolah: daftar("BALIKPAPAN") },
  { kota: "Kabupaten Tuban", tanggal: "26 November 2026", sekolah: daftar("TUBAN") },
];

const FONT = "Montserrat", INK = "1D1D1F", NAVY = "0B396D", LINE = "8A93A0";
const W = 9638;

function runs(text, base = {}) {
  const out = [];
  const re = /(\[ISI TIM:[^\]]*\])|(\*\*[^*]+\*\*)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    if (m[1]) out.push(new TextRun({ text: m[1], ...base, bold: true, shading: { type: ShadingType.CLEAR, fill: "FFF200", color: "auto" } }));
    else out.push(new TextRun({ text: m[2].slice(2, -2), ...base, bold: true }));
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const p = (text, o = {}) => new Paragraph({
  children: runs(text, o.run || {}), alignment: o.align || AlignmentType.JUSTIFIED,
  spacing: { after: o.after ?? 120, before: o.before ?? 0, line: o.line || 300 }, pageBreakBefore: o.pb,
  indent: o.indent,
});
const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const B = { top: thin, bottom: thin, left: thin, right: thin };
const NB = { top: none, bottom: none, left: none, right: none };
function cell(lines, width, o = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, borders: o.borders || B, columnSpan: o.span,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    verticalAlign: o.valign || VerticalAlign.TOP,
    margins: { top: o.pad ?? 60, bottom: o.pad ?? 60, left: 90, right: 90 },
    children: (Array.isArray(lines) ? lines : [lines]).map((t) => new Paragraph({
      alignment: o.align || AlignmentType.LEFT, spacing: { after: 30, line: 270 },
      children: runs(String(t), { size: o.size || 19, bold: o.bold, color: o.color || INK }),
    })),
  });
}
const row = (cells) => new TableRow({ cantSplit: true, children: cells });
const tabel = (widths, rows) => new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows });
// baris isian "Label : nilai" tanpa garis
const isian = (pairs, lw = 2200) => tabel([lw, 300, W - lw - 300], pairs.map(([a, b]) => row([
  cell(a, lw, { borders: NB, pad: 20 }), cell(":", 300, { borders: NB, pad: 20 }), cell(b, W - lw - 300, { borders: NB, pad: 20 }),
])));
const styles = { default: { document: { run: { font: FONT, size: 19, color: INK } } } };
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1000, bottom: 900, left: 1134, right: 1134 } };
const TITIK = "........................................";

// ---------- 1. BAST ----------
function bast(k, nama, first) {
  return [
    new Paragraph({ alignment: AlignmentType.CENTER, pageBreakBefore: !first, spacing: { after: 40 },
      children: [new TextRun({ text: "BERITA ACARA SERAH TERIMA (BAST)", bold: true, size: 26, color: NAVY })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
      children: [new TextRun({ text: "Pigura Artefak Pertamina Inclusive Educators Development (PIED) 2026", bold: true, size: 20 })] }),
    p(`Nomor: [ISI TIM: nomor BAST]`, { align: AlignmentType.CENTER, after: 260 }),
    p(`Pada hari ini ${TITIK}, tanggal ${TITIK} 2027, yang bertanda tangan di bawah ini:`),
    p(`**1. Pihak Pertama**`, { after: 40 }),
    isian([
      ["Nama", "[ISI TIM: nama penanggung jawab Sanggabiz]"],
      ["Jabatan", "[ISI TIM: jabatan]"],
      ["Instansi", "Sanggabiz, pelaksana pekerjaan artefak PIED 2026 untuk Pertamina Foundation"],
    ]),
    p(`**2. Pihak Kedua**`, { before: 120, after: 40 }),
    isian([
      ["Nama", TITIK],
      ["Jabatan", `Kepala Sekolah / ${TITIK}`],
      ["Sekolah", `**${nama}**`],
      ["Kota/Kabupaten", k.kota],
    ]),
    p(`Pihak Pertama menyerahkan kepada Pihak Kedua, dan Pihak Kedua menerima dari Pihak Pertama, barang sebagai berikut:`, { before: 160 }),
    tabel([600, 5338, 1100, 2600], [
      row([cell("No", 600, { bold: true, align: AlignmentType.CENTER, fill: "DCE6F2" }), cell("Barang", 5338, { bold: true, fill: "DCE6F2" }),
        cell("Jumlah", 1100, { bold: true, align: AlignmentType.CENTER, fill: "DCE6F2" }), cell("Kondisi saat diterima", 2600, { bold: true, fill: "DCE6F2" })]),
      row([cell("1", 600, { align: AlignmentType.CENTER }),
        cell([`Pigura artefak dokumentasi PIED 2026 ${k.kota} (${k.tanggal})`, "Cetakan 40 x 60 cm, pigura aluminium silver berkaca, ukuran luar 48 x 68 cm, berlabel nama sekolah"], 5338),
        cell("1 unit", 1100, { align: AlignmentType.CENTER }),
        cell(["(   ) Baik", "(   ) Rusak", "Keterangan:", "..............................", ".............................."], 2600)]),
    ]),
    p(`Pigura ini merupakan pemberian Pertamina Foundation melalui Program Sobat Istimewa. Bila pigura diterima dalam kondisi rusak, Sanggabiz mengganti pigura tersebut paling lambat 7 hari kerja sejak kerusakan ditemukan, tanpa biaya bagi sekolah.`, { before: 160 }),
    p(`Berita acara ini dibuat rangkap dua, satu untuk Pihak Kedua dan satu untuk Pihak Pertama.`, { after: 300 }),
    tabel([W / 2, W / 2], [
      row([cell(["Pihak Kedua", "Yang menerima"], W / 2, { borders: NB, align: AlignmentType.CENTER, bold: true }),
        cell(["Pihak Pertama", "Yang menyerahkan"], W / 2, { borders: NB, align: AlignmentType.CENTER, bold: true })]),
      row([cell(["", "", "", "", "Tanda tangan dan stempel sekolah", "", `(${TITIK})`], W / 2, { borders: NB, align: AlignmentType.CENTER, size: 17 }),
        cell(["", "", "", "", "", "", "([ISI TIM: nama penanggung jawab Sanggabiz])"], W / 2, { borders: NB, align: AlignmentType.CENTER, size: 17 })]),
    ]),
    p(`Diantar oleh kurir: ${TITIK}   Nomor HP: ${TITIK}`, { before: 300, after: 0, run: { size: 17 }, align: AlignmentType.LEFT }),
  ];
}
const bastDoc = new Document({
  creator: "Sanggabiz", title: "Draf BAST Pigura PIED 2026", styles,
  sections: [{ properties: { page }, children: KOTA.flatMap((k, ki) => k.sekolah.flatMap((s, i) => bast(k, s, ki === 0 && i === 0))) }],
});

// ---------- 2. Surat pemberitahuan ----------
const tabelSekolah = () => {
  const [b, t] = [KOTA[0].sekolah, KOTA[1].sekolah];
  const wd = [600, 4219, 600, 4219];
  const rows = [row([cell("No", wd[0], { bold: true, fill: "DCE6F2", align: AlignmentType.CENTER }), cell(`${KOTA[0].kota}`, wd[1], { bold: true, fill: "DCE6F2" }),
    cell("No", wd[2], { bold: true, fill: "DCE6F2", align: AlignmentType.CENTER }), cell(`${KOTA[1].kota}`, wd[3], { bold: true, fill: "DCE6F2" })])];
  for (let i = 0; i < Math.max(b.length, t.length); i++) {
    rows.push(row([cell(b[i] ? String(i + 1) : "", wd[0], { align: AlignmentType.CENTER, size: 17, pad: 30 }), cell(b[i] || "", wd[1], { size: 17, pad: 30 }),
      cell(t[i] ? String(i + 1) : "", wd[2], { align: AlignmentType.CENTER, size: 17, pad: 30 }), cell(t[i] || "", wd[3], { size: 17, pad: 30 })]));
  }
  return tabel(wd, rows);
};
const surat = [
  p(`[ISI TIM: kop surat Pertamina Foundation]`, { align: AlignmentType.CENTER, after: 300 }),
  p(`[ISI TIM: kota], [ISI TIM: tanggal surat]`, { align: AlignmentType.RIGHT, after: 200 }),
  isian([
    ["Nomor", "[ISI TIM: nomor surat]"],
    ["Lampiran", "1 berkas"],
    ["Perihal", "**Pemberitahuan Pemberian Pigura Artefak PIED 2026**"],
  ], 1500),
  p(`Kepada Yth.`, { before: 240, after: 0, align: AlignmentType.LEFT }),
  p(`Kepala Sekolah Penerima Beasiswa Sobat Istimewa`, { after: 0, align: AlignmentType.LEFT }),
  p(`di Kota Balikpapan dan Kabupaten Tuban (daftar terlampir)`, { after: 0, align: AlignmentType.LEFT }),
  p(`di tempat`, { after: 240, align: AlignmentType.LEFT }),
  p(`Dengan hormat,`),
  p(`Pertamina Foundation telah menyelenggarakan kegiatan Pertamina Inclusive Educators Development (PIED) 2026 di Kota Balikpapan pada 13 November 2026 dan di Kabupaten Tuban pada 26 November 2026. Kegiatan tersebut diikuti guru dari sekolah penerima Beasiswa Sobat Istimewa.`),
  p(`Sebagai bentuk apresiasi atas peran Bapak/Ibu dalam mendampingi anak didik penerima Beasiswa Sobat Istimewa, Pertamina Foundation memberikan satu pigura berisi dokumentasi kegiatan PIED 2026 kepada setiap sekolah. Pigura berukuran 48 x 68 cm dan berlabel nama sekolah.`),
  p(`Pigura akan diantar oleh kurir dari Sanggabiz, mitra pelaksana Pertamina Foundation, pada [ISI TIM: rentang tanggal pengantaran]. Kami mohon Bapak/Ibu atau wakil sekolah berkenan menerima pigura tersebut, memeriksa kondisinya, lalu menandatangani dan menstempel Berita Acara Serah Terima (BAST) yang dibawa kurir.`),
  p(`Untuk koordinasi pengantaran, Bapak/Ibu dapat menghubungi [ISI TIM: nama dan nomor kontak Sanggabiz].`),
  p(`Demikian pemberitahuan ini kami sampaikan. Atas perhatian dan kerja sama Bapak/Ibu, kami ucapkan terima kasih.`, { after: 360 }),
  p(`Hormat kami,`, { after: 0, align: AlignmentType.LEFT }),
  p(`Pertamina Foundation`, { after: 1000, align: AlignmentType.LEFT }),
  p(`[ISI TIM: nama penanda tangan]`, { after: 0, align: AlignmentType.LEFT, run: { bold: true } }),
  p(`[ISI TIM: jabatan]`, { after: 360, align: AlignmentType.LEFT }),
  p(`Tembusan: [ISI TIM: hapus bila tidak perlu]`, { after: 0, align: AlignmentType.LEFT, run: { size: 17 } }),
  p(`1. Kepala Dinas Pendidikan dan Kebudayaan Kota Balikpapan`, { after: 0, align: AlignmentType.LEFT, run: { size: 17 } }),
  p(`2. Kepala Dinas Pendidikan dan Kebudayaan Kabupaten Tuban`, { after: 0, align: AlignmentType.LEFT, run: { size: 17 } }),
  p(`**Lampiran. Daftar Sekolah Penerima Pigura Artefak PIED 2026**`, { pb: true, align: AlignmentType.LEFT, after: 160 }),
  tabelSekolah(),
];
const suratDoc = new Document({
  creator: "Sanggabiz", title: "Draf Surat Pemberitahuan Pemberian Pigura PIED 2026", styles,
  sections: [{ properties: { page }, children: surat }],
});

Promise.all([
  Packer.toBuffer(bastDoc).then((b) => fs.writeFileSync(path.join(DIR, "Draf BAST Pigura PIED 2026.docx"), b)),
  Packer.toBuffer(suratDoc).then((b) => fs.writeFileSync(path.join(DIR, "Draf Surat Pemberitahuan Pertamina Foundation.docx"), b)),
]).then(() => console.log("tersimpan di", DIR, "BAST:", KOTA[0].sekolah.length + KOTA[1].sekolah.length, "halaman"));
