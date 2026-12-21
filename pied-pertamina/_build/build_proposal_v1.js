// Membuat proposal docx artefak PIED. Jalankan dari akar repo:
//   python3 -I pied-pertamina/_build/build_kolase.py && python3 -I pied-pertamina/_build/build_alur.py
//   NODE_PATH=$(npm root -g) node pied-pertamina/_build/build_proposal_v1.js
// Arsip skrip v1 (gaya laporan kegiatan). Versi terbaru: build_proposal.js
// Gaya halaman mengikuti laporan kegiatan PIED Balikpapan dan Tuban (kepala biru, Arial).
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Header, Footer,
  AlignmentType, BorderStyle, WidthType, ShadingType, PageNumber, LevelFormat, VerticalAlign, TabStopType,
} = require("docx");

const VERSI = "v1";
const OUT = path.join(__dirname, "..", "proposal", `${VERSI} Proposal Desain Cetak dan Distribusi Artefak PIED 2026 - Balikpapan dan Tuban.docx`);
const A = (f) => path.join(__dirname, "assets", f);
const O = (f) => path.join(__dirname, "out", f);

const BLUE = "1B4F79", BLUE2 = "1F6FA8", HEAD_BG = "DCE8F3", ALT = "F3F7FB", LINE = "B9C7D6", INK = "1D1D1F", MUTED = "5C5F66";
const FONT = "Arial";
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
  children: runs(text, o.run || {}), alignment: o.align || AlignmentType.JUSTIFIED,
  spacing: { after: o.after ?? 120, before: o.before ?? 0, line: 290 }, keepNext: o.keepNext,
});
const h1 = (text, pb = false) => new Paragraph({ heading: "Heading1", children: [new TextRun(text)], pageBreakBefore: pb, keepNext: true });
const h2 = (text) => new Paragraph({ heading: "Heading2", children: [new TextRun(text)], keepNext: true });
const bullet = (text) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(text), spacing: { after: 60, line: 280 } });
const caption = (text) => new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 17, color: MUTED })], spacing: { after: 200 } });
const tlabel = (text) => new Paragraph({ children: [new TextRun({ text, bold: true, size: 17, color: INK })], spacing: { before: 120, after: 60 }, keepNext: true });
const n = (v) => Math.round(v).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
const img = (file, w, h, type = "png") => new ImageRun({ type, data: fs.readFileSync(file), transformation: { width: w, height: h } });
const centerImg = (file, w, h, type) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, keepNext: true, children: [img(file, w, h, type)] });

// ---------- penolong tabel ----------
const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const borders = { top: thin, bottom: thin, left: thin, right: thin };
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
function cell(content, width, o = {}) {
  const lines = Array.isArray(content) ? content : [content];
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, borders: o.borders || borders, columnSpan: o.span,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    verticalAlign: o.valign || VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: lines.map((t) => new Paragraph({
      alignment: o.align || AlignmentType.LEFT, spacing: { after: 20, line: 250 }, keepNext: o.keepNext,
      children: runs(String(t), { size: o.size || 18, bold: o.bold, color: o.color || INK }),
    })),
  });
}
function table(widths, header, rows, o = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const head = new TableRow({
    tableHeader: true, cantSplit: true,
    children: header.map((t, i) => cell(t, widths[i], { fill: BLUE, color: "FFFFFF", bold: true, size: 17, align: AlignmentType.CENTER })),
  });
  let k = 0;
  const body = rows.map((r) => {
    if (r.group) { k = 0; return new TableRow({ cantSplit: true, children: [cell(r.group, total, { fill: HEAD_BG, bold: true, span: widths.length, keepNext: true })] }); }
    if (r.sum) {
      return new TableRow({ cantSplit: true, children: [
        cell(r.sum, total - widths[widths.length - 1], { fill: r.fill || HEAD_BG, bold: true, span: widths.length - 1 }),
        cell(r.val, widths[widths.length - 1], { fill: r.fill || HEAD_BG, bold: true, align: AlignmentType.RIGHT }),
      ] });
    }
    k += 1;
    return new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, widths[i], {
      fill: k % 2 === 0 ? ALT : undefined, align: o.align && o.align[i], bold: o.boldFirst && i === 0,
      valign: o.top ? VerticalAlign.TOP : VerticalAlign.CENTER,
    })) });
  });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}
const spacer = (s = 120) => new Paragraph({ spacing: { after: s }, children: [] });

// ---------- data ----------
const TUBAN = [
  "SD Negeri Remen 2", "SD Negeri Beji 1", "SD Negeri Mentoso", "MI Al Falahiyah Sumurgeneng", "SD Negeri Purworejo",
  "MI Hidayatul Mubtadiin Sugihwaras", "SD Negeri Beji 2", "SD Negeri Sumurgeneng 2", "MI Manbail Huda Kaliuntu", "SD Negeri Belikanget",
  "SD Dawung I", "SD Negeri Rawasan", "SD Negeri Remen 1", "SD Negeri Karangasem", "SD Negeri Sekardadi",
  "SD Negeri Jenu", "SD Negeri Karangtinoto I", "SD Negeri Sugihwaras 2", "SD Negeri Panyuran I", "SDK Santo Petrus",
  "SD Negeri Pulogede I",
];
const N_BPP = 18, N_TBN = TUBAN.length, N_ALL = N_BPP + N_TBN;

// Satu opsi. Hitungan dan sumber harga di ../01-RISET-HARGA.md dan ../02-CATATAN-TIM.md
const ANGGARAN = [
  { group: "A. Desain kolase" },
  ["Pemilihan foto dan desain kolase per kota (dua kali revisi)", 2, "desain", 1500000],
  ["Nama sekolah pada tiap berkas dan penyiapan berkas cetak 300 dpi", N_ALL, "berkas", 25000],
  ["Cetak uji warna 60 x 40 cm", 2, "lembar", 90000],
  { group: `B. Cetak dan pigura, Kota Balikpapan (${N_BPP} sekolah)` },
  ["Cetak foto kolase 60 x 40 cm, kertas foto doff kualitas lab", N_BPP, "lembar", 90000],
  ["Pigura list aluminium silver 60 x 40 cm, kaca bening, papan belakang, gantungan, termasuk pemasangan cetakan", N_BPP, "unit", 225000],
  ["Kemasan pelindung: pelindung sudut, plastik gelembung, kardus", N_BPP, "unit", 25000],
  ["Paku beton dan kait untuk pemasangan di dinding sekolah", N_BPP, "set", 10000],
  { group: `C. Cetak dan pigura, Kabupaten Tuban (${N_TBN} sekolah)` },
  ["Cetak foto kolase 60 x 40 cm, kertas foto doff kualitas lab", N_TBN, "lembar", 80000],
  ["Pigura list aluminium silver 60 x 40 cm, kaca bening, papan belakang, gantungan, termasuk pemasangan cetakan", N_TBN, "unit", 200000],
  ["Kemasan pelindung: pelindung sudut, plastik gelembung, kardus", N_TBN, "unit", 25000],
  ["Paku beton dan kait untuk pemasangan di dinding sekolah", N_TBN, "set", 10000],
  { group: "D. Distribusi dan serah terima, Kota Balikpapan" },
  ["Koordinasi jadwal serah terima, surat pengantar, dan lembar tanda terima", N_BPP, "sekolah", 50000],
  ["Sewa mobil dengan sopir", 2, "hari", 750000],
  ["Bahan bakar dan parkir", 2, "hari", 200000],
  ["Petugas serah terima dan dokumentasi", 2, "orang-hari", 300000],
  { group: "E. Distribusi dan serah terima, Kabupaten Tuban" },
  ["Koordinasi jadwal serah terima, surat pengantar, dan lembar tanda terima", N_TBN, "sekolah", 50000],
  ["Sewa mobil dengan sopir", 3, "hari", 600000],
  ["Bahan bakar dan parkir", 3, "hari", 250000],
  ["Petugas serah terima dan dokumentasi", 3, "orang-hari", 300000],
  { group: "F. Manajemen proyek dan laporan" },
  ["Manajer proyek, empat minggu paruh waktu", 0.5, "orang-bulan", 8000000],
  ["Laporan distribusi: foto serah terima dan tanda terima 39 sekolah", 1, "paket", 1000000],
];
let SUBTOTAL = 0, no = 0;
const rowsAnggaran = [];
const subtotalKel = {};
let kel = null;
for (const r of ANGGARAN) {
  if (r.group) { kel = r.group; subtotalKel[kel] = 0; rowsAnggaran.push(r); continue; }
  no += 1;
  const j = r[1] * r[3];
  SUBTOTAL += j; subtotalKel[kel] += j;
  rowsAnggaran.push([String(no), r[0], String(r[1]).replace(".", ","), r[2], n(r[3]), n(j)]);
}
const FEE = Math.round(SUBTOTAL * 0.10);
const TOTAL = SUBTOTAL + FEE;
const PER_SEKOLAH = Math.round(TOTAL / N_ALL / 1000) * 1000;
rowsAnggaran.push({ sum: "Subtotal", val: n(SUBTOTAL) });
rowsAnggaran.push({ sum: "Fee Manajemen (10%)", val: n(FEE), fill: "FFFFFF" });
rowsAnggaran.push({ sum: "Total", val: n(TOTAL) });

// ---------- kepala dan kaki halaman ----------
const header = new Header({ children: [
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [1300, W - 1300],
    borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none },
    rows: [new TableRow({ children: [
      new TableCell({ width: { size: 1300, type: WidthType.DXA }, borders: { top: none, bottom: none, left: none, right: none }, verticalAlign: VerticalAlign.CENTER,
        children: [new Paragraph({ children: [img(A("logo_sanggabiz.png"), 58, 53)] })] }),
      new TableCell({ width: { size: W - 1300, type: WidthType.DXA }, borders: { top: none, bottom: none, left: none, right: none }, verticalAlign: VerticalAlign.CENTER,
        children: [
          new Paragraph({ spacing: { after: 20 }, children: [new TextRun({ text: "PT SANGGA PELATIHAN ANDA", bold: true, size: 28, color: BLUE2, font: FONT })] }),
          new Paragraph({ spacing: { after: 0 }, children: [new TextRun({ text: "Jalan Bambu Gading No. 111, Tirtoadi, Mlati, Sleman, Daerah Istimewa Yogyakarta", size: 16, color: MUTED, font: FONT })] }),
          new Paragraph({ spacing: { after: 0 }, children: [new TextRun({ text: "Email: info@sanggabiz.com  |  Website: sanggabiz.com", size: 16, color: MUTED, font: FONT })] }),
        ] }),
    ] })],
  }),
  new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: BLUE2, space: 1 } }, spacing: { after: 120 }, children: [] }),
] });
const footer = new Footer({ children: [new Paragraph({
  border: { top: { style: BorderStyle.SINGLE, size: 4, color: LINE, space: 4 } },
  tabStops: [{ type: TabStopType.RIGHT, position: W }],
  children: [
    new TextRun({ text: "Proposal Desain, Cetak, dan Distribusi Artefak PIED 2026", size: 16, color: MUTED }),
    new TextRun({ text: "\tHalaman ", size: 16, color: MUTED }),
    new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED }),
    new TextRun({ text: " dari ", size: 16, color: MUTED }),
    new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, color: MUTED }),
  ],
})] });

// ---------- isi ----------
const judul = [
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 0 }, children: [new TextRun({ text: "PROPOSAL DESAIN, CETAK, DAN DISTRIBUSI ARTEFAK", bold: true, size: 32, color: BLUE })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, children: [new TextRun({ text: "PERTAMINA INCLUSIVE EDUCATORS DEVELOPMENT 2026", bold: true, size: 32, color: BLUE })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: [new TextRun({ text: "Kolase dokumentasi berpigura untuk sekolah di Kota Balikpapan dan Kabupaten Tuban", size: 21, color: MUTED })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 }, children: [new TextRun({ text: "Desember 2026", size: 21, color: MUTED })] }),
];

const pembuka = p(`Sanggabiz telah menyelenggarakan Pertamina Inclusive Educators Development (PIED) di Kota Balikpapan pada 13 November 2026 dan di Kabupaten Tuban pada 26 November 2026. Sebagai lanjutan, kami mengajukan pembuatan artefak kegiatan: kolase foto berukuran 60 x 40 cm dalam pigura, satu untuk setiap sekolah yang anak didiknya menerima Beasiswa Sobat Istimewa dari Pertamina Foundation. Kami mengerjakan desain, cetak, pemasangan pigura, pengantaran ke sekolah, sampai laporan serah terima.`);

const identitas = new Table({
  width: { size: W, type: WidthType.DXA }, columnWidths: [2700, W - 2700],
  rows: [
    ["Nama pekerjaan", "Desain, cetak, dan distribusi artefak PIED 2026"],
    ["Pemberi kerja", "Pertamina Foundation"],
    ["Kegiatan asal", "PIED Kota Balikpapan, 13 November 2026, dan PIED Kabupaten Tuban, 26 November 2026"],
    ["Artefak", "Kolase foto kegiatan 60 x 40 cm, pigura list aluminium silver, kaca bening, gantungan di belakang"],
    ["Jumlah", `${N_ALL} pigura: ${N_BPP} sekolah di Kota Balikpapan dan ${N_TBN} sekolah di Kabupaten Tuban`],
    ["Waktu pengerjaan", "Empat minggu sejak proposal disetujui"],
    ["Nilai penawaran", `Rp ${n(TOTAL)}, termasuk fee manajemen 10 persen`],
  ].map(([a, b]) => new TableRow({ cantSplit: true, children: [cell(a, 2700, { fill: HEAD_BG, bold: true }), cell(b, W - 2700, { bold: a === "Nilai penawaran" })] })),
});

const bab1 = [
  h1("1. Latar Belakang"),
  p(`Dua kegiatan PIED sudah selesai dan sudah diserahterimakan. Di Balikpapan, 54 guru dari 24 sekolah hadir langsung di Atwork Coworking Space, dan 24 guru dari Tuban mengikuti secara daring. Di Tuban, 29 guru dari 20 sekolah hadir di Ruang Rapat lantai 2 Dinas Pendidikan Kabupaten Tuban, dan 22 guru dari Balikpapan mengikuti secara daring. Foto dan video kedua kegiatan tersimpan di folder dokumentasi yang sudah kami serahkan.`),
  p(`Dokumentasi itu saat ini hanya dimiliki panitia dan guru yang hadir. Kolase berpigura membawa kegiatan tersebut ke sekolah. Pigura dipajang di ruang guru atau ruang kepala sekolah, sehingga warga sekolah dan orang tua murid melihat bahwa sekolah ini ikut dalam program Pertamina Foundation, dan guru yang hadir punya pengingat atas materi pendampingan anak berkebutuhan khusus yang mereka terima.`),
  h2("Hasil yang dituju"),
  bullet(`Setiap sekolah penerima mendapat satu kolase berpigura dari kegiatan di kotanya, dengan nama sekolah tercetak di kolase.`),
  bullet(`Pigura tiba dalam keadaan utuh dan diterima pihak sekolah, dibuktikan dengan foto serah terima dan tanda terima berstempel sekolah.`),
  bullet(`Pertamina Foundation menerima satu laporan distribusi untuk ${N_ALL} sekolah.`),
];

const bab2 = [
  h1("2. Artefak yang Diterima Sekolah", true),
  p(`Setiap kota mendapat satu desain kolase dari kegiatannya sendiri. Di sisi kiri tertulis nama program, kota, tanggal, tempat, dan angka kehadiran. Di sisi kanan tersusun tujuh foto: satu foto bersama berukuran besar dan enam foto sambutan, sesi materi, serta diskusi guru. Di bagian bawah tercetak nama sekolah penerima dan ucapan terima kasih karena telah mendampingi anak didik penerima Beasiswa Sobat Istimewa.`),
  centerImg(O("pigura-tuban.jpg"), 560, 400, "jpg"),
  caption("Gambar 1. Contoh desain kolase PIED Kabupaten Tuban di dalam pigura 60 x 40 cm. Foto dari dokumentasi kegiatan 26 November 2026. Logo resmi Pertamina Foundation dipasang setelah disetujui."),
  tlabel("Tabel 1. Spesifikasi artefak"),
  table([2300, W - 2300], ["Bagian", "Spesifikasi"], [
    ["Ukuran", "60 x 40 cm, posisi mendatar"],
    ["Desain", "Satu desain per kota. Tujuh foto kegiatan, nama program, tanggal dan tempat, angka kehadiran, logo Pertamina Foundation, nama sekolah penerima, dan ucapan terima kasih"],
    ["Cetak", "Kertas foto doff kualitas lab, 300 dpi, dari berkas foto asli resolusi penuh. Permukaan doff mengurangi pantulan di balik kaca"],
    ["Pigura", "List aluminium warna silver, sudut rapat, lebar list sekitar 2 cm sesuai contoh vendor"],
    ["Kaca", "Kaca bening 2 mm di depan cetakan"],
    ["Bagian belakang", "Papan penutup dan gantungan kawat, siap digantung"],
    ["Kemasan", "Pelindung sudut, plastik gelembung, dan kardus untuk setiap pigura"],
    ["Pemasangan", "Paku beton dan kait disertakan. Petugas kami membantu memasang di dinding bila sekolah sudah menyiapkan tempatnya"],
  ], { boldFirst: true, top: true }),
  spacer(200),
  centerImg(O("kolase-balikpapan.jpg"), 420, 280, "jpg"),
  caption("Gambar 2. Desain kolase PIED Kota Balikpapan memakai tata letak yang sama dengan foto kegiatan 13 November 2026. Nama sekolah diisi setelah daftar sekolah diterima."),
  p(`Foto pada contoh di atas diambil dari laporan kegiatan sehingga resolusinya lebih rendah. Berkas cetak memakai foto asli dari folder dokumentasi.`, { run: { size: 18, color: MUTED } }),
];

const bab3 = [
  h1("3. Cara Kami Mengerjakan"),
  p(`Pekerjaan dibagi menjadi empat tahap selama empat minggu. Cetak dan pigura dikerjakan vendor di Balikpapan dan di Tuban, sehingga pigura berkaca tidak perlu dikirim antarpulau, dan pengantaran dilakukan petugas setempat.`),
  centerImg(O("alur-kerja.png"), 640, 240),
  caption("Gambar 3. Empat tahap pekerjaan dan hasil tiap tahap."),
  h2("Tahap 1. Desain"),
  p(`Kami memilih foto terbaik dari dokumentasi tiap kota: foto bersama, sambutan, sesi materi, dan diskusi guru. Dua desain, satu untuk Balikpapan dan satu untuk Tuban, kami kirim ke Pertamina Foundation dalam bentuk PDF dengan dua kali kesempatan revisi.`),
  h2("Tahap 2. Cetak dan pigura"),
  p(`Setelah desain disetujui, kami menyiapkan ${N_ALL} berkas cetak dengan nama sekolah masing-masing. Satu cetak uji di tiap kota dipakai untuk memeriksa warna sebelum seluruh lembar dicetak. Petugas kami memeriksa setiap pigura sebelum dikemas: ejaan nama sekolah, kebersihan kaca, kerapatan sudut list, dan kekuatan gantungan.`),
  h2("Tahap 3. Distribusi dan serah terima"),
  p(`Kami menghubungi setiap sekolah untuk menyepakati hari dan jam serah terima, lalu mengirim surat pengantar. Petugas mengantar pigura dengan mobil sewaan, menyerahkannya kepada kepala sekolah atau wakilnya, membantu memasang bila tempatnya sudah siap, dan mengambil foto serah terima. Balikpapan membutuhkan dua hari untuk ${N_BPP} sekolah. Tuban membutuhkan tiga hari untuk ${N_TBN} sekolah yang tersebar di beberapa kecamatan. Rute dikunci setelah alamat setiap sekolah dicek.`),
  h2("Tahap 4. Laporan"),
  p(`Laporan distribusi memuat daftar ${N_ALL} sekolah, tanggal serah terima, nama dan jabatan penerima, foto serah terima, dan pindaian tanda terima berstempel sekolah. Bentuknya sama dengan laporan kegiatan PIED yang sudah kami serahkan.`),
];

// Tabel sekolah Tuban dua kolom
const half = Math.ceil(TUBAN.length / 2);
const sekolahRows = [];
for (let i = 0; i < half; i++) {
  sekolahRows.push([String(i + 1), TUBAN[i], TUBAN[i + half] ? String(i + 1 + half) : "", TUBAN[i + half] || ""]);
}
const bab4 = [
  h1("4. Sekolah Penerima"),
  h2(`4.1 Kota Balikpapan: ${N_BPP} sekolah`),
  p(`Daftar ${N_BPP} sekolah penerima di Kota Balikpapan menyusul dari Pertamina Foundation. Nama sekolah dicetak di kolase, jadi daftar ini kami perlukan sebelum Tahap 2 dimulai. [ISI TIM: daftar ${N_BPP} sekolah Balikpapan setelah diterima dari Pertamina Foundation]`),
  h2(`4.2 Kabupaten Tuban: ${N_TBN} sekolah`),
  p(`Daftar berikut sesuai sekolah sasaran pada laporan kegiatan PIED Kabupaten Tuban, 26 November 2026.`),
  tlabel(`Tabel 2. Sekolah penerima di Kabupaten Tuban`),
  table([600, (W - 1200) / 2, 600, (W - 1200) / 2], ["No", "Sekolah", "No", "Sekolah"], sekolahRows, { align: [AlignmentType.CENTER, null, AlignmentType.CENTER, null] }),
  spacer(200),
  h1("5. Jadwal"),
  p(`Minggu pertama dimulai setelah proposal disetujui. Serah terima dijadwalkan pada hari sekolah aktif, menyesuaikan kalender sekolah setelah libur semester. [ISI TIM: tanggal mulai dan tanggal distribusi setelah disepakati dengan Pertamina Foundation]`),
  tlabel("Tabel 3. Jadwal pekerjaan"),
  (() => {
    const wd = [3838, 1450, 1450, 1450, 1450];
    const on = (b) => ({ txt: b ? "V" : "" , b });
    const rows = [
      ["Desain dan persetujuan", 1, 0, 0, 0],
      ["Nama sekolah, cetak uji, cetak, dan pigura", 0, 1, 0, 0],
      ["Koordinasi jadwal dengan sekolah", 0, 1, 1, 0],
      ["Distribusi dan serah terima", 0, 0, 1, 0],
      ["Laporan distribusi", 0, 0, 0, 1],
    ];
    return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: wd, rows: [
      new TableRow({ tableHeader: true, children: ["Tahapan", "Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"].map((t, i) => cell(t, wd[i], { fill: BLUE, color: "FFFFFF", bold: true, size: 17, align: AlignmentType.CENTER })) }),
      ...rows.map((r) => new TableRow({ cantSplit: true, children: r.map((v, i) => i === 0 ? cell(v, wd[0]) : cell(v ? "V" : "", wd[i], { fill: v ? BLUE2 : undefined, color: "FFFFFF", bold: true, align: AlignmentType.CENTER })) })),
    ] });
  })(),
];

const bab6 = [
  h1("6. Anggaran"),
  p(`Anggaran disusun per baris dengan volume dan harga satuan, dikelompokkan mengikuti tahap pekerjaan. Susunan subtotal, fee manajemen 10 persen, dan total sama dengan tagihan dua kegiatan PIED sebelumnya. Biaya rata-rata sekitar Rp ${n(PER_SEKOLAH)} per sekolah, sudah termasuk desain, cetak, pigura, pengantaran, dan laporan.`),
  tlabel("Tabel 4. Rincian anggaran (Rp)"),
  table([500, 4338, 750, 1250, 1300, 1500], ["No", "Komponen", "Vol", "Satuan", "Harga satuan", "Jumlah"], rowsAnggaran,
    { align: [AlignmentType.CENTER, null, AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.RIGHT, AlignmentType.RIGHT] }),
  spacer(80),
  p(`[ISI TIM: harga cetak dan pigura dikunci setelah penawaran tertulis dari tiga vendor di setiap kota. Tulis "sudah termasuk pajak" atau tambahkan baris PPN sesuai status PKP]`, { run: { size: 18 } }),
  h2("Catatan anggaran"),
  bullet(`Cetak dan pigura dikerjakan di Balikpapan dan Tuban. Tidak ada ongkos kirim antarpulau untuk pigura berkaca.`),
  bullet(`Petugas antar dan sopir berasal dari kota masing-masing. Tidak ada biaya perjalanan dan penginapan tim dari Yogyakarta.`),
  bullet(`Harga Balikpapan sedikit di atas Tuban karena harga bahan dan jasa di Kalimantan Timur lebih tinggi.`),
  bullet(`Fee manajemen adalah satu-satunya komponen keuntungan kami. Harga barang ditulis sesuai harga pasar.`),
];

const bab7 = [
  h1("7. Yang Kami Perlukan dari Pertamina Foundation"),
  bullet(`Daftar ${N_BPP} sekolah penerima di Kota Balikpapan, beserta alamat bila ada.`),
  bullet(`Logo resmi Pertamina Foundation dan logo lain yang perlu tampil di kolase, beserta ketentuan pemakaiannya.`),
  bullet(`Persetujuan desain paling lambat tiga hari kerja setelah desain dikirim, agar jadwal empat minggu terjaga.`),
  bullet(`Surat pemberitahuan kepada sekolah atau dinas pendidikan, bila Pertamina Foundation menghendaki serah terima disertai surat resmi.`),
  h1("8. Penutup"),
  p(`Kami siap memulai desain begitu proposal ini disetujui. Pertanyaan dan masukan dapat disampaikan kepada tim Academy Sanggabiz melalui partnership@sanggabiz.com atau WhatsApp 0877-7413-4288.`),
  spacer(80),
  p(`Yogyakarta, [ISI TIM: tanggal surat]`, { align: AlignmentType.LEFT, keepNext: true }),
  p(`Hormat kami,`, { align: AlignmentType.LEFT, after: 900, keepNext: true }),
  new Paragraph({ keepNext: true, children: [new TextRun({ text: "Muhammad Muchson", bold: true, underline: {} })], spacing: { after: 20 } }),
  new Paragraph({ children: [new TextRun({ text: "Head of Academy, PT Sangga Pelatihan Anda" })] }),
];

const doc = new Document({
  creator: "Sanggabiz",
  title: "Proposal Desain, Cetak, dan Distribusi Artefak PIED 2026",
  styles: {
    default: { document: { run: { font: FONT, size: 21, color: INK } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, color: BLUE, font: FONT }, paragraph: { spacing: { before: 280, after: 140 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, color: INK, font: FONT }, paragraph: { spacing: { before: 180, after: 90 }, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 420, hanging: 260 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134, header: 500, footer: 500 } } },
    headers: { default: header }, footers: { default: footer },
    children: [...judul, pembuka, spacer(60), tlabel("Identitas pekerjaan"), identitas, ...bab1, ...bab2, ...bab3, ...bab4, ...bab6, ...bab7],
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(OUT, buf);
  console.log("tersimpan:", OUT);
  console.log("subtotal", n(SUBTOTAL), "fee", n(FEE), "total", n(TOTAL), "per sekolah", n(PER_SEKOLAH));
  for (const [k, v] of Object.entries(subtotalKel)) console.log(k, n(v));
});
