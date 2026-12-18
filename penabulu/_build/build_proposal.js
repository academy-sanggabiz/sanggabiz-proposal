// Membuat proposal docx Penabulu TFCCA. Jalankan dari folder ini: NODE_PATH=$(npm root -g) node build_proposal.js
// Lembar Story of Change dibuat lebih dulu dengan: NODE_PATH=$(npm root -g) node render_aset.js
// Kerangka penolong disalin dari aqiqah-alkautsar/_build/build_proposal.js.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Footer,
  AlignmentType, BorderStyle, WidthType, ShadingType, HeightRule, PageNumber, LevelFormat,
  VerticalAlign, TabStopType,
} = require("docx");

const NAVY = "0B396D", GOLD = "FFC00C", SEA = "0E7C86", INK = "1D1D1F", MUTED = "5C5F66", LINE = "C9D2DE", SOFT = "EEF3F9";
const FONT = "Montserrat";
const W = 9638; // lebar isi A4 dengan margin 2 cm
const A = (f) => path.join(__dirname, "assets", f);
const JUDUL = "Penguatan Kapasitas dan Dukungan Teknis Komunikasi Program TFCCA";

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
  spacing: { after: o.after ?? 120, before: o.before ?? 0, line: o.line ?? 300 },
  keepNext: o.keepNext,
});
const note = (text) => p(text, { run: { color: MUTED, size: 17 } });
const h1 = (text, pb = true) => new Paragraph({ heading: "Heading1", children: [new TextRun({ text })], pageBreakBefore: pb, keepNext: true, spacing: pb ? undefined : { before: 360, after: 200 } });
const h2 = (text) => new Paragraph({ heading: "Heading2", children: [new TextRun({ text })], keepNext: true });
const bullet = (text) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(text), spacing: { after: 70, line: 290 } });
const caption = (text) => new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 17, color: INK })], spacing: { after: 200 } });
const spacer = (n = 120) => new Paragraph({ spacing: { after: n }, children: [] });
const img = (file, w, h, type = "png") => new ImageRun({ type, data: fs.readFileSync(A(file)), transformation: { width: w, height: h } });

// ---------- penolong tabel ----------
const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const borders = { top: thin, bottom: thin, left: thin, right: thin };
function cell(content, width, o = {}) {
  const lines = Array.isArray(content) ? content : [content];
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, borders: o.borders || borders, columnSpan: o.span,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    verticalAlign: o.valign || VerticalAlign.TOP,
    margins: { top: o.pad ?? 70, bottom: o.pad ?? 70, left: 100, right: 100 },
    children: lines.map((t) => new Paragraph({
      alignment: o.align || AlignmentType.LEFT, spacing: { after: 40, line: 260 },
      children: runs(t, { size: o.size || 17, bold: o.bold, color: o.color || INK }),
    })),
  });
}
// align: daftar perataan per kolom (opsional), bold: indeks baris yang ditebalkan
function table(widths, header, rows, o = {}) {
  const head = header ? [new TableRow({
    tableHeader: true, cantSplit: true,
    children: header.map((t, i) => cell(t, widths[i], { fill: NAVY, color: "FFFFFF", bold: true, size: 16, align: o.align ? o.align[i] : undefined })),
  })] : [];
  const body = rows.map((r, ri) => {
    const strong = o.strongRows && o.strongRows.includes(ri);
    return new TableRow({
      cantSplit: true,
      children: r.map((c, i) => cell(c, widths[i], {
        fill: strong ? SOFT : (o.zebra === false ? undefined : (ri % 2 ? "F7F9FC" : undefined)),
        bold: strong || (o.boldFirst !== false && i === 0),
        size: o.size, align: o.align ? o.align[i] : undefined,
        color: (o.boldFirst !== false && i === 0) || strong ? NAVY : INK,
      })),
    });
  });
  return new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows: [...head, ...body] });
}
function callout(title, lines) {
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ cantSplit: true, children: [new TableCell({
      width: { size: W, type: WidthType.DXA },
      borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 36, color: GOLD } },
      shading: { fill: SOFT, type: ShadingType.CLEAR, color: "auto" },
      margins: { top: 140, bottom: 140, left: 220, right: 220 },
      children: [
        new Paragraph({ spacing: { after: 70 }, children: [new TextRun({ text: title, bold: true, size: 19, color: NAVY })] }),
        ...lines.map((t) => new Paragraph({ spacing: { after: 50, line: 285 }, children: runs(t, { size: 18 }) })),
      ],
    })] })],
  });
}
const rp = (n) => n.toLocaleString("id-ID");

// ---------- alur kerja (kotak bernomor) ----------
function alur(steps) {
  const w = Math.floor(W / steps.length);
  return new Table({
    width: { size: w * steps.length, type: WidthType.DXA }, columnWidths: steps.map(() => w),
    rows: [new TableRow({ cantSplit: true, children: steps.map(([n, judul, waktu, isi], i) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      borders: { top: { style: BorderStyle.SINGLE, size: 24, color: i === steps.length - 1 ? SEA : GOLD }, bottom: none, left: none, right: { style: BorderStyle.SINGLE, size: 8, color: "FFFFFF" } },
      shading: { fill: SOFT, type: ShadingType.CLEAR, color: "auto" },
      margins: { top: 120, bottom: 120, left: 120, right: 120 },
      children: [
        new Paragraph({ spacing: { after: 30 }, children: [new TextRun({ text: n, bold: true, size: 28, color: i === steps.length - 1 ? SEA : NAVY })] }),
        new Paragraph({ spacing: { after: 30, line: 250 }, children: [new TextRun({ text: judul, bold: true, size: 17, color: NAVY })] }),
        new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: waktu, size: 15, color: MUTED })] }),
        new Paragraph({ spacing: { after: 0, line: 250 }, children: runs(isi, { size: 15 }) }),
      ],
    })) })],
  });
}

// ---------- gantt ----------
function gantt(rows) {
  const bulan = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun"];
  const wNo = 500, wB = 780, wT = W - wNo - wB * 6;
  const head = new TableRow({ tableHeader: true, children: [
    cell("No", wNo, { fill: NAVY, color: "FFFFFF", bold: true, size: 16, align: AlignmentType.CENTER }),
    cell("Kegiatan", wT, { fill: NAVY, color: "FFFFFF", bold: true, size: 16 }),
    ...bulan.map((b) => cell(b, wB, { fill: NAVY, color: "FFFFFF", bold: true, size: 16, align: AlignmentType.CENTER })),
  ] });
  const body = rows.map(([teks, aktif], i) => new TableRow({ cantSplit: true, children: [
    cell(String(i + 1), wNo, { align: AlignmentType.CENTER }),
    cell(teks, wT),
    ...bulan.map((_, b) => cell("", wB, { fill: aktif.includes(b) ? (i >= 9 ? SEA : NAVY) : undefined })),
  ] }));
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [wNo, wT, ...bulan.map(() => wB)], rows: [head, ...body] });
}

// ================= DATA SILABUS =================
const SILABUS_A = [
  ["1. Dasar komunikasi program", "Mengapa komunikasi ikut menentukan keberhasilan kegiatan konservasi, dan apa bedanya komunikasi lembaga dengan komunikasi program",
    "Setiap peserta menulis di papan daring satu kalimat: apa yang orang luar tahu tentang lembaganya. Fasilitator menampilkan dua unggahan lembaga konservasi, peserta memilih mana yang membuat mereka langsung paham dan menjelaskan alasannya.",
    "Papan tulis daring, contoh unggahan nyata", "Peserta melihat posisi komunikasi lembaganya saat ini"],
  ["2. Analisis situasi dan kebutuhan", "Memetakan kondisi komunikasi lembaga: kanal yang dipakai, siapa yang mengurus, kendala, dan peluang",
    "Peserta mengisi lembar kondisi komunikasi lembaga, termasuk hal praktis seperti sinyal internet dan waktu staf. Di ruang diskusi kelompok, peserta dari bentang laut yang sama saling membandingkan dan mencari kendala yang sama.",
    "Lembar kerja, ruang diskusi kelompok", "Peta kondisi komunikasi lembaga"],
  ["3. Tujuan komunikasi", "Menurunkan tujuan program hibah menjadi tujuan komunikasi yang bisa dicek",
    "Fasilitator menunjukkan cara mengubah tujuan umum seperti \"meningkatkan kesadaran\" menjadi tujuan yang jelas siapa, apa, dan kapan. Peserta menulis dua sampai tiga tujuan, lalu ditukar dengan lembaga lain untuk diberi masukan.",
    "Lembar kerja, contoh tujuan", "Dua sampai tiga tujuan komunikasi"],
  ["4. Pemetaan audiens", "Mengenali pihak yang perlu dijangkau: pemerintah desa, dinas, nelayan, kelompok perempuan, pembeli, media, donor",
    "Peserta menaruh kartu nama pihak di papan daring, lalu menggesernya menurut seberapa penting dan seberapa dekat hubungannya. Lima pihak teratas dibahas: apa yang mereka butuhkan dan dari mana mereka biasa mendapat kabar.",
    "Papan tulis daring berisi kartu", "Daftar audiens utama dan kebutuhannya"],
  ["5. Pesan kunci", "Menulis pesan utama yang singkat, sesuai audiens, dan sesuai kegiatan konservasi lembaga",
    "Peserta menulis satu pesan untuk tiap audiens utama. Setiap pesan dibacakan dalam satu tarikan napas. Peserta lembaga lain menebak pesan itu ditujukan kepada siapa. Pesan yang sulit ditebak diperbaiki bersama.",
    "Lembar kerja pesan, contoh pesan", "Pesan kunci untuk tiap audiens utama"],
  ["6. Narasi program dan Story of Change", "Menyusun cerita perubahan dari kondisi awal, kegiatan, proses, hasil, sampai bukti pendukung",
    "Fasilitator membedah satu cerita perubahan dari kegiatan konservasi pesisir. Peserta mengisi Lembar Story of Change dengan kegiatan lembaganya sendiri. Dua peserta membacakan hasilnya dan yang lain memberi masukan per kotak.",
    "Lembar Story of Change (contoh di bab 6), contoh cerita", "Satu draf Story of Change per lembaga"],
  ["7. Pendekatan dan kanal", "Memilih kanal yang cocok dengan audiens dan kondisi setempat, daring maupun luring",
    "Peserta mencocokkan audiens dengan kanal: media sosial, grup WhatsApp, radio komunitas, pertemuan desa, papan informasi, media lokal. Fasilitator membahas pilihan untuk wilayah dengan sinyal terbatas.",
    "Kartu kanal, papan tulis daring", "Daftar kanal per audiens"],
  ["8. Perencanaan konten dan publikasi", "Menyusun prioritas konten, kalender komunikasi, dan rencana dokumentasi kegiatan",
    "Peserta mengisi kalender tiga bulan sederhana: kegiatan lapangan apa yang akan datang, apa yang didokumentasikan, siapa yang memotret dan menulis, dan kapan diterbitkan.",
    "Templat kalender komunikasi", "Kalender komunikasi tiga bulan"],
  ["9. Monitoring dan evaluasi komunikasi", "Menentukan ukuran keberhasilan yang sederhana dan cara mencatatnya",
    "Peserta memilih tiga ukuran yang mudah dicatat, misalnya jumlah orang yang membaca, permintaan informasi dari dinas, atau liputan media. Setiap ukuran diberi cara mencatat dan siapa yang mencatat setiap bulan.",
    "Templat catatan bulanan", "Tabel ukuran keberhasilan"],
  ["10. Menyusun strategi komunikasi", "Menyatukan hasil sesi 2 sampai 9 menjadi strategi komunikasi yang realistis",
    "Peserta memindahkan hasil sesi sebelumnya ke templat strategi. Beberapa lembaga memaparkan drafnya selama lima menit dan mendapat masukan. Sesi ditutup dengan post-test dan survei kepuasan.",
    "Templat strategi komunikasi, formulir daring", "Draf strategi komunikasi per lembaga"],
];

const SILABUS_B = [
  ["1. Dasar produksi konten", "Memilih jenis produk yang sesuai strategi: artikel, foto berseri, video pendek, infografis, siaran pers",
    "Peserta membedah empat contoh produk lembaga konservasi dan menilai mana yang paling cocok untuk audiens di strategi mereka. Setiap lembaga memilih dua produk prioritas.",
    "Contoh produk, papan tulis daring", "Dua produk prioritas per lembaga"],
  ["2. Pengumpulan informasi di lapangan", "Teknik wawancara, observasi, dan mencatat bukti untuk bahan cerita",
    "Peserta berlatih wawancara berpasangan. Satu berperan sebagai nelayan atau anggota kelompok, satu sebagai staf lembaga. Pasangan lalu menukar peran dan membandingkan pertanyaan yang membuka cerita dengan yang menutupnya.",
    "Kartu peran, panduan wawancara", "Panduan wawancara lembaga"],
  ["3. Storytelling dan menulis cerita", "Mengubah Lembar Story of Change menjadi artikel dan cerita perubahan",
    "Fasilitator menunjukkan beberapa cara membuka tulisan. Peserta menulis 20 menit berdasarkan lembar Story of Change dari pelatihan strategi, lalu dua tulisan dibahas bersama.",
    "Lembar Story of Change, contoh artikel", "Draf cerita perubahan"],
  ["4. Fotografi", "Komposisi dengan kamera ponsel, foto sebelum dan sesudah, memotret orang dengan izin, menulis keterangan foto",
    "Fasilitator memperagakan pengambilan gambar dengan ponsel. Peserta langsung memotret di sekitar tempatnya, mengunggah tiga foto, dan mendapat masukan saat itu juga.",
    "Ponsel peserta, contoh foto", "Tiga foto dengan keterangan"],
  ["5. Videografi", "Video pendek dengan ponsel: urutan gambar lebar, sedang, dekat, suara yang jernih, alur cerita 60 detik",
    "Peserta menyusun alur video 60 detik untuk satu kegiatan lapangan, lalu merekam lima potongan gambar sebagai latihan. Rekaman ditonton dan dibahas bersama.",
    "Ponsel peserta, contoh video pendek", "Alur video dan lima potongan gambar"],
  ["6. Konten visual", "Membuat infografis dan materi edukasi dari data program dengan aplikasi desain berbasis templat",
    "Fasilitator memperagakan cara memilih satu angka yang paling penting dan menyajikannya. Peserta membuat satu infografis dari data kegiatannya sendiri.",
    "Aplikasi desain gratis, contoh infografis", "Satu infografis"],
  ["7. Konten digital", "Menyesuaikan satu cerita untuk media sosial dan grup percakapan",
    "Peserta memotong satu cerita menjadi unggahan Instagram, Facebook, dan pesan WhatsApp, lengkap dengan teks singkat dan waktu unggah. Lalu dibuka pekan praktik: setiap lembaga memproduksi satu produk dari kegiatan lapangannya, didampingi lewat grup batch.",
    "Ponsel, contoh unggahan, grup batch", "Rencana unggahan dan tugas pekan praktik"],
  ["8. Hubungan media dan publikasi", "Menulis siaran pers satu halaman dan membangun hubungan dengan media lokal",
    "Peserta menulis siaran pers dari kegiatannya. Dalam bermain peran, satu peserta menawarkan cerita kepada fasilitator yang berperan sebagai jurnalis lokal.",
    "Contoh siaran pers, kartu peran", "Draf siaran pers dan daftar media lokal"],
  ["9. Etika dan standar kualitas", "Izin penggunaan foto dan kutipan, perlindungan identitas, anak dan masyarakat adat, akurasi angka, cara menampilkan masyarakat",
    "Peserta membahas kasus pilihan, misalnya foto anak tanpa izin orang tua atau angka tanpa sumber, lalu memutuskan apakah produk itu layak terbit. Hasil diskusi menjadi daftar cek lembaga.",
    "Kasus pilihan, daftar cek", "Daftar cek etika lembaga"],
  ["10. Praktik produksi dan review", "Menelaah dan memperbaiki produk sendiri sebelum terbit",
    "Setiap lembaga menampilkan produk hasil pekan praktik. Peserta saling menelaah memakai daftar cek dan tim kami memberi catatan tertulis. Sesi ditutup dengan post-test dan survei kepuasan.",
    "Daftar cek telaah, formulir daring", "Satu produk siap terbit dan catatan perbaikan"],
];

const silabusTable = (rows) => table([1550, 2000, 3138, 1500, 1450], ["Sesi", "Yang dipelajari", "Kegiatan peserta", "Alat dan media", "Hasil"], rows, { size: 16 });

// ================= ANGGARAN =================
const TARIF = { ketua: 2000000, ahli: 1500000, koord: 600000 };
const NAMA = { ketua: "Ketua tim dan manajer program", cerita: "Ahli komunikasi dan narasi", visual: "Spesialis foto, video, dan visual", mutu: "Penelaah mutu dan penyunting", koord: "Koordinator pelatihan" };
const tarifOf = (r) => (r === "ketua" ? TARIF.ketua : r === "koord" ? TARIF.koord : TARIF.ahli);
const TAHAP = [
  ["1. Koordinasi awal dan rencana kerja", [["ketua", 2], ["koord", 1]]],
  ["2. Penyusunan materi pelatihan strategi komunikasi", [["ketua", 5], ["cerita", 3], ["visual", 1], ["koord", 2]]],
  ["3. Pelaksanaan pelatihan strategi komunikasi, 3 batch", [["ketua", 9], ["cerita", 9], ["koord", 9]]],
  ["4. Telaah draf strategi peserta dan laporan pelatihan", [["ketua", 5], ["cerita", 2], ["koord", 2]]],
  ["5. Penyusunan materi pelatihan produksi konten", [["ketua", 1], ["cerita", 3], ["visual", 4], ["koord", 1]]],
  ["6. Pelaksanaan pelatihan produksi konten, 2 batch", [["ketua", 2], ["cerita", 6], ["visual", 6], ["koord", 6]]],
  ["7. Telaah produk peserta dan laporan pelatihan", [["cerita", 5], ["visual", 3], ["koord", 2]]],
  ["8. Dukungan teknis dan quality control, 2 triwulan", [["ketua", 8], ["mutu", 12]]],
];
const PENDUKUNG = [
  ["Lisensi ruang pertemuan daring, kapasitas 100 peserta", 5, "bulan", 300000],
  ["Pulsa dan internet tim", 30, "orang-bulan", 150000],
];
const rowsAnggaran = [];
const strong = [];
let D = 0;
for (const [judul, isi] of TAHAP) {
  let sub = 0;
  strong.push(rowsAnggaran.length);
  rowsAnggaran.push([judul, "", "", "", ""]);
  for (const [r, hari] of isi) {
    const t = tarifOf(r), j = t * hari; sub += j;
    rowsAnggaran.push([NAMA[r], String(hari), "hari", rp(t), rp(j)]);
  }
  D += sub;
}
strong.push(rowsAnggaran.length);
rowsAnggaran.push(["9. Biaya pendukung pelatihan daring", "", "", "", ""]);
for (const [n, v, s, t] of PENDUKUNG) { rowsAnggaran.push([n, String(v), s, rp(t), rp(v * t)]); D += v * t; }
const FEE = Math.round(D * 0.10), SUB = D + FEE, PPN = Math.round(SUB * 0.11), TOTAL = SUB + PPN;
strong.push(rowsAnggaran.length); rowsAnggaran.push(["Jumlah biaya langsung", "", "", "", rp(D)]);
rowsAnggaran.push(["Fee 10 persen", "", "", "", rp(FEE)]);
strong.push(rowsAnggaran.length); rowsAnggaran.push(["Jumlah sebelum pajak", "", "", "", rp(SUB)]);
rowsAnggaran.push(["PPN 11 persen", "", "", "", rp(PPN)]);
strong.push(rowsAnggaran.length); rowsAnggaran.push(["Total", "", "", "", rp(TOTAL)]);
console.log("biaya langsung", rp(D), "fee", rp(FEE), "ppn", rp(PPN), "total", rp(TOTAL));

// hari kerja per peran
const HARI = {};
for (const [, isi] of TAHAP) for (const [r, h] of isi) HARI[r] = (HARI[r] || 0) + h;

// ================= ISI =================
const cover = [
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({
      height: { value: 12300, rule: HeightRule.EXACT },
      children: [new TableCell({
        width: { size: W, type: WidthType.DXA },
        shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" },
        borders: { top: none, bottom: none, left: none, right: none },
        margins: { top: 500, bottom: 400, left: 560, right: 560 },
        children: [
          new Paragraph({ spacing: { after: 2300 }, children: [img("logo_white.png", 150, 30)] }),
          new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "PROPOSAL TEKNIS DAN ANGGARAN", font: FONT, bold: true, size: 20, color: GOLD, characterSpacing: 60 })] }),
          new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: "Konsultan Penguatan Kapasitas dan Dukungan Teknis Komunikasi", font: FONT, bold: true, size: 48, color: "FFFFFF" })] }),
          new Paragraph({ spacing: { after: 2200 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } }, children: [new TextRun({ text: "Program Tropical Forest and Coral Reef Conservation Act (TFCCA), untuk Yayasan Penabulu", font: FONT, size: 24, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Diajukan oleh tim konsultan Sanggabiz", font: FONT, bold: true, size: 22, color: "FFFFFF" })] }),
          new Paragraph({ children: [new TextRun({ text: "Desember 2026", font: FONT, size: 22, color: "DCE6F2" })] }),
        ],
      })],
    })],
  }),
  spacer(300),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [3212, 3213, 3213],
    rows: [new TableRow({ children: [
      ["55 lembaga", "Penerima hibah di Sunda Kecil, Laut Banda, dan Kepala Burung Papua"],
      ["2 pelatihan daring", "Strategi komunikasi 3 batch dan produksi konten 2 batch, masing-masing 10 sesi"],
      ["20 hari kerja", "Dukungan teknis dan quality control bersama Administrator, Januari sampai Juni 2027"],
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

const ringkasan = [
  h1("Ringkasan", false),
  p("Yayasan Penabulu mencari konsultan untuk memperkuat kemampuan komunikasi 55 lembaga penerima hibah TFCCA dan mendukung Konservasi Indonesia sebagai Administrator Program dalam menjaga mutu produk komunikasi. Tim konsultan Sanggabiz mengajukan diri untuk ketiga bagian pekerjaan itu selama Januari sampai Juni 2027."),
  p("Cara kerja kami bertumpu pada satu hal: setiap lembaga pulang dari pelatihan dengan hasil yang langsung bisa dipakai, bukan hanya catatan materi. Dari pelatihan strategi, lembaga membawa draf strategi komunikasi dan satu cerita perubahan. Dari pelatihan produksi konten, lembaga membawa satu produk yang sudah ditelaah dan siap terbit. Hasil itu lalu menjadi bahan dukungan quality control bersama Administrator, sehingga ketiga bagian pekerjaan saling menyambung."),
  table([3000, 6638], null, [
    ["Yang kami kerjakan", "Pelatihan strategi komunikasi (3 batch per bentang laut), pelatihan produksi konten (2 batch per zona waktu), dan dukungan teknis serta quality control 20 hari kerja"],
    ["Yang didapat lembaga", "Draf strategi komunikasi, Lembar Story of Change, kalender komunikasi, satu produk siap terbit, daftar cek etika, dan catatan perbaikan tertulis"],
    ["Yang didapat Administrator", "Panduan dan daftar cek mutu, matriks hasil telaah per triwulan, produk yang sudah ditelaah, laporan dan timesheet triwulanan"],
    ["Yang didapat Penabulu", "Laporan setiap pelatihan dengan hasil pre-test dan post-test, rekomendasi tindak lanjut, dan pemakaian hari kerja yang tercatat"],
    ["Nilai penawaran", `Rp ${rp(TOTAL)} termasuk fee dan PPN. Rincian di bab 8`],
  ]),
];

const bab1 = [
  h1("1. Pemahaman Kami atas Kebutuhan"),
  p("TFCCA mendukung konservasi terumbu karang, padang lamun, dan mangrove sambil menaikkan kesejahteraan masyarakat pesisir. Pekerjaan lapangannya dijalankan 55 lembaga penerima hibah di tiga bentang laut. Merekalah yang paling dekat dengan perubahan di lapangan, dan mereka pula yang paling sering kesulitan menceritakannya."),
  p("TOR menyebut tantangan yang dihadapi lembaga: merancang strategi komunikasi, memetakan audiens, merumuskan pesan kunci, memilih kanal, memproduksi konten, dan mendokumentasikan praktik baik secara teratur. Kami membaca tantangan ini sebagai dua kebutuhan yang berbeda."),
  table([3000, 6638], ["Kebutuhan", "Jawaban kami"], [
    ["Lembaga perlu tahu apa yang mau disampaikan, kepada siapa, dan lewat apa", "Pelatihan strategi komunikasi yang berakhir dengan draf strategi milik lembaga sendiri, ditelaah tertulis oleh tim kami"],
    ["Lembaga perlu bisa membuat cerita, foto, video, dan materi yang layak terbit", "Pelatihan produksi konten dengan pekan praktik di lapangan, sehingga yang dibahas di kelas adalah produk nyata dari kegiatan lembaga"],
    ["Administrator perlu produk dari 55 lembaga yang akurat, etis, dan sejalan dengan pesan program", "Daftar cek mutu yang sama dipakai di pelatihan dan di telaah, sehingga lembaga sudah mengenal ukurannya sebelum produknya ditelaah"],
  ], { boldFirst: false }),
  spacer(),
  h2("1.1 Hal yang kami perhatikan"),
  bullet("**Kondisi sinyal berbeda-beda.** Peserta di Papua dan pulau-pulau di Maluku serta Nusa Tenggara bisa mengalami putus sambung. Setiap sesi direkam dan bahannya dibagikan lewat grup batch, dan kanal luring seperti pertemuan desa dan radio komunitas ikut dibahas di sesi kanal."),
  bullet("**Tiga zona waktu.** Pelatihan strategi dibagi per bentang laut dan pelatihan produksi konten per zona waktu, sesuai TOR. Jam sesi mengikuti waktu setempat mayoritas peserta."),
  bullet("**Masyarakat sebagai pelaku cerita.** Produk komunikasi konservasi sering menampilkan masyarakat sebagai penerima bantuan. Kami melatih lembaga menampilkan warga sebagai pelaku, dengan izin dan perlindungan identitas bila diperlukan."),
  bullet("**Keputusan akhir di Administrator.** Kami memberi telaah dan rekomendasi. Persetujuan dan penerbitan produk tetap menjadi kewenangan Administrator, sesuai TOR."),
  spacer(80),
  callout("Asumsi jumlah batch", [
    "Bagian lingkup dan luaran TOR menyebut pelatihan strategi komunikasi dalam tiga batch per bentang laut, sedangkan tabel alokasi waktu menyebut dua batch. Proposal ini memakai tiga batch. Bila Penabulu memutuskan dua batch, kami menyesuaikan jadwal dan mengurangi biaya pelaksanaan satu batch di bab 8.",
  ]),
];

const bab2 = [
  h1("2. Alur Kerja"),
  p("Pekerjaan berjalan enam bulan dalam lima tahap. Hasil setiap tahap menjadi bahan tahap berikutnya. Draf strategi dari pelatihan pertama menjadi dasar pelatihan kedua, dan produk dari pelatihan kedua menjadi bahan telaah mutu bersama Administrator."),
  alur([
    ["1", "Koordinasi awal", "Januari", "Rencana kerja, pembagian batch, standar komunikasi TFCCA yang sudah ada"],
    ["2", "Pelatihan strategi", "Januari sampai Februari", "3 batch, 10 sesi. Telaah tertulis draf strategi"],
    ["3", "Pelatihan konten", "April sampai Mei", "2 batch, 10 sesi, dengan pekan praktik lapangan"],
    ["4", "Laporan pelatihan", "Februari sampai Juni", "Hasil pre-test dan post-test, rekomendasi"],
    ["5", "Dukungan mutu", "Januari sampai Juni", "10 hari kerja tiap triwulan bersama Administrator"],
  ]),
  caption("Gambar 1. Alur kerja konsultan, Januari sampai Juni 2027"),
  h2("2.1 Cara kami melatih"),
  p("Kedua pelatihan berlangsung daring. Setiap sesi dibuka dengan contoh nyata dari kegiatan konservasi pesisir, lalu sebagian besar waktunya dipakai peserta untuk mengerjakan bahan dari lembaganya sendiri. Fasilitator memberi masukan langsung di sesi dan masukan tertulis setelah pelatihan."),
  table([3000, 6638], null, [
    ["Belajar dari kegiatan sendiri", "Bahan latihan adalah kegiatan konservasi lembaga peserta, bukan kasus rekaan. Hasil setiap sesi menjadi bagian dari strategi atau produk lembaga"],
    ["Diskusi per bentang laut", "Diskusi dilakukan di ruang kelompok berisi lembaga dengan kondisi yang mirip, supaya peserta saling belajar"],
    ["Rekaman dan bahan bisa diulang", "Setiap sesi direkam. Bahan ajar, contoh, dan lembar kerja dibagikan di grup batch untuk peserta yang terputus sinyal"],
    ["Pre-test dan post-test", "Kuis singkat di awal hari pertama dan di akhir hari ketiga untuk melihat perubahan pemahaman"],
    ["Masukan tertulis", "Draf strategi dan produk peserta mendapat catatan tertulis dari tim, paling lambat dua minggu setelah batch selesai"],
  ]),
];

const bab3 = [
  h1("3. Pelatihan Strategi Komunikasi Program"),
  p("Pelatihan ini membantu setiap lembaga menyusun strategi komunikasi yang terarah dan bisa dijalankan dengan sumber daya yang ada. Pelatihan berlangsung daring, tiga hari per batch, dengan 10 sesi."),
  table([2600, 7038], null, [
    ["Peserta", "Pimpinan, manajer, koordinator, atau staf yang mengurus program, komunikasi, publikasi, dan dokumentasi. Sekitar 18 lembaga per batch bila 55 lembaga dibagi rata. Pembagian akhir disepakati dengan Penabulu saat koordinasi awal"],
    ["Batch", "Batch 1 Sunda Kecil, batch 2 Laut Banda, batch 3 Kepala Burung Papua"],
    ["Waktu", "Januari sampai Februari 2027, tanggal disepakati saat koordinasi awal"],
    ["Hasil akhir", "Draf strategi komunikasi per lembaga, ditelaah tertulis oleh tim kami"],
  ]),
  h2("3.1 Susunan hari"),
  table([1800, 2600, 5238], ["Hari", "Sesi", "Yang terjadi"], [
    ["Hari 1, sekitar 3,5 jam", "Pre-test, sesi 1 sampai 3", "Peserta melihat kondisi komunikasi lembaganya dan menulis tujuan komunikasi"],
    ["Hari 2, sekitar 4 jam", "Sesi 4 sampai 7", "Peserta memetakan audiens, menulis pesan kunci, menyusun Story of Change, dan memilih kanal"],
    ["Hari 3, sekitar 3,5 jam", "Sesi 8 sampai 10, post-test", "Peserta menyusun kalender, ukuran keberhasilan, dan draf strategi, lalu memaparkannya"],
  ]),
  note("Setiap hari ada rehat 15 menit. Jam dimulai sekitar 09.00 waktu setempat mayoritas peserta batch."),
  h2("3.2 Rincian sesi"),
  silabusTable(SILABUS_A),
];

const bab4 = [
  h1("4. Pelatihan Teknis Produksi Konten Komunikasi"),
  p("Pelatihan ini melatih lembaga membuat produk komunikasi yang mendokumentasikan dan menyebarkan praktik baik kegiatan konservasi. Pelatihan berlangsung daring dalam dua batch menurut zona waktu, dengan 10 sesi per batch."),
  table([2600, 7038], null, [
    ["Peserta", "Staf lembaga yang memproduksi konten, sebaiknya orang yang sama dengan peserta pelatihan strategi atau rekan yang ditunjuk"],
    ["Batch", "Batch WITA dan batch WIT. Pembagian lembaga per batch disepakati dengan Penabulu saat koordinasi awal"],
    ["Waktu", "April sampai Mei 2027"],
    ["Hasil akhir", "Satu produk komunikasi siap terbit per lembaga, dengan catatan perbaikan tertulis"],
  ]),
  h2("4.1 Susunan hari dan pekan praktik"),
  p("Hari pertama dan kedua berurutan. Setelah itu ada satu pekan praktik, ketika setiap lembaga memproduksi satu produk dari kegiatan lapangannya sendiri. Hari ketiga dipakai untuk menelaah produk itu. Dengan susunan ini, yang dibahas di hari terakhir adalah karya nyata peserta."),
  table([1800, 2600, 5238], ["Waktu", "Sesi", "Yang terjadi"], [
    ["Hari 1, sekitar 3,5 jam", "Pre-test, sesi 1 sampai 3", "Peserta memilih produk prioritas, berlatih wawancara, dan menulis cerita"],
    ["Hari 2, sekitar 4 jam", "Sesi 4 sampai 7", "Peserta berlatih foto, video, infografis, dan unggahan media sosial"],
    ["Pekan praktik", "Tugas lapangan", "Setiap lembaga memproduksi satu produk. Tim mendampingi lewat grup batch"],
    ["Hari 3, sekitar 3,5 jam", "Sesi 8 sampai 10, post-test", "Peserta menulis siaran pers, membahas etika, lalu menelaah produknya bersama"],
  ]),
  h2("4.2 Rincian sesi"),
  silabusTable(SILABUS_B),
];

const bab5 = [
  h1("5. Dukungan Teknis dan Quality Control bersama Administrator"),
  p("Dukungan ini membantu Konservasi Indonesia sebagai Administrator Program TFCCA menjaga mutu produk komunikasi dari para penerima hibah dan menyusun narasi program. Alokasinya 10 hari kerja setiap triwulan, total 20 hari kerja, dan tidak harus berturut-turut."),
  h2("5.1 Cara kerja setiap triwulan"),
  table([600, 2600, 6438], ["", "Langkah", "Yang dilakukan"], [
    ["1", "Rencana kerja", "Di awal triwulan, kami menyepakati dengan Penabulu dan Administrator prioritas pekerjaan, target keluaran, dan rencana pemakaian 10 hari kerja"],
    ["2", "Panduan dan daftar cek mutu", "Di triwulan pertama, kami menyusun atau menyempurnakan panduan dan daftar cek mutu bersama Administrator, berangkat dari standar yang sudah dimiliki program. Daftar cek ini sama dengan yang dipakai di pelatihan"],
    ["3", "Telaah produk", "Produk dari penerima hibah masuk lewat mekanisme Administrator. Kami menelaah akurasi informasi, kekuatan narasi, bukti pendukung, kesesuaian pesan, etika, dan struktur penyajian. Usulan kami: produk standar dikembalikan dengan catatan paling lama tiga hari kerja, lalu ditetapkan bersama Administrator di rencana kerja triwulan"],
    ["4", "Narasi dan materi program", "Bersama Administrator, kami membantu menyusun narasi, pesan kunci, dan materi komunikasi yang menampilkan capaian dan pembelajaran dari tiga bentang laut"],
    ["5", "Saran diseminasi", "Kami memberi masukan soal format, audiens, dan kanal untuk menyebarkan capaian program"],
    ["6", "Laporan dan timesheet", "Di akhir triwulan, kami menyerahkan matriks hasil telaah, laporan pekerjaan dengan temuan dan rekomendasi, serta timesheet yang dikonfirmasi"],
  ], { boldFirst: false }),
  spacer(),
  h2("5.2 Rencana pemakaian hari kerja"),
  p("Pembagian ini adalah usulan awal. Angka sebenarnya mengikuti rencana kerja yang disepakati setiap triwulan."),
  table([4638, 2500, 2500], ["Kegiatan", "Januari sampai Maret", "April sampai Juni"], [
    ["Rencana kerja dan koordinasi", "1 hari", "1 hari"],
    ["Panduan dan daftar cek mutu", "3 hari", "Penyempurnaan bila perlu"],
    ["Telaah produk penerima hibah", "4 hari", "5 hari"],
    ["Narasi, pesan kunci, materi, dan saran diseminasi", "1 hari", "2 hari"],
    ["Evaluasi dan rekomendasi", "Masuk laporan", "1 hari"],
    ["Laporan triwulan dan timesheet", "1 hari", "1 hari"],
    ["Jumlah", "10 hari", "10 hari"],
  ], { align: [AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.CENTER], strongRows: [6] }),
  spacer(),
  h2("5.3 Contoh matriks hasil telaah"),
  p("Setiap produk yang ditelaah dicatat dalam satu baris, supaya Administrator bisa melihat status semua produk sekaligus. Isi di bawah adalah contoh rekaan."),
  table([1500, 1500, 3138, 2100, 1400], ["Produk", "Lembaga", "Catatan utama", "Saran perbaikan", "Status"], [
    ["Artikel cerita perubahan", "Lembaga A (contoh)", "Cerita kuat, tetapi angka luas tanam tanpa sumber", "Cantumkan sumber data pemantauan", "Perlu perbaikan"],
    ["Foto berseri media sosial", "Lembaga B (contoh)", "Satu foto menampilkan anak tanpa keterangan izin", "Ganti foto atau lampirkan izin orang tua", "Perlu perbaikan"],
    ["Siaran pers", "Lembaga C (contoh)", "Pesan sejalan dan kutipan sudah dikonfirmasi", "Tidak ada", "Siap diteruskan ke Administrator"],
  ], { size: 16 }),
];

const bab6 = [
  h1("6. Contoh Alat Kerja: Lembar Story of Change"),
  p("Lembar ini adalah alat yang paling sering dipakai sepanjang penugasan. Peserta mengisinya di pelatihan strategi, memakainya untuk menulis cerita di pelatihan produksi konten, dan daftar cek di bagian bawahnya menjadi dasar telaah mutu bersama Administrator. Isian di bawah adalah contoh rekaan."),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 80 }, children: [img("lembar-story-of-change.png", 640, 453)] }),
  caption("Gambar 2. Lembar Story of Change, contoh isian dengan data rekaan"),
  table([2200, 7438], null, [
    ["Apa ini", "Satu halaman untuk menyusun satu cerita perubahan dalam lima kotak: kondisi awal, yang dilakukan, prosesnya, hasil dan perubahan, dan bukti pendukung. Dilengkapi pesan kunci, audiens, kanal, dan daftar cek sebelum terbit"],
    ["Dipakai di", "Pelatihan strategi sesi 6, pelatihan produksi konten sesi 3 dan 10, serta telaah mutu bersama Administrator"],
    ["Alat kerja lain", "Lembar kondisi komunikasi, templat strategi komunikasi, templat kalender komunikasi, panduan wawancara, daftar cek etika, dan pre-test serta post-test. Semua alat ini dibagikan kepada peserta dalam bentuk yang bisa diisi di ponsel atau dicetak"],
  ]),
];

const bab7 = [
  h1("7. Jadwal, Tim, dan Komitmen"),
  h2("7.1 Jadwal Januari sampai Juni 2027"),
  gantt([
    ["Koordinasi awal dan rencana kerja", [0]],
    ["Persiapan materi pelatihan strategi komunikasi", [0]],
    ["Pelatihan strategi komunikasi, 3 batch", [0, 1]],
    ["Telaah draf strategi, evaluasi, dan laporan pelatihan", [1, 2]],
    ["Persiapan materi pelatihan produksi konten", [2, 3]],
    ["Pelatihan produksi konten, 2 batch, dengan pekan praktik", [3, 4]],
    ["Telaah produk, evaluasi, dan laporan pelatihan", [4, 5]],
    ["Dukungan teknis komunikasi bersama Administrator", [0, 1, 2, 3, 4, 5]],
    ["Quality control produk komunikasi", [0, 1, 2, 3, 4, 5]],
    ["Laporan dukungan teknis triwulanan", [2, 5]],
  ]),
  note("Persiapan materi pelatihan produksi konten kami mulai di Maret supaya bisa memakai draf strategi dan cerita yang dihasilkan lembaga di pelatihan pertama."),
  h2("7.2 Tim konsultan"),
  p("Pekerjaan ini kami jalankan sebagai tim, dengan satu ketua tim sebagai penanggung jawab kontrak dan penghubung utama dengan Penabulu dan Administrator. Pembagian peran memastikan setiap bagian pekerjaan dipegang orang yang menguasainya."),
  table([2400, 1900, 3838, 1500], ["Peran", "Nama", "Tugas utama", "Hari kerja"], [
    [NAMA.ketua, "Muhammad Muchson Attoyib", "Penanggung jawab kontrak dan penghubung utama dengan Penabulu dan Administrator. Memimpin desain pelatihan, memandu sesi tujuan komunikasi serta monitoring dan evaluasi, mengelola pre-test, post-test, laporan, dan rencana kerja quality control", `${HARI.ketua} hari`],
    [NAMA.cerita, "Praktisi komunikasi dari jaringan pakar Sanggabiz", "Memandu sesi audiens, pesan kunci, narasi, Story of Change, kanal, penulisan, dan hubungan media, menelaah draf strategi dan tulisan peserta", `${HARI.cerita} hari`],
    [NAMA.visual, "Praktisi foto, video, dan desain dari jaringan pakar Sanggabiz", "Memandu sesi foto, video, konten visual, dan konten digital, menelaah produk visual", `${HARI.visual} hari`],
    [NAMA.mutu, "Penyunting dari jaringan pakar Sanggabiz", "Menelaah dan menyunting produk komunikasi penerima hibah, mengisi matriks telaah", `${HARI.mutu} hari`],
    [NAMA.koord, "Lu'lu' Al Adhliyani", "Mengatur jadwal batch, ruang daring, rekaman, grup batch, pre-test dan post-test, serta bahan laporan", `${HARI.koord} hari`],
  ], { size: 16 }),
  note("Ahmad Nauval Firaki, Vice President Business Development Sanggabiz, menjadi penanggung jawab kerja sama di tingkat lembaga. Perannya tidak dibebankan ke anggaran. Praktisi komunikasi, visual, dan penyunting kami pilih dari jaringan lebih dari 500 pakar dan trainer Sanggabiz dengan syarat pengalaman minimal lima tahun di bidangnya. Nama dan CV mereka kami sampaikan kepada Penabulu sebelum kontrak ditandatangani. Profil anggota tim inti dilampirkan terpisah."),
  h2("7.3 Komitmen nilai"),
  p("Kami sejalan dengan nilai dan kode etik Yayasan Penabulu. Dalam penugasan ini kami berkomitmen:"),
  bullet("mencegah pelecehan seksual, eksploitasi, penyalahgunaan, dan pelanggaran keuangan, serta bersedia menjalani pemeriksaan latar belakang,"),
  bullet("meminta izin sebelum memakai foto, suara, dan kutipan warga, dan melindungi identitas anak serta warga yang berisiko,"),
  bullet("menampilkan masyarakat dengan hormat dan sebagai pelaku perubahan,"),
  bullet("menjaga data peserta dan dokumen program hanya untuk keperluan penugasan,"),
  bullet("menjaga keberagaman dan kesetaraan gender dalam tim dan dalam contoh yang kami pakai di pelatihan. Sanggabiz sendiri melibatkan perempuan dan penyandang disabilitas dalam layanannya."),
];

const bab8 = [
  h1("8. Rincian Anggaran"),
  p("Anggaran disusun mengikuti tahap kerja. Setiap baris menunjukkan peran, jumlah hari kerja, dan tarif harian. Karena seluruh pelatihan berlangsung daring, tidak ada biaya perjalanan, penginapan, sewa ruang, atau konsumsi."),
  table([4388, 950, 1200, 1500, 1600], ["Komponen", "Volume", "Satuan", "Harga satuan (Rp)", "Jumlah (Rp)"], rowsAnggaran, {
    size: 16, strongRows: strong, boldFirst: false,
    align: [AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.RIGHT, AlignmentType.RIGHT],
  }),
  spacer(),
  table([3000, 6638], null, [
    ["Nilai penawaran", `Rp ${rp(TOTAL)}, sudah termasuk fee 10 persen dan PPN 11 persen`],
    ["Pajak penghasilan", "Harga sudah memperhitungkan PPh Pasal 23 sebesar 2 persen yang dipotong Penabulu saat pembayaran"],
    ["Hari kerja", `Pelatihan dan persiapannya ${TAHAP.slice(0, 7).reduce((a, [, isi]) => a + isi.reduce((b, [, h]) => b + h, 0), 0)} hari orang. Dukungan teknis dan quality control 20 hari kerja, dihitung terpisah sesuai TOR`],
    ["Sudah termasuk", "Materi dan bahan ajar, lembar kerja dan templat, pre-test dan post-test, rekaman sesi, telaah tertulis, laporan pelatihan, laporan triwulanan, dan timesheet"],
    ["Disediakan Penabulu", "Undangan resmi dan daftar kontak peserta, dokumen dan standar komunikasi program dari Administrator, bantuan kuota internet bagi peserta bila tersedia"],
    ["Usulan termin pembayaran", "30 persen setelah rencana kerja disetujui, 40 persen setelah laporan pelatihan strategi komunikasi, 30 persen setelah laporan akhir. Dapat disesuaikan dengan ketentuan Penabulu"],
    ["Bila dua batch", "Bila pelatihan strategi komunikasi cukup dua batch, biaya pelaksanaan satu batch dikurangi dari tahap 3"],
  ]),
];

const bab9 = [
  h1("9. Pengalaman dan Portofolio"),
  p("Sanggabiz menyediakan layanan pelatihan dan pengelolaan kelas, serta layanan harian di bidang pemasaran, konten media sosial, layanan pelanggan, keuangan, dan sumber daya manusia. Pekerjaan berikut paling dekat dengan penugasan ini."),
  table([3000, 6638], ["Pekerjaan", "Yang relevan untuk penugasan ini"], [
    ["TechPath Bojonegoro dan Futuremakers Youth Employment Programme, bersama Plan Indonesia", "Pelatihan produksi konten kreatif, branding, dan storytelling. Penyusunan modul dan produksi 16 video pembelajaran"],
    ["Kartu Prakerja, 2023 dan 2024", "Pelatihan daring untuk sekitar 4.000 peserta, termasuk pengaturan kelas dan evaluasi"],
    ["Pengelolaan kelas LingoTalk, Juli 2023 sampai sekarang", "Lebih dari 350 kelas dan 1.000 peserta dari 28 lebih lembaga pemerintah dan nonpemerintah: pendaftaran, pengingat, administrasi, dan dokumen pascakelas"],
    ["Pelatihan pemasaran digital, OJK Yogyakarta", "Simulasi strategi komunikasi digital dan daftar cek konten yang patuh aturan, mirip dengan telaah mutu produk komunikasi"],
    ["Pelatihan komunikasi media sosial, Indosat Ooredoo Hutchison, Juli 2024", "Merancang tanggapan dan konten yang menarik di media sosial, 30 peserta"],
    ["Pelatihan akuntansi untuk yayasan, 2023", "Pengalaman melatih organisasi nirlaba"],
    ["Pengalaman ketua tim", "Muhammad Muchson Attoyib mengelola proyek pendidikan bersama Tanoto Foundation, Kampus Merdeka, Prakerja, UN Women, UNHCR, dan Bappenas (Alterra Academy, 2022 sampai 2024), memimpin AI Talent Factory Komdigi untuk 150 peserta (2025 sampai 2026), dan menelaah mutu konten kurikulum di Digital Skola"],
    ["Pengalaman koordinator pelatihan", "Lu'lu' Al Adhliyani mengoordinasikan acara 3.000 lebih peserta di PIAT UGM, memfasilitasi 251 mahasiswa dari 61 universitas di program MBKM, dan mengelola program pelatihan bersama Skill Academy dan Dompet Dhuafa"],
  ]),
  note("Sumber: Company Profile dan Training Portfolio Sanggabiz 2026. Portofolio lengkap dan CV dilampirkan terpisah."),
  h2("Kontak"),
  p("Muhammad Muchson Attoyib, Ketua Tim Konsultan Sanggabiz"),
  p("partnership@sanggabiz.com  |  WhatsApp 0877-7413-4288  |  www.sanggabiz.com", { run: { color: MUTED } }),
];

const footer = new Footer({
  children: [new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } },
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [
      new TextRun({ text: "Sanggabiz  |  Konsultan Komunikasi TFCCA  |  Yayasan Penabulu", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});

const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const doc = new Document({
  creator: "Sanggabiz", title: JUDUL + " - Yayasan Penabulu",
  styles: {
    default: { document: { run: { font: FONT, size: 19, color: INK } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true, color: NAVY },
        paragraph: { spacing: { before: 0, after: 200 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: GOLD, space: 6 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 22, bold: true, color: NAVY },
        paragraph: { spacing: { before: 260, after: 110 }, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 260 } } } }] }] },
  sections: [
    { properties: { page: { ...page, margin: { top: 700, bottom: 700, left: 1134, right: 1134 } } }, children: cover },
    { properties: { page }, footers: { default: footer }, children: [...ringkasan, ...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6, ...bab7, ...bab8, ...bab9] },
  ],
});

const outDir = path.join(__dirname, "..", "proposal");
fs.mkdirSync(outDir, { recursive: true });
const out = path.join(outDir, "v2 Proposal Konsultan Komunikasi TFCCA - Sanggabiz untuk Penabulu.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("ditulis:", out); });
