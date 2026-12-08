// Membuat dokumen konsep v11 Modernpreneur: ringkas, tanpa angka uang, dikerjakan dan diputuskan bersama, data peserta milik bersama, hal lain dibahas setelah ide besar disepakati. Arsip konsep: build_konsep_v9.js, build_konsep_v10.js. Proposal lengkap dengan angka: build_proposal.js (v8)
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
// KONSEP v9. Versi ringkas tanpa angka uang. Ide sama dengan v7: satu kelas online di awal
// sebagai patokan dan pintu pendaftaran, titik keputusan, lalu tatap muka.
// =====================================================================
const V = require("./visual");
const none = (c) => ({ style: BorderStyle.NONE, size: 0, color: c });
const tanya = (judul, inti) => [h3(judul), p(inti, { after: 60, run: { bold: true, size: 18 } })];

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
          new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "KONSEP KERJA SAMA", font: FONT, bold: true, size: 20, color: GOLD, characterSpacing: 60 })] }),
          new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: "Perjalanan Pelatihan Offline Modernpreneur", font: FONT, bold: true, size: 52, color: "FFFFFF" })] }),
          new Paragraph({ spacing: { after: 2000 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } }, children: [new TextRun({ text: "Membawa program Modernpreneur ke kelas tatap muka di Jakarta, melangkah bersama Sanggabiz setahap demi setahap", font: FONT, size: 24, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Disiapkan untuk Mas Putra, Founder Modernpreneur", font: FONT, size: 22, color: "DCE6F2" })] }),
          new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Diajukan oleh Sanggabiz", font: FONT, bold: true, size: 22, color: "FFFFFF" })] }),
          new Paragraph({ children: [new TextRun({ text: "Versi 11 (konsep), 8 Desember 2026", font: FONT, size: 22, color: "DCE6F2" })] }),
        ],
      })],
    })],
  }),
  spacer(300),
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [3212, 3213, 3213],
    rows: [new TableRow({ children: [
      ["Langkah awal", "Satu kelas online bersama, sebagai patokan dan pintu pendaftaran"],
      ["Titik keputusan", "Melangkah lanjut, mengubah cara, atau berhenti dulu, berdasar angka nyata"],
      ["Tujuan", "Workshop dan coaching tatap muka Modernpreneur di Jakarta"],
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

// ---------- visual ----------
const PATOKAN = [
  "Jumlah peserta dan asal kotanya",
  "Peserta yang datang lewat jaringan Sanggabiz",
  "Harga yang dirasa pas oleh peserta",
  "Cara promosi yang paling berhasil",
  "Kehadiran dan kepuasan peserta",
  "Peminat kelas tatap muka di Jakarta",
];
const visSpecs = {
  "k0-audiens": V.keadaanLapangan([
    ["Lebih dari 6 tahun", "program online Modernpreneur berjalan", "Pelanggan mayoritas profesional Muslim"],
    ["68.170", "followers @masputra.ip", "95,75 persen tinggal di Indonesia"],
    ["74 persen", "followers berusia 25 - 44 tahun", "Usia karyawan dan profesional"],
    ["11.073", "followers di Jabodetabek", "Kelompok terbesar, dasar kelas di Jakarta"],
  ]),
  "k1-alur": V.alurSatuKelas({
    pita1: "LANGKAH AWAL  Satu kelas online bersama: patokan dan pintu pendaftaran kelas tatap muka",
    pita2: "TUJUAN  Pelatihan tatap muka Modernpreneur di Jakarta",
    k1: { judul: "Langkah 1", sub: "Kelas online bersama", tgl: "Januari 2027, satu malam", isi: "Dijalankan bersama Sanggabiz. Di akhir kelas, peserta diajak mendaftar kelas tatap muka di Jakarta", uang: "Mas Putra mengajar, Sanggabiz menyiapkan dan menjalankan" },
    patokanJudul: "Yang kita pelajari dari kelas online",
    patokan: PATOKAN,
    gB: { tgl: "Awal Februari", ukur: "Peminat kelas tatap muka di Jakarta", label: ["Lanjut", "Ubah cara", "Berhenti dulu"], r: ["mencapai batas", "mendekati batas", "jauh di bawah batas"] },
    catatanKanan: "Bila belum waktunya ke tatap muka, kelas online bisa diulang dengan tema atau cara lain, lalu kita lihat lagi bersama",
    w: { judul: "Langkah 2", sub: "Workshop tatap muka", tgl: "Setelah Idul Fitri, April 2027", isi: "Kelas sehari di Jakarta. Peserta pulang membawa penawaran jasa yang sudah diuji", uang: "Ukuran kelas mengikuti angka dari langkah 1" },
    gC: { tgl: "Sebelum coaching", ukur: "Peminat program coaching", label: ["Lanjut", "Ubah cara", "Berhenti dulu"], r: ["mencapai batas", "mendekati batas", "jauh di bawah batas"] },
    c: { judul: "Langkah 3", sub: "Coaching kelompok", tgl: "Mei - Juni 2027", isi: "Kelompok terbatas, beberapa pertemuan dan pendampingan grup", uang: "Lanjutan bagi peserta yang ingin didampingi" },
    aturanJudul: "Prinsip kerja sama",
    aturan: "Dikerjakan bersama, diputuskan bersama, dari angka nyata. Data peserta milik bersama. Hal lain kita bahas setelah ide besar ini disepakati, dan masukan sangat terbuka.",
    sumber: "Batas di setiap titik keputusan kita sepakati bersama sebelum kelas online dibuka",
  }),
};
function visImg(vis, name) {
  const v = vis[name], w = 640, h = Math.round(640 * v.h / v.w);
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new ImageRun({
    type: "svg", data: fs.readFileSync(v.svg), transformation: { width: w, height: h },
    fallback: { type: "png", data: fs.readFileSync(v.png) },
  })] });
}

function buatIsi(vis) {
  return [
    // ---------- Pembuka ----------
    h1("Pembuka", false),
    // Paragraf pembuka mengikuti suntingan tim pada v6, disesuaikan ke satu kelas online dan tanpa angka
    p("Konsep ini adalah perjalanan membawa program Modernpreneur ke pelatihan tatap muka di Jakarta. Program online Modernpreneur sudah berjalan lebih dari enam tahun. Karena itu perjalanan kami usulkan diawali uji kecocokan lewat satu kelas online, sebelum tempat disewa. Uji ini menjawab tiga hal: apakah cara kerja bersama Sanggabiz cocok untuk audiens Modernpreneur, apakah programnya menarik audiens Sanggabiz dan Modernpreneur, dan berapa peminat di Jabodetabek yang siap ikut kelas tatap muka."),
    p("Dokumen ini sengaja ringkas dan belum membahas biaya. Kami ingin menyepakati ide besar dan cara melangkahnya lebih dulu, karena perjalanan ini dikerjakan bersama dan diputuskan bersama. Hal-hal lain kami kumpulkan di Bab 6 untuk dibahas setelah itu."),
    visImg(vis, "k0-audiens"),
    caption("Sumber: data Instagram @masputra.ip, 27 November 2026, dan catatan rapat 27 November 2026"),

    // ---------- Gambaran perjalanan ----------
    h1("1. Gambaran Perjalanan"),
    p("Perjalanan terdiri dari tiga langkah. Di antara langkah ada titik keputusan, tempat kita berhenti sejenak, melihat angka, lalu memutuskan bersama: melangkah lanjut, mengubah cara, atau berhenti dulu."),
    visImg(vis, "k1-alur"),
    table([1900, 3900, 3838], ["Langkah", "Yang terjadi", "Tujuannya"], [
      ["1. Kelas online bersama", "Satu kelas online, satu malam. Mas Putra mengajar, Sanggabiz menyiapkan pendaftaran dan jalannya kelas. Di akhir kelas peserta diajak mendaftar kelas tatap muka", "Belajar dari angka nyata dan membuka pendaftaran kelas tatap muka"],
      ["2. Workshop tatap muka", "Kelas sehari di Jakarta setelah Idul Fitri. Peserta mempraktikkan penawaran jasanya langsung di depan orang lain", "Menghadirkan pengalaman tatap muka Modernpreneur untuk pertama kali"],
      ["3. Coaching kelompok", "Beberapa pertemuan untuk kelompok terbatas, ditambah pendampingan grup", "Mendampingi peserta sampai mendapat klien atau pembeli pertama"],
    ], { firstBold: true }),

    // ---------- Langkah awal ----------
    h1("2. Langkah Awal: Satu Kelas Online Bersama"),
    p("Kelas online di langkah awal bukan menguji apakah orang mau belajar dari Mas Putra. Hal itu sudah terbukti. Yang ingin kita lihat adalah kerja sama yang baru ini."),
    ...numList([
      "Apakah program yang dijalankan bersama Sanggabiz, dari promosi sampai pelaksanaan, tetap terasa cocok bagi audiens Modernpreneur.",
      "Apakah program ini juga menarik audiens Sanggabiz: jaringan mitra, alumni pelatihan, dan klien korporat.",
      "Berapa peminat di Jabodetabek yang siap ikut kelas tatap muka.",
      "Apakah pembagian kerja kedua tim berjalan lancar sebelum dipakai untuk acara yang lebih besar.",
    ]),
    h2("2.1 Kelas online sebagai patokan"),
    p("Angka dari kelas online kita catat bersama dan kita pakai untuk merencanakan kelas tatap muka. Dengan begitu rencana berikutnya memakai angka audiens sendiri, bukan perkiraan.", { after: 80 }),
    table([3000, 6638], ["Yang dicatat", "Dipakai untuk"], [
      ["Jumlah peserta dan asal kotanya", "Memilih kota dan ukuran kelas tatap muka"],
      ["Peserta yang datang lewat jaringan Sanggabiz", "Melihat peran promosi Sanggabiz dan membagi kerja pemasaran"],
      ["Harga yang dirasa pas oleh peserta", "Menentukan harga kelas tatap muka dan coaching"],
      ["Cara promosi yang paling berhasil", "Memilih cara promosi kelas tatap muka"],
      ["Kehadiran dan kepuasan peserta", "Menilai kecocokan materi dan cara mengajar"],
      ["Peminat kelas tatap muka di Jakarta", "Memutuskan kapan dan sebesar apa kelas tatap muka dibuka"],
    ], { firstBold: true }),
    h2("2.2 Kelas online sebagai pintu pendaftaran"),
    p("Di akhir kelas online, peserta yang tinggal di Jabodetabek diajak mengamankan kursi kelas tatap muka lebih awal dengan tanda jadi. Bila kelas tatap muka belum jadi diadakan, tanda jadi dikembalikan penuh. Jumlah tanda jadi inilah yang paling jujur menunjukkan apakah kelas tatap muka akan terisi."),

    // ---------- Titik keputusan ----------
    h1("3. Titik Keputusan"),
    p("Titik keputusan membuat setiap langkah aman untuk kedua pihak. Kita tidak menyewa tempat atau membuka kelas berikutnya sebelum angkanya menunjukkan bahwa langkah itu layak. Batas untuk setiap titik kita sepakati bersama sebelum kelas online dibuka, dan kami susun dari titik impas setiap kelas."),
    table([2000, 2600, 1680, 1680, 1678], ["Kapan", "Yang dilihat", "Melangkah lanjut", "Mengubah cara", "Berhenti dulu"], [
      ["Awal Februari 2027, setelah kelas online", "Peminat kelas tatap muka di Jakarta yang sudah membayar tanda jadi", "Mencapai batas yang disepakati", "Mendekati batas: kelas dibuat lebih ringkas atau digeser", "Jauh di bawah batas: kelas online diulang dengan cara lain"],
      ["Dua minggu sebelum workshop", "Kursi workshop yang sudah lunas", "Mencapai batas", "Ukuran kelas disesuaikan", "Workshop ditunda, tanda jadi bisa diminta kembali"],
      ["Sebelum coaching", "Peminat program coaching", "Mencapai batas", "Format dibuat lebih hemat", "Coaching ditunda"],
    ], { firstBold: true, size: 15 }),
    p("Selain angka utama di atas, kita juga melihat kepuasan peserta dan peserta yang datang lewat jaringan Sanggabiz. Keduanya membantu memilih cara, tetapi tidak menghentikan perjalanan.", { before: 80 }),

    // ---------- Peran ----------
    h1("4. Peran Masing-Masing"),
    table([2100, 3769, 3769], ["Langkah", "Modernpreneur", "Sanggabiz"], [
      ["Persiapan", "Berbagi data audiens dan pelanggan, menyetujui tema dan halaman pendaftaran", "Mempelajari data, menyusun survei minat, merancang kelas dan halaman pendaftaran"],
      ["Kelas online", "Mas Putra mengajar dan menyapa audiens lewat Instagram. Mengundang pelanggan lama", "Mengajak jaringan dan alumni Sanggabiz, mengurus pendaftaran dan jalannya kelas, mencatat angka patokan"],
      ["Workshop tatap muka", "Mas Putra mengajar", "Menyiapkan dan menjalankan acara, mendampingi peserta di hari acara, survei peserta"],
      ["Coaching", "Mas Putra mendampingi peserta", "Pengaturan pertemuan, pengelolaan grup pendampingan, laporan"],
      ["Setiap titik keputusan", "Memutuskan bersama", "Menyiapkan laporan angka dan usulan langkah"],
    ], { firstBold: true }),

    // ---------- Prinsip ----------
    h1("5. Prinsip Kerja Sama"),
    ...numList([
      "Dikerjakan bersama, diputuskan bersama. Perjalanan ini milik kedua pihak.",
      "Melangkah setahap demi setahap. Langkah berikutnya baru berjalan setelah titik keputusan terpenuhi.",
      "Setiap keputusan diambil dari angka nyata, bukan dari perkiraan.",
      "Mas Putra memegang materi dan panggung. Sanggabiz memegang persiapan, pendaftaran, dan jalannya kelas. Keduanya mengajak jaringan masing-masing.",
      "Data peserta menjadi milik bersama, karena peserta datang dari jaringan Modernpreneur dan jaringan Sanggabiz. Cara memakai dan menjaganya kita sepakati bersama.",
      "Di setiap titik keputusan Sanggabiz menyiapkan laporan angka yang terbuka untuk dibahas bersama.",
      "Semua yang dipelajari dicatat, supaya perjalanan ini bisa diulang di kota atau tema lain.",
    ]),
    p("Konsep ini adalah titik awal. Hal-hal lain kita bahas setelah ide besar ini disepakati, dan masukan maupun usulan dari Mas Putra sangat kami harapkan.", { before: 80 }),

    // ---------- Biaya ----------
    h1("6. Hal yang Dibahas Setelah Ide Besar Disepakati"),
    p("Hal yang berkaitan dengan biaya dan teknis sengaja belum kami tulis di konsep ini, supaya diskusi pertama bisa fokus pada ide besar. Bila Mas Putra setuju dengan arah perjalanan ini, hal-hal di bawah kita bahas bersama, lalu kami tuangkan dalam rincian yang terbuka per baris. Daftar ini bisa bertambah sesuai masukan Mas Putra."),
    table([3200, 6438], ["Hal", "Yang akan kita bahas"], [
      ["Promosi berbayar, misalnya iklan media sosial", "Perlu atau tidak, seberapa besar, siapa yang menalangi, dan bagaimana pengembaliannya"],
      ["Platform kelas online, misalnya Zoom", "Memakai akun yang sudah ada atau perlu berlangganan"],
      ["Platform pendaftaran dan pembayaran peserta", "Platform yang dipakai dan potongan biayanya"],
      ["Tempat, konsumsi, dan perlengkapan kelas tatap muka", "Pilihan tempat dan cara menyesuaikannya dengan jumlah peserta"],
      ["Jasa tim Sanggabiz", "Bentuk dan besarnya di setiap langkah"],
      ["Pembagian hasil", "Untuk kelas online, workshop, dan coaching"],
      ["Tanda jadi peserta", "Besarnya dan cara pengembaliannya bila kelas batal"],
      ["Pengelolaan data peserta bersama", "Cara memakai, menyimpan, dan menjaga data peserta dari kedua jaringan"],
    ], { firstBold: true }),
    p("Kami sudah menyiapkan hitungan awalnya dan siap membawanya saat diskusi.", { before: 80 }),

    // ---------- Langkah berikutnya ----------
    h1("7. Langkah Berikutnya"),
    table([600, 5800, 3238], ["No", "Langkah", "Waktu"], [
      ["1", "Diskusi konsep ini bersama Mas Putra", "Pekan kedua Desember 2026"],
      ["2", "Berbagi data audiens dan pelanggan, dengan perjanjian kerahasiaan", "Setelah diskusi"],
      ["3", "Menyepakati tema kelas online dan batas di setiap titik keputusan", "Pertengahan Desember 2026"],
      ["4", "Membahas hal-hal di Bab 6 dan masukan dari Mas Putra", "Pertengahan Desember 2026"],
      ["5", "Kami susun rincian dan jadwal lengkap", "Setelah kesepakatan"],
      ["6", "Kelas online bersama", "Januari 2027"],
    ], { align: [AlignmentType.CENTER] }),
    spacer(160),
    p("Kontak Sanggabiz: [ISI TIM: nama penanggung jawab, jabatan, nomor WhatsApp]. WhatsApp kantor 0877-7413-4288, partnership@sanggabiz.com, www.sanggabiz.com."),
  ];
}

// ---------- dokumen ----------
const footer = new Footer({
  children: [new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } },
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [
      new TextRun({ text: "Sanggabiz  |  Perjalanan Pelatihan Offline Modernpreneur, konsep versi 11", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const numRef = (ref) => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 340 } } } }] });
async function main() {
  const vis = await V.renderAll(visSpecs, path.join(__dirname, "visual-konsep-v11"));
  const isi = buatIsi(vis);
  const doc = new Document({
    creator: "Sanggabiz", title: "Konsep Perjalanan Pelatihan Offline Modernpreneur",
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
  const out = path.join(outDir, "v11 Konsep Perjalanan Pelatihan Offline Modernpreneur.docx");
  fs.writeFileSync(out, await Packer.toBuffer(doc));
  console.log("ditulis:", out);
}
main();
