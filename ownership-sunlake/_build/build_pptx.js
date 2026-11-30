// Membuat dua deck pptx: silabus pelatihan dan aset game.
// Jalankan dari folder ini: NODE_PATH=$(npm root -g) node build_pptx.js
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { buatGambar } = require("./gambar_game");

const SKILL = process.env.PPTX_SKILL || "";
const { applyTheme } = SKILL ? require(path.join(SKILL, "scripts", "apply_theme.js")) : { applyTheme: async () => {} };

const ROOT = path.join(__dirname, "..");
const A = (f) => path.join(__dirname, "assets", f);
const OUT_SILABUS = path.join(ROOT, "silabus", "v1 Silabus Ownership and Responsibility 2 Jam - Hotel Sunlake.pptx");
const OUT_ASET = path.join(ROOT, "aset-game", "v1 Aset Game - Menulis dengan Benang dan Marshmallow Challenge.pptx");

const THEME = {
  name: "Sanggabiz Teal",
  headFontFace: "Arial",
  bodyFontFace: "Arial",
  colors: {
    dk1: "1D1D1F", lt1: "FFFFFF", dk2: "0E8A8A", lt2: "F2F8F9",
    accent1: "15908F", accent2: "E8833A", accent3: "34BDCF", accent4: "D7ECEC", accent5: "5C5F66", accent6: "0071CE",
    hlink: "0E8A8A", folHlink: "5C5F66",
  },
};
const HL = "FFF200";

async function icon(Comp, color = "#FFFFFF") {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// teks dengan [ISI TIM: ...] diberi stabilo kuning
function rich(text, base = {}) {
  const out = [];
  const re = /\[ISI TIM:[^\]]*\]/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push({ text: text.slice(last, m.index), options: { ...base } });
    out.push({ text: m[0], options: { ...base, bold: true, highlight: HL, color: "1D1D1F" } });
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push({ text: text.slice(last), options: { ...base } });
  return out;
}
// daftar butir untuk addText atau sel tabel
function bullets(items, base = {}) {
  const out = [];
  items.forEach((t, i) => {
    const parts = rich(t, base);
    parts[0].options.bullet = base.numbered ? { type: "number" } : { indent: 14 };
    if (base.after !== undefined) parts[0].options.paraSpaceAfter = base.after;
    parts[parts.length - 1].options.breakLine = i < items.length - 1;
    out.push(...parts);
  });
  return out;
}

function setup(pres, footerText) {
  const C = pres.SchemeColor;
  pres.layout = "LAYOUT_WIDE";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.author = "Sanggabiz";
  pres.company = "Sanggabiz";
  pres.defineSlideMaster({
    title: "SAMPUL",
    background: { color: C.accent1 },
    objects: [{ image: { x: 0.6, y: 0.55, w: 2.0, h: 0.396, path: A("logo_white.png") } }],
  });
  pres.defineSlideMaster({
    title: "KONTEN",
    background: { color: C.background1 },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { image: { x: 11.15, y: 0.36, w: 1.6, h: 0.373, path: A("logo_color.png") } },
      { text: { text: footerText, options: { x: 0.6, y: 7.0, w: 9.5, h: 0.3, fontSize: 10, color: C.accent5, margin: 0 } } },
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.3, w: 10.3, h: 0.75, fontSize: 28, bold: true, color: C.text1, valign: "middle", align: "left", margin: 0 }, text: "" } },
    ],
    slideNumber: { x: 12.15, y: 7.0, w: 0.6, h: 0.3, fontSize: 10, color: C.accent5, align: "right" },
  });
  pres.defineSlideMaster({
    title: "CETAK",
    background: { color: C.background1 },
    objects: [
      { text: { text: "Sanggabiz  |  Bahan cetak, ukuran A4 mendatar", options: { x: 0.6, y: 7.05, w: 9, h: 0.3, fontSize: 10, color: C.accent5, margin: 0 } } },
    ],
  });
  return C;
}
const tb = (o) => ({ isTextBox: true, margin: 0, valign: "top", ...o });

// ===================================================================================
// DECK 1: SILABUS
// ===================================================================================
const SILABUS = [
  {
    bagian: "Bagian 1: Memahami Tanggung Jawab",
    fokus: "Membangun bahasa yang sama tentang tanggung jawab, lalu mengalaminya lewat game.",
    rows: [
      { topik: "Pembukaan dan Pembentukan Kelompok", menit: "Menit 0-10, 10 menit",
        outline: ["Sambutan perwakilan perusahaan", "Alur 2 jam dan aturan main", "8 kelompok campuran level, nama dan yel", "Papan skor antarkelompok"],
        tujuan: "Peserta duduk di kelompok campuran level dan memahami aturan main.", format: "Interaktif" },
      { topik: "Topik 1. Responsibility, Ownership, dan Accountability", menit: "Menit 10-30, 20 menit",
        outline: ["Responsibility: tugas yang melekat pada jabatan", "Ownership: bertindak sebelum diminta", "Accountability: menjelaskan hasil tanpa mencari kambing hitam", "Wujud ownership pada staf, manajer, dan owner"],
        tujuan: "Peserta mampu menjelaskan perbedaan ketiga istilah dan memberi contoh dari pekerjaannya (C2).", format: "Teori, Diskusi" },
      { topik: "Game 1. Menulis dengan Benang", menit: "Menit 30-50, 20 menit",
        outline: ["Satu spidol diikat tali sebanyak anggota", "Ronde 1 tanpa pengarah", "Ronde 2 dipimpin anggota paling junior", "Pembahasan: tali sebagai peran"],
        tujuan: "Peserta mampu menganalisis pengaruh satu peran yang kendur terhadap hasil tim (C4).", format: "Game, Pembahasan" },
    ],
  },
  {
    bagian: "Bagian 2: Mempraktikkan Ownership",
    fokus: "Mengubah respons sehari-hari menjadi tindakan dan komitmen tertulis.",
    rows: [
      { topik: "Topik 2. Di Atas Garis atau di Bawah Garis", menit: "Menit 50-70, 20 menit",
        outline: ["Garis tanggung jawab dari The Oz Principle", "Empat langkah: See it, Own it, Solve it, Do it", "Profesionalisme: tepat waktu, menepati janji, melapor kesalahan sejak awal", "Latihan satu kartu kasus per meja"],
        tujuan: "Peserta mampu menerapkan empat langkah di atas garis pada satu kasus kerja (C3).", format: "Teori, Studi kasus" },
      { topik: "Game 2. Marshmallow Challenge", menit: "Menit 70-105, 35 menit",
        outline: ["20 spageti, 90 cm selotip, 90 cm benang, 1 marshmallow, 18 menit", "Target tinggi ditulis sebelum mulai", "Pengukuran dan papan skor", "Pembahasan: mencoba lebih awal, selisih target dan hasil"],
        tujuan: "Peserta mampu mengevaluasi selisih target dan hasil kelompok tanpa menyalahkan pihak lain (C5).", format: "Game, Pembahasan" },
      { topik: "Komitmen Pribadi dan Penutup", menit: "Menit 105-120, 15 menit",
        outline: ["Rangkuman dua topik dan dua game", "Kartu komitmen: tindakan, tanggal, pemantau", "Owner membacakan komitmen pertama", "Pemenang papan skor dan survei"],
        tujuan: "Peserta mampu menyusun satu komitmen tindakan yang spesifik dan bertenggat (C6).", format: "Refleksi, Komitmen" },
    ],
  },
];

async function deckSilabus(img) {
  const pres = new pptxgen();
  const C = setup(pres, "Sanggabiz  |  Silabus Ownership and Responsibility di Tempat Kerja");
  pres.title = "Silabus Ownership and Responsibility";
  const ic = {
    clock: await icon(fa.FaClock), users: await icon(fa.FaUsers), map: await icon(fa.FaMapMarkerAlt),
    cal: await icon(fa.FaCalendarAlt), team: await icon(fa.FaUserFriends), book: await icon(fa.FaBook),
    wa: await icon(fa.FaWhatsapp), web: await icon(fa.FaGlobe), mail: await icon(fa.FaEnvelope),
  };

  // ---- 1. Sampul
  pres.addSection({ title: "Sampul" });
  let s = pres.addSlide({ masterName: "SAMPUL", sectionTitle: "Sampul" });
  s.addText("SILABUS PELATIHAN", tb({ x: 0.6, y: 2.0, w: 8, h: 0.4, fontSize: 16, bold: true, color: C.accent4, charSpacing: 4 }));
  s.addText("Ownership and Responsibility di Tempat Kerja", tb({ x: 0.6, y: 2.45, w: 8.3, h: 1.9, fontSize: 40, bold: true, color: C.background1, valign: "top" }));
  s.addText("Pelatihan 2 jam dengan dua game character building, untuk staf sampai owner", tb({ x: 0.6, y: 4.5, w: 7.6, h: 0.7, fontSize: 18, color: C.accent4 }));
  const chips = ["120 menit", "Sekitar 50 peserta", "Hotel Sunlake Sunter, Jakarta Utara", "Akhir Desember 2026"];
  const chipW = [1.45, 2.1, 3.75, 2.35];
  let cx = 0.6;
  chips.forEach((t, i) => {
    s.addText(t, { shape: pres.ShapeType.roundRect, rectRadius: 0.2, x: cx, y: 5.55, w: chipW[i], h: 0.5, fill: { color: C.background1 }, color: C.text2, fontSize: 14, bold: true, align: "center", valign: "middle", margin: 0, objectName: `Chip ${i + 1}` });
    cx += chipW[i] + 0.2;
  });
  s.addShape(pres.ShapeType.roundRect, { x: 9.15, y: 1.0, w: 3.6, h: 4.3, rectRadius: 0.25, fill: { color: C.background1 }, line: { color: C.background1 }, objectName: "Kartu gambar" });
  s.addImage({ path: img["game2-cara-mengukur-menara.png"].file, x: 9.3, y: 1.2, w: 3.3, h: 3.3, altText: "Ilustrasi menara Marshmallow Challenge dan cara mengukurnya" });
  s.addText("Marshmallow Challenge, Game 2", tb({ x: 9.3, y: 4.65, w: 3.3, h: 0.4, fontSize: 12, color: C.accent5, align: "center" }));

  // ---- 2. Gambaran dan tujuan
  pres.addSection({ title: "Gambaran" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Gambaran" });
  s.addText("Gambaran dan Tujuan Pelatihan", { placeholder: "title" });
  const info = [
    [ic.clock, "Durasi", "120 menit tatap muka, tanpa jeda"],
    [ic.users, "Peserta", "Sekitar 50 orang, staf sampai owner, dalam 8 kelompok campuran level"],
    [ic.map, "Tempat", "Hotel Sunlake Sunter, Jakarta Utara [ISI TIM: nama ruang]"],
    [ic.cal, "Waktu", "Akhir Desember 2026 [ISI TIM: tanggal dan jam]"],
    [ic.team, "Tim", "1 trainer dan 1 co-fasilitator"],
    [ic.book, "Metode", "Andragogi, Taksonomi Bloom revisi, evaluasi Kirkpatrick level 1 dan 2"],
  ];
  info.forEach(([icn, label, val], i) => {
    const y = 1.4 + i * 0.88;
    s.addShape(pres.ShapeType.ellipse, { x: 0.6, y, w: 0.6, h: 0.6, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: `Ikon ${label}` });
    s.addImage({ data: icn, x: 0.75, y: y + 0.15, w: 0.3, h: 0.3, altText: label });
    s.addText([{ text: label, options: { bold: true, color: C.text2, fontSize: 14, breakLine: true } }, ...rich(val, { fontSize: 14, color: C.text1 })], tb({ x: 1.4, y: y - 0.05, w: 4.8, h: 0.8 }));
  });
  s.addShape(pres.ShapeType.roundRect, { x: 6.7, y: 1.35, w: 6.05, h: 5.35, rectRadius: 0.15, fill: { color: C.background2 }, line: { color: C.accent4 }, objectName: "Kartu tujuan" });
  s.addText("Setelah 2 jam, peserta mampu:", tb({ x: 7.0, y: 1.6, w: 5.5, h: 0.4, fontSize: 18, bold: true, color: C.text2 }));
  const tujuan = [
    ["C2", "menjelaskan perbedaan responsibility, ownership, dan accountability dengan contoh dari pekerjaannya"],
    ["C4", "menganalisis pengaruh satu peran yang kendur terhadap hasil tim"],
    ["C3", "menerapkan empat langkah di atas garis pada satu kasus kerja"],
    ["C5", "mengevaluasi selisih target dan hasil kelompok tanpa menyalahkan pihak lain"],
    ["C6", "menyusun satu komitmen tindakan yang spesifik, bertenggat, dan dipantau rekan"],
  ];
  tujuan.forEach(([k, t], i) => {
    const y = 2.2 + i * 0.84;
    s.addText(k, { shape: pres.ShapeType.roundRect, rectRadius: 0.08, x: 7.0, y, w: 0.65, h: 0.42, fill: { color: C.accent1 }, color: C.background1, bold: true, fontSize: 14, align: "center", valign: "middle", margin: 0, objectName: `Kode ${k}` });
    s.addText(t, tb({ x: 7.85, y: y - 0.04, w: 4.65, h: 0.75, fontSize: 14, color: C.text1 }));
  });
  s.addText("Kode C2 sampai C6: jenjang Taksonomi Bloom revisi, dari memahami sampai mencipta.", tb({ x: 7.0, y: 6.3, w: 5.5, h: 0.3, fontSize: 11, color: C.accent5 }));

  // ---- 3. Alur 120 menit
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Gambaran" });
  s.addText("Alur 120 Menit", { placeholder: "title" });
  const alur = [
    [10, "0-10", "Pembukaan dan kelompok", "buka"], [20, "10-30", "Topik 1. Responsibility, ownership, accountability", "teori"],
    [20, "30-50", "Game 1. Menulis dengan Benang", "game"], [20, "50-70", "Topik 2. Di atas garis atau di bawah garis", "teori"],
    [35, "70-105", "Game 2. Marshmallow Challenge", "game"], [15, "105-120", "Komitmen dan penutup", "buka"],
  ];
  const warna = { buka: C.accent5, teori: C.accent1, game: C.accent2 };
  const unit = 12.1 / 120;
  let x = 0.6;
  alur.forEach(([m, rentang, nama, jenis], i) => {
    const w = m * unit;
    s.addText(rentang, tb({ x, y: 1.55, w, h: 0.3, fontSize: 12, color: C.accent5 }));
    s.addText(`${m}'`, { shape: pres.ShapeType.rect, x: x + 0.02, y: 1.9, w: w - 0.04, h: 1.1, fill: { color: warna[jenis] }, color: C.background1, fontSize: 20, bold: true, align: "center", valign: "middle", margin: 0, objectName: `Blok ${i + 1}` });
    s.addText(nama, tb({ x: x + 0.04, y: 3.1, w: w - 0.1, h: 1.0, fontSize: 12, color: C.text1 }));
    x += w;
  });
  const stat = [["40", "menit teori dan latihan kasus", C.accent1], ["55", "menit game dan pembahasan", C.accent2], ["25", "menit pembukaan dan komitmen", C.accent5]];
  stat.forEach(([n, t, col], i) => {
    const sx = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.roundRect, { x: sx, y: 4.55, w: 3.8, h: 1.9, rectRadius: 0.12, fill: { color: C.background2 }, line: { color: C.accent4 }, objectName: `Statistik ${i + 1}` });
    s.addText(n, tb({ x: sx + 0.3, y: 4.7, w: 3.2, h: 1.0, fontSize: 54, bold: true, color: col }));
    s.addText(t, tb({ x: sx + 0.3, y: 5.75, w: 3.2, h: 0.5, fontSize: 14, color: C.text1 }));
  });
  s.addNotes("Porsi game ditonjolkan sesuai pesan klien. Bila klien ingin teori lebih banyak, Game 1 dipangkas menjadi 15 menit dan Topik 2 menjadi 25 menit.");

  // ---- 4 dan 5. Tabel silabus (format standar tipe 1, varian slide)
  pres.addSection({ title: "Silabus" });
  const HEAD = { fill: { color: "15908F" }, color: "FFFFFF", bold: true, fontSize: 13, align: "center", valign: "middle" };
  const widths = [2.2, 2.25, 3.85, 2.55, 1.25];
  SILABUS.forEach((b) => {
    const sl = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Silabus" });
    const [b1, b2] = b.bagian.split(": ");
    sl.addText([{ text: "Silabus ", options: { color: C.text1 } }, { text: `${b1}: ${b2}`, options: { color: C.text2 } }], { placeholder: "title" });
    const rows = [["Bagian dan fokus", "Topik", "Outline materi", "Tujuan pembelajaran", "Format materi"].map((t) => ({ text: t, options: HEAD }))];
    b.rows.forEach((r, i) => {
      const bg = i % 2 ? "F2F8F9" : "FFFFFF";
      const row = [];
      if (i === 0) row.push({
        text: [
          { text: b.bagian, options: { bold: true, color: "0E8A8A", fontSize: 14, breakLine: true } },
          { text: " ", options: { fontSize: 8, breakLine: true } },
          { text: "Fokus:", options: { bold: true, color: "5C5F66", fontSize: 12, breakLine: true } },
          { text: b.fokus, options: { italic: true, color: "5C5F66", fontSize: 12 } },
        ], options: { rowspan: 3, fill: { color: "D7ECEC" }, valign: "middle" },
      });
      row.push({ text: [{ text: r.topik, options: { bold: true, fontSize: 13, breakLine: true } }, { text: r.menit, options: { fontSize: 11, color: "5C5F66" } }], options: { fill: { color: bg }, valign: "middle" } });
      row.push({ text: bullets(r.outline, { fontSize: 12 }), options: { fill: { color: bg }, valign: "middle" } });
      row.push({ text: r.tujuan, options: { fill: { color: bg }, fontSize: 12, valign: "middle" } });
      row.push({ text: r.format, options: { fill: { color: bg }, fontSize: 12, bold: true, color: "0E8A8A", align: "center", valign: "middle" } });
      rows.push(row);
    });
    sl.addTable(rows, { x: 0.6, y: 1.3, w: 12.1, colW: widths, rowH: [0.55, 1.68, 1.68, 1.68], fontFace: "Arial", color: "1D1D1F", border: { type: "solid", pt: 0.75, color: "FFFFFF" }, margin: [0.06, 0.1, 0.06, 0.1] });
  });

  // ---- 6. Aktivitas, output, ukuran
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Silabus" });
  s.addText("Aktivitas, Output, dan Ukuran Keberhasilan", { placeholder: "title" });
  const AKT = [
    ["Pembukaan", "0-10", "Sambutan, aturan main, tiap kelompok membuat nama dan yel", "8 kelompok dan papan skor", "Semua peserta duduk di kelompoknya sebelum menit ke-5"],
    ["Topik 1", "10-30", "Berdiri bila pernah mendengar \"bukan tugas saya\", paparan tiga istilah, cerita berpasangan beda level", "Contoh ownership tiap peserta", "Pasangan yang ditanya dapat menyebut contoh dan istilahnya"],
    ["Game 1", "30-50", "Dua ronde menulis kata dengan spidol bertali, ronde 2 dipimpin anggota paling junior, lalu pembahasan", "Dua tulisan per kelompok, difoto", "Delapan kelompok menyelesaikan dua ronde"],
    ["Topik 2", "50-70", "Paparan empat langkah, tiap meja mengisi satu kartu kasus, dua kelompok membacakan", "8 kartu kasus terisi", "6 dari 8 kartu memuat empat langkah lengkap"],
    ["Game 2", "70-105", "Tulis target, bangun menara 18 menit, ukur, bahas selisih target dan hasil", "Target dan hasil di papan skor", "4 kelompok menyebut penyebab selisih yang ada di kendalinya"],
    ["Penutup", "105-120", "Tulis kartu komitmen, owner membacakan pertama, pemenang, survei lewat kode QR", "Kartu komitmen dan hasil survei", "90 persen kartu lengkap, kepuasan minimal 4 dari 5"],
  ];
  const rowsA = [["Sesi", "Aktivitas utama", "Output", "Ukuran keberhasilan"].map((t) => ({ text: t, options: HEAD }))];
  AKT.forEach(([sesi, menit, akt, out, ukur], i) => {
    const bg = i % 2 ? "F2F8F9" : "FFFFFF";
    rowsA.push([
      { text: [{ text: sesi, options: { bold: true, color: "0E8A8A", breakLine: true } }, { text: `Menit ${menit}`, options: { fontSize: 11, color: "5C5F66" } }], options: { fill: { color: i % 2 ? "D7ECEC" : "E6F3F3" } } },
      { text: akt, options: { fill: { color: bg } } }, { text: out, options: { fill: { color: bg } } }, { text: ukur, options: { fill: { color: bg } } },
    ]);
  });
  s.addTable(rowsA, { x: 0.6, y: 1.3, w: 12.1, colW: [1.7, 5.0, 2.4, 3.0], rowH: [0.5, ...AKT.map(() => 0.85)], fontFace: "Arial", fontSize: 12, color: "1D1D1F", valign: "middle", border: { type: "solid", pt: 0.75, color: "FFFFFF" }, margin: [0.05, 0.1, 0.05, 0.1] });

  // ---- 7. Dua game
  pres.addSection({ title: "Game" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game" });
  s.addText("Dua Game Character Building", { placeholder: "title" });
  const games = [
    ["game1-menulis-dengan-benang.png", "Game 1. Menulis dengan Benang", "Satu spidol diikat tali ke tiap anggota. Tim menulis satu kata bersama. Ronde 2 dipimpin anggota paling junior.", "Yang dilatih: menjaga peran sendiri dan menutupi peran rekan."],
    ["game2-isi-kit-marshmallow.png", "Game 2. Marshmallow Challenge", "Dalam 18 menit tim membangun menara tertinggi dari spageti, selotip, dan benang, dengan marshmallow di puncak.", "Yang dilatih: berjanji pada target, mencoba lebih awal, dan menjelaskan hasil tanpa menyalahkan."],
  ];
  games.forEach(([f, nama, desk, latih], i) => {
    const gx = 0.6 + i * 6.2;
    s.addShape(pres.ShapeType.roundRect, { x: gx, y: 1.3, w: 5.9, h: 5.4, rectRadius: 0.12, fill: { color: C.background2 }, line: { color: C.accent4 }, objectName: `Kartu game ${i + 1}` });
    const im = img[f], iw = 5.5, ih = Math.min(2.9, iw * im.h / im.w), iw2 = ih * im.w / im.h;
    s.addImage({ path: im.file, x: gx + (5.9 - iw2) / 2, y: 1.5, w: iw2, h: ih, altText: nama });
    s.addText(nama, tb({ x: gx + 0.3, y: 4.55, w: 5.3, h: 0.4, fontSize: 18, bold: true, color: i ? C.accent2 : C.text2 }));
    s.addText([{ text: desk, options: { breakLine: true, paraSpaceAfter: 6 } }, { text: latih, options: { italic: true, color: C.accent5 } }], tb({ x: gx + 0.3, y: 5.05, w: 5.3, h: 1.5, fontSize: 14, color: C.text1 }));
  });
  s.addNotes("Panduan fasilitator, slide aturan untuk layar, papan skor, kartu kasus, dan kartu komitmen ada di berkas Aset Game.");

  // ---- 8. Penutup
  pres.addSection({ title: "Penutup" });
  s = pres.addSlide({ masterName: "SAMPUL", sectionTitle: "Penutup" });
  s.addText("Terima kasih", tb({ x: 0.6, y: 2.3, w: 8, h: 1.0, fontSize: 44, bold: true, color: C.background1 }));
  s.addText("Silabus ini kami sesuaikan setelah tema, tanggal, dan daftar peserta dikonfirmasi.", tb({ x: 0.6, y: 3.4, w: 8, h: 0.7, fontSize: 18, color: C.accent4 }));
  [[ic.wa, "0877-7413-4288"], [ic.web, "www.sanggabiz.com"], [ic.mail, "partnership@sanggabiz.com"]].forEach(([icn, t], i) => {
    const y = 4.6 + i * 0.6;
    s.addImage({ data: icn, x: 0.6, y, w: 0.35, h: 0.35, altText: t });
    s.addText(t, tb({ x: 1.15, y: y - 0.02, w: 6, h: 0.4, fontSize: 16, color: C.background1, valign: "middle" }));
  });

  await pres.writeFile({ fileName: OUT_SILABUS });
  await applyTheme(OUT_SILABUS, THEME);
  console.log("ditulis:", OUT_SILABUS);
}

// ===================================================================================
// DECK 2: ASET GAME
// ===================================================================================
const KASUS = [
  "Laporan mingguan Anda terlambat karena data dari divisi lain belum masuk.",
  "Pelanggan mengeluh barang atau layanan tidak sesuai pesanan. Pesanan itu dicatat rekan dari shift lain.",
  "Printer bersama rusak sejak dua hari lalu. Semua orang tahu, belum ada yang melapor.",
  "Rapat memutuskan tiga tindak lanjut, tetapi tidak ada yang mencatat siapa mengerjakan apa.",
  "Anda menemukan kesalahan input yang Anda buat sendiri setelah data terkirim ke atasan.",
  "Atasan memberi tugas mendadak yang bertabrakan dengan tenggat pekerjaan lain.",
  "Rekan baru berkali-kali menanyakan hal yang sama sehingga pekerjaan Anda tertunda.",
  "Target bulan ini tidak tercapai dan rapat evaluasi diadakan minggu depan.",
];

async function deckAset(img) {
  const pres = new pptxgen();
  const C = setup(pres, "Sanggabiz  |  Aset Game Pelatihan Ownership and Responsibility");
  pres.title = "Aset Game Ownership and Responsibility";

  const numCard = (sl, n, x, y, w, h, text, col, size = 18) => {
    sl.addShape(pres.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.12, fill: { color: C.background2 }, line: { color: C.accent4 }, objectName: `Kartu ${n}` });
    sl.addText(String(n), { shape: pres.ShapeType.ellipse, x: x + 0.25, y: y + 0.25, w: 0.6, h: 0.6, fill: { color: col }, color: C.background1, bold: true, fontSize: 20, align: "center", valign: "middle", margin: 0, objectName: `Nomor ${n}` });
    sl.addText(rich(text, { fontSize: size, color: C.text1 }), tb({ x: x + 1.05, y: y + 0.25, w: w - 1.3, h: h - 0.45 }));
  };
  const picture = (sl, key, x, y, maxW, maxH, alt) => {
    const im = img[key];
    let w = maxW, h = w * im.h / im.w;
    if (h > maxH) { h = maxH; w = h * im.w / im.h; }
    sl.addImage({ path: im.file, x, y, w, h, altText: alt });
    return { w, h };
  };
  const sideList = (sl, x, y, w, title, items, h = 2.3) => {
    sl.addText(title, tb({ x, y, w, h: 0.4, fontSize: 18, bold: true, color: C.text2 }));
    sl.addText(bullets(items, { fontSize: 14, color: C.text1, after: 6 }), tb({ x, y: y + 0.5, w, h }));
  };

  // ---- Sampul
  pres.addSection({ title: "Sampul" });
  let s = pres.addSlide({ masterName: "SAMPUL", sectionTitle: "Sampul" });
  s.addText("ASET GAME", tb({ x: 0.6, y: 1.9, w: 7, h: 0.4, fontSize: 16, bold: true, color: C.accent4, charSpacing: 4 }));
  s.addText("Menulis dengan Benang dan Marshmallow Challenge", tb({ x: 0.6, y: 2.4, w: 6.6, h: 1.9, fontSize: 40, bold: true, color: C.background1 }));
  s.addText("Panduan fasilitator, slide aturan untuk layar, papan skor, dan bahan cetak untuk pelatihan Ownership and Responsibility", tb({ x: 0.6, y: 4.5, w: 6.4, h: 1.0, fontSize: 16, color: C.accent4 }));
  s.addShape(pres.ShapeType.roundRect, { x: 7.55, y: 1.5, w: 5.2, h: 3.4, rectRadius: 0.2, fill: { color: C.background1 }, line: { color: C.background1 }, objectName: "Kartu gambar" });
  picture(s, "game1-menulis-dengan-benang.png", 7.7, 1.75, 4.9, 2.9, "Ilustrasi Game 1 tampak atas");
  s.addText("Cara memakai: slide bertanda \"layar\" ditampilkan ke peserta. Slide bertanda \"cetak\" dicetak A4 mendatar.", tb({ x: 0.6, y: 6.2, w: 12, h: 0.4, fontSize: 13, color: C.accent4 }));

  // ---- Game 1
  pres.addSection({ title: "Game 1" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game 1" });
  s.addText([{ text: "Game 1. ", options: { color: C.text2 } }, { text: "Susunan di Meja" }], { placeholder: "title" });
  picture(s, "game1-menulis-dengan-benang.png", 0.6, 1.45, 7.6, 4.6, "Tampak atas susunan Game 1 ronde 1 dan ronde 2");
  sideList(s, 8.6, 1.4, 4.15, "Bahan per kelompok", ["1 spidol permanen besar", "6 atau 7 tali, masing-masing 1,5 meter", "2 lembar kertas flipchart"], 1.4);
  sideList(s, 8.6, 3.75, 4.15, "Persiapan", ["Tali diikat ke spidol sehari sebelum acara", "Satu kit di tiap meja sebelum sesi dimulai", "Kertas diletakkan di tengah meja bundar"], 1.6);
  s.addText("P = pengarah. Di ronde 2 talinya dipegang rekan di sebelahnya.", tb({ x: 0.6, y: 6.3, w: 7.6, h: 0.3, fontSize: 12, color: C.accent5 }));
  s.addNotes("Panduan fasilitator. Durasi 20 menit: aturan 3 menit, ronde 1 4 menit, ganti pengarah 1 menit, ronde 2 4 menit, foto dan poin 2 menit, pembahasan 6 menit.");

  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game 1" });
  s.addText([{ text: "Game 1. ", options: { color: C.text2 } }, { text: "Aturan (layar)" }], { placeholder: "title" });
  s.addText(rich("Tugas: tulis kata [ISI TIM: kata pilihan klien] dengan spidol bertali", { fontSize: 24, bold: true, color: C.background1 }), { shape: pres.ShapeType.roundRect, rectRadius: 0.12, x: 0.6, y: 1.4, w: 12.15, h: 1.1, fill: { color: C.accent1 }, align: "left", valign: "middle", margin: [0, 20, 0, 20], objectName: "Tugas" });
  numCard(s, 1, 0.6, 2.85, 3.9, 3.0, "Semua anggota memegang ujung tali pada panjang penuh. Tangan tidak boleh menyentuh spidol.", C.accent1, 20);
  numCard(s, 2, 4.72, 2.85, 3.9, 3.0, "Ronde 1, 4 menit. Semua anggota boleh bicara. Tidak ada pengarah.", C.accent1, 20);
  numCard(s, 3, 8.85, 2.85, 3.9, 3.0, "Ronde 2, 4 menit. Anggota paling junior menjadi pengarah dan melepas talinya. Yang lain diam dan mengikuti arahan.", C.accent2, 20);
  s.addNotes("Tampilkan slide ini selama game. Timer tampil di layar terpisah atau di ponsel trainer.");

  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game 1" });
  s.addText([{ text: "Game 1. ", options: { color: C.text2 } }, { text: "Pembahasan (layar)" }], { placeholder: "title" });
  ["Apa yang terjadi saat satu tali kendur atau ditarik terlalu keras?", "Apa padanannya di pekerjaan kita sehari-hari?", "Apa yang kita lakukan saat rekan melepas perannya, seperti rekan yang memegang dua tali di ronde 2?"].forEach((q, i) => {
    numCard(s, i + 1, 0.6, 1.4 + i * 1.3, 8.0, 1.1, q, C.accent1, 18);
  });
  s.addShape(pres.ShapeType.roundRect, { x: 9.0, y: 1.4, w: 3.75, h: 3.7, rectRadius: 0.12, fill: { color: C.accent2 }, line: { color: C.accent2 }, objectName: "Pertanyaan pimpinan" });
  s.addText([{ text: "Untuk pimpinan", options: { bold: true, fontSize: 18, breakLine: true, paraSpaceAfter: 8 } }, { text: "Bagaimana rasanya mengikuti arahan staf paling junior?", options: { fontSize: 18 } }], tb({ x: 9.3, y: 1.7, w: 3.15, h: 3.2, color: C.background1 }));
  s.addText("Pembahasan 6 menit. Kaitkan jawaban ke Topik 1: responsibility, ownership, dan accountability.", tb({ x: 0.6, y: 5.5, w: 12, h: 0.4, fontSize: 13, color: C.accent5 }));

  // ---- Game 2
  pres.addSection({ title: "Game 2" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game 2" });
  s.addText([{ text: "Game 2. ", options: { color: C.accent2 } }, { text: "Isi Kit per Kelompok" }], { placeholder: "title" });
  picture(s, "game2-isi-kit-marshmallow.png", 0.6, 1.45, 8.3, 4.6, "Isi kit Marshmallow Challenge");
  sideList(s, 9.3, 1.4, 3.45, "Belanja untuk 10 kit", ["2 bungkus spageti kering 500 gram", "2 rol selotip kertas", "1 gulung benang", "1 bungkus marshmallow halal", "10 gunting", "10 kantong plastik berklip", "2 meteran gulung"], 4.0);
  s.addText("Aturan baku dari Tom Wujec (TED 2010, marshmallowchallenge.com): 20 spageti, satu yard selotip dan benang, 1 marshmallow, 18 menit.", tb({ x: 0.6, y: 6.25, w: 12, h: 0.4, fontSize: 12, color: C.accent5 }));

  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game 2" });
  s.addText([{ text: "Game 2. ", options: { color: C.accent2 } }, { text: "Aturan (layar)" }], { placeholder: "title" });
  const aturan2 = [
    "Waktu membangun 18 menit.",
    "Menara berdiri sendiri. Tidak ditempel ke meja dan tidak digantung.",
    "Marshmallow utuh berada di puncak menara.",
    "Spageti, selotip, dan benang boleh dipatahkan atau dipotong.",
    "Tulis target tinggi di papan skor sebelum waktu dimulai.",
    "Saat waktu habis, semua tangan lepas dari menara.",
  ];
  aturan2.forEach((t, i) => numCard(s, i + 1, 0.6 + (i % 3) * 4.12, 1.4 + Math.floor(i / 3) * 2.65, 3.9, 2.4, t, C.accent2, 18));
  s.addNotes("Trainer mengumumkan sisa waktu 9, 5, dan 1 menit. Fasilitator tidak membantu kelompok. Musik diputar selama 18 menit.");

  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game 2" });
  s.addText([{ text: "Game 2. ", options: { color: C.accent2 } }, { text: "Cara Mengukur" }], { placeholder: "title" });
  picture(s, "game2-cara-mengukur-menara.png", 0.6, 1.35, 5.3, 5.3, "Contoh menara dan cara mengukur tinggi");
  ["Trainer mengumumkan waktu habis. Semua tangan lepas dari menara.", "Tunggu 5 detik. Menara harus tetap berdiri.", "Co-fasilitator mengukur dari permukaan meja sampai puncak marshmallow dengan meteran.", "Hasil dicatat di papan skor, di sebelah target. Menara roboh dicatat 0 cm."].forEach((t, i) => {
    numCard(s, i + 1, 6.4, 1.4 + i * 1.32, 6.35, 1.15, t, C.accent2, 16);
  });

  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Game 2" });
  s.addText([{ text: "Game 2. ", options: { color: C.accent2 } }, { text: "Pembahasan (layar)" }], { placeholder: "title" });
  s.addShape(pres.ShapeType.roundRect, { x: 0.6, y: 1.4, w: 4.4, h: 4.8, rectRadius: 0.12, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: "Temuan Wujec" });
  s.addText([{ text: "Temuan Tom Wujec", options: { bold: true, fontSize: 18, breakLine: true, paraSpaceAfter: 8 } }, { text: "Kelompok yang memasang marshmallow sejak awal dan mencoba berkali-kali cenderung lebih berhasil daripada kelompok yang merencanakan lama lalu memasang marshmallow di detik terakhir.", options: { fontSize: 16 } }], tb({ x: 0.9, y: 1.7, w: 3.8, h: 4.2, color: C.background1 }));
  ["Kapan kelompok Anda pertama kali mencoba marshmallow di puncak?", "Saat menara roboh, kalimat apa yang pertama muncul?", "Berapa selisih target dan hasil? Bagian mana dari selisih itu yang ada di kendali kelompok?"].forEach((q, i) => {
    numCard(s, i + 1, 5.3, 1.4 + i * 1.65, 7.45, 1.45, q, C.accent2, 18);
  });

  // ---- Papan skor
  pres.addSection({ title: "Papan skor dan bahan cetak" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Papan skor dan bahan cetak" });
  s.addText("Papan Skor (layar atau salin ke flipchart)", { placeholder: "title" });
  const H2 = { fill: { color: "15908F" }, color: "FFFFFF", bold: true, fontSize: 12, align: "center", valign: "middle" };
  const skor = [["Meja", "Nama kelompok", "Game 1", "Kartu kasus", "Target (cm)", "Hasil (cm)", "Game 2", "Bonus target", "Total"].map((t) => ({ text: t, options: H2 }))];
  for (let i = 1; i <= 8; i++) skor.push([{ text: String(i), options: { bold: true, align: "center", fill: { color: "D7ECEC" } } }, ...Array(8).fill(0).map((_, j) => ({ text: "", options: { fill: { color: j === 7 ? "FCE8D8" : (i % 2 ? "FFFFFF" : "F2F8F9") } } }))]);
  s.addTable(skor, { x: 0.6, y: 1.3, w: 12.1, colW: [0.8, 3.0, 1.1, 1.2, 1.2, 1.2, 1.1, 1.3, 1.2], rowH: [0.55, ...Array(8).fill(0.5)], fontFace: "Arial", fontSize: 13, color: "1D1D1F", border: { type: "solid", pt: 0.75, color: "C9D2DE" } });
  s.addText("Poin. Game 1: peringkat 1, 2, 3 mendapat 30, 20, 10. Kartu kasus lengkap: 10. Game 2: menara tertinggi peringkat 1, 2, 3 mendapat 50, 30, 20. Bonus target: 20 poin untuk hasil paling dekat ke target.", tb({ x: 0.6, y: 6.0, w: 12.1, h: 0.7, fontSize: 13, color: C.accent5 }));

  // ---- Kartu kasus (cetak)
  KASUS.forEach((k, i) => {
    const sl = pres.addSlide({ masterName: "CETAK", sectionTitle: "Papan skor dan bahan cetak" });
    sl.addText(`KARTU KASUS ${i + 1}`, { shape: pres.ShapeType.roundRect, rectRadius: 0.1, x: 0.6, y: 0.45, w: 3.0, h: 0.55, fill: { color: C.accent1 }, color: C.background1, bold: true, fontSize: 16, align: "center", valign: "middle", margin: 0, charSpacing: 2, objectName: "Label kartu" });
    sl.addText("Topik 2. Di atas garis atau di bawah garis", tb({ x: 3.9, y: 0.55, w: 8.8, h: 0.4, fontSize: 13, color: C.accent5, valign: "middle", align: "right" }));
    sl.addText(k, tb({ x: 0.6, y: 1.2, w: 12.15, h: 0.9, fontSize: 22, bold: true, color: C.text1, valign: "middle" }));
    const box = (x, y, w, h, judul, petunjuk, col) => {
      sl.addShape(pres.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.08, fill: { color: C.background1 }, line: { color: col, width: 1.5 }, objectName: judul });
      sl.addText([{ text: judul, options: { bold: true, color: col, fontSize: 15 } }, { text: `   ${petunjuk}`, options: { color: C.accent5, fontSize: 12 } }], tb({ x: x + 0.2, y: y + 0.12, w: w - 0.4, h: 0.4 }));
    };
    box(0.6, 2.3, 12.15, 1.0, "Respons di bawah garis", "kalimat yang biasa terdengar di kantor untuk kasus ini", C.accent5);
    box(0.6, 3.5, 5.97, 1.6, "See it", "keadaan apa adanya, tanpa menyalahkan", C.accent1);
    box(6.78, 3.5, 5.97, 1.6, "Own it", "bagian saya dalam masalah ini", C.accent1);
    box(0.6, 5.3, 5.97, 1.6, "Solve it", "satu atau dua jalan keluar", C.accent1);
    box(6.78, 5.3, 5.97, 1.6, "Do it", "siapa mengerjakan apa, kapan, dan lapor ke siapa", C.accent2);
  });

  // ---- Kartu komitmen (cetak, 4 per halaman)
  s = pres.addSlide({ masterName: "CETAK", sectionTitle: "Papan skor dan bahan cetak" });
  s.addShape(pres.ShapeType.line, { x: 6.667, y: 0.3, w: 0, h: 6.6, line: { color: "A0A0A0", width: 1, dashType: "dash" }, objectName: "Garis potong tegak" });
  s.addShape(pres.ShapeType.line, { x: 0.3, y: 3.6, w: 12.733, h: 0, line: { color: "A0A0A0", width: 1, dashType: "dash" }, objectName: "Garis potong datar" });
  [[0.6, 0.5], [7.0, 0.5], [0.6, 3.9], [7.0, 3.9]].forEach(([x, y], i) => {
    s.addText("KOMITMEN SAYA", tb({ x, y, w: 5.7, h: 0.4, fontSize: 16, bold: true, color: C.text2, charSpacing: 2 }));
    s.addText([
      { text: "Nama: ....................................  Divisi: ...........................", options: { breakLine: true, paraSpaceAfter: 10 } },
      { text: "Mulai tanggal ................, saya akan .................................", options: { breakLine: true, paraSpaceAfter: 10 } },
      { text: "...........................................................................................", options: { breakLine: true, paraSpaceAfter: 10 } },
      { text: "Yang ikut memantau: ...............................................", options: {} },
    ], tb({ x, y: y + 0.55, w: 5.7, h: 2.4, fontSize: 14, color: C.text1 }));
    s.addImage({ path: A("logo_color.png"), x: x + 4.55, y: y + 0.05, w: 1.15, h: 0.268, altText: "Logo Sanggabiz" });
  });

  // ---- Daftar belanja dan persiapan
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Papan skor dan bahan cetak" });
  s.addText("Daftar Belanja dan Persiapan", { placeholder: "title" });
  const H3 = { fill: { color: "15908F" }, color: "FFFFFF", bold: true, fontSize: 13, valign: "middle" };
  const belanja = [
    ["Spidol permanen besar", "10 buah", "Game 1"], ["Tali kasur atau benang wol tebal", "2 gulung", "Dipotong 1,5 m, diikat H-1"], ["Kertas flipchart", "20 lembar", "Game 1"],
    ["Spageti kering 500 gram", "2 bungkus", "Game 2"], ["Selotip kertas", "2 rol", "Dipotong 90 cm per kit"], ["Marshmallow berlabel halal", "1 bungkus", "Game 2"],
    ["Gunting dan kantong berklip", "10 dan 10", "Satu per kit"], ["Meteran gulung", "2 buah", "Pengukuran Game 2"],
    ["Kartu kasus A4 (cetak slide kartu kasus)", "16 lembar", "8 jenis, masing-masing 2"], ["Kartu komitmen (cetak slide komitmen)", "15 lembar A4", "60 kartu A6 setelah dipotong"],
    ["Name tag bernomor meja dan pulpen", "55 set", "Dari daftar peserta"], ["Hadiah kelompok pemenang", "[ISI TIM: jumlah]", "[ISI TIM: jenis hadiah]"],
  ];
  const rowsB = [["Bahan", "Jumlah", "Catatan", "PIC"].map((t) => ({ text: t, options: H3 }))];
  belanja.forEach((r, i) => {
    const bg = i % 2 ? "F2F8F9" : "FFFFFF";
    rowsB.push([...r.map((t) => ({ text: rich(t, {}), options: { fill: { color: bg } } })), { text: rich("[ISI TIM: nama]", {}), options: { fill: { color: bg } } }]);
  });
  s.addTable(rowsB, { x: 0.6, y: 1.3, w: 12.1, colW: [4.6, 2.2, 3.9, 1.4], rowH: [0.42, ...belanja.map(() => 0.42)], fontFace: "Arial", fontSize: 12, color: "1D1D1F", valign: "middle", border: { type: "solid", pt: 0.75, color: "C9D2DE" } });

  await pres.writeFile({ fileName: OUT_ASET });
  await applyTheme(OUT_ASET, THEME);
  console.log("ditulis:", OUT_ASET);
}

(async () => {
  const img = await buatGambar(path.join(ROOT, "aset-game", "gambar"));
  await deckSilabus(img);
  await deckAset(img);
})();
