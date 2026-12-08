// Membuat proposal docx seminar parenting. Jalankan: NODE_PATH=$(npm root -g) node build_proposal.js
// Aset dibuat lebih dulu dengan: NODE_PATH=$(npm root -g) node render_aset.js
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Footer,
  AlignmentType, BorderStyle, WidthType, ShadingType, HeightRule, PageNumber, LevelFormat,
  VerticalAlign, TabStopType,
} = require("docx");

const NAVY = "0F2B46", TEAL = "15908F", GOLD = "FFC857", INK = "1D1D1F", MUTED = "5C6670", LINE = "C9D9DC", SOFT = "F2F8F9", TEAL_L = "D7ECEC";
const FONT = "Montserrat";
const W = 9638;
const A = (f) => path.join(__dirname, "assets", f);
const JUDUL = "Seminar Parenting untuk Wali Murid";

function runs(text, base = {}) {
  const out = []; const re = /(\[ISI TIM:[^\]]*\])|(\*\*[^*]+\*\*)/g; let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    if (m[1]) out.push(new TextRun({ text: m[1], ...base, bold: true, shading: { type: ShadingType.CLEAR, fill: "FFF200", color: "auto" }, color: INK }));
    else out.push(new TextRun({ text: m[2].slice(2, -2), ...base, bold: true }));
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const p = (t, o = {}) => new Paragraph({ children: runs(t, o.run || {}), alignment: o.align || AlignmentType.LEFT, spacing: { after: o.after ?? 120, before: o.before ?? 0, line: o.line ?? 300 }, keepNext: o.keepNext });
const h1 = (t, pb = true) => new Paragraph({ heading: "Heading1", children: [new TextRun({ text: t })], pageBreakBefore: pb, keepNext: true });
const h2 = (t) => new Paragraph({ heading: "Heading2", children: [new TextRun({ text: t })], keepNext: true });
const h3 = (t, sub) => [
  new Paragraph({ children: [new TextRun({ text: t, bold: true, size: 21, color: NAVY })], spacing: { before: 240, after: 30 }, keepNext: true }),
  ...(sub ? [new Paragraph({ children: [new TextRun({ text: sub, size: 17, color: MUTED })], spacing: { after: 90 }, keepNext: true })] : []),
];
const bullet = (t) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(t), spacing: { after: 70, line: 290 } });
const caption = (t) => new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: t, size: 17, color: INK })], spacing: { after: 200 } });
const spacer = (n = 120) => new Paragraph({ spacing: { after: n }, children: [] });
const img = (f, w, h) => new ImageRun({ type: "png", data: fs.readFileSync(A(f)), transformation: { width: w, height: h } });

const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const borders = { top: thin, bottom: thin, left: thin, right: thin };
function cell(content, width, o = {}) {
  const lines = Array.isArray(content) ? content : [content];
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, borders: o.borders || borders, columnSpan: o.span,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.pad ?? 80, bottom: o.pad ?? 80, left: 120, right: 120 },
    children: lines.map((t) => new Paragraph({ alignment: o.align || AlignmentType.LEFT, spacing: { after: 40, line: 270 }, children: runs(t, { size: o.size || 18, bold: o.bold, color: o.color || INK }) })),
  });
}
function table(widths, header, rows, o = {}) {
  const head = header ? [new TableRow({ tableHeader: true, cantSplit: true, children: header.map((t, i) => cell(t, widths[i], { fill: TEAL, color: "FFFFFF", bold: true, size: 17, align: o.alignRight && i >= o.alignRight ? AlignmentType.RIGHT : undefined })) })] : [];
  const body = rows.map((r, ri) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, widths[i], {
    fill: o.firstFill && i === 0 ? o.firstFill : (ri % 2 ? SOFT : undefined),
    bold: o.boldFirst !== false && i === 0, size: o.size, color: o.boldFirst !== false && i === 0 ? NAVY : INK,
    align: o.alignRight && i >= o.alignRight ? AlignmentType.RIGHT : undefined,
  })) }));
  return new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows: [...head, ...body] });
}
function callout(title, lines) {
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ cantSplit: true, children: [new TableCell({
    width: { size: W, type: WidthType.DXA },
    borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 36, color: GOLD } },
    shading: { fill: SOFT, type: ShadingType.CLEAR, color: "auto" }, margins: { top: 140, bottom: 140, left: 220, right: 220 },
    children: [new Paragraph({ spacing: { after: 70 }, children: [new TextRun({ text: title, bold: true, size: 19, color: NAVY })] }),
      ...lines.map((t) => new Paragraph({ spacing: { after: 50, line: 285 }, children: runs(t, { size: 18 }) }))],
  })] })] });
}
const kartu3 = (items) => { // tiga kartu angka
  const w = [3212, 3213, 3213];
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: w, rows: [new TableRow({ children: items.map(([a, b], i) => new TableCell({
    width: { size: w[i], type: WidthType.DXA }, borders: { top: { style: BorderStyle.SINGLE, size: 18, color: GOLD }, bottom: none, left: none, right: none },
    margins: { top: 120, bottom: 60, left: 120, right: 160 },
    children: [new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: a, bold: true, size: 26, color: NAVY })] }), new Paragraph({ children: [new TextRun({ text: b, size: 17, color: MUTED })] })],
  })) })] });
};

// ---------- sesi ----------
const SESI = [
  { judul: "Sesi 1. Memahami yang Sedang Dialami Anak", waktu: "09.10 - 09.35 WIB, 25 menit",
    belajar: "Apa yang biasanya sedang terjadi pada anak di usia ini, dan mengapa perilaku yang tampak menjengkelkan sering punya sebab yang bisa dipahami.",
    kegiatan: [
      "Pemateri membacakan dua situasi sehari-hari sesuai jenjang, misalnya anak menunda PR sampai malam atau remaja yang mengunci diri di kamar.",
      "Setiap wali murid menuliskan di kertas tempel, apa yang mungkin dirasakan anak pada situasi itu. Kertas ditempel di papan, lalu dibahas bersama.",
      "Pemateri menjelaskan secara singkat dengan contoh, mengapa anak di usia ini bereaksi demikian.",
    ],
    alat: "Kertas tempel, spidol, papan atau kertas plano, presentasi singkat.",
    hasil: "Setiap wali murid punya satu tebakan perasaan anak yang bisa langsung dipakai di rumah." },
  { judul: "Sesi 2. Kalimat yang Membuka Obrolan", waktu: "09.35 - 10.05 WIB, 30 menit",
    belajar: "Cara mendengarkan dan menyebut perasaan anak sebelum menasihati, dan beda antara kalimat yang menutup obrolan dengan kalimat yang membuka.",
    kegiatan: [
      "Pemateri menampilkan tiga kalimat yang sering diucapkan orang tua saat lelah, lalu peserta mengacungkan tangan bila pernah mengucapkannya.",
      "Peserta berlatih berpasangan. Satu orang berperan sebagai anak yang bercerita, satu orang sebagai orang tua yang hanya boleh mendengarkan dan menyebut perasaan. Peran bertukar setelah 5 menit.",
      "Setiap pasangan memilih satu kalimat yang menutup dan menggantinya dengan kalimat yang membuka. Beberapa hasil dibacakan di depan.",
    ],
    alat: "Kartu kalimat, pengatur waktu, kartu saku orang tua.",
    hasil: "Satu kalimat pengganti yang dibuat sendiri oleh setiap wali murid." },
  { judul: "Sesi 3. Aturan yang Hangat dan Tegas", waktu: "10.05 - 10.35 WIB, 30 menit",
    belajar: "Cara membuat aturan keluarga tentang gawai, jam tidur, dan belajar, supaya anak paham alasannya dan orang tua bisa konsisten.",
    kegiatan: [
      "Wali murid duduk dalam kelompok 5 sampai 6 orang. Setiap kelompok mendapat satu kasus sesuai jenjang, misalnya anak main gawai sampai larut malam atau anak berbohong soal nilai.",
      "Kelompok menyusun satu aturan keluarga, alasannya, dan akibat yang disepakati bersama anak. Aturan ditulis di kertas plano.",
      "Perwakilan setiap kelompok mempresentasikan aturannya selama satu menit. Pemateri memberi masukan.",
    ],
    alat: "Kertas plano, spidol, kartu kasus per jenjang, kartu saku orang tua.",
    hasil: "Satu rancangan aturan keluarga yang bisa dibawa pulang dan dibicarakan dengan anak." },
  { judul: "Sesi 4. Kapan Perlu Bantuan dan Menjaga Diri Orang Tua", waktu: "10.35 - 10.50 WIB, 15 menit",
    belajar: "Tanda-tanda anak sebaiknya dibantu guru BK atau psikolog, ke mana meminta bantuan, dan cara orang tua menjaga dirinya agar tetap sabar.",
    kegiatan: [
      "Pemateri menjelaskan tanda yang perlu diperhatikan, seperti perubahan tidur, makan, atau semangat yang berlangsung berminggu-minggu.",
      "Wali murid menuliskan di kartu saku satu hal sederhana yang akan dilakukan untuk menjaga diri minggu ini.",
      "Tanya jawab terbuka. Pertanyaan pribadi bisa ditulis di kertas dan dijawab tanpa menyebut nama.",
    ],
    alat: "Kartu saku orang tua, kotak pertanyaan tertutup, kertas catatan.",
    hasil: "Wali murid tahu tanda yang perlu diwaspadai dan siapa yang bisa dihubungi." },
];
function blokSesi(s) {
  const L = 2200, R = W - L;
  const row = (label, content) => new TableRow({ cantSplit: true, children: [cell(label, L, { fill: TEAL_L, bold: true, color: NAVY, size: 17 }), cell(content, R, { size: 18 })] });
  return [...h3(s.judul, s.waktu), new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [L, R], rows: [
    row("Yang dipelajari", s.belajar), row("Kegiatannya", s.kegiatan.map((k, i) => `${i + 1}. ${k}`)), row("Alat dan media", s.alat), row("Hasil", s.hasil)] })];
}

// ---------- isi ----------
const bab1 = [
  h1("Ringkasan Penawaran", false),
  p("Awal Januari adalah waktu ketika banyak sekolah mengumpulkan wali murid, biasanya untuk membahas hasil belajar semester sebelumnya. Kami menawarkan satu seminar parenting dua jam yang masuk ke pertemuan itu, dipandu psikolog, dengan anggaran yang ringkas untuk sekolah."),
  p("Wali murid ikut berlatih. Mereka berpasangan mengganti kalimat yang menutup obrolan dengan anak, menyusun satu aturan keluarga tentang gawai dan jam tidur, lalu pulang membawa kartu saku yang bisa langsung dipakai di rumah."),
  spacer(60),
  kartu3([["2 jam", "Dipandu psikolog, di sela pertemuan wali murid"], ["Sampai 60 wali murid", "Duduk berkelompok, ada latihan dan diskusi"], ["Rp 2.970.000 mulai", "Tiga paket, dari seminar inti sampai tindak lanjut"]]),
  spacer(160),
  h2("Yang Didapat Sekolah"),
  table([2600, 7038], null, [
    ["Untuk wali murid", "Satu kalimat baru, satu aturan keluarga, dan kartu saku orang tua untuk dibawa pulang"],
    ["Untuk sekolah", "Kegiatan yang langsung dirasakan wali murid, tanpa mengganggu jadwal belajar siswa, dan rekap kepuasan wali murid di akhir acara"],
    ["Untuk guru BK dan wali kelas", "Bahasa yang sama saat membicarakan anak dengan orang tua, serta tahu ke mana kasus yang lebih berat dirujuk"],
    ["Yang kami siapkan", "Pemateri, materi sesuai jenjang, undangan digital, kartu saku, dan rekap kepuasan"],
    ["Yang disiapkan sekolah", "Ruangan, kursi, sound system, proyektor, dan konsumsi wali murid bila ada"],
  ]),
  spacer(120),
  callout("Satu seminar tidak mengubah pola asuh dalam semalam", [
    "Yang kami targetkan lebih sederhana: setiap wali murid pulang dengan satu kalimat dan satu aturan yang bisa dicoba minggu itu. Seminar ini pendidikan umum untuk orang tua. Seminar ini bukan konseling dan bukan tes psikologi. Kasus pribadi dirujuk ke guru BK atau psikolog.",
  ]),
];

const bab2 = [
  h1("Mengapa Parenting, dan Mengapa Sekarang"),
  p("Orang tua adalah orang pertama yang melihat perubahan pada anak, dan sering kali tidak tahu harus mulai bicara dari mana. Data nasional menunjukkan kebutuhan itu nyata."),
  table([1900, 3100, 4638], ["Angka", "Yang terjadi", "Artinya untuk seminar ini"], [
    ["34,9 persen", "Remaja usia 10 sampai 17 tahun yang mengalami satu masalah kesehatan mental atau lebih dalam 12 bulan terakhir (I-NAMHS 2022)", "Bagian ini membahas tanda yang perlu diperhatikan orang tua"],
    ["2,6 persen", "Remaja dengan masalah tersebut yang mendapat dukungan layanan (I-NAMHS 2022)", "Bagian ini menjelaskan ke mana meminta bantuan, dimulai dari guru BK"],
  ], { boldFirst: true }),
  p("Sumber: Hasil Survei I-NAMHS, diumumkan UGM, 24 Oktober 2022. Ini data nasional dan bukan gambaran siswa di sekolah Bapak dan Ibu.", { run: { size: 16, color: MUTED }, before: 80 }),
  h2("Yang Ingin Diubah"),
  table([4819, 4819], ["Yang sering terjadi di rumah", "Yang dituju setelah seminar"], [
    ["Orang tua menasihati dulu, anak berhenti bercerita", "Orang tua mendengarkan dan menyebut perasaan anak, baru mengarahkan"],
    ["Aturan gawai dan jam tidur berubah-ubah mengikuti suasana hati", "Ada aturan tertulis yang disepakati dan dijelaskan alasannya"],
    ["Orang tua baru mencari bantuan setelah masalah besar", "Orang tua tahu tanda awal dan tahu ke mana meminta bantuan"],
    ["Guru dan orang tua membicarakan anak dengan bahasa berbeda", "Guru BK dan wali murid memakai bahasa yang sama"],
  ], { boldFirst: false }),
  spacer(80),
  p("Tabel ini menggambarkan kebiasaan umum. Kondisi sekolah Bapak dan Ibu bisa berbeda. Pada paket 2 dan 3, kuesioner awal membantu kami menyesuaikan contoh dengan keadaan wali murid sekolah.", { run: { size: 18, color: MUTED } }),
];

const bab3 = [
  h1("Isi Seminar"),
  p("Seminar berlangsung 120 menit. Waktu mulai bisa digeser mengikuti susunan pertemuan wali murid. Jam di bawah adalah contoh."),
  table([1900, 3300, 4438], ["Waktu (WIB)", "Kegiatan", "Yang terjadi"], [
    ["09.00 - 09.10", "Pembukaan dan pemanasan", "Setiap wali murid menuliskan satu kalimat yang paling sering diucapkan kepada anaknya. Kertas dikumpulkan sebagai bahan sesi 2"],
    ["09.10 - 09.35", "**Sesi 1.** Memahami yang sedang dialami anak", "Membaca dua situasi sehari-hari, menebak perasaan anak, penjelasan singkat pemateri"],
    ["09.35 - 10.05", "**Sesi 2.** Kalimat yang membuka obrolan", "Latihan berpasangan: satu bercerita, satu hanya mendengarkan. Mengganti kalimat yang menutup obrolan"],
    ["10.05 - 10.35", "**Sesi 3.** Aturan yang hangat dan tegas", "Kelompok menyusun satu aturan keluarga dari satu kasus, lalu mempresentasikannya"],
    ["10.35 - 10.50", "**Sesi 4.** Kapan perlu bantuan", "Tanda yang perlu diperhatikan, tempat meminta bantuan, tanya jawab"],
    ["10.50 - 11.00", "Penutup", "Setiap wali murid menulis satu kalimat yang akan dicoba minggu ini, mengisi kuesioner kepuasan, menerima kartu saku"],
  ]),
  spacer(100),
  h2("Contoh Kasus Menurut Jenjang"),
  p("Sekolah memilih jenjang yang paling dekat dengan wali muridnya. Kasus latihan di sesi 2 dan 3 disesuaikan, sedangkan alur seminarnya sama."),
  table([1700, 3969, 3969], ["Jenjang", "Contoh kasus untuk latihan", "Fokus pembahasan"], [
    ["SD", "Anak menunda PR sampai malam. Anak menangis tidak mau berangkat sekolah", "Rutinitas harian, jam tidur, dan batas waktu gawai"],
    ["SMP", "Anak mulai menutup diri dan hanya bicara lewat ponsel. Anak marah karena teman sebaya", "Emosi, pergaulan, dan media sosial"],
    ["SMA", "Anak tertekan soal nilai dan pilihan kuliah. Anak berbohong tentang tempat pergi", "Kepercayaan, tekanan nilai, dan membicarakan masa depan"],
  ]),
  new Paragraph({ heading: "Heading2", pageBreakBefore: true, children: [new TextRun({ text: "Rincian Sesi" })], keepNext: true }),
  ...SESI.flatMap(blokSesi),
  h2("Yang Dibawa Pulang Wali Murid"),
  table([4000, 5638], ["Hasil", "Dihasilkan di"], [
    ["Satu kalimat pengganti yang dibuat sendiri", "Sesi 2"],
    ["Satu rancangan aturan keluarga tentang gawai, tidur, atau belajar", "Sesi 3"],
    ["Satu hal sederhana untuk menjaga diri minggu ini", "Sesi 4"],
    ["Kartu saku orang tua, dua sisi, ukuran A6", "Penutup"],
  ]),
];

const bab4 = [
  h1("Contoh Alat yang Dibawa Pulang: Kartu Saku Orang Tua"),
  p("Setiap wali murid menerima satu kartu saku berukuran A6 yang bisa ditempel di pintu kulkas atau diselipkan di dompet. Sisi depan memuat lima langkah ngobrol dengan anak beserta contoh kalimat. Sisi belakang memuat contoh pengganti kalimat yang menutup obrolan, tiga pegangan aturan keluarga, tanda kapan perlu bantuan, dan tempat menulis satu kalimat yang akan dicoba.", { keepNext: true }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [4819, 4819], rows: [new TableRow({ cantSplit: true, children: ["kartu-saku-depan.png", "kartu-saku-belakang.png"].map((f) => new TableCell({
    width: { size: 4819, type: WidthType.DXA }, borders: { top: none, bottom: none, left: none, right: none },
    shading: { fill: "E9EDF2", type: ShadingType.CLEAR, color: "auto" }, margins: { top: 160, bottom: 160, left: 100, right: 100 },
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [img(f, 286, 403)] })],
  })) })] }),
  caption("Gambar 1. Contoh kartu saku orang tua, sisi depan dan sisi belakang"),
  table([2400, 7238], null, [
    ["Apa ini", "Pegangan singkat yang dipakai wali murid setelah seminar, supaya isi seminar tidak hilang begitu sampai di rumah"],
    ["Catatan", "Ini kartu contoh. Contoh kalimat disesuaikan dengan jenjang yang dipilih sekolah, dan logo sekolah bisa ditambahkan"],
    ["Dipakai di", "Sesi 2 untuk latihan kalimat, sesi 3 sebagai pegangan aturan, dan penutup untuk menulis komitmen"],
  ]),
];

const bab5 = [
  h1("Cara Kerja, Pemateri, dan Kebutuhan Sekolah"),
  h2("Alur Program"),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [img("alur.png", 600, 109)] }),
  caption("Gambar 2. Alur seminar dari persiapan sampai setelah acara"),
  h2("Pemateri"),
  p("Seminar dipandu psikolog berizin praktik yang berpengalaman mendampingi anak usia sekolah dan keluarganya. Pemateri kami pilih di kota sekolah atau dekat dengannya, supaya tidak ada biaya perjalanan yang dibebankan ke sekolah."),
  table([3000, 6638], ["Pemateri", ""], [
    ["Nama dan gelar", "[ISI TIM: nama pemateri, gelar, dan nomor izin praktik]"],
    ["Pengalaman", "[ISI TIM: dua baris profil, misalnya lama praktik dan pengalaman mengisi seminar orang tua]"],
    ["Foto", "[ISI TIM: foto pemateri]"],
  ]),
  h2("Yang Disiapkan Sekolah"),
  bullet("Ruangan yang muat untuk wali murid, dengan kursi, sound system, dan proyektor."),
  bullet("Waktu 120 menit di dalam atau di sekitar pertemuan wali murid."),
  bullet("Satu orang penghubung, biasanya guru BK atau wali kelas, untuk mengatur tanggal dan membagikan undangan digital."),
  bullet("Konsumsi wali murid bila sekolah ingin menyediakannya. Konsumsi tidak termasuk dalam paket."),
  h2("Di Luar Penawaran Ini"),
  bullet("Konseling pribadi untuk satu keluarga atau tes psikologi untuk siswa."),
  bullet("Biaya perjalanan pemateri bila sekolah berada jauh dari kota pemateri. Biaya ini dibicarakan lebih dulu."),
  bullet("Pencetakan kartu saku di atas 60 wali murid. Tambahan kartu Rp 5.500 per orang, sudah termasuk fee."),
];

// ---------- anggaran ----------
const rp = (n) => n.toLocaleString("id-ID");
const BARIS = [
  { tahap: "Tahap 1. Persiapan dan undangan" },
  { u: "Penyesuaian materi sesuai jenjang dan undangan digital untuk wali murid (1 paket × Rp 300.000)", v: [300000, 300000, 300000] },
  { u: "Kuesioner awal wali murid lewat formulir daring dan bacaan hasilnya untuk pemateri (1 paket × Rp 300.000)", v: [0, 300000, 300000] },
  { tahap: "Tahap 2. Hari pelaksanaan" },
  { u: "Pemateri psikolog (2 jam × Rp 800.000)", v: [1600000, 1600000, 1600000] },
  { u: "Fasilitator kelompok (1 orang × Rp 400.000)", v: [0, 400000, 400000] },
  { u: "Kartu saku orang tua, cetak A6 dua sisi (60 buah × Rp 5.000)", v: [300000, 300000, 300000] },
  { u: "Transport lokal tim dan kebutuhan hari pelaksanaan (1 paket × Rp 300.000)", v: [300000, 300000, 300000] },
  { tahap: "Tahap 3. Evaluasi dan tindak lanjut" },
  { u: "Kuesioner kepuasan wali murid dan rekap satu halaman (1 paket × Rp 200.000)", v: [200000, 200000, 200000] },
  { u: "Tanya jawab lanjutan online dengan psikolog (1 jam × Rp 800.000)", v: [0, 0, 800000] },
  { u: "Ringkasan hasil dan rekomendasi untuk sekolah, 2 halaman (1 paket × Rp 300.000)", v: [0, 0, 300000] },
];
const D = [0, 1, 2].map((i) => BARIS.reduce((s, b) => s + (b.v ? b.v[i] : 0), 0));
const FEE = D.map((d) => Math.round(d * 0.1));
const TOT = D.map((d, i) => d + FEE[i]);
if (TOT.join() !== "2970000,3740000,4950000") throw new Error("Total berubah: " + TOT.join());
function tabelAnggaran() {
  const w = [4838, 1600, 1600, 1600];
  const rows = [new TableRow({ tableHeader: true, cantSplit: true, children: ["Komponen", "Paket 1 Seminar Inti", "Paket 2 Seminar dan Kelompok", "Paket 3 Seminar dan Tindak Lanjut"].map((t, i) => cell(t, w[i], { fill: TEAL, color: "FFFFFF", bold: true, size: 16, align: i ? AlignmentType.RIGHT : undefined })) })];
  for (const b of BARIS) {
    if (b.tahap) rows.push(new TableRow({ cantSplit: true, children: [cell(b.tahap, W, { span: 4, fill: TEAL_L, bold: true, color: NAVY, size: 17 })] }));
    else rows.push(new TableRow({ cantSplit: true, children: [cell(b.u, w[0], { size: 16 }), ...b.v.map((x, i) => cell(x ? rp(x) : "-", w[i + 1], { size: 17, align: AlignmentType.RIGHT }))] }));
  }
  const tot = (label, arr, o = {}) => new TableRow({ cantSplit: true, children: [cell(label, w[0], { bold: true, size: 17, fill: o.fill, color: o.color || NAVY }), ...arr.map((x, i) => cell("Rp " + rp(x), w[i + 1], { bold: true, size: 17, align: AlignmentType.RIGHT, fill: o.fill, color: o.color || NAVY }))] });
  rows.push(tot("Biaya langsung", D, { fill: SOFT }), tot("Fee 10 persen dari biaya langsung", FEE, { fill: SOFT }), tot("Total per sekolah", TOT, { fill: NAVY, color: "FFFFFF" }));
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: w, rows });
}
const bab6 = [
  h1("Tiga Paket dan Anggaran"),
  p("Sekolah memilih satu paket sesuai pagu dan kebutuhan. Seluruh paket sudah berisi seminar dua jam dengan psikolog dan kartu saku untuk sampai 60 wali murid."),
  table([1900, 2600, 2600, 2538], ["", "Paket 1: Seminar Inti", "Paket 2: Seminar dan Kelompok", "Paket 3: Seminar dan Tindak Lanjut"], [
    ["Harga", "Rp 2.970.000", "Rp 3.740.000", "Rp 4.950.000"],
    ["Isi", "Seminar 2 jam, kartu saku, kuesioner kepuasan", "Paket 1, ditambah kuesioner awal wali murid dan fasilitator kelompok", "Paket 2, ditambah tanya jawab online 1 jam dan ringkasan 2 halaman untuk sekolah"],
    ["Cocok untuk", "Sekolah yang ingin satu acara ringkas di pertemuan wali murid", "Sekolah dengan wali murid banyak, yang butuh latihan kelompok berjalan tertib", "Sekolah yang ingin ada kelanjutan dan bahan laporan untuk yayasan"],
  ], { size: 17 }),
  spacer(160),
  h2("Rincian Anggaran per Baris"),
  tabelAnggaran(),
  caption("Tabel 1. Rincian anggaran. Dasar hitung: sampai 60 wali murid, ruangan dan perlengkapan dari sekolah"),
  p("[ISI TIM: konfirmasi status PKP, lalu tulis \"sudah termasuk pajak\" atau tambahkan baris PPN 11 persen]", { after: 80 }),
  p("Harga berlaku untuk pelaksanaan Januari 2027. Jadwal dikunci setelah sekolah mengonfirmasi paling lambat 14 hari sebelum acara. Pembayaran dan faktur mengikuti kebijakan sekolah.", { run: { size: 18, color: MUTED } }),
];

const bab7 = [
  h1("Langkah Berikutnya", false),
  table([3200, 6438], ["Langkah", "Isi"], [
    ["1. Pilih paket dan jenjang", "Sekolah menentukan paket dan jenjang yang paling dekat dengan wali muridnya"],
    ["2. Tentukan tanggal", "Kami mencocokkan dengan pertemuan wali murid di sekolah, paling lambat 14 hari sebelum acara"],
    ["3. Undangan dan materi", "Kami mengirim undangan digital dan menyesuaikan contoh kasus. Paket 2 dan 3 memulai kuesioner awal"],
    ["4. Hari pelaksanaan", "Seminar 2 jam dan pembagian kartu saku"],
    ["5. Setelah acara", "Rekap kepuasan untuk semua paket. Paket 3 ditambah tanya jawab online dan ringkasan untuk sekolah"],
  ]),
  spacer(160),
  p("**Kontak program**: [ISI TIM: nama, jabatan, nomor WhatsApp]"),
  p("partnership@sanggabiz.com  |  WhatsApp 0877-7413-4288  |  www.sanggabiz.com", { run: { color: MUTED } }),
  h2("Rujukan"),
  p("[1] UGM, 24 Oktober 2022. Hasil Survei I-NAMHS: Satu dari Tiga Remaja Indonesia Memiliki Masalah Kesehatan Mental. https://ugm.ac.id/id/berita/23086-hasil-survei-i-namhs-satu-dari-tiga-remaja-indonesia-memiliki-masalah-kesehatan-mental", { run: { size: 16, color: MUTED } }),
];

// ---------- sampul ----------
const cover = [
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ height: { value: 12300, rule: HeightRule.EXACT }, children: [new TableCell({
    width: { size: W, type: WidthType.DXA }, shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" }, borders: { top: none, bottom: none, left: none, right: none },
    margins: { top: 500, bottom: 400, left: 560, right: 560 },
    children: [
      new Paragraph({ spacing: { after: 2400 }, children: [img("logo_white.png", 150, 30)] }),
      new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "PENAWARAN UNTUK SEKOLAH", font: FONT, bold: true, size: 20, color: GOLD, characterSpacing: 60 })] }),
      new Paragraph({ spacing: { after: 240, line: 400, lineRule: "atLeast" }, children: [new TextRun({ text: JUDUL, font: FONT, bold: true, size: 52, color: "FFFFFF" })] }),
      new Paragraph({ spacing: { after: 1800 }, border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 14 } }, children: [new TextRun({ text: "Dua jam bersama psikolog di pertemuan wali murid, pelaksanaan Januari 2027", font: FONT, size: 24, color: "DCE6F2" })] }),
      new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Disiapkan untuk Kepala Sekolah dan Pengurus", font: FONT, size: 20, color: "DCE6F2" })] }),
      new Paragraph({ spacing: { after: 360 }, children: runs("[ISI TIM: nama sekolah]", { font: FONT, size: 26 })}),
      new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Sanggabiz Academy", font: FONT, bold: true, size: 22, color: "FFFFFF" })] }),
      new Paragraph({ children: [new TextRun({ text: "Desember 2026", font: FONT, size: 22, color: "DCE6F2" })] }),
    ],
  })] })] }),
  spacer(300),
  kartu3([["Seminar 2 jam", "Di sela pertemuan wali murid"], ["Kartu saku", "Dibawa pulang setiap wali murid"], ["Mulai Rp 2.970.000", "Tiga paket per sekolah"]]),
];

const footer = new Footer({ children: [new Paragraph({
  border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } }, tabStops: [{ type: TabStopType.RIGHT, position: W }],
  children: [new TextRun({ text: "Sanggabiz Academy  |  " + JUDUL, size: 14, color: MUTED }), new TextRun({ text: "\t", size: 14 }), new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED })],
})] });

const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const doc = new Document({
  creator: "Sanggabiz", title: JUDUL,
  styles: { default: { document: { run: { font: FONT, size: 19, color: INK } } }, paragraphStyles: [
    { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 30, bold: true, color: NAVY }, paragraph: { spacing: { before: 0, after: 200 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: GOLD, space: 6 } } } },
    { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 22, bold: true, color: NAVY }, paragraph: { spacing: { before: 260, after: 110 }, outlineLevel: 1 } },
  ] },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 260 } } } }] }] },
  sections: [
    { properties: { page: { ...page, margin: { top: 700, bottom: 700, left: 1134, right: 1134 } } }, children: cover },
    { properties: { page }, footers: { default: footer }, children: [...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6, ...bab7] },
  ],
});
const out = path.join(__dirname, "..", "proposal", "v1 Proposal Seminar Parenting untuk Sekolah.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("ditulis:", out); });
