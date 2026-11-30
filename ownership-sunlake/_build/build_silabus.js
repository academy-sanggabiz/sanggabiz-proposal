// Membuat silabus docx pelatihan Ownership and Responsibility 2 jam.
// Jalankan dari folder ini: NODE_PATH=$(npm root -g) node build_silabus.js
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Footer,
  AlignmentType, BorderStyle, WidthType, ShadingType, LevelFormat, VerticalAlign, TabStopType, PageNumber,
} = require("docx");

const NAVY = "0B396D", GOLD = "FFC00C", INK = "1D1D1F", MUTED = "5C5F66", LIGHT = "EEF3F9", LINE = "C9D2DE";
const FONT = "Montserrat";
const W = 9638; // lebar isi A4 dengan margin 2 cm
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
  spacing: { after: o.after ?? 110, before: o.before ?? 0, line: o.line ?? 290 }, keepNext: o.keepNext,
});
const h1 = (text, pb = false) => new Paragraph({ heading: "Heading1", children: [new TextRun({ text })], pageBreakBefore: pb, keepNext: true });
const h2 = (text) => new Paragraph({ heading: "Heading2", children: [new TextRun({ text })], keepNext: true });
const bullet = (text) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(text), spacing: { after: 70, line: 290 } });
const spacer = (n = 120) => new Paragraph({ spacing: { after: n }, children: [] });

function callout(title, lines) {
  const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ cantSplit: true, children: [new TableCell({
      width: { size: W, type: WidthType.DXA }, shading: { fill: LIGHT, type: ShadingType.CLEAR, color: "auto" },
      borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: GOLD } },
      margins: { top: 110, bottom: 110, left: 180, right: 160 },
      children: [
        new Paragraph({ spacing: { after: 50 }, children: [new TextRun({ text: title, bold: true, size: 17, color: NAVY, characterSpacing: 20 })] }),
        ...lines.map((t) => new Paragraph({ spacing: { after: 40, line: 280 }, children: runs(t, { size: 18 }) })),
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
    margins: { top: 70, bottom: 70, left: 100, right: 100 },
    children: lines.map((t) => new Paragraph({
      alignment: o.align || AlignmentType.LEFT, spacing: { after: 40, line: 260 },
      children: runs(t, { size: o.size || 17, bold: o.bold, color: o.color || INK }),
    })),
  });
}
function table(widths, header, rows, o = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const head = new TableRow({
    tableHeader: true, cantSplit: true,
    children: header.map((t, i) => cell(t, widths[i], { fill: NAVY, color: "FFFFFF", bold: true, size: 16, align: o.align && o.align[i] })),
  });
  const body = rows.map((r, ri) => {
    if (r && r.group) return new TableRow({ cantSplit: true, children: [cell(r.group, total, { fill: "DCE6F2", bold: true, span: widths.length })] });
    return new TableRow({
      cantSplit: !o.split,
      children: r.map((c, i) => {
        const obj = c && typeof c === "object" && !Array.isArray(c);
        return cell(obj ? c.text : c, widths[i], {
          fill: obj && c.bg ? c.bg : (o.firstBold && i === 0 ? LIGHT : (ri % 2 ? "F7F9FC" : undefined)),
          align: o.align && o.align[i], size: o.size, bold: (obj && c.bold) || (o.firstBold && i === 0),
        });
      }),
    });
  });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}

// ---------- data sesi ----------
// Menit dihitung dari awal acara (menit 0). Jam mulai menunggu kepastian klien.
const SESI = [
  {
    no: 1, menit: "0-10", durasi: 10, jenis: "Pembukaan", judul: "Pembukaan dan Pembentukan Kelompok",
    tujuan: "Peserta duduk di kelompok campuran level dan divisi, lalu memahami alur 2 jam, aturan main, dan papan skor.",
    materi: ["Sambutan perwakilan perusahaan [ISI TIM: nama dan jabatan]", "Tujuan dan alur pelatihan", "Aturan main: di dalam game semua anggota setara, ponsel dalam mode senyap, papan skor antarkelompok", "Nama dan yel kelompok"],
    akt: [
      "Menit 0-3: MC membuka acara, perwakilan perusahaan memberi sambutan singkat.",
      "Menit 3-5: trainer menyampaikan tujuan, alur, dan aturan main. Di dalam game, jabatan dilepas sementara.",
      "Menit 5-10: peserta sudah duduk di meja sesuai nomor pada name tag. Tiap kelompok menyepakati nama kelompok dan satu yel pendek, lalu memperkenalkannya dalam 15 detik. Co-fasilitator menulis nama kelompok di papan skor.",
    ],
    alat: "Name tag bernomor meja, papan skor di flipchart, sound system, musik pembuka",
    outS: "8 kelompok dan papan skor",
    out: "8 kelompok dengan nama dan yel, papan skor siap dipakai",
    ukur: "Semua peserta duduk di kelompoknya sebelum menit ke-5. Delapan kelompok memiliki nama dan yel.",
  },
  {
    no: 2, menit: "10-30", durasi: 20, jenis: "Teori dan diskusi", judul: "Topik 1. Responsibility, Ownership, dan Accountability",
    tujuan: "Peserta mampu menjelaskan perbedaan responsibility, ownership, dan accountability, lalu memberi satu contoh dari pekerjaannya sendiri (C2, memahami).",
    materi: [
      "Responsibility: tugas dan kewajiban yang melekat pada jabatan, biasanya tertulis di uraian tugas.",
      "Ownership: memperlakukan hasil kerja dan masalah perusahaan seperti milik sendiri, termasuk bertindak sebelum diminta.",
      "Accountability: siap menjelaskan hasil, berhasil ataupun gagal, dan menanggung akibatnya tanpa mencari kambing hitam.",
      "Wujud ownership per level. Staf: menuntaskan tugas dan melapor masalah sejak awal. Supervisor dan manajer: memastikan setiap tugas tim punya satu pemilik. Owner dan pimpinan: memberi contoh dan memberi ruang bagi tim untuk mengambil keputusan.",
      "Tanda ownership belum muncul: \"itu bukan tugas saya\", menunggu perintah, saling melempar masalah.",
    ],
    akt: [
      "Menit 0-3: trainer meminta peserta berdiri bila minggu ini pernah mendengar kalimat \"itu bukan tugas saya\" di tempat kerja, lalu tetap berdiri bila pernah mengucapkannya sendiri. Peserta duduk kembali.",
      "Menit 3-13: trainer memaparkan tiga istilah dengan satu kejadian yang dilihat dari tiga sisi. Contoh: lampu ruang rapat mati. Responsibility: teknisi memperbaikinya. Ownership: siapa pun yang melihat segera melapor dan memastikan rapat tetap berjalan. Accountability: penanggung jawab fasilitas menjelaskan mengapa lampu belum diganti dan kapan selesai. Lalu trainer menampilkan wujud ownership per level.",
      "Menit 13-20: peserta berpasangan dengan orang di sebelahnya yang berbeda level. Masing-masing bercerita tentang satu kejadian saat ia bertindak sebelum diminta, atau saat ia melihat masalah lalu diam. Trainer berkeliling, lalu meminta dua pasangan berbagi di depan.",
    ],
    alat: "Slide, sound system, dua mikrofon nirkabel",
    outS: "Contoh ownership per peserta",
    out: "Satu contoh ownership dari pekerjaan sendiri per peserta, diceritakan dalam pasangan",
    ukur: "Dua pasangan yang berbagi dan sedikitnya tiga pasangan yang ditanya trainer saat berkeliling dapat menyebut contohnya dan menunjuk istilah yang sesuai.",
  },
  {
    no: 3, menit: "30-50", durasi: 20, jenis: "Game dan pembahasan", judul: "Game 1. Menulis dengan Benang",
    tujuan: "Peserta mampu menganalisis pengaruh satu peran yang kendur terhadap hasil tim, berdasarkan pengalamannya di dalam game (C4, menganalisis).",
    materi: [
      "Aturan: satu spidol diikat tali sebanyak anggota kelompok. Setiap orang memegang ujung tali pada panjang penuh.",
      "Ronde 1 tanpa pengarah. Ronde 2 dengan satu pengarah dari anggota paling junior.",
      "Pembahasan: tali sebagai peran, tegangan tali sebagai tanggung jawab yang dijaga bersama.",
    ],
    akt: [
      "Menit 0-3: trainer menjelaskan aturan. Tiap meja menerima satu spidol besar yang sudah diikat 6 atau 7 tali sepanjang 1,5 meter dan dua lembar kertas flipchart. Semua anggota berdiri mengelilingi meja dan memegang ujung tali. Tangan tidak boleh menyentuh spidol atau memendekkan tali. Tugas: menulis kata [ISI TIM: nama perusahaan atau kata pilihan klien].",
      "Menit 3-7: ronde 1. Semua anggota boleh bicara, tanpa pengarah.",
      "Menit 7-8: tiap kelompok menunjuk anggota dengan jabatan atau masa kerja paling junior sebagai pengarah. Pengarah melepas talinya dan rekan di sebelahnya memegang dua tali. Anggota lain tidak boleh bicara dan hanya mengikuti arahan.",
      "Menit 8-12: ronde 2 di kertas kedua.",
      "Menit 12-14: co-fasilitator memotret semua hasil. Trainer menetapkan tiga tulisan terbaik dengan tepuk tangan peserta sebagai penentu, lalu mencatat poin di papan skor.",
      "Menit 14-20: pembahasan dengan tiga pertanyaan. Apa yang terjadi saat satu tali kendur atau ditarik terlalu keras? Apa padanannya di pekerjaan kita? Apa yang kita lakukan saat rekan melepas perannya, seperti rekan yang memegang dua tali di ronde 2? Pertanyaan tambahan untuk pimpinan: bagaimana rasanya mengikuti arahan staf paling junior?",
    ],
    alat: "Spidol besar berikat tali, kertas flipchart, timer di layar, musik, ponsel atau kamera untuk foto",
    outS: "Dua tulisan per kelompok",
    out: "Dua tulisan per kelompok (ronde 1 dan 2) yang difoto, poin Game 1 di papan skor",
    ukur: "Delapan kelompok menyelesaikan dua ronde. Sedikitnya tiga kelompok menyebut kaitan game dengan pekerjaan mereka saat pembahasan.",
  },
  {
    no: 4, menit: "50-70", durasi: 20, jenis: "Teori dan latihan kasus", judul: "Topik 2. Di Atas Garis atau di Bawah Garis",
    tujuan: "Peserta mampu menerapkan empat langkah di atas garis pada satu kasus kerja (C3, menerapkan).",
    materi: [
      "Garis tanggung jawab dari buku The Oz Principle [1]. Di bawah garis, orang menyangkal, menunggu, menyalahkan, dan berkata \"bukan tugas saya\". Di atas garis, orang mengambil langkah.",
      "Empat langkah di atas garis. See it: melihat dan mengakui keadaan apa adanya. Own it: mengakui bagian saya dalam masalah itu. Solve it: mencari jalan keluar. Do it: mengerjakan, lalu melapor.",
      "Profesionalisme sebagai bukti ownership: tepat waktu, menepati janji, bicara dengan data, dan melapor kesalahan sejak awal.",
      "Kalimat pengganti. \"Bukan tugas saya\" diganti \"Saya cek siapa yang menangani, lalu saya kabari.\" \"Dia yang salah\" diganti \"Bagian yang bisa saya perbaiki adalah ...\"",
    ],
    akt: [
      "Menit 0-8: trainer memaparkan garis tanggung jawab dan empat langkah, lalu mengerjakan satu contoh kasus bersama peserta.",
      "Menit 8-16: tiap meja menerima satu kartu kasus yang berbeda (Lampiran A). Kelompok menulis respons di bawah garis yang biasa terdengar, lalu mengisi empat langkah di atas garis pada kartu.",
      "Menit 16-20: dua kelompok membacakan kartunya. Trainer menegaskan langkah yang paling sering terlewat, biasanya Own it. Kartu yang terisi lengkap mendapat poin di papan skor.",
    ],
    alat: "Slide, kartu kasus ukuran A4 (8 jenis), spidol, papan skor",
    outS: "8 kartu kasus terisi",
    out: "8 kartu kasus yang terisi empat langkah di atas garis",
    ukur: "Sedikitnya 6 dari 8 kartu memuat keempat langkah, dan langkah Do it menyebut siapa yang mengerjakan dan kapan.",
  },
  {
    no: 5, menit: "70-105", durasi: 35, jenis: "Game dan pembahasan", judul: "Game 2. Marshmallow Challenge",
    tujuan: "Peserta mampu mengevaluasi selisih antara target dan hasil kelompoknya, lalu menjelaskannya tanpa menyalahkan pihak lain (C5, mengevaluasi).",
    materi: [
      "Aturan Marshmallow Challenge [2]: 20 batang spageti kering, 90 cm selotip, 90 cm benang, dan 1 marshmallow, dalam 18 menit. Menara berdiri sendiri dan marshmallow utuh di puncaknya.",
      "Target tinggi ditulis sebelum mulai sebagai komitmen kelompok.",
      "Pembahasan: kapan mencoba, siapa memegang peran apa, cara menanggapi menara yang roboh, dan cara menjelaskan selisih target dan hasil.",
    ],
    akt: [
      "Menit 0-5: trainer menjelaskan aturan. Co-fasilitator membagikan satu kantong bahan ke tiap meja. Tiap kelompok menulis target tinggi menara di papan skor sebelum waktu dimulai.",
      "Menit 5-23: kelompok membangun selama 18 menit. Timer tampil di layar dan musik diputar. Trainer mengumumkan sisa waktu 9, 5, dan 1 menit. Fasilitator tidak membantu.",
      "Menit 23-27: semua tangan lepas dari menara. Co-fasilitator mengukur tinggi dari permukaan meja sampai puncak marshmallow dengan meteran, lalu mencatatnya di papan skor di sebelah target. Menara yang roboh dicatat 0 cm.",
      "Menit 27-35: pembahasan. Trainer menyampaikan temuan Wujec [2]: kelompok yang memasang marshmallow sejak awal dan mencoba berkali-kali cenderung lebih berhasil daripada kelompok yang merencanakan lama lalu memasang marshmallow di detik terakhir. Pertanyaan: kapan kelompok Anda pertama kali mencoba marshmallow di puncak? Saat menara roboh, kalimat apa yang pertama muncul? Berapa selisih target dan hasil, dan bagian mana dari selisih itu yang ada di kendali kelompok?",
    ],
    alat: "Kantong bahan per kelompok, meteran gulung, timer di layar, musik, papan skor",
    outS: "Menara, target, dan hasil",
    out: "Menara dan catatan target serta hasil tiap kelompok di papan skor (difoto), poin Game 2",
    ukur: "Delapan kelompok mencatat target dan hasil. Sedikitnya empat kelompok menyebut satu penyebab selisih yang ada di kendali mereka sendiri, di luar alasan bahan atau waktu.",
  },
  {
    no: 6, menit: "105-120", durasi: 15, jenis: "Penutup", judul: "Komitmen Pribadi dan Penutup",
    tujuan: "Peserta mampu menyusun satu komitmen tindakan yang spesifik, bertenggat, dan punya orang yang ikut memantau (C6, mencipta).",
    materi: [
      "Rangkuman empat langkah di atas garis dan pelajaran dari dua game",
      "Format komitmen (Lampiran B): \"Mulai tanggal ..., saya akan ... Yang ikut memantau: ...\"",
      "Pengumuman pemenang papan skor",
      "Survei kepuasan",
    ],
    akt: [
      "Menit 0-2: trainer merangkum dua topik dan dua game dalam satu slide.",
      "Menit 2-7: setiap peserta menulis kartu komitmen, lalu memotretnya dengan ponsel.",
      "Menit 7-11: tiga peserta dari level berbeda membacakan komitmennya, dimulai dari owner atau pimpinan tertinggi yang hadir.",
      "Menit 11-13: pengumuman kelompok pemenang dan penyerahan hadiah [ISI TIM: jenis hadiah dan siapa yang menyediakan].",
      "Menit 13-15: peserta mengisi survei lewat kode QR di layar, lalu foto bersama. Co-fasilitator mengumpulkan kartu komitmen.",
    ],
    alat: "Kartu komitmen, pulpen, slide kode QR survei, hadiah kelompok",
    outS: "Kartu komitmen dan survei",
    out: "Kartu komitmen setiap peserta (kartu asli dikumpulkan, foto disimpan peserta), hasil survei",
    ukur: "Sedikitnya 90 persen peserta menyerahkan kartu yang memuat tindakan, tanggal, dan nama pemantau. Rata-rata kepuasan minimal 4 dari 5.",
  },
];

function sesiTabel(s) {
  const wL = 2000, wR = W - wL;
  const row = (label, content) => new TableRow({ cantSplit: false, children: [
    cell(label, wL, { fill: LIGHT, bold: true }),
    cell(content, wR),
  ] });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [wL, wR],
    rows: [
      new TableRow({ cantSplit: true, tableHeader: true, children: [
        cell(`Sesi ${s.no}`, wL, { fill: NAVY, color: "FFFFFF", bold: true }),
        cell(`${s.judul}  |  menit ${s.menit}  |  ${s.durasi} menit  |  ${s.jenis}`, wR, { fill: NAVY, color: "FFFFFF", bold: true }),
      ] }),
      row("Tujuan pembelajaran", s.tujuan),
      row("Outline materi", s.materi.map((t, i) => `${i + 1}. ${t}`)),
      row("Aktivitas", s.akt),
      row("Alat dan media", s.alat),
      row("Output", s.out),
      row("Ukuran keberhasilan", s.ukur),
    ],
  });
}

// ---------- isi ----------
const judul = [
  new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ children: [new TableCell({
      width: { size: W, type: WidthType.DXA }, shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" },
      borders: { top: thin, bottom: { style: BorderStyle.SINGLE, size: 24, color: GOLD }, left: thin, right: thin },
      margins: { top: 300, bottom: 300, left: 400, right: 400 },
      children: [
        new Paragraph({ spacing: { after: 300 }, children: [new ImageRun({ type: "png", data: fs.readFileSync(A("logo_white.png")), transformation: { width: 130, height: 35 } })] }),
        new Paragraph({ spacing: { after: 100 }, children: [new TextRun({ text: "SILABUS PELATIHAN", font: FONT, bold: true, size: 18, color: GOLD, characterSpacing: 60 })] }),
        new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text: "Ownership and Responsibility di Tempat Kerja", font: FONT, bold: true, size: 40, color: "FFFFFF" })] }),
        new Paragraph({ children: [new TextRun({ text: "Pelatihan 2 jam dengan dua game character building, untuk staf sampai owner", font: FONT, size: 20, color: "DCE6F2" })] }),
      ],
    })] })],
  }),
  spacer(200),
];

const bab1 = [
  h1("1. Gambaran Pelatihan"),
  table([2600, 7038], ["Butir", "Keterangan"], [
    ["Klien", "[ISI TIM: nama perusahaan klien]"],
    ["Tema", "Ownership and Responsibility. Unsur profesionalisme masuk di Topik 2. Bila klien memilih tema Ethics and Professionalism, lihat bagian 9."],
    ["Durasi", "120 menit tatap muka, tanpa jeda"],
    ["Waktu", "Akhir Desember 2026 [ISI TIM: tanggal dan jam mulai]"],
    ["Tempat", "Hotel Sunlake, Sunter, Jakarta Utara [ISI TIM: nama ruang]"],
    ["Peserta", "Sekitar 50 orang, level staf sampai owner, dibagi ke 8 kelompok berisi 6 sampai 7 orang"],
    ["Bentuk", "Luring. Sekitar 40 menit teori dan latihan kasus, 55 menit game beserta pembahasannya, dan 25 menit pembukaan dan komitmen"],
    ["Tim Sanggabiz", "1 trainer utama dan 1 co-fasilitator"],
  ], { firstBold: true }),
];

const bab2 = [
  h1("2. Tujuan Pelatihan"),
  p("Setelah 2 jam, peserta dari semua level memakai bahasa yang sama tentang tanggung jawab, mengalami sendiri lewat game apa akibatnya bila satu peran kendur, dan pulang membawa satu komitmen tindakan yang tertulis."),
  p("Tujuan khusus. Peserta mampu:", { after: 60 }),
  bullet("menjelaskan perbedaan responsibility, ownership, dan accountability dengan contoh dari pekerjaannya (C2, Topik 1)"),
  bullet("menganalisis pengaruh satu peran yang kendur terhadap hasil tim (C4, Game 1)"),
  bullet("menerapkan empat langkah di atas garis pada satu kasus kerja (C3, Topik 2)"),
  bullet("mengevaluasi selisih target dan hasil kelompok tanpa menyalahkan pihak lain (C5, Game 2)"),
  bullet("menyusun satu komitmen tindakan yang spesifik, bertenggat, dan dipantau rekan (C6, Penutup)"),
  p("Kode C2 sampai C6 adalah jenjang Taksonomi Bloom revisi [4]: memahami, menerapkan, menganalisis, mengevaluasi, dan mencipta.", { before: 80, run: { size: 17, color: MUTED } }),
];

const bab3 = [
  h1("3. Pendekatan"),
  table([2600, 7038], ["Pendekatan", "Dipakai di"], [
    ["Andragogi [3]", "Peserta dewasa belajar dari pengalaman. Setiap game diikuti pembahasan tiga pertanyaan: apa yang terjadi, apa padanannya di pekerjaan, dan apa yang akan dilakukan berbeda. Trainer berperan sebagai fasilitator."],
    ["Taksonomi Bloom revisi [4]", "Rumusan tujuan tiap sesi, berjenjang dari memahami (C2) sampai mencipta (C6)."],
    ["Kirkpatrick level 1 dan 2 [5]", "Evaluasi: survei kepuasan dan penilaian kartu kasus serta kartu komitmen (bagian 7)."],
  ], { firstBold: true }),
  h2("3.1 Pemetaan awal dan susunan kelompok"),
  p("Waktu 2 jam tidak cukup untuk pemetaan awal terpisah. Pemetaan dilakukan lewat daftar peserta:"),
  bullet("Klien mengirim daftar peserta (nama, jabatan, divisi) paling lambat 5 hari kerja sebelum acara."),
  bullet("Kami menyusun 8 kelompok yang masing-masing berisi campuran level dan divisi. Owner dan pimpinan ditempatkan di kelompok yang berbeda, dan sebisa mungkin tidak satu meja dengan bawahan langsungnya."),
  bullet("Nomor meja dicetak di name tag, sehingga peserta langsung duduk di kelompoknya saat registrasi."),
  bullet("Trainer berbicara sekitar 15 menit dengan owner atau pimpinan tertinggi sebelum acara. Di dalam game beliau menjadi anggota biasa, dan di sesi penutup beliau membacakan komitmen pertama sebagai contoh."),
  h2("3.2 Papan skor"),
  p("Papan skor di flipchart menjaga semangat dari awal sampai akhir. Kelompok dengan poin tertinggi menerima hadiah di sesi penutup."),
  table([3200, 6438], ["Kegiatan", "Poin"], [
    ["Game 1. Menulis dengan Benang", "Peringkat 1, 2, dan 3 mendapat 30, 20, dan 10 poin"],
    ["Topik 2. Kartu kasus", "Kartu dengan empat langkah lengkap mendapat 10 poin"],
    ["Game 2. Marshmallow Challenge", "Menara tertinggi peringkat 1, 2, dan 3 mendapat 50, 30, dan 20 poin. Kelompok dengan hasil paling dekat ke targetnya mendapat tambahan 20 poin"],
  ], { firstBold: true }),
  p("Tambahan poin untuk hasil paling dekat ke target membuat kelompok berhati-hati saat berjanji dan berusaha menepatinya, sesuai inti accountability.", { before: 80, run: { size: 17, color: MUTED } }),
];

const bab4 = [
  h1("4. Ringkasan Sesi", true),
  table([900, 1000, 3700, 1600, 2438], ["Menit", "Durasi", "Sesi", "Jenis", "Output utama"], [
    ...SESI.map((s) => [s.menit, `${s.durasi} menit`, `${s.no}. ${s.judul}`, s.jenis, s.outS]),
    [{ text: "Total", bold: true, bg: "F2F5FA" }, { text: "120 menit", bold: true, bg: "F2F5FA" }, { text: "6 sesi: 2 topik, 2 game, pembukaan, dan penutup", bold: true, bg: "F2F5FA" }, { text: "", bg: "F2F5FA" }, { text: "", bg: "F2F5FA" }],
  ], { size: 16 }),
  p("Konsumsi dan registrasi berlangsung di luar 120 menit ini [ISI TIM: jadwal registrasi dan konsumsi dari klien atau hotel].", { before: 100, run: { size: 17, color: MUTED } }),
];

const bab5 = [
  h1("5. Rincian per Sesi", true),
  p("Setiap sesi memuat tujuan, outline materi, aktivitas per menit, alat, output, dan ukuran keberhasilan. Menit di kolom aktivitas dihitung dari awal sesi itu."),
  ...SESI.flatMap((s) => [sesiTabel(s), spacer(200)]),
];

const bab6 = [
  h1("6. Bahan Game dan Perlengkapan"),
  p("Jumlah dihitung untuk 8 kelompok ditambah 2 set cadangan."),
  table([3000, 3600, 3038], ["Bahan", "Per kelompok", "Total"], [
    { group: "Game 1. Menulis dengan Benang" },
    ["Spidol permanen besar", "1 buah", "10 buah"],
    ["Tali kasur atau benang wol tebal", "6 sampai 7 utas, masing-masing 1,5 meter, diikat ke spidol sebelum acara", "2 gulung"],
    ["Kertas flipchart", "2 lembar", "20 lembar"],
    { group: "Game 2. Marshmallow Challenge" },
    ["Spageti kering", "20 batang", "2 bungkus 500 gram, sisanya cadangan bila patah"],
    ["Selotip kertas (masking tape)", "90 cm", "2 rol"],
    ["Benang", "90 cm", "Dari gulungan Game 1"],
    ["Marshmallow berlabel halal", "1 buah", "1 bungkus"],
    ["Gunting", "1 buah", "10 buah"],
    ["Kantong plastik berklip untuk kit", "1 buah", "10 buah"],
    ["Meteran gulung", "", "2 buah"],
    { group: "Umum" },
    ["Kartu kasus A4, 8 jenis (Lampiran A)", "1 kartu", "8 kartu dan 8 cadangan"],
    ["Kartu komitmen (Lampiran B)", "", "60 lembar"],
    ["Name tag bernomor meja dan pulpen", "", "55 set"],
    ["Papan skor: flipchart dan stand", "", "1 set"],
    ["Hadiah kelompok pemenang", "", "[ISI TIM: jenis dan jumlah]"],
  ], { firstBold: true }),
  h2("6.1 Ruang dan peralatan dari hotel"),
  bullet("Susunan round table: 8 meja bundar, 6 sampai 7 kursi per meja. Jarak antarmeja cukup agar peserta bisa berdiri mengelilingi meja saat Game 1."),
  bullet("Area depan untuk trainer, satu meja perlengkapan di belakang, dan satu stand flipchart untuk papan skor."),
  bullet("Proyektor dan layar, sound system dengan pemutar musik, dan dua mikrofon nirkabel."),
  bullet("[ISI TIM: nama ruang di Hotel Sunlake dan konfirmasi susunan round table untuk 50 orang]"),
  h2("6.2 Catatan keselamatan dan kebersihan"),
  bullet("Spageti mudah patah dan meninggalkan remah. Co-fasilitator membawa kantong sampah untuk tiap meja."),
  bullet("Marshmallow tidak untuk dimakan selama game. Kami memakai marshmallow berlabel halal."),
  bullet("Tali dipotong dan diikat sehari sebelum acara supaya Game 1 bisa langsung dimulai."),
];

const bab7 = [
  h1("7. Evaluasi"),
  table([2300, 3900, 3438], ["Level Kirkpatrick", "Cara", "Target"], [
    ["1. Reaksi", "Survei 5 butir lewat kode QR di akhir acara. Dua butir memakai skala 1 sampai 5 untuk menilai pemahaman diri sebelum dan sesudah pelatihan", "Rata-rata kepuasan minimal 4 dari 5"],
    ["2. Pembelajaran", "Kartu kasus dinilai dengan daftar cek empat langkah. Kartu komitmen dinilai dari tiga unsur: tindakan, tanggal, dan nama pemantau", "6 dari 8 kartu kasus lengkap. 90 persen kartu komitmen lengkap"],
    ["3. Perilaku (opsional)", "Rekap kartu komitmen diserahkan kepada HR atau pimpinan. HR dapat menanyakan kembali komitmen itu 30 hari kemudian", "Ditentukan bersama klien bila opsi ini diambil"],
  ], { firstBold: true }),
];

const bab8 = [
  h1("8. Hasil yang Dibawa Pulang"),
  table([3700, 2600, 3338], ["Hasil", "Dihasilkan di", "Bentuk"], [
    ["Contoh ownership dari pekerjaan sendiri", "Sesi 2, Topik 1", "Cerita dalam pasangan"],
    ["Tulisan kelompok ronde 1 dan 2", "Sesi 3, Game 1", "Kertas flipchart dan foto"],
    ["Kartu kasus dengan empat langkah di atas garis", "Sesi 4, Topik 2", "8 kartu terisi"],
    ["Menara dan catatan target serta hasil", "Sesi 5, Game 2", "Foto papan skor"],
    ["Kartu komitmen pribadi", "Sesi 6, Penutup", "Kartu asli dan foto di ponsel peserta"],
    ["Laporan singkat: rekap komitmen, hasil survei, foto kegiatan", "Disusun Sanggabiz setelah acara", "PDF, dikirim paling lambat 3 hari kerja setelah acara"],
  ], { firstBold: true }),
];

const bab9 = [
  h1("9. Alternatif Tema: Ethics and Professionalism", true),
  p("Bila klien memilih tema ini, alur 120 menit, dua game, dan papan skor tetap sama. Yang berubah adalah isi dua topik dan pertanyaan pembahasan game."),
  table([2200, 3700, 3738], ["Sesi", "Tema Ownership and Responsibility", "Diganti dengan, untuk Ethics and Professionalism"], [
    ["Topik 1 (20 menit)", "Responsibility, ownership, dan accountability", "Etika dan profesionalisme di tempat kerja: kejujuran, kerahasiaan data, konflik kepentingan, tepat waktu, dan cara berkomunikasi. Aktivitas kuis kartu: trainer membacakan 6 situasi (misalnya menerima hadiah dari vendor, membagikan foto dokumen internal ke grup keluarga), peserta mengangkat kartu hijau, kuning, atau merah"],
    ["Game 1, pembahasan", "Peran yang kendur dan rekan yang menutupinya", "Menjaga aturan main saat tidak diawasi. Siapa yang tergoda memendekkan tali?"],
    ["Topik 2 (20 menit)", "Di atas garis atau di bawah garis", "Tiga pertanyaan uji etika dari Blanchard dan Peale [6]: apakah sesuai hukum dan aturan perusahaan, apakah adil bagi semua pihak, dan apakah saya tetap nyaman bila keputusan ini diketahui keluarga atau atasan. Latihan kasus memakai kartu dilema etika"],
    ["Game 2, pembahasan", "Selisih target dan hasil", "Integritas di bawah tekanan waktu: apakah ada yang memegangi menara atau menambah bahan saat waktu hampir habis?"],
    ["Penutup", "Komitmen tindakan ownership", "Komitmen satu kebiasaan profesional"],
  ], { firstBold: true, size: 16 }),
  p("Bila klien punya kode etik perusahaan, kami memakainya sebagai rujukan utama Topik 1 [ISI TIM: minta salinan kode etik klien].", { before: 100 }),
];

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
const lampiranA = [
  h1("Lampiran A. Kartu Kasus Topik 2", true),
  p("Delapan kasus umum dari keseharian kantor. Setelah bidang usaha klien diketahui, kasus disesuaikan dengan pekerjaan peserta [ISI TIM: bidang usaha klien dan contoh kejadian nyata bila ada]."),
  table([700, 8938], ["No", "Kasus"], KASUS.map((k, i) => [String(i + 1), k]), { align: [AlignmentType.CENTER] }),
  h2("Isi kartu"),
  table([2600, 7038], ["Bagian kartu", "Yang ditulis kelompok"], [
    ["Kasus", "Teks kasus tercetak"],
    ["Respons di bawah garis", "Kalimat yang biasa terdengar di kantor untuk kasus ini"],
    ["See it", "Keadaan apa adanya, tanpa menyalahkan"],
    ["Own it", "Bagian saya dalam masalah ini"],
    ["Solve it", "Satu atau dua jalan keluar"],
    ["Do it", "Siapa mengerjakan apa, kapan, dan kepada siapa melapor"],
  ], { firstBold: true }),
];

const lampiranB = [
  h1("Lampiran B. Kartu Komitmen"),
  p("Ukuran A6, dicetak di kertas tebal. Isi kartu:"),
  callout("KOMITMEN SAYA", [
    "Nama: ..............................   Divisi: ..............................",
    "Mulai tanggal .............., saya akan ......................................................................",
    "Hal ini saya lakukan setiap .............................. (atau sampai tanggal ..............)",
    "Yang ikut memantau: ..............................",
  ]),
];

const RUJUKAN = [
  "Connors, R., Smith, T., dan Hickman, C. (1994). The Oz Principle: Getting Results Through Individual and Organizational Accountability. Prentice Hall. Sumber garis tanggung jawab dan empat langkah See it, Own it, Solve it, Do it.",
  "Wujec, T. (2010). Build a Tower, Build a Team. TED2010. https://www.ted.com/talks/tom_wujec_build_a_tower_build_a_team dan https://www.marshmallowchallenge.com",
  "Knowles, M. S., Holton, E. F., dan Swanson, R. A. (2005). The Adult Learner, edisi ke-6. Elsevier.",
  "Anderson, L. W., dan Krathwohl, D. R. (2001). A Taxonomy for Learning, Teaching, and Assessing: A Revision of Bloom's Taxonomy of Educational Objectives. Longman.",
  "Kirkpatrick, D. L., dan Kirkpatrick, J. D. (2006). Evaluating Training Programs: The Four Levels, edisi ke-3. Berrett-Koehler.",
  "Blanchard, K., dan Peale, N. V. (1988). The Power of Ethical Management. William Morrow. Dipakai bila klien memilih tema Ethics and Professionalism.",
];
const rujukan = [
  h1("Rujukan"),
  ...RUJUKAN.map((t, i) => new Paragraph({ spacing: { after: 70, line: 260 }, indent: { left: 420, hanging: 420 }, tabStops: [{ type: TabStopType.LEFT, position: 420 }], children: [new TextRun({ text: `[${i + 1}]\t${t}`, size: 16 })] })),
];

// ---------- dokumen ----------
const footer = new Footer({
  children: [new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 6 } },
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [
      new TextRun({ text: "Sanggabiz  |  Silabus Ownership and Responsibility  |  www.sanggabiz.com", size: 14, color: MUTED }),
      new TextRun({ text: "\t", size: 14 }),
      new TextRun({ children: ["Halaman ", PageNumber.CURRENT], size: 14, color: MUTED }),
    ],
  })],
});
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };
const doc = new Document({
  creator: "Sanggabiz", title: "Silabus Ownership and Responsibility",
  styles: {
    default: { document: { run: { font: FONT, size: 19, color: INK } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 28, bold: true, color: NAVY },
        paragraph: { spacing: { before: 280, after: 180 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: GOLD, space: 6 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 22, bold: true, color: NAVY }, paragraph: { spacing: { before: 240, after: 110 }, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 260 } } } }] },
  ] },
  sections: [{ properties: { page }, footers: { default: footer }, children: [
    ...judul, ...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...bab6, ...bab7, ...bab8, ...bab9, ...lampiranA, ...lampiranB, ...rujukan,
  ] }],
});

const out = path.join(__dirname, "..", "silabus", "v1 Silabus Ownership and Responsibility 2 Jam - Hotel Sunlake.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("ditulis:", out); });
