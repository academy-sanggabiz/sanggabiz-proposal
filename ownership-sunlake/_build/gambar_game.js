// Ilustrasi game (SVG lalu PNG) untuk deck silabus dan deck aset game.
// Dipanggil dari build_pptx.js. Hasil disimpan di ../aset-game/gambar/.
const fs = require("fs");
const path = require("path");
const sharp = require("sharp");

const TEAL = "#15908F", TEAL_D = "#0E8A8A", TEAL_L = "#D7ECEC", ORANGE = "#E8833A", INK = "#1D1D1F", MUTED = "#5C5F66";
const WOOD = "#E9D5B1", WOOD_D = "#B08D57", STRING = "#8A5A2B";
const F = "font-family='Arial, Helvetica, sans-serif'";

// ---------- Game 1: tampak atas meja, ronde 1 dan ronde 2 ----------
function panelBenang(cx, cy, ronde) {
  const n = 7, R = 235, out = [];
  out.push(`<circle cx="${cx}" cy="${cy}" r="165" fill="${WOOD}" stroke="${WOOD_D}" stroke-width="4"/>`);
  out.push(`<rect x="${cx - 105}" y="${cy - 75}" width="210" height="150" fill="#FFFFFF" stroke="#C9C9C9" stroke-width="2"/>`);
  out.push(`<path d="M${cx - 80} ${cy + 20} q 15 -45 30 0 q 15 -45 30 0 q 15 -45 30 0 q 15 -45 30 0 q 15 -45 30 0" fill="none" stroke="#9BB8B8" stroke-width="4" stroke-linecap="round"/>`);
  const pos = [...Array(n)].map((_, i) => {
    const a = -Math.PI / 2 + (i * 2 * Math.PI) / n;
    return [cx + R * Math.cos(a), cy + R * Math.sin(a), a];
  });
  // pada ronde 2, orang ke-0 menjadi pengarah dan talinya dipegang orang ke-1
  pos.forEach(([x, y], i) => {
    let tx = x, ty = y;
    if (ronde === 2 && i === 0) { tx = pos[1][0]; ty = pos[1][1]; }
    const ex = cx + (tx - cx) * 0.86, ey = cy + (ty - cy) * 0.86;
    out.push(`<line x1="${cx}" y1="${cy}" x2="${ex}" y2="${ey}" stroke="${STRING}" stroke-width="3"/>`);
  });
  out.push(`<rect x="${cx - 9}" y="${cy - 22}" width="18" height="44" rx="5" fill="${TEAL_D}" stroke="#063F3F" stroke-width="2"/>`);
  pos.forEach(([x, y, a], i) => {
    let px = x, py = y, fill = TEAL, label = String(i + 1);
    if (ronde === 2 && i === 0) { px = cx + (R + 70) * Math.cos(a); py = cy + (R + 70) * Math.sin(a); fill = ORANGE; label = "P"; }
    out.push(`<circle cx="${px}" cy="${py}" r="30" fill="${fill}" stroke="#FFFFFF" stroke-width="3"/>`);
    out.push(`<text x="${px}" y="${py + 8}" ${F} font-size="24" font-weight="bold" fill="#FFFFFF" text-anchor="middle">${label}</text>`);
  });
  if (ronde === 2) {
    out.push(`<text x="${cx + 60}" y="${cy - R - 55}" ${F} font-size="20" fill="${ORANGE}" font-weight="bold">Pengarah, tanpa tali</text>`);
    out.push(`<text x="${pos[1][0] + 40}" y="${pos[1][1] - 20}" ${F} font-size="18" fill="${INK}">Pegang 2 tali</text>`);
  }
  return out.join("\n");
}
function svgBenang() {
  const W = 1500, H = 820;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
<rect width="${W}" height="${H}" fill="#FFFFFF"/>
${panelBenang(390, 410, 1)}
${panelBenang(1110, 410, 2)}
<text x="390" y="790" ${F} font-size="30" font-weight="bold" fill="${INK}" text-anchor="middle">Ronde 1: semua boleh bicara</text>
<text x="1110" y="790" ${F} font-size="30" font-weight="bold" fill="${INK}" text-anchor="middle">Ronde 2: hanya pengarah yang bicara</text>
</svg>`;
}

// ---------- Game 2: isi kit ----------
function svgKit() {
  const W = 1400, H = 700, out = [];
  out.push(`<rect width="${W}" height="${H}" fill="#FFFFFF"/>`);
  out.push(`<rect x="30" y="30" width="${W - 60}" height="${H - 60}" rx="30" fill="none" stroke="${TEAL}" stroke-width="4" stroke-dasharray="18 12"/>`);
  for (let i = 0; i < 20; i++) {
    const y = 140 + i * 9, x = 90 + (i % 3) * 6;
    out.push(`<line x1="${x}" y1="${y}" x2="${x + 430}" y2="${y + 4}" stroke="#D9A93A" stroke-width="5" stroke-linecap="round"/>`);
  }
  out.push(`<text x="305" y="400" ${F} font-size="30" font-weight="bold" fill="${INK}" text-anchor="middle">20 batang spageti kering</text>`);
  out.push(`<circle cx="700" cy="230" r="95" fill="#F3E6C8" stroke="#C9AE74" stroke-width="5"/>`);
  out.push(`<circle cx="700" cy="230" r="48" fill="#FFFFFF" stroke="#C9AE74" stroke-width="5"/>`);
  out.push(`<text x="700" y="400" ${F} font-size="30" font-weight="bold" fill="${INK}" text-anchor="middle">Selotip kertas 90 cm</text>`);
  let d = "M 1000 230", r = 6;
  for (let t = 0; t < 34; t++) { const a = t * 0.55; r += 2.6; d += ` L ${1000 + r * Math.cos(a)} ${230 + r * Math.sin(a)}`; }
  out.push(`<path d="${d}" fill="none" stroke="${STRING}" stroke-width="4"/>`);
  out.push(`<text x="1000" y="400" ${F} font-size="30" font-weight="bold" fill="${INK}" text-anchor="middle">Benang 90 cm</text>`);
  out.push(`<rect x="560" y="470" width="110" height="90" rx="30" fill="#FFFFFF" stroke="#A9A9A9" stroke-width="5"/>`);
  out.push(`<ellipse cx="615" cy="482" rx="50" ry="12" fill="#F4F4F4" stroke="#A9A9A9" stroke-width="3"/>`);
  out.push(`<text x="700" y="530" ${F} font-size="30" font-weight="bold" fill="${INK}">1 marshmallow berlabel halal</text>`);
  out.push(`<text x="${W / 2}" y="640" ${F} font-size="24" fill="${MUTED}" text-anchor="middle">Semua bahan masuk satu kantong plastik berklip per kelompok. Siapkan 10 kit (8 kelompok dan 2 cadangan).</text>`);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${out.join("\n")}</svg>`;
}

// ---------- Game 2: contoh menara dan cara mengukur ----------
function svgMenara() {
  const W = 900, H = 900, out = [];
  out.push(`<rect width="${W}" height="${H}" fill="#FFFFFF"/>`);
  out.push(`<rect x="40" y="760" width="820" height="60" fill="${WOOD}" stroke="${WOOD_D}" stroke-width="4"/>`);
  out.push(`<text x="60" y="800" ${F} font-size="24" fill="#6B4E22">Permukaan meja</text>`);
  const S = "#D9A93A";
  const L = (x1, y1, x2, y2) => out.push(`<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${S}" stroke-width="7" stroke-linecap="round"/>`);
  L(170, 760, 330, 340); L(490, 760, 330, 340); L(330, 760, 330, 340);
  L(215, 640, 445, 640); L(260, 520, 400, 520); L(300, 420, 360, 420);
  L(330, 340, 330, 200); L(315, 340, 345, 200);
  [[330, 340], [215, 640], [445, 640], [260, 520], [400, 520], [330, 270]].forEach(([x, y]) =>
    out.push(`<rect x="${x - 14}" y="${y - 8}" width="28" height="16" fill="#F3E6C8" stroke="#C9AE74" stroke-width="2"/>`));
  out.push(`<rect x="290" y="135" width="80" height="68" rx="24" fill="#FFFFFF" stroke="#A9A9A9" stroke-width="5"/>`);
  out.push(`<text x="278" y="160" ${F} font-size="22" fill="${INK}" text-anchor="end">Marshmallow</text>`);
  out.push(`<text x="278" y="188" ${F} font-size="22" fill="${INK}" text-anchor="end">utuh di puncak</text>`);
  out.push(`<rect x="640" y="135" width="44" height="625" fill="#F6D54A" stroke="#C9A800" stroke-width="3"/>`);
  for (let y = 760, k = 0; y >= 135; y -= 31.25, k++) {
    out.push(`<line x1="640" y1="${y}" x2="${k % 2 ? 656 : 668}" y2="${y}" stroke="#5A4A00" stroke-width="2"/>`);
  }
  out.push(`<line x1="300" y1="135" x2="720" y2="135" stroke="${ORANGE}" stroke-width="3" stroke-dasharray="10 8"/>`);
  out.push(`<line x1="740" y1="150" x2="740" y2="745" stroke="${ORANGE}" stroke-width="5"/>`);
  out.push(`<polygon points="740,135 728,160 752,160" fill="${ORANGE}"/>`);
  out.push(`<polygon points="740,760 728,735 752,735" fill="${ORANGE}"/>`);
  out.push(`<text x="760" y="440" ${F} font-size="28" font-weight="bold" fill="${ORANGE}">Tinggi</text>`);
  out.push(`<text x="450" y="870" ${F} font-size="24" fill="${MUTED}" text-anchor="middle">Diukur dari permukaan meja sampai puncak marshmallow.</text>`);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${out.join("\n")}</svg>`;
}

async function buatGambar(dir) {
  fs.mkdirSync(dir, { recursive: true });
  const daftar = {
    "game1-menulis-dengan-benang.png": svgBenang(),
    "game2-isi-kit-marshmallow.png": svgKit(),
    "game2-cara-mengukur-menara.png": svgMenara(),
  };
  const hasil = {};
  for (const [nama, svg] of Object.entries(daftar)) {
    const file = path.join(dir, nama);
    await sharp(Buffer.from(svg)).png().toFile(file);
    const m = await sharp(file).metadata();
    hasil[nama] = { file, w: m.width, h: m.height };
  }
  return hasil;
}

module.exports = { buatGambar };
