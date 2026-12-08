// Membuat gambar kartu saku, alur, dan PDF kartu. Jalankan: NODE_PATH=$(npm root -g) node render_aset.js
const path = require("path");
const { chromium } = require("playwright");
(async () => {
  const b = await chromium.launch();
  const pg = await b.newPage({ deviceScaleFactor: 4, viewport: { width: 900, height: 700 } });
  await pg.goto("file://" + path.join(__dirname, "kartu_saku.html"));
  await pg.evaluate(() => document.fonts.ready);
  for (const id of ["depan", "belakang"]) await pg.locator("#" + id).screenshot({ path: path.join(__dirname, "assets", `kartu-saku-${id}.png`), omitBackground: true });
  const pa = await b.newPage({ deviceScaleFactor: 3, viewport: { width: 1100, height: 400 } });
  await pa.goto("file://" + path.join(__dirname, "alur.html"));
  await pa.evaluate(() => document.fonts.ready);
  await pa.locator("#alur").screenshot({ path: path.join(__dirname, "assets", "alur.png") });
  const pp = await b.newPage();
  await pp.goto("file://" + path.join(__dirname, "kartu_saku.html"));
  await pp.addStyleTag({ content: "body{padding:0;display:block;background:#fff} .card{box-shadow:none;border-radius:0;page-break-after:always}" });
  await pp.evaluate(() => document.fonts.ready);
  await pp.pdf({ path: path.join(__dirname, "..", "aset", "Kartu Saku Orang Tua - 5 Langkah Ngobrol dengan Anak (contoh).pdf"), width: "105mm", height: "148mm", printBackground: true });
  await b.close(); console.log("selesai");
})();
