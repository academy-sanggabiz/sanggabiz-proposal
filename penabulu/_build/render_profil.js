// Membuat PDF profil tim dan portofolio dari profil_tim.html. Jalankan: node render_profil.js
const path = require("path");
const { chromium } = require("playwright");
(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage();
  await page.goto("file://" + path.join(__dirname, "profil_tim.html"));
  await page.evaluate(() => document.fonts.ready);
  await page.pdf({ path: path.join(__dirname, "..", "proposal", "Profil Tim dan Portofolio - Sanggabiz.pdf"), format: "A4", printBackground: true, preferCSSPageSize: true });
  await browser.close();
  console.log("profil tim selesai");
})();
