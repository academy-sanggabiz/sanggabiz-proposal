// Membuat gambar dan PDF lembar Story of Change dari story_of_change.html. Jalankan: node render_aset.js
const path = require("path");
const { chromium } = require("playwright");

(async () => {
  const html = "file://" + path.join(__dirname, "story_of_change.html");
  const browser = await chromium.launch();

  // PNG resolusi tinggi untuk ditempel di proposal
  const page = await browser.newPage({ deviceScaleFactor: 3, viewport: { width: 1200, height: 900 } });
  await page.goto(html);
  await page.evaluate(() => document.fonts.ready);
  await page.locator("#lembar").screenshot({ path: path.join(__dirname, "assets", "lembar-story-of-change.png") });

  // PDF siap cetak, A4 landscape
  const pdfPage = await browser.newPage();
  await pdfPage.goto(html);
  await pdfPage.addStyleTag({ content: "body{padding:0;background:#fff} .sheet{box-shadow:none}" });
  await pdfPage.evaluate(() => document.fonts.ready);
  await pdfPage.pdf({
    path: path.join(__dirname, "..", "aset", "Lembar Story of Change (contoh).pdf"),
    width: "297mm", height: "210mm", printBackground: true, margin: { top: 0, right: 0, bottom: 0, left: 0 },
  });
  await browser.close();
  console.log("lembar story of change selesai");
})();
