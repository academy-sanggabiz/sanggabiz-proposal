const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ deviceScaleFactor: 2, viewport: { width: 1280, height: 860 } });
  await p.goto('file://' + path.join(__dirname, 'lembar.html'));
  await p.locator('#l').screenshot({ path: path.join(__dirname, 'assets', 'lembar-rencana-90-hari.png') });
  await b.close();
})();
