const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ deviceScaleFactor: 3 });
  await p.goto('file://' + path.join(__dirname, 'kartu_saku.html'));
  for (const id of ['depan', 'belakang'])
    await p.locator('#' + id).screenshot({ path: path.join(__dirname, 'assets', 'kartu-' + id + '.png'), omitBackground: true });
  await b.close();
})();
