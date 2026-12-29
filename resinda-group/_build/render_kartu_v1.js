const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ deviceScaleFactor: 3 });
  await p.goto('file://' + path.join(__dirname, 'kartu_saku_v1.html'));
  for (const id of ['depan', 'belakang'])
    await p.locator('#' + id).screenshot({ path: path.join(__dirname, 'assets', 'v1', 'kartu-' + id + '.png'), omitBackground: true });
  await b.close();
})();
