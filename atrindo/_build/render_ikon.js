// Ikon Lucide (lisensi ISC, lihat assets/ikon/LICENSE-lucide.txt) diubah menjadi PNG putih.
const { chromium } = require('playwright');
const fs = require('fs'), path = require('path');
(async () => {
  const d = path.join(__dirname, 'assets', 'ikon');
  const f = fs.readdirSync(d).filter(n => n.endsWith('.svg'));
  const b = await chromium.launch();
  const p = await b.newPage({ deviceScaleFactor: 2 });
  await p.setContent('<style>body{background:transparent;color:#fff}svg{width:96px;height:96px;display:block}</style>' +
    f.map(n => `<div style="width:96px" id="${n.slice(0, -4)}">${fs.readFileSync(path.join(d, n), 'utf8')}</div>`).join(''));
  for (const n of f) await p.locator(`[id="${n.slice(0, -4)}"]`).screenshot({ path: path.join(d, n.replace('.svg', '.png')), omitBackground: true });
  await b.close();
})();
