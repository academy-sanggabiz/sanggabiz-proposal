// Tangkapan layar demo untuk slide contoh. Jalankan dari akar repo: node hino-hmsi/_build/render_demo.js
const {chromium}=require('playwright'),path=require('path');
(async()=>{const b=await chromium.launch(),A=path.join(__dirname,'assets');
const p=await b.newPage({viewport:{width:1240,height:2600},deviceScaleFactor:2});
await p.goto('file://'+path.join(__dirname,'..','demo-dashboard','index.html'));await p.waitForTimeout(500);
await p.click('[data-q="1"]');
const box=async s=>p.locator(s).boundingBox();
let a=await box('.ai');await p.mouse.move(0,0);
await p.screenshot({path:path.join(A,'demo-atas.png'),clip:{x:0,y:0,width:1240,height:a.y+a.height+16}});
await p.click('[data-a="0"]');await p.waitForTimeout(2300);await p.click('[data-a="1"]');await p.waitForTimeout(2300);await p.click('[data-a="2"]');await p.waitForTimeout(2300);await p.mouse.move(0,0);
const n=await box('#baru'),m=await box('#mod');
await p.screenshot({path:path.join(A,'demo-modul.png'),clip:{x:0,y:n.y-14,width:1240,height:m.y+m.height-n.y+28}});
await b.close()})()
