const {chromium}=require('playwright');const http=require('http'),fs=require('fs'),path=require('path');
const srv=http.createServer((q,r)=>{let f=path.join(__dirname,'dist',decodeURIComponent(q.url.split('?')[0]));if(f.endsWith('/'))f+='index.html';fs.readFile(f,(e,b)=>{r.writeHead(e?404:200,{'content-type':f.endsWith('.js')?'text/javascript':f.endsWith('.css')?'text/css':'text/html'});r.end(b)})}).listen(8124);
(async()=>{const b=await chromium.launch();const o={viewport:{width:400,height:800},deviceScaleFactor:3,isMobile:true,locale:'id-ID'};
const Q=(p,t)=>p.locator('.question-container').filter({hasText:t}).last();
const klik=async(p,q,...o)=>{for(const x of o)await Q(p,q).getByText(x,{exact:true}).first().click()};
const ke=async(p,t,n,dy)=>{await p.mouse.move(399,2);await p.evaluate(([t,dy])=>{document.activeElement.blur();const w=document.createTreeWalker(document.body,4);let x;while(x=w.nextNode())if(x.textContent.trim().startsWith(t)&&x.parentElement.offsetHeight){window.scrollTo(0,x.parentElement.getBoundingClientRect().top+scrollY-dy);break}},[t,dy]);await p.waitForTimeout(400);await p.screenshot({path:n+'.png'})};
let p=await b.newPage(o);p.setDefaultTimeout(4000);await p.goto('http://localhost:8124/?uji');await p.getByText('Materi yang diuji').waitFor({timeout:9000});
await klik(p,'Materi yang diuji','Lembar balik');await klik(p,'Kabupaten','Belu');let i=Q(p,'Apa yang Bapak').locator('input,textarea').first();await i.fill('Orang cuci tangan pakai jeriken');
await klik(p,'Apa yang diminta','Tepat, disebut dengan kata sendiri');await klik(p,'mirip dengan','Sebagian');i=Q(p,'Kata mana').locator('input,textarea').first();await i.fill('"air mengalir"');await klik(p,'Yang sulit bagi','Huruf terlalu kecil');
await ke(p,'Apa yang Bapak/Ibu lihat','u1',40);
p=await b.newPage(o);p.setDefaultTimeout(4000);await p.goto('http://localhost:8124/');await p.getByText('Desa dan dusun').waitFor({timeout:9000});
await klik(p,'Saya sudah menjelaskan','Ya');i=Q(p,'Umur responden').locator('input').first();await i.fill('15');await i.blur();await klik(p,'Jenis kelamin','Perempuan');await p.waitForTimeout(500);await ke(p,'Umur responden','e1',110);
await b.close();srv.close()})().catch(e=>{console.log(e.message);process.exit(1)})
