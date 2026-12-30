const {chromium}=require('playwright');const http=require('http'),fs=require('fs'),path=require('path');
const srv=http.createServer((q,r)=>{let f=path.join(__dirname,'dist',decodeURIComponent(q.url.split('?')[0]));if(f.endsWith('/'))f+='index.html';fs.readFile(f,(e,b)=>{r.writeHead(e?404:200,{'content-type':f.endsWith('.js')?'text/javascript':f.endsWith('.css')?'text/css':'text/html'});r.end(b)})}).listen(8123);
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:400,height:800},deviceScaleFactor:3,isMobile:true,hasTouch:true,locale:'id-ID'});p.setDefaultTimeout(4000);
await p.goto('http://localhost:8123/');await p.getByText('Desa dan dusun').waitFor({timeout:10000});
const Q=t=>p.locator('.question-container').filter({hasText:t}).last();
const pilih=async(q,...o)=>{for(const x of o)try{await Q(q).getByText(x,{exact:true}).first().click()}catch(e){console.log('gagal',q,x)}};
const tulis=async(q,v)=>{try{const i=Q(q).locator('input').first();await i.fill(v);await i.blur()}catch(e){console.log('gagal tulis',q)}};
const foto=async(t,n,dy=70)=>{await p.mouse.move(399,1);await p.evaluate(([t,dy])=>{document.activeElement.blur();const w=document.createTreeWalker(document.body,4);let x;while(x=w.nextNode())if(x.textContent.trim().startsWith(t)&&x.parentElement.offsetHeight){window.scrollTo(0,x.parentElement.getBoundingClientRect().top+scrollY-dy);break}},[t,dy]);await p.mouse.move(399,2);await p.waitForTimeout(450);await p.screenshot({path:n+'.png'})};
console.log('kelas',await p.locator('.question-container').count());
await pilih('Kabupaten','Timor Tengah Selatan');await tulis('Desa dan dusun','Desa contoh, Dusun 2');await pilih('Saya sudah menjelaskan','Ya');await tulis('Umur responden','34');await pilih('Jenis kelamin','Perempuan');await pilih('anggota rumah','Berjalan atau naik tangga');
await foto('Kabupaten','f1',60);
await pilih('MUSIM HUJAN','Bak air hujan');await pilih('saat KEMARAU','Mata air');await tulis('berapa menit','90');await pilih('paling sering mengambil','Anak perempuan');await pilih('sebelum diminum','Direbus sampai mendidih');
await pilih('Kemarin, kapan saja','Sebelum makan','Sesudah membersihkan anak BAB');await pilih('Saat air sulit','Jarang');await pilih('Apa yang membuat sulit','Air tidak cukup','Tempatnya jauh dari jamban atau dapur');
await foto('Saat kemarau, berapa menit','f2',30);await foto('Kemarin, kapan saja','f3',30);await foto('Saat air sulit','f4',30);
await pilih('berapa banyak tetangga','Kira-kira setengah');await pilih('Bolehkah saya melihat','Ya');await pilih('Yang terlihat','Ada air','Memakai jeriken gantung');await foto('Bolehkah saya melihat','f5',90);
await foto('Urutkan dari yang','f6',90);
fs.writeFileSync('teks.txt',await p.locator('body').innerText());await b.close();srv.close()})()
