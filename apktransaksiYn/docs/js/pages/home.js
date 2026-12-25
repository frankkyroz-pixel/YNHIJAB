// Halaman: home
V.home=function(){return[`<div class="hd"><button class="ib" aria-label="Kategori" onclick="tab('cats')">${ic('grid')}</button><div class="t ser" style="font-size:28px">YN Hijab</div>${cartBtn()}</div>
<div class="pad"><input class="in" aria-label="Cari produk" placeholder="Cari mukena, warna, atau koleksi" onfocus="go('list',{cat:'Semua'});document.getElementById('q').focus()">
${banner()}
<div class="info"><span>Diskon hingga 30%</span><span>Gratis ongkir min. Rp150.000</span><span>Pengiriman cepat</span><span>Produk berkualitas</span><span>COD & transfer</span></div>
<div class="row sp"><h3 class="sec">Kategori pilihan</h3><span class="mu" style="cursor:pointer" onclick="tab('cats')">Lihat semua</span></div><div class="hs" style="margin-bottom:26px">${CATS.map(([c])=>`<div class="cat" onclick="go('list',{cat:'${c}'})"><i>${c[0]}</i>${c}</div>`).join('')}</div>
<h3 class="sec">Produk terlaris</h3><div class="grid">${[...P].sort((a,b)=>sold(b)-sold(a)).slice(0,4).map(card).join('')}</div></div>`,'home']};

// ---------- Banner geser otomatis ----------
// Ubah teks, warna, dan isi slide di sini
const SLIDES=[
['Koleksi elegan untuk ibadahmu','Nyaman dipakai, cantik dipandang.',1,'Dusty Pink'],
['Diskon hingga 30%','Temukan mukena pilihanmu.',2,'Mocca'],
['Gratis ongkir','Minimal belanja Rp150.000.',6,'Sage']];
let slide=0,tx=0,slideTimer;
function banner(){clearInterval(slideTimer);
if(!(window.matchMedia&&matchMedia('(prefers-reduced-motion: reduce)').matches))slideTimer=setInterval(()=>S.v=='home'&&!document.hidden&&toSlide(slide+1),4000);
return`<div class="slider" ontouchstart="tx=event.touches[0].clientX" ontouchend="const d=event.changedTouches[0].clientX-tx;if(Math.abs(d)>40){toSlide(slide+(d<0?1:-1));banner()}"><div class="track" id="track" style="transform:translateX(-${slide*100}%)">${SLIDES.map(([t,d,id,col])=>`<div class="hero"><div><h2>${t}</h2><p class="mu" style="margin-bottom:14px">${d}</p><button class="btn s" onclick="go('list',{cat:'Semua'})">Belanja sekarang</button></div>${img(pr(id),'',col)}</div>`).join('')}</div><div class="dots">${SLIDES.map((x,i)=>`<button aria-label="Banner ${i+1}" class="${i==slide?'on':''}" onclick="toSlide(${i});banner()"></button>`).join('')}</div></div>`}
function toSlide(i){slide=(i+SLIDES.length)%SLIDES.length;const t=document.getElementById('track');if(!t)return;t.style.transform=`translateX(-${slide*100}%)`;document.querySelectorAll('.dots button').forEach((b,n)=>b.classList.toggle('on',n==slide))}