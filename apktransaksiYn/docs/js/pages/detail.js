// Halaman: detail
V.detail=function(){const p=pr(S.pid),c=S.col||Object.keys(p.cols)[0];return[hdr('Detail Produk',cartBtn())+`<div class="dwrap"><div class="dfoto">${img(p,'big',c)}</div><div class="pad narrow"><div class="row sp"><h2 style="font-size:22px">${p.n}</h2><button class="ib${S.fav.has(p.id)?' on':''}" aria-label="Favorit" onclick="tf(${p.id})">${ic('heart')}</button></div><div class="pr" style="font-size:20px">${rp(p.p)}</div><div class="mu">★ ${p.r} · Terjual ${p.s}+ · Stok tersedia: 24</div>
<h3 style="margin:16px 0 8px;font-size:15px">Pilih Warna: ${c}</h3><div class="row">${Object.entries(p.cols).map(([k,v])=>`<div aria-label="${k}" class="sw ${k==c?'on':''}" style="background:${v}" onclick="S.col='${k}';draw()"></div>`).join('')}</div>
<h3 style="margin:16px 0 6px;font-size:15px">Deskripsi</h3><p class="mu">Bahan premium yang lembut, jatuh, dan nyaman dipakai sepanjang hari. Cocok untuk ibadah dan bepergian.</p>
<div class="row sp" style="margin:16px 0"><b>Jumlah</b><div class="qty"><button onclick="S.qty=Math.max(1,S.qty-1);draw()">−</button><span>${S.qty}</span><button onclick="S.qty=Math.min(24,S.qty+1);draw()">+</button></div></div>
<div class="row"><button class="btn o" onclick="add(${p.id},'${c}',${S.qty})">+ Keranjang</button><button class="btn" onclick="S.buy={id:${p.id},col:'${c}',q:S.qty};go('checkout')">Beli Sekarang</button></div></div></div>${rekomendasi(p)}`]};

// Rekomendasi: kategori yang sama dulu, lalu yang paling laris
function rekomendasi(p){const l=P.filter(x=>x.id!=p.id).sort((a,b)=>(b.c==p.c)-(a.c==p.c)||sold(b)-sold(a)).slice(0,12);return l.length?`<div class="pad rek"><h3 class="sec">Kamu mungkin juga suka</h3><div class="grid">${l.map(card).join('')}</div></div>`:''}
