// Halaman: prof (lihat & edit profil)
V.prof=function(){const u=S.user;
if(!S.ped)return[hdr('Profil Saya')+`<div class="pad narrow"><dl class="card info">${[['Nama Lengkap',u.name],['Nomor WhatsApp',fmtWA(u.wa)],['Email',u.email||'Belum diisi']].map(([k,v])=>`<dt>${k}</dt><dd>${esc(v)}</dd>`).join('')}</dl><button class="btn" onclick="editProf(true)">Edit Profil</button></div>`];
return[hdr('Edit Profil')+`<form class="pad narrow" novalidate onsubmit="event.preventDefault();saveProf()">
<div class="card row" style="background:linear-gradient(135deg,#fff,var(--soft))"><div class="img" style="width:56px;height:56px;border-radius:50%;background:var(--soft);font-size:26px;flex:none">👤</div><div style="min-width:0"><b>${esc(S.user.name)}</b><div class="mu">${esc(fmtWA(S.user.wa))}</div></div></div>
${fld('pf','name','Nama Lengkap',{req:1,ac:'name',max:60,ph:'Nama lengkap Anda'})}
${fld('pf','wa','Nomor WhatsApp',{req:1,t:'tel',ac:'tel',max:20,ph:'0812 3456 7890',h:'Format: 08xx atau +62 8xx.'})}
${fld('pf','email','Email',{t:'email',ac:'email',max:80,ph:'nama@email.com'})}
<button class="btn" type="submit" onmousedown="event.preventDefault()">Simpan Perubahan</button>
<button class="btn o" type="button" style="margin-top:8px" onclick="editProf(false)">Batal</button>
<p class="mu note">Data disimpan di perangkat ini (prototipe) dan belum tersambung ke server.</p></form>`]};