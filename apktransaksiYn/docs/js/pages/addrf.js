// Halaman: addrf (tambah / edit alamat)
V.addrf=function(){const f=S.af,ed=S.aid!=null,cur=ed?S.addrs.find(x=>x.id==S.aid):null,lock=!S.addrs.length||(cur&&cur.main);
return[hdr(ed?'Edit Alamat':'Tambah Alamat')+`<form class="pad" novalidate onsubmit="event.preventDefault();saveAddr()">
<div class="fg"><label id="lbl_l">Label Alamat <i>*</i></label><div class="sel" id="lbl" role="radiogroup" aria-labelledby="lbl_l">${LBL.map(l=>`<button type="button" class="chip${f.label==l?' on':''}" role="radio" aria-checked="${f.label==l}" data-l="${l}" onclick="pickLbl('${l}')">${l}</button>`).join('')}</div></div>
${fld('af','name','Nama Penerima',{req:1,ac:'name',max:60,ph:'Nama penerima paket'})}
${fld('af','phone','Nomor WhatsApp/HP Penerima',{req:1,t:'tel',ac:'tel',max:20,ph:'0812 3456 7890'})}
${fld('af','prov','Provinsi',{req:1,t:'select',opts:PROV,ph:'Pilih provinsi',ac:'address-level1'})}
<div class="g2">${fld('af','city','Kota/Kabupaten',{req:1,max:60,ph:'Kota Depok',ac:'address-level2'})}${fld('af','dist','Kecamatan',{req:1,max:60,ph:'Sukmajaya'})}</div>
${fld('af','postal','Kode Pos',{req:1,num:1,max:5,ph:'16411',ac:'postal-code'})}
${fld('af','detail','Alamat Lengkap',{req:1,t:'area',max:200,ph:'Nama jalan, nomor rumah, RT/RW, patokan',ac:'street-address'})}
${fld('af','note','Catatan untuk Kurir',{t:'area',max:100,ph:'Contoh: titip ke satpam'})}
<label class="cb"><input type="checkbox" id="f_main" ${f.main?'checked':''}${lock?' disabled':''} onchange="S.af.main=this.checked"><span>Jadikan alamat utama${lock?`<span class="mu hlp" style="display:block">${S.addrs.length?'Alamat ini sudah menjadi alamat utama. Pilih alamat lain sebagai utama untuk menggantinya.':'Alamat pertama otomatis menjadi alamat utama.'}</span>`:''}</span></label>
<button class="btn" type="submit" onmousedown="event.preventDefault()">${ed?'Simpan Perubahan':'Simpan Alamat'}</button>
<p class="mu note">Data disimpan di perangkat ini (prototipe) dan belum tersambung ke server.</p></form>`]};