// Pembayaran transfer (prototipe): info rekening + bukti bayar, tampil di detail pesanan
const BANK={bank:'BCA (contoh)',no:'0000000000',an:'YN Hijab (contoh)'}; // GANTI dengan rekening asli
function payBox(o){
if(o.pay!='Transfer Bank')return'';
if(o.bukti&&o.st!='Dibatalkan')return`<div class="card"><b>Bukti Transfer</b><p class="mu" style="margin:4px 0 8px">Terkirim (simulasi).</p><img src="${o.bukti}" alt="Bukti transfer" style="max-width:100%;max-height:260px"></div>`;
if(o.st!='Menunggu Pembayaran')return'';
const b=S.bk&&S.bk.no==o.no?S.bk.data:'';
return`<div class="card"><b>Transfer ke Rekening</b>
<p class="mu" style="margin-top:6px">${BANK.bank} a.n. ${BANK.an}</p>
<div class="row sp"><b style="font-size:20px">${BANK.no}</b><button class="btn o s" onclick="salinRek()">Salin</button></div>
<div class="row sp" style="margin:8px 0 12px"><span>Jumlah transfer</span><b class="pr">${rp(oc(o).total)}</b></div>
<label class="mu" for="bukti">Foto bukti transfer</label>
<input class="in" id="bukti" type="file" accept="image/*" onchange="pilihBukti('${o.no}',this)">
${b?`<img src="${b}" alt="Pratinjau bukti" style="max-width:100%;max-height:220px;display:block;margin-bottom:10px">`:''}
<button class="btn" onclick="kirimBukti('${o.no}')">Kirim Bukti Pembayaran</button></div>`}
function salinRek(){navigator.clipboard.writeText(BANK.no).then(()=>toast('Nomor rekening disalin'),()=>toast('Gagal menyalin, salin manual'))}
// Foto dikecilkan agar muat di LocalStorage
function pilihBukti(no,el){const f=el.files[0];if(!f)return;
const url=URL.createObjectURL(f),im=new Image();
im.onload=()=>{const k=Math.min(1,700/Math.max(im.width,im.height)),c=document.createElement('canvas');
c.width=im.width*k;c.height=im.height*k;const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);x.drawImage(im,0,0,c.width,c.height);
S.bk={no,data:c.toDataURL('image/jpeg',.7)};URL.revokeObjectURL(url);draw()};
im.onerror=()=>{URL.revokeObjectURL(url);toast('File harus berupa gambar')};
im.src=url}
function kirimBukti(no){if(!S.bk||S.bk.no!=no)return toast('Pilih foto bukti transfer dulu');
const o=S.orders.find(x=>x.no==no);o.bukti=S.bk.data;o.st='Menunggu Konfirmasi';S.bk=null;toast('Bukti terkirim (simulasi)')}