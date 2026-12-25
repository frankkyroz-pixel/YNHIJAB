// Aksi pesanan + render utama
// Membuat pesanan: validasi data penerima, hitung dengan calc(), simpan snapshot (harga, ongkir, total, alamat, kurir)
function mk(){const it=cur();if(!it.length)return;
const e=vAddr(S.addr);if(Object.keys(e).length){S.err=e;draw();const x=document.querySelector('.er');x&&x.scrollIntoView({block:'center'});toast('Lengkapi data penerima dulu');return}
const c=calc(it,S.ship),sm=CFG.ship.find(x=>x.k==c.ship),no='YNHJ'+Date.now().toString().slice(-8),a=S.addr;
S.orders.unshift({no,d:new Date().toLocaleDateString('id-ID',{day:'2-digit',month:'short',year:'numeric'}),st:S.pay=='COD'?'Menunggu Konfirmasi':'Menunggu Pembayaran',pay:S.pay,it:c.lines.map(({id,col,q,h})=>({id,col,q,h})),sub:c.sub,fee:c.fee,total:c.total,shipN:sm.n,addr:{nama:a.nama.trim(),hp:a.hp.trim(),alamat:a.alamat.trim()}});
if(S.buy)S.buy=null;else S.cart=S.cart.filter(x=>!x.on);
S.err={};S.h=['home'];S.v='od';S.oid=no;draw();toast('Pesanan simulasi dibuat (belum terhubung ke layanan)')}
function chs(no,st){S.orders.find(o=>o.no==no).st=st;draw();toast('Status diubah (simulasi)')}
let lv=null; // halaman yang tampil sebelumnya, agar posisi scroll tidak melompat ke atas saat tampilan diperbarui
function draw(keep){const f=document.activeElement&&document.activeElement.id=='q';const m0=document.getElementById('main'),sc=m0&&lv==S.v?m0.scrollTop:0;lv=S.v;let body,act,foot;try{[body,act,foot]=V[S.v]()}catch(e){console.error(e);body=`<div class="empty"><h2>Halaman gagal dimuat</h2><p>Coba kembali ke beranda.</p><button class="btn s" onclick="tab('home')">Ke beranda</button></div>`}
document.getElementById('app').innerHTML=`<div id="main">${body}</div>${foot||''}${act?nav(act):''}${S.toast?`<div class="toast">${S.toast}</div>`:''}`;
document.querySelectorAll('#app :is(div,span,p,b)[onclick]:not(.ov,.dlg)').forEach(e=>{e.tabIndex=0;e.setAttribute('role','button')});
if(sc)document.getElementById('main').scrollTop=sc;
if(f){const q=document.getElementById('q');q.focus();q.setSelectionRange(99,99)}save()}
document.addEventListener('keydown',e=>{if((e.key=='Enter'||e.key==' ')&&e.target.getAttribute('role')=='button'){e.preventDefault();e.target.click()}});
draw();