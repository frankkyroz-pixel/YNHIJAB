// Akun, alamat, hitungan checkout, dan penyimpanan lokal (LocalStorage).
// Masih mode prototipe: semua data tersimpan di browser ini, belum ke server.

// ---------- Konfigurasi ----------
const CFG={
gratisMin:150000, // sama dengan banner di beranda
ship:[{k:'kirim',n:'Dikirim ke alamat',fee:ONGKIR},{k:'ambil',n:'Ambil di toko',fee:0}], // sesuai pesanan.metode_pengambilan
pays:[['Transfer Bank','Transfer lalu tunggu konfirmasi admin',1],['COD','Bayar saat pesanan diterima',1]]};
const LBL=['Rumah','Kantor','Kos','Lainnya'];
const MAXADDR=5;
const PROV=['Aceh','Sumatera Utara','Sumatera Barat','Riau','Kepulauan Riau','Jambi','Sumatera Selatan','Bangka Belitung','Bengkulu','Lampung','DKI Jakarta','Jawa Barat','Banten','Jawa Tengah','DI Yogyakarta','Jawa Timur','Bali','Nusa Tenggara Barat','Nusa Tenggara Timur','Kalimantan Barat','Kalimantan Tengah','Kalimantan Selatan','Kalimantan Timur','Kalimantan Utara','Sulawesi Utara','Gorontalo','Sulawesi Tengah','Sulawesi Barat','Sulawesi Selatan','Sulawesi Tenggara','Maluku','Maluku Utara','Papua','Papua Barat','Papua Selatan','Papua Tengah','Papua Pegunungan','Papua Barat Daya'];

// ---------- Katalog ----------
const inCat=(p,c)=>c=='Semua'||p.c==c;
const sold=p=>{const s=String(p.s);return parseFloat(s)*(/k/i.test(s)?1000:1)||0};

// ---------- Checkout ----------
// Barang yang akan dibayar: "beli langsung" (S.buy) atau isi keranjang yang dicentang
const cur=()=>S.buy?[S.buy]:S.cart.filter(x=>x.on);
function calc(it,ship){const s=CFG.ship.find(x=>x.k==ship)||CFG.ship[0];
const lines=it.map(({id,col,q})=>{const h=pr(id).p;return{id,col,q,h,sub:h*q}});
const sub=lines.reduce((a,l)=>a+l.sub,0);
const fee=!lines.length||sub>=CFG.gratisMin?0:s.fee;
return{lines,sub,fee,total:sub+fee,ship:s.k}}
// Angka pesanan tersimpan. Pesanan contoh lama tidak punya snapshot, jadi dihitung dari harga + ongkir lama.
function oc(o){if(o.total!=null)return{sub:o.sub,fee:o.fee,total:o.total};const sub=tot(o.it);return{sub,fee:ONGKIR,total:sub+ONGKIR}}

// ---------- Validasi ----------
const reHP=/^(\+?62|0)8\d{7,12}$/;
const cleanHP=s=>String(s||'').replace(/[\s.\-()]/g,'');
function fmtWA(s){let d=cleanHP(s).replace(/^\+?62/,'0');return d.replace(/^(\d{4})(\d{4})(\d+)$/,'$1-$2-$3')}
function vAddr(a){const e={};
if(a.nama.trim().length<3)e.nama='Nama penerima minimal 3 huruf';
if(!reHP.test(cleanHP(a.hp)))e.hp='Nomor HP harus diawali 08 atau +628';
if(a.alamat.trim().length<10)e.alamat='Alamat terlalu singkat (minimal 10 karakter)';
return e}
const RULE={
pf:{name:v=>v.trim().length<3&&'Nama minimal 3 huruf',
    wa:v=>!reHP.test(cleanHP(v))&&'Nomor harus diawali 08 atau +628',
    email:v=>v.trim()&&!/^\S+@\S+\.\S+$/.test(v.trim())&&'Format email belum benar'},
af:{name:v=>v.trim().length<3&&'Nama penerima minimal 3 huruf',
    phone:v=>!reHP.test(cleanHP(v))&&'Nomor harus diawali 08 atau +628',
    prov:v=>!v&&'Pilih provinsi',
    city:v=>!v.trim()&&'Kota/Kabupaten wajib diisi',
    dist:v=>!v.trim()&&'Kecamatan wajib diisi',
    postal:v=>!/^\d{5}$/.test(v.trim())&&'Kode pos harus 5 angka',
    detail:v=>v.trim().length<10&&'Alamat lengkap minimal 10 karakter'}};
const check=f=>{const e={};for(const k in RULE[f]){const m=RULE[f][k](String(S[f][k]||''));if(m)e[k]=m}return e};

// ---------- Komponen isian formulir ----------
// f: 'pf' (profil) atau 'af' (alamat), k: nama kolom
function fld(f,k,label,o={}){const id=f+'_'+k,v=esc(S[f][k]||''),err=S[f+'e'][k]||'';
const a=`id="${id}" class="in${err?' bad':''}"${o.max?` maxlength="${o.max}"`:''}${o.ac?` autocomplete="${o.ac}"`:''}${o.ph&&o.t!='select'?` placeholder="${esc(o.ph)}"`:''} oninput="setF('${f}','${k}',this)" onblur="blurF('${f}','${k}',this)" aria-describedby="${id}_e"`;
const input=o.t=='select'?`<select ${a}><option value="">${esc(o.ph||'Pilih')}</option>${o.opts.map(x=>`<option${S[f][k]==x?' selected':''}>${esc(x)}</option>`).join('')}</select>`
:o.t=='area'?`<textarea ${a}>${v}</textarea>`
:`<input ${a} type="${o.t||'text'}" value="${v}"${o.num?' inputmode="numeric"':''}>`;
return`<div class="fg"><label for="${id}">${label}${o.req?' <i>*</i>':''}</label>${input}${o.h?`<p class="mu hlp">${o.h}</p>`:''}<div class="er" id="${id}_e" role="alert">${err}</div></div>`}
function showErr(f,k,el,m){S[f+'e'][k]=m;el.classList.toggle('bad',!!m);const d=document.getElementById(f+'_'+k+'_e');d&&(d.textContent=m)}
function setF(f,k,el){S[f][k]=el.value;if(S[f+'e'][k])showErr(f,k,el,'')}
// Validasi saat pindah kolom, hanya untuk kolom yang sudah diisi
function blurF(f,k,el){if(el.value&&RULE[f][k])showErr(f,k,el,RULE[f][k](el.value)||'')}
function showAll(){draw();const x=document.querySelector('.in.bad');x&&x.focus()}

// ---------- Profil ----------
function openProf(edit){S.pf={email:'',...S.user};S.pfe={};S.ped=!!edit;go('prof')}
function editProf(v){S.pf={email:'',...S.user};S.pfe={};S.ped=v;draw()}
function saveProf(){S.pfe=check('pf');if(Object.keys(S.pfe).length)return showAll();
S.user={...S.user,name:S.pf.name.trim(),wa:cleanHP(S.pf.wa),email:String(S.pf.email||'').trim()};S.ped=false;toast('Profil disimpan')}

// ---------- Alamat ----------
// Isi data penerima di checkout dari alamat utama
function syncAddr(){const m=S.addrs.find(a=>a.id==S.ckid)||S.addrs.find(a=>a.main);
S.addr=m?{nama:m.name,hp:m.phone,alamat:`${m.detail}, Kec. ${m.dist}, ${m.city}, ${m.prov} ${m.postal}`}:{nama:'',hp:'',alamat:''}}
function pickAddr(id){S.ckid=id;S.err={};syncAddr();draw()}
function openAddrList(){S.dlg=null;go('addr')}
function openAddr(id){const a=S.addrs.find(x=>x.id==id);if(!a&&S.addrs.length>=MAXADDR)return toast(`Maksimal ${MAXADDR} alamat`);
S.aid=a?a.id:null;S.afe={};
S.af=a?{...a}:{label:LBL[0],name:S.user.name,phone:S.user.wa,prov:'',city:'',dist:'',postal:'',detail:'',note:'',main:!S.addrs.length};
go('addrf')}
function pickLbl(l){S.af.label=l;document.querySelectorAll('#lbl .chip').forEach(b=>{const on=b.dataset.l==l;b.classList.toggle('on',on);b.setAttribute('aria-checked',on)})}
function saveAddr(){S.afe=check('af');if(Object.keys(S.afe).length)return showAll();
const a={...S.af,id:S.aid??Math.max(0,...S.addrs.map(x=>x.id))+1,phone:cleanHP(S.af.phone)};
for(const k of ['name','city','dist','postal','detail','note'])a[k]=String(a[k]||'').trim();
const old=S.addrs.find(x=>x.id==a.id);
a.main=!!(a.main||(old&&old.main)||!S.addrs.length);
if(a.main)S.addrs.forEach(x=>x.main=false);
S.addrs=old?S.addrs.map(x=>x.id==a.id?a:x):[...S.addrs,a];
syncAddr();back();toast('Alamat disimpan')}
function setMain(id){S.addrs.forEach(a=>a.main=a.id==id);S.ckid=null;syncAddr();toast('Alamat utama diganti')}
function askDel(id){S.dlg=id;draw();const b=document.getElementById('dc');b&&b.focus()}
function cancelDel(){S.dlg=null;draw()}
function doDel(){const d=S.addrs.find(a=>a.id==S.dlg);S.dlg=null;if(!d)return draw();
S.addrs=S.addrs.filter(a=>a.id!=d.id);
if(d.main&&S.addrs.length)S.addrs[0].main=true;
syncAddr();toast('Alamat dihapus')}

// ---------- Penyimpanan lokal ----------
const KEY='ynhijab_v1';
const KEEP=['cart','user','addrs','orders','addr','ship','pay','ckid','session'];
// Dipanggil draw() setiap kali layar diperbarui. Data dummy di data.js tetap jadi isi awal.
function save(){try{const d={fav:[...S.fav]};KEEP.forEach(k=>d[k]=S[k]);localStorage.setItem(KEY,JSON.stringify(d))}catch(e){}}
function load(){try{const d=JSON.parse(localStorage.getItem(KEY));if(!d)return false;
KEEP.forEach(k=>{if(d[k]!=null)S[k]=d[k]});if(Array.isArray(d.fav))S.fav=new Set(d.fav);
S.cart=S.cart.filter(x=>pr(x.id)); // buang produk yang sudah tidak ada
return true}catch(e){return false}}

Object.assign(S,{ship:CFG.ship[0].k,buy:null,err:{},addr:null});
load();
if(!S.addr)syncAddr();
// ---------- Validasi masuk & daftar (data tidak disimpan) ----------
Object.assign(S,{lf:{},lfe:{},rf:{},rfe:{}});
RULE.lf={id:v=>!v.trim()&&'Isi nomor HP atau email',pw:v=>!v&&'Isi password'};
RULE.rf={name:RULE.pf.name,phone:RULE.pf.wa,email:v=>v&&!/^\S+@\S+\.\S+$/.test(v)&&'Format email belum benar',pw:v=>v.length<6&&'Password minimal 6 karakter',pw2:v=>v!==S.rf.pw&&'Password tidak sama'};
function auth(f){S[f+'e']=check(f);if(Object.keys(S[f+'e']).length)return showAll();S[f]={};S.session=true;tab('home')}
function logout(){S.session=false;S.buy=null;S.dlg=null;S.h=[];S.v='login';draw()}