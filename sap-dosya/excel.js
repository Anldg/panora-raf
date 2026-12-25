/* Excel satırlarını ürüne çevirir ve mevcut listeyle karşılaştırır. Ürün: {p:[kategori,marka,model,seçenek,renk], sap, d?} */
const SapExcel=(()=>{
const MAP={'ı':'i','İ':'i','I':'i','ş':'s','Ş':'s','ğ':'g','Ğ':'g','ü':'u','Ü':'u','ö':'o','Ö':'o','ç':'c','Ç':'c','â':'a','î':'i','\u00a0':' '};
/* Harf sayısını korur, böylece konumlar özgün metinle aynı kalır */
const fold=s=>Array.from(String(s),c=>MAP[c]??(c.toLowerCase().length===c.length?c.toLowerCase():c)).join('');
const clean=s=>String(s??'').replace(/[\s\u00a0]+/g,' ').trim();
const key=p=>p.map(x=>fold(clean(x))).join('|');
const reEsc=s=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');

function read(file){return new Promise(async(ok,no)=>{let w;try{
  const buf=await file.arrayBuffer();w=new Worker('sap-dosya/okuyucu.js');
  const t=setTimeout(()=>{w.terminate();no(new Error('zaman'))},60000);
  w.onmessage=e=>{clearTimeout(t);w.terminate();e.data.error?no(new Error(e.data.error)):ok(e.data.sheets)};
  w.onerror=()=>{clearTimeout(t);w.terminate();no(new Error('okuyucu'))};
  w.postMessage({buf,csv:/\.(csv|txt)$/i.test(file.name)},[buf])}catch(x){w?.terminate();no(x)}})}

/* ---- Sütunları tanı ---- */
const ROLES=[
 ['kod',[/^sap/,/\bsap\b/,/malzeme (kodu|no|num)/,/^material( number| no)?$/,/urun (kodu|no)/,/stok (kodu|no)/,/^sku$/,/^malzeme$/,/^kod(u)?$/]],
 ['cat',[/kategori/,/mal grubu( tanimi| adi)?$/,/urun grubu( tanimi| adi)?$/,/^(grup|reyon|category|tur|tip)$/]],
 ['brand',[/^marka/,/^brand/,/uretici/]],
 ['s',[/hafiza/,/kapasite/,/depolama/,/^gb$/,/storage/,/^boyut/,/donanim/]],
 ['c',[/renk/,/colou?r/]],
 ['model',[/^model( adi)?$/,/^model/]],
 ['desc',[/(malzeme|urun|stok) (tanimi|adi|aciklamasi|kisa metni|ismi)/,/kisa metin/,/aciklama/,/tanim/,/description/,/^urun$/,/^(ad|adi|isim)$/]]];
const code=v=>{if(typeof v==='number')return Number.isInteger(v)&&v>0?String(v):'';let t=clean(v).replace(/ /g,'').replace(/^'/,'');if(/^\d+\.0+$/.test(t))t=t.replace(/\.0+$/,'');if(/^0+\d+$/.test(t))t=t.replace(/^0+/,'');return t};
const okCode=t=>/^[A-Za-z0-9._\-\/]{4,24}$/.test(t)&&/\d/.test(t)&&!/^\d[.,]?\d*e\+?\d+$/i.test(t);
const likely=t=>/^(1000000\d{5}|1\d{8}|78\d{7})$/.test(t);
function guess(rows){
  let head=-1,map={},best=0;
  rows.slice(0,40).forEach((r,i)=>{const m={},used=new Set();
    for(const[role,res]of ROLES)for(const re of res){const j=r.findIndex((c,k)=>!used.has(k)&&typeof c==='string'&&c.length<60&&re.test(fold(clean(c))));if(j>=0){m[role]=j;used.add(j);break}}
    const n=Object.keys(m).length;if(n>best&&(n>1||m.kod!==undefined)){best=n;head=i;map=m}});
  const body=rows.slice(head+1).filter(r=>r.some(c=>clean(c)!=='')).slice(0,400),W=Math.max(0,...body.map(r=>r.length));
  const share=(j,f)=>{const v=body.map(r=>r[j]).filter(c=>clean(c)!=='');return v.length?v.filter(f).length/v.length*Math.min(1,v.length/(body.length*.5||1)):0};
  let top=-1,ts=0;for(let j=0;j<W;j++){const s=share(j,c=>likely(code(c)));if(s>ts){ts=s;top=j}}
  if(map.kod===undefined||share(map.kod,c=>okCode(code(c)))<.3){if(ts>.4){for(const k in map)if(map[k]===top)delete map[k];map.kod=top}else if(map.kod!==undefined&&share(map.kod,c=>okCode(code(c)))<.3)delete map.kod}
  if(map.desc===undefined&&map.model===undefined){let bj=-1,bl=8;for(let j=0;j<W;j++){if(Object.values(map).includes(j))continue;const v=body.map(r=>r[j]).filter(c=>typeof c==='string'&&/[a-zçğıöşü]/i.test(c));if(v.length<body.length*.4)continue;const l=v.reduce((a,c)=>a+c.length,0)/v.length;if(l>bl){bl=l;bj=j}}if(bj>=0)map.desc=bj}
  return{head,map}}

/* ---- Tek hücredeki ürün adını ayır ---- */
const BRANDS=['Apple','Samsung','Xiaomi','Oppo','Honor','Huawei','Vivo','Tecno','General Mobile','Realme','Infinix','Reeder','Casper','TCL','Nokia','OnePlus','Google','Lenovo','Asus','Acer','HP','Dell','MSI','Monster','JBL','Sony','Philips','Anker','Baseus','Ttec','Preo','Bose','Beats','Marshall','Logitech','Garmin','Amazfit','Belkin','Spigen','Ugreen','Hometech','Teclast'];
const COLORS={siyah:'Siyah',beyaz:'Beyaz',mavi:'Mavi',yesil:'Yeşil',kirmizi:'Kırmızı',pembe:'Pembe',mor:'Mor',sari:'Sarı',turuncu:'Turuncu',gri:'Gri',gumus:'Gümüş',altin:'Altın',lacivert:'Lacivert',krem:'Krem',bej:'Bej',kahverengi:'Kahverengi',bordo:'Bordo',turkuaz:'Turkuaz',lila:'Lila',lavanta:'Lavanta',grafit:'Grafit',titanyum:'Titanyum',antrasit:'Antrasit',burgonya:'Burgonya',black:'Siyah',white:'Beyaz',blue:'Mavi',green:'Yeşil',red:'Kırmızı',pink:'Pembe',purple:'Mor',yellow:'Sarı',orange:'Turuncu',gray:'Gri',grey:'Gri',silver:'Gümüş',gold:'Altın',navy:'Lacivert',cream:'Krem',beige:'Bej',graphite:'Grafit',midnight:'Gece Yarısı',starlight:'Yıldız Işığı','space gray':'Uzay Grisi','space grey':'Uzay Grisi','space black':'Uzay Siyahı','sky blue':'Gök Mavisi','uzay grisi':'Uzay Grisi','uzay siyahi':'Uzay Siyahı','gece yarisi':'Gece Yarısı','yildiz isigi':'Yıldız Işığı','koyu mavi':'Koyu Mavi','acik mavi':'Açık Mavi','koyu gri':'Koyu Gri','cosmic orange':'Kozmik Turuncu','deep blue':'Abis'};
const CATRE=[['Aksesuar',/kilif|\bcase\b|cover|ekran koruyucu|cam koruyucu|sarj (aleti|cihazi|kablosu|adaptoru)|adaptor|\bkablo(su)?\b|powerbank|tasinabilir sarj|kordon(u)?$|\bstand\b|tutucu|kalem ucu|donusturucu/],
 ['Kulaklık',/kulaklik|airpods|\bbuds\b|freebuds|earbuds|headphone|headset|freeclip/],['Akıllı saat',/\bwatch|akilli saat|akilli bileklik|smart ?band|\bband \d/],
 ['Tablet',/\bipad|tablet|galaxy tab|matepad|redmi pad|honor pad|idea tab/],['Bilgisayar',/macbook|notebook|laptop|dizustu|imac|mac mini|vivobook|zenbook|thinkpad|ideapad|chromebook/],
 ['Telefon',/iphone|akilli telefon|cep telefonu|galaxy (s|a|m|z|note)\s?\d*|\bfold ?\d|\bflip ?\d|redmi|\bpoco\b|\breno ?\d|\bcep tel/]];
const CATMAP=[['Telefon',/telefon|\bgsm\b|smartphone/],['Tablet',/tablet/],['Bilgisayar',/bilgisayar|notebook|laptop|\bpc\b|macbook/],['Akıllı saat',/saat|watch|bileklik/],['Kulaklık',/kulaklik|headphone/],['Aksesuar',/aksesuar|accessor/]];
const CASE={iphone:'iPhone',ipad:'iPad',imac:'iMac',macbook:'MacBook',airpods:'AirPods',mini:'mini',matepad:'MatePad'};
const title=s=>/[a-zçğıöşü]/.test(s)?s:s.split(' ').map(w=>{const f=fold(w);return CASE[f]||(/\d/.test(w)||w.length<3?w:w[0]+(/[ÇĞİÖŞÜ]/.test(w)?w.slice(1).toLocaleLowerCase('tr'):w.slice(1).toLowerCase()))}).join(' ');
function context(items){
  const brands=new Map(BRANDS.map(b=>[fold(b),b])),colors=new Map(Object.entries(COLORS)),models=new Map(),cats=new Map();
  for(const{p}of items){brands.set(fold(p[1]),p[1]);cats.set(fold(p[0]),p[0]);if(p[4]&&!p[4].includes('/')&&p[4].length<30)colors.set(fold(p[4]),p[4]);models.set(fold(p[1])+'|'+fold(p[2]).replace(/[^a-z0-9+]/g,''),p[2])}
  const alt=m=>new RegExp('\\b('+[...m.keys()].filter(Boolean).sort((a,b)=>b.length-a.length).map(reEsc).join('|')+')(?![a-z0-9])','g');
  return{brands,colors,models,cats,bre:alt(brands),cre:alt(colors)}}
const catName=(v,ctx)=>{const f=fold(clean(v));if(!f)return'';return ctx.cats.get(f)||(CATRE[0][1].test(f)?'Aksesuar':'')||(CATMAP.find(x=>x[1].test(f))||[])[0]||title(clean(v))};
function split(text,ctx,hint={}){
  let t=clean(text),f=fold(t);const cut=(i,n)=>{t=t.slice(0,i)+' '.repeat(n)+t.slice(i+n);f=f.slice(0,i)+' '.repeat(n)+f.slice(i+n)};
  const cat=hint.cat||(CATRE.find(x=>x[1].test(f))||[])[0]||'';
  let brand=hint.brand||'';const bm=[...f.matchAll(ctx.bre)][0];
  if(bm&&(!brand||fold(brand)===bm[1])){brand=ctx.brands.get(bm[1]);cut(bm.index,bm[1].length)}
  if(!brand)brand=/iphone|ipad|macbook|airpods|imac|apple/.test(f)?'Apple':/galaxy/.test(f)?'Samsung':/redmi|poco/.test(f)?'Xiaomi':/freebuds|matepad/.test(f)?'Huawei':'Diğer';
  if(cat==='Aksesuar')return{cat,brand,model:title(clean(t))||clean(text),s:'',c:''};
  let s=hint.s||'',m;
  if(cat==='Akıllı saat'){if(m=f.match(/\b(\d{2}) ?mm\b/)){s=s||m[1]+' mm';cut(m.index,m[0].length)}}
  else if(cat==='Bilgisayar'&&(m=f.match(/\b(\d{1,3}) ?gb?(?: ?(?:ram|ddr\dx?|lpddr\dx?))* ?[\/+,]? ?(\d{3}|[124]) ?(gb|tb)\b/))){s=s||`${m[1]} GB / ${m[2]} ${m[3].toUpperCase()}`;cut(m.index,m[0].length)}
  else if(m=f.match(/\b(?:(?:3|4|6|8|12|16) ?(?:gb?(?: ?ram)? ?[\/+]? ?|[\/+] ?)(?:(64|128|256|512) ?(?:gb|g)?|(1|2) ?tb)|(?:(32|64|128|256|512) ?(?:gb|g)|(1|2) ?tb))(?![a-z0-9])/)){const g=m[1]||m[3];s=s||(g?g+' GB':(m[2]||m[4])+' TB');cut(m.index,m[0].length)}
  let c=hint.c||'';const cs=[...f.matchAll(ctx.cre)];if(cs.length){const x=cs.at(-1);if(!c||ctx.colors.get(x[1])===c||fold(c)===x[1]){c=c||ctx.colors.get(x[1]);cut(x.index,x[1].length)}}
  for(const re of[/akilli (cep )?telefon(u)?|cep telefonu|cep tel\.?|akilli saat|\btablet\b|\bnotebook\b|bluetooth|\bkulaklik\b|kablosuz/g,/\(?[a-z]* ?turkiye garantili\)?|distributor garantili|\bram\b|\bssd\b/g,/\bm[a-z0-9]{3,5}(tu|tr)\/a\b/g])for(const x of[...f.matchAll(re)])cut(x.index,x[0].length);
  let model=clean(t).replace(/^[\s\-–,.\/+|]+|[\s\-–,.\/+|]+$/g,'').replace(/ - (?=$| )/g,' ');
  if(!model)return{cat:cat||'Diğer',brand,model:clean(text),s:'',c:''};
  model=ctx.models.get(fold(brand)+'|'+fold(model).replace(/[^a-z0-9+]/g,''))||title(model);
  return{cat:cat||(s&&/^\d+ (GB|TB)$/.test(s)&&/^(apple|samsung|xiaomi|oppo|honor|huawei|vivo|tecno|general mobile|realme|infinix)$/.test(fold(brand))?'Telefon':'Diğer'),brand,model,s,c}}

const normS=v=>{const t=clean(v),m=t.match(/^(\d+)\s*(gb|tb|mm)?$/i);if(!m)return t;const u=m[2]?m[2].toLowerCase():'';return m[1]+' '+(u==='mm'?'mm':u==='tb'?'TB':!u&&+m[1]<=4?'TB':'GB')};
function build(rows,head,map,items){
  const ctx=context(items),list=[],bad=[],seen=new Map();const get=(r,k)=>map[k]===undefined?'':r[map[k]];
  rows.forEach((r,i)=>{if(i<=head||!r.some(c=>clean(c)!==''))return;const n=i+1,raw=get(r,'kod'),sap=code(raw),name=clean(get(r,'desc'))||clean([get(r,'brand'),get(r,'model')].join(' '));
    if(!sap){if(name)bad.push({row:n,why:'SAP kodu boş',name});return}
    if(!okCode(sap)){bad.push({row:n,why:/e\+?\d+$/i.test(sap)?'Excel kodu kısaltmış, sütunu Metin yap':'SAP kodu anlaşılmadı: '+sap.slice(0,30),name});return}
    if(!name){bad.push({row:n,why:'ürün adı boş',name:sap});return}
    const hint={cat:catName(get(r,'cat'),ctx),brand:'',s:normS(get(r,'s')),c:clean(get(r,'c'))};const b=clean(get(r,'brand'));hint.brand=b?ctx.brands.get(fold(b))||title(b):'';hint.c=hint.c?ctx.colors.get(fold(hint.c))||title(hint.c):'';
    const mod=clean(get(r,'model')),full=!!mod&&(map.s!==undefined||map.c!==undefined);let x;
    if(full){const g=split([b,mod].join(' '),ctx,hint);x={...g,model:ctx.models.get(fold(g.brand)+'|'+fold(mod).replace(/[^a-z0-9+]/g,''))||g.model}}
    else x=split(name,ctx,hint);
    const it={p:[x.cat,x.brand,x.model,x.s,x.c],sap,row:n,full,name};if(!full)it.d=name;
    const o=seen.get(sap);if(o){if(key(o.p)!==key(it.p))bad.push({row:n,why:`${sap} kodu ${o.row}. satırda başka bir üründe`,name});return}
    seen.set(sap,it);list.push(it)});
  return{list,bad}}

function diff(items,list,drop){
  const byCode=new Map(items.map(i=>[i.sap,i])),inX=new Set(list.map(x=>x.sap)),byKey=new Map();for(const i of items){const k=key(i.p);byKey.has(k)?byKey.get(k).push(i):byKey.set(k,[i])}
  const add=[],chg=[],ren=[],same=[],out=new Set(),put=[];
  const strip=x=>x.d?{p:x.p,sap:x.sap,d:x.d}:{p:x.p,sap:x.sap};
  for(const x of list){const o=byCode.get(x.sap);
    if(o){if(x.full&&key(o.p)!==key(x.p)){ren.push({old:o,now:x});out.add(o);put.push(strip(x))}else same.push(o);continue}
    const old=(byKey.get(key(x.p))||[]).find(i=>!inX.has(i.sap)&&!out.has(i));
    if(old){chg.push({old,now:x});out.add(old);put.push(strip(x))}else{add.push(x);put.push(strip(x))}}
  const gone=items.filter(i=>!inX.has(i.sap)&&!out.has(i));
  return{add,chg,ren,same,gone,next:[...items.filter(i=>!out.has(i)&&!(drop&&gone.includes(i))),...put]}}
return{read,guess,build,diff,split,context,fold,code}})();
if(typeof module!=='undefined')module.exports=SapExcel;
