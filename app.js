{
/* ====== nastavení ====== */
const CFG={clientId:'9cc35a97-3611-4479-b52f-45ce61ce8626',tenant:'b6d4e2dc-dc26-4985-842f-004fe1b6806d',siteHost:'123sbat.sharepoint.com',sitePath:'/sites/SBAT_1',admin:'kopacka@123sbat.onmicrosoft.com',scopes:['User.Read','Sites.ReadWrite.All','Sites.Manage.All']};
const LISTS={cfg:'Dochazka_Nastaveni',ent:'Dochazka_Zaznamy',log:'Dochazka_Log'};
const CFGKEYS=['people','places','acts','firms','cars','months','set'];
const QS=new URLSearchParams(location.search),MOCK=QS.has('mock');
const KEY='dochazka-v1'+(MOCK?'-mock-'+(QS.get('as')||'kopacka'):'');

const TYPES={work:{l:'Práce',n:true},dov:{l:'Dovolená',n:true},lek:{l:'Lékař',n:true},nem:{l:'Neschopenka',n:false},nv:{l:'Náhradní volno',n:false},sv:{l:'Svátek',n:false},ocr:{l:'OČR',n:false}};
const WD=['ne','po','út','st','čt','pá','so'],WDL=['neděle','pondělí','úterý','středa','čtvrtek','pátek','sobota'];
const MON=['leden','únor','březen','duben','květen','červen','červenec','srpen','září','říjen','listopad','prosinec'];
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid=()=>Date.now().toString(36)+Math.random().toString(36).slice(2,7);
const pad=n=>String(n).padStart(2,'0');
const ds=d=>d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
const pd=s=>{const[a,b,c]=s.split('-').map(Number);return new Date(a,b-1,c)};
const addD=(s,n)=>{const d=pd(s);d.setDate(d.getDate()+n);return ds(d)};
const addM=(m,n)=>{const d=pd(m+'-01');d.setMonth(d.getMonth()+n);return ds(d).slice(0,7)};
const TODAY=ds(new Date());
const tm=s=>{const[a,b]=String(s||'0:0').split(':').map(Number);return a*60+b};
const fh=h=>(Math.round(h*100)/100).toLocaleString('cs-CZ')+' h';
const fsg=h=>(h>0?'+':'')+fh(h);
const dm=s=>pd(s).getDate()+'. '+(pd(s).getMonth()+1)+'.';
const TIMES=[];for(let m=4*60;m<24*60;m+=30)TIMES.push(pad(Math.floor(m/60))+':'+pad(m%60));

/* svátky ČR */
const hcache={};
function hol(y){if(hcache[y])return hcache[y];const a=y%19,b=Math.floor(y/100),c=y%100,d=Math.floor(b/4),e=b%4,f=Math.floor((b+8)/25),g=Math.floor((b-f+1)/3),h=(19*a+b-d-g+15)%30,i=Math.floor(c/4),k=c%4,l=(32+2*e+2*i-h-k)%7,m=Math.floor((a+11*h+22*l)/451),mo=Math.floor((h+l-7*m+114)/31),da=(h+l-7*m+114)%31+1;const ea=new Date(y,mo-1,da),gf=new Date(ea),em=new Date(ea);gf.setDate(gf.getDate()-2);em.setDate(em.getDate()+1);const s=new Set(['01-01','05-01','05-08','07-05','07-06','09-28','10-28','11-17','12-24','12-25','12-26'].map(x=>y+'-'+x));s.add(ds(gf));s.add(ds(em));return hcache[y]=s}
const isHol=s=>hol(+s.slice(0,4)).has(s);
const isWE=s=>{const w=pd(s).getDay();return w===0||w===6};
const isWork=s=>!isWE(s)&&!isHol(s);
function daysOf(m){const[y,mo]=m.split('-').map(Number);const n=new Date(y,mo,0).getDate();return Array.from({length:n},(_,i)=>m+'-'+pad(i+1))}

/* výchozí číselníky pro první založení */
function seedCfg(){
 const L=a=>a.map(n=>({id:uid(),name:n,active:true}));
 return{
  people:[['Kopačka','kopacka@123sbat.onmicrosoft.com','','admin','kopacka@sbat.cz'],['Smola','smola@123sbat.onmicrosoft.com','','prac','smola@sbat.cz'],['Zikmund','','1111','prac',''],['Lang','','1111','prac',''],['Němeček','','1111','prac',''],['Mojžíšek','','1111','prac',''],['Martínek','','1111','prac',''],['Pankovčin','','1111','prac',''],['Sádrovač','','1111','prac','']].map(([name,email,pin,role,mail])=>({id:uid(),name,email,pin,role,mail,active:true})),
  places:L(['Dílna','Dílna MD','MD Programování','SGL','Farmomaty','Litice','Valkáno prodlužky','Valkáno buňka','Kravín','Partoltice FV mlejn','Partoltice FV stodola','Rokycany nádražní byty 2. etapa','Beroun hala','Koterov hala hromosvod','Klabavská stráň','Energo','Energo Nedražice','Čilina staveniště','Čilina buňky','Čilina oprava zásuvkové skříně','Čilina pouliční osvětlení','Čilina přípolože optika',...Array.from({length:13},(_,i)=>'Čilina bytovka '+(i+1)),'Čilina bytovka 1 solárka','Čilina bytovka 2 solárka','Čilina bytovka 4 solárka','Čilina bytovka 6 solárka']),
  acts:L(['Rozměření a vrtání krabiček','Drážkování','Sekání','Sádrování krabiček','Příchytky na kabely','Tahání kabelů','Sádrování kabelů','Kontrola','Odizolování a schování do krabičky','Čištění krabiček','Zapojování vypínačů','Zapojování zásuvek','Zapojování rozvaděče','Montáž světel','Zkouška','Revize','Čistá montáž','Programování','Kamerové věže']),
  firms:L(['SBAT','Grefix']),
  cars:L(['Ford','Ducato','Jumper','Passat','Octavia 2','Octavia 3','Kodiaq']),
  months:{},set:{over:6,brk:30}};
}
function calcH(e){if(e.type!=='work')return +e.hours||0;return Math.max(0,tm(e.to)-tm(e.from)-(+e.brk||0))/60}

/* ====== stav a lokální cache ====== */
let S={people:[],places:[],acts:[],firms:[],cars:[],months:{},set:{over:6,brk:30},entries:[],log:[]};
let Q=[],cfgItems={},loaded={},spMap={},me=null,siteId=null,listIds={},ready=false;
let phase='boot',bootMsg='Načítám…',syncErr='';
function persist(){try{localStorage.setItem(KEY,JSON.stringify({S,Q,cfgItems,spMap,me,siteId,listIds}))}catch(e){}}
try{const c=JSON.parse(localStorage.getItem(KEY));if(c&&c.S){({S,Q,cfgItems,spMap,me,siteId,listIds}=c);Q=Q||[];spMap=spMap||{}}}catch(e){}
S.log=S.log||[];

/* ====== přihlášení Microsoft ====== */
let pca=null,account=null;
async function authInit(){
 if(MOCK){account={username:(QS.get('as')||'kopacka')+'@123sbat.onmicrosoft.com'};return}
 pca=new msal.PublicClientApplication({auth:{clientId:CFG.clientId,authority:'https://login.microsoftonline.com/'+CFG.tenant,redirectUri:location.origin+location.pathname},cache:{cacheLocation:'localStorage',storeAuthStateInCookie:false}});
 await pca.initialize();
 const r=await pca.handleRedirectPromise();
 account=r?.account||pca.getAllAccounts()[0]||null;
}
async function token(){
 if(MOCK)return 'mock';
 try{return (await pca.acquireTokenSilent({scopes:CFG.scopes,account})).accessToken}
 catch(e){if(e instanceof msal.InteractionRequiredAuthError){await pca.acquireTokenRedirect({scopes:CFG.scopes,account,loginHint:account?.username});return new Promise(()=>{})}throw e}
}
const upn=()=>(account?.username||'').toLowerCase();

/* ====== Microsoft Graph ====== */
async function g(method,path,body,hdr={}){
 if(MOCK)return mockG(method,path,body);
 const url=path.startsWith('http')?path:'https://graph.microsoft.com/v1.0'+path;
 for(let i=0;i<5;i++){
  const r=await fetch(url,{method,headers:{Authorization:'Bearer '+await token(),'Content-Type':'application/json',...hdr},body:body?JSON.stringify(body):undefined});
  if(r.status===429||r.status===503||r.status===504){await new Promise(s=>setTimeout(s,(+r.headers.get('Retry-After')||2)*1000));continue}
  if(r.status===204)return null;
  const j=await r.json().catch(()=>null);
  if(!r.ok){const er=new Error(j?.error?.message||('HTTP '+r.status));er.status=r.status;throw er}
  return j;
 }
 throw new Error('Server je přetížený, zkus to za chvíli.');
}
async function gAll(path,hdr){let out=[],u=path;while(u){const j=await g('GET',u,null,hdr);out.push(...(j.value||[]));u=j['@odata.nextLink']}return out}
const LB=k=>`/sites/${siteId}/lists/${listIds[k]}/items`;
const PREFER={Prefer:'HonorNonIndexedQueriesWarningMayFailRandomly'};

async function connect(){
 siteId=(await g('GET',`/sites/${CFG.siteHost}:${CFG.sitePath}`)).id;
 const ls=await gAll(`/sites/${siteId}/lists?$select=id,displayName&$top=200`);
 listIds={};for(const[k,n]of Object.entries(LISTS)){const l=ls.find(x=>x.displayName===n);if(l)listIds[k]=l.id}
 return Object.keys(LISTS).every(k=>listIds[k]);
}
async function setupLists(){
 const T=n=>({name:n,text:{}}),N=n=>({name:n,number:{}}),J={name:'JsonData',text:{allowMultipleLines:true,textType:'plain'}};
 const defs={cfg:[T('Klic'),J],ent:[T('Mesic'),T('Datum'),T('Pracovnik'),T('Typ'),T('Misto'),T('Firma'),T('Cinnost'),T('Poznamka'),T('Od'),T('Do'),N('PauzaMin'),N('Hodiny'),T('Auto'),{name:'Ridil',boolean:{}},T('ZaznamId'),T('Zmenil'),J],log:[T('Kdo')]};
 for(const k of Object.keys(LISTS))if(!listIds[k]){
  bootMsg='Zakládám seznam '+LISTS[k]+'…';render();
  const l=await g('POST',`/sites/${siteId}/lists`,{displayName:LISTS[k],columns:defs[k],list:{template:'genericList'}});listIds[k]=l.id;
  if(k==='ent'){try{const cols=await gAll(`/sites/${siteId}/lists/${l.id}/columns?$select=id,name`);const c=cols.find(x=>x.name==='Mesic');if(c)await g('PATCH',`/sites/${siteId}/lists/${l.id}/columns/${c.id}`,{indexed:true})}catch(e){console.warn('index',e)}}
 }
 bootMsg='Nahrávám číselníky…';render();
 const s=seedCfg();for(const k of CFGKEYS){S[k]=s[k];const f={Title:k,Klic:k,JsonData:JSON.stringify(s[k])};const r=await g('POST',LB('cfg'),{fields:f});cfgItems[k]=r.id}
 persist();
}
async function loadCfg(){
 const it=await gAll(LB('cfg')+'?expand=fields(select=Klic,JsonData)&$top=200');
 for(const i of it){const k=i.fields?.Klic;if(!CFGKEYS.includes(k))continue;if(Q.some(o=>o.t==='cfg'&&o.key===k))continue;try{S[k]=JSON.parse(i.fields.JsonData)}catch(e){}cfgItems[k]=i.id}
}
const normT=t=>{const m=String(t||'').trim().match(/^(\d{1,2})[:.](\d{2})$/);return m?pad(+m[1])+':'+m[2]:''};
function fromFields(i){
 const f=i.fields||{};let e={};try{e=JSON.parse(f.JsonData||'{}')}catch(_){e={}}
 const byName=(arr,n)=>{const v=String(n??'').trim().toLowerCase();return v?S[arr].find(x=>x.name.trim().toLowerCase()===v)?.id:undefined};
 const typ=Object.keys(TYPES).find(k=>TYPES[k].l.toLowerCase()===String(f.Typ||'').trim().toLowerCase())||e.type||'work';
 e.id=e.id||f.ZaznamId||('sp'+i.id);e.type=typ;
 if(f.Datum&&/^\d{4}-\d{2}-\d{2}$/.test(String(f.Datum).trim()))e.date=String(f.Datum).trim();
 e.personId=byName('people',f.Pracovnik)||e.personId;
 if(typ==='work'){
  e.placeId=byName('places',f.Misto)||e.placeId||'';
  e.firmId=byName('firms',f.Firma)||e.firmId||S.firms.find(x=>x.name==='SBAT')?.id||'';
  e.actId=f.Cinnost?(byName('acts',f.Cinnost)||e.actId||''):'';
  e.carId=f.Auto?(byName('cars',f.Auto)||e.carId||''):'';
  e.from=normT(f.Od)||e.from||'07:00';e.to=normT(f.Do)||e.to||'15:30';
  e.brk=f.PauzaMin!=null&&f.PauzaMin!==''?+f.PauzaMin:(+e.brk||0);
  e.drove=!!(e.carId&&(f.Ridil===true||f.Ridil==='true'||f.Ridil===1||f.Ridil==='Ano'));
  if(f.Domov!=null)e.home=f.Domov===true||f.Domov==='true'||f.Domov===1||f.Domov==='Ano';
 }else{e.hours=+String(f.Hodiny??'').replace(',','.')||+e.hours||8}
 e.note=f.Poznamka??e.note??'';e.hours=calcH(e);
 e.changedAt=e.changedAt||Date.parse(i.lastModifiedDateTime)||Date.now();
 if(!e.date||!e.personId)return null;
 return e;
}
async function loadMonth(m){
 const it=await gAll(LB('ent')+`?expand=fields(select=JsonData,Mesic,Datum,Pracovnik,Typ,Misto,Firma,Cinnost,Poznamka,Od,Do,PauzaMin,Hodiny,Auto,Ridil,ZaznamId,Domov)&$filter=fields/Mesic eq '${m}'&$top=999`,PREFER);
 const pend=new Set(Q.filter(o=>o.t==='ent').map(o=>o.id));
 const got=[];for(const i of it){const e=fromFields(i);if(!e)continue;e.sp=i.id;spMap[e.id]=i.id;if(!pend.has(e.id))got.push(e)}
 S.entries=S.entries.filter(e=>!e.date.startsWith(m)||pend.has(e.id)).concat(got);
 loaded[m]=Date.now();persist();
}
async function ensureMonths(ms,force){
 const need=ms.filter(m=>force||!loaded[m]);if(!need.length||!ready||!navigator.onLine)return;
 try{for(const m of need)await loadMonth(m);syncErr=''}catch(e){syncErr=e.message}
 render();
}

/* ====== fronta zápisů (funguje i bez signálu) ====== */
let flushing=false,netWait=false;
setInterval(()=>{if(Q.length)flush()},30000);
function enqueue(op){Q.push(op);persist();renderSync();flush()}
async function flush(){
 if(flushing||!ready||!navigator.onLine)return;flushing=true;
 try{while(Q.length){await runOp(Q[0]);Q.shift();persist()}syncErr='';netWait=false}
 catch(e){if(!e.status){netWait=true}else syncErr=e.message;console.warn(e)}
 finally{flushing=false;renderSync()}
}
function fieldsOf(e){const t=TYPES[e.type].l,w=e.type==='work';const{sp,...clean}=e;return{Title:`${nm('people',e.personId)} ${e.date} ${w?nm('places',e.placeId):t}`.slice(0,255),Mesic:e.date.slice(0,7),Datum:e.date,Pracovnik:nm('people',e.personId),Typ:t,Misto:w?nm('places',e.placeId):'',Firma:w?nm('firms',e.firmId):'',Cinnost:w?nm('acts',e.actId):'',Poznamka:e.note||'',Od:e.from||'',Do:e.to||'',PauzaMin:+e.brk||0,Hodiny:e.hours,Auto:w?nm('cars',e.carId):'',Ridil:!!(w&&e.drove),ZaznamId:e.id,Zmenil:nm('people',e.changedBy),JsonData:JSON.stringify(clean),...(hasHome?{Domov:!!(w&&e.home)}:{})}}
async function runOp(op){
 if(op.t==='ent'){
  if(op.del){const sp=spMap[op.id];if(sp){try{await g('DELETE',LB('ent')+'/'+sp)}catch(er){if(er.status!==404)throw er}delete spMap[op.id]}return}
  const e=S.entries.find(x=>x.id===op.id);if(!e)return;
  let sp=spMap[e.id];
  if(sp){try{await g('PATCH',LB('ent')+'/'+sp+'/fields',fieldsOf(e))}catch(er){if(er.status===404){sp=null;delete spMap[e.id]}else throw er}}
  if(!sp){const r=await g('POST',LB('ent'),{fields:fieldsOf(e)});spMap[e.id]=r.id;e.sp=r.id}
  return;
 }
 if(op.t==='cfg'){const f={Title:op.key,Klic:op.key,JsonData:JSON.stringify(S[op.key])};if(cfgItems[op.key]){try{await g('PATCH',LB('cfg')+'/'+cfgItems[op.key]+'/fields',f);return}catch(er){if(er.status!==404)throw er}}const r=await g('POST',LB('cfg'),{fields:f});cfgItems[op.key]=r.id;return}
 if(op.t==='log')await g('POST',LB('log'),{fields:{Title:op.what.slice(0,255),Kdo:op.who}});
}
const saveEnt=e=>enqueue({t:'ent',id:e.id});
const delEnt=e=>enqueue({t:'ent',id:e.id,del:true});
const saveCfg=k=>{if(!Q.some(o=>o.t==='cfg'&&o.key===k))enqueue({t:'cfg',key:k});else{persist();flush()}};
const log=what=>{const who=meP()?.name||upn();S.log.unshift({t:Date.now(),who,what});S.log.length=Math.min(S.log.length,100);enqueue({t:'log',what,who})};

/* ====== pomocné ====== */
const byId=(arr,id)=>S[arr].find(x=>x.id===id);
const nm=(arr,id)=>byId(arr,id)?.name||'';
const meP=()=>byId('people',me);
const isAdm=()=>meP()?.role==='admin';
const locked=m=>!!S.months[m]?.locked;
const canEdit=date=>isAdm()||!locked(date.slice(0,7));
const entsOf=(pid,date)=>S.entries.filter(e=>e.personId===pid&&e.date===date).sort((a,b)=>(a.from||'00').localeCompare(b.from||'00'));
const counted=e=>TYPES[e.type]?.n?e.hours:0;
function fund(m){const o=S.months[m]?.workdays;return (o||daysOf(m).filter(isWork).length)*8}
function stats(pid,m){const E_=S.entries.filter(e=>e.personId===pid&&e.date.startsWith(m));const c=E_.reduce((a,e)=>a+counted(e),0);const past=daysOf(m).filter(d=>d<=TODAY&&isWork(d));const miss=past.filter(d=>!E_.some(e=>e.date===d));const by=t=>E_.filter(e=>e.type===t).reduce((a,e)=>a+e.hours,0);return{c,fund:fund(m),saldo:c-past.length*8,miss,dov:by('dov'),lek:by('lek')}}
function descr(e){return `${nm('people',e.personId)} ${dm(e.date)} ${e.type==='work'?nm('places',e.placeId)+' '+e.from+'–'+e.to:TYPES[e.type].l+' '+e.hours+' h'}`}

let view='day',cur=TODAY,viewP=me,mk=TODAY.slice(0,7),pinFor=null,pinBuf='',F=null,admTab='prehled',AS={rd:TODAY,rc:'',ck:'places'},remoteLog=null;

/* ====== vykreslení ====== */
const $=id=>document.getElementById(id);
function renderSync(){const el=$('sync');if(!el)return;const n=Q.length;el.className='sync'+(syncErr?' err':n||netWait?' wait':'');el.title=syncErr?('Chyba synchronizace: '+syncErr):n?`Čeká na odeslání: ${n}`:'Vše uloženo na SharePointu';const t=$('synctxt');if(t)t.textContent=syncErr?'chyba':n?(navigator.onLine&&!netWait?'odesílám '+n:'bez signálu · '+n):''}
function render(){
 const p=ready&&meP();
 $('who').innerHTML=p?`<span class="sync" id="sync"></span><small id="synctxt" class="note" style="margin:0"></small>`+(isAdm()?`<select class="chip" data-c="viewP" aria-label="Zapisuji za">${S.people.filter(x=>x.active).map(x=>`<option value="${esc(x.id)}"${x.id===viewP?' selected':''}>${x.id===me?'Já – ':''}${esc(x.name)}</option>`).join('')}</select>`:`<span class="chip">${esc(p.name)}</span>`)+`<button class="chip" data-a="logout">${p.email?'Odhlásit':'Změnit'}</button>`:'';
 $('tabs').innerHTML=p?`<div class="in">${[['day','Den'],['month','Měsíc'],...(isAdm()?[['admin','Admin']]:[])].map(([k,l])=>`<button class="${view===k?'on':''}" data-a="tab" data-v="${k}">${l}</button>`).join('')}</div>`:'';
 $('app').innerHTML=phase!=='app'?rBoot():!p?rPick():view==='day'?rDay():view==='month'?rMonth():rAdmin();
 renderSync();
}
function rBoot(){
 if(phase==='signin')return `<div class="boot"><h2>Docházka SBAT</h2><p class="note">Přihlas se firemním účtem Microsoft (…@123sbat.onmicrosoft.com).</p><button class="btn pri" style="width:100%;margin-top:20px" data-a="signin">Přihlásit se</button></div>`;
 if(phase==='setup')return `<div class="boot"><h2>První spuštění</h2><p class="note">Na webu SBAT zatím nejsou seznamy docházky. Založím Dochazka_Nastaveni, Dochazka_Zaznamy a Dochazka_Log a nahraju výchozí číselníky (lidé, místa, činnosti, firmy, auta).</p><button class="btn pri" style="width:100%;margin-top:20px" data-a="setup">Založit seznamy</button></div>`;
 if(phase==='notready')return `<div class="boot"><h2>Aplikace ještě není nastavená</h2><p class="note">Admin ji musí poprvé spustit a založit seznamy. Zkus to později.</p><button class="btn" style="width:100%;margin-top:20px" data-a="msout">Odhlásit</button></div>`;
 if(phase==='error')return `<div class="boot"><h2>Nepodařilo se připojit</h2><p class="err">${esc(bootMsg)}</p><button class="btn pri" style="width:100%;margin-top:16px" data-a="retry">Zkusit znovu</button><button class="btn" style="width:100%;margin-top:10px" data-a="msout">Odhlásit</button></div>`;
 return `<div class="boot"><h2>Docházka SBAT</h2><p class="note">${esc(bootMsg)}</p></div>`;
}
function rPick(){
 const list=S.people.filter(x=>x.active&&!x.email);
 if(pinFor){const q=byId('people',pinFor);return `<div class="login"><h2>${esc(q.name)}</h2><p class="note">Zadej svůj PIN.</p><div class="dots">${[0,1,2,3].map(i=>`<i class="${i<pinBuf.length?'f':''}"></i>`).join('')}</div><p class="err" style="text-align:center" id="pinerr"></p><div class="pad">${[1,2,3,4,5,6,7,8,9].map(n=>`<button data-a="pin" data-v="${n}">${n}</button>`).join('')}<button data-a="pinback" style="font-size:15px">Zpět</button><button data-a="pin" data-v="0">0</button><button data-a="pindel" style="font-size:15px">⌫</button></div></div>`}
 return `<div class="login"><h2>Kdo zapisuje?</h2><p class="note">Přihlášen jako ${esc(upn())}.</p><div class="people">${list.map(x=>`<button class="btn" data-a="pick" data-v="${esc(x.id)}">${esc(x.name)}</button>`).join('')||'<p class="note">Žádný pracovník se sdíleným účtem.</p>'}</div><button class="btn" style="width:100%;margin-top:24px" data-a="msout">Odhlásit Microsoft účet</button></div>`;
}
function entCard(e){
 const t=TYPES[e.type];
 if(e.type!=='work')return `<button class="ent abs" data-a="edit" data-v="${esc(e.id)}"><span class="t">${t.l}</span><span class="h">${fh(e.hours)}</span><span class="s">${esc(e.note)||(t.n?'započítává se do fondu':'nezapočítává se do odpracovaných hodin')}</span></button>`;
 const firm=nm('firms',e.firmId),car=e.carId?`${e.drove?'Řídil':'Jel'}: ${esc(nm('cars',e.carId))}`:'';
 return `<button class="ent" data-a="edit" data-v="${esc(e.id)}"><span class="t">${esc(nm('places',e.placeId))}${firm&&firm!=='SBAT'?` <span class="tag firm">${esc(firm)}</span>`:''}${e.home?' <span class="tag">z domova</span>':''}</span><span class="h">${fh(e.hours)}</span><span class="s">${esc(e.from)}–${esc(e.to)}${+e.brk?` · pauza ${+e.brk} min`:''}${car?' · '+car:''}</span><span class="s">${esc([nm('acts',e.actId),e.note].filter(Boolean).join(' – '))||'bez popisu'}</span></button>`;
}
function rDay(){
 const d=pd(cur),E_=entsOf(viewP,cur),tot=E_.reduce((a,e)=>a+e.hours,0),ed=canEdit(cur);
 const tags=[cur===TODAY?'dnes':'',isHol(cur)?'svátek':isWE(cur)?'víkend':'',locked(cur.slice(0,7))?'🔒 měsíc uzamčen':''].filter(Boolean);
 const other=viewP!==me?`<p class="note" style="text-align:center">Zapisuješ za: <b>${esc(nm('people',viewP))}</b></p>`:'';
 return `<div class="dayhead"><button class="nav" data-a="day" data-v="-1" aria-label="Předchozí den">‹</button><h2>${d.getDate()}. ${d.getMonth()+1}.<small>${WDL[d.getDay()]} ${d.getFullYear()}</small></h2><button class="nav" data-a="day" data-v="1" aria-label="Další den">›</button></div>
 <div class="tags">${tags.map(t=>`<span class="tag${t.includes('uzam')?' lock':''}">${t}</span>`).join('')}${cur!==TODAY?'<button class="tag" data-a="today" style="border:0;cursor:pointer">→ na dnešek</button>':''}</div>${other}
 <div class="total"><span>Celkem za den</span><strong>${fh(tot)}</strong></div>
 <div class="list">${E_.length?E_.map(entCard).join(''):`<div class="empty">Na tento den zatím nic není.</div>`}</div>
 ${ed?`<div class="acts"><button class="btn pri" data-a="new" data-v="work">+ Přidat záznam</button><button class="btn" data-a="copy" style="grid-column:1/-1">Jako minule (zkopírovat poslední pracovní den)</button></div>
 <div class="quick">${['dov','lek','nem','nv'].map(t=>`<button class="btn" data-a="new" data-v="${t}">${t==='nv'?'Náhr. volno':TYPES[t].l}</button>`).join('')}</div>`:`<p class="note">Měsíc je uzamčený, záznamy už nejde měnit. Pokud je potřeba opravit, napiš adminovi.</p>`}
 ${syncErr?`<p class="err" style="margin-top:14px">Nepodařilo se uložit na SharePoint: ${esc(syncErr)}. Záznamy jsou v telefonu a odešlou se znovu.</p><button class="btn sm" data-a="resync">Zkusit odeslat</button>`:''}`;
}
function rMonth(){
 const[y,m]=mk.split('-').map(Number),st=stats(viewP,mk);
 const rows=daysOf(mk).map(d=>{const E_=entsOf(viewP,d),h=E_.reduce((a,e)=>a+e.hours,0),dd=pd(d);const txt=E_.length?esc(E_.map(e=>e.type==='work'?nm('places',e.placeId):TYPES[e.type].l).filter((v,i,a)=>a.indexOf(v)===i).join(', ')):(isHol(d)?'státní svátek':isWork(d)&&d<=TODAY?'<span class="miss">chybí záznam</span>':'');return `<button class="mrow${isWork(d)?'':' we'}" data-a="goday" data-v="${d}"><span class="d">${dd.getDate()}.<small>${WD[dd.getDay()]}</small></span><span class="x">${txt}</span><span class="hh">${h?fh(h):''}</span></button>`}).join('');
 return `<div class="dayhead"><button class="nav" data-a="mon" data-v="-1" aria-label="Předchozí měsíc">‹</button><h2 style="text-transform:capitalize">${MON[m-1]}<small>${y}${viewP!==me?' · '+esc(nm('people',viewP)):''}</small></h2><button class="nav" data-a="mon" data-v="1" aria-label="Další měsíc">›</button></div>
 <div class="tags">${locked(mk)?'<span class="tag lock">🔒 uzamčeno</span>':'<span class="tag">otevřený měsíc</span>'}${loaded[mk]?'':'<span class="tag">načítám…</span>'}</div>
 <div class="sum"><div><b>${fh(st.c)}</b><span>započteno</span></div><div><b>${fh(st.fund)}</b><span>fond měsíce</span></div><div class="${st.saldo>=0?'pos':'neg'}"><b>${fsg(st.saldo)}</b><span>saldo k dnešku</span></div><div><b>${fh(st.dov)}</b><span>dovolená</span></div><div><b>${fh(st.lek)}</b><span>lékař</span></div><div class="${st.miss.length?'neg':''}"><b>${st.miss.length}</b><span>chybějící dny</span></div></div>
 <div>${rows}</div>`;
}
function rAdmin(){
 const tabs=[['prehled','Přehled'],['uzaverka','Uzávěrka'],['ridil','Kdo řídil?'],['lide','Lidé'],['cis','Číselníky'],['log','Log']];
 let h=`<div class="seg" style="margin-top:16px">${tabs.map(([k,l])=>`<button class="${admTab===k?'on':''}" data-a="adm" data-v="${k}">${l}</button>`).join('')}</div>`;
 const mm=pd(mk+'-01');
 const mnav=`<div class="dayhead" style="margin-top:4px"><button class="nav" data-a="mon" data-v="-1">‹</button><h2 style="font-size:22px;text-transform:capitalize">${MON[mm.getMonth()]} ${mm.getFullYear()}</h2><button class="nav" data-a="mon" data-v="1">›</button></div>`;
 if(admTab==='prehled'){h+=mnav+`<table class="tbl stack"><thead><tr><th>Pracovník</th><th class="n">Započteno</th><th class="n">Saldo</th><th class="n">Chybí dní</th></tr></thead><tbody>${S.people.filter(p=>p.active).map(p=>{const s=stats(p.id,mk);return `<tr><td><button class="btn sm" data-a="asp" data-v="${esc(p.id)}">${esc(p.name)}</button></td><td class="n">${fh(s.c)}</td><td class="n" style="color:${s.saldo<0?'var(--warn)':'var(--acc2)'}">${fsg(s.saldo)}</td><td class="n" style="${s.miss.length?'color:var(--warn);font-weight:700':''}">${s.miss.length}</td></tr>`}).join('')}</tbody></table><p class="note">Klepnutím na jméno se přepneš na jeho výkaz a můžeš ho opravit.</p>`;
  const fm={};S.entries.filter(e=>e.date.startsWith(mk)&&e.type==='work').forEach(e=>{const f=nm('firms',e.firmId);fm[f]=(fm[f]||0)+e.hours});h+=`<h3 class="sec">Hodiny podle firmy</h3><div class="box">${Object.entries(fm).map(([f,v])=>`<div class="item"><span class="nm">${esc(f)}</span><b>${fh(v)}</b></div>`).join('')||'<span class="note">Zatím nic.</span>'}</div><button class="btn sm" data-a="reload">Načíst znovu ze SharePointu</button>`}
 if(admTab==='uzaverka'){const auto=daysOf(mk).filter(isWork).length,o=S.months[mk]?.workdays||'';h+=mnav+`<div class="box"><label class="f" for="wd">Pracovních dní (automaticky ${auto}, bez víkendů a svátků)</label><input class="fi" id="wd" type="number" inputmode="numeric" min="0" max="31" placeholder="${auto}" value="${esc(o)}" data-c="wd"><p class="note">Fond měsíce: <b>${fh(fund(mk))}</b> na plný úvazek.</p></div><div class="box"><p style="margin:0 0 10px">${locked(mk)?'Měsíc je <b>uzamčený</b>. Pracovníci záznamy vidí, ale nemůžou je měnit. Ty můžeš opravovat dál, změny se logují.':'Měsíc je <b>otevřený</b>. Každý si může opravovat svoje záznamy.'}</p><button class="btn ${locked(mk)?'':'pri'}" style="width:100%" data-a="lock">${locked(mk)?'Odemknout měsíc':'🔒 Uzamknout měsíc'}</button></div><div class="box"><b>Export do Excelu</b><p class="note">Přijde v dalším kroku.</p></div>`}
 if(admTab==='ridil'){const R=S.entries.filter(e=>e.date===AS.rd&&e.carId&&(!AS.rc||e.carId===AS.rc)).sort((a,b)=>b.drove-a.drove);h+=`<div class="in2"><div><label class="f" for="rd">Datum</label><input class="fi" type="date" id="rd" value="${esc(AS.rd)}" data-c="rd"></div><div><label class="f" for="rc">Auto</label><select class="fi" id="rc" data-c="rc"><option value="">Všechna auta</option>${S.cars.map(x=>`<option value="${esc(x.id)}"${x.id===AS.rc?' selected':''}>${esc(x.name)}</option>`).join('')}</select></div></div><div class="list" style="margin-top:12px">${R.length?R.map(e=>`<div class="ent" style="cursor:default"><span class="t">${esc(nm('cars',e.carId))}: ${esc(nm('people',e.personId))}</span><span class="h" style="font-size:16px">${e.drove?'ŘÍDIL':'jel'}</span><span class="s">${esc(e.from)}–${esc(e.to)} · ${esc(nm('places',e.placeId))}</span></div>`).join(''):'<div class="empty">V tento den nikdo auto nezapsal.</div>'}</div>`}
 if(admTab==='lide'){h+=`<div class="box">${S.people.map(p=>`<div class="item${p.active?'':' off'}"><span class="nm"><b>${esc(p.name)}</b><br><span class="note" style="margin:0">${p.email?'účet '+esc(p.email):'sdílený účet technik@ · PIN '+esc(p.pin||'—')}${p.mail?' · e-mail '+esc(p.mail):''}${p.role==='admin'?' · admin':''}</span></span>${p.email?'':`<button class="btn sm" data-a="setpin" data-v="${esc(p.id)}">PIN</button>`}${p.id!==me?`<button class="btn sm" data-a="tgl" data-k="people" data-v="${esc(p.id)}">${p.active?'Skrýt':'Vrátit'}</button>`:''}</div>`).join('')}</div><h3 class="sec">Přidat člověka</h3><div class="box"><label class="f" for="np">Jméno</label><input class="fi" id="np" autocomplete="off"><label class="f" for="ne">Přihlašovací účet Microsoft (nech prázdné, pokud jede přes technik@)</label><input class="fi" id="ne" type="email" autocomplete="off" placeholder="jmeno@123sbat.onmicrosoft.com"><label class="f" for="nm2">E-mail (nepovinné)</label><input class="fi" id="nm2" type="email" autocomplete="off" placeholder="jmeno@sbat.cz"><div class="in2"><div><label class="f" for="npin">PIN (4 číslice)</label><input class="fi" id="npin" inputmode="numeric" maxlength="4" autocomplete="off"></div><div><label class="f" for="nr">Role</label><select class="fi" id="nr"><option value="prac">pracovník</option><option value="admin">admin</option></select></div></div><p class="err" id="perr"></p><button class="btn pri" style="width:100%" data-a="addp">Přidat</button></div>`}
 if(admTab==='cis'){const k=AS.ck,names={places:'Místa',acts:'Činnosti',firms:'Firmy',cars:'Auta'};h+=`<div class="seg pink">${Object.entries(names).map(([a,b])=>`<button class="${a===k?'on':''}" data-a="ck" data-v="${a}">${b}</button>`).join('')}</div><div class="addrow"><input class="fi" id="nitem" placeholder="Nová položka" autocomplete="off"><button class="btn" data-a="additem" data-k="${k}">Přidat</button></div><div class="box" style="margin-top:12px">${S[k].map(x=>`<div class="item${x.active?'':' off'}"><span class="nm">${esc(x.name)}</span><button class="btn sm" data-a="tgl" data-k="${k}" data-v="${esc(x.id)}">${x.active?'Skrýt':'Vrátit'}</button></div>`).join('')}</div><p class="note">Skrytá položka zmizí z nabídky, ale staré záznamy ji dál zobrazují.</p><h3 class="sec">Pauza</h3><div class="box"><div class="in2"><div><label class="f" for="so">Předvyplnit nad (h)</label><input class="fi" id="so" type="number" inputmode="decimal" step="0.5" value="${S.set.over}" data-c="so"></div><div><label class="f" for="sb">Pauza (min)</label><select class="fi" id="sb" data-c="sb">${[0,15,30,45,60].map(v=>`<option${v===S.set.brk?' selected':''}>${v}</option>`).join('')}</select></div></div><p class="note">Pracovník ji v každém záznamu může změnit.</p></div>`}
 if(admTab==='log'){const L_=remoteLog||S.log;h+=`<div class="box">${L_.length?L_.slice(0,80).map(l=>`<div class="item"><span class="nm">${esc(l.what)}<br><span class="note" style="margin:0">${esc(l.who)} · ${new Date(l.t).toLocaleString('cs-CZ')}</span></span></div>`).join(''):'<span class="note">Zatím žádné změny.</span>'}</div><p class="note">Celý log je na webu SBAT v seznamu Dochazka_Log.</p>`}
 return h;
}

/* ====== formulář ====== */
function openForm(e,type){
 if(e)F={...e,isNew:false,brkTouched:true};
 else{const last=S.entries.filter(x=>x.personId===viewP&&x.type==='work').sort((a,b)=>b.changedAt-a.changedAt)[0];F={id:uid(),personId:viewP,date:cur,type,placeId:last?.placeId||'',firmId:S.firms.find(f=>f.name==='SBAT')?.id||S.firms[0]?.id,actId:'',note:'',from:last?.from||'07:00',to:last?.to||'15:30',brk:0,carId:'',drove:false,hours:8,isNew:true,brkTouched:false,tplTo:last?.to||'15:30'};chainTimes();if(type==='work')F.brk=autoBrk()}
 rForm();$('sheet').classList.add('on');
}
function chainTimes(){const prev=S.entries.filter(e=>e.personId===F.personId&&e.date===F.date&&e.type==='work'&&e.id!==F.id).map(e=>e.to).sort().pop();if(!prev)return;const fm=tm(prev),tt=tm(F.tplTo);F.from=prev;F.to=tt>fm?F.tplTo:TIMES.find(t=>tm(t)>=fm+60)||F.tplTo}
function autoBrk(){return (tm(F.to)-tm(F.from))/60>S.set.over?S.set.brk:0}
const opts=(k,sel,blank)=>{const recent=k==='places'?[...new Set(S.entries.filter(x=>x.personId===viewP&&x.placeId).sort((a,b)=>b.changedAt-a.changedAt).map(x=>x.placeId))].slice(0,5).filter(id=>byId('places',id)?.active):[];const all=S[k].filter(x=>x.active||x.id===sel);const o=x=>`<option value="${esc(x.id)}"${x.id===sel?' selected':''}>${esc(x.name)}</option>`;return (blank?`<option value="">${blank}</option>`:'')+(recent.length?`<optgroup label="Naposledy">${recent.map(id=>o(byId('places',id))).join('')}</optgroup><optgroup label="Všechna místa">${all.map(o).join('')}</optgroup>`:all.map(o).join(''))};
function rForm(){
 const w=F.type==='work';if(w)F.hours=calcH(F);
 const tsel=(k,v)=>`<select class="fi" id="${k}" data-c="${k}">${(TIMES.includes(v)?TIMES:[...TIMES,v].sort()).map(t=>`<option${t===v?' selected':''}>${t}</option>`).join('')}</select>`;
 $('panel').innerHTML=`<h3>${F.isNew?'Nový záznam':'Upravit záznam'}</h3>
 <div class="seg${w?'':' pink'}">${Object.entries(TYPES).map(([k,t])=>`<button class="${F.type===k?'on':''}" data-a="ftype" data-v="${k}">${t.l}</button>`).join('')}</div>
 <label class="f" for="fd">Datum</label><input class="fi" type="date" id="fd" value="${esc(F.date)}" data-c="fd">
 ${w?`<label class="f" for="fp">Místo</label><select class="fi" id="fp" data-c="fp">${opts('places',F.placeId,'— vyber místo —')}</select>
 <div class="in2"><div><label class="f" for="ff">Pro firmu</label><select class="fi" id="ff" data-c="ff">${opts('firms',F.firmId)}</select></div><div><label class="f" for="fa">Činnost</label><select class="fi" id="fa" data-c="fa">${opts('acts',F.actId,'— vlastní popis —')}</select></div></div>
 <label class="f" for="fn">Popis / poznámka</label><input class="fi" id="fn" value="${esc(F.note)}" data-c="fn" placeholder="např. 4. NP, příprava rozvaděčů" autocomplete="off">
 <div class="in2"><div><label class="f" for="from">Od</label>${tsel('from',F.from)}</div><div><label class="f" for="to">Do</label>${tsel('to',F.to)}</div></div>
 <label class="f">Pauza</label><div class="seg">${[0,15,30,45,60].map(v=>`<button class="${+F.brk===v?'on':''}" data-a="fbrk" data-v="${v}">${v} min</button>`).join('')}</div>
 <div class="in2"><div><label class="f" for="fc">Auto</label><select class="fi" id="fc" data-c="fc">${opts('cars',F.carId,'— bez auta —')}</select></div><div><label class="f">&nbsp;</label><label class="sw"><input type="checkbox" data-c="fdr" ${F.drove?'checked':''} ${F.carId?'':'disabled'}> Řídil jsem</label></div></div>
 <label class="sw" style="margin-top:6px"><input type="checkbox" data-c="fhome" ${F.home?'checked':''}> Z domova (home office)</label>`
 :`<label class="f">Hodin</label><div class="seg pink">${[8,6,4,2].map(v=>`<button class="${+F.hours===v?'on':''}" data-a="fhrs" data-v="${v}">${v===8?'celý den (8 h)':v+' h'}</button>`).join('')}</div><input class="fi" type="number" inputmode="decimal" step="0.5" min="0" max="24" value="${esc(F.hours)}" data-c="fh" aria-label="Počet hodin">
 <label class="f" for="fn">Poznámka</label><input class="fi" id="fn" value="${esc(F.note)}" data-c="fn" autocomplete="off">
 <p class="note">${TYPES[F.type].n?'Započítává se do odpracovaného fondu.':'Nezapočítává se do odpracovaných hodin, jen se eviduje.'}</p>`}
 <div class="calc"><span>${w?'Odpracováno':'Evidováno'}</span><strong id="fcalc">${fh(F.hours)}</strong></div>
 <p class="err" id="ferr"></p>
 <div class="row3"><button class="btn pri wide" data-a="fsave">Uložit</button>${F.isNew?'':'<button class="btn dang" data-a="fdel">Smazat</button>'}<button class="btn${F.isNew?' wide':''}" data-a="fclose">Zrušit</button></div>`;
}
function fErr(){if(!canEdit(F.date))return 'Tento měsíc je uzamčený.';if(F.type!=='work')return +F.hours>0&&+F.hours<=24?'':'Zadej počet hodin.';if(!F.placeId)return 'Vyber místo.';if(tm(F.to)<=tm(F.from))return '„Do“ musí být později než „Od“.';const ov=S.entries.find(e=>e.id!==F.id&&e.personId===F.personId&&e.date===F.date&&e.type==='work'&&tm(F.from)<tm(e.to)&&tm(e.from)<tm(F.to));if(ov)return `Překrývá se se záznamem ${ov.from}–${ov.to} (${nm('places',ov.placeId)}).`;return ''}
const closeForm=()=>{$('sheet').classList.remove('on');F=null};

let tmr;function toast(msg,undo){const t=$('toast');t.innerHTML=`<span>${esc(msg)}</span>${undo?'<button data-a="undo">Vrátit</button>':''}`;t.classList.add('on');toast.undo=undo;clearTimeout(tmr);tmr=setTimeout(()=>t.classList.remove('on'),5000)}
function setMe(id){me=id;viewP=id;pinFor=null;persist();ensureMonths([cur.slice(0,7),addM(cur.slice(0,7),-1)])}

/* ====== události ====== */
document.addEventListener('click',async ev=>{
 const b=ev.target.closest('[data-a]');if(!b){if(ev.target.id==='sheet')closeForm();return}
 const a=b.dataset.a,v=b.dataset.v;
 if(a==='signin'){pca.loginRedirect({scopes:CFG.scopes});return}
 if(a==='msout'){try{localStorage.removeItem(KEY)}catch(e){}if(MOCK){location.reload();return}pca.logoutRedirect({account});return}
 if(a==='retry'){start();return}
 if(a==='setup'){b.disabled=true;try{phase='boot';await setupLists();await afterConnect()}catch(e){phase='error';bootMsg='Zakládání seznamů selhalo: '+e.message;render()}return}
 if(a==='pick'){const p=byId('people',v);if(!p.pin){setMe(v)}else{pinFor=v;pinBuf=''}render();return}
 if(a==='pin'){pinBuf+=v;if(pinBuf.length===4){const p=byId('people',pinFor);if(pinBuf===String(p.pin)){setMe(pinFor)}else{pinBuf='';render();$('pinerr').textContent='Špatný PIN';return}}render();return}
 if(a==='pindel'){pinBuf=pinBuf.slice(0,-1);render();return}
 if(a==='pinback'){pinFor=null;render();return}
 if(a==='logout'){if(meP()?.email){if(MOCK){location.reload();return}pca.logoutRedirect({account});return}me=null;persist();view='day';render();return}
 if(a==='tab'){view=v;if(v==='month')mk=cur.slice(0,7);render();ensureMonths([mk]);return}
 if(a==='day'){cur=addD(cur,+v);render();ensureMonths([cur.slice(0,7)]);return}
 if(a==='today'){cur=TODAY;render();return}
 if(a==='mon'){mk=addM(mk,+v);render();ensureMonths([mk]);return}
 if(a==='goday'){cur=v;view='day';render();return}
 if(a==='new'){openForm(null,v);return}
 if(a==='edit'){const e=byId('entries',v);if(!canEdit(e.date)){toast('Měsíc je uzamčený.');return}openForm(e);return}
 if(a==='copy'){let d=addD(cur,-1),src=[];for(let i=0;i<31&&!src.length;i++,d=addD(d,-1))src=entsOf(viewP,d).filter(e=>e.type==='work');if(!src.length){toast('Nenašel jsem žádný předchozí pracovní záznam.');return}const sd=src[0].date;if(entsOf(viewP,cur).some(e=>e.type==='work')){toast('Na tento den už záznamy jsou.');return}const n=src.map(({sp,...e})=>({...e,id:uid(),date:cur,changedBy:me,changedAt:Date.now()}));S.entries.push(...n);n.forEach(saveEnt);log(`Zkopírováno ${n.length}× z ${dm(sd)} → ${descr(n[0])}`);render();toast(`Zkopírováno z ${dm(sd)}`,()=>{S.entries=S.entries.filter(e=>!n.includes(e));n.forEach(delEnt);render()});return}
 if(a==='undo'){toast.undo&&toast.undo();$('toast').classList.remove('on');return}
 if(a==='resync'){syncErr='';flush();render();return}
 if(a==='ftype'){F.type=v;if(v==='work'&&!F.from){F.from='07:00';F.to='15:30';F.firmId=F.firmId||S.firms[0]?.id;F.brk=autoBrk()}if(v!=='work'&&F.isNew)F.hours=8;if(v!=='work'&&!(+F.hours>0&&F.hours<=24))F.hours=8;rForm();return}
 if(a==='fbrk'){F.brk=+v;F.brkTouched=true;rForm();return}
 if(a==='fhrs'){F.hours=+v;rForm();return}
 if(a==='fclose'){closeForm();return}
 if(a==='fsave'){const er=fErr();if(er){$('ferr').textContent=er;return}const{isNew,brkTouched,sp,...e}=F;if(e.type!=='work'){delete e.placeId;e.from='';e.to='';e.carId='';e.drove=false;e.home=false}e.hours=calcH(e);e.changedBy=me;e.changedAt=Date.now();const i=S.entries.findIndex(x=>x.id===e.id);if(i<0)S.entries.push(e);else S.entries[i]=e;saveEnt(e);log((isNew?'Nový: ':'Upraveno: ')+descr(e));cur=e.date;closeForm();render();toast(navigator.onLine?'Uloženo':'Uloženo v telefonu, odešle se po připojení');return}
 if(a==='fdel'){const old=byId('entries',F.id);S.entries=S.entries.filter(x=>x.id!==F.id);delEnt(old);log('Smazáno: '+descr(old));closeForm();render();toast('Smazáno',()=>{const{sp,...o}=old;S.entries.push(o);saveEnt(o);render()});return}
 if(a==='adm'){admTab=v;render();if(v==='log'&&ready&&navigator.onLine){try{const it=await gAll(LB('log')+'?expand=fields(select=Title,Kdo)&$top=999');remoteLog=it.map(i=>({t:Date.parse(i.createdDateTime),who:i.fields.Kdo||'',what:i.fields.Title||''})).sort((x,y)=>y.t-x.t);render()}catch(e){}}if(v==='prehled'||v==='uzaverka')ensureMonths([mk]);return}
 if(a==='reload'){loaded={};await loadCfg().catch(e=>syncErr=e.message);ensureMonths([mk,cur.slice(0,7)],true);toast('Načteno');return}
 if(a==='asp'){viewP=v;view='day';cur=TODAY;render();return}
 if(a==='lock'){S.months[mk]={...S.months[mk],locked:!locked(mk)};saveCfg('months');log((locked(mk)?'Uzamčen':'Odemčen')+' měsíc '+mk);render();return}
 if(a==='ck'){AS.ck=v;render();return}
 if(a==='additem'){const k=b.dataset.k,n=$('nitem').value.trim();if(!n)return;if(S[k].some(x=>x.name.toLowerCase()===n.toLowerCase())){toast('Už v seznamu je.');return}S[k].push({id:uid(),name:n,active:true});saveCfg(k);log('Přidáno do číselníku: '+n);render();return}
 if(a==='tgl'){const k=b.dataset.k,x=byId(k,v);x.active=!x.active;saveCfg(k);log((x.active?'Vráceno: ':'Skryto: ')+x.name);render();return}
 if(a==='setpin'){const p=byId('people',v);b.closest('.item').insertAdjacentHTML('beforeend',`<input class="fi" style="width:90px;min-height:40px" inputmode="numeric" maxlength="4" value="${esc(p.pin)}" data-c="pinset" data-v="${esc(v)}" aria-label="Nový PIN">`);b.remove();return}
 if(a==='addp'){const n=$('np').value.trim(),em=$('ne').value.trim().toLowerCase(),pin=$('npin').value.trim();if(!n){$('perr').textContent='Zadej jméno.';return}if(!em&&!/^\d{4}$/.test(pin)){$('perr').textContent='Bez Microsoft účtu je potřeba PIN ze 4 číslic.';return}if(em&&S.people.some(p=>p.email===em)){$('perr').textContent='Tento účet už někdo má.';return}S.people.push({id:uid(),name:n,email:em,mail:$('nm2').value.trim(),pin:em?'':pin,role:$('nr').value,active:true});saveCfg('people');log('Přidán člověk: '+n);render();toast('Přidáno: '+n);return}
});
document.addEventListener('change',ev=>{
 const t=ev.target,c=t.dataset.c;if(!c)return;
 if(c==='viewP'){viewP=t.value;render();return}
 if(c==='wd'){const n=parseInt(t.value);S.months[mk]={...S.months[mk],workdays:n>0?n:null};saveCfg('months');render();return}
 if(c==='rd'){AS.rd=t.value;render();ensureMonths([t.value.slice(0,7)]);return}
 if(c==='rc'){AS.rc=t.value;render();return}
 if(c==='so'){S.set.over=+t.value||0;saveCfg('set');return}
 if(c==='sb'){S.set.brk=+t.value;saveCfg('set');return}
 if(c==='pinset'){if(/^\d{4}$/.test(t.value)){const p=byId('people',t.dataset.v);p.pin=t.value;saveCfg('people');log('Změněn PIN: '+p.name);render();toast('PIN uložen')}else toast('PIN musí mít 4 číslice');return}
 if(!F)return;
 const map={fd:'date',fp:'placeId',ff:'firmId',fa:'actId',fn:'note',from:'from',to:'to',fc:'carId',fh:'hours'};
 if(c==='fdr'){F.drove=t.checked;return}
 if(c==='fhome'){F.home=t.checked;return}
 if(map[c])F[map[c]]=c==='fh'?+t.value:t.value;
 if(c==='fd'&&F.isNew&&F.type==='work'){chainTimes();if(!F.brkTouched)F.brk=autoBrk()}
 if(c==='fc'&&!F.carId)F.drove=false;
 if((c==='from'||c==='to')&&!F.brkTouched)F.brk=autoBrk();
 if(c==='fn')return;if(c==='fh'){$('fcalc').textContent=fh(F.hours);return}
 rForm();
});
document.addEventListener('input',ev=>{if(ev.target.dataset.c==='fn'&&F)F.note=ev.target.value});
addEventListener('online',()=>{flush();renderSync()});
addEventListener('offline',renderSync);
document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible'&&ready){flush();loadCfg().then(()=>ensureMonths([cur.slice(0,7),mk],true)).catch(()=>{})}});

/* ====== start ====== */
let hasHome=false;
async function ensureHomeCol(){try{const cols=await gAll(`/sites/${siteId}/lists/${listIds.ent}/columns?$select=id,name`);hasHome=cols.some(c=>c.name==='Domov');if(!hasHome&&upn()===CFG.admin){await g('POST',`/sites/${siteId}/lists/${listIds.ent}/columns`,{name:'Domov',boolean:{}});hasHome=true}}catch(e){console.warn('Domov',e)}}
async function afterConnect(){
 bootMsg='Načítám data…';render();
 await ensureHomeCol();
 await loadCfg();
 ready=true;phase='app';
 const mine=S.people.find(p=>p.active&&p.email&&p.email.toLowerCase()===upn());
 if(mine){me=mine.id}else if(me&&byId('people',me)?.email)me=null;
 viewP=me;persist();
 await ensureMonths([cur.slice(0,7),addM(cur.slice(0,7),-1)],true);
 render();flush();
}
async function start(){
 phase='boot';bootMsg='Přihlašuji…';render();
 try{await authInit()}catch(e){phase='error';bootMsg='Přihlášení selhalo: '+e.message;render();return}
 if(!account){phase='signin';render();return}
 if(!navigator.onLine&&siteId&&S.people.length){ready=true;phase='app';viewP=me;render();return}
 try{
  bootMsg='Připojuji se k SharePointu…';render();
  const ok=await connect();
  if(!ok){phase=upn()===CFG.admin?'setup':'notready';render();return}
  await afterConnect();
 }catch(e){
  if(siteId&&S.people.length){ready=true;phase='app';viewP=me;syncErr=e.message;render();return}
  phase='error';bootMsg=e.message;render();
 }
}
if('serviceWorker'in navigator&&!MOCK&&location.protocol==='https:')navigator.serviceWorker.register('sw.js').catch(()=>{});

/* ====== simulace SharePointu pro test (?mock&as=kopacka|technik|smola) ====== */
function mockG(method,path,body){
 let db;try{db=JSON.parse(localStorage.getItem('mockdb'))}catch(e){}db=db||{lists:{},n:1};
 const done=r=>{localStorage.setItem('mockdb',JSON.stringify(db));return new Promise(res=>setTimeout(()=>res(JSON.parse(JSON.stringify(r??null))),30))};
 const fail=(s,m)=>{const e=new Error(m);e.status=s;return Promise.reject(e)};
 if(localStorage.getItem('mockoffline'))return fail(0,'Failed to fetch');
 const p=path.split('?')[0],q=new URLSearchParams(path.split('?')[1]||'');
 if(/^\/sites\/[^/]+:/.test(p))return done({id:'site1'});
 if(p==='/sites/site1/lists'&&method==='GET')return done({value:Object.entries(db.lists).map(([id,l])=>({id,displayName:l.name}))});
 if(p==='/sites/site1/lists'&&method==='POST'){const id='L'+db.n++;db.lists[id]={name:body.displayName,items:{}};return done({id})}
 let m=p.match(/^\/sites\/site1\/lists\/([^/]+)\/columns/);if(m){const L=db.lists[m[1]];L.cols=L.cols||['Mesic'];if(method==='POST'&&body?.name)L.cols.push(body.name);return done(method==='GET'?{value:L.cols.map((n,i)=>({id:'c'+i,name:n}))}:{})}
 m=p.match(/^\/sites\/site1\/lists\/([^/]+)\/items(?:\/([^/]+))?(\/fields)?$/);
 if(m){const L=db.lists[m[1]];if(!L)return fail(404,'list');
  if(method==='GET'){let it=Object.entries(L.items).map(([id,x])=>({id,createdDateTime:x.created,fields:x.fields}));const f=q.get('$filter');if(f){const mm=f.match(/fields\/Mesic eq '([^']+)'/);if(mm)it=it.filter(i=>i.fields.Mesic===mm[1])}return done({value:it})}
  if(method==='POST'){const id=String(db.n++);L.items[id]={fields:body.fields,created:new Date().toISOString()};return done({id})}
  if(!L.items[m[2]])return fail(404,'item');
  if(method==='PATCH'){Object.assign(L.items[m[2]].fields,body);return done({})}
  if(method==='DELETE'){delete L.items[m[2]];return done(null)}}
 return fail(400,'mock: '+method+' '+path);
}
start();
}
