import {initializeApp} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js';
import {getAuth,onAuthStateChanged,signInWithEmailAndPassword,createUserWithEmailAndPassword,sendPasswordResetEmail,sendEmailVerification,updateProfile,signOut,GoogleAuthProvider,signInWithPopup} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js';
import {initializeFirestore,persistentLocalCache,persistentMultipleTabManager,doc as fdoc,collection as fcol,getDoc,getDocs,setDoc,updateDoc,deleteDoc,onSnapshot as fsnap,query as fquery,orderBy as forder,limit as flimit} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js';
import {firebaseConfig,OWNER_EMAIL,ENV} from './firebase-config.js';
const APP_VERSION='2.0.12042310';


const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG='http://schemas.openxmlformats.org/package/2006/relationships';
const XMLNS_XML='http://www.w3.org/XML/1998/namespace';
const STATUSES=['DONE','ONGOING','NOT DONE'];
/* rigging and lifting jobs (pre-rigging, pre lifting, lifting aid…) always belong to the Lifting trade, marked or not */
const LIFT_RE=/rigg|lift/i;
function liftingRule(act,secTrades,trades){if(!LIFT_RE.test(String(act||'')))return trades;
  const t=secTrades.find(x=>/lift/i.test(x.name));if(t&&!trades.some(x=>x.col===t.col))trades.push({col:t.col,name:t.name});return trades}
const BLOCKERS=[
  ['Scaffold not ready','Scaffolding'],
  ['Permit / isolation','Permits'],
  ['Crane / lifting not available','Lifting'],
  ['Lifting plan / AP','Lifting'],
  ['QC hold / inspection','QC'],
  ['Material not on site','Materials'],
  ['Access / area clash','Area coordination'],
  ['Manpower','Resourcing'],
  ['Drawing / engineering query','Engineering'],
  ['Time ran out','Planning'],
  ['Other','Other']
];
const STORE_KEY='dabsNight.v1';

let doc=null;      // parsed DABS {fileName, sections:[{title,trades,items}]}
let bytes=null;    // original file Uint8Array
let st={};         // per item state {status:{col:val}, blockers:[], note:'', extra:[cols], open:bool}
let prepBy='';
let filter={view:'all',level:null};
let added=[];      // activities added on the night, not on the DABS
const itemsOfAll=si=>[...doc.sections[si].items,...added.filter(a=>a.sec===si)];
const itemsOf=si=>itemsOfAll(si).filter(it=>!(st[it.id]&&st[it.id].rm));   // removed on the night: kept, but out of the list
const allItems=()=>doc.sections.flatMap((s,i)=>itemsOf(i));

/* ---------- utils ---------- */
const $=s=>document.querySelector(s);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
function colNum(c){let n=0;for(const ch of c)n=n*26+ch.charCodeAt(0)-64;return n}
function colName(n){let s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
function splitRef(r){const m=/^([A-Z]+)(\d+)$/.exec(r);return [colNum(m[1]),+m[2]]}
const parseXml=s=>new DOMParser().parseFromString(s,'application/xml');
const serXml=d=>new XMLSerializer().serializeToString(d);
const kids=(el,name)=>Array.from(el.children).filter(c=>c.localName===name);
const kid=(el,name)=>kids(el,name)[0]||null;
function toast(msg){const t=$('#toast');t.textContent=msg;t.hidden=false;clearTimeout(toast._t);toast._t=setTimeout(()=>t.hidden=true,2200)}
function b64enc(u8){let s='';for(let i=0;i<u8.length;i+=0x8000)s+=String.fromCharCode.apply(null,u8.subarray(i,i+0x8000));return btoa(s)}
function b64dec(b){const s=atob(b);const u=new Uint8Array(s.length);for(let i=0;i<s.length;i++)u[i]=s.charCodeAt(i);return u}
function fmtLevel(v){if(typeof v==='number'){const s=v.toFixed(2);return v>0?'+'+s:s}const t=String(v??'').trim();return t||'—'}
function rowStatus(it){
  const s=st[it.id];const vals=allCols(it).map(c=>s.status[c]||null);
  if(!vals.length)return null;
  if(vals.every(v=>v==='DONE'))return 'DONE';
  if(vals.every(v=>v==='NOT DONE'))return 'NOT DONE';
  if(vals.some(v=>v==='DONE'||v==='ONGOING'))return 'ONGOING';
  if(vals.every(v=>v===null))return null;
  return 'NOT DONE';
}
const allCols=it=>[...new Set([...it.trades.map(t=>t.col),...(st[it.id]?.extra||[])])];   // a trade counts once, however it was added

/* ---------- xlsx reading ---------- */
async function sheetPaths(zip){
  const wb=parseXml(await zip.file('xl/workbook.xml').async('string'));
  const sheet=wb.getElementsByTagNameNS(NS,'sheet')[0];
  const rid=sheet.getAttributeNS(RNS,'id');
  const rels=parseXml(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
  let target=null;
  for(const r of rels.getElementsByTagNameNS(PKG,'Relationship'))if(r.getAttribute('Id')===rid)target=r.getAttribute('Target');
  if(!target)throw new Error('Could not find the first worksheet in this file.');
  const path=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
  return {path,name:sheet.getAttribute('name')};
}
async function readShared(zip){
  const f=zip.file('xl/sharedStrings.xml');if(!f)return [];
  const d=parseXml(await f.async('string'));
  return Array.from(d.getElementsByTagNameNS(NS,'si')).map(si=>{
    let s='';for(const t of si.getElementsByTagNameNS(NS,'t')){if(t.parentNode.localName==='rPh')continue;s+=t.textContent}return s});
}
function cellValue(c,ss){
  const t=c.getAttribute('t');
  if(t==='inlineStr'){let s='';for(const x of c.getElementsByTagNameNS(NS,'t'))s+=x.textContent;return s}
  const v=kid(c,'v');if(!v)return null;
  if(t==='s')return ss[+v.textContent]??'';
  if(t==='str'||t==='e')return v.textContent;
  if(t==='b')return v.textContent==='1';
  const n=Number(v.textContent);return isNaN(n)?v.textContent:n;
}
async function parseDabs(u8,fileName){
  const zip=await JSZip.loadAsync(u8);
  const {path}=await sheetPaths(zip);
  const ss=await readShared(zip);
  const sx=parseXml(await zip.file(path).async('string'));
  const grid=new Map();let maxRow=0;
  for(const c of sx.getElementsByTagNameNS(NS,'c')){
    const [col,row]=splitRef(c.getAttribute('r'));const v=cellValue(c,ss);
    if(v!==null&&v!=='')grid.set(row+','+col,v);if(row>maxRow)maxRow=row;
  }
  const own=(r,c)=>{const v=grid.get(r+','+c);return v==null?'':v};
  const merged=new Map(grid);
  for(const m of sx.getElementsByTagNameNS(NS,'mergeCell')){
    const [a,b]=m.getAttribute('ref').split(':');if(!b)continue;
    const [c1,r1]=splitRef(a),[c2,r2]=splitRef(b);const v=grid.get(r1+','+c1);
    if(v==null)continue;for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)merged.set(r+','+c,v);
  }
  const mv=(r,c)=>{const v=merged.get(r+','+c);return v==null?'':v};
  const txt=v=>String(v??'').trim();
  // header rows
  const headers=[];
  for(let r=1;r<=maxRow;r++){
    for(let c=1;c<=60;c++){if(txt(own(r,c)).toLowerCase()==='activity description'){headers.push({row:r,actCol:c});break}}
  }
  if(!headers.length)throw new Error('No "Activity Description" header found. Is this a DABS handover sheet?');
  const sections=[];
  headers.forEach((h,i)=>{
    const cols={};const hdr=[];
    for(let c=1;c<=60;c++){const t=txt(own(h.row,c));if(t)hdr.push([c,t])}
    for(const [c,t] of hdr){const l=t.toLowerCase();
      if(l==='level')cols.level=c;else if(l==='shift')cols.shift=c;else if(l.startsWith('black'))cols.bh=c;
      else if(l.includes('remark')||l.includes('blocker'))cols.remark=c;}
    cols.act=h.actCol;
    const before=hdr.filter(([c])=>c<h.actCol&&![cols.level,cols.shift,cols.bh].includes(c));
    cols.tag=before.length?before[before.length-1][0]:h.actCol-1;
    const tagLabel=before.length?before[before.length-1][1]:'Tag';
    const trades=hdr.filter(([c])=>c>h.actCol&&c!==cols.remark&&(!cols.remark||c<cols.remark)).map(([c,t])=>({col:c,name:t}));
    if(!cols.remark)cols.remark=(trades.length?trades[trades.length-1].col:h.actCol)+1;
    // the title is the text row just above the header; a row of the previous table (a job with a tag or activity, or a bare number) is not a title
    let title='';let titleRow=h.row;const stop=i>0?headers[i-1].row+1:1;
    for(let r=h.row-1;r>=Math.max(stop,h.row-4);r--){const vals=[];for(let c=1;c<=20;c++){const t=txt(own(r,c));if(t)vals.push(t)}
      if(!vals.length)continue;
      const isJob=txt(own(r,cols.act))||txt(own(r,cols.tag))||txt(own(r,h.actCol));
      if(isJob||!/[a-z]{2}/i.test(vals[0])||/^[+-]?\d+(\.\d+)?$/.test(vals[0]))break;
      title=vals[0];titleRow=r;for(let c=1;c<=20;c++)if(txt(own(r,c))){h.titleCol=c;break}break}
    h.titleRow=titleRow;
    if(!title){const tn=trades.map(t=>t.name).join(' ');
      const kind=/spool/i.test(tagLabel)?'Spool':/support/i.test(tagLabel)?'Support':/pip/i.test(tn)?'Spool':/plat/i.test(tn)?'Support':'';
      title=kind?'DABS '+kind:'Section '+(i+1);h.titleCol=cols.level||1}
    sections.push({title,header:h.row,titleRow,titleCol:h.titleCol||cols.level||1,hdr,cols,trades,tagLabel,items:[]});
  });
  sections.forEach((s,i)=>{
    const end=i+1<headers.length?headers[i+1].titleRow-1:maxRow;
    for(let r=s.header+1;r<=end;r++){
      const act=txt(own(r,s.cols.act)),tag=txt(own(r,s.cols.tag));
      if(!act&&!tag)continue;
      const trades=[];const pre={};const raw={};
      for(const t of s.trades){raw[t.col]=txt(own(r,t.col));const v=normStatusWord(raw[t.col]);
        if(v==='X'||STATUSES.includes(v)){trades.push(t);if(STATUSES.includes(v))pre[t.col]=v}}
      liftingRule(act,s.trades,trades);
      s.items.push({id:i+'-'+r,row:r,sec:i,level:fmtLevel(s.cols.level?own(r,s.cols.level):''),
        shift:txt(own(r,s.cols.shift)),bh:txt(mv(r,s.cols.bh)),tag,act,dayRemark:txt(own(r,s.cols.remark)),trades,pre,raw});
    }
  });
  const shortName=t=>t.replace(/^dabs\s*/i,'').replace(/\s+\d.*$/,'').trim()||t;
  sections.forEach(s=>s.short=shortName(s.title));
  return {fileName,sections};
}

/* ---------- state ---------- */
function blankState(it){return {status:{...(it.pre||{})},blockers:[],note:'',extra:[],hist:[]}}
function initState(){for(const it of allItems())if(!st[it.id])st[it.id]=blankState(it)}

/* ---------- where the data lives (test copy uses its own collections) ---------- */
const P=n=>(ENV==='live'?'':'test_')+n;
const LIVE=n=>n;

/* ---------- shared store (Firebase, works offline and syncs when signal returns) ---------- */
let db=null,authUser=null,canWrite=false,isAdmin=false,ready=false;
let nights=[],olderNights=[],cur=null,unsubItems=null,unsubNights=null,opening=false;
const NIGHTS_ON_OPEN=30;
const meta={currentId:null,prepBy:''};
const LOCAL='dabsNight.pwa.'+ENV;
function loadLocal(){try{Object.assign(meta,JSON.parse(localStorage.getItem(LOCAL)||'{}'))}catch(e){}}
function saveLocal(){try{localStorage.setItem(LOCAL,JSON.stringify(meta))}catch(e){}}
const myName=()=>(authUser&&(authUser.displayName||(authUser.email||'').split('@')[0]))||'';
const allNights=()=>{const m=new Map();for(const n of [...olderNights,...nights])m.set(n.id,n);return [...m.values()]};
const byDate=()=>allNights().sort((a,b)=>b.loadedAt-a.loadedAt);
const latest=()=>nights.slice().sort((a,b)=>b.loadedAt-a.loadedAt)[0]||null;
const fmtTime=t=>new Date(t).toLocaleTimeString('en-GB',{hour:'2-digit',minute:'2-digit'});
const fmtDT=t=>new Date(t).toLocaleString('en-GB',{day:'numeric',month:'short',hour:'2-digit',minute:'2-digit'});
const MONTHS=['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
function nightLabel(d,loadedAt){
  const m=/(\d{1,2})(?:st|nd|rd|th)?[\s\-.]*([A-Za-z]{3})/.exec(d.sections.map(s=>s.title).join(' '));
  if(m)return m[1]+' '+m[2][0].toUpperCase()+m[2].slice(1,3).toLowerCase();
  return new Date(loadedAt).toLocaleDateString('en-GB',{day:'numeric',month:'short'});
}
/* The night's date, read from the DABS title ("28th-Oct Night"); the year is the one closest to the upload day. */
function dateKeyFrom(text,around){
  let m=null;for(const x of String(text||'').matchAll(/(\d{1,2})(?:st|nd|rd|th)?[\s\-.]*([A-Za-z]{3})/g)){if(MONTHS.includes(x[2].toLowerCase())&&+x[1]>=1&&+x[1]<=31){m=x;break}}
  if(!m)return null;const mon=MONTHS.indexOf(m[2].toLowerCase());const day=+m[1];
  const base=new Date(around||Date.now());let best=null;
  for(const y of [base.getFullYear()-1,base.getFullYear(),base.getFullYear()+1]){
    const t=new Date(y,mon,day).getTime();if(!best||Math.abs(t-base)<Math.abs(best-base))best=t}
  const d=new Date(best);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}
/* a date in a file name: "28 Oct", "28.10.26", "28-10-2026" or "2026-10-28" */
function fileDateKey(name,around){
  const n=String(name||'').replace(/\.xlsx?$/i,'');const t=dateKeyFrom(n,around);if(t)return t;
  let m=/(20\d{2})[-_.](\d{1,2})[-_.](\d{1,2})/.exec(n);if(m&&+m[2]<=12&&+m[3]<=31)return m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0');
  m=/(?:^|\D)(\d{1,2})[-_.](\d{1,2})(?:[-_.](\d{2,4}))?(?:\D|$)/.exec(n);
  if(m&&+m[1]>=1&&+m[1]<=31&&+m[2]>=1&&+m[2]<=12){
    if(m[3]){const y=m[3].length===2?2000+ +m[3]:+m[3];return y+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0')}
    const base=new Date(around||Date.now());let best=null;for(const y of [base.getFullYear()-1,base.getFullYear(),base.getFullYear()+1]){const tt=new Date(y,+m[2]-1,+m[1]).getTime();if(best==null||Math.abs(tt-base)<Math.abs(best-base))best=tt}
    const d=new Date(best);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')}
  return null;
}
/* tonight's date: after midnight it is still the night that started the evening before */
function tonightKey(now){const d=new Date(now||Date.now());if(d.getHours()<12)d.setDate(d.getDate()-1);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')}
const keyLabel=k=>{const [y,m,d]=k.split('-').map(Number);return new Date(y,m-1,d).toLocaleDateString('en-GB',{day:'numeric',month:'short'})};
const keyLong=k=>{const [y,m,d]=k.split('-').map(Number);return new Date(y,m-1,d).toLocaleDateString('en-GB',{weekday:'short',day:'numeric',month:'short',year:'numeric'})};
/* when the title, the file name and tonight do not agree, ask which night the DABS is for */
function askNight(seen,def){
  return new Promise(res=>{
    const row=(t,k)=>`<div class="seen">${t}: <b>${k?esc(keyLong(k)):'no date found'}</b></div>`;
    openView('nightAsk',`<h3>Which night?</h3><div class="ndq">
      <p>The dates on this DABS do not match.</p>
      ${row('Excel title',seen.title)}${row('File name',seen.file)}${row('Tonight',seen.today)}
      <label for="nq_date">Load it for the night of<input type="date" id="nq_date" value="${def}" data-title="${seen.title||''}" data-file="${seen.file||''}"></label>
      <div class="grid2"><button class="btn alt" type="button" id="nqNo">Cancel</button><button class="btn" type="button" id="nqYes">Load</button></div></div>`);
    $('#nqNo').onclick=()=>{closeSheet();res(null)};
    $('#nqYes').onclick=()=>{const v=$('#nq_date').value;if(!v){toast('Pick a date');return}closeSheet();res(v)};
  });
}
const docDateKey=(d,around)=>dateKeyFrom(d.sections.map(s=>s.title).join(' '),around);
const nightDateKey=n=>n.dateKey||dateKeyFrom(n.label,n.loadedAt);
function hashStr(s){let h=0x811c9dc5;for(let i=0;i<s.length;i++){h^=s.charCodeAt(i);h=Math.imul(h,16777619)}return (h>>>0).toString(36)}
const tradeNames=it=>{const sec=doc.sections[it.sec];return allCols(it).map(c=>{const t=(sec.trades.find(x=>x.col===c)||it.trades.find(x=>x.col===c));return t?t.name:''}).filter(Boolean)};
function compactItems(){return allItems().map(it=>{const s=st[it.id]||{};return {t:it.tag,a:it.act,l:it.level,s:rowStatus(it),b:s.blockers||[],x:!!it.added,tr:tradeNames(it),n:(s.note||'').slice(0,160),dr:(it.dayRemark||'').slice(0,120)}})}

/* ---------- sync status, with the time of the last change anyone made ---------- */
let localPending=false;
function lastEdit(){let t=0;for(const k in st){const a=st[k]&&st[k].at;if(a>t)t=a}return t}
function setSync(s){const el=$('#sync');if(!el)return;el.dataset.s=s;
  const le=lastEdit();const tail=le&&doc?' · last edit '+fmtTime(le):'';
  el.textContent=({ok:'Synced',saving:'Sending…',offline:'Saved on this phone · sends when signal returns',ro:'View only',load:'Connecting…'}[s]||'')+(s==='load'?'':tail)}
function updateSync(){if(!authUser)return;if(!canWrite){setSync('ro');return}setSync(localPending?(navigator.onLine?'saving':'offline'):'ok')}
window.addEventListener('online',updateSync);window.addEventListener('offline',updateSync);

/* ---------- writing one activity; every change is added to its history ---------- */
const timers={},dirty=new Set(),base={};
function tradeLabel(it,col){const sec=doc.sections[it.sec];const t=sec.trades.find(x=>x.col===col)||(it.trades||[]).find(x=>x.col===col);return t?t.name:colName(col)}
function describeChanges(it,b,s){
  const out=[];b=b||{status:{},blockers:[],note:''};
  for(const col of new Set([...Object.keys(b.status||{}),...Object.keys(s.status||{})])){
    const o=(b.status||{})[col]||null,n=(s.status||{})[col]||null;
    if(o!==n)out.push(tradeLabel(it,+col)+': '+(o||'—')+' → '+(n||'—'))}
  for(const x of s.blockers||[])if(!(b.blockers||[]).includes(x))out.push('Blocker added: '+x);
  for(const x of b.blockers||[])if(!(s.blockers||[]).includes(x))out.push('Blocker removed: '+x);
  if((b.note||'')!==(s.note||''))out.push((b.note?'Note changed':'Note added')+': '+(s.note||'(cleared)').slice(0,80));
  return out;
}
function writeItem(id,delay){
  if(!cur||!canWrite)return;const nid=cur.id;
  dirty.add(id);clearTimeout(timers[id]);
  timers[id]=setTimeout(()=>{
    dirty.delete(id);const s=st[id];const it=findItem(id)||findItemAny(id);if(!s||!it||!cur||cur.id!==nid)return;
    const ch=describeChanges(it,base[id],s);
    const now=Date.now();
    if(ch.length){s.hist=[...(s.hist||[]),{at:now,by:authUser.uid,byName:myName(),ch}].slice(-25)}
    const body={status:s.status,blockers:s.blockers,note:s.note,extra:s.extra,open:!!s.open,hist:s.hist||[],by:authUser.uid,byName:myName(),at:now,rm:s.rm||null,ov:s.ov||null};
    if(it.added)body.added={sec:it.sec,level:it.level,tag:it.tag,act:it.act,trades:it.trades,created:it.created||now,createdByName:it.createdByName||myName()};
    s.by=body.by;s.byName=body.byName;s.at=body.at;
    base[id]=JSON.parse(JSON.stringify({status:s.status,blockers:s.blockers,note:s.note}));
    db.doc(P('nights')+'/'+nid+'/items/'+id).set(body).catch(e=>toast(e&&e.code==='permission-denied'?'Not saved: your access was changed. Ask the night shift lead.':'Not saved ('+((e&&e.code)||'error')+')'));
    localPending=true;updateSync();scheduleSummary();
  },delay||0);
}
let sumT=null;
function monthKey(t){const d=new Date(t);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')}
function scheduleSummary(){clearTimeout(sumT);sumT=setTimeout(()=>{
  if(!cur||!canWrite)return;const items=compactItems();
  db.doc(P('nights')+'/'+cur.id).update({summary:counts(),items,updatedAt:Date.now()}).catch(()=>{});
  writeTagHist(cur,items);
},1500)}
function writeTagHist(n,items){
  const entry={label:n.label||'',at:n.loadedAt,dateKey:nightDateKey(n)||'',items:items||n.items||[]};
  db.doc(P('tagHist')+'/'+monthKey(n.loadedAt)).merge({nights:{[n.id]:entry}}).catch(()=>{});
  tagHist.set(n.id,entry);histIdx=null;
}

function applyItemDoc(id,d){
  if(d.added){
    const info={id,sec:d.added.sec,added:true,level:d.added.level,shift:'Night',bh:'',tag:d.added.tag||'',act:d.added.act||'',dayRemark:'',trades:d.added.trades||[],pre:{},created:d.added.created,createdByName:d.added.createdByName};
    const a=added.find(x=>x.id===id);if(a)Object.assign(a,info);else added.push(info);
  }
  if(dirty.has(id))return false;      // this phone has a newer edit waiting to be written
  const focused=document.activeElement&&document.activeElement.id==='note-'+id;
  const shape=JSON.stringify([st[id]&&st[id].rm||null,st[id]&&st[id].ov||null])!==JSON.stringify([d.rm||null,d.ov||null]);
  st[id]={status:{...(d.status||{})},blockers:[...(d.blockers||[])],note:focused&&st[id]?st[id].note:(d.note||''),extra:[...(d.extra||[])],open:!!d.open,hist:[...(d.hist||[])],by:d.by||null,byName:d.byName||'',at:d.at||0,rm:d.rm||null,ov:d.ov||null};
  applyOv(id);if(shape)itemShapeChanged=true;
  base[id]={status:{...(d.status||{})},blockers:[...(d.blockers||[])],note:d.note||''};
  return true;
}
function subscribeItems(){
  if(unsubItems)unsubItems();
  const nid=cur.id;let first=true;
  unsubItems=db.collection(P('nights')+'/'+nid+'/items').onSnapshot(snap=>{
    if(!cur||cur.id!==nid)return;
    localPending=!!(snap.metadata&&snap.metadata.hasPendingWrites);
    let structural=first;const changed=[];
    for(const ch of snap.docChanges()){
      const id=ch.doc.id;
      if(ch.type==='removed'){
        if(added.some(a=>a.id===id)){added=added.filter(a=>a.id!==id);delete st[id];structural=true}
        else{const it=findItem(id);if(it&&!dirty.has(id)){st[id]=blankState(it);delete base[id];changed.push(id)}}
        continue;
      }
      const d=ch.doc.data()||{};
      if(d.added&&!added.some(a=>a.id===id))structural=true;
      if(applyItemDoc(id,d))changed.push(id);
    }
    if(itemShapeChanged){structural=true;itemShapeChanged=false}
    first=false;initState();updateSync();
    if(structural)renderAllSoon();else{changed.forEach(id=>rerenderCard(id,true));renderTop()}
  },e=>{toast('Live updates stopped ('+(e.code||'error')+'). Reopen the app.')},true);
}
function showNoAccess(){
  $('#main').innerHTML=`<section class="empty"><h2>No access to the team's DABS</h2>
    <p>${isAdmin?'Firebase is refusing access. In the Firebase console open <strong>Firestore Database → Rules</strong>, paste the contents of <strong>firestore.rules</strong>, press <strong>Publish</strong> and reopen this app.':'Your access may have changed. Ask the night shift lead, then reopen the app.'}</p>
    <p>Signed in as <strong>${esc(authUser&&authUser.email||'')}</strong>.</p>
    <button class="btn alt" type="button" id="naOut">Sign out</button></section>`;
  $('#naOut').onclick=fbSignOut;
}
let backfilled=new Set();
function subscribeNights(){
  if(unsubNights)return;
  unsubNights=db.collection(P('nights')).orderBy('loadedAt','desc').limit(NIGHTS_ON_OPEN).onSnapshot(async snap=>{
    nights=snap.docs.map(d=>Object.assign({id:d.id},d.data()));histIdx=null;ready=true;
    if(canWrite)for(const n of nights)if(n.items&&n.items.length&&!tagHist.has(n.id)&&!backfilled.has(n.id)&&tagHistReady){backfilled.add(n.id);writeTagHist(n,n.items)}
    if(opening)return;
    if(!cur){const want=nights.find(n=>n.id===meta.currentId)||latest();
      if(want){try{await openNight(want)}catch(e){renderAll();toast(e.message)}}else renderAll();return}
    const c=allNights().find(n=>n.id===cur.id);
    if(!c){if(unsubItems)unsubItems();unsubItems=null;cur=null;doc=null;bytes=null;st={};added=[];
      const l=latest();if(l)await openNight(l);else renderAll();toast('That night was deleted by an admin');return}
    const fileChanged=(c.fileId||c.id)!==(cur.fileId||cur.id);
    Object.assign(cur,c);
    if(fileChanged){try{await openNight(cur);toast('The DABS for '+cur.label+' was replaced by '+(cur.replacedByName||'an admin'))}catch(e){toast(e.message)}return}
    renderTop();renderBanner();if(sheetView==='archive')openArchive();
  },e=>{if(e.code==='permission-denied'){showNoAccess();return}
    $('#main').innerHTML=`<p class="err">Could not load the team's DABS (${esc(e.code||'error')}). Reopen the app.</p>`});
}
let tagHist=new Map(),tagHistReady=false,unsubTagHist=null;
function subscribeTagHist(){
  if(unsubTagHist)return;
  unsubTagHist=db.collection(P('tagHist')).onSnapshot(snap=>{
    tagHist=new Map();for(const d of snap.docs){const ns=(d.data()||{}).nights||{};for(const k in ns)tagHist.set(k,ns[k])}
    tagHistReady=true;histIdx=null;
    if(canWrite)for(const n of nights)if(n.items&&n.items.length&&!tagHist.has(n.id)&&!backfilled.has(n.id)){backfilled.add(n.id);writeTagHist(n,n.items)}
    if(doc)renderMainSoon();
  },()=>{});
}
async function loadOlderNights(){
  const s=await db.collection(P('nights')).orderBy('loadedAt','desc').limit(500).get();
  olderNights=s.docs.map(d=>Object.assign({id:d.id},d.data()));
}
function stopListening(){for(const u of [unsubItems,unsubNights,unsubTagHist,unsubConcerns,unsubPeople,unsubSettings])if(u)u();
  unsubItems=unsubNights=unsubTagHist=unsubConcerns=unsubPeople=unsubSettings=null;nights=[];olderNights=[];cur=null;doc=null;bytes=null;st={};added=[];ready=false;tagHistReady=false}
async function openNight(n){
  opening=true;
  try{
    const f=await db.doc(P('files')+'/'+(n.fileId||n.id)).get();
    if(!f.exists)throw new Error('The DABS file for '+(n.label||'this night')+' is not on this phone yet. Open it once with signal.');
    const u8=b64dec(f.data().b64);const d=await parseDabs(u8,n.fileName);
    if(unsubItems){unsubItems();unsubItems=null}
    bytes=u8;doc=d;added=[];st={};dirty.clear();for(const k in base)delete base[k];initState();
    cur=n;meta.currentId=n.id;saveLocal();filter={view:'all',level:null};histIdx=null;
    renderAll();subscribeItems();
  }finally{opening=false}
}

/* ---------- loading a DABS: one per night ---------- */
async function findExistingNight(key){
  if(!key)return null;
  const lock=await db.doc(P('dates')+'/'+key).get();
  if(lock.exists){const nid=lock.data().nightId;
    let n=allNights().find(x=>x.id===nid);
    if(!n){const nd=await db.doc(P('nights')+'/'+nid).get();if(nd.exists)n=Object.assign({id:nid},nd.data())}
    if(n)return n}
  return allNights().find(x=>nightDateKey(x)===key)||null;
}
async function uploadDabs(f,opt={}){
  const u8=new Uint8Array(await f.arrayBuffer());const d=await parseDabs(u8,f.name);const b64=b64enc(u8);
  if(b64.length>900000)throw new Error('This file is too large to share (over 650 KB). Remove pictures or extra sheets and try again.');
  const now=Date.now();
  const titleKey=docDateKey(d,now),fileKey=fileDateKey(f.name,now),today=tonightKey(now);
  let key=opt.key||null;
  if(!key){
    if(titleKey===today&&(!fileKey||fileKey===today))key=today;
    else{key=await askNight({title:titleKey,file:fileKey,today},today);if(!key)return}
  }
  const fileId='f'+hashStr(b64)+u8.length.toString(36);
  if(!navigator.onLine)throw new Error('No signal. Loading a DABS needs a connection; try again near the cabins or on Wi-Fi.');
  const ex=await findExistingNight(key);
  if(ex){
    await openNight(ex);
    const sameFile=(ex.fileId||ex.id)===fileId;
    openSheet(`<h3>${esc(ex.label)} DABS is already loaded</h3>
      <p>Loaded by <strong>${esc(ex.createdByName||'a teammate')}</strong> at ${esc(fmtDT(ex.loadedAt))}. ${sameFile?'This is the same file.':'Only one DABS can be loaded per night.'}</p>
      ${isAdmin&&!sameFile?`<p>If the day shift sent a corrected DABS, you can replace it. Statuses, blockers, notes and added activities are kept for jobs with the same tag.</p>
        <div class="grid2"><button class="btn alt" type="button" id="exKeep">Keep current</button><button class="btn" type="button" id="exRep">Replace DABS</button></div>`
        :`<button class="btn" type="button" id="exKeep">OK</button>`}`);
    $('#exKeep').onclick=closeSheet;
    const rp=$('#exRep');if(rp)rp.onclick=()=>confirmReplace(ex,u8,d,f.name,b64,fileId);
    return;
  }
  if(!canWrite)throw new Error('You can view the DABS but not add files. Ask the night shift lead for Contributor access.');
  const nid=key?'n'+key:'n'+fileId;
  if(key){
    try{await db.doc(P('dates')+'/'+key).create({nightId:nid,by:authUser.uid,byName:myName(),at:now})}
    catch(e){const again=await findExistingNight(key);if(again){await openNight(again);toast(again.label+' DABS was just loaded by '+(again.createdByName||'a teammate'));return}throw e}
  }
  const m={fileName:f.name,fileId,dateKey:key||'',label:key===titleKey?nightLabel(d,now):keyLabel(key),loadedAt:now,updatedAt:now,createdBy:authUser.uid,createdByName:myName(),summary:null,items:[]};
  await db.doc(P('files')+'/'+fileId).set({b64,fileName:f.name});
  await db.doc(P('nights')+'/'+nid).set(m);
  await openNight(Object.assign({id:nid},m));
  scheduleSummary();
  toast(d.sections.reduce((k,s)=>k+s.items.length,0)+' activities shared with the team');
}
const normKey=(t,a)=>String(t||'').toUpperCase().replace(/\s+/g,'')+'|'+String(a||'').toLowerCase().replace(/\s+/g,' ').trim();
function confirmReplace(n,u8,d,fileName,b64,fileId){
  const k=docDateKey(d,n.loadedAt),nk=nightDateKey(n);
  if(k&&nk&&k!==nk&&!n.__dateOk){openSheet(`<h3>Different date</h3><p>This file's title says <strong>${esc(keyLabel(k))}</strong>, but the night on screen is <strong>${esc(n.label)}</strong>.</p><p>If the day shift just put the wrong date on it, you can still use it for ${esc(n.label)}. Otherwise load it as a new night.</p>
    <div class="grid2"><button class="btn alt" type="button" id="cOk">Cancel</button><button class="btn" type="button" id="cGo">Use for ${esc(n.label)}</button></div>`);
    $('#cOk').onclick=closeSheet;$('#cGo').onclick=()=>confirmReplace(Object.assign(n,{__dateOk:true}),u8,d,fileName,b64,fileId);return}
  delete n.__dateOk;
  openSheet(`<h3>Replace the ${esc(n.label)} DABS?</h3>
    <p>The whole team will switch to <strong>${esc(fileName)}</strong>. Statuses, blockers, notes and history are moved to jobs with the same tag and activity. Jobs that are no longer on the new DABS but already have entries are kept as added activities, so nothing entered tonight is lost.</p>
    <div class="grid2"><button class="btn alt" type="button" id="rpNo">Cancel</button><button class="btn danger" type="button" id="rpYes">Replace</button></div>`);
  $('#rpNo').onclick=closeSheet;
  $('#rpYes').onclick=async()=>{const b=$('#rpYes');b.disabled=true;b.textContent='Replacing…';
    try{await replaceDabs(n,u8,d,fileName,b64,fileId);closeSheet();toast('DABS replaced for the whole team')}
    catch(e){toast('Replace failed ('+(e.code||e.message||'error')+')');closeSheet()}};
}
async function replaceDabs(n,u8,d,fileName,b64,fileId){
  const oldF=await db.doc(P('files')+'/'+(n.fileId||n.id)).get();
  const oldDoc=await parseDabs(b64dec(oldF.data().b64),n.fileName);
  const oldItems=new Map();oldDoc.sections.forEach((s,si)=>s.items.forEach(it=>oldItems.set(it.id,it)));
  const newIdx=new Map();d.sections.forEach((s,si)=>s.items.forEach(it=>{const k=normKey(it.tag,it.act);if(!newIdx.has(k))newIdx.set(k,it)}));
  const snap=await db.collection(P('nights')+'/'+n.id+'/items').get();
  const writes=[],deletes=[];const used=new Set();
  for(const docu of snap.docs){
    const data=docu.data()||{};if(data.added){continue}
    const old=oldItems.get(docu.id);if(!old){continue}
    const tgt=newIdx.get(normKey(old.tag,old.act));
    const hasData=Object.values(data.status||{}).some(Boolean)||(data.blockers||[]).length||data.note;
    if(tgt&&!used.has(tgt.id)){used.add(tgt.id);
      if(tgt.id!==docu.id){writes.push([tgt.id,data]);deletes.push(docu.id)}}
    else if(hasData){
      const aid='r'+hashStr(docu.id+n.id)+Date.now().toString(36);
      const sec=doc.sections[old.sec]||doc.sections[0];
      writes.push([aid,Object.assign({},data,{added:{sec:Math.min(old.sec,d.sections.length-1),level:old.level,tag:old.tag,act:old.act,trades:old.trades.map(t=>({col:t.col,name:t.name})),created:Date.now(),createdByName:myName()+' (from replaced DABS)'}})]);
      deletes.push(docu.id);
    }else deletes.push(docu.id);
  }
  await db.doc(P('files')+'/'+fileId).set({b64,fileName});
  for(const [id,data] of writes)await db.doc(P('nights')+'/'+n.id+'/items/'+id).set(data);
  for(const id of deletes)if(!writes.some(w=>w[0]===id))await db.doc(P('nights')+'/'+n.id+'/items/'+id).delete();
  await db.doc(P('nights')+'/'+n.id).update({fileId,fileName,replacedAt:Date.now(),replacedByName:myName(),updatedAt:Date.now()});
  n.fileId=fileId;n.fileName=fileName;n.replacedByName=myName();
  await openNight(n);scheduleSummary();
}

/* ---------- history of a tag across the whole year ---------- */
let histIdx=null;
function tokens(tag){
  const out=[];let prefix='';
  for(let p of String(tag||'').toUpperCase().split(/&|,|\+|\bAND\b/)){
    p=p.replace(/\s+/g,'');if(!p||!/\d/.test(p))continue;
    const m=/^(.*?--)(.+)$/.exec(p);
    if(m){prefix=m[1];out.push(p)}else if(prefix&&/^[A-Z]{1,3}\d+$/.test(p))out.push(prefix+p);else out.push(p);
  }
  return out;
}
function buildHist(){
  histIdx=new Map();if(!cur)return;
  const src=new Map(tagHist);
  for(const n of allNights())if(!src.has(n.id)&&n.items)src.set(n.id,{label:n.label,at:n.loadedAt,items:n.items});
  for(const [id,n] of src){if(id===cur.id||n.at>=cur.loadedAt)continue;
    for(const it of n.items||[])for(const tk of tokens(it.t)){
      const arr=histIdx.get(tk)||[];arr.push({id,label:n.label||'',at:n.at,t:it.t||'',a:it.a,s:it.s,b:it.b||[],n:it.n||''});histIdx.set(tk,arr)}}
}
/* same job = the same set of spool/support numbers; a row that only shares one of them is "related", shown with its own tag */
const tagSig=t=>tokens(t).sort().join('&')||String(t||'').toUpperCase().replace(/\s+/g,'');
function historyOf(tag){
  if(!histIdx)buildHist();const seen=new Map();const me=tagSig(tag);
  for(const tk of tokens(tag))for(const h of histIdx.get(tk)||[]){const k=h.id+'|'+tagSig(h.t)+'|'+h.a;if(!seen.has(k))seen.set(k,Object.assign({},h,{same:tagSig(h.t)===me}))}
  return [...seen.values()].sort((a,b)=>(b.same-a.same)||(b.at-a.at));
}
const nightsNotDone=h=>new Set(h.filter(x=>x.same!==false&&x.s!=='DONE').map(x=>x.id)).size;


/* updates from the server must not redraw the list while someone is typing in it:
   that would remove the box being typed in and close the phone keyboard. The redraw waits until typing stops. */
function mainBusy(){const a=document.activeElement;return !!(a&&a.closest&&a.closest('#main')&&/^(TEXTAREA|INPUT|SELECT)$/.test(a.tagName))}
let deferredRender=null,deferredT=null;
function renderMainSoon(){if(mainBusy()){if(deferredRender!=='all')deferredRender='main';return}renderMain()}
function renderAllSoon(){if(mainBusy()){deferredRender='all';return}renderAll()}
document.addEventListener('focusout',()=>{if(!deferredRender)return;clearTimeout(deferredT);
  deferredT=setTimeout(()=>{if(!deferredRender||mainBusy())return;const d=deferredRender;deferredRender=null;if(d==='all')renderAll();else renderMain()},700)});
/* ---------- rendering ---------- */
function counts(){
  const c={DONE:0,ONGOING:0,'NOT DONE':0,unset:0,total:0};
  for(const it of allItems()){const r=rowStatus(it);c.total++;if(r)c[r]++;else c.unset++}
  return c;
}
function renderTop(){
  $('#fileName').textContent=doc?(cur&&cur.label?cur.label+' · ':'')+doc.fileName:(authUser?'No DABS loaded':'');
  $('#btnMenu').hidden=!authUser||!ready;
  $('#btnNew').textContent=doc?'New DABS':'Load DABS';$('#btnNew').hidden=!authUser||!canWrite;updateConcernBadge();updateSync();
  $('#progressBox').hidden=!doc;$('#filters').hidden=!doc;$('#actions').hidden=!doc;
  if(!doc)return;
  const c=counts();const pct=n=>c.total?(n/c.total*100)+'%':'0';
  $('#bar').innerHTML=`<span style="width:${pct(c.DONE)};background:var(--ok)"></span><span style="width:${pct(c.ONGOING)};background:var(--go)"></span><span style="width:${pct(c['NOT DONE'])};background:var(--no)"></span>`;
  $('#counts').innerHTML=`<span><i class="dot" style="background:var(--ok)"></i>DONE <b>${c.DONE}</b></span><span><i class="dot" style="background:var(--go)"></i>ONGOING <b>${c.ONGOING}</b></span><span><i class="dot" style="background:var(--no)"></i>NOT DONE <b>${c['NOT DONE']}</b></span><span><i class="dot" style="background:var(--unset)"></i>Not updated <b>${c.unset}</b></span><span>of <b>${c.total}</b> activities</span>`;
}
function renderFilters(){
  const levels=[...new Set(allItems().map(i=>i.level))].sort((a,b)=>parseFloat(a)-parseFloat(b));
  const f=[['all','All'],['open','Open items'],...doc.sections.map((s,i)=>['sec'+i,s.short])];
  $('#filters').innerHTML=f.map(([k,l])=>`<button class="chip" type="button" data-view="${k}" aria-pressed="${filter.view===k}">${esc(l)}</button>`).join('')
   +levels.map(l=>`<button class="chip" type="button" data-level="${esc(l)}" aria-pressed="${filter.level===l}">Lvl ${esc(l)}</button>`).join('');
}
function visible(it){
  if(filter.level!==null&&it.level!==filter.level)return false;
  if(filter.view==='open'){const r=rowStatus(it);return r!=='DONE'}
  if(filter.view.startsWith('sec'))return it.sec===+filter.view.slice(3);
  return true;
}
function cardHtml(it){
  const s=st[it.id];const sec=doc.sections[it.sec];const rs=rowStatus(it);
  const cls=rs?'s-'+rs.replace(' ',''):'';
  const cols=allCols(it);
  const trades=cols.map(col=>{const t=sec.trades.find(x=>x.col===col);const v=s.status[col]||null;
    return `<div class="trade"><span class="tn">${esc(t?t.name:colName(col))}</span><div class="seg" role="group" aria-label="${esc(t?t.name:'')} status">${
      STATUSES.map(x=>`<button type="button" data-act="st" data-id="${it.id}" data-col="${col}" data-v="${x}" class="${v===x?'on':''}" aria-pressed="${v===x}">${x}</button>`).join('')}</div></div>`}).join('');
  const missing=sec.trades.filter(t=>!cols.includes(t.col));
  const needBlk=s.open||s.blockers.length||s.note||rs==='NOT DONE'||rs==='ONGOING';
  const blk=needBlk?`<div class="blk"><span class="lbl">Blocker / reason</span><div class="bchips">${
    BLOCKERS.map(([b])=>`<button type="button" class="bchip" data-act="blk" data-id="${it.id}" data-b="${esc(b)}" aria-pressed="${s.blockers.includes(b)}">${esc(b)}</button>`).join('')
    }</div><textarea id="note-${it.id}" data-act="note" data-id="${it.id}" placeholder="Details for the day shift (who, what is needed)">${esc(s.note)}</textarea></div>`:'';
  return `<article class="card ${cls}" id="card-${it.id}">
    <div class="head"><div class="lvl"><small>LEVEL</small>${esc(it.level)}</div>
      <div class="tagbox">${it.added?'<span class="badge">Added on night</span>':''}<div class="tag">${esc(it.tag||'—')}</div><div class="act">${esc(it.act)}</div>
</div></div>
    ${it.dayRemark?`<div class="daynote"><em>Day shift</em>${esc(it.dayRemark)}</div>`:''}
    ${histHtml(it)}
    ${s.by?`<div class="who">Updated by ${esc(authUser&&s.by===authUser.uid?'you':(s.byName||'a teammate'))}${s.at?' · '+fmtTime(s.at):''}</div>`:''}
    ${(s.hist||[]).length?`<details class="hist chist"><summary><span>Change history</span><span class="hc">${s.hist.length}</span></summary><ul>${s.hist.slice().reverse().map(h=>`<li><span class="hd">${esc(fmtTime(h.at))}</span><span class="ha"><strong>${esc(h.byName||'Someone')}</strong> · ${esc((h.ch||[]).join('; '))}</span></li>`).join('')}</ul></details>`:''}
    ${trades||'<div class="meta">No trade marked on the DABS. Add the trade that does this job.</div>'}
    ${blk}
    <div class="row-tools">
      ${!needBlk?`<button class="link" type="button" data-act="openblk" data-id="${it.id}">+ Blocker / note</button>`:''}
      <button class="link" type="button" data-act="edit" data-id="${it.id}">Edit</button>
      <button class="link danger" type="button" data-act="remove" data-id="${it.id}">Remove</button>
      ${missing.length?`<select data-act="addtrade" data-id="${it.id}" aria-label="Add trade"><option value="">+ Add trade</option>${missing.map(t=>`<option value="${t.col}">${esc(t.name)}</option>`).join('')}</select>`:''}
    </div>
  </article>`;
}
function histHtml(it){
  const h=historyOf(it.tag);if(!h.length)return '';
  const same=h.filter(x=>x.same!==false),rel=h.filter(x=>x.same===false);
  const nd=nightsNotDone(h);const tone=s=>s==='DONE'?'ok':s==='ONGOING'?'go':s==='NOT DONE'?'no':'un';
  const li=(x,showTag)=>`<li><span class="hd">${esc(x.label)}</span><span class="hs ${tone(x.s)}">${esc(x.s||'NOT UPDATED')}</span><span class="ha">${showTag?`<strong>${esc(x.t)}</strong> · `:''}${esc(x.a)}${x.b.length?' · '+esc(x.b.join(', ')):''}${x.n?`<span class="hn">${esc(x.n)}</span>`:''}</span></li>`;
  const title=nd?`Carried over · ${nd} earlier ${nd===1?'night':'nights'} not done`:same.length?'Seen on earlier DABS':'Related spool on earlier DABS';
  return `<details class="hist"><summary><span class="hl">${title}</span><span class="hc">${same.length||rel.length}</span></summary>
    ${same.length?`<ul>${same.slice(0,6).map(x=>li(x,false)).join('')}</ul>`:''}
    ${rel.length?`<p class="hrel">Other rows that share a number with this tag</p><ul>${rel.slice(0,4).map(x=>li(x,true)).join('')}</ul>`:''}</details>`;
}
function renderMain(){
  if(mainBusy()){deferredRender=deferredRender==='all'?'all':'main';return}   // never redraw under someone typing
  const m=$('#main');
  renderBanner();
  if(!doc){
    if(!authUser)return;
    if(!ready){m.innerHTML=`<p class="loading">Loading the team's DABS…</p>`;return}
    if(!canWrite){m.innerHTML=`<section class="empty"><h2>No DABS shared yet</h2><p>When the night shift lead loads tonight's DABS it appears here.</p></section>`;return}
    m.innerHTML=`<section class="empty">
    <h2>Share tonight's DABS with the team</h2>
    <p>Load the Excel the day shift sent. Everyone on the night shift then marks jobs from their own phone, even without signal. Only one DABS can be loaded per night.</p>
    <label class="drop" for="fileInput"><strong>Choose DABS .xlsx</strong><br><span style="color:var(--muted);font-size:13px">Shared with your approved team.</span></label>
    <ol class="steps"><li>Tap DONE, ONGOING or NOT DONE per trade.</li><li>Pick the blocker and add a short note.</li><li>Keep the concern list up to date, then Export Excel.</li></ol>
  </section>`;return}
  m.innerHTML=doc.sections.map((sec,si)=>{
    const items=itemsOf(si).filter(visible);
    const addBtn=`<button class="addact" type="button" data-act="addnew" data-sec="${si}">+ Add activity to ${esc(sec.short)}</button>`;
    if(filter.view.startsWith('sec')&&filter.view!=='sec'+si)return '';
    if(!items.length&&filter.view==='open')return '';
    const bh=[...new Set(sec.items.map(i=>i.bh).filter(Boolean))].map(b=>b.replace(/\s*\n\s*(?=\()/g,' ').replace(/\s*\n\s*/g,' · ')).join(' · ');
    return `<section class="sec"><h2>${esc(sec.title)}</h2>${bh?`<p class="meta" style="margin:-4px 0 10px">Black hat: ${esc(bh)}</p>`:''}<div class="list">${items.map(cardHtml).join('')}${addBtn}${removedHtml(si)}</div></section>`;
  }).join('')||`<p style="color:var(--muted)">Nothing matches this filter.</p>`;
}
function renderBanner(){
  const b=$('#banner');const lt=latest();
  if(!(doc&&cur&&lt&&lt.id!==cur.id)){b.innerHTML='';return}
  b.innerHTML=`<div class="older"><span>You are viewing an older night (${esc(cur.label)}). Changes are saved to that night.</span><button class="btn alt" type="button" id="goLatest">Open ${esc(lt.label)}</button></div>`;
  $('#goLatest').onclick=async()=>{try{await openNight(latest());window.scrollTo(0,0)}catch(e){toast(e.message)}};
}
function renderAll(){renderTop();if(mainBusy()){deferredRender='all';return}if(doc)renderFilters();renderMain()}
function rerenderCard(id,remote){
  const it=findItem(id);const el=$('#card-'+id);if(!el||!it)return;
  const focusNote=document.activeElement&&document.activeElement.id==='note-'+id;
  if(remote&&focusNote)return;
  const open=[...el.querySelectorAll('details')].map(d=>d.open);
  el.outerHTML=cardHtml(it);renderTop();
  const ne=$('#card-'+id);if(ne)[...ne.querySelectorAll('details')].forEach((d,i)=>{if(open[i])d.open=true});
  if(focusNote){const t=$('#note-'+id);t.focus();t.setSelectionRange(t.value.length,t.value.length)}
}
function findItem(id){return allItems().find(i=>i.id===id)}

/* ---------- sheets that stay in sync while open ---------- */
let sheetView=null;
function openView(name,html){sheetView=name;openSheet(html)}
const normTrade=t=>{let s=String(t||'').toLowerCase().replace(/[^a-z]/g,'');if(s==='generallabourer'||s==='labourer'||s==='genop')s='generaloperative';return s};

/* ---------- settings: fixed briefing details + which crafts sign each DABS trade's DAB ---------- */
const DEFAULT_SETTINGS={
  projectName:'HM1 W12 Works',company:'ENKA UK',workLocation:'HM1',startTime:'07:00pm',finishTime:'5:20am',
  icChannel:'CH6',tmicChannel:'CH6',muster:'East Canteen',fap:'FAP11',rvp:'RVP F',
  otherTeams:'Rigging/Scaffolding teams will be working in the same areas, communicate with other teams in the area and make them aware of what your task is, use barriers to segregate the area and clear signage to warn others in the vicinity.\nMaintain clear communication, good housekeeping and cable management.',
  siteNews:'Radiography in areas on -5/0 Level, be aware of barriers around the controlled vicinity – always obey barriers if in doubt ask.\nLifting operations, be aware of your surroundings, do not cross barriers, communicate with other work parties.',
  mapping:{
    Plating:['Plater','Mechanical Working Chargehand (Plater)'],
    Piping:['Pipe Fitter','Pipe Welder','Pipe Welder Working Chargehand','Post Weld Heat Treatment Operator','Post Weld Heat Treatment Supervisor (Blue Hat)','Materials Controller','General Labourer','Firewatcher'],
    Lifting:['Rigger','Rigger Working Chargehand','Telescopic Handler Operator'],
    Scaffolding:['Scaffolder Basic','Scaffolder Advanced','Scaffold Working Chargehand','Scaffold Inspector'],
    QC:['QC Inspector']
  }
};
let settings=JSON.parse(JSON.stringify(DEFAULT_SETTINGS)),unsubSettings=null;
function subscribeSettings(){
  if(unsubSettings)return;
  unsubSettings=db.doc(P('settings')+'/main').onSnapshot(s=>{
    const d=s.exists?s.data():{};settings=Object.assign(JSON.parse(JSON.stringify(DEFAULT_SETTINGS)),d||{});
    settings.mapping=Object.assign({},DEFAULT_SETTINGS.mapping,(d&&d.mapping)||{});
    if(sheetView==='briefing')refreshBriefingPeople();
  },()=>{});
}
function dabsTrades(){const s=new Set();if(doc)for(const sec of doc.sections)for(const t of sec.trades)s.add(t.name);for(const k of Object.keys(settings.mapping||{}))s.add(k);return [...s]}
function openSettings(){
  const S=settings;const people=[...new Set(peopleList.map(p=>p.trade).filter(Boolean))];
  const allCrafts=[...new Set([...people,...Object.values(S.mapping||{}).flat()])].sort();
  const f=(id,label,v)=>`<label for="st_${id}">${label}<input id="st_${id}" value="${esc(v||'')}"></label>`;
  openView('settings',`<h3>Settings</h3><p>These details fill every Daily Activity Briefing. Only admins can change them.</p>
    <form id="stForm" novalidate style="display:flex;flex-direction:column;gap:10px">
      <div class="grid2">${f('projectName','Project name',S.projectName)}${f('company','Company',S.company)}</div>
      <div class="grid2">${f('workLocation','Work location',S.workLocation)}${f('muster','Nearest internal muster',S.muster)}</div>
      <div class="grid2">${f('startTime','Start time',S.startTime)}${f('finishTime','Finish time',S.finishTime)}</div>
      <div class="grid2">${f('icChannel','IC radio channel',S.icChannel)}${f('tmicChannel','TMIC / FPOS channel',S.tmicChannel)}</div>
      <div class="grid2">${f('fap','Fire Assembly Point (FAP)',S.fap)}${f('rvp','RVP point',S.rvp)}</div>
      <label for="st_otherTeams">Default: other teams working in our areas<textarea id="st_otherTeams" rows="3">${esc(S.otherTeams)}</textarea></label>
      <label for="st_siteNews">Default: what is happening on site<textarea id="st_siteNews" rows="3">${esc(S.siteNews)}</textarea></label>
      <h4 style="margin:6px 0 0">Who signs each DAB</h4>
      <p style="margin:0">Pick the crafts from the people list that belong on each DABS trade's sign-in sheet.</p>
      ${dabsTrades().map(T=>`<fieldset class="mapf"><legend>${esc(T)}</legend><div class="bchips">${allCrafts.map(c=>`<button type="button" class="bchip pick" data-map="${esc(T)}" data-craft="${esc(c)}" aria-pressed="${(S.mapping[T]||[]).some(x=>normTrade(x)===normTrade(c))}">${esc(c)}</button>`).join('')}</div></fieldset>`).join('')}
      <label for="st_newCraft">Add a craft name<input id="st_newCraft" placeholder="e.g. Fire Watcher"></label>
      <div class="grid2"><button class="btn alt" type="button" id="stClose">Close</button><button class="btn" type="submit"${isAdmin?'':' disabled'}>Save settings</button></div>
    </form>`);
  const map=JSON.parse(JSON.stringify(S.mapping||{}));
  $('#stClose').onclick=closeSheet;
  $('#stForm').onclick=e=>{const b=e.target.closest('.pick[data-map]');if(!b||!isAdmin)return;const T=b.dataset.map,c=b.dataset.craft;
    map[T]=map[T]||[];const i=map[T].findIndex(x=>normTrade(x)===normTrade(c));if(i>=0)map[T].splice(i,1);else map[T].push(c);b.setAttribute('aria-pressed',String(i<0))};
  $('#st_newCraft').onkeydown=e=>{if(e.key!=='Enter')return;e.preventDefault();const v=e.target.value.trim();if(!v)return;
    for(const fs of document.querySelectorAll('.mapf .bchips')){const T=fs.querySelector('[data-map]')?.dataset.map||fs.closest('fieldset').querySelector('legend').textContent;
      fs.insertAdjacentHTML('beforeend',`<button type="button" class="bchip pick" data-map="${esc(T)}" data-craft="${esc(v)}" aria-pressed="false">${esc(v)}</button>`)}e.target.value=''};
  $('#stForm').onsubmit=async e=>{e.preventDefault();if(!isAdmin)return;
    const out={mapping:map};for(const k of ['projectName','company','workLocation','muster','startTime','finishTime','icChannel','tmicChannel','fap','rvp','otherTeams','siteNews'])out[k]=$('#st_'+k).value;
    try{await db.doc(P('settings')+'/main').set(out);toast('Settings saved');closeSheet()}catch(err){toast('Not saved ('+(err.code||'error')+')')}};
}

/* ---------- people ---------- */
let peopleList=[],unsubPeople=null;
let pplCols=null,pplTrade='';   // pplTrade: the trade picked at the top of Personel   // the uploaded Excel's columns: {cols:[...], name, sap, trade, tr:[...], fileName, at, byName}
function subscribePeople(){
  if(unsubPeople)return;
  db.doc(P('settings')+'/people').onSnapshot(d=>{pplCols=d.exists?d.data():null;if(sheetView==='people')openPeople()},()=>{});
  unsubPeople=db.collection(P('people')).onSnapshot(s=>{peopleList=s.docs.map(d=>Object.assign({id:d.id},d.data())).filter(p=>p.active!==false);
    if(sheetView==='people')renderPeopleList();if(sheetView==='briefing')refreshBriefingPeople()},()=>{});
}
function parsePeopleLines(text,defTrade){
  const out=[];
  for(let line of String(text||'').split(/\r?\n/)){
    line=line.trim();if(!line)continue;
    let parts=line.includes('\t')?line.split('\t'):line.includes(',')?line.split(','):line.split(/\s{2,}/);
    parts=parts.map(x=>x.trim()).filter(Boolean);if(!parts.length)continue;
    if(/^name/i.test(parts[0])&&parts.length>1)continue;   // header row from Excel
    let name=parts[0],sap='',trade='';
    for(const p of parts.slice(1)){if(!sap&&/^\d{4,}$/.test(p))sap=p;else if(!trade)trade=p}
    if(parts.length===1){const m=/^(.*?)\s+(\d{5,})$/.exec(name);if(m){name=m[1];sap=m[2]}}
    trade=trade||defTrade||'';
    if(normTrade(trade)==='generaloperative')trade='General Operative';
    out.push({name,sap,trade});
  }
  return out;
}
/* trainings: free text per person, so any course name can be used */
const trKey=t=>String(t||'').toLowerCase().replace(/[^a-z0-9]/g,'');
function allTrainings(){const m=new Map();for(const p of peopleList)for(const t of p.trainings||[]){const k=trKey(t);if(!k)continue;const e=m.get(k)||{name:t,n:0};e.n++;m.set(k,e)}
  return [...m.values()].sort((a,b)=>a.name.localeCompare(b.name))}
const hasTraining=(p,t)=>(p.trainings||[]).some(x=>trKey(x)===trKey(t));
let pplTraining='';
function openPeople(){
  const crafts=[...new Set([...peopleList.map(p=>p.trade),...Object.values(settings.mapping||{}).flat()].filter(Boolean))].sort();
  openView('people',`<h3>Personel</h3>
    <div id="pplSum" class="pplsum"></div>
    ${isAdmin?`<div class="pplup"><button class="btn" type="button" id="ppXls">Upload personnel Excel</button><input type="file" id="ppXlsFile" accept=".xlsx,.xlsm" hidden>
      <p class="nc">${pplCols?`Current list: <strong>${esc(pplCols.fileName||'Excel')}</strong> · ${esc(pplCols.byName||'')} ${esc(fmtDT(pplCols.at))}. A new file replaces it.`:'A new file replaces the whole list. Trainings are kept for people already on it.'}</p></div>
    <details class="pplAdd"><summary>Add people</summary>
      <form id="pplOne" novalidate class="pplform">
        <label for="pp_name">Name<input id="pp_name" autocomplete="off"></label>
        <div class="grid2"><label for="pp_sap">SAP no. (badge)<input id="pp_sap" inputmode="numeric" autocomplete="off"></label>
        <label for="pp_trade">Trade<input id="pp_trade" list="craftList" autocomplete="off"></label></div>
        <button class="btn" type="submit">Add person</button></form>
      <form id="pplBulk" novalidate class="pplform">
        <label for="pp_bulk">Paste a list (one person per line: name, SAP no., trade). Copying rows from Excel works.<textarea id="pp_bulk" rows="5" placeholder="Mark Hicks\t561850\tRigger Chargehand"></textarea></label>
        <label for="pp_def">Trade for lines without one<input id="pp_def" list="craftList" autocomplete="off"></label>
        <p class="nc" id="pp_prev"></p>
        <button class="btn alt" type="submit">Add list</button></form>
      <datalist id="craftList">${crafts.map(c=>`<option value="${esc(c)}"></option>`).join('')}</datalist></details>`:`<p class="err">You are signed in as ${esc(authUser&&authUser.email||'')} (${canWrite?'Contributor':'Viewer'}). Only admins can add, edit or remove people.</p>`}
    <label for="pp_find" class="pplfind">Search<input id="pp_find" placeholder="Name, SAP no. or trade" autocomplete="off"></label>
    <div class="trbox"><label for="pp_tr">Training<input id="pp_tr" list="trList" placeholder="e.g. IC, TMIC, First Aid" autocomplete="off" value="${esc(pplTraining)}"></label>
      <div id="trChips" class="bchips"></div><div id="trBar"></div></div>
    <datalist id="trList"></datalist>
    <div id="pplList"></div>
    <button class="ghost" type="button" id="ppClose">Close</button>`);
  $('#ppClose').onclick=closeSheet;
  $('#pp_find').oninput=renderPeopleList;
  $('#pp_tr').oninput=e=>{pplTraining=e.target.value.trim();renderPeopleList()};
  if(isAdmin){
    $('#ppXls').onclick=()=>$('#ppXlsFile').click();
    $('#ppXlsFile').onchange=async e=>{const f=e.target.files[0];e.target.value='';if(!f)return;
      try{const x=await readPeopleXlsx(f);previewPeopleXlsx(x,f.name)}catch(err){toast(err.message||'Could not read this file')}};
    const prev=()=>{const n=parsePeopleLines($('#pp_bulk').value,$('#pp_def').value.trim());$('#pp_prev').textContent=n.length?n.length+' people ready to add'+(n.some(x=>!x.trade)?' · some have no trade':''):''};
    $('#pp_bulk').oninput=prev;$('#pp_def').oninput=prev;
    $('#pplOne').onsubmit=async e=>{e.preventDefault();const name=$('#pp_name').value.trim();if(!name){toast('Enter a name');return}
      await addPeople([{name,sap:$('#pp_sap').value.trim(),trade:$('#pp_trade').value.trim()}]);$('#pp_name').value='';$('#pp_sap').value='';$('#pp_name').focus()};
    $('#pplBulk').onsubmit=async e=>{e.preventDefault();const list=parsePeopleLines($('#pp_bulk').value,$('#pp_def').value.trim());if(!list.length){toast('Paste at least one name');return}
      await addPeople(list);$('#pp_bulk').value='';prev()};
  }
  $('#panel').onclick=e=>{
    const sg=e.target.closest('[data-psign]');if(sg){printSignSheet(sg.dataset.psign);return}
    const pt=e.target.closest('[data-ptrade]');if(pt){pplTrade=pt.dataset.ptrade;renderPeopleList();return}
    const tc=e.target.closest('[data-trf]');if(tc){pplTraining=pplTraining&&trKey(pplTraining)===trKey(tc.dataset.trf)?'':tc.dataset.trf;$('#pp_tr').value=pplTraining;renderPeopleList();return}
    if(e.target.closest('#trAssign')){assignTraining(pplTraining);return}
    const ed=e.target.closest('[data-ped]');if(ed){const p=peopleList.find(x=>x.id===ed.dataset.ped);if(p){if(p.row&&pplCols)editPersonRow(p);else editPerson(p)}return}
    const b=e.target.closest('[data-prm]');if(!b)return;const p=peopleList.find(x=>x.id===b.dataset.prm);if(!p)return;
    if(p.row&&pplCols){openView('pplRm',`<h3>Remove ${esc(p.name)}?</h3><p>${esc(p.trade||'No trade')}${p.sap?' · '+esc(p.sap):''}. They come off the list and the sign-in sheets.</p>
      <div class="grid2"><button class="btn alt" type="button" id="prNo">Keep</button><button class="btn danger" type="button" id="prYes">Remove</button></div>`);
      $('#prNo').onclick=openPeople;$('#prYes').onclick=async()=>{try{await db.doc(P('people')+'/'+p.id).delete();peopleList=peopleList.filter(x=>x.id!==p.id);toast(p.name+' removed')}catch(err){toast('Not removed ('+(err.code||'error')+')')}openPeople()};return}
    const row=$('#pr-'+p.id);row.innerHTML=`<div class="nl"><strong>Remove ${esc(p.name)}?</strong><span class="nf">${esc(p.trade||'No trade')}${p.sap?' · '+esc(p.sap):''}. They will no longer appear on the sign-in sheets.</span></div>
      <div class="nb"><button class="btn alt" type="button" data-pkeep="1">Keep</button><button class="btn danger" type="button" data-pyes="${p.id}">Remove</button></div>`;
    row.querySelector('[data-pkeep]').onclick=renderPeopleList;
    row.querySelector('[data-pyes]').onclick=async()=>{try{await db.doc(P('people')+'/'+p.id).delete();toast(p.name+' removed')}catch(err){toast('Not removed ('+(err.code||'error')+')')}}};
  renderPeopleList();
}
function editPerson(p){
  const row=$('#pr-'+p.id);if(!row)return;
  row.innerHTML=`<form class="pplform pedit" novalidate style="width:100%">
    <label for="pe_name_${p.id}">Name<input id="pe_name_${p.id}" value="${esc(p.name)}" autocomplete="off"></label>
    <div class="grid2"><label for="pe_sap_${p.id}">SAP no. (badge)<input id="pe_sap_${p.id}" value="${esc(p.sap||'')}" inputmode="numeric" autocomplete="off"></label>
    <label for="pe_trade_${p.id}">Trade / role<input id="pe_trade_${p.id}" value="${esc(p.trade||'')}" list="craftList" autocomplete="off"></label></div>
    <fieldset class="mapf"><legend>Trainings</legend><div class="bchips" id="pe_trs_${p.id}"></div>
      <div class="tradd"><input id="pe_tr_${p.id}" list="trList" placeholder="Type a training, e.g. IC" autocomplete="off" aria-label="Add training"><button class="btn alt" type="button" data-tradd="1">Add</button></div></fieldset>
    <div class="grid2"><button class="btn alt" type="button" data-pcancel="1">Cancel</button><button class="btn" type="submit">Save</button></div></form>`;
  row.querySelector('[data-pcancel]').onclick=renderPeopleList;
  const trs=[...(p.trainings||[])];
  const drawTr=()=>{const b=$('#pe_trs_'+p.id);b.innerHTML=trs.map((t,i)=>`<button type="button" class="bchip trc" data-trx="${i}" aria-label="Remove ${esc(t)}">${esc(t)} ✕</button>`).join('')||'<span class="nc">No trainings yet</span>'};drawTr();
  const addTr=()=>{const inp=$('#pe_tr_'+p.id);const v=inp.value.trim();if(!v)return;
    const known=allTrainings().find(x=>trKey(x.name)===trKey(v));const name=known?known.name:v;
    if(!trs.some(x=>trKey(x)===trKey(name)))trs.push(name);inp.value='';drawTr();inp.focus()};
  $('#pe_trs_'+p.id).onclick=e=>{const b=e.target.closest('[data-trx]');if(!b)return;trs.splice(+b.dataset.trx,1);drawTr()};
  row.querySelector('[data-tradd]').onclick=addTr;
  $('#pe_tr_'+p.id).onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();addTr()}};
  row.querySelector('form').onsubmit=async e=>{e.preventDefault();addTr();
    const name=$('#pe_name_'+p.id).value.trim();if(!name){toast('Name cannot be empty');return}
    let trade=$('#pe_trade_'+p.id).value.trim();if(normTrade(trade)==='generaloperative')trade='General Operative';
    const upd={name,sap:$('#pe_sap_'+p.id).value.trim(),trade,trainings:trs,editedAt:Date.now(),editedByName:myName()};
    try{await db.doc(P('people')+'/'+p.id).update(upd);Object.assign(p,upd);toast('Saved');renderPeopleList()}
    catch(err){toast('Not saved ('+(err.code||'error')+')')}};
  $('#pe_trade_'+p.id).focus();
}
async function addPeople(list){
  let addedN=0,skipped=0;
  for(const p of list){
    const dup=peopleList.find(x=>(p.sap&&x.sap===p.sap)||(!p.sap&&x.name.toLowerCase()===p.name.toLowerCase()&&normTrade(x.trade)===normTrade(p.trade)));
    if(dup){skipped++;continue}
    const id='p'+(p.sap||hashStr(p.name+p.trade))+Math.random().toString(36).slice(2,5);
    const row=pplCols&&pplCols.cols?Object.fromEntries([[pplCols.name,p.name],[pplCols.sap,p.sap||''],[pplCols.trade,p.trade||'']].filter(([k,v])=>k&&v)):null;
    try{await db.doc(P('people')+'/'+id).set(Object.assign({name:p.name,sap:p.sap||'',trade:p.trade||'',active:true,addedAt:Date.now(),addedByName:myName()},row?{row,idx:1e6+Date.now()%1e6}:{}));addedN++;if(row)p.row=row;
      peopleList.push(Object.assign({id},p))}catch(e){toast('Stopped ('+(e.code||'error')+')');break}
  }
  toast(`Added ${addedN}`+(skipped?` · ${skipped} already on the list`:''));renderPeopleList();
}
function renderPeopleList(){
  const el=$('#pplList');if(!el)return;
  if(pplCols&&pplCols.cols&&peopleList.some(p=>p.row))return renderPeopleTable(el);
  const q=($('#pp_find')&&$('#pp_find').value||'').toLowerCase();
  const trs=allTrainings();let tf=pplTraining;{const k=tf&&trs.find(x=>trKey(x.name)===trKey(tf));if(k)tf=k.name}
  const dl=$('#trList');if(dl)dl.innerHTML=trs.map(t=>`<option value="${esc(t.name)}"></option>`).join('');
  const chips=$('#trChips');if(chips)chips.innerHTML=trs.map(t=>`<button type="button" class="bchip pick" data-trf="${esc(t.name)}" aria-pressed="${!!tf&&trKey(tf)===trKey(t.name)}">${esc(t.name)} <b>${t.n}</b></button>`).join('')
    ||(isAdmin?'<span class="nc">No trainings entered yet. Open a person with Edit to add theirs, or type a training above to add it to several people.</span>':'');
  const withTr=tf?peopleList.filter(p=>hasTraining(p,tf)).length:0;
  const bar=$('#trBar');if(bar)bar.innerHTML=tf?`<p><strong>${withTr}</strong> ${withTr===1?'person has':'people have'} <strong>${esc(tf)}</strong>.</p>${isAdmin?`<button class="btn alt" type="button" id="trAssign">Add ${esc(tf)} to people…</button>`:''}`:'';
  const groups=new Map(),labels=new Map();
  for(const p of peopleList){const k=normTrade(p.trade)||'~';if(!groups.has(k)){groups.set(k,[]);labels.set(k,p.trade||'No trade')}
    if(p.trade&&p.trade!==p.trade.toUpperCase())labels.set(k,p.trade);groups.get(k).push(p)}
  for(const [k,v] of [...groups])if(labels.get(k)!==k){groups.delete(k);groups.set(labels.get(k),v)}
  const sorted=[...groups.entries()].sort((a,b)=>a[0].localeCompare(b[0]));
  $('#pplSum').innerHTML=`<div class="pplTotal"><b>${peopleList.length}</b> people</div>`+sorted.map(([t,ps])=>`<span class="pchip"><b>${ps.length}</b> ${esc(t)}</span>`).join('');
  el.innerHTML=sorted.map(([t,ps])=>{const vis=ps.filter(p=>(!q||(p.name+' '+p.sap+' '+t).toLowerCase().includes(q))&&(!tf||hasTraining(p,tf))).sort((a,b)=>a.name.localeCompare(b.name));if(!vis.length)return '';
    return `<section class="pgrp"><h4>${esc(t)} <span class="nc">${ps.length}</span></h4><div class="nights">${vis.map(p=>`<div class="night" id="pr-${p.id}"><div class="nl"><strong>${esc(p.name)}</strong><span class="nf">${p.sap?'SAP '+esc(p.sap):'No SAP no.'}</span>${(p.trainings||[]).length?`<span class="trtags">${p.trainings.map(x=>`<span>${esc(x)}</span>`).join('')}</span>`:''}</div>${isAdmin?`<div class="nb"><button class="link" type="button" data-ped="${p.id}">Edit</button><button class="link danger" type="button" data-prm="${p.id}">Remove</button></div>`:''}</div>`).join('')}</div></section>`}).join('')
    ||(tf&&peopleList.length?`<p>Nobody has ${esc(tf)} yet.</p>`:'<p>No people yet.'+(isAdmin?' Use Add people to paste the lists for each trade.':'')+'</p>');
}
/* ---------- personnel list from Excel: shown as the same table ---------- */
function readPeopleXlsx(f){return (async()=>{
  const zip=await JSZip.loadAsync(new Uint8Array(await f.arrayBuffer()));
  const ss=await readShared(zip);
  // the sheet with the most rows that has a name column
  const wb=parseXml(await zip.file('xl/workbook.xml').async('string'));
  const rels=parseXml(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
  const tgt={};for(const r of rels.getElementsByTagNameNS(PKG,'Relationship'))tgt[r.getAttribute('Id')]=r.getAttribute('Target');
  let best=null;
  for(const sh of wb.getElementsByTagNameNS(NS,'sheet')){
    const t=tgt[sh.getAttributeNS(RNS,'id')];if(!t)continue;const path=t.startsWith('/')?t.slice(1):'xl/'+t.replace(/^\.\//,'');
    const zf=zip.file(path);if(!zf)continue;const sx=parseXml(await zf.async('string'));
    const grid=new Map();let maxR=0,maxC=0;
    for(const c of sx.getElementsByTagNameNS(NS,'c')){const [cc,rr]=splitRef(c.getAttribute('r'));let v=cellValue(c,ss);if(v==null||v==='')continue;
      grid.set(rr+':'+cc,v);maxR=Math.max(maxR,rr);maxC=Math.max(maxC,cc)}
    const g=(r,c)=>grid.get(r+':'+c);
    let hr=0;for(let r=1;r<=Math.min(maxR,25)&&!hr;r++)for(let c=1;c<=maxC;c++){const v=String(g(r,c)??'');if(/name|surname|forename/i.test(v)&&v.length<40){hr=r;break}}
    if(!hr)continue;
    const cols=[];for(let c=1;c<=maxC;c++){const h=String(g(hr,c)??'').replace(/\s+/g,' ').trim();if(h)cols.push({c,h})}
    const rows=[];
    for(let r=hr+1;r<=maxR;r++){const o={};let any=false;
      for(const {c,h} of cols){let v=g(r,c);if(v==null)continue;
        if(typeof v==='number'&&/date|expir|exp\b|valid|dob|start|end/i.test(h)&&v>20000&&v<80000){const d=new Date(Math.round((v-25569)*864e5));v=d.toLocaleDateString('en-GB')}
        v=String(v).trim();if(v){o[h]=v;any=true}}
      if(!any)continue;
      if(cols.every(({h})=>!o[h]||o[h].toLowerCase()===h.toLowerCase()))continue;   // a repeated header row
      rows.push(o)}
    if(!best||rows.length>best.rows.length)best={sheet:sh.getAttribute('name'),cols:cols.map(x=>x.h),rows};
  }
  if(!best||!best.rows.length)throw new Error('No list with a Name column was found in this file.');
  const find=re=>best.cols.find(h=>re.test(h));
  const name=find(/^(full\s*)?name$|employee\s*name|^name\b|full\s*name/i);
  const fore=find(/fore\s*name|first\s*name|given/i),sur=find(/sur\s*name|last\s*name|family/i);
  const sap=find(/sap|badge|emp(loyee)?\.?\s*(no|number|id|#)|staff\s*(no|id)|pass\s*no|payroll/i);
  // a "Trade" column next to a "Duty" column: Trade is the DABS trade (Piping, Lifting…), Duty is what the person does
  const duty=find(/duty|duties|role|job|occupation|position|designation|craft/i);
  const grp=duty?find(/^\s*(dabs\s*)?trades?\s*(group)?\s*$|discipline/i):null;
  const trade=grp?duty:find(/trade|role|job|occupation|position|craft|discipline|designation/i);
  const tr=best.cols.filter(h=>/train|course|qualif|cert|ticket|competen|card/i.test(h)&&h!==trade&&h!==sap);
  const people=best.rows.map(o=>{
    let nm=name?o[name]:'';if(!nm&&(fore||sur))nm=[o[fore]||'',o[sur]||''].join(' ').trim();
    let t=trade?o[trade]||'':'';if(normTrade(t)==='generaloperative'||/general\s*labou?rer/i.test(t))t=t||'General Operative';
    const trs=[];for(const h of tr){const v=o[h];if(!v||/^(no|n\/a|-|none|x)$/i.test(v))continue;
      if(/^(yes|y|✓|✔|true|valid)$/i.test(v))trs.push(h);else trs.push(...v.split(/[,;\n\/]+/).map(x=>x.trim()).filter(Boolean))}
    return {name:nm,sap:sap?String(o[sap]||'').replace(/\.0$/,''):'',trade:t,group:grp?String(o[grp]||'').trim():'',trainings:[...new Set(trs)],row:o}}).filter(p=>p.name);
  return {sheet:best.sheet,cols:best.cols,map:{name:name||[fore,sur].filter(Boolean).join(' + '),sap,trade,group:grp||'',tr,fore:name?'':fore||'',sur:name?'':sur||''},people};
})()}
/* trainings of people already on the list follow them to the new list (matched by SAP no., then by name) */
function carryTrainings(people){
  const bySap=new Map(),byName=new Map();const key=n=>String(n||'').toLowerCase().replace(/[^a-z]/g,'');
  for(const p of peopleList){if((p.trainings||[]).length){if(p.sap)bySap.set(String(p.sap).replace(/\D/g,''),p);byName.set(key(p.name),p)}}
  let n=0;
  for(const p of people){if(p.trainings.length)continue;const old=(p.sap&&bySap.get(String(p.sap).replace(/\D/g,'')))||byName.get(key(p.name));
    if(old){p.trainings=[...old.trainings];p.carried=true;n++}}
  return n;
}
function previewPeopleXlsx(x,fileName){
  const carried=carryTrainings(x.people);const withTr=x.people.filter(p=>p.trainings.length).length;
  const trades=new Map();for(const p of x.people){const k=(x.map.group?p.group:p.trade)||'No trade';trades.set(k,(trades.get(k)||0)+1)}
  openView('pplXls',`<h3>New personnel list</h3>
    <p><strong>${x.people.length}</strong> people in <strong>${esc(fileName)}</strong>${x.sheet?' (sheet '+esc(x.sheet)+')':''}.</p>
    <div class="seen">Columns: ${x.cols.map(esc).join(' · ')}</div>
    <p class="nc">Name: <b>${esc(x.map.name||'?')}</b> · SAP no.: <b>${esc(x.map.sap||'not found')}</b> · ${x.map.group?`DABS trade: <b>${esc(x.map.group)}</b> · Duty: <b>${esc(x.map.trade)}</b>`:`Trade: <b>${esc(x.map.trade||'not found')}</b>`}<br>
    ${x.map.group?'Each DAB sign-in sheet lists the people of its trade, with their duty.<br>':''}
    Trainings: ${x.map.tr.length?`from the file (${x.map.tr.map(esc).join(', ')})`:'not in the file'}${carried?` · <b>${carried}</b> ${carried===1?'person keeps their':'people keep their'} trainings from the current list`:''}</p>
    <div class="pplsum">${[...trades].sort((a,b)=>b[1]-a[1]).map(([t,n])=>`<span class="pchip"><b>${n}</b> ${esc(t)}</span>`).join('')}</div>
    ${peopleList.length?`<p class="err">This replaces the current list of <strong>${peopleList.length}</strong> people. Anyone not in the new file is taken off.</p>`:''}
    <div class="grid2"><button class="btn alt" type="button" id="pxNo">Cancel</button><button class="btn" type="button" id="pxYes">Use this list</button></div><p class="nc" id="pxMsg"></p>`);
  $('#pxNo').onclick=openPeople;
  $('#pxYes').onclick=async()=>{const b=$('#pxYes');b.disabled=true;const msg=t=>{const m=$('#pxMsg');if(m)m.textContent=t};
    try{
      const old=await db.collection(P('people')).get();let i=0;
      for(const d of old.docs){await db.doc(P('people')+'/'+d.id).delete();if(++i%10===0)msg('Clearing the old list… '+i)}
      const now=Date.now();let k=0;const fresh=[];
      for(const p of x.people){const id='p'+(p.sap||hashStr(p.name+p.trade))+'_'+(k).toString(36);
        const body={name:p.name,sap:p.sap||'',trade:p.trade||'',group:p.group||'',trainings:p.trainings,row:p.row,idx:k,active:true,addedAt:now,addedByName:myName(),src:fileName};
        await db.doc(P('people')+'/'+id).set(body);fresh.push(Object.assign({id},body));if(++k%10===0)msg('Saving '+k+' / '+x.people.length+'…')}
      const pc={cols:x.cols,name:x.map.name||'',sap:x.map.sap||'',trade:x.map.trade||'',group:x.map.group||'',tr:x.map.tr,fore:x.map.fore,sur:x.map.sur,fileName,at:now,byName:myName()};
      await db.doc(P('settings')+'/people').set(pc);
      peopleList=fresh;pplCols=pc;
      toast(x.people.length+' people loaded from '+fileName);openPeople()}
    catch(e){msg('Stopped ('+(e.code||e.message||'error')+'). Try again.');b.disabled=false}};
}
function renderPeopleTable(el){
  const q=($('#pp_find')&&$('#pp_find').value||'').toLowerCase();
  const trs=allTrainings();let tf=pplTraining;{const k=tf&&trs.find(x=>trKey(x.name)===trKey(tf));if(k)tf=k.name}
  const dl=$('#trList');if(dl)dl.innerHTML=trs.map(t=>`<option value="${esc(t.name)}"></option>`).join('');
  const chips=$('#trChips');if(chips)chips.innerHTML=trs.map(t=>`<button type="button" class="bchip pick" data-trf="${esc(t.name)}" aria-pressed="${!!tf&&trKey(tf)===trKey(t.name)}">${esc(t.name)} <b>${t.n}</b></button>`).join('')||'';
  const withTr=tf?peopleList.filter(p=>hasTraining(p,tf)).length:0;
  const bar=$('#trBar');if(bar)bar.innerHTML=tf?`<p><strong>${withTr}</strong> ${withTr===1?'person has':'people have'} <strong>${esc(tf)}</strong>.</p>${isAdmin?`<button class="btn alt" type="button" id="trAssign">Add ${esc(tf)} to people…</button>`:''}`:'';
  const byGrp=true,grpCol=!!pplCols.group;const gOf=p=>(grpCol?p.group:p.trade)||'No trade';
  const cmp=(a,b)=>String(a||'~').localeCompare(String(b||'~'),'en',{sensitivity:'base'});
  const counts=new Map();for(const p of peopleList){const k=gOf(p);counts.set(k,(counts.get(k)||0)+1)}
  const groups=[...counts.keys()].sort(cmp);if(pplTrade&&!counts.has(pplTrade))pplTrade='';
  $('#pplSum').innerHTML=`<div class="pplTotal"><b>${peopleList.length}</b> people</div>
    <div class="ptrades" role="group" aria-label="Trade"><button type="button" class="ptb" data-ptrade="" aria-pressed="${!pplTrade}">All <b>${peopleList.length}</b></button>${groups.map(g=>`<button type="button" class="ptb" data-ptrade="${esc(g)}" aria-pressed="${pplTrade===g}">${esc(g)} <b>${counts.get(g)}</b></button>`).join('')}</div>
    ${pplTrade?`<button class="btn" type="button" data-psign="${esc(pplTrade)}">${esc(pplTrade)} sign-in sheet (Excel)</button>`:'<p class="nc">Pick a trade to see only its people and get its sign-in sheet.</p>'}`;
  const cols=pplCols.cols;const trInFile=(pplCols.tr||[]).length>0;
  const list=peopleList.slice().sort((a,b)=>cmp(gOf(a),gOf(b))||cmp(a.trade,b.trade)||cmp(a.name,b.name))
    .filter(p=>!pplTrade||gOf(p)===pplTrade).filter(p=>(!q||(Object.values(p.row||{}).join(' ')+' '+p.name+' '+p.sap+' '+p.trade+' '+(p.trainings||[]).join(' ')).toLowerCase().includes(q))&&(!tf||hasTraining(p,tf)));
  const trCol=(pplCols.tr||[]).length===1?pplCols.tr[0]:null;
  const cell=(p,h)=>{if(h===trCol)return (p.trainings||[]).join(', ');const v=(p.row||{})[h];
    if(!v){if(h===pplCols.name)return p.name;if(h===pplCols.sap)return p.sap;if(h===pplCols.trade)return p.trade}return v||''};
  el.innerHTML=`<div class="ptwrap"><table class="ptab"><thead><tr><th>#</th>${cols.map(h=>`<th>${esc(h)}</th>`).join('')}${trInFile?'':'<th>Trainings</th>'}${isAdmin?'<th></th>':''}</tr></thead><tbody>
    ${list.map((p,i)=>`${byGrp&&(i===0||gOf(list[i-1])!==gOf(p))?`<tr class="pgrow"><td colspan="${cols.length+(trInFile?1:2)+(isAdmin?1:0)}"><span class="pgname">${esc(gOf(p))} <span class="nc">${counts.get(gOf(p))}</span></span></td></tr>`:''}<tr id="pr-${p.id}"><td class="nc">${i+1}</td>${cols.map(h=>`<td>${esc(cell(p,h))}</td>`).join('')}${trInFile?'':`<td>${(p.trainings||[]).map(x=>`<span class="trt">${esc(x)}</span>`).join(' ')}</td>`}
      ${isAdmin?`<td class="pact"><button class="link" type="button" data-ped="${p.id}">Edit</button><button class="link danger" type="button" data-prm="${p.id}">Remove</button></td>`:''}</tr>`).join('')}
    </tbody></table></div>${list.length?'':`<p class="nc">${tf?'Nobody has '+esc(tf)+'.':'No match.'}</p>`}`;
}
/* one trade's people as a sign-in sheet in Excel: NAME SURNAME · SAP · DUTY · Signature, five empty rows for newcomers */
async function buildSignXlsx(title,ps){
  const x=v=>String(v??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  const cell=(ref,v,s)=>{if(v===''||v==null)return `<c r="${ref}" s="${s}"/>`;
    if(typeof v==='number')return `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
    return `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`};
  const rows=[`<row r="1" ht="18" customHeight="1">${['NAME SURNAME','SAP','DUTY','Signature'].map((h,i)=>cell('ABCD'[i]+'1',h,1)).join('')}</row>`];
  const all=[...ps,{},{},{},{},{}];
  all.forEach((p,i)=>{const r=i+2;const sap=String(p.sap||'').trim();const n=/^\d+$/.test(sap)?+sap:sap;
    rows.push(`<row r="${r}" ht="30" customHeight="1">${cell('A'+r,p.name||'',2)}${cell('B'+r,n,3)}${cell('C'+r,String(p.trade||'').toUpperCase(),2)}${cell('D'+r,'',2)}</row>`)});
  const last=all.length+1;
  const sheet=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:D${last}"/>
<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="10" customWidth="1"/><col min="3" max="3" width="44" customWidth="1"/><col min="4" max="4" width="20" customWidth="1"/></cols>
<sheetData>${rows.join('')}</sheetData>
<printOptions horizontalCentered="1"/>
<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>
<headerFooter><oddHeader>&amp;L&amp;"Arial,Bold"&amp;12${x(title)}&amp;R&amp;"Arial"&amp;10&amp;D</oddHeader><oddFooter>&amp;R&amp;"Arial"&amp;9&amp;P/&amp;N</oddFooter></headerFooter>
</worksheet>`;
  const styles=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="bottom"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="bottom" wrapText="1"/></xf>
<xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="bottom"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  const sheetName=String(title).replace(/[\\/?*\[\]:]/g,' ').slice(0,31)||'Sign-in';
  const z=new JSZip();
  z.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  z.file('xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${x(sheetName)}" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">'${x(sheetName).replace(/'/g,"''")}'!$1:$1</definedName></definedNames></workbook>`);
  z.file('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file('xl/worksheets/sheet1.xml',sheet);z.file('xl/styles.xml',styles);
  return z.generateAsync({type:'uint8array',compression:'DEFLATE'});
}
async function printSignSheet(g){
  const grpCol=!!(pplCols&&pplCols.group);const gOf=p=>(grpCol?p.group:p.trade)||'No trade';
  const cmp=(a,b)=>String(a||'').localeCompare(String(b||''),'en',{sensitivity:'base'});
  const ps=peopleList.filter(p=>gOf(p)===g).sort((a,b)=>cmp(a.trade,b.trade)||cmp(a.name,b.name));
  try{const u8=await buildSignXlsx(g,ps);
    const d=new Date();const ds=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
    deliverFile(`Sign-in ${g} ${ds}.xlsx`.replace(/[\\/:*?"<>|]+/g,'-'),u8,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',g+' sign-in sheet',openPeople)}
  catch(e){toast('Could not make the sheet ('+(e.message||'error')+')')}
}
function editPersonRow(p){
  const cols=pplCols.cols;const row=Object.assign({},p.row||{});
  const trs=[...(p.trainings||[])];
  openView('pplEdit',`<h3>Edit ${esc(p.name)}</h3><form id="peForm" novalidate class="pplform">
    ${cols.map((h,i)=>(pplCols.tr||[]).length===1&&h===pplCols.tr[0]?'':`<label for="pec_${i}">${esc(h)}<input id="pec_${i}" value="${esc(row[h]||(h===pplCols.name?p.name:h===pplCols.sap?p.sap:h===pplCols.trade?p.trade:''))}" autocomplete="off"${h===pplCols.trade?' list="craftList"':''}></label>`).join('')}
    <fieldset class="mapf"><legend>Trainings</legend><div class="bchips" id="pe_trs"></div>
      <div class="tradd"><input id="pe_tr" list="trList" placeholder="Type a training, e.g. IC" autocomplete="off" aria-label="Add training"><button class="btn alt" type="button" id="pe_add">Add</button></div></fieldset>
    <div class="grid2"><button class="btn alt" type="button" id="peNo">Cancel</button><button class="btn" type="submit">Save</button></div></form>
    <datalist id="trList">${allTrainings().map(t=>`<option value="${esc(t.name)}"></option>`).join('')}</datalist>
    <datalist id="craftList">${[...new Set(peopleList.map(x=>x.trade).filter(Boolean))].sort().map(c=>`<option value="${esc(c)}"></option>`).join('')}</datalist>`);
  const draw=()=>{$('#pe_trs').innerHTML=trs.map((t,i)=>`<button type="button" class="bchip trc" data-trx="${i}" aria-label="Remove ${esc(t)}">${esc(t)} ✕</button>`).join('')||'<span class="nc">No trainings yet</span>'};draw();
  const add=()=>{const v=$('#pe_tr').value.trim();if(!v)return;const k=allTrainings().find(x=>trKey(x.name)===trKey(v));const n=k?k.name:v;if(!trs.some(x=>trKey(x)===trKey(n)))trs.push(n);$('#pe_tr').value='';draw()};
  $('#pe_trs').onclick=e=>{const b=e.target.closest('[data-trx]');if(b){trs.splice(+b.dataset.trx,1);draw()}};
  $('#pe_add').onclick=add;$('#pe_tr').onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();add()}};
  $('#peNo').onclick=openPeople;
  $('#peForm').onsubmit=async e=>{e.preventDefault();add();
    cols.forEach((h,i)=>{const el=$('#pec_'+i);if(!el)return;const v=el.value.trim();if(v)row[h]=v;else delete row[h]});
    if((pplCols.tr||[]).length===1){const h=pplCols.tr[0];if(trs.length)row[h]=trs.join(', ');else delete row[h]}
    let name=pplCols.name&&row[pplCols.name]||((pplCols.fore||pplCols.sur)?[row[pplCols.fore]||'',row[pplCols.sur]||''].join(' ').trim():'')||p.name;
    const sap=pplCols.sap?row[pplCols.sap]||'':p.sap,trade=pplCols.trade?row[pplCols.trade]||'':p.trade,group=pplCols.group?row[pplCols.group]||'':(p.group||'');
    if(!String(name).trim()){toast('Name cannot be empty');return}
    const upd={name,sap,trade,group,row,trainings:trs,editedAt:Date.now(),editedByName:myName()};
    try{await db.doc(P('people')+'/'+p.id).update(upd);Object.assign(p,upd);toast('Saved');openPeople()}catch(err){toast('Not saved ('+(err.code||'error')+')')}};
}

/* tick several people to give them one training */
function assignTraining(T){
  if(!isAdmin||!T)return;const pick=new Set();
  {const k=allTrainings().find(x=>trKey(x.name)===trKey(T));if(k)T=k.name}
  openView('trAssign',`<h3>Add ${esc(T)}</h3><p>Tick the people who have <strong>${esc(T)}</strong>.</p>
    <label for="ta_find">Search<input id="ta_find" placeholder="Name, SAP no. or trade" autocomplete="off"></label>
    <div id="taList" class="talist"></div>
    <div class="grid2"><button class="btn alt" type="button" id="taNo">Back</button><button class="btn" type="button" id="taYes">Save</button></div>`);
  const draw=()=>{const q=$('#ta_find').value.toLowerCase();
    $('#taList').innerHTML=peopleList.filter(p=>!hasTraining(p,T)&&(!q||(p.name+' '+p.sap+' '+p.trade).toLowerCase().includes(q))).sort((a,b)=>a.name.localeCompare(b.name))
      .map(p=>`<label class="tarow"><input type="checkbox" data-ta="${p.id}"${pick.has(p.id)?' checked':''}> <span><strong>${esc(p.name)}</strong> <span class="nc">${esc(p.trade||'')}${p.sap?' · '+esc(p.sap):''}</span></span></label>`).join('')||'<p class="nc">Everyone listed already has it.</p>'};
  draw();$('#ta_find').oninput=draw;
  $('#taList').onchange=e=>{const c=e.target.closest('[data-ta]');if(!c)return;if(c.checked)pick.add(c.dataset.ta);else pick.delete(c.dataset.ta)};
  $('#taNo').onclick=openPeople;
  $('#taYes').onclick=async()=>{let n=0;
    for(const id of pick){const p=peopleList.find(x=>x.id===id);if(!p)continue;const trainings=[...(p.trainings||[]),T];
      try{await db.doc(P('people')+'/'+id).update({trainings,editedAt:Date.now(),editedByName:myName()});p.trainings=trainings;n++}catch(e){toast('Stopped ('+(e.code||'error')+')');break}}
    toast(n+' updated');pplTraining=T;openPeople()};
}

/* ---------- concern list ---------- */
let concerns=[],unsubConcerns=null;
const CTYPES=['Concern','Blocker','Fix needed'];
function subscribeConcerns(){
  if(unsubConcerns)return;
  unsubConcerns=db.collection(P('concerns')).orderBy('at','desc').limit(300).onSnapshot(s=>{
    concerns=s.docs.map(d=>Object.assign({id:d.id},d.data()));updateConcernBadge();
    if(sheetView==='concerns')renderConcernList()},()=>{});
}
/* a concern can name several trades; older entries have one "trade" string */
const cTrades=c=>Array.isArray(c.trades)&&c.trades.length?c.trades:[c.trade||'All'];
const cTradeLabel=c=>cTrades(c).join(', ');
const cState=c=>c.archived?'archived':c.resolved?'resolved':'open';
const openConcerns=()=>concerns.filter(c=>cState(c)==='open');
function updateConcernBadge(){const b=$('#btnConcerns');if(!b)return;const n=openConcerns().length;b.innerHTML='Concern list'+(n?` <span class="cnt">${n}</span>`:'')}
function concernTrades(){return ['All',...dabsTrades().filter(t=>normTrade(t)!=='all')]}
/* trade picker: "All" or any mix of trades */
function tradePicker(id,sel){
  const list=[...new Set([...concernTrades(),...sel.filter(t=>t!=='All')])];
  return `<fieldset class="mapf"><legend>Affected trade</legend><div class="bchips" id="${id}">${list.map(t=>`<button type="button" class="bchip pick" data-tp="${esc(t)}" aria-pressed="${sel.includes(t)}">${esc(t)}</button>`).join('')}</div>
    <p class="nc" style="margin:6px 0 0">Pick All, or one or more trades.</p></fieldset>`;
}
function bindTradePicker(id,sel){
  const box=$('#'+id);box.onclick=e=>{const b=e.target.closest('[data-tp]');if(!b)return;const t=b.dataset.tp;
    if(t==='All'){sel.length=0;sel.push('All')}
    else{const i=sel.indexOf('All');if(i>=0)sel.splice(i,1);const j=sel.indexOf(t);if(j>=0)sel.splice(j,1);else sel.push(t);if(!sel.length)sel.push('All')}
    box.querySelectorAll('[data-tp]').forEach(x=>x.setAttribute('aria-pressed',String(sel.includes(x.dataset.tp))))};
}
let cnTab='open';
function openConcernsView(){
  const pick=['All'];
  openView('concerns',`<h3>Concern list</h3>
    <p>Concerns, blockers and things that need fixing. Open items carry over to the next night and print in red under the DABS in the Excel export. Resolved and archived items do not.</p>
    ${canWrite?`<form id="cnForm" novalidate class="pplform">
      <label for="cn_type">Type<select id="cn_type">${CTYPES.map(t=>`<option>${t}</option>`).join('')}</select></label>
      ${tradePicker('cn_trades',pick)}
      <label for="cn_desc">Description<textarea id="cn_desc" rows="3" placeholder="e.g. Scaffold on 1GST1930TY-GL04 not tagged, plating could not start"></textarea></label>
      <p class="err" id="cn_err" hidden></p>
      <button class="btn" type="submit">Add to list</button></form>`:''}
    <div class="seg cntabs" role="tablist" id="cnTabs"></div>
    <div id="cnList"></div>
    <button class="ghost" type="button" id="cnClose">Close</button>`);
  $('#cnClose').onclick=closeSheet;
  if(canWrite)bindTradePicker('cn_trades',pick);
  const fm=$('#cnForm');if(fm)fm.onsubmit=async e=>{e.preventDefault();const desc=$('#cn_desc').value.trim();
    if(!desc){const p=$('#cn_err');p.textContent='Write what the concern is.';p.hidden=false;return}
    const id='c'+Date.now().toString(36)+Math.random().toString(36).slice(2,5);
    const trades=[...pick];
    const body={type:$('#cn_type').value,trades,trade:trades.join(', '),desc,by:authUser.uid,byName:myName(),at:Date.now(),nightLabel:cur?cur.label:'',resolved:false,archived:false,hist:[]};
    concerns.unshift(Object.assign({id},body));cnTab='open';renderConcernList();updateConcernBadge();$('#cn_desc').value='';$('#cn_err').hidden=true;
    pick.length=0;pick.push('All');$('#cn_trades').querySelectorAll('[data-tp]').forEach(x=>x.setAttribute('aria-pressed',String(x.dataset.tp==='All')));
    db.doc(P('concerns')+'/'+id).set(body).catch(err=>toast('Not saved ('+(err.code||'error')+')'));toast('Added to the concern list')};
  $('#panel').onclick=e=>{const tb=e.target.closest('[data-cntab]');if(tb){cnTab=tb.dataset.cntab;renderConcernList();return}
    const b=e.target.closest('[data-cn]');if(!b)return;const c=concerns.find(x=>x.id===b.dataset.c);if(!c)return;concernAction(b.dataset.cn,c)};
  renderConcernList();
}
function concernRow(c){
  const stt=cState(c);const carried=cur&&c.at<cur.loadedAt&&stt==='open';
  const btn=(a,t,cls)=>`<button class="link${cls?' '+cls:''}" type="button" data-cn="${a}" data-c="${c.id}">${t}</button>`;
  return `<div class="cn ${stt!=='open'?'done':''} ${stt==='archived'?'arch':''}" id="cn-${c.id}">
    <div class="cnh"><span class="ctype t-${normTrade(c.type)}">${esc(c.type)}</span><span class="ctrade">${esc(cTradeLabel(c))}</span>${carried?`<span class="nc">since ${esc(new Date(c.at).toLocaleDateString('en-GB',{day:'numeric',month:'short'}))}</span>`:''}</div>
    <div class="cnd">${esc(c.desc)}</div>
    <div class="nc">${esc(c.byName||'Someone')} · ${esc(fmtDT(c.at))}${c.editedAt?` · edited by ${esc(c.editedByName||'someone')} ${esc(fmtDT(c.editedAt))}`:''}${c.resolved?` · resolved by ${esc(c.resolvedByName||'someone')} ${esc(fmtDT(c.resolvedAt))}`:''}${c.archived?` · archived by ${esc(c.archivedByName||'someone')} ${esc(fmtDT(c.archivedAt))}`:''}</div>
    ${canWrite?`<div class="cnb">${stt==='open'?btn('edit','Edit')+btn('resolve','Resolved')+btn('archive','Archived')
      :stt==='resolved'?btn('reopen','Reopen')+btn('archive','Archived'):btn('restore','Back to open')}${btn('del','Delete','danger')}</div>`:''}
  </div>`;
}
function renderConcernList(){
  const el=$('#cnList');if(!el)return;
  const open=openConcerns();const since=Date.now()-14*864e5;
  const done=concerns.filter(c=>cState(c)==='resolved'&&(c.resolvedAt||0)>=since);
  const arch=concerns.filter(c=>cState(c)==='archived').sort((a,b)=>(b.archivedAt||0)-(a.archivedAt||0));
  const tabs=[['open','Open',open.length],['resolved','Resolved',done.length],['archived','Archived',arch.length]];
  const tb=$('#cnTabs');if(tb)tb.innerHTML=tabs.map(([k,t,n])=>`<button type="button" role="tab" data-cntab="${k}" aria-pressed="${cnTab===k}" aria-selected="${cnTab===k}">${t} <span class="nc">${n}</span></button>`).join('');
  const list=cnTab==='resolved'?done:cnTab==='archived'?arch:open;
  const empty={open:'Nothing open.',resolved:'Nothing resolved in the last 14 days.',archived:'Nothing archived.'}[cnTab];
  el.innerHTML=(cnTab==='archived'?'<p class="nc">Archived items are kept for reference. They do not carry over and are not printed in the Excel export.</p>':'')+(list.map(concernRow).join('')||`<p class="nc">${empty}</p>`);
}
function concernWarn(c,verb,onYes){
  const mine=authUser&&c.by===authUser.uid;
  openView('concernWarn',`<h3>${verb} this ${esc(c.type.toLowerCase())}?</h3>
    <div class="cn"><div class="cnd">${esc(c.desc)}</div></div>
    <p>Entered by <strong>${esc(mine?'you':(c.byName||'a teammate'))}</strong> at ${esc(fmtDT(c.at))}.${mine?'':' Make sure they know about the change.'}</p>
    <div class="grid2"><button class="btn alt" type="button" id="cwNo">Cancel</button><button class="btn${verb==='Delete'?' danger':''}" type="button" id="cwYes">${verb}</button></div>`);
  $('#cwNo').onclick=openConcernsView;$('#cwYes').onclick=onYes;
}
function concernAction(act,c){
  const ref=db.doc(P('concerns')+'/'+c.id);const h=x=>[...(c.hist||[]),{at:Date.now(),byName:myName(),ch:x}].slice(-20);
  const save=(upd,msg,tab)=>{ref.update(upd).catch(e=>toast('Not saved ('+(e.code||'error')+')'));Object.assign(c,upd);if(tab)cnTab=tab;openConcernsView();updateConcernBadge();if(msg)toast(msg)};
  if(act==='del')concernWarn(c,'Delete',async()=>{try{await ref.delete();concerns=concerns.filter(x=>x.id!==c.id);toast('Deleted')}catch(e){toast('Not deleted ('+(e.code||'error')+')')}openConcernsView();updateConcernBadge()});
  else if(act==='resolve')concernWarn(c,'Resolve',()=>save({resolved:true,resolvedAt:Date.now(),resolvedBy:authUser.uid,resolvedByName:myName(),hist:h('Resolved')},'Marked as resolved'));
  else if(act==='reopen')concernWarn(c,'Reopen',()=>save({resolved:false,resolvedAt:null,resolvedByName:'',hist:h('Reopened')},'Reopened','open'));
  else if(act==='archive')concernWarn(c,'Archive',()=>save({archived:true,archivedAt:Date.now(),archivedBy:authUser.uid,archivedByName:myName(),hist:h('Archived')},'Archived'));
  else if(act==='restore')concernWarn(c,'Restore',()=>save({archived:false,archivedAt:null,archivedByName:'',resolved:false,resolvedAt:null,resolvedByName:'',hist:h('Back to open')},'Back on the open list','open'));
  else if(act==='edit')concernWarn(c,'Edit',()=>{
    const pick=[...cTrades(c)];
    openView('concernEdit',`<h3>Edit ${esc(c.type.toLowerCase())}</h3><form id="ceForm" novalidate class="pplform">
      <label for="ce_type">Type<select id="ce_type">${CTYPES.map(t=>`<option${t===c.type?' selected':''}>${t}</option>`).join('')}</select></label>
      ${tradePicker('ce_trades',pick)}
      <label for="ce_desc">Description<textarea id="ce_desc" rows="4">${esc(c.desc)}</textarea></label>
      <div class="grid2"><button class="btn alt" type="button" id="ceNo">Cancel</button><button class="btn" type="submit">Save</button></div></form>`);
    bindTradePicker('ce_trades',pick);
    $('#ceNo').onclick=openConcernsView;
    $('#ceForm').onsubmit=e=>{e.preventDefault();const nd=$('#ce_desc').value.trim();if(!nd){toast('Description cannot be empty');return}
      const trades=[...pick];
      save({type:$('#ce_type').value,trades,trade:trades.join(', '),desc:nd,editedAt:Date.now(),editedByName:myName(),hist:h('Edited (was: '+c.desc.slice(0,80)+')')},'Saved')};
  });
}
/* the Excel export prints only what is still open */
let concernsAt=null;   // bulk download: the concern list as it stood on that night
function exportConcerns(){
  if(concernsAt){const t=concernsAt;return concerns.filter(c=>c.at<=t&&!(c.resolved&&(c.resolvedAt||0)<=t)&&!(c.archived&&(c.archivedAt||0)<=t)).sort((a,b)=>a.at-b.at)}
  return openConcerns().sort((a,b)=>a.at-b.at)}

/* ---------- menu ---------- */
function openMenu(){
  const role=isAdmin?'Admin':canWrite?'Contributor':'Viewer';
  const it=(id,label,sub,show=true)=>show?`<button class="mi" type="button" id="${id}"><strong>${label}</strong><span>${sub}</span></button>`:'';
  openView('menu',`<h3>Menu</h3><div class="menu">
    ${it('mSearch','Search history','Find a tag or activity: every night it was on, status and blockers')}
    ${it('mArchive','Archive','Earlier nights, open or delete')}
    ${it('mConcerns','Concern list',openConcerns().length+' open')}
    ${it('mHc','Headcount',cur&&cur.headcount?'Added for '+cur.label+' · prints under the report':'Upload tonight\'s headcount picture',!!cur)}
    ${it('mBrief','Daily Activity Briefing','Word documents for each trade',!!doc)}
    ${it('mFill','Fill from field sheet','Load the DABS the team filled in (Excel or pictures) to set Done / Ongoing / Not done and remarks',!!cur&&canWrite)}
    ${it('mPeople','Personel',peopleList.length+' people · edit names and roles')}
    ${it('mReplace','Replace tonight\'s DABS','Load a corrected file for '+(cur?cur.label:''),isAdmin&&!!cur)}
    ${it('mSettings','Settings','Briefing details and sign-in crafts',isAdmin)}
    ${it('mTeam','Team & approvals','Who can use the app',isAdmin)}
    ${it('mFromTest','Bring Personel and settings from the test app','One-time move of the names, roles, trainings and briefing details you entered in the test version',ENV==='live'&&isAdmin)}
    ${it('mCopy','Copy live nights into test','Test version only: practise with real DABS',ENV==='test'&&isAdmin)}
    </div>
    <div class="bk"><h4>Account</h4><p>Signed in as <strong>${esc(myName())}</strong> (${esc(authUser&&authUser.email||'')}) · ${role}</p><p class="nc">App version ${APP_VERSION}</p>
      <button class="btn alt" type="button" id="signOut">Sign out</button></div>
    ${standalone()?'':`<div class="bk"><h4>Install on your phone</h4>${installPrompt?'<button class="btn" type="button" id="doInstall">Install app</button>':''}
      <p><strong>Android (Chrome):</strong> menu ⋮ → Install app.<br><strong>iPhone (Safari):</strong> Share button → Add to Home Screen.</p></div>`}
    <button class="ghost" type="button" id="mClose">Close</button>`);
  const on=(id,f)=>{const b=$('#'+id);if(b)b.onclick=f};
  on('mClose',closeSheet);on('mSearch',openSearch);on('mArchive',openArchive);on('mConcerns',openConcernsView);on('mBrief',openBriefing);on('mHc',openHeadcount);on('mPeople',openPeople);on('mFill',openFill);
  on('mSettings',openSettings);on('mTeam',openTeam);on('mCopy',copyLiveToTest);on('mFromTest',copyTestSetup);on('mReplace',()=>{closeSheet();$('#replaceInput').click()});
  on('signOut',async()=>{closeSheet();await fbSignOut()});
  on('doInstall',async()=>{try{installPrompt.prompt();await installPrompt.userChoice}catch(e){}installPrompt=null;openMenu()});
}

/* ---------- live only: bring the Personel list and settings entered in the test version ---------- */
async function copyTestSetup(){
  if(ENV!=='live'||!isAdmin)return;
  openView('fromTest',`<h3>Bring Personel and settings from the test app</h3>
    <p>Copies everyone on the test Personel page (names, SAP no., roles, trainings) and the briefing details from Settings. People already here are not doubled. The test app is only read.</p>
    <div class="grid2"><button class="btn alt" type="button" id="ftNo">Cancel</button><button class="btn" type="button" id="ftYes">Copy</button></div><p class="nc" id="ftMsg"></p>`);
  $('#ftNo').onclick=closeSheet;
  $('#ftYes').onclick=async()=>{const b=$('#ftYes');b.disabled=true;const msg=t=>{const m=$('#ftMsg');if(m)m.textContent=t};
    try{const tp=await db.collection('test_people').get();let n=0,skip=0;
      for(const d of tp.docs){const x=d.data();if(x.active===false)continue;
        const dup=peopleList.find(p=>(x.sap&&p.sap===x.sap)||(!x.sap&&p.name.toLowerCase()===String(x.name||'').toLowerCase()&&normTrade(p.trade)===normTrade(x.trade)));
        if(dup){skip++;continue}
        msg('Copying '+(x.name||'')+'…');await db.doc(P('people')+'/'+d.id).set(x);peopleList.push(Object.assign({id:d.id},x));n++}
      const ts=await db.doc('test_settings/main').get();let sNote='';
      if(ts.exists){await db.doc(P('settings')+'/main').merge(ts.data());sNote=' · settings copied'}
      msg(`${n} people copied`+(skip?`, ${skip} already here`:'')+sNote+'.');toast('Copied from the test app')}
    catch(e){msg('Stopped ('+(e.code||e.message||'error')+')');b.disabled=false}};
}

/* ---------- test only: copy real nights so the new version can be tried on them ---------- */
async function copyLiveToTest(){
  if(ENV!=='test'||!isAdmin)return;
  openView('copy',`<h3>Copy live nights into test</h3><p>The last ${NIGHTS_ON_OPEN} nights from the live app are copied here with their statuses and notes. The live app is only read, never changed.</p>
    <div class="grid2"><button class="btn alt" type="button" id="cpNo">Cancel</button><button class="btn" type="button" id="cpYes">Copy</button></div><p class="nc" id="cpMsg"></p>`);
  $('#cpNo').onclick=closeSheet;
  $('#cpYes').onclick=async()=>{const b=$('#cpYes');b.disabled=true;const msg=t=>{const m=$('#cpMsg');if(m)m.textContent=t};
    try{const ln=await db.collection(LIVE('nights')).orderBy('loadedAt','desc').limit(NIGHTS_ON_OPEN).get();let n=0;
      for(const d of ln.docs){const id=d.id,data=d.data();if(allNights().some(x=>x.id===id))continue;msg('Copying '+(data.label||id)+'…');
        const fid=data.fileId||id;const f=await db.doc(LIVE('files')+'/'+fid).get();if(!f.exists)continue;
        await db.doc(P('files')+'/'+fid).set(f.data());
        const its=await db.collection(LIVE('nights')+'/'+id+'/items').get();
        for(const it of its.docs)await db.doc(P('nights')+'/'+id+'/items/'+it.id).set(it.data());
        const key=data.dateKey||dateKeyFrom(data.label,data.loadedAt);
        await db.doc(P('nights')+'/'+id).set(Object.assign({},data,{dateKey:key||''}));
        if(key)try{await db.doc(P('dates')+'/'+key).create({nightId:id,by:authUser.uid,byName:myName(),at:Date.now()})}catch(e){}
        n++}
      toast(n?'Copied '+n+' nights':'Nothing new to copy');closeSheet()}
    catch(e){msg('Copy stopped ('+(e.code||e.message||'error')+')');b.disabled=false}};
}

/* ---------- search history: every night a tag or activity was on the DABS ---------- */
const sNorm=x=>String(x||'').toUpperCase().replace(/[^A-Z0-9]/g,'');
function histEntries(){
  const src=new Map(tagHist);
  for(const n of allNights())if(!src.has(n.id)&&n.items)src.set(n.id,{label:n.label,at:n.loadedAt,dateKey:nightDateKey(n),items:n.items});
  if(cur&&doc)src.set(cur.id,{label:cur.label,at:cur.loadedAt,dateKey:nightDateKey(cur),items:compactItems()});
  return src;
}
function dateText(e){if(e.dateKey){const [y,m,d]=e.dateKey.split('-');return new Date(+y,+m-1,+d).toLocaleDateString('en-GB',{weekday:'short',day:'numeric',month:'short',year:'numeric'})}return e.label||''}
function runSearch(q){
  q=String(q||'').trim();if(q.length<2)return null;
  const qn=sNorm(q),words=q.toLowerCase().split(/\s+/).filter(Boolean);
  const groups=new Map();
  for(const [nid,e] of histEntries())for(const it of e.items||[]){
    const tagHit=qn.length>=2&&tokens(it.t).concat([sNorm(it.t)]).some(tk=>sNorm(tk).includes(qn));
    const txt=(it.a+' '+(it.n||'')+' '+(it.dr||'')).toLowerCase();
    const actHit=words.every(w=>txt.includes(w));
    if(!tagHit&&!actHit)continue;
    const key=it.t||it.a;if(!groups.has(key))groups.set(key,{tag:it.t,rows:[]});
    groups.get(key).rows.push({nid,e,it});
  }
  const out=[...groups.values()];
  for(const g of out)g.rows.sort((a,b)=>b.e.at-a.e.at);
  out.sort((a,b)=>b.rows[0].e.at-a.rows[0].e.at);
  return out;
}
function openSearch(){
  openView('search',`<h3>Search history</h3>
    <p>Type a tag number (part of it is enough, e.g. <strong>GL04</strong> or <strong>1CEX2478</strong>) or words from the activity (e.g. <strong>lisega</strong>). Every night the job was on the DABS is listed with its status and blockers.</p>
    <label for="sh_q">Tag or activity<input id="sh_q" autocomplete="off" inputmode="search" placeholder="e.g. 1GST1930TY-GL04"></label>
    <div id="sh_res"></div>
    <button class="ghost" type="button" id="shClose">Close</button>`);
  $('#shClose').onclick=closeSheet;
  let t=null;$('#sh_q').oninput=e=>{clearTimeout(t);t=setTimeout(()=>renderSearch(e.target.value),200)};
  $('#sh_res').onclick=async e=>{const b=e.target.closest('[data-shopen]');if(!b)return;
    let n=allNights().find(x=>x.id===b.dataset.shopen);
    if(!n){try{const d=await db.doc(P('nights')+'/'+b.dataset.shopen).get();if(d.exists)n=Object.assign({id:d.id},d.data())}catch(err){}}
    if(!n){toast('That night is no longer in the archive');return}
    closeSheet();try{await openNight(n);window.scrollTo(0,0);toast('Opened '+n.label)}catch(err){toast(err.message)}};
  setTimeout(()=>$('#sh_q').focus(),50);
}
function renderSearch(q){
  const el=$('#sh_res');if(!el)return;const res=runSearch(q);
  if(!res){el.innerHTML='';return}
  if(!res.length){el.innerHTML=`<p class="nc">Nothing found for “${esc(q)}”. ${tagHistReady?'':'History is still loading, try again in a moment.'}</p>`;return}
  const tone=s=>s==='DONE'?'ok':s==='ONGOING'?'go':s==='NOT DONE'?'no':'un';
  el.innerHTML=`<p class="nc">${res.length} ${res.length===1?'job':'jobs'} found</p>`+res.slice(0,60).map(g=>{
    const r=g.rows,first=r[r.length-1],last=r[0];
    const doneAt=r.slice().reverse().find(x=>x.it.s==='DONE');
    const notDone=new Set(r.filter(x=>x.it.s!=='DONE').map(x=>x.nid)).size;
    return `<section class="shg"><h4 class="tag">${esc(g.tag||'—')}</h4>
      <p class="nc">On ${r.length} ${r.length===1?'night':'nights'} · first ${esc(dateText(first.e))} · last ${esc(dateText(last.e))}${doneAt?` · <strong class="ok">DONE on ${esc(dateText(doneAt.e))}</strong>`:''}${notDone?` · not done on ${notDone}`:''}</p>
      <ul class="shl">${r.map(x=>`<li><button class="link" type="button" data-shopen="${esc(x.nid)}">${esc(dateText(x.e))}</button>
        <span class="hs ${tone(x.it.s)}">${esc(x.it.s||'NOT UPDATED')}</span>
        <span class="sha">${esc(x.it.a)}${x.it.l?' · Lvl '+esc(x.it.l):''}${(x.it.tr||[]).length?' · '+esc(x.it.tr.join(', ')):''}${x.it.x?' · added on night':''}</span>
        ${(x.it.b||[]).length?`<span class="shb">Blocker: ${esc(x.it.b.join(', '))}</span>`:''}
        ${x.it.n?`<span class="shn">${esc(x.it.n)}</span>`:''}</li>`).join('')}</ul></section>`}).join('');
}
/* ---------- Daily Activity Briefing: per-trade Word documents in the site DAB format ---------- */
const lvlShort=l=>String(l||'').replace(/\.0+$/,'').replace(/^([+-]?\d+)\.(\d*?)0+$/,'$1.$2').replace(/\.$/,'');
function previousNight(){if(!cur)return null;return byDate().filter(n=>n.loadedAt<cur.loadedAt)[0]||null}
/* QC has no DAB of its own: its jobs go on the Piping DAB */
const isQC=T=>normTrade(T)==='qc';
const qcTrades=()=>dabsTrades().filter(isQC);
const briefMembers=T=>normTrade(T)==='piping'?[T,...qcTrades()]:[T];
function tradeItems(T){const ms=briefMembers(T);return allItems().filter(it=>tradeNames(it).some(n=>ms.includes(n)))}
/* Turn the DABS activity into what this trade actually does on that job. */
const TRADE_WORDS=[
  ['Lifting',[[/rigg|pre[\s-]*lift/i,c=>c],[/lifting aid/i,'Lifting aid for fit-up'],[/fit.?up/i,'Lifting aid for fit-up'],[/erect/i,'Lifting activity for erection'],[/deliver/i,'Delivery (offload and lift)'],[/skat|movement|move/i,'Skating / load movement'],[/weld/i,'Lifting support for welding'],[/lift/i,'Lifting activity']]],
  ['Piping',[[/fit.?up/i,'Fit-up activity'],[/weld/i,'Spool welding'],[/erect/i,'Spool erection'],[/lift/i,'Rigging support for lifting'],[/scaffold/i,'Access check for scaffold']]],
  ['Plating',[[/erect/i,'Support erection'],[/weld/i,'Support welding'],[/fit.?up/i,'Support fit-up'],[/lift/i,'Support lifting preparation']]],
  ['Scaffolding',[[/scaffold/i,'Scaffold erection for access'],[/strip|dismantl/i,'Scaffold strip'],[/.*/,c=>'Scaffold access for '+c.toLowerCase()]]],
  ['QC',[[/weld/i,'Weld inspection'],[/fit.?up/i,'Fit-up inspection'],[/.*/,c=>'QC inspection: '+c.toLowerCase()]]]
];
function tradeActivity(act,T){
  const raw=String(act||'').replace(/\s+/g,' ').trim();
  const pri=(/^(P\d)\s*:\s*/i.exec(raw)||[])[1]||'';
  const quals=[...raw.matchAll(/\(([^)]+)\)/g)].map(m=>m[1].trim());
  const core=raw.replace(/^(P\d)\s*:\s*/i,'').replace(/\([^)]*\)/g,'').trim();
  const rules=(TRADE_WORDS.find(([k])=>normTrade(k)===normTrade(T))||[])[1]||[];
  let phrase=core;for(const [re,txt] of rules)if(re.test(core)){phrase=typeof txt==='function'?txt(core):txt;break}
  const q=quals.filter(x=>!phrase.toLowerCase().includes(x.toLowerCase()));
  return (pri?pri.toUpperCase()+' ':'')+phrase+(q.length?' ('+q.join(', ')+')':'');
}
function suggestToday(T){
  const lines=[],seen=new Set();
  for(const it of tradeItems(T)){const k=(it.tag||it.act)+'|'+it.level+'|'+it.act;if(seen.has(k))continue;seen.add(k);
    const tn=tradeNames(it);const act=tradeActivity(it.act,(!tn.includes(T)&&tn.some(isQC))?'QC':T);
    lines.push({p:/^P\d/.test(act)?act.slice(0,2):'P9',t:'*'+(it.tag||it.act)+(it.level&&it.level!=='—'?' ('+lvlShort(it.level)+')':'')+' – '+act})}
  return lines.map((x,i)=>Object.assign(x,{i})).sort((a,b)=>a.p.localeCompare(b.p)||a.i-b.i).map(x=>x.t).join('\n');
}
function suggestPrev(T){
  const lines=[];const pn=previousNight();const from=pn?pn.loadedAt:0;
  const ms=briefMembers(T);
  for(const c of concerns){if(c.archived)continue;const ts=cTrades(c);if(!(ts.includes('All')||ts.some(t=>ms.includes(t))))continue;
    if(!c.resolved)lines.push(c.desc);
    else if((c.resolvedAt||0)>=from)lines.push('Resolved: '+c.desc)}
  return lines.join('\n');
}
function suggestNotWell(T){
  const pn=previousNight();if(!pn)return '';
  const src=(tagHist.get(pn.id)||{}).items||pn.items||[];const by=new Map();
  for(const it of src){if(it.tr&&it.tr.length&&!it.tr.includes(T))continue;
    for(const b of it.b||[]){if(!by.has(b))by.set(b,[]);by.get(b).push(it.t||it.a)}}
  return [...by.entries()].map(([b,ts])=>b+': '+[...new Set(ts)].join(', ')).join('\n');
}
function briefingData(){
  const b=(cur&&cur.briefing)?JSON.parse(JSON.stringify(cur.briefing)):{};
  b.trades=b.trades||{};
  for(const k of Object.keys(b.trades))if(isQC(k))delete b.trades[k];
  for(const T of dabsTrades().filter(t=>!isQC(t)&&(tradeItems(t).length||settings.mapping[t]))){
    const t=b.trades[T]=b.trades[T]||{};
    // suggestions stay up to date until someone types in that box
    t.edited=t.edited||{};const ed=f=>t.edited[f]&&t[f]!=null;
    if(!ed('today'))t.today=suggestToday(T);
    if(!ed('prev'))t.prev=suggestPrev(T);
    if(!ed('notWell'))t.notWell='';   // left for the Black Hat to fill in
    if(t.well==null)t.well='';
    if(!ed('other'))t.other=settings.otherTeams||'';
    if(!ed('site'))t.site=settings.siteNews||'';
    if(t.bh==null)t.bh='';
  }
  return b;
}
let brief=null,briefTrade=null,briefT=null;
function saveBriefing(){
  clearTimeout(briefT);briefT=setTimeout(()=>{if(!cur||!canWrite||!brief)return;cur.briefing=brief;
    db.doc(P('nights')+'/'+cur.id).update({briefing:brief}).catch(()=>{})},800);
}
/* the trade a person is listed under in the personnel Excel (Piping, Lifting, Plating, Scaffolding, QC) */
function grpKey(t){const s=String(t||'').toLowerCase().replace(/[^a-z]/g,'');if(!s)return '';
  if(/^qc|quality/.test(s))return 'qc';if(/scaf/.test(s))return 'scaf';if(/plat/.test(s))return 'plat';if(/pip|weld|pwht/.test(s))return 'pip';if(/lift|rigg/.test(s))return 'lift';return s}
function signers(T){
  const ms=briefMembers(T);const keys=ms.map(grpKey);
  const want=ms.flatMap(x=>settings.mapping[x]||[]).map(normTrade);
  const cmp=(a,b)=>String(a||'').localeCompare(String(b||''),'en',{sensitivity:'base'});
  const mine=p=>p.group?keys.includes(grpKey(p.group)):want.includes(normTrade(p.trade));
  return peopleList.filter(mine).sort((a,b)=>cmp(a.trade,b.trade)||cmp(a.name,b.name));
}
function openBriefing(){
  if(!doc){toast('Load tonight\'s DABS first');return}
  brief=briefingData();const trades=Object.keys(brief.trades);
  if(!briefTrade||!trades.includes(briefTrade))briefTrade=trades[0];
  const ta=(id,label,v,rows)=>`<label for="${id}">${label}<textarea id="${id}" rows="${rows||3}"${canWrite?'':' readonly'}>${esc(v||'')}</textarea></label>`;
  const t=brief.trades[briefTrade]||{};
  openView('briefing',`<h3>Daily Activity Briefing · ${esc(cur.label)}</h3>
    <p>Fill the names once for the night; the rest is suggested from the DABS and the concern list. Everyone on the team sees the same briefing.</p>
    <div class="grid2"><label for="bf_ic">Incident Controller<input id="bf_ic" value="${esc(brief.ic||'')}" list="bf_ic_l" autocomplete="off"${canWrite?'':' readonly'}></label>
      <label for="bf_tmic">TMIC / FPOS person<input id="bf_tmic" value="${esc(brief.tmic||'')}" list="bf_tmic_l" autocomplete="off"${canWrite?'':' readonly'}></label></div>
    <label for="bf_fa">First Aider<input id="bf_fa" value="${esc(brief.firstAider||'')}" list="bf_fa_l" autocomplete="off"${canWrite?'':' readonly'}></label>
    <div class="filters btabs" role="tablist">${trades.map(T=>`<button class="chip" type="button" role="tab" data-bt="${esc(T)}" aria-pressed="${T===briefTrade}">${esc(T)}</button>`).join('')}</div>
    <div class="bform">
      <label for="bf_bh">Black Hat supervisor facilitating the brief<input id="bf_bh" value="${esc(t.bh)}"${canWrite?'':' readonly'}></label>
      ${ta('bf_prev','Feedback from any issues raised at the previous DAB',t.prev,3)}
      ${ta('bf_well','What worked well? (previous workday)',t.well,2)}
      ${ta('bf_notWell','What didn\'t work well and how can we make it better?',t.notWell,3)}
      ${ta('bf_today','Today: who is doing what and where, big new risks',t.today,4)}
      ${ta('bf_other','Will any other teams be working in our areas?',t.other,3)}
      ${ta('bf_site','What is happening on site that the team need to know?',t.site,3)}
      ${canWrite?'<button class="link" type="button" id="bf_reset">Refill suggestions for this trade</button>':''}
      <div class="bsign" id="bf_sign"></div>
    </div>
    <div class="grid2"><button class="btn alt" type="button" id="bf_all">All trades (one file)</button><button class="btn" type="button" id="bf_one">Word: ${esc(briefTrade)}</button></div>
    <button class="ghost" type="button" id="bfClose">Close</button>`);
  refreshBriefingPeople();
  $('#bfClose').onclick=closeSheet;
  const bindCommon=(id,k)=>{$(id).oninput=e=>{brief[k]=e.target.value;saveBriefing()}};
  // names with the matching training come up as suggestions
  const sug=(re)=>peopleList.filter(p=>(p.trainings||[]).some(t=>re.test(t))).map(p=>p.name).sort();
  for(const [id,re] of [['bf_ic',/incident|^\s*i\.?c\b/i],['bf_tmic',/tmic|fpos|trauma/i],['bf_fa',/first\s*aid|fpos/i]]){
    let dl=document.getElementById(id+'_l');if(!dl){dl=document.createElement('datalist');dl.id=id+'_l';$('#panel').appendChild(dl)}
    dl.innerHTML=sug(re).map(n=>`<option value="${esc(n)}"></option>`).join('')}
  bindCommon('#bf_ic','ic');bindCommon('#bf_tmic','tmic');bindCommon('#bf_fa','firstAider');
  for(const [id,k] of [['#bf_bh','bh'],['#bf_prev','prev'],['#bf_well','well'],['#bf_notWell','notWell'],['#bf_today','today'],['#bf_other','other'],['#bf_site','site']])
    $(id).oninput=e=>{const t=brief.trades[briefTrade];t[k]=e.target.value;t.edited=t.edited||{};t.edited[k]=true;saveBriefing()};
  for(const b of document.querySelectorAll('[data-bt]'))b.onclick=()=>{briefTrade=b.dataset.bt;openBriefing()};
  const rs=$('#bf_reset');if(rs)rs.onclick=()=>{const T=briefTrade;const k=brief.trades[T];
    Object.assign(k,{edited:{},today:suggestToday(T),prev:suggestPrev(T),notWell:'',other:settings.otherTeams||'',site:settings.siteNews||''});saveBriefing();openBriefing()};
  $('#bf_one').onclick=()=>downloadBriefing([briefTrade]);
  $('#bf_all').onclick=()=>downloadBriefing(trades);
}
function refreshBriefingPeople(){
  const el=$('#bf_sign');if(!el||!briefTrade)return;const ps=signers(briefTrade);
  el.innerHTML=`<strong>Sign-in sheet: ${ps.length} ${ps.length===1?'person':'people'}</strong> <span class="nc">(${peopleList.some(p=>p.group)?'people listed under '+esc(briefMembers(briefTrade).join(' + '))+' in the personnel list, by duty':esc(briefMembers(briefTrade).flatMap(x=>settings.mapping[x]||[]).join(', ')||'no crafts set: Menu → Settings')})</span>`;
}
async function downloadBriefing(trades){
  if(!brief)brief=briefingData();
  try{
    const u8=await buildDabDocx(trades);
    const date=(nightDateKey(cur)||'').split('-').reverse().join('-');
    const name='DAB '+(trades.length===1?trades[0]+' ':'')+(date||cur.label)+'.docx';
    deliverFile(name,u8,'application/vnd.openxmlformats-officedocument.wordprocessingml.document','Briefing ready',openBriefing);
  }catch(e){toast('Could not create the document ('+(e.message||'error')+')')}
}

/* --- WordprocessingML, written directly so the app needs no extra library --- */
const xe=s=>String(s??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
function wRun(t,o={}){
  const rp=(o.b?'<w:b/>':'')+(o.i?'<w:i/>':'')+(o.color?`<w:color w:val="${o.color}"/>`:'')+(o.sz?`<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>`:'');
  return `<w:r>${rp?`<w:rPr>${rp}</w:rPr>`:''}<w:t xml:space="preserve">${xe(t)}</w:t></w:r>`;
}
function wP(runs,o={}){
  const pp=`<w:pPr><w:spacing w:before="${o.before||0}" w:after="${o.after||0}" w:line="240" w:lineRule="auto"/>${o.jc?`<w:jc w:val="${o.jc}"/>`:''}</w:pPr>`;
  return `<w:p>${pp}${Array.isArray(runs)?runs.join(''):runs}</w:p>`;
}
const wText=(t,o={})=>String(t||'').split('\n').map(line=>wP(wRun(line,o),{jc:o.jc})).join('')||wP('',{});
function wCell(content,o={}){
  const pr=`<w:tcPr><w:tcW w:w="${o.w}" w:type="dxa"/>${o.span>1?`<w:gridSpan w:val="${o.span}"/>`:''}${o.fill?`<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>`:''}<w:tcMar><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tcMar><w:vAlign w:val="${o.v||'center'}"/></w:tcPr>`;
  return `<w:tc>${pr}${content||wP('')}</w:tc>`;
}
function wRow(cells,o={}){return `<w:tr><w:trPr>${o.h?`<w:trHeight w:val="${o.h}" w:hRule="${o.rule||'atLeast'}"/>`:''}<w:cantSplit/>${o.header?'<w:tblHeader/>':''}</w:trPr>${cells.join('')}</w:tr>`}
function wTable(grid,rows,o={}){
  const b=o.noBorder?'<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>'
    :'<w:tblBorders><w:top w:val="single" w:sz="8" w:color="404040"/><w:left w:val="single" w:sz="8" w:color="404040"/><w:bottom w:val="single" w:sz="8" w:color="404040"/><w:right w:val="single" w:sz="8" w:color="404040"/><w:insideH w:val="single" w:sz="4" w:color="404040"/><w:insideV w:val="single" w:sz="4" w:color="404040"/></w:tblBorders>';
  return `<w:tbl><w:tblPr><w:tblW w:w="${grid.reduce((a,b)=>a+b,0)}" w:type="dxa"/><w:tblLayout w:type="fixed"/>${b}</w:tblPr><w:tblGrid>${grid.map(g=>`<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`;
}
const PAGE_BREAK='<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const C={lbl:'FAD7BF',red:'E04B3F',green:'2FA352',amber:'F5B041',sec:'F8CBAD',band:'D8E4BC',sign:'E9925F'};
function dabPage1(T){
  const S=settings,b=brief,t=b.trades[T]||{};
  const G=[2150,1650,1500,1800,1450,1916],W=G.reduce((a,b)=>a+b,0);
  const L=(txt,fill,o={})=>wCell(wText(txt,{b:true,sz:o.sz||19,color:o.color}),{w:o.w,span:o.span,fill:fill||C.lbl});
  const V=(txt,o={})=>wCell(wText(txt,{sz:o.sz||20,jc:o.jc}),{w:o.w,span:o.span});
  const date=(nightDateKey(cur)||'').split('-').reverse().join('/');
  const head=(txt,fill)=>wRow([wCell(wText(txt,{b:true,sz:19}),{w:W,span:6,fill:fill||C.sec})]);
  const band=txt=>wRow([wCell(wText(txt,{b:true,sz:19,jc:'center'}),{w:W,span:6,fill:C.band})]);
  const body=(txt,h)=>wRow([wCell(wText(txt,{sz:20}),{w:W,span:6,v:'top'})],{h:h||1000});
  const rows=[
    wRow([L('Date',null,{w:G[0]}),V(date,{w:G[1]}),L('Start Time',null,{w:G[2]}),V(S.startTime,{w:G[3]}),L('Finish Time',null,{w:G[4]}),V(S.finishTime,{w:G[5]})],{h:360}),
    wRow([L('Project Name',null,{w:G[0]}),V(S.projectName,{w:G[1]+G[2],span:2}),L('Company',null,{w:G[3]}),V(S.company,{w:G[4]+G[5],span:2})],{h:340}),
    wRow([L('Work Location',null,{w:G[0]}),V(S.workLocation,{w:W-G[0],span:5})],{h:340}),
    wRow([L('Black Hat Supervisor Facilitating the Brief',null,{w:G[0]+G[1]+G[2]+G[3],span:4}),V(t.bh,{w:G[4]+G[5],span:2})],{h:340}),
    wRow([L('Incident Controller',C.red,{w:G[0],color:'FFFFFF'}),V(b.ic,{w:G[1]+G[2],span:2}),L('TMIC / FPOS Person',C.green,{w:G[3],color:'FFFFFF',sz:17}),V(b.tmic,{w:G[4]+G[5],span:2})],{h:340}),
    wRow([L('IC Radio Channel',C.red,{w:G[0],color:'FFFFFF'}),V(S.icChannel,{w:G[1]+G[2],span:2}),L('TMIC / FPOS Channel',C.green,{w:G[3],color:'FFFFFF',sz:17}),V(S.tmicChannel,{w:G[4]+G[5],span:2})],{h:340}),
    wRow([L('Nearest Internal Muster',C.red,{w:G[0],color:'FFFFFF'}),V(S.muster,{w:G[1]+G[2],span:2}),L('First Aider',C.green,{w:G[3],color:'FFFFFF'}),V(b.firstAider,{w:G[4]+G[5],span:2})],{h:340}),
    wRow([L('Fire Assembly Point (FAP)',C.amber,{w:G[0]}),V(S.fap,{w:G[1]+G[2],span:2,jc:'center'}),L('RVP Point',C.amber,{w:G[3]}),V(S.rvp,{w:G[4]+G[5],span:2,jc:'center'})],{h:520}),
    head('Feedback from any issues raised at the previous DAB'),body(t.prev,1000),
    band('Previous Workday'),
    head('What do the team believe worked well? Feedback from the team.'),body(t.well,1000),
    head('What do the team believe didn’t work well and how can we make it better? Feedback from the team.'),body(t.notWell,1000),
    band('Today'),
    head('Who is doing what and where are they doing it? Discuss any big risks which are new.'),body(t.today,1700),
    head('Will any other teams be working in our areas or working beside us? How will we manage this?'),body(t.other,1100),
    head('What is happening on site that the team need to know? E.g. changes to the roads, shift pattern changes.'),body(t.site,1100),
  ];
  return wP([wRun('Daily Activity Briefing',{b:true,sz:36}),wRun(' ('+T+')',{b:true,sz:30})],{jc:'center',after:160})+wTable(G,rows);
}
const dabPageCount={};
const dabSignPages={};
function dabPage2(T,people){
  const G=[3000,1500,3166,2800],W=G.reduce((a,b)=>a+b,0);
  const top=wTable([W/2,W/2],[wRow([wCell(wP([wRun('ENKA ',{b:true,sz:30,color:'1F4E9A'}),wRun('UK',{b:true,sz:30,color:'1F4E9A'})]),{w:W/2}),
    wCell(wP(wRun('Daily Activity Briefing',{b:true,sz:30}),{jc:'right'})+wP(wRun(T,{b:true,sz:22,color:'595959'}),{jc:'right'}),{w:W/2})])],{noBorder:true});
  const ps=people||signers(T);
  const hd=['Name (print)','SAP No. (Badge)',ps.some(p=>p.group)?'Duty':'Trade','Signature'];const n=Math.max(ps.length+4,22);
  const rows=[wRow(hd.map((h,i)=>wCell(wText(h,{b:true,sz:20,color:'FFFFFF',jc:'center'}),{w:G[i],fill:C.sign})),{h:420,header:true})];
  // every row as tall as the tallest one (a long trade name wraps), so each person gets the same signature box
  const lines=(t,w)=>Math.max(1,Math.ceil(String(t||'').length*112/(w-140)));
  const maxL=Math.max(1,...ps.map(p=>Math.max(lines(p.name,G[0]),lines(p.sap,G[1]),lines(p.trade,G[2]))));
  const h=Math.max(520,maxL*250+160);
  {const first=13300-900-420,next=13300-420;const tot=n*h;dabSignPages[T]=tot<=first?1:1+Math.ceil((tot-first)/next);dabPageCount[T]=1+dabSignPages[T]}
  for(let i=0;i<n;i++){const p=ps[i]||{};rows.push(wRow([wCell(wText(p.name||'',{sz:21}),{w:G[0]}),wCell(wText(p.sap||'',{sz:21}),{w:G[1]}),wCell(wText(p.trade||'',{sz:21}),{w:G[2]}),wCell('',{w:G[3]})],{h,rule:'exact'}))}
  return top+wP('',{after:120})+wTable(G,rows);
}
async function buildDabDocx(trades,opt={}){
  const NSW='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  // every trade is its own section: page numbers restart, and the header names the trade on its later pages
  const TABS='<w:tabs><w:tab w:val="center" w:pos="5233"/><w:tab w:val="right" w:pos="10466"/></w:tabs>';
  const tabP=(runs,after)=>`<w:p><w:pPr>${TABS}<w:spacing w:before="0" w:after="${after||0}"/></w:pPr>${runs.join('')}</w:p>`;
  const TAB='<w:r><w:tab/></w:r>';
  const fld=(code,o)=>{const rp=`<w:rPr><w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/><w:color w:val="${o.color}"/></w:rPr>`;
    return `<w:r>${rp}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rp}<w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r>${rp}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rp}<w:t>${o.val||1}</w:t></w:r><w:r>${rp}<w:fldChar w:fldCharType="end"/></w:r>`};
  const NPM=wRun('NOT PROTECTIVELY MARKED',{b:true,sz:24,color:'7F7F7F'});
  const part=(tag,inner)=>`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} ${NSW}>${inner}</w:${tag}>`;
  const grey={sz:18,color:'595959'};
  const footer=(T)=>part('ftr',wP(wRun('This document was generated automatically. The Black Hat is responsible for it: check that it is correct before the briefing.',{i:true,sz:14,color:'7F7F7F'}),{jc:'center',after:60})
    +tabP([TAB,NPM,TAB,fld('PAGE',grey),wRun('/',grey),fld(trades.length===1?'NUMPAGES':'SECTIONPAGES',Object.assign({val:(opt.signOnly?dabSignPages[T]:dabPageCount[T])||2},grey))]));
  const headFirst=part('hdr',tabP([TAB,NPM]));
  const headTrade=T=>part('hdr',tabP([TAB,NPM,TAB,wRun(T,{b:true,sz:18,color:'595959'})]));
  const sect=(i,last)=>{const x=`<w:sectPr><w:headerReference w:type="first" r:id="rIdH0"/><w:headerReference w:type="default" r:id="rIdH${i+1}"/><w:footerReference w:type="default" r:id="rIdF${i+1}"/><w:footerReference w:type="first" r:id="rIdF${i+1}"/>
    <w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="900" w:right="720" w:bottom="800" w:left="720" w:header="360" w:footer="360" w:gutter="0"/><w:pgNumType w:start="1"/><w:titlePg/></w:sectPr>`;
    return last?x:`<w:p><w:pPr>${x}</w:pPr></w:p>`};
  const body=trades.map((T,i)=>(opt.signOnly?dabPage2(T,opt.people&&opt.people[T]):dabPage1(T)+PAGE_BREAK+dabPage2(T))+sect(i,i===trades.length-1)).join('');
  const document=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NSW}><w:body>${body}</w:body></w:document>`;
  const styles=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NSW}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
  const z=new JSZip();
  z.file('[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>${[0,...trades.map((_,i)=>i+1)].map(i=>`<Override PartName="/word/header${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`).join('')}${trades.map((_,i)=>`<Override PartName="/word/footer${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`).join('')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
  z.file('_rels/.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
  z.file('word/_rels/document.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${[0,...trades.map((_,i)=>i+1)].map(i=>`<Relationship Id="rIdH${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header${i}.xml"/>`).join('')}${trades.map((_,i)=>`<Relationship Id="rIdF${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer${i+1}.xml"/>`).join('')}</Relationships>`);
  z.file('docProps/core.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Daily Activity Briefing</dc:title><dc:creator>${xe(myName())}</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().replace(/\.\d+Z$/,'Z')}</dcterms:created></cp:coreProperties>`);
  z.file('word/document.xml',document);z.file('word/styles.xml',styles);z.file('word/header0.xml',headFirst);trades.forEach((T,i)=>z.file('word/header'+(i+1)+'.xml',headTrade(T)));trades.forEach((T,i)=>z.file('word/footer'+(i+1)+'.xml',footer(T)));
  return z.generateAsync({type:'uint8array',compression:'DEFLATE'});
}
window.__buildDab=t=>buildDabDocx(t);window.__briefTrades=()=>Object.keys((brief||{}).trades||{});
/* ---------- DABS from a screenshot: read the table on the phone, check it, turn it into the DABS Excel ---------- */
const OCR_JS='https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
let ocrWorker=null;
function loadScript(src){return new Promise((res,rej)=>{if(window.Tesseract){res();return}const s=document.createElement('script');s.src=src;s.onload=res;s.onerror=()=>rej(new Error('Could not download the text reader. It needs signal the first time it is used.'));document.head.appendChild(s)})}
async function getOcr(progress){
  if(window.__ocrOverride)return window.__ocrOverride;
  await loadScript(OCR_JS);
  if(!ocrWorker){ocrWorker=await Tesseract.createWorker('eng',1,{logger:m=>{if(progress&&m&&m.status)progress(m.status,m.progress)}});
    await ocrWorker.setParameters({tessedit_pageseg_mode:'6',preserve_interword_spaces:'1'})}
  return ocrWorker;
}

/* image → grey canvas at a size the reader likes, with the table lines found and painted out */
async function prepareImage(file){
  const bmp=await createImageBitmap(file);
  let scale=1;if(bmp.width<1600)scale=Math.min(3,1800/bmp.width);if(bmp.width*scale>3200)scale=3200/bmp.width;
  const W=Math.round(bmp.width*scale),H=Math.round(bmp.height*scale);
  const cv=document.createElement('canvas');cv.width=W;cv.height=H;const cx=cv.getContext('2d',{willReadFrequently:true});
  cx.fillStyle='#fff';cx.fillRect(0,0,W,H);cx.imageSmoothingQuality='high';cx.drawImage(bmp,0,0,W,H);
  const orig=document.createElement('canvas');orig.width=W;orig.height=H;orig.getContext('2d').drawImage(cv,0,0);
  const img=cx.getImageData(0,0,W,H),px=img.data;const dark=new Uint8Array(W*H);   // lines can be light grey, so a softer threshold for finding them
  for(let i=0,j=0;i<px.length;i+=4,j++){const l=0.299*px[i]+0.587*px[i+1]+0.114*px[i+2];dark[j]=l<200?1:0}
  // horizontal lines: long dark runs
  const hRows=new Map();
  for(let y=0;y<H;y++){let x=0;const o=y*W;while(x<W){if(dark[o+x]){const s=x;while(x<W&&dark[o+x])x++;if(x-s>W*0.06){const r=hRows.get(y)||[];r.push([s,x]);hRows.set(y,r)}}else x++}}
  const hLines=groupLines([...hRows.keys()].sort((a,b)=>a-b),y=>hRows.get(y),'y');
  const gaps=[];for(let i=1;i<hLines.length;i++){const g=hLines[i].y-hLines[i-1].y;if(g>8)gaps.push(g)}
  gaps.sort((a,b)=>a-b);const rowH=Math.max(14,Math.min(90,gaps[Math.floor(gaps.length/2)]||30));
  const vCols=new Map();const minV=Math.round(rowH*1.5);
  for(let x=0;x<W;x++){let y=0;while(y<H){if(dark[y*W+x]){const s=y;while(y<H&&dark[y*W+x])y++;if(y-s>=minV){const r=vCols.get(x)||[];r.push([s,y]);vCols.set(x,r)}}else y++}}
  const vLines=groupLines([...vCols.keys()].sort((a,b)=>a-b),x=>vCols.get(x),'x');
  // paint the lines white so they do not touch the letters
  const clean=new Uint8ClampedArray(px);
  const white=(x,y)=>{const k=(y*W+x)*4;clean[k]=clean[k+1]=clean[k+2]=255};
  for(const [y,runs] of hRows)for(const [a,b] of runs)for(let x=a;x<b;x++){white(x,y)}
  for(const [x,runs] of vCols)for(const [a,b] of runs)for(let y=a;y<b;y++){white(x,y)}
  const cleanDark=new Uint8Array(W*H);for(let i=0,j=0;i<clean.length;i+=4,j++){const l=0.299*clean[i]+0.587*clean[i+1]+0.114*clean[i+2];cleanDark[j]=l<150?1:0}
  cx.putImageData(new ImageData(clean,W,H),0,0);
  return {canvas:cv,orig,W,H,hLines,vLines,rowH,cleanDark,px};
}
function groupLines(keys,runsOf,axis){
  const out=[];let cur=null;
  for(const k of keys){const runs=runsOf(k);const a=Math.min(...runs.map(r=>r[0])),b=Math.max(...runs.map(r=>r[1]));
    if(cur&&k-cur.last<=2){cur.last=k;cur.sum+=k;cur.n++;cur.a=Math.min(cur.a,a);cur.b=Math.max(cur.b,b);cur.runs.push(...runs)}
    else{cur={first:k,last:k,sum:k,n:1,a,b,runs:[...runs]};out.push(cur)}}
  return out.map(c=>axis==='y'?{y:c.sum/c.n,x0:c.a,x1:c.b}:{x:c.sum/c.n,y0:c.a,y1:c.b,runs:c.runs});
}

/* HPC tag numbers have a fixed shape, so typical reading mistakes can be put right */
const TO_DIGIT={O:'0',o:'0',D:'0',Q:'0',L:'1',l:'1',I:'1',i:'1','|':'1',J:'1',Z:'2',z:'2',S:'5',s:'5',B:'8',A:'4',G:'6',T:'7',q:'9',g:'9'};
const TO_LETTER={'0':'O','1':'I','2':'Z','5':'S','8':'B','4':'A','6':'G','7':'T'};
const fixD=s=>[...s].map(c=>/\d/.test(c)?c:(TO_DIGIT[c]||c)).join('');
const fixL=s=>[...s].map(c=>/[A-Z]/.test(c)?c:(TO_LETTER[c]||c.toUpperCase())).join('');
function fixTagPart(raw){
  let s=String(raw||'').replace(/[‘’'`"“”.,:;|]/g,'').replace(/[—–~=_]+/g,'-').replace(/\s+/g,'').replace(/^-+|-+$/g,'');
  if(/^[A-Za-z]{3}.{4}T[YV]/i.test(s))s='1'+s;   // leading 1 not read
  const m=/^(.)(.{3})(.{4})T[YV](-{1,3})(.{2})(.{2,3})$/i.exec(s);
  if(!m)return {text:raw.trim(),ok:false};
  const sys=fixL(m[2].toUpperCase()),num=fixD(m[3]),suf=fixL(m[5].toUpperCase()),n=fixD(m[6]);
  const spool=suf==='PS';
  return {text:'1'+sys+num+'TY'+(spool?'--':'-')+suf+n,ok:/^[A-Z]{3}$/.test(sys)&&/^\d{4}$/.test(num)&&/^[A-Z]{2}$/.test(suf)&&/^\d{2,3}$/.test(n)};
}
function fixTag(raw){
  const t=String(raw||'').replace(/^[‘’'`"“”\s—–_\-]+|[‘’'`"“”\s—–_\-.,:]+$/g,'').trim();if(!t)return {text:'',ok:true};
  if(!/TY/i.test(t))return {text:t,ok:true};
  const parts=t.split(/\s*&\s*/);let ok=true;const out=[];
  for(const p of parts){if(/^[PpRr][Ss5][0-9OoSsIl]{2,3}$/.test(p.replace(/\s/g,''))){out.push('PS'+fixD(p.replace(/\s/g,'').slice(2)));continue}
    const f=fixTagPart(p);ok=ok&&f.ok;out.push(f.text)}
  return {text:out.join(' & '),ok};
}
function fixLevel(raw){
  const s=String(raw||'').replace(/[Oo]/g,'0').replace(/[—–~]/g,'-').replace(/,/g,'.').replace(/[^0-9+.\-]/g,'');
  const n=parseFloat(s);if(isNaN(n))return '';return (n>0?'+':'')+n.toFixed(2);
}
const KNOWN_TRADES=['Plating','Piping','Lifting','Scaffolding','QC','Welding','Electrical','Insulation'];
function closestTrade(t){
  const c=String(t||'').replace(/[^A-Za-z]/g,'');if(!c)return '';
  let best='',bd=99;for(const k of KNOWN_TRADES){const d=lev(c.toLowerCase(),k.toLowerCase());if(d<bd){bd=d;best=k}}
  return bd<=Math.max(best.length<=2?2:1,Math.floor(best.length/3))?best:(c[0].toUpperCase()+c.slice(1).toLowerCase());
}
function lev(a,b){const d=Array.from({length:a.length+1},(_,i)=>[i]);for(let j=1;j<=b.length;j++)d[0][j]=j;
  for(let i=1;i<=a.length;i++)for(let j=1;j<=b.length;j++)d[i][j]=Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+(a[i-1]===b[j-1]?0:1));return d[a.length][b.length]}

/* words + grid → sections of rows. Each DABS table is found from its "Activity Description" header,
   so Excel's own gridlines, row numbers and column letters around it do not matter. */
function buildSections(prep,words){
  const {hLines,vLines,rowH,cleanDark,W,px}=prep;
  // the fill colour of a cell, ignoring its text: green = done or ongoing, red = not done
  const fillOf=(x1,x2,y1,y2)=>{let r=0,g=0,b=0,n=0;if(!px)return '';for(let y=y1;y<y2;y+=2)for(let x=x1;x<x2;x+=2){const k=(y*W+x)*4;const l=0.299*px[k]+0.587*px[k+1]+0.114*px[k+2];if(l<150)continue;r+=px[k];g+=px[k+1];b+=px[k+2];n++}
    if(!n)return '';r/=n;g/=n;b/=n;if(g>r+18&&g>b+8)return 'green';if(r>g+25&&r>b+15)return 'red';return ''};
  const txt=ws=>{const ls=[];for(const w of ws.slice().sort((a,b)=>(a.y0+a.y1)-(b.y0+b.y1))){const y=(w.y0+w.y1)/2,h=Math.max(6,w.y1-w.y0);
      const l=ls.find(l=>Math.abs(l.y-y)<h*0.6);if(l)l.ws.push(w);else ls.push({y,ws:[w]})}
    return ls.sort((a,b)=>a.y-b.y).map(l=>l.ws.sort((a,b)=>a.x0-b.x0).map(w=>w.text).join(' ')).join(' ').replace(/\s+/g,' ').replace(/^[‘’'`"“”.,~_\s]+|[‘’'`"“”_~\s]+$/g,'').trim()};
  const conf=ws=>ws.length?Math.min(...ws.map(w=>w.conf)):100;
  const cy=w=>(w.y0+w.y1)/2,cxm=w=>(w.x0+w.x1)/2;
  const heads=words.filter(w=>/^activ/i.test(w.text)).sort((a,b)=>cy(a)-cy(b)).filter((w,i,a)=>i===0||cy(w)-cy(a[i-1])>rowH);
  const out=[];
  heads.forEach((hw,hi)=>{
    const hy=cy(hw);
    // column lines that pass through the header row
    let colsX=[];for(const v of vLines)if((v.runs||[[v.y0,v.y1]]).some(([a,b])=>a<hy-2&&b>hy+2))colsX.push(v.x);
    colsX=colsX.sort((a,b)=>a-b).filter((x,i,a)=>i===0||x-a[i-1]>6);
    if(colsX.length<6)return;
    const colOf=x=>{for(let i=0;i<colsX.length-1;i++)if(x>=colsX[i]-2&&x<colsX[i+1]-1)return i;return -1};
    const actAbs=colOf(cxm(hw));if(actAbs<0)return;
    // header row top and bottom
    const span=(l,xa,xb)=>Math.min(l.x1,xb)-Math.max(l.x0,xa)>(xb-xa)*0.6;
    const hdrWords=words.filter(w=>Math.abs(cy(w)-hy)<rowH*0.8);
    const lvlW=hdrWords.find(w=>/^lev/i.test(w.text)&&cxm(w)<hw.x0),remW=hdrWords.find(w=>/remark|block/i.test(w.text)&&cxm(w)>hw.x1);
    let c0=lvlW?colOf(cxm(lvlW)):actAbs-4,c1=remW?colOf(cxm(remW)):Math.min(colsX.length-2,actAbs+5);
    if(c0<0)c0=Math.max(0,actAbs-4);if(c1<0)c1=colsX.length-2;
    const xs=colsX.slice(c0,c1+2);const ncol=xs.length-1;const xa=xs[0],xb=xs[ncol];
    const hl=hLines.filter(l=>span(l,xa,xb)).sort((a,b)=>a.y-b.y);
    let top=[...hl].reverse().find(l=>l.y<hy-3&&hy-l.y<rowH*1.6);
    if(!top){const st=[];for(const v of vLines)for(const [a,b] of v.runs||[])if(a<hy&&b>hy&&v.x>=xa-3&&v.x<=xb+3)st.push(a);st.sort((a,b)=>a-b);top={y:st.length?st[Math.floor(st.length/2)]:hy-rowH/2}}
    const nextHead=heads[hi+1]?cy(heads[hi+1])-rowH*2.5:Infinity;
    const lines=[top.y,...hl.filter(l=>l.y>hy+2&&l.y<nextHead).map(l=>l.y)];
    const bands=[];for(let i=1;i<lines.length;i++){if(lines[i]-lines[i-1]>rowH*5.5)break;if(lines[i]-lines[i-1]>4)bands.push([lines[i-1],lines[i]])}
    if(bands.length<2)return;
    const ccol=w=>{for(let i=0;i<ncol;i++)if(w.x0+2>=xs[i]-3&&w.x0<xs[i+1]-2)return i;const c=cxm(w);for(let i=0;i<ncol;i++)if(c>xs[i]&&c<xs[i+1])return i;return -1};
    const grid=bands.map(()=>Array.from({length:ncol},()=>[]));
    // a word that runs across a column line belongs to two cells: split it by width
    const split=[];
    for(const w of words){let parts=[w];
      for(const bx of xs.slice(1,-1)){const nx=[];for(const p of parts){
        if(p.x0<bx-4&&p.x1>bx+4&&p.text.length>1){const k=Math.round(p.text.length*(bx-p.x0)/(p.x1-p.x0));
          const a=p.text.slice(0,k).trim(),b=p.text.slice(k).trim();
          if(a)nx.push(Object.assign({},p,{text:a,x1:bx-1}));if(b)nx.push(Object.assign({},p,{text:b,x0:bx+1}))}else nx.push(p)}parts=nx}
      split.push(...parts)}
    for(const w of split){if(w.x1<xa-4||w.x0>xb+4)continue;const y=cy(w);const r=bands.findIndex(([a,b])=>y>a&&y<b);if(r<0)continue;const c=ccol(w);if(c>=0)grid[r][c].push(w)}
    const head=grid[0].map(txt);
    const actC=actAbs-c0,remC=ncol-1,tagC=actC-1,bhC=Math.max(0,actC-2),levelC=0;
    const tradeCols=[];for(let c=actC+1;c<remC;c++)tradeCols.push({c,name:closestTrade(head[c])||'Trade '+(c-actC)});
    const tw=words.filter(w=>cy(w)<top.y-1&&cy(w)>top.y-rowH*3.5&&w.x0>=xa-10&&w.x1<=xb+10).sort((a,b)=>cy(a)-cy(b));
    const tl=[];for(const w of tw){const l=tl.find(l=>Math.abs(l.y-cy(w))<rowH*0.5);if(l)l.ws.push(w);else tl.push({y:cy(w),ws:[w]})}
    const pick=tl.find(l=>/dabs/i.test(txt(l.ws)))||tl.sort((a,b)=>b.y-a.y)[0];
    const titleWords=pick?pick.ws.filter(w=>/[A-Za-z0-9]{2,}|&/.test(w.text)):[];
    const rows=[];let empty=0;
    for(let r=1;r<bands.length;r++){
      const g=grid[r];const [ya,yb]=bands[r];
      if(/^activ/i.test(txt(g[actC]||[])))break;
      let tagRaw=txt(g[tagC]||[]),actRaw=txt(g[actC]||[]);
      // words with no digits after a tag number belong to the activity next door
      {const tk=tagRaw.split(' ');let k=tk.length;while(k>1&&/TY/i.test(tagRaw)&&!/\d/.test(tk[k-1])&&tk[k-1]!=='&')k--;
        if(k<tk.length){actRaw=(tk.slice(k).join(' ')+' '+actRaw).trim();tagRaw=tk.slice(0,k).join(' ')}}
      const act=fixAct(actRaw);
      if(!tagRaw&&!act){if(++empty>=2)break;continue}empty=0;
      const tg=fixTag(tagRaw);
      const marks={};
      for(const t of tradeCols){const x1=Math.round(xs[t.c])+4,x2=Math.round(xs[t.c+1])-4,y1=Math.round(ya)+4,y2=Math.round(yb)-4;let n=0,tot=0;
        for(let y=y1;y<y2;y++)for(let x=x1;x<x2;x++){tot++;n+=cleanDark[y*W+x]}
        const ct=txt(g[t.c]||[]).toUpperCase();
        const word=/NOT/.test(ct)?'NOT DONE':/ONGO|GOING/.test(ct)?'ONGOING':/DON|ONE$/.test(ct)?'DONE':'';
        const fill=fillOf(x1,x2,y1,y2);
        if(word)marks[t.name]=word;
        else if(fill==='red')marks[t.name]='NOT DONE?';
        else if(fill==='green')marks[t.name]='DONE?';    // coloured but the word was not readable
        else if(n>Math.max(6,tot*0.006))marks[t.name]='X'}
      let lvl=fixLevel(txt(g[levelC]||[]))||'';
      // DABS writes positive levels with a + ("+16.00"); an unsigned non-zero number is a minus the reader missed
      {const raw=txt(g[levelC]||[]);if(lvl&&parseFloat(lvl)!==0&&!/[+\-—–~]/.test(raw))lvl='-'+lvl.replace(/^\+/,'')}
      rows.push({pieces:[[xs[levelC],xs[levelC+1]],[xs[tagC],xs[tagC+1]],[xs[actC],xs[remC]]],ry:[ya,yb],level:lvl,tag:tg.text,tagOk:tg.ok,tagConf:conf(g[tagC]||[]),act,actConf:conf(g[actC]||[]),bh:txt(g[bhC]||[]),remark:txt(g[remC]||[]),marks});
    }
    out.push({title:txt(titleWords),trades:tradeCols.map(t=>t.name),tagLabel:/mater/i.test(head[tagC]||'')?'Materials':'Tag No',bh:rows.map(r=>r.bh).filter(Boolean).join(' ').trim(),rows});
  });
  return out.filter(s=>s.rows.length);
}
function fixAct(a){return String(a||'').replace(/!/g,'').replace(/^[‘’'`"“”.,\s]+/,'').replace(/^P[A1Il|!]\s*:/,'P1:').replace(/^([1-9])\s*:/,'P$1:').replace(/\s+/g,' ').trim()}
/* a minus sign is often too small for the reader: look for a short dash just left of the number */
function hasMinus(prep,ws,cellX0){
  if(!ws.length)return false;const w=ws.slice().sort((a,b)=>a.x0-b.x0)[0];const h=w.y1-w.y0;const {cleanDark,W}=prep;
  const xa=Math.max(Math.round(cellX0)+2,Math.round(w.x0-h*1.4)),xb=Math.round(w.x0)-1,ya=Math.round(w.y0+h*0.3),yb=Math.round(w.y1-h*0.2);
  for(let y=ya;y<=yb;y++){let run=0,best=0;for(let x=xa;x<=xb;x++){if(cleanDark[y*W+x]){run++;best=Math.max(best,run)}else run=0}
    if(best>=Math.max(3,h*0.3)){let above=0;for(let x=xa;x<=xb;x++)if(cleanDark[(y-Math.round(h*0.3))*W+x])above++;if(!above)return true}}
  return false;
}
async function readScreenshot(file,progress){
  progress('Preparing image…');
  const prep=await prepareImage(file);
  const worker=await getOcr((s,p)=>progress(s==='recognizing text'?'Reading text… '+Math.round((p||0)*100)+'%':'Loading the text reader…'));
  progress('Reading text…');
  const res=await worker.recognize(prep.canvas);
  const words=((res&&res.data&&res.data.words)||[]).filter(w=>w.text&&w.text.trim()).map(w=>({text:w.text.trim(),conf:w.confidence,x0:w.bbox.x0,y0:w.bbox.y0,x1:w.bbox.x1,y1:w.bbox.y1}));
  window.__photoDebug={hLines:prep.hLines,vLines:prep.vLines,rowH:prep.rowH,W:prep.W,H:prep.H,words};
  const secs=buildSections(prep,words);
  // a picture of each row (level, tag, then activity and trades) to compare against while checking
  for(const s of secs)for(const r of s.rows){try{const y=Math.round(r.ry[0])-1,h=Math.round(r.ry[1]-r.ry[0])+3;
    const ps=r.pieces.map(([a,b])=>[Math.round(a),Math.round(b-a)]);const gap=8;
    const c=document.createElement('canvas');c.width=ps.reduce((n,p)=>n+p[1]+gap,0);c.height=h;const x2=c.getContext('2d');x2.fillStyle='#fff';x2.fillRect(0,0,c.width,h);
    let x=0;for(const [a,w] of ps){x2.drawImage(prep.orig,a,y,w,h,x,0,w,h);x+=w+gap}
    r.crop=c.toDataURL('image/jpeg',0.85)}catch(e){}delete r.pieces;delete r.ry}
  return secs;
}

/* review screen */
let photoSecs=[],photoUrls=[];
async function openPhotoImport(files){
  photoUrls.forEach(u=>URL.revokeObjectURL(u));photoUrls=files.map(f=>URL.createObjectURL(f));photoSecs=[];
  openView('photo',`<h3>DABS from screenshot</h3><p id="phMsg">Preparing…</p><div class="phbar"><span id="phBar"></span></div>
    <button class="ghost" type="button" id="phCancel">Cancel</button>`);
  $('#phCancel').onclick=closeSheet;
  const msg=t=>{const m=$('#phMsg');if(m)m.textContent=t};const bar=p=>{const b=$('#phBar');if(b)b.style.width=Math.round(p*100)+'%'};
  try{
    for(let i=0;i<files.length;i++){
      const secs=await readScreenshot(files[i],(t)=>{msg((files.length>1?`Screenshot ${i+1} of ${files.length}: `:'')+t);const m=/(\d+)%/.exec(t);if(m)bar((i+(+m[1])/100)/files.length)});
      photoSecs.push(...secs);
    }
    if(!photoSecs.length)throw new Error('No DABS table was found. Use a screenshot where the table lines and the "Activity Description" header are visible.');
    renderPhotoReview();
  }catch(e){if(sheetView!=='photo')return;
    openView('photo',`<h3>Could not read the screenshot</h3><p class="err">${esc(e.message||'Unknown error')}</p><button class="btn" type="button" id="cOk">OK</button>`);$('#cOk').onclick=closeSheet}
}
function photoKeyDate(){const t=photoSecs.map(s=>s.title).join(' ');return dateKeyFrom(t,Date.now())}
function renderPhotoReview(){
  const key=photoKeyDate();
  const allTr=s=>s.trades;
  const nWarn=photoSecs.reduce((n,s)=>n+s.rows.filter(r=>!r.tagOk||r.tagConf<55||r.actConf<50).length,0);
  openView('photo',`<h3>Check the DABS</h3>
    <p>Compare with the screenshot and fix anything that was read wrong. Rows marked <span class="phwarn-chip">check</span> were hard to read. ${nWarn?`<strong>${nWarn}</strong> to check.`:''}</p>
    <details class="phall"><summary>Show the whole screenshot</summary><div class="phimgs">${photoUrls.map(u=>`<img src="${u}" alt="Screenshot of the DABS">`).join('')}</div></details>
    <label for="ph_date">Night (date of the DABS)${key?'':' <span class="phwarn-chip">check</span>'}<input id="ph_date" type="date" value="${key||new Date().toISOString().slice(0,10)}"></label>
    ${photoSecs.map((s,si)=>`<section class="phsec" data-si="${si}">
      <label for="ph_t${si}">Section title<input id="ph_t${si}" data-ph="title" data-si="${si}" value="${esc(s.title)}"></label>
      <label for="ph_bh${si}">Black hat<input id="ph_bh${si}" data-ph="bh" data-si="${si}" value="${esc(s.bh)}"></label>
      <p class="nc">Trades: ${esc(allTr(s).join(', '))} · ${s.rows.length} rows</p>
      ${s.rows.map((r,ri)=>`<div class="phrow${(!r.tagOk||r.tagConf<55||r.actConf<50)?' warn':''}" data-si="${si}" data-ri="${ri}">
        ${r.crop?`<div class="phcrop"><img src="${r.crop}" alt="Row ${ri+1} in the screenshot"></div>`:''}
        <div class="phg"><label>Level<input data-ph="level" data-si="${si}" data-ri="${ri}" value="${esc(r.level)}" inputmode="decimal"></label>
          <label class="wide">${esc(s.tagLabel)}<input data-ph="tag" data-si="${si}" data-ri="${ri}" value="${esc(r.tag)}" class="${r.tagOk&&r.tagConf>=55?'':'chk'}"></label></div>
        <label>Activity description<input data-ph="act" data-si="${si}" data-ri="${ri}" value="${esc(r.act)}" class="${r.actConf>=50?'':'chk'}"></label>
        <div class="bchips">${s.trades.map(t=>`<button type="button" class="bchip pick" data-phm="${esc(t)}" data-si="${si}" data-ri="${ri}" aria-pressed="${!!r.marks[t]}">${esc(t)}</button>`).join('')}</div>
        <label>Remark<input data-ph="remark" data-si="${si}" data-ri="${ri}" value="${esc(r.remark)}"></label>
        <button class="link danger" type="button" data-phdel="1" data-si="${si}" data-ri="${ri}">Delete row</button>
      </div>`).join('')}
      <button class="addact" type="button" data-phadd="${si}">+ Add row</button>
    </section>`).join('')}
    <p class="err" id="phErr" hidden></p>
    <div class="grid2"><button class="btn alt" type="button" id="phNo">Cancel</button><button class="btn" type="button" id="phYes">Load this DABS</button></div>`);
  const P_=$('#panel');
  P_.oninput=e=>{const t=e.target;const k=t.dataset.ph;if(!k)return;const s=photoSecs[+t.dataset.si];
    if(k==='title'||k==='bh'){s[k]=t.value;return}const r=s.rows[+t.dataset.ri];r[k]=t.value;if(k==='tag'){r.tagOk=true;r.tagConf=100;t.classList.remove('chk')}if(k==='act'){r.actConf=100;t.classList.remove('chk')}};
  P_.onclick=e=>{const b=e.target.closest('[data-phm],[data-phdel],[data-phadd]');if(!b)return;
    if(b.dataset.phadd!=null){photoSecs[+b.dataset.phadd].rows.push({level:'',tag:'',tagOk:true,tagConf:100,act:'',actConf:100,remark:'',marks:{}});renderPhotoReview();return}
    const s=photoSecs[+b.dataset.si],ri=+b.dataset.ri;
    if(b.dataset.phdel){s.rows.splice(ri,1);renderPhotoReview();return}
    const t=b.dataset.phm,r=s.rows[ri];if(r.marks[t])delete r.marks[t];else r.marks[t]='X';b.setAttribute('aria-pressed',String(!!r.marks[t]))};
  $('#phNo').onclick=closeSheet;
  $('#phYes').onclick=async()=>{
    const err=$('#phErr');const d=$('#ph_date').value;
    if(!d){err.textContent='Pick the date of this DABS.';err.hidden=false;return}
    const rows=photoSecs.reduce((n,s)=>n+s.rows.filter(r=>r.tag||r.act).length,0);
    if(!rows){err.textContent='There are no rows to load.';err.hidden=false;return}
    const [y,m,dd]=d.split('-').map(Number);const dt=new Date(y,m-1,dd);
    const label=dd+(dd%10===1&&dd!==11?'st':dd%10===2&&dd!==12?'nd':dd%10===3&&dd!==13?'rd':'th')+'-'+dt.toLocaleDateString('en-GB',{month:'short'});
    for(const s of photoSecs){if(dateKeyFrom(s.title,dt.getTime())!==d){
      const kind=/spool|piping/i.test(s.title+' '+s.trades.join(' '))?'Spool':'Support';
      s.title=(s.title&&/dabs/i.test(s.title)?s.title.replace(/\d{1,2}(st|nd|rd|th)?[\s\-.]*[A-Za-z]{3}.*$/,'').trim():'DABS '+kind)+' '+label+' Night'}}
    const b=$('#phYes');b.disabled=true;b.textContent='Loading…';
    try{const u8=await buildDabsXlsx(photoSecs);const name='DABS '+label+' Night (from screenshot).xlsx';
      const file=new File([u8],name,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
      closeSheet();toast('Checking '+name+'…');await uploadDabs(file,{key:d})}
    catch(e){b.disabled=false;b.textContent='Load this DABS';err.textContent=e.message||String(e);err.hidden=false}};
}

/* write the checked rows as a DABS workbook in the usual layout, so everything else works the same */
async function buildDabsXlsx(secs){
  const cells=[],merges=[];const put=(r,c,v,s)=>cells.push({r,c,v,s});
  let r=2;
  for(const s of secs){
    const rows=s.rows.filter(x=>x.tag||x.act);
    put(r,2,s.title||'DABS',1);merges.push(`B${r}:E${r+1}`);
    const h=r+2;const trades=s.trades;
    const head=['Level','Shift','Blackhat',s.tagLabel||'Tag No','Activity Description',...trades,'Remark/Blocker'];
    head.forEach((t,i)=>put(h,2+i,t,2));
    rows.forEach((x,i)=>{const rr=h+1+i;
      put(rr,2,x.level,4);put(rr,3,'Night',4);put(rr,4,i===0?(s.bh||''):'',4);put(rr,5,x.tag,3);put(rr,6,x.act,3);
      trades.forEach((t,j)=>put(rr,7+j,x.marks[t]?(x.marks[t]==='X'?'X':x.marks[t]):'',4));put(rr,7+trades.length,x.remark||'',3)});
    if(rows.length>1)merges.push(`D${h+1}:D${h+rows.length}`);
    r=h+rows.length+3;
  }
  const byRow=new Map();for(const c of cells){if(!byRow.has(c.r))byRow.set(c.r,[]);byRow.get(c.r).push(c)}
  const xe2=s=>String(s??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  const sheetRows=[...byRow.keys()].sort((a,b)=>a-b).map(rn=>`<row r="${rn}">${byRow.get(rn).sort((a,b)=>a.c-b.c).map(c=>`<c r="${colName(c.c)}${rn}" s="${c.s}" t="inlineStr"><is><t xml:space="preserve">${xe2(c.v)}</t></is></c>`).join('')}</row>`).join('');
  const maxC=Math.max(...cells.map(c=>c.c));
  const widths={2:9,3:13,4:18,5:30,6:38};
  const cols=[];for(let c=2;c<=maxC;c++)cols.push(`<col min="${c}" max="${c}" width="${c===maxC?60:(widths[c]||13)}" customWidth="1"/>`);
  const sheet=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="B2:${colName(maxC)}${r}"/><cols>${cols.join('')}</cols><sheetData>${sheetRows}</sheetData><mergeCells count="${merges.length}">${merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/></worksheet>`;
  const styles=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="16"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  const z=new JSZip();
  z.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  z.file('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>');
  z.file('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file('xl/worksheets/sheet1.xml',sheet);z.file('xl/styles.xml',styles);
  return z.generateAsync({type:'uint8array',compression:'DEFLATE'});
}
window.__photo={prepareImage,buildSections,fixTag,buildDabsXlsx,secs:()=>photoSecs};
/* ---------- headcount: the nightly Trade / Count table, printed under the report ---------- */
const HC_TRADES=['Staff','Rigger Chargehand','Rigger','Crane Operator','Plater Chargehand','Plater','Scaffolder','Pipe Welder Chargehand','Pipe Welder',
  'Pipe Fitter Chargehand','Pipe Fitter','PWHT Chargehand','PWHT','General Operative','Welding Consumables Controller','Materials Controller','Firewatcher','QC Inspector','Telescopic Handler Operator'];
let hcDraft=null;
function hcTitle(n){const k=(n&&n.dateKey)||'';const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(k);
  return 'W12 Night Shift – Headcount – '+(m?m[3]+'.'+m[2]+'.'+m[1]:(n&&n.label)||'')}
/* rows are saved as {t,c}: Firestore does not take a list inside a list. Older entries were [trade,count]. */
const hcRows=h=>((h&&h.rows)||[]).map(r=>Array.isArray(r)?[r[0],+r[1]||0]:[r.t,+r.c||0]);
function hcKnown(){const s=new Set(HC_TRADES);for(const n of allNights())for(const r of hcRows(n.headcount))s.add(r[0]);return [...s]}
function hcFixTrade(t){
  const c=String(t).replace(/\s+/g,' ').trim();if(!c)return '';
  const low=c.toLowerCase().replace(/[^a-z]/g,'');let best='',bd=99;
  for(const k of hcKnown()){const d=lev(low,k.toLowerCase().replace(/[^a-z]/g,''));if(d<bd){bd=d;best=k}}
  return bd<=Math.max(1,Math.floor(best.length/5))?best:c;
}
/* text in, rows out: works for the box table, a WhatsApp/markdown table, or "Plater 16" lines */
function hcParse(text){
  const rows=[];let total=null,date='';
  for(let ln of String(text).split(/\r?\n/)){
    const dm=/(\d{1,2})[.\/](\d{1,2})[.\/](\d{2,4})/.exec(ln);if(dm&&/head\s*count/i.test(ln)){date=dm[0];continue}
    ln=ln.replace(/[│┃|┌┐└┘├┤┬┴┼─━═*_`]/g,' ').replace(/\s+/g,' ').trim();
    if(!ln||/^trade\b/i.test(ln)||/^:?-+:?$/.test(ln))continue;
    const m=/^(.*?)[\s:–-]*(\d{1,4})$/.exec(ln);if(!m)continue;
    let name=m[1].replace(/\(.*?\)/g,' ').replace(/[^A-Za-z&/ ]/g,' ').replace(/\s+/g,' ').trim();
    const n=+m[2];if(!name)continue;
    if(/^tota?l/i.test(name)){total=n;continue}
    rows.push([hcFixTrade(name),n]);
  }
  return {rows,total,date};
}
async function hcReadImage(file,progress){
  const bmp=await createImageBitmap(file);
  const sc=bmp.width<1400?Math.min(3,1800/bmp.width):1;const W=Math.round(bmp.width*sc),H=Math.round(bmp.height*sc);
  const cv=document.createElement('canvas');cv.width=W;cv.height=H;const cx=cv.getContext('2d',{willReadFrequently:true});
  cx.fillStyle='#fff';cx.fillRect(0,0,W,H);cx.drawImage(bmp,0,0,W,H);
  // white-on-blue header and coloured rows read better as plain dark-on-white
  const img=cx.getImageData(0,0,W,H),p=img.data;
  for(let i=0;i<p.length;i+=4){const l=0.299*p[i]+0.587*p[i+1]+0.114*p[i+2];const sat=Math.max(p[i],p[i+1],p[i+2])-Math.min(p[i],p[i+1],p[i+2]);
    const v=(l<90&&sat>40)?255:(l<150?0:255);p[i]=p[i+1]=p[i+2]=v}
  // paint out the table lines so the reader sees only words
  for(let x=0;x<W;x++){let run=0,best=0;for(let y=0;y<H;y++){if(!p[(y*W+x)*4]){run++;if(run>best)best=run}else run=0}
    if(best>H*0.15)for(let y=0;y<H;y++){const k=(y*W+x)*4;p[k]=p[k+1]=p[k+2]=255}}
  for(let y=0;y<H;y++){let n=0;for(let x=0;x<W;x++)if(!p[(y*W+x)*4])n++;if(n>W*0.4)for(let x=0;x<W;x++){const k=(y*W+x)*4;p[k]=p[k+1]=p[k+2]=255}}
  cx.putImageData(img,0,0);
  const worker=await getOcr((s,pr)=>progress(s==='recognizing text'?'Reading… '+Math.round((pr||0)*100)+'%':'Loading the text reader…'));
  progress('Reading…');
  const res=await worker.recognize(cv);
  const words=((res&&res.data&&res.data.words)||[]).filter(w=>w.text&&w.text.trim()).map(w=>({t:w.text.trim(),y:(w.bbox.y0+w.bbox.y1)/2,x:w.bbox.x0,h:w.bbox.y1-w.bbox.y0}));
  words.sort((a,b)=>a.y-b.y);const lines=[];
  for(const w of words){const l=lines[lines.length-1];if(l&&Math.abs(l.y-w.y)<Math.max(8,w.h*0.6)){l.w.push(w);l.y=(l.y+w.y)/2}else lines.push({y:w.y,w:[w]})}
  const text=lines.map(l=>l.w.sort((a,b)=>a.x-b.x).map(w=>w.t).join(' ')).join('\n');
  // the header row is white on blue and gets painted out above, so a title-ish line is enough
  return hcParse(text.replace(/[|!]/g,' ').replace(/O(?=\d)|(?<=\d)O/g,'0').replace(/(?<=\s)[Il](?=\s*$)/gm,'1'));
}
function openHeadcount(){
  if(!cur){toast('Load a night first');return}
  const h=cur.headcount;
  const hr=hcRows(h);
  const tbl=hr.length?`<table class="hct"><caption>${esc(h.title||hcTitle(cur))}</caption><thead><tr><th>Trade</th><th>Count</th></tr></thead><tbody>
    ${hr.map(r=>`<tr><td>${esc(r[0])}</td><td>${r[1]}</td></tr>`).join('')}</tbody><tfoot><tr><td>TOTAL</td><td>${hr.reduce((a,r)=>a+(+r[1]||0),0)}</td></tr></tfoot></table>
    <p class="nc">Added by ${esc(h.byName||'someone')} · ${esc(fmtDT(h.at))}. It prints under the report when you export Excel.</p>`
    :`<p>No headcount for <strong>${esc(cur.label)}</strong> yet. Upload the headcount picture (or paste the table text) and it prints under the report when you export Excel.</p>`;
  openView('hc',`<h3>Headcount</h3>${tbl}
    ${canWrite?`<div class="grid2"><button class="btn" type="button" id="hcPic">Upload picture</button><button class="btn alt" type="button" id="hcTxt">Paste text</button></div>
    ${h?`<div class="grid2"><button class="btn alt" type="button" id="hcEdit">Edit</button><button class="btn alt danger" type="button" id="hcDel">Remove</button></div>`:''}
    <input type="file" id="hcFile" accept="image/*,.txt,text/plain" hidden>`:''}
    <button class="ghost" type="button" id="hcClose">Close</button>`);
  const on=(id,f)=>{const b=$('#'+id);if(b)b.onclick=f};
  on('hcClose',closeSheet);on('hcPic',()=>$('#hcFile').click());on('hcTxt',hcPaste);
  on('hcEdit',()=>{hcDraft={rows:hcRows(h),total:null,date:''};hcReview()});
  on('hcDel',()=>{openView('hcDel',`<h3>Remove tonight's headcount?</h3><p>It will no longer print under the report.</p>
    <div class="grid2"><button class="btn alt" type="button" id="dNo">Keep</button><button class="btn danger" type="button" id="dYes">Remove</button></div>`);
    $('#dNo').onclick=openHeadcount;$('#dYes').onclick=()=>{hcSave(null)}});
  const fi=$('#hcFile');if(fi)fi.onchange=async e=>{const f=e.target.files[0];e.target.value='';if(!f)return;
    if(/^text\//.test(f.type)||/\.txt$/i.test(f.name)){hcDraft=hcParse(await f.text());hcReview();return}
    openView('hcRead',`<h3>Reading the headcount</h3><p id="hcMsg">Preparing…</p><button class="ghost" type="button" id="hcCancel">Cancel</button>`);
    $('#hcCancel').onclick=openHeadcount;
    try{const d=await hcReadImage(f,t=>{const m=$('#hcMsg');if(m)m.textContent=t});if(sheetView!=='hcRead')return;
      if(!d.rows.length)throw new Error('No Trade / Count rows were found in this picture.');hcDraft=d;hcReview()}
    catch(err){if(sheetView!=='hcRead')return;openView('hcErr',`<h3>Could not read the picture</h3><p class="err">${esc(err.message||'Unknown error')}</p><p>You can paste the table text instead.</p>
      <div class="grid2"><button class="btn alt" type="button" id="eBack">Back</button><button class="btn" type="button" id="ePaste">Paste text</button></div>`);
      $('#eBack').onclick=openHeadcount;$('#ePaste').onclick=hcPaste}};
}
function hcPaste(){
  openView('hcPaste',`<h3>Paste the headcount</h3><p>Paste the table as text (the copied table, or one trade per line like "Plater 16").</p>
    <textarea id="hcText" rows="10" placeholder="Staff 9&#10;Plater Chargehand 6&#10;Plater 16"></textarea>
    <div class="grid2"><button class="btn alt" type="button" id="pBack">Back</button><button class="btn" type="button" id="pGo">Next</button></div>`);
  $('#pBack').onclick=openHeadcount;
  $('#pGo').onclick=()=>{const d=hcParse($('#hcText').value);if(!d.rows.length){toast('No "Trade count" lines found');return}hcDraft=d;hcReview()};
  setTimeout(()=>{const t=$('#hcText');if(t)t.focus()},50);
}
function hcReview(){
  const d=hcDraft;const sum=()=>d.rows.reduce((a,r)=>a+(+r[1]||0),0);
  const want=hcTitle(cur).split('– ').pop();const dn=d.date?d.date.replace(/\//g,'.').replace(/\b(\d)\b/g,'0$1').replace(/\.(\d{2})$/,'.20$1'):'';
  openView('hcRev',`<h3>Check the headcount</h3><p class="nc">${esc(hcTitle(cur))}</p>
    ${dn&&dn!==want?`<p class="err">The picture says <strong>${esc(d.date)}</strong> but this night is <strong>${esc(want)}</strong>. Make sure it is tonight's headcount.</p>`:''}
    <div id="hcRows" class="hcrows">${d.rows.map((r,i)=>`<div class="hcr"><input aria-label="Trade" data-i="${i}" data-k="0" value="${esc(r[0])}" list="hcList"><input aria-label="Count" data-i="${i}" data-k="1" inputmode="numeric" value="${r[1]}"><button type="button" class="ghost" data-del="${i}" aria-label="Delete row">✕</button></div>`).join('')}</div>
    <datalist id="hcList">${hcKnown().map(t=>`<option value="${esc(t)}"></option>`).join('')}</datalist>
    <button class="ghost" type="button" id="hcAdd">+ Add row</button>
    <p id="hcSum"></p>
    <div class="grid2"><button class="btn alt" type="button" id="rBack">Cancel</button><button class="btn" type="button" id="rSave">Save</button></div>`);
  const showSum=()=>{const s=sum();$('#hcSum').innerHTML=`TOTAL <strong>${s}</strong>`+(d.total!=null&&d.total!==s?` <span class="err">· the picture says ${d.total}, check the rows</span>`:'')};showSum();
  $('#hcRows').oninput=e=>{const t=e.target;if(t.dataset.i==null)return;const r=d.rows[+t.dataset.i];if(t.dataset.k==='0')r[0]=t.value;else r[1]=parseInt(t.value,10)||0;showSum()};
  $('#hcRows').onclick=e=>{const b=e.target.closest('[data-del]');if(!b)return;d.rows.splice(+b.dataset.del,1);hcReview()};
  $('#hcAdd').onclick=()=>{d.rows.push(['',0]);hcReview();const ins=$('#hcRows').querySelectorAll('input[data-k="0"]');if(ins.length)ins[ins.length-1].focus()};
  $('#rBack').onclick=openHeadcount;
  $('#rSave').onclick=()=>{const rows=d.rows.map(r=>[String(r[0]).trim(),+r[1]||0]).filter(r=>r[0]);if(!rows.length){toast('Add at least one row');return}
    hcSave({title:hcTitle(cur),rows,at:Date.now(),by:authUser.uid,byName:myName()})};
}
function hcSave(h){
  if(!cur||!canWrite)return;const id=cur.id;
  if(h)h=Object.assign({},h,{rows:hcRows(h).map(([t,c])=>({t:String(t),c:+c||0}))});
  cur.headcount=h;
  db.doc(P('nights')+'/'+id).merge({headcount:h}).then(()=>toast(h?'Headcount saved':'Headcount removed')).catch(e=>toast('Not saved ('+(e.code||'error')+')'));
  openHeadcount();
}
/* ---------- fill tonight's statuses from the DABS the team filled in (Excel or screenshots) ---------- */
let fillPlan=null;
function normStatusWord(v){
  const s=String(v||'').toUpperCase().replace(/[^A-Z]/g,'');
  if(!s)return '';
  if(/^(NOTDONE|NOTSTARTED|ND|NOTCOMPLETE[D]?|INCOMPLETE)$/.test(s)||/^NOT/.test(s))return 'NOT DONE';
  if(/^(ONGOING|ONGO|INPROGRESS|STARTED|PARTIAL|PART|WIP)/.test(s))return 'ONGOING';
  if(/^(DONE|COMPLETE|COMPLETED|FINISHED|YES|OK)$/.test(s)||/^DON/.test(s))return 'DONE';
  if(s==='X')return 'X';
  return '';
}
const fNormTag=t=>String(t||'').toUpperCase().replace(/[^A-Z0-9&]/g,'');
const fNormAct=a=>String(a||'').toLowerCase().replace(/^p\d\s*:\s*/,'').replace(/[^a-z0-9]+/g,' ').trim();
const fNormRem=r=>String(r||'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();

/* the filled sheet, read into one shape: sections of rows with trade marks and a remark */
async function readFilledXlsx(f){
  const u8=new Uint8Array(await f.arrayBuffer());const d=await parseDabs(u8,f.name);
  // statuses as the team wrote them, read from the cells again so "Not Done " or "Completed" also count
  return {title:d.sections.map(s=>s.title).join(' '),secs:d.sections.map(s=>({title:s.title,rows:s.items.map(it=>{
    const marks={};for(const t of s.trades)if(it.pre[t.col])marks[t.name]=it.pre[t.col];else if(it.trades.some(x=>x.col===t.col))marks[t.name]='X';
    for(const t of s.trades){const raw=it.raw&&it.raw[t.col];const v=normStatusWord(raw);if(v&&v!=='X')marks[t.name]=v}
    return {tag:it.tag,act:it.act,level:it.level,marks,remark:it.dayRemark||''}})}))};
}
async function readFilledImages(files,progress){
  const secs=[];
  for(let i=0;i<files.length;i++){const s=await readScreenshot(files[i],t=>progress((files.length>1?`Picture ${i+1}/${files.length}: `:'')+t));
    for(const x of s)secs.push({title:x.title,rows:x.rows.map(r=>({tag:r.tag,act:r.act,level:r.level,marks:r.marks,remark:r.remark,crop:r.crop,unsure:!r.tagOk||r.tagConf<55}))})}
  return {title:secs.map(s=>s.title).join(' '),secs,fromPicture:true};
}
/* match each filled row to a job on tonight's DABS */
const tradeKey=n=>String(n||'').toLowerCase().replace(/[^a-z]/g,'');
function sameTrade(a,b){const x=tradeKey(a),y=tradeKey(b);if(!x||!y)return false;if(normTrade(a)===normTrade(b)||x===y)return true;
  if(x.length>=5&&y.length>=5&&(x.startsWith(y.slice(0,6))||y.startsWith(x.slice(0,6))))return true;return lev(x,y)<=2}
function similar(a,b){a=fNormRem(a);b=fNormRem(b);if(!a||!b)return false;if(a===b||b.includes(a))return true;const L=Math.max(a.length,b.length);return L>8&&lev(a.slice(0,200),b.slice(0,200))/L<0.25}
function matchFilled(filled){
  const items=allItems();const used=new Set();const out=[],missing=[];
  const tradeCol=(it,name)=>{
    const own=allCols(it).find(c=>sameTrade(tradeLabel(it,c),name));if(own!=null)return {col:own,extra:false};
    const sec=doc.sections[it.sec];const t=sec&&sec.trades.find(x=>sameTrade(x.name,name));return t?{col:t.col,extra:true}:null};
  const rows=[];filled.secs.forEach((s,si)=>s.rows.forEach((r,ri)=>rows.push(Object.assign({si,ri,secTitle:s.title},r))));
  // which of tonight's tables a filled table is: by its name (Spool / Support), else by position
  const short=t=>String(t||'').replace(/^dabs\s*/i,'').replace(/\s+\d.*$/,'').trim().toLowerCase();
  const secOf=r=>{const n=short(r.secTitle);let i=doc.sections.findIndex(s=>n&&short(s.title)===n);
    if(i<0)i=doc.sections.findIndex(s=>n&&(short(s.title).startsWith(n.slice(0,4))||n.startsWith(short(s.title).slice(0,4))));
    if(i<0)i=Math.min(r.si,doc.sections.length-1);return Math.max(0,i)};
  // 1) exact tag and activity, 2) the only job with that tag, 3) a tag with a misread letter or two
  for(const r of rows){
    const tg=fNormTag(r.tag),ac=fNormAct(r.act);const cand=items.filter(it=>!used.has(it.id));
    let hit=cand.find(it=>fNormTag(it.tag)===tg&&fNormAct(it.act)===ac),how='exact';
    if(!hit&&tg){const same=cand.filter(it=>fNormTag(it.tag)===tg);if(same.length===1)hit=same[0];
      else if(same.length>1)hit=same.find(it=>fNormAct(it.act).includes(ac)||ac.includes(fNormAct(it.act)))}
    if(!hit&&tg&&filled.fromPicture){let best=null,bd=99;
      for(const it of cand){const d=lev(fNormTag(it.tag),tg);const da=lev(fNormAct(it.act),ac);if(d<=3&&da<=Math.max(3,ac.length/3)&&d+da<bd){bd=d+da;best=it}}
      if(best){hit=best;how='close'}}
    if(hit){used.add(hit.id);r.hit=hit;r.how=how}
  }
  // 4) a row still unknown between two matched rows of the same table is the job between them
  if(filled.fromPicture){
    const order=items.map(it=>it.id);
    rows.forEach((r,i)=>{if(r.hit)return;const prev=rows[i-1],next=rows[i+1];
      const pi=prev&&prev.hit&&prev.si===r.si?order.indexOf(prev.hit.id):-1,ni=next&&next.hit&&next.si===r.si?order.indexOf(next.hit.id):-1;
      let k=-1;if(pi>=0&&(ni<0||ni===pi+2))k=pi+1;else if(ni>0&&pi<0)k=ni-1;
      const it=k>=0&&items[k];if(it&&!used.has(it.id)&&(pi<0||items[pi].sec===it.sec)){used.add(it.id);r.hit=it;r.how='order'}});
  }
  for(const r of rows){
    const hit=r.hit;
    if(!hit){
      if(!String(r.act||'').trim()&&!String(r.tag||'').trim())continue;
      const sec=secOf(r);const S=doc.sections[sec];const trades=[],status={};let guess=false;
      for(const [name,v0] of Object.entries(r.marks||{})){if(!v0)continue;const t=S.trades.find(x=>sameTrade(x.name,name));if(!t)continue;
        if(!trades.some(x=>x.col===t.col))trades.push({col:t.col,name:t.name});if(v0!=='X'){status[t.col]=v0.replace('?','');if(/\?/.test(v0))guess=true}}
      liftingRule(r.act,S.trades,trades);
      missing.push({sec,secName:S.short||S.title,level:r.level||'',tag:r.tag||'',act:r.act||'',trades,status,note:String(r.remark||'').trim(),crop:r.crop,guess,on:true});continue}
    const s0=st[hit.id]||{status:{},note:'',extra:[]};
    const changes=[];let guess=false;
    for(const [name,v0] of Object.entries(r.marks)){if(!v0||v0==='X')continue;const v=v0.replace('?','');if(/\?/.test(v0))guess=true;
      const tc=tradeCol(hit,name);if(!tc)continue;
      const now=s0.status[tc.col]||null;if(now===v)continue;
      changes.push({col:tc.col,extra:tc.extra,name:tradeLabel(hit,tc.col)||name,from:now,to:v,guess:/\?/.test(v0)})}
    let note=null;const rem=String(r.remark||'').trim();
    if(rem&&!similar(rem,hit.dayRemark)&&!similar(rem,s0.note))note=rem;
    if(!changes.length&&!note)continue;
    const other=s0.by&&authUser&&s0.by!==authUser.uid;
    out.push({id:hit.id,tag:hit.tag,act:hit.act,changes,note,oldNote:s0.note||'',byName:other?s0.byName:'',crop:r.crop,
      unsure:r.how!=='exact'&&fNormTag(hit.tag)!==fNormTag(r.tag),guess,conflict:changes.some(c=>c.from&&c.from!==c.to),on:true});
  }
  return {rows:out,missing,total:rows.length};
}
function openFill(){
  if(!cur||!doc){toast('Open the night first');return}
  if(!canWrite){toast('View only: ask the night shift lead for Contributor access');return}
  openView('fill',`<h3>Fill from field sheet</h3>
    <p>Choose the DABS the team filled in: the Excel file, or one or more screenshots of it. Done / Ongoing / Not done and the remarks are matched to tonight's jobs on <strong>${esc(cur.label)}</strong>. You check the changes before anything is saved.</p>
    <button class="btn" type="button" id="flPick">Choose Excel or pictures</button>
    <input type="file" id="flFile" accept=".xlsx,.xlsm,image/*" multiple hidden>
    <button class="ghost" type="button" id="flClose">Close</button>`);
  $('#panel').onchange=null;$('#panel').oninput=null;$('#panel').onclick=null;
  $('#flClose').onclick=closeSheet;$('#flPick').onclick=()=>$('#flFile').click();
  $('#flFile').onchange=async e=>{const fs=[...e.target.files];e.target.value='';if(!fs.length)return;
    const imgs=fs.filter(x=>/^image\//.test(x.type)||/\.(png|jpe?g|webp|heic)$/i.test(x.name));
    openView('fillRead',`<h3>Reading the sheet</h3><p id="flMsg">Preparing…</p><button class="ghost" type="button" id="flCancel">Cancel</button>`);
    $('#flCancel').onclick=openFill;
    try{const filled=imgs.length?await readFilledImages(imgs,t=>{const m=$('#flMsg');if(m)m.textContent=t}):await readFilledXlsx(fs[0]);
      window.__fillDebug=filled;if(sheetView!=='fillRead')return;
      if(!filled.secs.some(s=>s.rows.length))throw new Error('No DABS table was found in this '+(imgs.length?'picture':'file')+'.');
      fillPlan=Object.assign(matchFilled(filled),{titleKey:dateKeyFrom(filled.title,Date.now()),src:imgs.length?imgs.length+' picture'+(imgs.length>1?'s':''):fs[0].name});
      renderFill()}
    catch(err){if(sheetView!=='fillRead')return;openView('fillErr',`<h3>Could not read it</h3><p class="err">${esc(err.message||'Unknown error')}</p><button class="btn" type="button" id="feOk">Back</button>`);$('#feOk').onclick=openFill}};
}
function renderFill(){
  const p=fillPlan;const nk=nightDateKey(cur);
  const tone=v=>v==='DONE'?'ok':v==='ONGOING'?'go':v==='NOT DONE'?'no':'un';
  const ch=c=>`<span class="flc"><b>${esc(c.name)}</b> ${c.from?`<span class="hs ${tone(c.from)}">${esc(c.from)}</span> → `:''}<span class="hs ${tone(c.to)}">${esc(c.to)}${c.guess?' ?':''}</span></span>`;
  const n=p.rows.filter(r=>r.on).length+p.missing.filter(r=>r.on).length;
  openView('fillRev',`<h3>Check before filling</h3>
    <p class="nc">${esc(p.src)} → <strong>${esc(cur.label)}</strong> · ${p.total} rows read · ${p.rows.length} jobs to update</p>
    ${p.titleKey&&nk&&p.titleKey!==nk?`<p class="err">The sheet's title says <strong>${esc(keyLabel(p.titleKey))}</strong>, but the night on screen is <strong>${esc(cur.label)}</strong>. Make sure it is the right sheet.</p>`:''}
    ${p.rows.some(r=>r.conflict)?`<p class="phwarn-chip">Rows marked "changes an entry" already have a different status in the app. Untick them to keep what is there.</p>`:''}
    <div class="flist">${p.rows.map((r,i)=>`<label class="flrow${r.conflict?' conf':''}${r.unsure?' unsure':''}">
      <input type="checkbox" data-fl="${i}"${r.on?' checked':''}>
      <span class="flb"><strong>${esc(r.tag||'-')}</strong> <span class="nc">${esc(r.act)}</span>
        ${r.crop?`<span class="phcrop"><img src="${r.crop}" alt="Row as read from the picture"></span>`:''}
        <span class="flcs">${r.changes.map(ch).join('')}</span>
        ${r.note!=null?`<span class="fln">Note${r.oldNote?' <span class="nc">(added under the existing note)</span>':''}<textarea rows="2" data-fln="${i}" aria-label="Note for ${esc(r.tag||r.act)}">${esc(r.note)}</textarea></span>`:''}
        ${r.conflict?`<span class="flw">Changes an entry${r.byName?' by '+esc(r.byName):''}</span>`:''}${r.unsure?'<span class="flw">Tag read differently, check it is the same job</span>':''}${r.guess?'<span class="flw">"?" = the word was not readable, status taken from the cell colour</span>':''}</span></label>`).join('')||(p.missing.length?'':'<p>Everything on the sheet is already in the app.</p>')}</div>
    ${p.missing.length?`<h4 class="flhd">New activities · not on tonight's DABS (${p.missing.length})</h4>
    <p class="nc">These rows were added on site. They go under their own table in the app and in the "night added" block of the Excel export.</p>
    <div class="flist">${p.missing.map((m,i)=>`<label class="flrow new">
      <input type="checkbox" data-flm="${i}"${m.on?' checked':''}>
      <span class="flb"><strong>${esc(m.tag||'-')}</strong> <span class="nc">${esc(m.act)} · Lvl ${esc(m.level||'?')} · → ${esc(m.secName)}</span>
        ${m.crop?`<span class="phcrop"><img src="${m.crop}" alt="Row as read from the picture"></span>`:''}
        <span class="flcs">${m.trades.map(t=>`<span class="flc"><b>${esc(t.name)}</b> ${m.status[t.col]?`<span class="hs ${tone(m.status[t.col])}">${esc(m.status[t.col])}${m.guess?' ?':''}</span>`:'<span class="hs un">no status</span>'}</span>`).join('')||'<span class="nc">No trade marked</span>'}</span>
        <span class="fln">Note<textarea rows="2" data-flmn="${i}" aria-label="Note for ${esc(m.tag||m.act)}">${esc(m.note)}</textarea></span></span></label>`).join('')}</div>`:''}

    <div class="grid2"><button class="btn alt" type="button" id="frNo">Cancel</button><button class="btn" type="button" id="frYes"${n?'':' disabled'}>Fill ${n} job${n===1?'':'s'}</button></div>`);
  $('#frNo').onclick=closeSheet;
  $('#panel').oninput=e=>{if(sheetView!=='fillRev')return;const t=e.target.closest('[data-fln]');if(t)p.rows[+t.dataset.fln].note=t.value;const m=e.target.closest('[data-flmn]');if(m)p.missing[+m.dataset.flmn].note=m.value};
  $('#panel').onclick=e=>{if(sheetView!=='fillRev')return;if(e.target.closest('textarea'))e.preventDefault()};
  const count=()=>{const a=p.rows.filter(r=>r.on).length,m=p.missing.filter(r=>r.on).length;return [a,m]};
  const label=()=>{const [a,m]=count();const b=$('#frYes');if(!b)return;b.textContent=a&&m?`Fill ${a} · add ${m}`:m?`Add ${m} new activit${m===1?'y':'ies'}`:`Fill ${a} job${a===1?'':'s'}`;b.disabled=!(a+m)};
  $('#panel').onchange=e=>{if(sheetView!=='fillRev')return;const c=e.target.closest('[data-fl]');if(c)p.rows[+c.dataset.fl].on=c.checked;const m=e.target.closest('[data-flm]');if(m)p.missing[+m.dataset.flm].on=m.checked;label()};label();
  $('#frYes').onclick=()=>{let k=0;
    for(const r of p.rows){if(!r.on)continue;const s=st[r.id];if(!s)continue;
      for(const c of r.changes){if(c.extra&&!s.extra.includes(c.col))s.extra.push(c.col);s.status[c.col]=c.to}
      const nt=String(r.note||'').trim();
      if(nt){s.note=s.note?s.note.replace(/\s+$/,'')+'\n'+nt:nt;s.open=true}
      rerenderCard(r.id);writeItem(r.id);k++}
    let a=0;
    for(const m of p.missing){if(!m.on)continue;
      const id='a'+Date.now().toString(36)+Math.random().toString(36).slice(2,6);
      added.push({id,sec:m.sec,added:true,level:m.level,shift:'Night',bh:'',tag:m.tag,act:m.act,dayRemark:'',trades:m.trades,pre:{},created:Date.now(),createdByName:myName()+' (field sheet)'});
      const nt=String(m.note||'').trim();
      st[id]={status:{...m.status},blockers:[],note:nt,open:!!nt,extra:[],hist:[]};base[id]={status:{},blockers:[],note:''};
      writeItem(id);a++}
    closeSheet();if(a)renderAll();else renderTop();
    toast([k?k+' job'+(k===1?'':'s')+' filled':'',a?a+' new activit'+(a===1?'y':'ies')+' added':''].filter(Boolean).join(' · ')+' from the field sheet')};
}
/* ---------- edit or remove one activity ---------- */
let itemShapeChanged=false;
function findItemAny(id){if(!doc)return null;for(let i=0;i<doc.sections.length;i++){const it=itemsOfAll(i).find(x=>x.id===id);if(it)return it}return null}
/* a DABS row edited on the night: the item shows the edited text, the original is kept to undo */
function applyOv(id){
  if(!doc)return;let it=null;for(const s of doc.sections){it=s.items.find(x=>x.id===id);if(it)break}if(!it)return;
  if(!it._o)it._o={tag:it.tag,act:it.act,level:it.level,trades:it.trades};
  const o=st[id]&&st[id].ov,b=it._o,sec=doc.sections[it.sec];
  it.tag=o&&o.tag!=null?o.tag:b.tag;it.act=o&&o.act!=null?o.act:b.act;it.level=o&&o.level!=null?o.level:b.level;
  it.trades=o&&Array.isArray(o.cols)?sec.trades.filter(t=>o.cols.includes(t.col)).map(t=>({col:t.col,name:t.name})):b.trades;
}
function openEditItem(id){
  const it=findItem(id);if(!it||!canWrite)return;const s=st[id];const sec=doc.sections[it.sec];
  const cols=new Set(allCols(it));const orig=it._o;
  openView('editItem',`<h3>Edit activity</h3>
    ${!it.added?`<p class="nc">From the DABS. Your change is shown to the whole team and used in the Excel export${orig?`. On the DABS: <strong>${esc(orig.tag||'—')}</strong> · ${esc(orig.act)} · Lvl ${esc(orig.level)}`:''}.</p>`:''}
    <form id="eiForm" novalidate style="display:flex;flex-direction:column;gap:10px">
      <div class="grid2"><label for="eiLvl">Level<input id="eiLvl" value="${esc(it.level)}" inputmode="decimal"></label><span></span></div>
      <label for="eiTag">${esc(sec.tagLabel||'Tag')}<input id="eiTag" value="${esc(it.tag)}" autocomplete="off"></label>
      <label for="eiAct">Activity description<input id="eiAct" value="${esc(it.act)}" autocomplete="off"></label>
      <fieldset style="border:0;padding:0;margin:0"><legend class="lbl" style="font-size:12px;color:var(--muted);margin-bottom:4px">Trades</legend>
        <div class="bchips" id="eiTrades">${sec.trades.map(t=>`<button type="button" class="bchip pick" data-col="${t.col}" aria-pressed="${cols.has(t.col)}">${esc(t.name)}</button>`).join('')}</div></fieldset>
      <p class="err" id="eiErr" hidden></p>
      <div class="grid2"><button class="btn alt" type="button" id="eiNo">Cancel</button><button class="btn" type="submit">Save</button></div>
      ${!it.added&&s&&s.ov?`<button class="ghost" type="button" id="eiReset">Back to the DABS text</button>`:''}
    </form>`);
  const picked=new Set(cols);
  $('#eiTrades').onclick=e=>{const b=e.target.closest('.pick');if(!b)return;const c=+b.dataset.col;if(picked.has(c))picked.delete(c);else picked.add(c);b.setAttribute('aria-pressed',String(picked.has(c)))};
  $('#eiNo').onclick=closeSheet;
  const done=(msg,ch)=>{s.hist=[...(s.hist||[]),{at:Date.now(),by:authUser.uid,byName:myName(),ch}].slice(-25);closeSheet();renderAll();writeItem(id);toast(msg)};
  const r=$('#eiReset');if(r)r.onclick=()=>{const was=it.tag+' · '+it.act;s.ov=null;
    // statuses of trades that are no longer on the job are dropped with them
    applyOv(id);s.extra=s.extra.filter(c=>!it.trades.some(t=>t.col===c));done('Back to the DABS text',['Edit undone (was: '+was+')'])};
  $('#eiForm').onsubmit=e=>{e.preventDefault();
    const tag=$('#eiTag').value.trim(),act=$('#eiAct').value.trim();let lvl=$('#eiLvl').value.trim().replace(',','.');
    const n=parseFloat(lvl);if(lvl&&!isNaN(n)&&/^[+\-]?\d+(\.\d+)?$/.test(lvl))lvl=fmtLevel(n);
    if(!act){const p=$('#eiErr');p.textContent='Enter the activity description.';p.hidden=false;return}
    const ch=[];
    if(tag!==it.tag)ch.push('Tag: '+(it.tag||'—')+' → '+(tag||'—'));
    if(act!==it.act)ch.push('Activity: '+it.act+' → '+act);
    if(lvl!==it.level)ch.push('Level: '+it.level+' → '+lvl);
    const nowCols=sec.trades.filter(t=>picked.has(t.col)).map(t=>t.col);
    const before=[...cols];
    for(const c of nowCols)if(!before.includes(c))ch.push('Trade added: '+tradeLabel(it,c));
    for(const c of before)if(!nowCols.includes(c)){ch.push('Trade removed: '+tradeLabel(it,c));delete s.status[c]}
    if(!ch.length){closeSheet();return}
    s.extra=[];   // trades are now set on the job itself
    if(it.added){it.tag=tag;it.act=act;it.level=lvl;it.trades=sec.trades.filter(t=>nowCols.includes(t.col)).map(t=>({col:t.col,name:t.name}))}
    else{const b=it._o||{tag:it.tag,act:it.act,level:it.level,trades:it.trades};
      const same=tag===b.tag&&act===b.act&&lvl===b.level&&JSON.stringify(b.trades.map(t=>t.col).sort())===JSON.stringify([...nowCols].sort());
      s.ov=same?null:{tag,act,level:lvl,cols:nowCols,byName:myName(),at:Date.now()};applyOv(id)}
    done('Activity updated',ch)};
}
function confirmRemoveDabs(id){
  const it=findItem(id);if(!it||!canWrite)return;const s=st[id];
  const other=s.by&&authUser&&s.by!==authUser.uid;
  openView('removeDabs',`<h3>Remove this activity?</h3><p><strong>${esc(it.tag||it.act)}</strong> · ${esc(it.act)}</p>
    <p>It comes off tonight's list for the whole team and is not counted. In the Excel export its row is marked "REMOVED on the night". You can bring it back from the bottom of the ${esc(doc.sections[it.sec].short)} list.</p>
    ${other?`<p>Last updated by <strong>${esc(s.byName||'a teammate')}</strong>${s.at?' at '+esc(fmtTime(s.at)):''}.</p>`:''}
    <div class="grid2"><button class="btn alt" type="button" id="rdNo">Keep</button><button class="btn danger" type="button" id="rdYes">Remove</button></div>`);
  $('#rdNo').onclick=closeSheet;
  $('#rdYes').onclick=()=>{s.rm={at:Date.now(),by:authUser.uid,byName:myName()};s.hist=[...(s.hist||[]),{at:Date.now(),by:authUser.uid,byName:myName(),ch:['Removed from tonight\'s list']}].slice(-25);
    closeSheet();renderAll();writeItem(id);toast('Activity removed')};
}
function removedHtml(si){
  const rm=itemsOfAll(si).filter(it=>st[it.id]&&st[it.id].rm);if(!rm.length)return '';
  return `<details class="rmd"><summary>${rm.length} removed activit${rm.length===1?'y':'ies'}</summary>${rm.map(it=>`<div class="rmi"><span><strong>${esc(it.tag||'—')}</strong> · ${esc(it.act)}<span class="nc"> · removed by ${esc(st[it.id].rm.byName||'someone')} ${esc(fmtTime(st[it.id].rm.at))}</span></span>${canWrite?`<button class="link" type="button" data-restore="${it.id}">Bring back</button>`:''}</div>`).join('')}</details>`;
}
document.addEventListener('click',e=>{const b=e.target.closest('[data-restore]');if(!b||!canWrite)return;const id=b.dataset.restore;const s=st[id];if(!s)return;
  s.rm=null;s.hist=[...(s.hist||[]),{at:Date.now(),by:authUser.uid,byName:myName(),ch:['Brought back to tonight\'s list']}].slice(-25);renderAll();writeItem(id);toast('Activity back on the list');
  const el=$('#card-'+id);if(el)el.scrollIntoView({block:'center'})});
/* ---------- events, with a check before changing someone else's entry or a DONE job ---------- */
const okUntil={};   // after confirming once, further edits to the same job go through for a short while
function guard(id,it,next,newVal,col){
  const s=st[id];const now=Date.now();
  if(okUntil[id]&&okUntil[id]>now){next();return}
  const other=s.by&&authUser&&s.by!==authUser.uid;
  const wasDone=col!=null&&s.status[col]==='DONE'&&newVal!=='DONE';
  if(!other&&!wasDone){next();return}
  const who=other?(s.byName||'a teammate'):'you';
  const what=wasDone?`<p><strong>${esc(tradeLabel(it,col))}</strong> is marked <strong>DONE</strong>${other?` by <strong>${esc(who)}</strong>`:''}${s.at?' at '+esc(fmtTime(s.at)):''}. Change it to <strong>${esc(newVal||'not set')}</strong>?</p>`
    :`<p>This job was last updated by <strong>${esc(who)}</strong>${s.at?' at '+esc(fmtTime(s.at)):''}. Change their entry?</p>`;
  openView('guard',`<h3>${wasDone?'Change a finished job?':'Change a teammate\'s entry?'}</h3>
    <p class="nf"><strong>${esc(it.tag||it.act)}</strong> · ${esc(it.act)}</p>${what}
    <p class="nc">The change is saved in the job's history with your name.</p>
    <div class="grid2"><button class="btn alt" type="button" id="gNo">Cancel</button><button class="btn" type="button" id="gYes">Change</button></div>`);
  $('#gNo').onclick=()=>{closeSheet();rerenderCard(id)};
  $('#gYes').onclick=()=>{okUntil[id]=Date.now()+120000;closeSheet();next()};
}
document.addEventListener('click',e=>{
  const b=e.target.closest('[data-act],[data-view],[data-level]');if(!b)return;
  if((b.dataset.view||(b.dataset.level!==undefined&&!b.dataset.act))&&document.activeElement&&document.activeElement.blur)document.activeElement.blur();
  if(b.dataset.view){filter.view=b.dataset.view;renderFilters();renderMain();return}
  if(b.dataset.level!==undefined&&!b.dataset.act){filter.level=filter.level===b.dataset.level?null:b.dataset.level;renderFilters();renderMain();return}
  if(b.closest('#panel'))return;
  const id=b.dataset.id;const s=st[id];
  if(b.dataset.act==='addnew'){if(canWrite)openAddForm(+b.dataset.sec);return}
  if(!canWrite||!s)return;const it=findItem(id);if(!it)return;
  if(b.dataset.act==='st'){const col=+b.dataset.col;const nv=s.status[col]===b.dataset.v?null:b.dataset.v;
    guard(id,it,()=>{s.status[col]=nv;rerenderCard(id);writeItem(id)},nv,col)}
  else if(b.dataset.act==='blk'){const x=b.dataset.b;
    guard(id,it,()=>{s.blockers=s.blockers.includes(x)?s.blockers.filter(y=>y!==x):[...s.blockers,x];rerenderCard(id);writeItem(id)})}
  else if(b.dataset.act==='openblk'){s.open=true;rerenderCard(id);writeItem(id);const t=$('#note-'+id);if(t)t.focus()}
  else if(b.dataset.act==='remove'){if(it.added)confirmRemove(id);else confirmRemoveDabs(id)}
  else if(b.dataset.act==='edit'){openEditItem(id)}
});
document.addEventListener('focusin',e=>{const t=e.target;if(!(t.dataset&&t.dataset.act==='note')||!canWrite)return;
  const id=t.dataset.id;const s=st[id];const it=findItem(id);if(!s||!it||!s.note)return;
  const other=s.by&&authUser&&s.by!==authUser.uid;if(!other||(okUntil[id]&&okUntil[id]>Date.now()))return;
  t.blur();guard(id,it,()=>{const n=$('#note-'+id);if(n){n.focus();n.setSelectionRange(n.value.length,n.value.length)}})});
document.addEventListener('input',e=>{const t=e.target;if(t.dataset&&t.dataset.act==='note'&&canWrite){st[t.dataset.id].note=t.value;writeItem(t.dataset.id,900)}});
document.addEventListener('change',e=>{const t=e.target;if(t.dataset&&t.dataset.act==='addtrade'&&t.value&&canWrite){const id=t.dataset.id,it=findItem(id),v=+t.value;
  guard(id,it,()=>{st[id].extra.push(v);rerenderCard(id);writeItem(id)});if(!(okUntil[id]>Date.now()))t.value=''}});
$('#btnNew').addEventListener('click',()=>{if(!canWrite){toast('View only: ask the night shift lead for Contributor access');return}$('#fileInput').click()});
$('#fileInput').addEventListener('change',async e=>{
  const all=[...e.target.files];e.target.value='';if(!all.length)return;
  const imgs=all.filter(x=>/^image\//.test(x.type)||/\.(png|jpe?g|webp|heic)$/i.test(x.name));
  if(imgs.length){if(!canWrite){toast('View only: ask the night shift lead for Contributor access');return}openPhotoImport(imgs);return}
  const f=all[0];
  toast('Checking '+f.name+'…');
  try{await uploadDabs(f)}
  catch(err){openSheet(`<h3>Could not load this file</h3><p class="err">${esc(err.message||err.code||'Unknown error')}</p><button class="btn" type="button" id="cOk">OK</button>`);$('#cOk').onclick=closeSheet}
});
$('#replaceInput').addEventListener('change',async e=>{
  const f=e.target.files[0];e.target.value='';if(!f||!cur||!isAdmin)return;
  try{const u8=new Uint8Array(await f.arrayBuffer());const d=await parseDabs(u8,f.name);const b64=b64enc(u8);
    confirmReplace(cur,u8,d,f.name,b64,'f'+hashStr(b64)+u8.length.toString(36))}
  catch(err){openSheet(`<h3>Could not read this file</h3><p class="err">${esc(err.message||'Unknown error')}</p><button class="btn" type="button" id="cOk">OK</button>`);$('#cOk').onclick=closeSheet}
});
$('#btnMenu').addEventListener('click',openMenu);
$('#btnConcerns').addEventListener('click',openConcernsView);

/* ---------- add activity ---------- */
function openAddForm(si){
  const levels=[...new Set(allItems().map(i=>i.level))].sort((a,b)=>parseFloat(a)-parseFloat(b));
  const acts=[...new Set(allItems().map(i=>i.act.replace(/\s+/g,' ').trim()))];
  const secOpts=doc.sections.map((s,i)=>`<option value="${i}"${i===si?' selected':''}>${esc(s.short)}</option>`).join('');
  openView('add',`<h3>Add activity</h3><p>For work that is not on tonight's DABS. The whole team sees it, and it is exported in its own block under the sheet.</p>
    <form id="addForm" novalidate style="display:flex;flex-direction:column;gap:10px">
      <div class="grid2">
        <label for="aSec">Section<select id="aSec">${secOpts}</select></label>
        <label for="aLvl">Level<select id="aLvl">${levels.map(l=>`<option>${esc(l)}</option>`).join('')}<option value="__other">Other…</option></select></label>
      </div>
      <label for="aLvlOther" id="aLvlOtherWrap" hidden>Level (m)<input id="aLvlOther" inputmode="decimal" placeholder="+8.50"></label>
      <label for="aTag"><span id="aTagLbl"></span><input id="aTag" autocomplete="off" placeholder="e.g. 1CEX2478TY--PS005"></label>
      <label for="aAct">Activity description<input id="aAct" list="actList" autocomplete="off" placeholder="e.g. Support erection"></label>
      <datalist id="actList">${acts.map(a=>`<option value="${esc(a)}"></option>`).join('')}</datalist>
      <fieldset style="border:0;padding:0;margin:0;display:flex;flex-direction:column;gap:6px"><legend class="lbl" style="font-size:12px;color:var(--muted);margin-bottom:4px">Trades</legend><div class="bchips" id="aTrades"></div></fieldset>
      <label for="aWhy">Why added (optional)<input id="aWhy" placeholder="e.g. Fallback, scaffold on GL04 not handed over"></label>
      <p class="err" id="aErr" hidden></p>
      <div class="grid2"><button class="btn alt" type="button" id="aCancel">Cancel</button><button class="btn" type="submit">Add</button></div>
    </form>`);
  const picked=new Set();
  const fillSec=()=>{const sec=doc.sections[+$('#aSec').value];$('#aTagLbl').textContent=sec.tagLabel;picked.clear();
    $('#aTrades').innerHTML=sec.trades.map(t=>`<button type="button" class="bchip pick" data-col="${t.col}" aria-pressed="false">${esc(t.name)}</button>`).join('')};
  fillSec();
  $('#aSec').onchange=fillSec;
  // typing a rigging or lifting job picks Lifting for you
  $('#aAct').addEventListener('input',()=>{if(!LIFT_RE.test($('#aAct').value))return;const b=[...$('#aTrades').querySelectorAll('.pick')].find(x=>/lift/i.test(x.textContent));
    if(b&&!picked.has(+b.dataset.col)){picked.add(+b.dataset.col);b.setAttribute('aria-pressed','true')}});
  $('#aLvl').onchange=()=>{$('#aLvlOtherWrap').hidden=$('#aLvl').value!=='__other'};
  $('#aTrades').onclick=e=>{const b=e.target.closest('.pick');if(!b)return;const c=+b.dataset.col;
    if(picked.has(c))picked.delete(c);else picked.add(c);b.setAttribute('aria-pressed',String(picked.has(c)))};
  $('#aCancel').onclick=closeSheet;
  $('#addForm').onsubmit=e=>{e.preventDefault();
    const sec=+$('#aSec').value;const tag=$('#aTag').value.trim(),act=$('#aAct').value.trim();
    let lvl=$('#aLvl').value;if(lvl==='__other'){const v=$('#aLvlOther').value.trim().replace(',','.');const n=parseFloat(v);lvl=isNaN(n)?v:fmtLevel(n)}
    const err=$('#aErr');
    if(!act){err.textContent='Enter the activity description.';err.hidden=false;return}
    if(!lvl){err.textContent='Enter the level.';err.hidden=false;return}
    const trades=doc.sections[sec].trades.filter(t=>picked.has(t.col)).map(t=>({col:t.col,name:t.name}));
    const id='a'+Date.now().toString(36)+Math.random().toString(36).slice(2,6);
    added.push({id,sec,added:true,level:lvl,shift:'Night',bh:'',tag,act,dayRemark:'',trades,pre:{},created:Date.now(),createdByName:myName()});
    st[id]={status:{},blockers:[],note:$('#aWhy').value.trim()?'Added on night: '+$('#aWhy').value.trim():'',extra:[],hist:[]};
    base[id]={status:{},blockers:[],note:''};
    writeItem(id);closeSheet();filter.level=null;renderAll();
    const el=$('#card-'+id);if(el)el.scrollIntoView({block:'center'});toast('Activity added for the team');};
  setTimeout(()=>$('#aTag').focus(),50);
}
function confirmRemove(id){
  const it=findItem(id);if(!it)return;const s=st[id]||{};
  const other=s.by&&authUser&&s.by!==authUser.uid;
  openView('remove',`<h3>Remove this activity?</h3><p><strong>${esc(it.tag||it.act)}</strong> was added on the night${it.createdByName?' by <strong>'+esc(it.createdByName)+'</strong>':''}. It is removed for the whole team, with its status and notes.</p>
    ${other?`<p>Last updated by <strong>${esc(s.byName||'a teammate')}</strong>${s.at?' at '+esc(fmtTime(s.at)):''}.</p>`:''}
    <div class="grid2"><button class="btn alt" type="button" id="cNo">Keep</button><button class="btn danger" type="button" id="cYes">Remove</button></div>`);
  $('#cNo').onclick=closeSheet;
  $('#cYes').onclick=()=>{
    clearTimeout(timers[id]);dirty.delete(id);added=added.filter(a=>a.id!==id);delete st[id];delete base[id];closeSheet();renderAll();
    db.doc(P('nights')+'/'+cur.id+'/items/'+id).delete().catch(e=>toast('Not removed ('+(e.code||'error')+')'));scheduleSummary();toast('Activity removed')};
}
/* ---------- sheets ---------- */
function openSheet(html){$('#panel').innerHTML=html;$('#sheet').hidden=false}
function closeSheet(){$('#sheet').hidden=true;sheetView=null}
$('#sheet').addEventListener('click',e=>{if(e.target.id==='sheet')closeSheet()});

function remarkText(s){
  const parts=[];if(s.blockers.length)parts.push('Blocker: '+s.blockers.join(', '));if(s.note.trim())parts.push(s.note.trim());return parts.join(' - ');
}
function insertOrdered(root,el){
  const ORDER=['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetCalcPr','sheetProtection','protectedRanges','scenarios','autoFilter','sortState','dataConsolidate','customSheetViews','mergeCells','phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','drawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
  const i=ORDER.indexOf(el.localName);
  const after=Array.from(root.children).find(c=>ORDER.indexOf(c.localName)>i);
  root.insertBefore(el,after||null);
}
function insertStyleOrdered(root,el){
  const ORDER=['numFmts','fonts','fills','borders','cellStyleXfs','cellXfs','cellStyles','dxfs','tableStyles','colors','extLst'];
  const i=ORDER.indexOf(el.localName);
  const after=Array.from(root.children).find(c=>ORDER.indexOf(c.localName)>i);
  root.insertBefore(el,after||null);
}
function remarkJoin(day,night){
  const d=String(day||'').trim(),n=String(night||'').trim();
  const tag=(p,t)=>t?(new RegExp('^'+p+'\\s*:','i').test(t)?t:p+': '+t):'';
  return [tag('DS',d),tag('NS',n)].filter(Boolean).join(' | ');
}
async function buildXlsx(){
  const zip=await JSZip.loadAsync(bytes);
  const {path}=await sheetPaths(zip);
  const sx=parseXml(await zip.file(path).async('string'));
  const sy=parseXml(await zip.file('xl/styles.xml').async('string'));
  const ss=await readShared(zip);
  const sroot=sy.documentElement,wroot=sx.documentElement;
  const E=(d,n,attrs)=>{const e=d.createElementNS(NS,n);for(const k in attrs||{})e.setAttribute(k,attrs[k]);return e};
  const getOrMake=(name)=>{let e=kid(sroot,name);if(!e){e=E(sy,name,{count:'0'});insertStyleOrdered(sroot,e)}return e};
  const fonts=getOrMake('fonts'),fills=getOrMake('fills'),xfs=getOrMake('cellXfs');
  const recount=e=>e.setAttribute('count',String(e.children.length));
  const COL={DONE:['FFC6EFCE','FF006100'],ONGOING:['FFC6EFCE','FF006100'],'NOT DONE':['FFFFC7CE','FF9C0006']};
  const fillIdx={};
  for(const k of ['FFC6EFCE','FFFFC7CE']){const f=E(sy,'fill'),p=E(sy,'patternFill',{patternType:'solid'});p.appendChild(E(sy,'fgColor',{rgb:k}));p.appendChild(E(sy,'bgColor',{indexed:'64'}));f.appendChild(p);fills.appendChild(f);fillIdx[k]=fills.children.length-1}
  recount(fills);
  const xfCache={};
  function styled(sIdx,status){
    const key=sIdx+'|'+status;if(key in xfCache)return xfCache[key];
    const base=xfs.children[sIdx]||xfs.children[0];const xf=base.cloneNode(true);
    const fBase=fonts.children[+(base.getAttribute('fontId')||0)]||fonts.children[0];
    const fnt=fBase?fBase.cloneNode(true):E(sy,'font');
    if(!kid(fnt,'b'))fnt.insertBefore(E(sy,'b'),fnt.firstChild);
    const oc=kid(fnt,'color');if(oc)fnt.removeChild(oc);
    const col=E(sy,'color',{rgb:COL[status][1]});
    const ref=Array.from(fnt.children).find(c=>['name','family','charset','scheme'].includes(c.localName));
    fnt.insertBefore(col,ref||null);fonts.appendChild(fnt);recount(fonts);
    xf.setAttribute('fontId',String(fonts.children.length-1));xf.setAttribute('applyFont','1');
    xf.setAttribute('fillId',String(fillIdx[COL[status][0]]));xf.setAttribute('applyFill','1');
    let al=kid(xf,'alignment');if(!al){al=E(sy,'alignment');xf.insertBefore(al,xf.firstChild)}
    al.setAttribute('horizontal','center');al.setAttribute('vertical','center');xf.setAttribute('applyAlignment','1');
    xfs.appendChild(xf);recount(xfs);return xfCache[key]=xfs.children.length-1;
  }
  function wrapStyle(sIdx){
    const key=sIdx+'|wrap';if(key in xfCache)return xfCache[key];
    const base=xfs.children[sIdx]||xfs.children[0];const xf=base.cloneNode(true);
    let al=kid(xf,'alignment');if(!al){al=E(sy,'alignment');xf.insertBefore(al,xf.firstChild)}
    al.setAttribute('wrapText','1');al.setAttribute('vertical','center');xf.setAttribute('applyAlignment','1');
    xfs.appendChild(xf);recount(xfs);return xfCache[key]=xfs.children.length-1;
  }
  // dxfs for conditional formatting
  const dxfs=getOrMake('dxfs');
  const mkDxf=(fill,font)=>{const d=E(sy,'dxf'),f=E(sy,'font');f.appendChild(E(sy,'b'));f.appendChild(E(sy,'color',{rgb:font}));d.appendChild(f);
    const fl=E(sy,'fill'),p=E(sy,'patternFill',{patternType:'solid'});p.appendChild(E(sy,'bgColor',{rgb:fill}));fl.appendChild(p);d.appendChild(fl);dxfs.appendChild(d);recount(dxfs);return dxfs.children.length-1};
  const dxGreen=mkDxf('FFC6EFCE','FF006100'),dxRed=mkDxf('FFFFC7CE','FF9C0006');

  const sheetData=kid(wroot,'sheetData');
  const origS=new Map();for(const ce of sheetData.getElementsByTagNameNS(NS,'c'))origS.set(ce.getAttribute('r'),+(ce.getAttribute('s')||0));
  const getS0=(r,c)=>origS.has(colName(c)+r)?origS.get(colName(c)+r):null;
  const rowEl=r=>{let found=null,after=null;for(const re of kids(sheetData,'row')){const n=+re.getAttribute('r');if(n===r){found=re;break}if(n>r){after=re;break}}
    if(!found){found=E(sx,'row',{r:String(r)});sheetData.insertBefore(found,after)}return found};
  const cellEl=(r,c)=>{const re=rowEl(r);re.removeAttribute('spans');let after=null;
    for(const ce of kids(re,'c')){const [cc]=splitRef(ce.getAttribute('r'));if(cc===c)return ce;if(cc>c){after=ce;break}}
    const ce=E(sx,'c',{r:colName(c)+r});re.insertBefore(ce,after);return ce};
  const getS=(r,c)=>{const re=rowEl(r);for(const ce of kids(re,'c'))if(ce.getAttribute('r')===colName(c)+r)return +(ce.getAttribute('s')||0);return null};
  const setText=(ce,text,s)=>{while(ce.firstChild)ce.removeChild(ce.firstChild);ce.removeAttribute('t');
    ce.setAttribute('t','inlineStr');const is=E(sx,'is'),t=E(sx,'t');t.setAttributeNS(XMLNS_XML,'xml:space','preserve');t.textContent=text;is.appendChild(t);ce.appendChild(is);
    if(s!=null)ce.setAttribute('s',String(s))};

  const ranges=[];
  for(const sec of doc.sections){
    if(!sec.items.length||!sec.trades.length)continue;
    const r1=sec.items[0].row,r2=sec.items[sec.items.length-1].row;
    const c1=Math.min(...sec.trades.map(t=>t.col)),c2=Math.max(...sec.trades.map(t=>t.col));
    ranges.push({ref:colName(c1)+r1+':'+colName(c2)+r2,tl:colName(c1)+r1});
    // remark header if it was missing
    {const h=cellValue(cellEl(sec.header,sec.cols.remark),ss);
      if(h==null||h===''){setText(cellEl(sec.header,sec.cols.remark),'Remark/Blocker',getS(sec.header,sec.cols.act))}}
    for(const it of sec.items){
      const s=st[it.id];
      if(s&&s.rm){   // removed on the night: say so on its row
        const base=getS(it.row,sec.cols.remark)??getS(it.row,sec.cols.act)??0;
        setText(cellEl(it.row,sec.cols.remark),remarkJoin(it.dayRemark,'REMOVED on the night'+(s.rm.byName?' by '+s.rm.byName:'')),wrapStyle(base));continue}
      if(it._o){   // edited on the night: the row shows the new text, and trades taken off lose their mark
        for(const [k,c] of [['tag',sec.cols.tag],['act',sec.cols.act],['level',sec.cols.level]])if(c&&it[k]!==it._o[k])setText(cellEl(it.row,c),it[k],getS(it.row,c)??0);
        for(const t of it._o.trades)if(!allCols(it).includes(t.col))setText(cellEl(it.row,t.col),'',getS(it.row,t.col)??0)}
      for(const col of allCols(it)){
        const v=s.status[col]||'NOT DONE';
        const base=getS(it.row,col)??getS(it.row,sec.cols.act)??0;
        setText(cellEl(it.row,col),v,styled(base,v));
      }
      const add=remarkText(s);
      if(add||it.dayRemark){   // DS: what the day shift wrote · NS: what the night shift added
        const base=getS(it.row,sec.cols.remark)??getS(it.row,sec.cols.act)??0;
        setText(cellEl(it.row,sec.cols.remark),remarkJoin(it.dayRemark,add),wrapStyle(base));
      }
    }
  }
  // activities added on the night: own block under the sheet, same columns as the section
  const borderRanges=[];
  let maxRow=0;for(const re of kids(sheetData,'row'))maxRow=Math.max(maxRow,+re.getAttribute('r'));
  let maxCol=0;
  doc.sections.forEach((sec,si)=>{
    const extra=added.filter(a=>a.sec===si);if(!extra.length)return;
    const first=sec.items[0]?sec.items[0].row:sec.header;
    const hdrCols=sec.hdr.map(([c])=>c);if(!hdrCols.includes(sec.cols.remark))hdrCols.push(sec.cols.remark);
    const c1=Math.min(...hdrCols),c2=Math.max(...hdrCols);maxCol=Math.max(maxCol,c2);
    let r=maxRow+3;
    setText(cellEl(r,sec.titleCol),'NIGHT ADDED - '+sec.title,getS0(sec.titleRow,sec.titleCol));
    r+=2;
    for(let c=c1;c<=c2;c++){const h=sec.hdr.find(x=>x[0]===c);setText(cellEl(r,c),h?h[1]:(c===sec.cols.remark?'Remark/Blocker':''),getS0(sec.header,c))}
    const r1=r+1;
    for(const it of extra){
      r++;const s=st[it.id];
      for(let c=c1;c<=c2;c++){const base=getS0(first,c)??getS0(first,sec.cols.act)??0;
        let v='';
        if(c===sec.cols.level)v=it.level;else if(c===sec.cols.shift)v=it.shift;else if(c===sec.cols.tag)v=it.tag;
        else if(c===sec.cols.act)v=it.act;else if(c===sec.cols.bh)v='';
        else if(c===sec.cols.remark){setText(cellEl(r,c),remarkJoin('',remarkText(s)),wrapStyle(base));continue}
        if(allCols(it).includes(c)){const sv=s.status[c]||'NOT DONE';setText(cellEl(r,c),sv,styled(base,sv));continue}
        setText(cellEl(r,c),v,base);
      }
    }
    if(sec.trades.length){const t1=Math.min(...sec.trades.map(t=>t.col)),t2=Math.max(...sec.trades.map(t=>t.col));
      ranges.push({ref:colName(t1)+r1+':'+colName(t2)+r,tl:colName(t1)+r1})}
    borderRanges.push([r1-1,r,c1,c2]);
    maxRow=r;
  });
  // report stamp at the top right
  const sec0=doc.sections[0];
  const addFont=(o)=>{const f=E(sy,'font');if(o.b)f.appendChild(E(sy,'b'));if(o.i)f.appendChild(E(sy,'i'));f.appendChild(E(sy,'sz',{val:String(o.sz)}));f.appendChild(E(sy,'color',{rgb:o.color}));f.appendChild(E(sy,'name',{val:'Arial'}));fonts.appendChild(f);recount(fonts);return fonts.children.length-1};
  const addXf=(fontId,o={})=>{const xf=E(sy,'xf',{numFmtId:'0',fontId:String(fontId),fillId:String(o.fill||0),borderId:String(o.border||0),xfId:'0',applyFont:'1',applyAlignment:'1',applyBorder:o.border?'1':'0'});
    xf.appendChild(E(sy,'alignment',Object.assign({vertical:o.v||'center'},o.h?{horizontal:o.h}:{},o.wrap?{wrapText:'1'}:{})));xfs.appendChild(xf);recount(xfs);return xfs.children.length-1};
  const stamp='Report exported '+new Date().toLocaleString('en-GB',{day:'numeric',month:'short',year:'numeric',hour:'2-digit',minute:'2-digit'})+' by '+(myName()||'night shift');
  setText(cellEl(sec0.titleRow,sec0.cols.remark),stamp,addXf(addFont({i:true,sz:9,color:'FF7F7F7F'}),{h:'right',v:'top'}));
  maxCol=Math.max(maxCol,sec0.cols.remark);
  const cl=exportConcerns();
  if(cl.length){
    const hdrXf=xfs.children[getS0(sec0.header,sec0.cols.act)??0];const border=hdrXf?+(hdrXf.getAttribute('borderId')||0):0;
    // same text size as the DABS tables above (read from tonight's file)
    const szOf=xi=>{const xf=xfs.children[xi];const f=xf&&fonts.children[+(xf.getAttribute('fontId')||0)];const z=f&&kid(f,'sz');const v=z?parseFloat(z.getAttribute('val')):NaN;return isNaN(v)?null:v};
    const it0=(sec0.items[0]||{}).row;
    const szH=szOf(getS0(sec0.header,sec0.cols.act)??0)||11,szB=(it0!=null&&szOf(getS0(it0,sec0.cols.act)??0))||11;
    const fT=addFont({b:true,sz:szB+2,color:'FFC00000'}),fH=addFont({b:true,sz:szH,color:'FFC00000'}),fR=addFont({sz:szB,color:'FFC00000'});
    const xT=addXf(fT),xH=addXf(fH,{border,wrap:true}),xR=addXf(fR,{border,wrap:true,v:'top'});
    let r=maxRow+3;
    setText(cellEl(r,2),'CONCERN LIST · open items carried over and tonight\'s concerns ('+cl.length+' open)',xT);
    r+=2;const r0=r;
    const cols=[[2,'Type'],[3,'Trade'],[4,'Entered by'],[5,'Date / time'],[6,'Description'],[11,'Status']];
    let mc=kid(wroot,'mergeCells');if(!mc){mc=E(sx,'mergeCells',{count:'0'});insertOrdered(wroot,mc)}
    const merge=ref=>{mc.appendChild(E(sx,'mergeCell',{ref}));mc.setAttribute('count',String(mc.children.length))};
    for(const [c,h] of cols)setText(cellEl(r,c),h,xH);for(let c=7;c<=10;c++)setText(cellEl(r,c),'',xH);merge('F'+r+':J'+r);
    for(const c of cl){r++;
      const vals={2:c.type,3:cTradeLabel(c),4:c.byName||'',5:fmtDT(c.at),6:c.desc,11:(cur&&c.at<cur.loadedAt?'Open (carried over)':'Open')};
      for(const k in vals)setText(cellEl(r,+k),vals[k],xR);for(let k=7;k<=10;k++)setText(cellEl(r,k),'',xR);merge('F'+r+':J'+r);
      const k=11/szB;   // bigger text fits fewer characters per line
      const lines=Math.max(1,Math.ceil(String(c.desc).length/(85*k)),String(c.desc).split('\n').length,Math.ceil(String(vals[11]).length/(55*k)),Math.ceil(String(vals[2]||'').length/(8*k)),Math.ceil(String(vals[3]||'').length/(12*k)),Math.ceil(String(vals[4]||'').length/(12*k)),Math.ceil(String(vals[5]||'').length/(24*k)));
      const re=rowEl(r);re.setAttribute('ht',String(Math.round(Math.max(szB*1.45,szB*1.35*lines+3))));re.setAttribute('customHeight','1');
    }
    borderRanges.push([r0,r,2,11]);
    maxRow=r;maxCol=Math.max(maxCol,11);
  }
  // tonight's headcount, under everything else on the same sheet (Trade over B:D, Count in E)
  const hc=cur&&cur.headcount;
  const hcr=hcRows(hc);
  if(hcr.length){
    const fillOf=rgb=>{const f=E(sy,'fill'),p=E(sy,'patternFill',{patternType:'solid'});p.appendChild(E(sy,'fgColor',{rgb}));p.appendChild(E(sy,'bgColor',{indexed:'64'}));f.appendChild(p);fills.appendChild(f);recount(fills);return fills.children.length-1};
    const fBlue=fillOf('FF1F3864'),fGrey=fillOf('FFF2F2F2'),fYel=fillOf('FFFFE699');
    const xTi=addXf(addFont({b:true,sz:13,color:'FF000000'}));
    const fW=addFont({b:true,sz:11,color:'FFFFFFFF'}),fN=addFont({sz:11,color:'FF000000'}),fB=addFont({b:true,sz:11,color:'FF000000'});
    const X={hL:addXf(fW,{fill:fBlue}),hC:addXf(fW,{fill:fBlue,h:'center'}),wL:addXf(fN),wC:addXf(fN,{h:'center'}),gL:addXf(fN,{fill:fGrey}),gC:addXf(fN,{fill:fGrey,h:'center'}),tL:addXf(fB,{fill:fYel}),tC:addXf(fB,{fill:fYel,h:'center'})};
    let mc=kid(wroot,'mergeCells');if(!mc){mc=E(sx,'mergeCells',{count:'0'});insertOrdered(wroot,mc)}
    const merge=ref=>{mc.appendChild(E(sx,'mergeCell',{ref}));mc.setAttribute('count',String(mc.children.length))};
    let r=maxRow+3;
    setText(cellEl(r,2),hc.title||hcTitle(cur),xTi);rowEl(r).setAttribute('ht','20');rowEl(r).setAttribute('customHeight','1');
    r+=2;const r0=r;
    const line=(a,b,L,C)=>{setText(cellEl(r,2),a,L);setText(cellEl(r,3),'',L);setText(cellEl(r,4),'',L);
      const ce=cellEl(r,5);while(ce.firstChild)ce.removeChild(ce.firstChild);ce.removeAttribute('t');
      if(typeof b==='number'){const v=E(sx,'v');v.textContent=String(b);ce.appendChild(v);ce.setAttribute('s',String(C))}else setText(ce,b,C);
      merge('B'+r+':D'+r);const re=rowEl(r);re.setAttribute('ht','18');re.setAttribute('customHeight','1')};
    line('Trade','Count',X.hL,X.hC);
    hcr.forEach((x,i)=>{r++;line(String(x[0]),+x[1]||0,i%2?X.gL:X.wL,i%2?X.gC:X.wC)});
    r++;line('TOTAL',hcr.reduce((a,x)=>a+(+x[1]||0),0),X.tL,X.tC);
    borderRanges.push([r0,r,2,5]);
    maxRow=r;maxCol=Math.max(maxCol,5);
  }
  // every cell of each table gets a full thin border, so the printout has no missing lines
  {const sb=kid(sroot,'borders')||getOrMake('borders');
    const full=E(sy,'border');for(const side of ['left','right','top','bottom']){const e=E(sy,side,{style:'thin'});e.appendChild(E(sy,'color',{auto:'1'}));full.appendChild(e)}full.appendChild(E(sy,'diagonal'));
    sb.appendChild(full);recount(sb);const fullId=sb.children.length-1;
    const hasAll=bid=>{const bb=sb.children[bid];return !!bb&&['left','right','top','bottom'].every(n=>{const e=kid(bb,n);return e&&e.getAttribute('style')})};
    const bx={};const withBorder=sv=>{if(sv in bx)return bx[sv];const xf=xfs.children[sv]||xfs.children[0];if(hasAll(+(xf.getAttribute('borderId')||0)))return bx[sv]=sv;
      const n=xf.cloneNode(true);n.setAttribute('borderId',String(fullId));n.setAttribute('applyBorder','1');xfs.appendChild(n);recount(xfs);return bx[sv]=xfs.children.length-1};
    for(const sec of doc.sections){if(!sec.items.length)continue;const cs=sec.hdr.map(([c])=>c);cs.push(sec.cols.remark);
      borderRanges.push([sec.header,sec.items[sec.items.length-1].row,Math.min(...cs),Math.max(...cs)])}
    for(const [ra,rb,ca,cb] of borderRanges)for(let r=ra;r<=rb;r++)for(let c=ca;c<=cb;c++){const ce=cellEl(r,c);ce.setAttribute('s',String(withBorder(+(ce.getAttribute('s')||0))))}}
  const dim=kid(wroot,'dimension');
  if(dim&&maxRow){const ref=dim.getAttribute('ref')||'A1';const [a,b]=ref.split(':');const end=b||a;const [ec,er]=splitRef(end);
    dim.setAttribute('ref',(b?a:'A1')+':'+colName(Math.max(ec,maxCol))+Math.max(er,maxRow))}
  // conditional formatting + dropdowns so the file keeps working in Excel
  let prio=0;for(const r of wroot.getElementsByTagNameNS(NS,'cfRule'))prio=Math.max(prio,+(r.getAttribute('priority')||0));
  for(const rg of ranges){
    const cf=E(sx,'conditionalFormatting',{sqref:rg.ref});
    const add=(dx,f)=>{const r=E(sx,'cfRule',{type:'expression',dxfId:String(dx),priority:String(++prio)});const fe=E(sx,'formula');fe.textContent=f;r.appendChild(fe);cf.appendChild(r)};
    add(dxGreen,`OR(UPPER(TRIM(${rg.tl}))="DONE",UPPER(TRIM(${rg.tl}))="ONGOING")`);
    add(dxRed,`UPPER(TRIM(${rg.tl}))="NOT DONE"`);
    insertOrdered(wroot,cf);
  }
  if(ranges.length){
    let dvs=kid(wroot,'dataValidations');if(!dvs){dvs=E(sx,'dataValidations',{count:'0'});insertOrdered(wroot,dvs)}
    const dv=E(sx,'dataValidation',{type:'list',allowBlank:'1',showErrorMessage:'1',errorTitle:'Status',error:'Use DONE, ONGOING or NOT DONE',sqref:ranges.map(r=>r.ref).join(' ')});
    const f1=E(sx,'formula1');f1.textContent='"DONE,ONGOING,NOT DONE"';dv.appendChild(f1);dvs.appendChild(dv);dvs.setAttribute('count',String(dvs.children.length));
  }
  zip.file(path,serXml(sx));zip.file('xl/styles.xml',serXml(sy));
  return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
}
function outName(){const base=doc.fileName.replace(/\.xlsx$/i,'').replace(/\s*-\s*Status$/i,'');return base+' - Status.xlsx'}
/* ---------- export: reminder first, then the file ---------- */
$('#btnExport').addEventListener('click',()=>{
  if(!doc)return;
  const c=counts();const open=openConcerns().length;
  openView('exportCheck',`<h3>Before you export</h3>
    <p><strong>Did you update the concern list?</strong> ${open?`There ${open===1?'is':'are'} <strong>${open}</strong> open ${open===1?'item':'items'}; ${open===1?'it prints':'they print'} in red under the DABS.`:'It is empty, so nothing will print under the DABS.'}</p>
    <p><strong>Headcount:</strong> ${cur&&cur.headcount?'added, it prints under the report.':'not added for tonight. Add it from Menu → Headcount if it should be in the report.'}</p>
    ${c.unset?`<p><strong>${c.unset}</strong> ${c.unset===1?'activity has':'activities have'} not been updated and will be exported as NOT DONE.</p>`:''}
    <div class="grid2"><button class="btn alt" type="button" id="exCn">Open concern list</button><button class="btn" type="button" id="exGo">Export Excel</button></div>
    <button class="ghost" type="button" id="exNo">Cancel</button>`);
  $('#exNo').onclick=closeSheet;$('#exCn').onclick=openConcernsView;$('#exGo').onclick=()=>{closeSheet();doExport()};
});
async function doExport(){
  let out;try{out=await buildXlsx()}catch(err){openSheet(`<h3>Export failed</h3><p class="err">${esc(err.message)}</p><button class="btn" type="button" id="cOk">OK</button>`);$('#cOk').onclick=closeSheet;return}
  window.__lastExport=out;
  deliverFile(outName(),out,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','Excel ready');
}
function saveToPhone(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();
  setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},4000)}
function deliverFile(name,u8,mime,heading,back){
  const blob=new Blob([u8],{type:mime});const file=new File([blob],name,{type:mime});
  const canShareFile=!!(navigator.share&&navigator.canShare&&navigator.canShare({files:[file]}));
  window.__lastFile={name,size:u8.length};
  openView('file',`<h3>${esc(heading)}</h3><p>${esc(name)}</p>
    <div class="grid2"><button class="btn alt" type="button" id="xShare"${canShareFile?'':' hidden'}>Share file</button><button class="btn" type="button" id="xSave">Save to phone</button></div>
    <p class="nc" id="xMsg"></p>
    <button class="ghost" type="button" id="xClose">${back?'Back':'Close'}</button>`);
  $('#xClose').onclick=()=>back?back():closeSheet();
  $('#xSave').onclick=()=>{saveToPhone(blob,name);toast('Saved to Downloads')};
  $('#xShare').onclick=async()=>{
    try{await navigator.share({files:[file],title:name})}
    catch(e){if(e&&e.name==='AbortError')return;   // the person closed the share menu
      saveToPhone(blob,name);
      $('#xMsg').textContent='This phone would not share the file directly, so it was saved to Downloads. Attach it from there in WhatsApp or Outlook.';
      toast('Saved to Downloads')}};
}

/* ---------- archive ---------- */
let installPrompt=null;
window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();installPrompt=e});
const standalone=()=>matchMedia('(display-mode: standalone)').matches||navigator.standalone===true;
function miniBar(sm){if(!sm||!sm.total)return '';const p=n=>(n/sm.total*100)+'%';
  return `<div class="bar sm"><span style="width:${p(sm.DONE)};background:var(--ok)"></span><span style="width:${p(sm.ONGOING)};background:var(--go)"></span><span style="width:${p(sm['NOT DONE'])};background:var(--no)"></span></div>`}
/* ---------- every night's Excel report in a date range, zipped ---------- */
let bulkFrom='',bulkTo='',bulkBusy=false;
async function bulkDownload(from,to){
  if(bulkBusy)return;const msg=t=>{const m=$('#bkMsg');if(m)m.textContent=t};
  if(!from||!to||from>to){msg('Pick a start date before the end date.');return}
  if(dirty.size){msg('Your last change is still being saved. Try again in a few seconds.');return}
  bulkFrom=from;bulkTo=to;bulkBusy=true;const btn=$('#bkGo');if(btn)btn.disabled=true;
  const keep={bytes,doc,added,st,cur,base:{...base}};
  try{
    const oldest=allNights().reduce((m,n)=>{const k=nightDateKey(n)||'';return k&&k<m?k:m},'9999');
    if(from<oldest&&!olderNights.length){msg('Loading older nights…');await loadOlderNights()}
    const list=allNights().filter(n=>{const k=nightDateKey(n);return k&&k>=from&&k<=to}).sort((a,b)=>nightDateKey(a).localeCompare(nightDateKey(b)));
    if(!list.length){msg('No nights between these dates.');return}
    const zip=new JSZip();const used=new Set();let done=0;const failed=[];
    for(const n of list){
      msg(`Making ${n.label} (${done+1} of ${list.length})…`);
      try{
        const f=await db.doc(P('files')+'/'+(n.fileId||n.id)).get();if(!f.exists)throw new Error('file missing');
        const u8=b64dec(f.data().b64);const d=await parseDabs(u8,n.fileName);
        const its=await db.collection(P('nights')+'/'+n.id+'/items').get();
        // build this night's report with its own data, then put tonight's back
        bytes=u8;doc=d;added=[];st={};for(const k in base)delete base[k];cur=n;
        for(const x of its.docs)applyItemDoc(x.id,x.data()||{});initState();
        concernsAt=(n.loadedAt||0)+16*3600e3;
        const out=await buildXlsx();
        let name=nightDateKey(n)+' - '+outName();while(used.has(name))name=name.replace(/\.xlsx$/,' (2).xlsx');used.add(name);
        zip.file(name,out);done++;
      }catch(e){failed.push(n.label)}
      finally{concernsAt=null;bytes=keep.bytes;doc=keep.doc;added=keep.added;st=keep.st;cur=keep.cur;for(const k in base)delete base[k];Object.assign(base,keep.base)}
    }
    if(!done){msg('Could not make any report'+(failed.length?' ('+failed.join(', ')+')':'')+'.');return}
    const z=await zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
    msg(`${done} report${done===1?'':'s'} ready`+(failed.length?` · not made: ${failed.join(', ')}`:''));
    if(keep.cur){try{await openNight(keep.cur)}catch(e){}}   // pick up anything the team changed meanwhile
    deliverFile(`DABS reports ${from} to ${to}.zip`,z,'application/zip',`${done} Excel report${done===1?'':'s'} (${keyLabel(from)} – ${keyLabel(to)})`,openArchive);
  }catch(e){msg('Stopped ('+(e.code||e.message||'error')+').')}
  finally{bulkBusy=false;const b=$('#bkGo');if(b)b.disabled=false}
}
function openArchive(){
  const list=byDate();
  const dk=d=>d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
  const to=tonightKey(Date.now()),fr=dk(new Date(Date.now()-29*864e5));
  openView('archive',`<h3>Archive</h3>
    <div class="bulk"><strong>Bulk download</strong><span class="nc">Every night's Excel report in the range, in one zip file.</span>
      <div class="grid2"><label for="bkFrom">From<input type="date" id="bkFrom" value="${bulkFrom||fr}"></label><label for="bkTo">To<input type="date" id="bkTo" value="${bulkTo||to}"></label></div>
      <button class="btn" type="button" id="bkGo">Bulk download</button><p class="nc" id="bkMsg"></p></div>
    <p>${list.length} ${list.length===1?'night':'nights'} shown${olderNights.length?'':' (the last '+NIGHTS_ON_OPEN+')'}.</p>
    <div class="nights">${list.map(n=>{const sm=n.summary;const isCur=cur&&n.id===cur.id;
      return `<div class="night${isCur?' cur':''}" id="nt-${n.id}">
        <div class="nl"><div class="nt"><strong>${esc(n.label||'—')}</strong>${isCur?'<span class="badge">On screen</span>':''}</div>
          <span class="nf">${esc(n.fileName)}</span>${miniBar(sm)}
          <span class="nc">${sm?`DONE ${sm.DONE} · ONGOING ${sm.ONGOING} · NOT DONE ${sm['NOT DONE']}${sm.unset?` · Not updated ${sm.unset}`:''}`:'Not started'}</span>
          ${n.createdByName?`<span class="nc">Loaded by ${esc(n.createdByName)} · ${esc(fmtDT(n.loadedAt))}</span>`:''}
          ${n.replacedByName?`<span class="nc">Replaced by ${esc(n.replacedByName)} · ${esc(fmtDT(n.replacedAt))}</span>`:''}</div>
        <div class="nb">${isCur?'':`<button class="btn alt" type="button" data-arch="open" data-n="${n.id}">Open</button>`}
          ${isAdmin?`<button class="link danger" type="button" data-arch="del" data-n="${n.id}">Delete</button>`:''}</div></div>`}).join('')}</div>
    ${olderNights.length?'':`<button class="btn alt" type="button" id="arOlder">Show older nights</button>`}
    <button class="ghost" type="button" id="arClose">Close</button>`);
  $('#arClose').onclick=closeSheet;
  $('#bkGo').onclick=()=>bulkDownload($('#bkFrom').value,$('#bkTo').value);
  const ol=$('#arOlder');if(ol)ol.onclick=async()=>{ol.disabled=true;ol.textContent='Loading…';try{await loadOlderNights();openArchive()}catch(e){toast('Could not load ('+(e.code||'error')+')');ol.disabled=false}};
  $('#panel').onclick=async e=>{const b=e.target.closest('[data-arch]');if(!b)return;const n=allNights().find(x=>x.id===b.dataset.n);if(!n)return;
    if(b.dataset.arch==='open'){try{closeSheet();await openNight(n);window.scrollTo(0,0);toast('Opened '+n.label)}catch(err){toast(err.message)}}
    else if(b.dataset.arch==='del'){
      const row=$('#nt-'+n.id);row.innerHTML=`<div class="nl"><strong>Delete ${esc(n.label)} for everyone?</strong><span class="nf">Its statuses, notes and added activities are removed for the whole team.</span></div>
        <div class="nb"><button class="btn alt" type="button" data-arch="keep" data-n="${n.id}">Keep</button><button class="btn danger" type="button" data-arch="really" data-n="${n.id}">Delete</button></div>`}
    else if(b.dataset.arch==='keep'){openArchive()}
    else if(b.dataset.arch==='really'){
      if(!navigator.onLine){toast('Deleting a night needs signal');return}
      b.disabled=true;b.textContent='Deleting…';
      try{const its=await db.collection(P('nights')+'/'+n.id+'/items').get();
        for(const d of its.docs)await db.doc(P('nights')+'/'+n.id+'/items/'+d.id).delete();
        await db.doc(P('files')+'/'+(n.fileId||n.id)).delete();
        const key=nightDateKey(n);if(key){const l=await db.doc(P('dates')+'/'+key).get();if(l.exists&&l.data().nightId===n.id)await db.doc(P('dates')+'/'+key).delete()}
        const hm=db.doc(P('tagHist')+'/'+monthKey(n.loadedAt));const h=await hm.get();
        if(h.exists){const ns=Object.assign({},(h.data()||{}).nights||{});if(ns[n.id]){delete ns[n.id];await hm.set({nights:ns})}}
        tagHist.delete(n.id);olderNights=olderNights.filter(x=>x.id!==n.id);
        await db.doc(P('nights')+'/'+n.id).delete();toast('Night deleted');openArchive()}
      catch(err){toast('Delete failed ('+(err.code||'error')+')');openArchive()}}
  };
}

/* ---------- team approvals (admins) ---------- */
let unsubTeam=null;
const ROLES=[['viewer','Viewer'],['contributor','Contributor'],['admin','Admin']];
function openTeam(){
  openView('team',`<h3>Team & approvals</h3>
    <p>New people appear here after they create an account in the app. <strong>Contributors</strong> mark jobs, add activities and concerns. <strong>Viewers</strong> only read. <strong>Admins</strong> have all your rights: approve people, delete nights, replace a DABS, change settings and the people list.</p>
    <div id="teamList" class="nights"><p class="loading">Loading…</p></div>
    <button class="ghost" type="button" id="tmClose">Close</button>`);
  const stop=()=>{if(unsubTeam)unsubTeam();unsubTeam=null};
  $('#tmClose').onclick=()=>{stop();closeSheet()};
  stop();
  unsubTeam=db.collection(P('members')).onSnapshot(snap=>{
    const el=$('#teamList');if(!el||sheetView!=='team'){stop();return}
    const order={pending:0,contributor:1,admin:1,viewer:1,removed:2};
    const ms=snap.docs.map(d=>Object.assign({uid:d.id},d.data())).sort((a,b)=>(order[a.role]??1)-(order[b.role]??1)||String(a.name||a.email).localeCompare(String(b.name||b.email)));
    el.innerHTML=ms.length?ms.map(m=>`<div class="night" id="tm-${m.uid}"><div class="nl"><div class="nt"><strong>${esc(m.name||m.email)}</strong>${m.role==='pending'?'<span class="badge">Waiting</span>':''}${m.role==='removed'?'<span class="nc">Removed</span>':''}</div><span class="nf">${esc(m.email)}</span></div>
      <div class="nb">${m.role==='pending'?`<button class="btn" type="button" data-tm="approve" data-u="${m.uid}">Approve</button><button class="link danger" type="button" data-tm="remove" data-u="${m.uid}">Reject</button>`
        :m.role==='removed'?`<button class="btn alt" type="button" data-tm="restore" data-u="${m.uid}">Restore</button>`
        :`<select data-tm="role" data-u="${m.uid}" aria-label="Role for ${esc(m.name||m.email)}">${ROLES.map(([v,l])=>`<option value="${v}"${m.role===v?' selected':''}>${l}</option>`).join('')}</select><button class="link danger" type="button" data-tm="remove" data-u="${m.uid}">Remove</button>`}</div></div>`).join('')
      :'<p>No one has asked to join yet. Send your team the app link; when they create an account they appear here.</p>';
  },e=>{const el=$('#teamList');if(el)el.innerHTML=`<p class="err">Could not load the team (${esc(e.code||'error')}).</p>`});
  $('#panel').onclick=async e=>{const b=e.target.closest('button[data-tm]');if(!b)return;const u=b.dataset.u;
    const role={approve:'contributor',remove:'removed',restore:'viewer'}[b.dataset.tm];
    try{await db.doc(P('members')+'/'+u).update({role});toast({approve:'Approved as Contributor',remove:'Access removed',restore:'Restored as Viewer'}[b.dataset.tm])}
    catch(err){toast('Not changed ('+(err.code||'error')+')')}};
  $('#panel').onchange=async e=>{const s=e.target.closest('select[data-tm="role"]');if(!s)return;
    try{await db.doc(P('members')+'/'+s.dataset.u).update({role:s.value});toast('Role updated')}catch(err){toast('Not changed ('+(err.code||'error')+')')}};
}

/* ---------- sign in ---------- */
let fsDb=null,auth=null,unsubMember=null;
const AUTH_ERR={'auth/invalid-credential':'Email or password is wrong.','auth/wrong-password':'Email or password is wrong.','auth/user-not-found':'No account with this email. Create one first.',
  'auth/email-already-in-use':'An account with this email already exists. Sign in instead.','auth/weak-password':'Use a password of at least 6 characters.',
  'auth/invalid-email':'Check the email address.','auth/network-request-failed':'No signal. Signing in needs a connection the first time.',
  'auth/popup-closed-by-user':'Google sign-in was closed.','auth/popup-blocked':'The Google window was blocked. Use email and password instead.',
  'auth/too-many-requests':'Too many tries. Wait a few minutes and try again.','auth/operation-not-supported-in-this-environment':'Google sign-in does not work here. Use email and password.'};
const authMsg=e=>AUTH_ERR[e&&e.code]||('Something went wrong ('+((e&&e.code)||'error')+').');
function screen(html){doc=null;cur=null;renderTop();$('#banner').innerHTML='';$('#main').innerHTML=html}
function showAuth(mode){
  const create=mode==='create';
  screen(`<section class="empty auth"><h2>${create?'Create your account':'Sign in'}</h2>
    <p>${create?'After you create it, the night shift lead approves you. Then you can mark jobs from your phone.':'Night shift DABS for the Turbine Building piping team.'}</p>
    <form id="authForm" class="authform" novalidate>
      ${create?'<label for="auName">Your name<input id="auName" autocomplete="name" placeholder="e.g. Lee Shepherd"></label>':''}
      <label for="auEmail">Email<input id="auEmail" type="email" autocomplete="email" inputmode="email"></label>
      <label for="auPass">Password<input id="auPass" type="password" autocomplete="${create?'new-password':'current-password'}" minlength="6"></label>
      <p class="err" id="auErr" hidden></p>
      <button class="btn" type="submit">${create?'Create account':'Sign in'}</button>
      <button class="link" type="button" id="auSwitch">${create?'I already have an account':'New here? Create an account'}</button>
      ${create?'':'<button class="link" type="button" id="auForgot">Forgot password</button>'}
      <div class="or"><span>or</span></div>
      <button class="btn alt" type="button" id="auGoogle">Continue with Google</button>
    </form></section>`);
  const err=m=>{const p=$('#auErr');p.textContent=m;p.hidden=false};
  $('#auSwitch').onclick=()=>showAuth(create?'signin':'create');
  const fg=$('#auForgot');if(fg)fg.onclick=async()=>{const em=$('#auEmail').value.trim();if(!em){err('Enter your email first, then tap Forgot password.');return}
    try{await sendPasswordResetEmail(auth,em);toast('Password reset email sent to '+em)}catch(e){err(authMsg(e))}};
  $('#auGoogle').onclick=async()=>{try{await signInWithPopup(auth,new GoogleAuthProvider())}catch(e){err(authMsg(e))}};
  $('#authForm').onsubmit=async e=>{e.preventDefault();
    const em=$('#auEmail').value.trim(),pw=$('#auPass').value;const nm=create?$('#auName').value.trim():'';
    if(create&&!nm){err('Enter your name so the team knows who updated a job.');return}
    if(!em||!pw){err('Enter your email and password.');return}
    const btn=e.submitter||$('#authForm .btn');btn.disabled=true;
    try{
      if(create){const c=await createUserWithEmailAndPassword(auth,em,pw);await updateProfile(c.user,{displayName:nm});
        try{await sendEmailVerification(c.user)}catch(_){}
        authUser=c.user;startMember(c.user)}
      else await signInWithEmailAndPassword(auth,em,pw);
    }catch(x){err(authMsg(x));btn.disabled=false}};
}
function showWaiting(){
  screen(`<section class="empty"><h2>Waiting for approval</h2>
    <p>Your account <strong>${esc(authUser&&authUser.email||'')}</strong> has been sent to the night shift lead. The DABS opens here as soon as you are approved; you can keep this screen open.</p>
    <button class="btn alt" type="button" id="wOut">Sign out</button></section>`);
  $('#wOut').onclick=fbSignOut;
}
function showVerify(u){
  screen(`<section class="empty"><h2>Verify your email</h2>
    <p>This account manages the team, so the email must be confirmed first. Open the link sent to <strong>${esc(u.email)}</strong>, then come back.</p>
    <div class="grid2"><button class="btn alt" type="button" id="vSend">Send the email again</button><button class="btn" type="button" id="vDone">I've verified</button></div>
    <button class="link" type="button" id="vOut">Sign out</button></section>`);
  $('#vSend').onclick=async()=>{try{await sendEmailVerification(u);toast('Email sent')}catch(e){toast(authMsg(e))}};
  $('#vDone').onclick=async()=>{try{await u.reload();await u.getIdToken(true)}catch(e){}if(auth.currentUser&&auth.currentUser.emailVerified)startMember(auth.currentUser);else toast('Not verified yet. Open the link in the email first.')};
  $('#vOut').onclick=fbSignOut;
}
async function fbSignOut(){if(unsubMember){unsubMember();unsubMember=null}if(unsubTeam){unsubTeam();unsubTeam=null}stopListening();closeSheet();try{await signOut(auth)}catch(e){}}
function subscribeAll(){subscribeSettings();subscribePeople();subscribeConcerns();subscribeTagHist();subscribeNights()}
let lastRole=null;
function startMember(u){
  if(unsubMember){unsubMember();unsubMember=null}
  const owner=[].concat(OWNER_EMAIL||[]).map(x=>String(x).toLowerCase()).includes((u.email||'').toLowerCase());
  if(owner&&!u.emailVerified){showVerify(u);return}
  const r=fdoc(fsDb,P('members')+'/'+u.uid);
  unsubMember=fsnap(r,async s=>{
    let role=owner?'admin':(s.exists()?s.data().role:null);
    if(!s.exists()&&!owner){role='pending';
      setDoc(r,{email:u.email||'',name:myName(),role:'pending',requestedAt:Date.now()}).catch(()=>{})}
    else if(s.exists()&&!owner&&myName()&&s.data().name!==myName())updateDoc(r,{name:myName()}).catch(()=>{});
    if(!role||role==='pending'||role==='removed'){canWrite=false;isAdmin=false;stopListening();showWaiting();return}
    canWrite=role==='contributor'||role==='admin';isAdmin=role==='admin';
    document.documentElement.classList.toggle('ro',!canWrite);
    if(!prepBy)prepBy=myName();
    updateSync();
    if(!unsubNights){setSync('load');renderAll();subscribeAll()}
    else if(role!==lastRole){renderAllSoon();updateSync()}   // only a change of access needs a redraw
    lastRole=role;
  },()=>{showWaiting()});
}

/* ---------- boot ---------- */
(()=>{
  loadLocal();prepBy=meta.prepBy||'';
  if(ENV!=='live'){document.documentElement.classList.add('env-test');const tb=$('#testBar');if(tb)tb.hidden=false}
  renderAll();
  if(!firebaseConfig||!firebaseConfig.apiKey||/PASTE/.test(firebaseConfig.apiKey)){
    screen(`<section class="empty"><h2>Almost ready</h2><p>Paste your Firebase settings into <strong>firebase-config.js</strong> and upload it again. The setup guide shows where to find them.</p></section>`);return}
  const app=initializeApp(firebaseConfig);
  try{fsDb=initializeFirestore(app,{localCache:persistentLocalCache({tabManager:persistentMultipleTabManager()})})}
  catch(e){fsDb=initializeFirestore(app,{})}
  auth=getAuth(app);
  const wrap=s=>({id:s.id,exists:s.exists(),data:()=>s.data(),metadata:s.metadata});
  const mkDoc=p=>{const r=fdoc(fsDb,p);return {id:r.id,path:p,get:async()=>wrap(await getDoc(r)),set:d=>setDoc(r,d),merge:d=>setDoc(r,d,{merge:true}),
    create:d=>setDoc(r,d),   // the database rules refuse it when the document already exists
    update:d=>updateDoc(r,d),delete:()=>deleteDoc(r),
    onSnapshot:(n,e,m)=>fsnap(r,{includeMetadataChanges:!!m},s=>n(wrap(s)),e)}};
  const mkQ=(p,cons)=>{const q=()=>cons.length?fquery(fcol(fsDb,p),...cons):fcol(fsDb,p);return {
    orderBy:(f,d)=>mkQ(p,[...cons,forder(f,d||'asc')]),limit:n=>mkQ(p,[...cons,flimit(n)]),
    get:async()=>{const s=await getDocs(q());return {docs:s.docs.map(wrap),size:s.size,empty:s.empty}},
    onSnapshot:(n,e,m)=>fsnap(q(),{includeMetadataChanges:!!m},s=>n({docs:s.docs.map(wrap),size:s.size,empty:s.empty,metadata:s.metadata,
      docChanges:()=>s.docChanges().map(c=>({type:c.type,doc:wrap(c.doc)}))}),e)}};
  db={doc:mkDoc,collection:p=>mkQ(p,[])};
  setSync('load');
  onAuthStateChanged(auth,u=>{
    authUser=u;
    if(!u){if(unsubMember){unsubMember();unsubMember=null}stopListening();canWrite=false;isAdmin=false;showAuth('signin');return}
    startMember(u);
  });
})();
