/* 5e-kit — shared engine for 5e.Tool modules (Prey Ar Primary School)
 * Data entry (lists / forms / records), local storage, calculations,
 * A4 document layout from a block model, and export to PDF / Word / Excel / print.
 */
(function(){
'use strict';
const K={};window.Kit=K;
/* ---------- helpers ---------- */
const $=id=>document.getElementById(id);K.$=$;
const KD='០១២៣៤៥៦៧៨៩';const kh=n=>String(n??'').replace(/\d/g,d=>KD[d]);K.kh=kh;
const unkh=s=>String(s??'').replace(/[០-៩]/g,c=>KD.indexOf(c));K.unkh=unkh;
const KM=['មករា','កុម្ភៈ','មីនា','មេសា','ឧសភា','មិថុនា','កក្កដា','សីហា','កញ្ញា','តុលា','វិច្ឆិកា','ធ្នូ'];K.KM=KM;
K.WD=['អាទិត្យ','ចន្ទ','អង្គារ','ពុធ','ព្រហស្បតិ៍','សុក្រ','សៅរ៍'];
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));K.esc=esc;
const uid=()=>Math.random().toString(36).slice(2,9);K.uid=uid;
const pad=n=>String(n).padStart(2,'0');K.pad=pad;
K.num=v=>{v=unkh(v).replace(/[^\d.\-]/g,'');return v===''||isNaN(+v)?null:+v};
K.pct=(a,b,d=0)=>b?kh((a*100/b).toFixed(d))+'%':'—';
K.fmtD=iso=>{if(!iso)return '';const [y,m,d]=String(iso).split('-');return d&&m?d+'/'+m+'/'+y:iso};
K.dateKh=iso=>{if(!iso)return '';const [y,m,d]=iso.split('-');return 'ថ្ងៃទី'+kh(+d)+' ខែ'+KM[+m-1]+' ឆ្នាំ'+kh(y)};
K.age=(dob,at)=>{if(!dob)return null;const b=new Date(dob+'T00:00:00'),a=at?new Date(at+'T00:00:00'):new Date();if(isNaN(b))return null;let y=a.getFullYear()-b.getFullYear();if(a.getMonth()<b.getMonth()||(a.getMonth()===b.getMonth()&&a.getDate()<b.getDate()))y--;return y};
let tt;K.toast=(m,ms=2600)=>{const t=$('toast');t.textContent=m;t.classList.add('show');clearTimeout(tt);tt=setTimeout(()=>t.classList.remove('show'),ms)};
K.busy=(on,txt)=>{$('busy').classList.toggle('on',!!on);if(txt)$('busyT').textContent=txt};
K.download=(blob,name)=>{const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1500)};
const safeName=s=>String(s).replace(/[^\p{L}\p{M}\p{N}_\-]/gu,'');K.safeName=safeName;
K.isF=s=>/^(ស|ស្រី|F|f|1)$/.test(String(s??'').trim());
const KMN=['មករា','កុម្ភៈ','មីនា','មេសា','ឧសភា','មិថុនា','កក្កដា','សីហា','កញ្ញា','តុលា','វិច្ឆិកា','ធ្នូ'],ENM=['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
K.parseDate=(v)=>{ // Date | Excel serial | 'dd/mm/yyyy' | ISO | '១៤ សីហា ២០១៤' -> ISO
  if(v==null||v==='')return '';if(v instanceof Date&&!isNaN(v))return v.getUTCFullYear()+'-'+pad(v.getUTCMonth()+1)+'-'+pad(v.getUTCDate());
  if(typeof v==='number'&&v>3000&&v<80000){const d=new Date(Math.round((v-25569)*864e5));return d.getUTCFullYear()+'-'+pad(d.getUTCMonth()+1)+'-'+pad(d.getUTCDate())}
  let s=unkh(v).trim().replace(/\s*([\/\-.])\s*/g,'$1');let m=s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);if(m)return m[1]+'-'+pad(m[2])+'-'+pad(m[3]);
  m=s.match(/^(\d{1,2})\D(\d{1,2})\D(\d{2,4})(\s|$)/);if(m){let d=+m[1],mo=+m[2];if(mo>12&&d<=12)[d,mo]=[mo,d];if(mo<1||mo>12||d<1||d>31)return '';const y=+m[3]<100?(+m[3]>40?1900:2000)+ +m[3]:+m[3];return y+'-'+pad(mo)+'-'+pad(d)}
  if(/^\d{5}(\.\d+)?$/.test(s))return K.parseDate(+s);
  const low=s.toLowerCase();let mi=KMN.findIndex(x=>s.includes(x));if(mi<0)mi=ENM.findIndex(x=>low.includes(x));
  if(mi>=0){const nums=s.match(/\d+/g)||[];const y=nums.find(x=>x.length===4),d=nums.find(x=>x.length<=2);if(y&&d)return y+'-'+pad(mi+1)+'-'+pad(+d)}
  return ''};
K.cellText=v=>{if(v==null)return '';if(v instanceof Date)return v;if(typeof v==='object'){if(v.richText)return v.richText.map(t=>t.text).join('');if(v.text!=null)return String(v.text);if(v.result!=null)return v.result;return ''}return v};

/* ---------- fonts ---------- */
K.FONT={m:{css:"'Khmer OS Muol Light','Moul',serif",dx:'Khmer OS Muol Light'},b:{css:"'Khmer OS Battambang','Battambang',sans-serif",dx:'Khmer OS Battambang'},
  s:{css:"'Khmer OS Siemreap','Siemreap',sans-serif",dx:'Khmer OS Siemreap'},c:{css:"'Khmer OS Content','Content','Battambang',sans-serif",dx:'Khmer OS Content'},
  k:{css:"'Kantumruy Pro','Battambang',sans-serif",dx:'Khmer OS Battambang'}};
const FC=f=>(K.FONT[f]||K.FONT.b).css,FD=f=>(K.FONT[f]||K.FONT.b).dx;

/* ---------- common info ---------- */
K.INFO={school:'ឈ្មោះសាលា',office:'ការិយាល័យអប់រំ',cluster:'កម្រងសាលា',cls:'ថ្នាក់ (ឧ. ទី៤(ក))',year:'ឆ្នាំសិក្សា (ឧ. ២០២៥-២០២៦)',tot:'សិស្សសរុប',fem:'សិស្សស្រី',
  tn:'ឈ្មោះគ្រូ',tt:'តួនាទីគ្រូ (ហត្ថលេខា)',pn:'ឈ្មោះនាយក',pt:'ខាងឆ្វេង បន្ទាត់ទី១',pt2:'ខាងឆ្វេង បន្ទាត់ទី២',place:'ទីកន្លែង',lunar:'ថ្ងៃខែចន្ទគតិ',date:'ថ្ងៃចុះហត្ថលេខា'};
K.DEF_INFO={school:'សាលាបឋមសិក្សាព្រៃអារ',office:'ការិយាល័យអប់រំ យុវជន និងកីឡា នៃរដ្ឋបាលស្រុកសំរោង',cluster:'កម្រងបទុមសុរិយា',cls:'ទី៤(ក)',year:'២០២៥-២០២៦',tot:36,fem:20,
  tn:'ញ៉ឹក ដានី',tt:'គ្រូប្រចាំថ្នាក់',pn:'',pt:'បានឃើញ និងឯកភាព',pt2:'នាយកសាលា',place:'ព្រៃអារ',lunar:'',date:''};
K.dateLine=(I,iso)=>{iso=iso??I.date;if(!iso)return (I.place||'')+' ថ្ងៃទី........ ខែ............ ឆ្នាំ............';return (I.place||'')+' '+K.dateKh(iso)};
K.y0=I=>+((unkh(I.year).match(/20\d\d/)||[new Date().getFullYear()])[0]);
K.monthsAY=[11,12,1,2,3,4,5,6,7,8,9,10];

/* ---------- smart student-list detection (name / sex / DOB) ---------- */
const SEXF=/^(ស|ស្រី|f|female|girl|1|នារី|កុមារី)$/i,SEXM=/^(ប|ប្រុស|m|male|boy|0|កុមារ)$/i;
K.sexOf=v=>{v=String(v??'').trim();if(SEXF.test(v))return 'ស';if(SEXM.test(v))return 'ប';return ''};
const isSexV=v=>{v=String(v??'').trim();return v!==''&&(SEXF.test(v)||SEXM.test(v))};
const dobOK=v=>{const d=K.parseDate(v);if(!d)return '';const y=+d.slice(0,4);return y>=1995&&y<=new Date().getFullYear()-2?d:''};
const hasLetters=v=>/[ក-៿A-Za-z]{2,}/.test(String(v??''));
K.matrixFromSheet=ws=>{const M=[];const R=Math.min(ws.rowCount,3000),Cn=Math.min(ws.columnCount,60);for(let r=1;r<=R;r++){const row=[];for(let j=1;j<=Cn;j++){let v=K.cellText(ws.getCell(r,j).value);row.push(v)}M.push(row)}return M};
K.matrixFromText=t=>String(t||'').split(/\r?\n/).filter(l=>l.trim()).map(l=>l.includes('\t')?l.split('\t'):l.split(/\s{2,}|,|;/));
K.detectRoster=M=>{const nr=M.length,nc=Math.max(0,...M.map(r=>r.length));const T=(r,j)=>String((M[r]||[])[j]??'').replace(/\s+/g,' ').trim();const low=(r,j)=>T(r,j).toLowerCase();
  const BAD=/សាលា|school|ឪពុក|ម្ដាយ|ម្តាយ|អាណាព្យាបាល|guardian|father|mother|parent|គ្រូ|teacher|ឡាតាំង|latin|english|អង់គ្លេស|ភូមិ|village|ឃុំ|address|អាសយដ្ឋាន|មុខរបរ/i;
  // ---- 1) header row (may span two rows)
  let best=null;for(let r=0;r<Math.min(nr,40);r++){const col={};let filled=0;for(let j=0;j<nc;j++)if(T(r,j))filled++;if(filled<2)continue;const txt=j=>(low(r,j)+' '+(r+1<nr&&!hasLetters(T(r+2,j))?'':'')).trim();
    for(let j=0;j<nc;j++){const t=low(r,j),t2=r+1<nr?low(r+1,j):'';const h=t||t2;if(!h||h.length>60)continue;
      if(/កំណើត|birth|dob|ថ្ងៃខែឆ្នាំ\s*កើត/.test(h)){if(col.d==null)col.d=j;continue}
      if(/^ភេទ|sex|gender|^ភេទ/.test(h)){if(col.s==null)col.s=j;continue}
      if(BAD.test(h))continue;
      if(/^នាម$|^នាមខ្លួន|given|first ?name/.test(h)){col.g2=j;continue}
      if(/ឈ្មោះ|គោត្តនាម|នាមត្រកូល|name|surname|សិស្ស/.test(h)&&col.n==null){col.n=j;continue}
      if(/^ថ្នាក់|grade/.test(h)&&col.g==null){col.g=j;continue}if(/បន្ទប់|^class$|room/.test(h)&&col.r==null){col.r=j;continue}}
    const sc=(col.n!=null?3:0)+(col.s!=null?2:0)+(col.d!=null?2:0);if(col.n!=null&&sc>=3&&(!best||sc>best.sc))best={r,col,sc}}
  // ---- 2) content-based fill-in for missing columns
  let start=best?best.r+1:0;if(best&&start<nr){let hdrish=0,vals=0;for(let j=0;j<nc;j++){const t=T(start,j);if(!t)continue;if(isSexV(t)||dobOK(t)||/^[\d០-៩]+$/.test(t))vals++;else if(/ឈ្មោះ|នាម|ភេទ|កំណើត|name|sex|birth|ថ្ងៃ|ខែ|ឆ្នាំ/i.test(t))hdrish++}if(hdrish&&!vals)start++}const data=[];for(let r=start;r<nr;r++)data.push(r);
  const colStat=j=>{let ne=0,sx=0,dt=0,tx=0,len=0;data.forEach(r=>{const v=(M[r]||[])[j];const t=T(r,j);if(!t&&!(v instanceof Date))return;ne++;if(isSexV(t))sx++;else if(dobOK(v instanceof Date?v:(typeof v==='number'?v:t)))dt++;else if(hasLetters(t)&&!/^\d/.test(t)){tx++;len+=t.length}});return {ne,sx,dt,tx,avg:tx?len/tx:0}};
  const col=best?{...best.col}:{};const stats=[];for(let j=0;j<nc;j++)stats[j]=colStat(j);
  const used=()=>Object.values(col);
  if(col.s==null){let b=-1,bv=0;stats.forEach((st,j)=>{if(used().includes(j))return;const f=st.ne?st.sx/st.ne:0;if(st.ne>=2&&f>=0.6&&st.sx>bv){bv=st.sx;b=j}});if(b>=0)col.s=b}
  if(col.d==null){let b=-1,bv=0;stats.forEach((st,j)=>{if(used().includes(j))return;const f=st.ne?st.dt/st.ne:0;if(st.ne>=2&&f>=0.6&&st.dt>bv){bv=st.dt;b=j}});if(b>=0)col.d=b}
  if(col.n==null){let b=-1,bv=0;stats.forEach((st,j)=>{if(used().includes(j))return;const score=st.tx*(st.avg>=4?1:0.3)*(/[ក-៿]/.test(data.map(r=>T(r,j)).join(''))?1.5:1);if(st.tx>=2&&score>bv){bv=score;b=j}});if(b>=0)col.n=b}
  if(col.n==null)return null;
  // ---- 3) rows
  const out=[];const seen=new Set();data.forEach(r=>{let n=T(r,col.n);if(col.g2!=null&&T(r,col.g2))n=(n+' '+T(r,col.g2)).trim();if(!n||!hasLetters(n))return;
    if(/^(ល\.?រ|no\.?|ឈ្មោះ|គោត្តនាម|នាមត្រកូល|name|សរុប|total|ស្រី|ប្រុស|បញ្ឈប់|សម្គាល់|ភេទ)/i.test(n)||n.length>60)return;
    let s=col.s!=null?K.sexOf(T(r,col.s)):'';const pre=n.match(/^(កុមារី|កុមារ|កញ្ញា|ស្រី|លោកស្រី|លោក|អ្នកនាង)\s*/);if(pre){if(!s)s=/កុមារី|កញ្ញា|ស្រី|អ្នកនាង/.test(pre[1])?'ស':'ប';n=n.slice(pre[0].length).trim()}
    const rawD=col.d!=null?(M[r]||[])[col.d]:'';const dob=col.d!=null?(K.parseDate(rawD instanceof Date||typeof rawD==='number'?rawD:T(r,col.d))):'';
    if((col.s!=null||col.d!=null)&&!s&&!dob){let num=false;for(let j=0;j<col.n;j++)if(/^[\d០-៩]+\.?$/.test(T(r,j)))num=true;if(!num||n.length>30)return}
    const key=n.replace(/\s+/g,'');if(seen.has(key))return;seen.add(key);
    out.push({n:n.replace(/\s+/g,' '),s,dob,g:col.g!=null?T(r,col.g):'',room:col.r!=null?T(r,col.r):''})});
  const L=j=>j==null?'—':'ជួរ '+(j<26?String.fromCharCode(65+j):'A'+String.fromCharCode(65+j-26));
  return {list:out,col,header:best?best.r+1:0,desc:'ឈ្មោះ៖ '+L(col.n)+(col.g2!=null?'+'+L(col.g2):'')+' • ភេទ៖ '+L(col.s)+' • ថ្ងៃកំណើត៖ '+L(col.d)}};
K.readRoster=async f=>{const name=(f.name||'').toLowerCase();let res=null;
  if(/\.(csv|txt|tsv)$/.test(name)){res=K.detectRoster(K.matrixFromText(await f.text()));if(res)res.sheet=f.name;return res}
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(await f.arrayBuffer());
  wb.worksheets.forEach(ws=>{const d=K.detectRoster(K.matrixFromSheet(ws));if(!d)return;const q=d.list.length+d.list.filter(x=>x.s).length+d.list.filter(x=>x.dob).length;if(!res||q>res.q){res={...d,q,sheet:ws.name}}});return res};
/* merge detected list into a list section; returns message */
K.mergeRoster=(c,S,det,mk)=>{const R=S.roster||{},nk=R.n||'n',sk=R.s||'s',dk=R.dob||(S.fields.some(f=>f.k==='dob')?'dob':null);let add=0,upd=0,noS=0,noD=0;const arr=c.data[S.k];
  det.list.forEach(p=>{const key=p.n.replace(/\s+/g,'');let r=arr.find(x=>String(x[nk]||'').replace(/\s+/g,'')===key);const isNew=!r;if(isNew){r=mk();r[nk]=p.n;arr.push(r);add++}else upd++;
    if(p.s&&sk)r[sk]=R.sexMap?R.sexMap(p.s):p.s;if(!p.s)noS++;if(dk){if(p.dob)r[dk]=p.dob;else noD++}
    if(isNew&&p.g&&S.fields.some(f=>f.k==='g'))r.g=p.g;if(isNew&&p.room&&S.fields.some(f=>f.k==='room'))r.room=p.room});
  return '📥 <b>'+(det.sheet?esc(det.sheet)+' • ':'')+det.desc+'</b><br>បន្ថែមថ្មី <b>'+kh(add)+'</b> នាក់ • ធ្វើបច្ចុប្បន្នភាព <b>'+kh(upd)+'</b> នាក់ (ស្រី '+kh(det.list.filter(x=>x.s==='ស').length)+')'+(noS?' • <span style="color:#b8322b">ខ្វះភេទ '+kh(noS)+'</span>':'')+(dk&&noD?' • <span style="color:#b8322b">ខ្វះថ្ងៃកំណើត '+kh(noD)+'</span>':'')};
/* ---------- roster from other modules ---------- */
K.roster=()=>{const cands=[];for(let i=0;i<localStorage.length;i++){const key=localStorage.key(i);if(!/^prey-ar-/.test(key)||(CFG&&key===CFG.key))continue;try{const B=JSON.parse(localStorage.getItem(key));const c=B&&B.classes&&(B.classes[B.cur]||Object.values(B.classes)[0]);if(!c)continue;
    if(c.students&&c.students.length)cands.push({cls:c.cls,list:c.students.map(s=>({n:s.n,s:s.s,dob:K.parseDate(s.dob||'')}))});
    if(c.data)Object.values(c.data).forEach(a=>{if(Array.isArray(a)&&a.length&&a.filter(x=>x&&x.n&&(x.s==='ប'||x.s==='ស')).length>=a.length*0.6)cands.push({cls:c.info&&c.info.cls,list:a.filter(x=>x.n).map(x=>({n:x.n,s:x.s,dob:x.dob||''}))})})}catch(e){}}
  if(!cands.length)return null;const cur=CFG&&C()&&C().info&&C().info.cls;cands.sort((a,b)=>((b.cls===cur)-(a.cls===cur))||(b.list.filter(x=>x.dob).length-a.list.filter(x=>x.dob).length)||(b.list.length-a.list.length));return cands[0]};

/* ======================================================================
   APP SHELL
   ====================================================================== */
let CFG,DB,tab='entry';
const C=()=>DB.classes[DB.cur];K.C=C;
function save(){$('saved').textContent='… កំពុងរក្សាទុក';clearTimeout(save.t);save.t=setTimeout(()=>{try{localStorage.setItem(CFG.key,JSON.stringify(DB));$('saved').textContent='✓ បានរក្សាទុក'}catch(e){$('saved').textContent='⚠ រក្សាទុកមិនបាន'}},300)}
K.save=save;
K.addClass=(o)=>{if(o&&o.data&&o.data.__demo)Object.keys(DB.classes).forEach(id=>{if(DB.classes[id].data&&DB.classes[id].data.__demo)delete DB.classes[id]});const c=ensure(newClass(o));DB.classes[c.id]=c;DB.cur=c.id;save();renderAll();return c};
function newClass(seed){const id='c'+uid();const s=seed||{};return {id,info:Object.assign({},K.DEF_INFO,CFG.info||{},s.info||{}),data:s.data||{}}}
function ensure(c){CFG.sections.forEach(S=>{if(c.data[S.k]==null)c.data[S.k]=S.t==='form'?{}:[];if(S.t==='form')S.fields.forEach(f=>{if(c.data[S.k][f.k]===undefined&&f.def!==undefined)c.data[S.k][f.k]=typeof f.def==='function'?f.def(c):f.def})});return c}

K.app=function(cfg){
  CFG=cfg;document.title=cfg.title+' | សាលាបឋមសិក្សាព្រៃអារ';
  try{DB=JSON.parse(localStorage.getItem(cfg.key))}catch(e){}
  if(!DB||!DB.classes||!Object.keys(DB.classes).length){const c=newClass(cfg.seed?cfg.seed():null);DB={v:1,cur:c.id,classes:{[c.id]:c},docsel:{}}}
  DB.docsel=DB.docsel||{};Object.values(DB.classes).forEach(ensure);
  shell();renderAll();
};
function shell(){
  const docs=CFG.docs.map(d=>`<label><input type="checkbox" data-doc="${d.id}" ${(DB.docsel[d.id]??d.on!==false)?'checked':''}>${esc(d.l)}</label>`).join('');
  const imp=(CFG.importers||[]).map((m,i)=>`<label class="btn" style="cursor:pointer">📥 ${esc(m.l)}<input type="file" data-imp="${i}" accept="${m.accept||'.xlsx'}" hidden></label>`).join('');
  document.body.insertAdjacentHTML('afterbegin',`
<header class="top"><div class="top-in"><a class="back" href="../index.html">← ទំព័រដើម</a>
 <div class="brand"><img src="../assets/icon-128.png" alt=""><div><h1>${esc(CFG.icon||'')} ${esc(CFG.title)}</h1><small id="subT"></small></div></div>
 <span class="saved" id="saved">✓ បានរក្សាទុក</span>
 <div class="xbar">
  <button class="xb x-xl" id="bXl"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M8 8l8 8M16 8l-8 8"/></svg>Excel</button>
  <button class="xb x-wd" id="bWd"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M7 8l2 8 3-6 3 6 2-8"/></svg>Word</button>
  <button class="xb x-pdf" id="bPdf"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/></svg>PDF</button>
  <button class="xb x-pr" id="bPr"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M6 9V3h12v6"/><rect x="3" y="9" width="18" height="8" rx="2"/><path d="M6 14h12v7H6z"/></svg>បោះពុម្ព</button>
 </div></div></header>
<div class="wrap">
 <section class="card ctx"><label class="fld">ថ្នាក់ / ឯកសារ<select id="cSel"></select></label><button class="btn" id="bNewCls">＋ ថ្មី</button><button class="btn" id="bDupCls" title="ចម្លងជាថ្នាក់ថ្មី">⧉ ចម្លង</button><span class="sp"></span>${imp}</section>
 <section class="card" style="padding:10px 14px;margin-top:10px"><div class="docsel"><b style="font-size:13px;color:var(--forest)">📄 ឯកសារសម្រាប់នាំចេញ៖</b>${docs}</div></section>
 <div class="stats" id="stats"></div>
 <nav class="tabs" id="tabs"><button data-t="entry" class="on">📝 បញ្ចូលទិន្នន័យ</button><button data-t="calc">📊 គណនា & សង្ខេប</button><button data-t="info">⚙️ ព័ត៌មានឯកសារ</button><button data-t="pv">👁️ មើលមុនបោះពុម្ព</button></nav>
 <section class="pane on" id="p-entry"><div class="warn" id="impWarn"></div><div class="kbar" id="tools"></div><div id="secs"></div></section>
 <section class="pane" id="p-calc"><div id="calcOut"></div></section>
 <section class="pane" id="p-info"><div class="card"><div class="kform" id="infoForm"></div><div style="display:flex;gap:8px;flex-wrap:wrap;padding:0 14px 14px"><button class="btn" id="bBackup">💾 បម្រុងទុក (JSON)</button><label class="btn" style="cursor:pointer">♻️ ស្ដារ<input type="file" id="fRestore" accept=".json" hidden></label><button class="btn dng" id="bDelCls">🗑 លុបថ្នាក់/ឯកសារនេះ</button></div></div></section>
 <section class="pane" id="p-pv"><div style="display:flex;gap:8px;align-items:center;margin-bottom:10px"><span class="hint">ទម្រង់ A4 — ដូចឯកសារដើម</span><span class="sp"></span><span class="hint" id="pgCnt"></span></div><div class="pv" id="pv"></div></section>
</div>
<div id="stage"></div><div class="toast" id="toast"></div><div class="busy" id="busy"><div><span class="spin"></span><span id="busyT">កំពុងរៀបចំ...</span></div></div>`);
  $('tools').innerHTML=(CFG.tools||[]).map((t,i)=>`<button class="btn ${t.pri?'pri':''}" data-tool="${i}">${esc(t.l)}</button>`).join('');
  $('tools').onclick=e=>{const b=e.target.closest('[data-tool]');if(!b)return;const r=CFG.tools[+b.dataset.tool].run(C(),K);if(r!==false){save();renderAll()}};
  $('tabs').onclick=e=>{const b=e.target.closest('button');if(!b)return;tab=b.dataset.t;$('tabs').querySelectorAll('button').forEach(x=>x.classList.toggle('on',x===b));document.querySelectorAll('.pane').forEach(p=>p.classList.toggle('on',p.id==='p-'+tab));renderTab()};
  document.querySelector('.docsel').onchange=e=>{const i=e.target.dataset.doc;if(i){DB.docsel[i]=e.target.checked;save();if(tab==='pv')renderPreview()}};
  $('cSel').onchange=e=>{DB.cur=e.target.value;save();renderAll()};
  $('bNewCls').onclick=()=>{const n=prompt('ឈ្មោះថ្នាក់ ឬឯកសារថ្មី (ឧ. ទី៤(ខ))');if(!n)return;const c=ensure(newClass({info:{...C().info,cls:n.trim()}}));DB.classes[c.id]=c;DB.cur=c.id;save();renderAll()};
  $('bDupCls').onclick=()=>{const n=prompt('ឈ្មោះសម្រាប់ច្បាប់ចម្លង',C().info.cls+' (២)');if(!n)return;const c=JSON.parse(JSON.stringify(C()));c.id='c'+uid();c.info.cls=n.trim();DB.classes[c.id]=c;DB.cur=c.id;save();renderAll()};
  $('bDelCls').onclick=()=>{if(Object.keys(DB.classes).length<2)return K.toast('ត្រូវមានយ៉ាងហោចណាស់មួយ');if(!confirm('លុប «'+C().info.cls+'»?'))return;delete DB.classes[DB.cur];DB.cur=Object.keys(DB.classes)[0];save();renderAll()};
  $('bBackup').onclick=()=>K.download(new Blob([JSON.stringify(DB,null,1)],{type:'application/json'}),'backup_'+CFG.key+'_'+new Date().toISOString().slice(0,10)+'.json');
  $('fRestore').onchange=async e=>{const f=e.target.files[0];e.target.value='';if(!f)return;try{const d=JSON.parse(await f.text());if(!d.classes)throw 0;if(!confirm('ស្ដារទិន្នន័យ? ទិន្នន័យបច្ចុប្បន្ននឹងត្រូវជំនួស។'))return;DB=d;Object.values(DB.classes).forEach(ensure);save();renderAll()}catch(_){K.toast('ឯកសារមិនត្រឹមត្រូវ')}};
  document.querySelectorAll('[data-imp]').forEach(inp=>inp.onchange=async e=>{const f=e.target.files[0];e.target.value='';if(!f)return;K.busy(1,'កំពុងអាន...');
    try{const msg=await CFG.importers[+inp.dataset.imp].run(f,C(),K);save();renderAll();if(msg){$('impWarn').innerHTML=msg;$('impWarn').classList.add('on')}K.toast('✓ នាំចូលបានជោគជ័យ')}catch(err){console.error(err);K.toast('មិនអាចអានឯកសារនេះបានទេ')}K.busy(0)});
  $('bPdf').onclick=exportPdf;$('bPr').onclick=doPrint;$('bWd').onclick=exportDocx;$('bXl').onclick=exportXlsx;
  addEventListener('resize',()=>{if(tab==='pv')fitPv()});
  // entry events (delegated)
  const S=$('secs');
  S.addEventListener('input',onInput);S.addEventListener('change',onChange);S.addEventListener('click',onClick);
}
function renderAll(){const c=C();{let bn=document.getElementById('demoBan');if(!bn){bn=document.createElement('div');bn.id='demoBan';bn.style.cssText='background:#c00000;color:#fff;text-align:center;padding:8px 12px;font-weight:700;position:sticky;top:0;z-index:50;display:none';document.body.prepend(bn)}bn.style.display=c.data.__demo?'block':'none';bn.innerHTML='🧪 ទិន្នន័យសាកល្បង — មិនមែនទិន្នន័យពិត • ឯកសារនាំចេញនឹងមានសញ្ញា «សាកល្បង» • ប្ដូរទៅថ្នាក់ពិតតាមប្រអប់ជ្រើសថ្នាក់ខាងលើ'}
  $('cSel').innerHTML=Object.values(DB.classes).map(x=>`<option value="${x.id}" ${x.id===DB.cur?'selected':''}>${esc(CFG.clsLabel?CFG.clsLabel(x):'ថ្នាក់'+x.info.cls)}</option>`).join('');
  $('subT').textContent=c.info.school+' • ថ្នាក់'+c.info.cls+' • ឆ្នាំសិក្សា '+c.info.year;
  renderStats();renderSecs();renderTab()}
K.renderStats=()=>renderStats();K.renderAll=()=>renderAll();
function renderTab(){if(tab==='calc')renderCalc();if(tab==='info')renderInfo();if(tab==='pv')renderPreview()}
function calc(){try{return CFG.calc?CFG.calc(C(),K)||{}:{}}catch(e){console.error(e);return {}}}
function renderStats(){const R=calc();$('stats').innerHTML=(R.cards||[]).slice(0,8).map(([a,b,s,col])=>`<div class="st" style="--c:${col||'var(--forest2)'}"><span>${esc(a)}</span><b>${esc(b)}</b><small>${esc(s||'')}</small></div>`).join('');$('stats').style.display=(R.cards||[]).length?'':'none'}
function renderCalc(){const R=calc();$('calcOut').innerHTML=(R.html||'')||'<div class="card empty">មិនមានការគណនាបន្ថែម</div>'}
K.bars=(title,list,fmt=v=>kh(v))=>{const mx=Math.max(1,...list.map(x=>x[1]));return `<div class="card" style="padding:14px"><h3 style="margin:0 0 10px;color:var(--forest);font-size:16px">${title}</h3><div class="bars">${list.length?list.map(([l,v,col])=>`<div class="bar"><span class="lb" title="${esc(l)}">${esc(l)}</span><span class="tr"><i style="width:${v/mx*100}%;${col?'background:'+col:''}"></i></span><b>${fmt(v)}</b></div>`).join(''):'<div class="hint">—</div>'}</div></div>`};
K.table=(title,head,rows)=>`<div class="card" style="padding:14px;margin-top:14px"><h3 style="margin:0 0 10px;color:var(--forest);font-size:16px">${title}</h3><div class="tscroll"><table class="tbl"><tr>${head.map(h=>`<th class="n">${h}</th>`).join('')}</tr>${rows.map(r=>`<tr>${r.map((v,i)=>`<td class="${i?'n':''}">${v}</td>`).join('')}</tr>`).join('')}</table></div></div>`;
function renderInfo(){const c=C();const keys=CFG.infoFields||Object.keys(K.INFO);
  $('infoForm').innerHTML=keys.map(k=>`<label class="fld">${esc((CFG.infoLabels||{})[k]||K.INFO[k]||k)}<input data-info="${k}" ${k==='date'?'type="date"':(k==='tot'||k==='fem')?'type="number" min="0"':''} value="${esc(c.info[k]??'')}"></label>`).join('');
  $('infoForm').oninput=e=>{const k=e.target.dataset.info;if(!k)return;let v=e.target.value;if(k==='tot'||k==='fem')v=+unkh(v)||0;C().info[k]=v;save();renderStats();$('subT').textContent=C().info.school+' • ថ្នាក់'+C().info.cls}}

/* ---------- sections ---------- */
const RECSEL={};
function fieldInput(f,v,attrs){const a=attrs;
  if(f.ty==='sel')return `<select ${a}>${(typeof f.o==='function'?f.o(C()):f.o).map(o=>{const [val,lab]=Array.isArray(o)?o:[o,o];return `<option value="${esc(val)}" ${String(v??'')===String(val)?'selected':''}>${esc(lab)}</option>`}).join('')}</select>`;
  if(f.ty==='chk')return `<input type="checkbox" ${a} ${v?'checked':''}>`;
  if(f.ty==='area')return `<textarea ${a} rows="${f.rows||4}" placeholder="${esc(f.ph||'')}">${esc(v??'')}</textarea>`;
  if(f.ty==='date')return `<input type="date" ${a} value="${esc(v??'')}">`;
  if(f.ty==='num')return `<input inputmode="decimal" ${a} value="${esc(v??'')}" placeholder="${esc(f.ph||'')}" style="text-align:center">`;
  return `<input ${a} value="${esc(v??'')}" placeholder="${esc(f.ph||'')}" ${f.list?`list="dl-${f.k}"`:''}>`}
function renderSecs(){const c=C();
  $('secs').innerHTML=CFG.sections.map(S=>{
    if(S.hide&&S.hide(c))return '';
    const dl=(S.fields||[]).filter(f=>f.list).map(f=>`<datalist id="dl-${f.k}">${(typeof f.list==='function'?f.list(c):f.list).map(o=>`<option value="${esc(o)}">`).join('')}</datalist>`).join('');
    if(S.t==='list'){const rows=c.data[S.k];const vis=S.filter?rows.filter(r=>S.filter(r,c)):rows;
      return `<div class="ksec" data-sec="${S.k}"><h3>${esc(S.l)}<span class="hint">(${kh(vis.length)})</span><span class="sp"></span>${S.roster?`<label class="btn sm pri" style="cursor:pointer" title="Excel/CSV ណាក៏បាន — ចាប់ឈ្មោះ ភេទ ថ្ងៃកំណើត ដោយស្វ័យប្រវត្តិ">📥 នាំចូលបញ្ជីសិស្ស<input type="file" data-rimp="${S.k}" accept=".xlsx,.csv,.txt" hidden></label><button class="btn sm" data-a="roster">👥 យកឈ្មោះពីម៉ូឌុលផ្សេង</button>`:''}<button class="btn sm" data-a="paste">📋 បិទភ្ជាប់</button>${S.sort?`<button class="btn sm" data-a="sort">🔤 តម្រៀប</button>`:''}<button class="btn sm dng" data-a="clear">🧹</button></h3>
        <div class="ktw"><table class="ktbl"><thead><tr><th>ល.រ</th>${S.fields.map(f=>`<th style="${f.w?'min-width:'+f.w:''}">${esc(f.l)}</th>`).join('')}<th></th></tr></thead><tbody>${vis.map((r,i)=>rowHTML(S,r,i)).join('')}</tbody></table>
        ${S.foot?`<div class="kfoot">${S.foot(c)}</div>`:''}</div>
        <div class="kbar"><button class="btn pri sm" data-a="add">${esc(S.add||'＋ បន្ថែម')}</button></div>
        <div class="card" data-paste style="display:none;padding:12px;margin-bottom:10px"><label class="fld">${S.roster?'បិទភ្ជាប់បញ្ជីពី Excel/Word (ចម្លងទាំងជួរចំណងជើង) — កម្មវិធីចាប់ ឈ្មោះ ភេទ ថ្ងៃខែឆ្នាំកំណើត ដោយស្វ័យប្រវត្តិ':'បិទភ្ជាប់ពី Excel/Word (មួយជួរមួយបន្ទាត់ — ជួរឈរតាមលំដាប់៖ '+S.fields.filter(f=>!f.calc).map(f=>esc(f.l)).join(' • ')+')'}<textarea rows="6"></textarea></label><div class="kbar"><button class="btn pri sm" data-a="pasteok">បន្ថែម</button><button class="btn sm" data-a="pastex">បិទ</button></div></div>${dl}</div>`}
    if(S.t==='form'){const o=c.data[S.k];return `<div class="ksec card" data-sec="${S.k}"><h3 style="padding:12px 14px 0">${esc(S.l)}</h3><div class="kform">${S.fields.map(f=>`<label class="fld ${f.ty==='area'||f.wide?'wide':''}">${esc(f.l)}${f.calc?`<b class="calc" data-calc="${f.k}">${f.calc(o,c)}</b>`:fieldInput(f,o[f.k],`data-f="${f.k}"`)}</label>`).join('')}</div>${dl}</div>`}
    if(S.t==='records'){const recs=c.data[S.k];let cur=RECSEL[S.k];if(!recs.find(r=>r.id===cur))cur=RECSEL[S.k]=recs[0]?.id;const r=recs.find(x=>x.id===cur);
      return `<div class="ksec card" data-sec="${S.k}"><div class="krec"><b style="color:var(--forest)">${esc(S.l)}</b><select data-a="recsel">${recs.map((x,i)=>`<option value="${x.id}" ${x.id===cur?'selected':''}>${kh(i+1)}. ${esc(S.title?S.title(x,c):'កំណត់ត្រា')}</option>`).join('')}</select>
        <button class="btn sm pri" data-a="recadd">＋ ថ្មី</button><button class="btn sm" data-a="recdup">⧉ ចម្លង</button><button class="btn sm dng" data-a="recdel">🗑</button></div>
        ${r?`<div class="kform" data-rec="${r.id}">${S.fields.map(f=>`<label class="fld ${f.ty==='area'||f.wide?'wide':''}">${esc(f.l)}${f.calc?`<b class="calc" data-calc="${f.k}">${f.calc(r,c)}</b>`:fieldInput(f,r[f.k],`data-f="${f.k}"`)}</label>`).join('')}</div>`:'<div class="empty">មិនទាន់មាន — ចុច «＋ ថ្មី»</div>'}${dl}</div>`}
    if(S.t==='custom'){return `<div class="ksec" data-sec="${S.k}" data-custom="1"></div>`}
    return ''}).join('');
  CFG.sections.filter(S=>S.t==='custom'&&!(S.hide&&S.hide(c))).forEach(S=>S.render(document.querySelector(`[data-sec="${S.k}"]`),c,K));
}
function rowHTML(S,r,i){return `<tr data-id="${r.id}"><td class="no">${kh(i+1)}</td>${S.fields.map(f=>`<td data-l="${esc(f.l)}" class="${f.wide?'w2':''}">${f.calc?`<span class="calc" data-calc="${f.k}">${f.calc(r,C())}</span>`:fieldInput(f,r[f.k],`data-f="${f.k}"`)}</td>`).join('')}<td class="del"><button class="kdel" data-a="del" title="លុប">✕</button></td></tr>`}
function secOf(el){const s=el.closest('[data-sec]');return s&&CFG.sections.find(S=>S.k===s.dataset.sec)}
function valOf(el,f){if(f.ty==='chk')return el.checked;if(f.ty==='num')return K.num(el.value);return el.value}
function onInput(e){const el=e.target;const S=secOf(el);if(!S||S.t==='custom'||!el.dataset.f)return;const f=S.fields.find(x=>x.k===el.dataset.f);const c=C();
  if(f.ty==='num'){const v=unkh(el.value);if(v!==el.value)el.value=v}
  let obj;if(S.t==='list'){const tr=el.closest('tr');obj=c.data[S.k].find(r=>r.id===tr.dataset.id)}else if(S.t==='form')obj=c.data[S.k];else obj=c.data[S.k].find(r=>r.id===el.closest('[data-rec]').dataset.rec);
  obj[f.k]=valOf(el,f);if(S.onEdit)S.onEdit(obj,f.k,c,K);
  const scope=S.t==='list'?el.closest('tr'):el.closest('.ksec');scope.querySelectorAll('[data-calc]').forEach(x=>{const cf=S.fields.find(y=>y.k===x.dataset.calc);x.innerHTML=cf.calc(obj,c)});
  if(S.t==='list'&&S.foot){const ft=el.closest('.ksec').querySelector('.kfoot');if(ft)ft.innerHTML=S.foot(c)}
  save();renderStats();if(S.t==='records'&&f.k===(S.titleKey||'')){}}
function onChange(e){const el=e.target;if(el.dataset&&el.dataset.rimp){const f=el.files[0];el.value='';if(!f)return;const S=CFG.sections.find(x=>x.k===el.dataset.rimp);const c=C();
    const mk=()=>{const r={id:uid()};S.fields.forEach(fd=>{if(fd.def!==undefined)r[fd.k]=typeof fd.def==='function'?fd.def(c,r):fd.def});if(S.onNew)S.onNew(r,c,K);return r};
    K.busy(1,'កំពុងអានបញ្ជីសិស្ស...');K.readRoster(f).then(det=>{K.busy(0);if(!det||!det.list.length){K.toast('រកមិនឃើញបញ្ជីឈ្មោះសិស្សក្នុងឯកសារនេះទេ',4000);return}const msg=K.mergeRoster(c,S,det,mk);save();renderAll();$('impWarn').innerHTML=msg;$('impWarn').classList.add('on');K.toast('✓ បាននាំចូល '+kh(det.list.length)+' នាក់')}).catch(err=>{K.busy(0);console.error(err);K.toast('មិនអាចអានឯកសារនេះបានទេ (សូមប្រើ .xlsx ឬ .csv)',4000)});return}
  const S=secOf(el);if(!S)return;if(el.dataset.a==='recsel'){RECSEL[S.k]=el.value;renderSecs();return}if(el.type==='checkbox'||el.tagName==='SELECT'){onInput(e)}if(S.rerender&&el.dataset.f&&S.rerender.includes(el.dataset.f))renderSecs()}
function onClick(e){const b=e.target.closest('[data-a]');if(!b||b.tagName==='SELECT')return;const S=secOf(b);if(!S)return;const c=C(),a=b.dataset.a,box=b.closest('.ksec');
  const mk=()=>{const r={id:uid()};S.fields.forEach(f=>{if(f.def!==undefined)r[f.k]=typeof f.def==='function'?f.def(c,r):f.def});if(S.onNew)S.onNew(r,c,K);return r};
  if(a==='add'){c.data[S.k].push(mk());save();renderSecs();renderStats();const rows=document.querySelectorAll(`[data-sec="${S.k}"] tbody tr`);const inp=rows[rows.length-1]?.querySelector('input,select');inp&&inp.focus();return}
  if(a==='del'){const id=b.closest('tr').dataset.id;c.data[S.k]=c.data[S.k].filter(r=>r.id!==id)}
  if(a==='clear'){if(!confirm('សម្អាតទិន្នន័យទាំងអស់ក្នុង «'+S.l+'»?'))return;c.data[S.k]=S.filter?c.data[S.k].filter(r=>!S.filter(r,c)):[]}
  if(a==='sort'){const k=S.sort;c.data[S.k].sort((x,y)=>String(x[k]||'').localeCompare(String(y[k]||''),'km'))}
  if(a==='paste'){box.querySelector('[data-paste]').style.display='block';box.querySelector('[data-paste] textarea').focus();return}
  if(a==='pastex'){box.querySelector('[data-paste]').style.display='none';return}
  if(a==='pasteok'&&S.roster){const det=K.detectRoster(K.matrixFromText(box.querySelector('[data-paste] textarea').value));if(det&&det.list.length&&(det.col.s!=null||det.col.d!=null||det.header)){const msg=K.mergeRoster(c,S,det,mk);box.querySelector('[data-paste] textarea').value='';save();renderAll();$('impWarn').innerHTML=msg;$('impWarn').classList.add('on');K.toast('✓ បានបន្ថែម/ធ្វើបច្ចុប្បន្នភាព '+kh(det.list.length)+' នាក់');return}}
  if(a==='pasteok'){const fs=S.fields.filter(f=>!f.calc);let n=0;box.querySelector('[data-paste] textarea').value.split(/\r?\n/).map(l=>l.replace(/\s+$/,'')).filter(Boolean).forEach(l=>{const parts=l.split('\t');const r=mk();
      fs.forEach((f,i)=>{let v=(parts[i]??'').trim();if(v==='')return;if(f.ty==='num')v=K.num(v);else if(f.ty==='date')v=K.parseDate(v);else if(f.ty==='chk')v=/^(1|true|√|✓|x|X|យល់ព្រម)$/.test(v);else if(f.ty==='sel'&&f.sex)v=K.isF(v)?'ស':'ប';r[f.k]=v});c.data[S.k].push(r);n++});K.toast('បានបន្ថែម '+kh(n))}
  if(a==='roster'){const R=K.roster();if(!R)return K.toast('រកមិនឃើញបញ្ជីឈ្មោះក្នុងម៉ូឌុលផ្សេង');const nk=S.roster.n||'n',sk=S.roster.s||'s';let n=0;
    R.list.forEach(p=>{if(!c.data[S.k].some(r=>String(r[nk]||'').trim()===p.n.trim())){const r=mk();r[nk]=p.n;if(sk)r[sk]=S.roster.sexMap?S.roster.sexMap(p.s):p.s;if(p.dob&&S.fields.some(f=>f.k==='dob'))r.dob=p.dob;c.data[S.k].push(r);n++}});K.toast('បានបន្ថែម '+kh(n)+' នាក់ពីថ្នាក់'+R.cls)}
  if(a==='recadd'){const r=mk();c.data[S.k].push(r);RECSEL[S.k]=r.id}
  if(a==='recdup'){const cur=c.data[S.k].find(r=>r.id===RECSEL[S.k]);if(!cur)return;const r=JSON.parse(JSON.stringify(cur));r.id=uid();c.data[S.k].push(r);RECSEL[S.k]=r.id}
  if(a==='recdel'){if(!confirm('លុបកំណត់ត្រានេះ?'))return;c.data[S.k]=c.data[S.k].filter(r=>r.id!==RECSEL[S.k]);RECSEL[S.k]=null}
  if(S.onAction&&S.onAction(a,b,c,K)===false)return;
  save();renderSecs();renderStats()}
K.recCur=k=>{const c=C();return c.data[k].find(r=>r.id===RECSEL[k])||c.data[k][0]};

/* ======================================================================
   DOCUMENT MODEL → HTML pages
   ====================================================================== */
const PX=3.7795;
function selDocs(){return CFG.docs.filter(d=>DB.docsel[d.id]??d.on!==false)}
function buildDocs(){const c=C();return selDocs().map(d=>{const o=d.build(c,K)||{};return {d,orient:o.orient||d.orient||'p',m:o.m||d.m||[1.5,1.5,1.5,1.5],blocks:(c.data.__demo?[{t:'p',x:'⚠ ទិន្នន័យសាកល្បង — មិនមែនទិន្នន័យពិត មិនត្រូវប្រើសម្រាប់របាយការណ៍ (DEMO DATA)',f:'m',sz:11,al:'c',color:'#c00000',mb:2}]:[]).concat((o.blocks||o).filter(Boolean)),sheet:(c.data.__demo?'DEMO ':'')+(d.sheet||d.l)}})}
K.blocks=()=>buildDocs();
const lines=x=>esc(x??'').replace(/\n/g,'<br>');
function pStyle(b,defF='b',defSz=11){return `font-family:${FC(b.f||defF)};font-size:${b.sz||defSz}pt;line-height:${b.lh||1.75};text-align:${({l:'left',c:'center',r:'right',j:'justify'})[b.al||'l']};${b.b?'font-weight:700;':''}${b.u?'text-decoration:underline;':''}${b.color?'color:'+b.color+';':''}margin:${b.mt||0}pt ${b.mr||0}cm ${b.mb||0}pt ${b.ml||0}cm;${b.ind?'text-indent:'+b.ind+'cm;':''}`}
/* normalise table into grid */
function normCell(x){return x==null||typeof x!=='object'?{x:x??''}:x}
function grid(rows){const occ=[];const out=[];rows.forEach((row,ri)=>{occ[ri]=occ[ri]||[];let col=0;const cells=[];row.forEach(raw=>{const c=normCell(raw);while(occ[ri][col])col++;const cs=c.cs||1,rs=c.rs||1;
  for(let r=0;r<rs;r++){occ[ri+r]=occ[ri+r]||[];for(let k=0;k<cs;k++)occ[ri+r][col+k]=r===0&&k===0?'o':{from:ri,col,cs}}cells.push({...c,col,cs,rs});col+=cs});out.push(cells)});return {cells:out,occ}}
function segments(rows){const segs=[];let start=0,reach=0;rows.forEach((row,i)=>{row.forEach(c0=>{const c=normCell(c0);reach=Math.max(reach,i+(c.rs||1)-1)});if(reach<=i){segs.push([start,i]);start=i+1}});if(start<rows.length)segs.push([start,rows.length-1]);return segs}
function cellHTML(c,tag,b){const f=c.f||(tag==='th'?(b.hf||'m'):(b.f||'b'));return `<${tag}${c.rs>1?` rowspan="${c.rs}"`:''}${c.cs>1?` colspan="${c.cs}"`:''} style="font-family:${FC(f)};font-size:${c.sz||(tag==='th'?b.hsz||10:b.sz||10.5)}pt;text-align:${({l:'left',c:'center',r:'right',j:'justify'})[c.al||(tag==='th'?'c':b.al||'c')]};${c.b?'font-weight:700;':''}${c.bg?'background:'+c.bg+';':''}${c.color?'color:'+c.color+';':''}${c.va?'vertical-align:'+c.va+';':''}height:${b.rh||18}pt;line-height:1.45">${c.p?c.p.map(q=>`<div style="${pStyle(q,c.f||b.f||'b',c.sz||b.sz||10.5)}">${lines(q.x)||'&nbsp;'}</div>`).join(''):lines(c.x)}</${tag}>`}
function tableShell(b){const tot=b.w.reduce((a,x)=>a+x,0);return `<table class="kt ${b.nb?'nb':''}" style="${b.mt?'margin-top:'+b.mt+'pt;':''}${b.wid?'width:'+b.wid+'%;margin-left:auto;margin-right:auto;':''}"><colgroup>${b.w.map(x=>`<col style="width:${(x/tot*100).toFixed(3)}%">`).join('')}</colgroup>${b.head&&b.head.length?`<thead>${b.head.map(r=>`<tr>${r.map(c=>cellHTML(normCell(c),'th',b)).join('')}</tr>`).join('')}</thead>`:''}</table>`}
function blockHTML(b){
  switch(b.t){
    case 'motto':return `<div class="kmotto" style="${b.mb?'margin-bottom:'+b.mb+'pt':''}">ព្រះរាជាណាចក្រកម្ពុជា<br>ជាតិ សាសនា ព្រះមហាក្សត្រ<i></i></div>`;
    case 'p':return `<div class="kb" style="${pStyle(b)}">${lines(b.x)}</div>`;
    case 'sp':return `<div style="height:${b.h||10}pt"></div>`;
    case 'sign':{const w=b.w||b.cols.map(()=>1);return `<div class="ksign" style="grid-template-columns:${w.map(x=>x+'fr').join(' ')};margin-top:${b.mt??8}pt">${b.cols.map(col=>`<div>${col.map(l0=>{const l=typeof l0==='string'?{x:l0}:l0;return `<div style="font-family:${FC(l.f||b.f||'m')};font-size:${l.sz||b.sz||11}pt;line-height:1.8;margin-top:${l.gap||0}pt;text-align:${({l:'left',c:'center',r:'right'})[l.al||'c']}">${lines(l.x)||'&nbsp;'}</div>`}).join('')}</div>`).join('')}</div>`}
    case 'img':return b.abs?`<img src="${b.src}" style="position:absolute;left:${b.x||0}mm;top:${b.y||0}mm;width:${b.wmm}mm;height:${b.hmm}mm;object-fit:fill">`:`<div style="text-align:${({l:'left',c:'center',r:'right'})[b.al||'c']}"><img src="${b.src}" style="width:${b.wmm}mm;height:${b.hmm}mm"></div>`;
    case 'frame':return `<div class="kframe" style="height:${b.h}mm;background-image:url('${b.src}');padding:${b.pad.map(x=>x+'mm').join(' ')};margin-bottom:${b.mb||0}mm">${b.blocks.map(blockHTML).join('')}</div>`;
    case 'html':return b.html;
    case 'tbl':{const t=tableShell(b);const G=grid(b.rows);return t.replace('</table>',`<tbody>${G.cells.map(r=>`<tr>${r.map(c=>cellHTML(c,'td',b)).join('')}</tr>`).join('')}</tbody></table>`)}
  }return ''}
async function fontsReady(){try{await Promise.all(['12pt Moul','11pt Battambang','11pt Siemreap','11pt Content'].map(f=>document.fonts.load(f,'ក')));await document.fonts.ready}catch(e){}}
async function buildPages(){
  await fontsReady();const stage=$('stage');stage.innerHTML='';const pages=[];
  for(const D of buildDocs()){
    const W=D.orient==='l'?297:210,H=D.orient==='l'?210:297;
    let pg=null;
    const newPage=()=>{const p=document.createElement('div');p.className='page';p.style.cssText=`width:${W}mm;height:${H}mm;padding:${D.m[0]}cm ${D.m[1]}cm ${D.m[2]}cm ${D.m[3]}cm`;p.innerHTML='<div class="pin"></div>';stage.appendChild(p);pages.push(p);pg=p.firstChild;return pg};
    const over=()=>pg.scrollHeight>pg.clientHeight+1;
    newPage();
    for(const b of D.blocks){
      if(b.t==='pb'){newPage();continue}
      if(b.t==='tbl'&&b.rows.length){
        const segs=segments(b.rows);const G=grid(b.rows);
        const startTable=()=>{pg.insertAdjacentHTML('beforeend',tableShell(b));const t=pg.lastElementChild;t.insertAdjacentHTML('beforeend','<tbody></tbody>');return t.lastElementChild};
        let tb=startTable();let placed=0;
        for(const [s,e] of segs){const html=G.cells.slice(s,e+1).map(r=>`<tr>${r.map(c=>cellHTML(c,'td',b)).join('')}</tr>`).join('');
          const before=tb.innerHTML;tb.insertAdjacentHTML('beforeend',html);
          if(over()&&(placed>0||pg.children.length>1)){tb.innerHTML=before;if(!placed)tb.closest('table').remove();newPage();tb=b.rep===false?(pg.insertAdjacentHTML('beforeend',tableShell({...b,head:[]})),pg.lastElementChild.appendChild(document.createElement('tbody'))):startTable();tb.insertAdjacentHTML('beforeend',html);placed=0}
          placed++}
        continue}
      pg.insertAdjacentHTML('beforeend',blockHTML(b));
      if(b.abs)continue;
      if(over()&&pg.children.length>1){const el=pg.lastElementChild;el.remove();newPage();pg.appendChild(el)}
    }
  }
  return pages;
}
async function renderPreview(){const pv=$('pv');pv.innerHTML='<div class="hint">កំពុងរៀបចំ...</div>';const pages=await buildPages();pv.innerHTML='';pages.forEach(p=>pv.appendChild(p.cloneNode(true)));$('pgCnt').textContent='សរុប '+kh(pages.length)+' ទំព័រ';fitPv()}
function fitPv(){const pv=$('pv');pv.querySelectorAll('.page').forEach(p=>{const w=parseFloat(p.style.width)*PX;p.style.zoom=Math.min(1,(pv.clientWidth-32)/w)})}
function fileBase(){return (C().data.__demo?'សាកល្បង_':'')+fileBase0()}
function fileBase0(){const c=C();const ds=selDocs();const base=(ds.length===1&&ds[0].fn)||CFG.short||CFG.title;return safeName(base.replace(/\s+/g,'_'))+(CFG.noCls?'_'+safeName(c.info.year):'_ថ្នាក់'+safeName(c.info.cls))}
K.fileBase=fileBase;

/* ---------- PDF / print ---------- */
async function exportPdf(){if(!window.html2canvas||!window.jspdf)return K.toast('បណ្ណាល័យ PDF មិនទាន់ផ្ទុករួច');K.busy(1,'កំពុងបង្កើត PDF...');const stg=$('stage');
  try{const pages=await buildPages();if(!pages.length)throw new Error('no pages');stg.style.left='0';stg.style.zIndex='70';const {jsPDF}=window.jspdf;let pdf=null;
    for(let i=0;i<pages.length;i++){$('busyT').textContent='កំពុងបង្កើត PDF... '+kh(i+1)+'/'+kh(pages.length);const p=pages[i];const l=parseFloat(p.style.width)>250;
      const cv=await html2canvas(p,{scale:2.4,backgroundColor:'#fff',logging:false,useCORS:true});const fmt=l?[297,210]:[210,297];
      if(!pdf)pdf=new jsPDF({unit:'mm',format:'a4',orientation:l?'landscape':'portrait',compress:true});else pdf.addPage('a4',l?'landscape':'portrait');
      pdf.addImage(cv.toDataURL('image/jpeg',0.92),'JPEG',0,0,fmt[0],fmt[1],undefined,'FAST')}
    K.download(pdf.output('blob'),fileBase()+'.pdf');K.toast('✓ បាននាំចេញ PDF ('+kh(pages.length)+' ទំព័រ)')}catch(e){console.error(e);K.toast('មានបញ្ហាក្នុងការបង្កើត PDF')}
  stg.style.left='';stg.style.zIndex='';K.busy(0)}
async function doPrint(){K.busy(1,'កំពុងរៀបចំ...');const pages=await buildPages();K.busy(0);
  const land=pages.some(p=>parseFloat(p.style.width)>250);let st=$('kprint');if(!st){st=document.createElement('style');st.id='kprint';document.head.appendChild(st)}
  st.textContent=`@media print{@page{size:A4 ${land&&pages.every(p=>parseFloat(p.style.width)>250)?'landscape':'portrait'};margin:0}}`;setTimeout(()=>print(),100)}

/* ---------- images for docx ---------- */
const IMG={};async function imgData(src){if(IMG[src])return IMG[src];const r=await fetch(src);IMG[src]=await r.arrayBuffer();return IMG[src]}
function collectImgs(blocks,set){blocks.forEach(b=>{if(b.t==='img'||b.t==='frame')set.add(b.src);if(b.blocks)collectImgs(b.blocks,set);if(b.docx)collectImgs(b.docx,set)})}

/* ======================================================================
   WORD (.docx)
   ====================================================================== */
async function exportDocx(){if(!window.docx)return K.toast('បណ្ណាល័យ Word មិនទាន់ផ្ទុករួច');K.busy(1,'កំពុងបង្កើត Word...');
  try{const D=window.docx;const docs=buildDocs();const set=new Set();docs.forEach(x=>collectImgs(x.blocks,set));for(const s of set)await imgData(s);
    const AL={l:D.AlignmentType.LEFT,c:D.AlignmentType.CENTER,r:D.AlignmentType.RIGHT,j:D.AlignmentType.JUSTIFIED};
    const runs=(text,f,sz,o={})=>{const parts=String(text??'').split('\n');return parts.map((t,i)=>new D.TextRun({text:t,font:FD(f),size:Math.round(sz*2),bold:!!o.b,underline:o.u?{}:undefined,color:o.color?o.color.replace('#',''):undefined,break:i?1:undefined}))};
    const para=(b,defF='b',defSz=11)=>new D.Paragraph({children:runs(b.x,b.f||defF,b.sz||defSz,b),alignment:AL[b.al||'l'],spacing:{before:Math.round((b.mt||0)*20),after:Math.round((b.mb||0)*20),line:Math.round(240*(b.lh||1.55))},indent:{firstLine:b.ind?Math.round(b.ind*567):undefined,left:b.ml?Math.round(b.ml*567):undefined,right:b.mr?Math.round(b.mr*567):undefined},keepNext:!!b.kn,pageBreakBefore:!!b.pb});
    const bd={style:D.BorderStyle.SINGLE,size:4,color:'000000'};const nob={style:D.BorderStyle.NONE,size:0,color:'FFFFFF'};
    function dxTable(b,Wtw){const tot=b.w.reduce((a,x)=>a+x,0);const tw=Math.round(Wtw*(b.wid?b.wid/100:1));const cw=b.w.map(x=>Math.round(x/tot*tw));
      const allRows=[...(b.head||[]).map(r=>({r,h:true})),...b.rows.map(r=>({r,h:false}))];const G=grid(allRows.map(x=>x.r));const BD=b.nb?{top:nob,bottom:nob,left:nob,right:nob}:{top:bd,bottom:bd,left:bd,right:bd};
      const segEnd=new Set(segments(b.rows).map(s=>s[1]+(b.head||[]).length));
      const rows=G.cells.map((cells,ri)=>{const isH=allRows[ri].h;const out=[];const occ=G.occ[ri];let col=0;const byCol={};cells.forEach(c=>byCol[c.col]=c);
        while(col<b.w.length){const o=occ[col];if(o==='o'){const c=byCol[col];const f=c.f||(isH?(b.hf||'m'):(b.f||'b'));const sz=c.sz||(isH?b.hsz||10:b.sz||10.5);
            out.push(new D.TableCell({columnSpan:c.cs>1?c.cs:undefined,verticalMerge:c.rs>1?D.VerticalMergeType.RESTART:undefined,width:{size:cw.slice(col,col+c.cs).reduce((a,x)=>a+x,0),type:D.WidthType.DXA},verticalAlign:D.VerticalAlign.CENTER,borders:BD,shading:c.bg?{fill:c.bg.replace('#',''),type:D.ShadingType.CLEAR,color:'auto'}:undefined,margins:{left:50,right:50,top:20,bottom:20},
              children:c.p?c.p.map(q=>para(q,f,sz)):[new D.Paragraph({children:runs(c.x,f,sz,c),alignment:AL[c.al||(isH?'c':b.al||'c')],spacing:{line:250},keepNext:!segEnd.has(ri)&&!isH})]}));col+=c.cs}
          else if(o&&o.from!==undefined){out.push(new D.TableCell({columnSpan:o.cs>1?o.cs:undefined,verticalMerge:D.VerticalMergeType.CONTINUE,width:{size:cw.slice(col,col+o.cs).reduce((a,x)=>a+x,0),type:D.WidthType.DXA},borders:BD,children:[new D.Paragraph({keepNext:!segEnd.has(ri)})]}));col+=o.cs}
          else{out.push(new D.TableCell({width:{size:cw[col],type:D.WidthType.DXA},borders:BD,children:[new D.Paragraph({})]}));col++}}
        return new D.TableRow({children:out,tableHeader:isH&&b.rep!==false,cantSplit:true,height:{value:Math.round((b.rh||18)*20),rule:D.HeightRule.ATLEAST}})});
      return new D.Table({width:{size:tw,type:D.WidthType.DXA},columnWidths:cw,layout:D.TableLayoutType.FIXED,rows,alignment:b.wid?D.AlignmentType.CENTER:undefined,borders:b.nb?{top:nob,bottom:nob,left:nob,right:nob,insideHorizontal:nob,insideVertical:nob}:undefined})}
    function dxBlocks(blocks,Wtw,Htw){const out=[];let pb=false;
      for(const b of blocks){const push=x=>{if(pb&&x instanceof D.Paragraph){}out.push(x)};
        if(b.t==='pb'){out.push(new D.Paragraph({children:[new D.PageBreak()]}));continue}
        if(b.t==='motto'){out.push(para({x:'ព្រះរាជាណាចក្រកម្ពុជា',f:'m',sz:12,al:'c',lh:1.3}),para({x:'ជាតិ សាសនា ព្រះមហាក្សត្រ',f:'m',sz:12,al:'c',lh:1.3,mb:b.mb||4}));continue}
        if(b.t==='p'){out.push(para(b));continue}
        if(b.t==='sp'){out.push(new D.Paragraph({spacing:{before:0,after:0,line:Math.max(40,Math.round((b.h||10)*20)),lineRule:D.LineRuleType.EXACT},children:[]}));continue}
        if(b.t==='html'){out.push(...dxBlocks(b.docx||[],Wtw,Htw));continue}
        if(b.t==='tbl'){out.push(dxTable(b,Wtw));continue}
        if(b.t==='sign'){const w=b.w||b.cols.map(()=>1);const tot=w.reduce((a,x)=>a+x,0);const cw=w.map(x=>Math.round(x/tot*Wtw));
          out.push(new D.Paragraph({spacing:{before:Math.round((b.mt??8)*20)},children:[]}));
          out.push(new D.Table({width:{size:Wtw,type:D.WidthType.DXA},columnWidths:cw,layout:D.TableLayoutType.FIXED,borders:{top:nob,bottom:nob,left:nob,right:nob,insideHorizontal:nob,insideVertical:nob},
            rows:[new D.TableRow({cantSplit:true,children:b.cols.map((col,i)=>new D.TableCell({width:{size:cw[i],type:D.WidthType.DXA},borders:{top:nob,bottom:nob,left:nob,right:nob},children:col.length?col.map(l0=>{const l=typeof l0==='string'?{x:l0}:l0;return para({x:l.x,f:l.f||b.f||'m',sz:l.sz||b.sz||11,al:l.al||'c',mt:l.gap||0,lh:1.5})}):[new D.Paragraph({})]}))})]}));continue}
        if(b.t==='img'){const data=IMG[b.src];const tr={width:Math.round(b.wmm*3.78),height:Math.round(b.hmm*3.78)};
          out.push(new D.Paragraph({alignment:AL[b.al||'c'],children:[new D.ImageRun(b.abs?{data,transformation:tr,floating:{horizontalPosition:{relative:D.HorizontalPositionRelativeFrom.MARGIN,offset:Math.round((b.x||0)*36000)},verticalPosition:{relative:D.VerticalPositionRelativeFrom.MARGIN,offset:Math.round((b.y||0)*36000)},behindDocument:true,wrap:{type:D.TextWrappingType.NONE}}}:{data,transformation:tr})]}));continue}
        if(b.t==='frame'){const data=IMG[b.src];const wmm=Wtw/56.7;const tr={width:Math.round(wmm*3.78),height:Math.round(b.h*0.97*3.78)};
          const inner=[new D.Paragraph({spacing:{before:0,after:0,line:20,lineRule:D.LineRuleType.EXACT},children:[new D.ImageRun({data,transformation:tr,floating:{horizontalPosition:{relative:D.HorizontalPositionRelativeFrom.COLUMN,offset:Math.round(-b.pad[3]*36000)},verticalPosition:{relative:D.VerticalPositionRelativeFrom.PARAGRAPH,offset:Math.round(-b.pad[0]*36000)},behindDocument:true,allowOverlap:true,layoutInCell:true,wrap:{type:D.TextWrappingType.NONE}}})]}),...dxBlocks(b.blocks,Math.round((wmm-b.pad[1]-b.pad[3])*56.7),0)];
          out.push(new D.Table({width:{size:Wtw,type:D.WidthType.DXA},columnWidths:[Wtw],borders:{top:nob,bottom:nob,left:nob,right:nob,insideHorizontal:nob,insideVertical:nob},
            rows:[new D.TableRow({cantSplit:true,height:{value:Math.round(b.h*0.97*56.7),rule:D.HeightRule.EXACT},children:[new D.TableCell({width:{size:Wtw,type:D.WidthType.DXA},borders:{top:nob,bottom:nob,left:nob,right:nob},margins:{top:Math.round(b.pad[0]*56.7),right:Math.round(b.pad[1]*56.7),bottom:0,left:Math.round(b.pad[3]*56.7)},children:inner})]})]}));
          if(b.mb)out.push(new D.Paragraph({spacing:{before:0,after:0,line:Math.round(b.mb*56.7),lineRule:D.LineRuleType.EXACT},children:[]}));continue}
      }return out}
    const sections=docs.map(x=>{const l=x.orient==='l';const pw=l?16838:11906,ph=l?11906:16838;const m=x.m.map(v=>Math.round(v*567));const Wtw=pw-m[1]-m[3];
      return {properties:{page:{size:{width:l?11906:11906,height:l?16838:16838,orientation:l?D.PageOrientation.LANDSCAPE:D.PageOrientation.PORTRAIT},margin:{top:m[0],right:m[1],bottom:m[2],left:m[3]}}},children:dxBlocks(x.blocks,Wtw,ph-m[0]-m[2])}});
    const doc=new D.Document({creator:C().info.school,styles:{default:{document:{run:{font:FD('b'),size:22}}}},sections});
    K.download(await D.Packer.toBlob(doc),fileBase()+'.docx');K.toast('✓ បាននាំចេញ Word')}catch(e){console.error(e);K.toast('មានបញ្ហាក្នុងការបង្កើត Word')}K.busy(0)}

/* ======================================================================
   EXCEL (.xlsx)
   ====================================================================== */
async function exportXlsx(){if(!window.ExcelJS)return K.toast('បណ្ណាល័យ Excel មិនទាន់ផ្ទុករួច');K.busy(1,'កំពុងបង្កើត Excel...');
  try{const wb=new ExcelJS.Workbook();wb.creator=C().info.school;const used=new Set();
    for(const x of buildDocs()){let name=String(x.sheet).replace(/[\\\/\?\*\[\]:]/g,'').slice(0,28)||'Sheet';let n=name,i=2;while(used.has(n))n=name.slice(0,26)+' '+(i++);used.add(n);
      xlSheet(wb,n,x)}
    if(CFG.xlExtra)CFG.xlExtra(wb,C(),K);
    K.download(new Blob([await wb.xlsx.writeBuffer()],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),fileBase()+'.xlsx');K.toast('✓ បាននាំចេញ Excel')}catch(e){console.error(e);K.toast('មានបញ្ហាក្នុងការបង្កើត Excel')}K.busy(0)}
function flat(blocks){const o=[];blocks.forEach(b=>{if(b.t==='frame')o.push(...flat(b.blocks),{t:'sp',h:14});else if(b.t==='html')o.push(...flat(b.docx||[]));else o.push(b)});return o}
function xlSheet(wb,name,x){name=String(name).replace(/'/g,'’').replace(/[\\\/?*\[\]:]/g,' ').slice(0,31);const l=x.orient==='l';const ws=wb.addWorksheet(name,{pageSetup:{paperSize:9,orientation:l?'landscape':'portrait',fitToPage:true,fitToWidth:1,fitToHeight:0,horizontalCentered:true,margins:{left:0.4,right:0.4,top:0.5,bottom:0.5,header:0.2,footer:0.2}}});
  const blocks=flat(x.blocks);const first=blocks.find(b=>b.t==='tbl');const base=first?first.w:[1,1,1,1,1,1,1,1];const tot=base.reduce((a,v)=>a+v,0);const TOTW=l?150:100;
  base.forEach((w,i)=>ws.getColumn(i+1).width=Math.max(3,Math.round(w/tot*TOTW*10)/10));const N=base.length;
  const cum=[0];base.forEach(w=>cum.push(cum[cum.length-1]+w/tot));
  const mapF=(a,b)=>{const near=f=>{let bi=0,bd=9;cum.forEach((v,i)=>{const d=Math.abs(v-f);if(d<bd){bd=d;bi=i}});return bi};let s=near(a),e=near(b);if(e<=s)e=Math.min(N,s+1);return [s+1,e]};
  const font=(f,sz,o={})=>({name:FD(f),size:sz,bold:!!o.b,underline:!!o.u,color:o.color?{argb:'FF'+o.color.replace('#','')}:undefined});
  const AL={l:'left',c:'center',r:'right',j:'justify'};const THIN={style:'thin',color:{argb:'FF000000'}};const BOX={top:THIN,left:THIN,bottom:THIN,right:THIN};
  let r=1;const put=(row,c1,c2,v,f,al,wrap=true)=>{if(c2>c1)ws.mergeCells(row,c1,row,c2);const cl=ws.getCell(row,c1);cl.value=v===''?null:v;cl.font=f;cl.alignment={horizontal:al,vertical:'middle',wrapText:wrap};return cl};
  for(const b of blocks){
    if(b.t==='pb'){ws.getRow(r-1>0?r-1:1).addPageBreak&&ws.getRow(Math.max(1,r-1)).addPageBreak();continue}
    if(b.t==='motto'){put(r,1,N,'ព្រះរាជាណាចក្រកម្ពុជា',font('m',12),'center');ws.getRow(r).height=22;r++;put(r,1,N,'ជាតិ សាសនា ព្រះមហាក្សត្រ',font('m',12),'center');ws.getRow(r).height=22;r++;continue}
    if(b.t==='p'){const txt=String(b.x??'');const per=Math.max(20,TOTW*1.1*(11/(b.sz||11)));const nl=txt.split('\n').reduce((a,s)=>a+Math.max(1,Math.ceil(s.length/per)),0);put(r,1,N,txt,font(b.f||'b',b.sz||11,b),AL[b.al||'l']);ws.getRow(r).height=Math.max(20,nl*((b.sz||11)*1.9));r++;continue}
    if(b.t==='sp'){ws.getRow(r).height=Math.max(6,(b.h||10)*0.9);r++;continue}
    if(b.t==='sign'){const w=b.w||b.cols.map(()=>1);const t=w.reduce((a,v)=>a+v,0);let acc=0;const spans=w.map(v=>{const s=acc/t;acc+=v;return mapF(s,acc/t)});const maxL=Math.max(...b.cols.map(c=>c.length));
      r++;for(let i=0;i<maxL;i++){let gap=0;b.cols.forEach((col,ci)=>{const l0=col[i];if(l0==null)return;const l=typeof l0==='string'?{x:l0}:l0;gap=Math.max(gap,l.gap||0);const [c1,c2]=spans[ci];put(r,c1,c2,l.x,font(l.f||b.f||'m',l.sz||b.sz||11),AL[l.al||'c'])});ws.getRow(r).height=20+gap*0.8;r++}continue}
    if(b.t==='tbl'){const btot=b.w.reduce((a,v)=>a+v,0);const bc=[0];b.w.forEach(v=>bc.push(bc[bc.length-1]+v/btot));
      const all=[...(b.head||[]).map(rw=>({rw,h:true})),...b.rows.map(rw=>({rw,h:false}))];const G=grid(all.map(z=>z.rw));const r0=r;
      G.cells.forEach((cells,ri)=>{const isH=all[ri].h;cells.forEach(c=>{const [c1,c2]=mapF(bc[c.col],bc[c.col+c.cs]);const rr=r0+ri,rr2=rr+c.rs-1;if(c2>c1||rr2>rr)ws.mergeCells(rr,c1,rr2,c2);
          const cl=ws.getCell(rr,c1);let v=c.p?c.p.map(q=>q.x).join('\n'):c.x;if(typeof v==='string'&&/^-?\d+(\.\d+)?$/.test(v)&&!/^0\d/.test(v))v=+v;cl.value=v===''?null:v;cl.font=font(c.f||(isH?(b.hf||'m'):(b.f||'b')),c.sz||(isH?b.hsz||10:b.sz||10.5),c);
          cl.alignment={horizontal:AL[c.al||(isH?'c':b.al||'c')],vertical:'middle',wrapText:true};if(c.bg)cl.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF'+c.bg.replace('#','')}};
          if(!b.nb)for(let y=rr;y<=rr2;y++)for(let z=c1;z<=c2;z++)ws.getCell(y,z).border=BOX});
        // borders for empty grid slots
        ws.getRow(r0+ri).height=Math.max(18,(b.rh||18)*1.1)});
      if(b.xl){try{b.xl(ws,{r0,d0:r0+(b.head||[]).length,d1:r0+all.length-1,wb})}catch(e){console.error('xl hook',e)}}
      r=r0+G.cells.length;if(b.head&&b.head.length&&b.rep!==false&&!ws.pageSetup.printTitlesRow)ws.pageSetup.printTitlesRow=r0+':'+(r0+b.head.length-1);continue}
  }
  ws.pageSetup.printArea='A1:'+ws.getColumn(N).letter+Math.max(1,r-1);
}

/* ---------- auto-merge identical neighbours (timetables) ---------- */
K.autoMerge=(M,opt={})=>{const R=M.length,Cn=M[0]?M[0].length:0;const used=M.map(r=>r.map(()=>false));const out=[];
  for(let i=0;i<R;i++){const row=[];for(let j=0;j<Cn;j++){if(used[i][j])continue;const v=M[i][j];const key=v&&typeof v==='object'?v.x:v;let cs=1,rs=1;
      if(key&&(!opt.skipCols||!opt.skipCols.includes(j))){while(j+cs<Cn&&!used[i][j+cs]&&(typeof M[i][j+cs]==='object'?M[i][j+cs].x:M[i][j+cs])===key)cs++;
        if(opt.vertical!==false){let ok=true;while(ok&&i+rs<R){for(let k=0;k<cs;k++){const w=M[i+rs][j+k];if(used[i+rs][j+k]||(typeof w==='object'?w.x:w)!==key){ok=false;break}}if(ok)rs++}}}
      for(let a=0;a<rs;a++)for(let k=0;k<cs;k++)used[i+a][j+k]=true;const base=typeof v==='object'&&v?{...v}:{x:v??''};if(cs>1)base.cs=cs;if(rs>1)base.rs=rs;row.push(base)}out.push(row)}return out};
/* ---------- standard block helpers ---------- */
K.hdr=(I,o={})=>{const out=[{t:'motto',mb:2}];if(o.office)out.push({t:'p',x:I.office,f:'m',sz:10.5,lh:1.6});if(o.cluster)out.push({t:'p',x:I.cluster,f:'m',sz:10.5,lh:1.6});out.push({t:'p',x:o.schoolText||I.school,f:'m',sz:o.ssz||11,lh:1.6});if(o.cls)out.push({t:'p',x:'ថ្នាក់'+I.cls,f:'m',sz:11,lh:1.6});return out};
K.title=(x,o={})=>({t:'p',x,f:'m',sz:o.sz||12,al:'c',mt:o.mt??4,mb:o.mb??4,lh:1.7,color:o.color});
K.signStd=(I,o={})=>({t:'sign',mt:o.mt??10,w:o.w||[1,1.2],cols:[
  [{x:'',f:'b'},{x:'',f:'b'},{x:o.pt??I.pt,f:'m'},{x:o.pt2??I.pt2,f:'m'},...(o.pn??I.pn?[{x:o.pn??I.pn,f:'m',gap:40}]:[])],
  [{x:o.lunar??I.lunar??'',f:'b',sz:10.5},{x:K.dateLine(I,o.date),f:'b',sz:10.5},{x:o.tt??I.tt,f:'m'},{x:o.tn??I.tn,f:'m',gap:40}]]});
K.cover=(I,o)=>[{t:'img',src:'../assets/cover-strip.jpg',abs:1,x:-2,y:0,wmm:24,hmm:250},{t:'motto',mb:4},{t:'p',x:I.office,f:'m',sz:11,al:'c'},{t:'p',x:I.cluster,f:'m',sz:11,al:'c'},{t:'p',x:I.school,f:'m',sz:11,al:'c'},{t:'sp',h:60},
  ...o.lines.map(l=>({t:'p',x:l.x,f:'m',sz:l.sz||20,al:'c',color:l.color||'#c00000',lh:1.8,mt:l.mt||0})),{t:'sp',h:60},{t:'p',x:'ថ្នាក់'+I.cls,f:'m',sz:16,al:'c'},...(o.teacher?[{t:'p',x:I.tt,f:'m',sz:13,al:'c',mt:16},{t:'p',x:I.tn,f:'m',sz:13,al:'c'}]:[]),{t:'sp',h:30},{t:'p',x:'ឆ្នាំសិក្សា '+String(I.year).replace('-',' ~ '),f:'m',sz:14,al:'c',color:'#1f3864'},{t:'pb'}];
})();
