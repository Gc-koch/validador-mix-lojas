'use strict';
(async function(){
const $=s=>document.querySelector(s);
const el=(t,c,x)=>{const e=document.createElement(t);if(c)e.className=c;if(x!==undefined)e.textContent=x;return e;};
const fmt=n=>n.toLocaleString('pt-BR');
const pct=(a,b)=>b?(a/b*100).toLocaleString('pt-BR',{maximumFractionDigits:1})+'%':'—';

async function load(){
  const raw=$('#dados').textContent.trim();
  const bin=Uint8Array.from(atob(raw),c=>c.charCodeAt(0));
  const txt=await new Response(new Blob([bin]).stream().pipeThrough(new DecompressionStream('gzip'))).text();
  return JSON.parse(txt);
}
const D=await load();
function prep(b){
  const n=b.cod.length;
  const idx=new Map(b.stores.map((s,i)=>[s,i]));
  const mat=b.mat.map(s=>{const u=new Uint8Array(n);for(let i=0;i<n;i++)u[i]=s.charCodeAt(i)===49?1:0;return u;});
  const tot=mat.map(u=>{let c=0;for(let i=0;i<n;i++)c+=u[i];return c;});
  const act=new Uint16Array(n);for(const u of mat)for(let i=0;i<n;i++)act[i]+=u[i];
  return Object.assign({},b,{n,idx,mat,tot,act,codIdx:new Map(b.cod.map((c,i)=>[c,i])),low:null});
}
// ---------- importação de base (xlsx / csv / txt)
const MAXB=80*1024*1024;
function idb(){return new Promise((res,rej)=>{const q=indexedDB.open('validador_mix',1);q.onupgradeneeded=()=>q.result.createObjectStore('bases');q.onsuccess=()=>res(q.result);q.onerror=()=>rej(q.error);});}
async function saveBase(i,raw){try{const db=await idb();await new Promise((res,rej)=>{const t=db.transaction('bases','readwrite');t.objectStore('bases').put(raw,'b'+i);t.oncomplete=res;t.onerror=()=>rej(t.error);});db.close();return true;}catch(e){return false;}}
async function loadSaved(n,built){const out=[];try{const db=await idb();for(let i=0;i<n;i++)out[i]=await new Promise(res=>{const r=db.transaction('bases').objectStore('bases').get('b'+i);r.onsuccess=()=>res(r.result);r.onerror=()=>res(undefined);});db.close();}catch(e){}
  return out.map(v=>v&&Array.isArray(v.cod)&&Array.isArray(v.mat)&&v.ts>built?v:undefined);}
const u16=(v,o)=>v.getUint16(o,true),u32=(v,o)=>v.getUint32(o,true);
async function unzip(buf){
  const v=new DataView(buf),u8=new Uint8Array(buf);let e=-1;
  for(let i=buf.byteLength-22;i>=Math.max(0,buf.byteLength-70000);i--)if(u32(v,i)===0x06054b50){e=i;break;}
  if(e<0)throw new Error('o arquivo não é um .xlsx válido.');
  const n=u16(v,e+10);let p=u32(v,e+16);const files=new Map();
  for(let k=0;k<n;k++){
    if(u32(v,p)!==0x02014b50)break;
    const method=u16(v,p+10),cs=u32(v,p+20),nl=u16(v,p+28),xl=u16(v,p+30),cl=u16(v,p+32),lo=u32(v,p+42);
    files.set(new TextDecoder().decode(u8.subarray(p+46,p+46+nl)),{method,cs,lo});p+=46+nl+xl+cl;
  }
  return{async get(name){
    const f=files.get(name);if(!f)return null;
    const s=f.lo+30+u16(v,f.lo+26)+u16(v,f.lo+28),data=u8.subarray(s,s+f.cs);
    if(f.method===0)return new TextDecoder().decode(data);
    if(f.method!==8)throw new Error('compactação do .xlsx não suportada.');
    return new TextDecoder().decode(await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
  }};
}
const ENT={amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"};
const unesc=s=>s.indexOf('&')<0?s:s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g,(m,g)=>g[0]==='#'?String.fromCodePoint(g[1]==='x'?parseInt(g.slice(2),16):+g.slice(1)):ENT[g]);
const attrs=t=>{const o={},re=/([\w:]+)="([^"]*)"/g;let m;while((m=re.exec(t)))o[m[1]]=unesc(m[2]);return o;};
const colIdx=r=>{let n=0;for(let i=0;i<r.length;i++){const c=r.charCodeAt(i);if(c<65||c>90)break;n=n*26+c-64;}return n-1;};
function parseShared(xml){
  const out=[],re=/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g;let m;
  while((m=re.exec(xml))){let s='';if(m[1]){const x=m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g,''),tr=/<t\b[^>]*>([\s\S]*?)<\/t>/g;let t;while((t=tr.exec(x)))s+=t[1];}out.push(unesc(s));}
  return out;
}
function parseSheet(xml,ss){
  const rows=[],rr=/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;let m,auto=0;
  while((m=rr.exec(xml))){
    const rn=(/\br="(\d+)"/.exec(m[1])||[])[1];const ri=rn?+rn-1:auto;auto=ri+1;
    const arr=[];if(m[2]){
      const cr=/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;let c;
      while((c=cr.exec(m[2]))){
        const a=c[1],ref=/\br="([A-Z]+)\d+"/.exec(a);if(!ref||!c[2])continue;
        const t=(/\bt="(\w+)"/.exec(a)||[])[1],vm=/<v>([\s\S]*?)<\/v>/.exec(c[2]);let val;
        if(t==='inlineStr'){let s='',tr=/<t\b[^>]*>([\s\S]*?)<\/t>/g,x;while((x=tr.exec(c[2])))s+=x[1];val=unesc(s);}
        else if(!vm)continue;
        else if(t==='s')val=ss[+vm[1]];else if(t==='str')val=unesc(vm[1]);else if(t==='b'||t==='e')val='';else val=Number(vm[1]);
        arr[colIdx(ref[1])]=val;
      }
    }
    rows[ri]=arr;
  }
  for(let i=0;i<rows.length;i++)if(!rows[i])rows[i]=[];
  return rows;
}
async function readXlsx(buf,baseName){
  const z=await unzip(buf);
  const wb=await z.get('xl/workbook.xml'),rels=await z.get('xl/_rels/workbook.xml.rels');
  if(!wb||!rels)throw new Error('estrutura do .xlsx não reconhecida.');
  const rmap={};for(const t of rels.match(/<Relationship\b[^>]*>/g)||[]){const a=attrs(t);rmap[a.Id]=a.Target;}
  const sheets=(wb.match(/<sheet\b[^>]*>/g)||[]).map(t=>{const a=attrs(t);return{name:a.name,target:rmap[a['r:id']]};}).filter(s=>s.target);
  if(!sheets.length)throw new Error('nenhuma planilha encontrada.');
  const re=/n[aã]o.?alim/i.test(baseName)?/n[aã]o.?alim/i:/quant|sheet1/i;
  const sh=sheets.find(s=>re.test(s.name))||sheets[0];
  const path=sh.target.startsWith('/')?sh.target.slice(1):'xl/'+sh.target;
  const ssx=await z.get('xl/sharedStrings.xml');
  const xml=await z.get(path);if(!xml)throw new Error('aba "'+sh.name+'" ilegível.');
  return parseSheet(xml,ssx?parseShared(ssx):[]);
}
function decodeText(buf){try{return new TextDecoder('utf-8',{fatal:true}).decode(buf);}catch(e){return new TextDecoder('windows-1252').decode(buf);}}
function parseCsv(t){
  const nl=t.search(/\r?\n/),first=t.slice(0,nl>0?nl:t.length),cnt=c=>first.split(c).length;
  const d=[';','\t',','].reduce((a,c)=>cnt(c)>cnt(a)?c:a,';');
  const rows=[];let row=[],cur='',q=false;
  for(let i=0;i<t.length;i++){
    const ch=t[i];
    if(q){if(ch==='"'){if(t[i+1]==='"'){cur+='"';i++;}else q=false;}else cur+=ch;}
    else if(ch==='"')q=true;
    else if(ch===d){row.push(cur);cur='';}
    else if(ch==='\n'||ch==='\r'){if(ch==='\r'&&t[i+1]==='\n')i++;row.push(cur);rows.push(row);row=[];cur='';}
    else cur+=ch;
  }
  if(cur!==''||row.length){row.push(cur);rows.push(row);}
  return rows;
}
function buildBase(rows,name){
  const S=v=>v==null?'':String(v).trim();
  let hr=-1;for(let i=0;i<Math.min(rows.length,10);i++)if(rows[i].some(v=>S(v).toUpperCase()==='COD_PRODUTO')){hr=i;break;}
  if(hr<0)throw new Error('cabeçalho COD_PRODUTO não encontrado nas 10 primeiras linhas.');
  const H=[];for(let j=0;j<rows[hr].length;j++)H[j]=S(rows[hr][j]).toUpperCase();
  const f=p=>H.findIndex(h=>h&&p(h));
  const c={dept:f(h=>h==='DEPARTAMENTO'),cat:f(h=>h==='CATEGORIA'),sub:f(h=>h.startsWith('SUBCATEG')),cod:f(h=>h==='COD_PRODUTO'),desc:f(h=>h==='DSC_PRODUTO'),saz:f(h=>h==='SAZONALIDADE')};
  const falta=Object.entries({dept:'Departamento',cat:'Categoria',sub:'Subcategoria',cod:'COD_PRODUTO',desc:'DSC_PRODUTO',saz:'SAZONALIDADE'}).filter(([k])=>c[k]<0).map(x=>x[1]);
  if(falta.length)throw new Error('colunas ausentes: '+falta.join(', ')+'.');
  const cols=[],stores=[],clusters=[],seen=new Set();
  for(let j=c.saz+1;j<H.length;j++){
    if(!/^\d{1,4}(\.0+)?$/.test(H[j]))continue;const s=parseInt(H[j],10);
    if(seen.has(s))continue;seen.add(s);cols.push(j);stores.push(s);
    clusters.push(hr>0?S(rows[hr-1][j]).replace(/_\d+$/,''):'');
  }
  if(!stores.length)throw new Error('nenhuma coluna de loja (número na linha do cabeçalho) após SAZONALIDADE.');
  if(stores.length>400)throw new Error('lojas demais ('+stores.length+').');
  const data=[];for(let i=hr+1;i<rows.length;i++){const cd=Number(S(rows[i][c.cod]));if(Number.isInteger(cd)&&S(rows[i][c.cod])!=='')data.push(rows[i]);}
  if(!data.length)throw new Error('nenhum produto encontrado.');
  if(data.length>60000)throw new Error('produtos demais ('+data.length+').');
  const enc=k=>{const vals=data.map(r=>S(r[c[k]]));const dic=[...new Set(vals)].sort();const m=new Map(dic.map((v,i)=>[v,i]));return[dic,vals.map(v=>m.get(v))];};
  const[dDept,dept]=enc('dept'),[dCat,cat]=enc('cat'),[dSub,sub]=enc('sub'),[dSaz,saz]=enc('saz');
  const on=v=>v===1||(typeof v==='string'&&(v.trim()==='1'||v.trim()==='1.0'));
  const mat=cols.map(j=>{let s='';for(const r of data)s+=on(r[j])?'1':'0';return s;});
  return{name,stores,clusters,cod:data.map(r=>Number(S(r[c.cod]))),desc:data.map(r=>S(r[c.desc])),dept,dDept,cat,dCat,sub,dSub,saz,dSaz,mat};
}
const saved=await loadSaved(D.bases.length,D.built||0);
const B=D.bases.map((b,i)=>prep(saved[i]||b));
const PARES={108:9,112:90,109:112,115:109,114:83};
const st={lmin:'',lmax:'',sort2:{k:'act',d:1},neg:new Set(),lj:new Set(),nova:108,orig:9,base:0,cat:new Set(),saz:new Set(),sub:new Set(),cod:'',desc:'',acao:new Set(),q:'',tab:'geral',sort:{k:'cod',d:1}};
let hist=[],hpos=-1,rows=[],shown=0;

function origemPadrao(b,nova){
  const i=b.idx.get(nova); if(i==null)return null;
  if(PARES[nova]!=null&&b.idx.has(PARES[nova]))return PARES[nova];
  let best=null,bs=-1;
  for(let j=0;j<b.stores.length;j++){
    if(j===i||b.clusters[j]!==b.clusters[i])continue;
    let eq=0;const a=b.mat[i],c=b.mat[j];for(let k=0;k<b.n;k++)if(a[k]===c[k])eq++;
    if(eq>bs){bs=eq;best=b.stores[j];}
  }
  return best;
}

// ---------- seleções / histórico
const snap=()=>JSON.stringify({c:[...st.cat],s:[...st.saz],b:[...st.sub],n:[...st.neg],l:[...st.lj],cd:st.cod,ds:st.desc,a:[...st.acao]});
function pushHist(){hist=hist.slice(0,hpos+1);hist.push(snap());if(hist.length>100)hist.shift();hpos=hist.length-1;}
function applySnap(j){const o=JSON.parse(j);st.cat=new Set(o.c);st.saz=new Set(o.s);st.sub=new Set(o.b||[]);st.neg=new Set(o.n||[]);st.lj=new Set(o.l||[]);st.cod=o.cd||'';st.desc=o.ds||'';st.acao=new Set(o.a);syncInputs();}
function undo(){if(hpos>0){hpos--;applySnap(hist[hpos]);render();}}
function redo(){if(hpos<hist.length-1){hpos++;applySnap(hist[hpos]);render();}}
function toggle(set,k){set.has(k)?set.delete(k):set.add(k);pushHist();render();}
function clearAll(){st.cat.clear();st.saz.clear();st.sub.clear();st.neg.clear();st.lj.clear();st.cod='';st.desc='';st.acao.clear();st.q='';$('#busca').value='';syncInputs();pushHist();render();}
pushHist();

// ---------- cálculo
function compute(b,ni,oi){
  const o=b.mat[oi],d=b.mat[ni];
  const nc=b.dCat.length,ns=b.dSaz.length;
  const mk=n=>({t:new Int32Array(n),o:new Int32Array(n),n:new Int32Array(n),a:new Int32Array(n),d:new Int32Array(n)});
  const C=mk(nc),S=mk(ns),SB=new Int32Array(b.dSub.length),K={t:0,o:0,n:0,a:0,d:0,both:0};
  const cs=st.cat.size>0,ss=st.saz.size>0,bs=st.sub.size>0;
  const codSet=parseCods(st.cod),words=st.desc.trim().toLowerCase().split(/\s+/).filter(Boolean);
  if(words.length&&!b.low)b.low=b.desc.map(x=>x.toLowerCase());
  const sc=st.cat,sz=st.saz;
  const list=[];
  const q=parseQ(b);
  for(let i=0;i<b.n;i++){
    const ov=o[i],nv=d[i],act=ov&&!nv?1:(!ov&&nv?2:0);
    const ci=b.cat[i],si=b.saz[i];
    const fC=cs&&!sc.has(b.dCat[ci]),fS=ss&&!sz.has(b.dSaz[si]),fB=bs&&!st.sub.has(b.dSub[b.sub[i]]);
    if((codSet&&!codSet.has(b.cod[i]))||(words.length&&!words.every(x=>b.low[i].includes(x))))continue;
    if(!fS&&!fB){C.t[ci]++;C.o[ci]+=ov;C.n[ci]+=nv;if(act===1)C.a[ci]++;else if(act===2)C.d[ci]++;}
    if(!fC&&!fB){S.t[si]++;S.o[si]+=ov;S.n[si]+=nv;}
    if(!fC&&!fB)SB[b.sub[i]]+=fS?0:1;
    if(!fC&&!fS&&!fB){
      K.t++;K.o+=ov;K.n+=nv;if(ov&&nv)K.both++;
      if(act===1)K.a++;else if(act===2)K.d++;
      if(act&&(!st.acao.size||st.acao.has(act))&&q.ok(i))list.push(i);
    }
  }
  return{C,S,SB,K,list,q};
}
function parseCods(t){const k=t.split(/[\s,;]+/).filter(x=>/^\d+$/.test(x));return k.length?new Set(k.map(Number)):null;}
function parseQ(b){
  const raw=st.q.trim();
  if(!raw)return{ok:()=>true,miss:[]};
  const toks=raw.split(/\s+/);
  if(toks.every(t=>/^\d+$/.test(t))){
    const set=new Set(toks.map(Number));
    const miss=[...set].filter(c=>!b.codIdx.has(c));
    return{ok:i=>set.has(b.cod[i]),miss};
  }
  if(!b.low)b.low=b.desc.map(s=>s.toLowerCase());
  const w=raw.toLowerCase().split(/\s+/);
  return{ok:i=>w.every(x=>b.low[i].includes(x)),miss:[]};
}

// ---------- gráficos
function hbar(host,rs,sel,onClick){
  host.replaceChildren();
  const max=Math.max(1,...rs.flatMap(r=>r.v));
  for(const r of rs){
    const row=el('div','hrow'+(sel&&sel.has(r.key)?' sel':'')+(sel&&sel.size&&!sel.has(r.key)?' dim':''));
    row.addEventListener('mousemove',e=>showTip(r.tip,e));row.addEventListener('mouseleave',hideTip);
    const bars=el('div','hbars');
    r.v.forEach((v,k)=>{
      const t=el('div','htrack');
      const f=el('div','hfill '+(r.cls?r.cls[k]:'s'+k));f.style.width=(v/max*82)+'%';
      t.append(f,el('span','hnum',fmt(v)));bars.append(t);
    });
    row.append(el('div','hlab',r.label),bars);
    if(onClick)row.addEventListener('click',()=>onClick(r.key));
    host.append(row);
  }
}
function showTip(t,e){const p=$('#tip');p.textContent=t;p.classList.remove('hidden');
  const w=p.offsetWidth,h=p.offsetHeight;p.style.left=Math.min(e.clientX+14,innerWidth-w-8)+'px';p.style.top=Math.min(e.clientY+14,innerHeight-h-8)+'px';}
function hideTip(){$('#tip').classList.add('hidden');}
const dp=(n,o)=>o?((n-o)/o*100).toLocaleString('pt-BR',{maximumFractionDigits:1,signDisplay:'exceptZero'})+'%':'—';
const dq=(n,o)=>`${(n-o>0?'+':'')}${fmt(n-o)} (${dp(n,o)})`;
function kpi(host,v,l,o={}){
  const k=el('div','kpi'+(o.alert?' alert':'')+(o.click?' click':'')+(o.sel?' sel':''));
  k.append(el('div','v',v),el('div','l',l));
  if(o.click)k.addEventListener('click',o.click);
  host.append(k);
}

// ---------- render principal
function msg(t){const m=$('#msg');if(t){m.textContent=t;m.classList.remove('hidden');}else m.classList.add('hidden');
  $('#main').classList.toggle('hidden',!!t);}
let lastR=null;
function render(){lastR=null;render0();updateFbar();}
function render0(){
  const b=B[st.base];
  $('#info').textContent=`${b.name} · ${fmt(b.n)} SKUs · ${b.stores.length} lojas`+` · ${new Date(b.ts||D.built||Date.now()).toLocaleString('pt-BR',{dateStyle:'short',timeStyle:'short'})}`;
  $('#bUndo').classList.toggle('off',hpos<=0);$('#bRedo').classList.toggle('off',hpos>=hist.length-1);
  renderChips();
  if(b.n===0){const T1=$('#titulo');T1.textContent='Validador de mix';return msg('Nenhuma base carregada. Clique em "Atualizar base" e escolha a planilha (.xlsx, .csv ou .txt).');}
  if(st.tab==='perdidos'){msg('');const T0=$('#titulo');T0.replaceChildren();T0.append('Itens perdidos');T0.append(el('small','',$('#info').textContent));drawLost(b);return;}
  const ni=b.idx.get(st.nova),oi=b.idx.get(st.orig);
  $('#inNova').classList.toggle('bad',ni==null&&$('#inNova').value!=='');
  $('#inOrig').classList.toggle('bad',oi==null&&$('#inOrig').value!=='');
  const T=$('#titulo');T.replaceChildren();
  if(st.nova==null||!$('#inNova').value){T.textContent='Validador de mix';return msg('Digite o número da loja nova no campo "Loja nova" para ver os gráficos.');}
  if(ni==null){T.textContent='Validador de mix';return msg(`A loja ${st.nova} não consta na base "${b.name}". Tente outra loja ou troque a base.`);}
  if(oi==null){T.textContent='Validador de mix';return msg(`A loja base ${$('#inOrig').value||'(vazia)'} não consta na base "${b.name}".`);}
  if(ni===oi){T.textContent='Validador de mix';return msg('Loja nova e loja base são a mesma. Informe lojas diferentes.');}
  msg('');
  document.querySelectorAll('.lgO').forEach(x=>x.textContent=`Loja base (${st.orig})`);document.querySelectorAll('.lgN').forEach(x=>x.textContent=`Loja nova (${st.nova})`);
  const NO=`Loja base (${st.orig})`,NN=`Loja nova (${st.nova})`;
  $('#lgA').textContent=`Ativar na loja ${st.nova}`;$('#lgD').textContent=`Desativar na loja ${st.nova}`;$('#hDiv').textContent=`loja nova ${st.nova} · loja base ${st.orig}`;
  const r=compute(b,ni,oi);lastR=r;rows=r.list;
  T.append(`Loja ${st.nova} (${b.clusters[ni]}) × loja base ${st.orig} (${b.clusters[oi]})`);
  T.append(el('small','',$('#info').textContent));
  // KPIs
  const K=r.K,kp=$('#kpis');kp.replaceChildren();
  kpi(kp,fmt(K.n),`Ativos na loja ${st.nova}`);
  kpi(kp,fmt(K.o),`Ativos na loja base ${st.orig}`);
  kpi(kp,pct(K.n,K.o),`Loja nova (${st.nova}) sobre loja base (${st.orig})`);
  kpi(kp,pct(K.both,K.both+K.a+K.d),'Mix idêntico (em comum / união)');
  kpi(kp,fmt(K.a),'Itens a ativar na loja nova',{alert:K.a>0,click:()=>{toggle(st.acao,1);st.tab='itens';setTab();},sel:st.acao.has(1)});
  kpi(kp,fmt(K.d),'Itens a desativar na loja nova',{alert:K.d>0,click:()=>{toggle(st.acao,2);st.tab='itens';setTab();},sel:st.acao.has(2)});
  // categoria
  const cats=b.dCat.map((c,i)=>i).filter(i=>r.C.t[i]>0||st.cat.has(b.dCat[i])).sort((x,y)=>r.C.o[y]-r.C.o[x]);
  hbar($('#cCat'),cats.map(i=>({key:b.dCat[i],label:b.dCat[i],v:[r.C.o[i],r.C.n[i]],tip:`${b.dCat[i]}\nDiferença: ${dq(r.C.n[i],r.C.o[i])}`})),st.cat,k=>toggle(st.cat,k));
  const dv=cats.filter(i=>r.C.a[i]+r.C.d[i]>0||st.cat.has(b.dCat[i])).sort((x,y)=>(r.C.a[y]+r.C.d[y])-(r.C.a[x]+r.C.d[x]));
  hbar($('#cDiv'),dv.map(i=>({key:b.dCat[i],label:b.dCat[i],v:[r.C.a[i],r.C.d[i]],cls:['a','d'],tip:`${b.dCat[i]}\nDiferença: ${dq(r.C.n[i],r.C.o[i])}`})),st.cat,k=>toggle(st.cat,k));
  // sazonalidade
  const nSaz=b.dSaz.indexOf('NORMAL');
  const sz=b.dSaz.map((c,i)=>i).filter(i=>i!==nSaz&&(r.S.t[i]>0||st.saz.has(b.dSaz[i]))).sort((x,y)=>r.S.o[y]-r.S.o[x]);
  hbar($('#cSaz'),sz.map(i=>({key:b.dSaz[i],label:b.dSaz[i],v:[r.S.o[i],r.S.n[i]],tip:`${b.dSaz[i]}\nDiferença: ${dq(r.S.n[i],r.S.o[i])}`})),st.saz,k=>toggle(st.saz,k));
  // cluster
  const cl=b.clusters[ni];
  const mem=b.stores.map((s,i)=>i).filter(i=>b.clusters[i]===cl).sort((x,y)=>b.tot[y]-b.tot[x]);
  const mx=Math.max(...mem.map(i=>b.tot[i])),mn=Math.min(...mem.map(i=>b.tot[i]));
  const base0=Math.max(0,Math.floor((mn-(mx-mn)*0.15)/100)*100);
  const cc=$('#cClu');cc.replaceChildren();
  for(const i of mem){
    const col=el('div','col');col.title=`Loja ${b.stores[i]}: ${fmt(b.tot[i])} SKUs ativos`;
    const bar=el('div','cbar'+(i===ni?' nova':i===oi?' orig':''));bar.style.height=Math.max(2,(b.tot[i]-base0)/Math.max(1,mx-base0)*100)+'%';
    col.append(bar,el('div','clab',String(b.stores[i])));cc.append(col);
  }
  $('#hClu').textContent=`Mix por loja · cluster ${cl} (${mem.length} lojas)`;
  $('#nClu').textContent=`Verde = loja ${st.nova} (posição ${mem.indexOf(ni)+1}º de ${mem.length}); azul escuro = loja base ${st.orig}${b.clusters[oi]!==cl?` (cluster ${b.clusters[oi]}, fora deste gráfico)`:''}. Eixo começa em ${fmt(base0)} SKUs.`;
  // itens
  const bi=$('#barinfo');bi.replaceChildren();
  bi.append(el('span','',`${fmt(rows.length)} itens divergentes`));
  if(r.q.miss.length)bi.append(el('span','',`Códigos fora da base: ${r.q.miss.slice(0,30).join(', ')}${r.q.miss.length>30?'…':''}`));
  drawTable();
}
function renderChips(){
  const c=$('#chips');c.replaceChildren();
  const add=(f,v,rm)=>{const x=el('div','chip');x.append(el('b','',f+':'),document.createTextNode(' '+v));
    const bt=el('button','','✕');bt.title='Remover';bt.addEventListener('click',()=>{rm();pushHist();render();});x.append(bt);c.append(x);};
  if(st.tab==='perdidos'){st.neg.forEach(v=>add('Negócio',v,()=>st.neg.delete(v)));st.lj.forEach(v=>add('Loja',v,()=>st.lj.delete(v)));}
  st.cat.forEach(v=>add('Categoria',v,()=>st.cat.delete(v)));
  st.sub.forEach(v=>add('Subcategoria',v,()=>st.sub.delete(v)));
  st.saz.forEach(v=>add('Sazonalidade',v,()=>st.saz.delete(v)));
  if(st.cod.trim())add('Código',st.cod.trim().slice(0,40),()=>{st.cod='';syncInputs();});
  if(st.desc.trim())add('Descrição',st.desc.trim().slice(0,40),()=>{st.desc='';syncInputs();});
  st.acao.forEach(v=>add('Ação',v===1?'Ativar':'Desativar',()=>st.acao.delete(v)));
  c.classList.toggle('hidden',!c.childElementCount);
}

// ---------- barra de filtros
const FL=[
  {k:'neg',n:'Negócio',set:()=>st.neg,dic:b=>NEG,list:true,only:'perdidos'},
  {k:'lj',n:'Loja',set:()=>st.lj,dic:b=>b.stores.map(String),list:true,only:'perdidos'},
  {k:'cat',n:'Categoria',set:()=>st.cat,dic:b=>b.dCat,cnt:r=>b0=>r.C.t,list:true},
  {k:'sub',n:'Subcategoria',set:()=>st.sub,dic:b=>b.dSub,list:true},
  {k:'saz',n:'Sazonalidade',set:()=>st.saz,dic:b=>b.dSaz,list:true},
  {k:'cod',n:'Código',text:true,area:true},
  {k:'desc',n:'Descrição',text:true}
];
let openF=null;const fsearch={};
function counts(f){
  if(f.k==='neg'){let at=0,sm=0;B[st.base].clusters.forEach(c=>{const v=negDe(c||'');if(v==='Atacado')at++;else if(v==='Varejo')sm++;});return[at,sm];}
  if(f.k==='lj'){const b=B[st.base];return b.stores.map((s,i)=>{const v=negDe(b.clusters[i]||'');return(!st.neg.size||(v&&st.neg.has(v)))?b.tot[i]:0;});}
  if(!lastR)return null;
  return f.k==='cat'?lastR.C.t:f.k==='sub'?lastR.SB:lastR.S.t;
}
function syncInputs(){
  for(const f of FL)if(f.text&&f.inp)f.inp.value=st[f.k];
}
function buildFbar(){
  const bar=$('#fbar');
  FL.forEach((f,ix)=>{
    const w=el('div','fw'+(ix>=FL.length-2?' right':''));f.w=w;
    f.btn=el('button','fbtn');f.lab=el('span','fn',f.n);f.val=el('span','fv hidden');f.x=el('span','fx','✕');f.x.title='Limpar';
    const col=el('span','fcol');col.append(f.lab,f.val);f.btn.append(col,f.x);w.append(f.btn);
    const dd=el('div','fdd hidden');f.dd=dd;
    if(f.text){
      f.inp=el(f.area?'textarea':'input','ftxt');if(f.area){f.inp.rows=4;f.inp.placeholder='Um ou vários códigos (cole da planilha)';}else f.inp.placeholder='Parte do nome do item';
      f.inp.maxLength=2000;
      f.inp.addEventListener('input',()=>{st[f.k]=f.inp.value.slice(0,2000);render();});
      f.inp.addEventListener('change',()=>pushHist());
      dd.append(f.inp);
    }else{
      f.srch=el('input','fsrch');f.srch.placeholder='Pesquisar';f.srch.maxLength=100;
      f.srch.addEventListener('input',()=>{fsearch[f.k]=f.srch.value;fillList(f);});
      f.listEl=el('div','flist');dd.append(f.srch,f.listEl);
    }
    w.append(dd);bar.append(w);
    f.btn.addEventListener('click',e=>{
      if(e.target===f.x){if(f.text)st[f.k]='';else f.set().clear();syncInputs();pushHist();render();return;}
      openF=openF===f.k?null:f.k;updateFbar();
      if(openF===f.k)(f.srch||f.inp).focus();
    });
  });
  document.addEventListener('click',e=>{if(openF&&!e.composedPath().some(n=>n.classList&&n.classList.contains('fw'))){openF=null;updateFbar();}});
  document.addEventListener('keydown',e=>{if(e.key==='Escape'&&openF){openF=null;updateFbar();}});
}
function fillList(f){
  const b=B[st.base],cn=counts(f),set=f.set(),q=(fsearch[f.k]||'').toLowerCase();
  f.listEl.replaceChildren();
  const d=f.dic(b);
  const ids=d.map((v,i)=>i).filter(i=>{const v=d[i];if(!v||(q&&!v.toLowerCase().includes(q)))return false;return !cn||cn[i]>0||set.has(v);})
    .sort((x,y)=>d[x].localeCompare(d[y],'pt-BR',{numeric:true}));
  const vis=ids.slice(0,400).map(i=>d[i]);
  const allSel=vis.length>0&&vis.every(v=>set.has(v));
  const top=el('div','fopt all');
  top.append(el('span','cb'+(allSel?' on':''),allSel?'✓':''),el('span','fl','(Selecionar tudo)'),el('span','fc',String(vis.length)));
  top.addEventListener('click',()=>{vis.forEach(v=>allSel?set.delete(v):set.add(v));pushHist();render();});
  f.listEl.append(top);
  for(const i of ids.slice(0,400)){
    const v=d[i],c=cn?cn[i]:0,sel=set.has(v);
    const r=el('div','fopt'+(sel?' sel':''));
    r.append(el('span','cb'+(sel?' on':''),sel?'✓':''),el('span','fl',v));
    const only=el('span','only','somente');only.title='Selecionar apenas este';
    only.addEventListener('click',e=>{e.stopPropagation();set.clear();set.add(v);pushHist();render();});
    r.append(only,el('span','fc',cn?fmt(c):''));
    r.addEventListener('click',()=>toggle(set,v));
    f.listEl.append(r);
  }
}
function updateFbar(){
  const b=B[st.base];
  for(const f of FL){
    const on=f.text?!!st[f.k].trim():f.set().size>0;
    if(f.only)f.w.classList.toggle('hidden',st.tab!==f.only);
    f.btn.classList.toggle('on',on);
    let v='';
    if(on){if(f.text)v=st[f.k].trim().slice(0,40);else{const q=f.set();const tot=f.k==='lj'?counts(f).filter(c=>c>0).length:f.dic(b).filter(Boolean).length;v=q.size===1?[...q][0]:`${q.size} de ${tot}`;}}
    f.lab.textContent=f.n;f.val.textContent=v;f.val.classList.toggle('hidden',!on);f.btn.title=on?`${f.n}: ${v}`:'';
    f.x.classList.toggle('hidden',!on);
    const open=openF===f.k;f.dd.classList.toggle('hidden',!open);
    if(open&&!f.text)fillList(f);
  }
}

// ---------- tabela
const COLS=[['cod','Código'],['desc','Descrição'],['cat','Categoria'],['sub','Subcategoria'],['saz','Sazonalidade'],['so','Loja base'],['sn','Loja nova'],['acao','Ação']];
function val(b,i,k,o,d){
  switch(k){case 'cod':return b.cod[i];case 'desc':return b.desc[i];case 'cat':return b.dCat[b.cat[i]];case 'sub':return b.dSub[b.sub[i]];
    case 'saz':return b.dSaz[b.saz[i]];case 'so':return o[i];case 'sn':return d[i];default:return o[i]-d[i];}
}
function mats(){const b=B[st.base];return[b,b.mat[b.idx.get(st.orig)],b.mat[b.idx.get(st.nova)]];}
function drawHead(){
  const t=$('#thr');t.replaceChildren();
  for(const[k,l0]of COLS){const l=k==='so'?`Loja base (${st.orig})`:k==='sn'?`Loja nova (${st.nova})`:l0;const th=el('th','',l+(st.sort.k===k?(st.sort.d>0?' ▲':' ▼'):''));
    th.addEventListener('click',()=>{st.sort=st.sort.k===k?{k,d:-st.sort.d}:{k,d:1};drawTable();});t.append(th);}
}
function drawTable(){
  drawHead();
  const[b,o,d]=mats(),{k,d:dir}=st.sort;
  rows.sort((x,y)=>{const a=val(b,x,k,o,d),c=val(b,y,k,o,d);return(a<c?-1:a>c?1:0)*dir;});
  $('#tb').replaceChildren();shown=0;more();
}
function more(){
  const[b,o,d]=mats(),tb=$('#tb');const end=Math.min(rows.length,shown+150);
  for(let n=shown;n<end;n++){
    const i=rows[n],tr=el('tr','r');
    tr.append(el('td','',String(b.cod[i])),el('td','',b.desc[i]),el('td','',b.dCat[b.cat[i]]),el('td','',b.dSub[b.sub[i]]),el('td','',b.dSaz[b.saz[i]]),
      el('td','',o[i]?'Ativo':'Inativo'),el('td','',d[i]?'Ativo':'Inativo'));
    const td=el('td');td.append(el('span','tag '+(o[i]&&!d[i]?'a':'d'),(o[i]&&!d[i]?'Ativar na ':'Desativar na ')+st.nova));tr.append(td);
    tb.append(tr);
  }
  shown=end;
}
$('#tblwrap').addEventListener('scroll',e=>{const t=e.target;if(t.scrollTop+t.clientHeight>=t.scrollHeight-200&&shown<rows.length)more();});
// ---------- CSV
function csvCell(v){let s=String(v);if(/^[=+\-@\t\r]/.test(s))s="'"+s;return'"'+s.replace(/"/g,'""')+'"';}
$('#btnCsv').addEventListener('click',()=>{
  if(st.tab==='perdidos')return exportLost();
  const[b,o,d]=mats();
  const L=[['COD_PRODUTO','DSC_PRODUTO','Departamento','Categoria','Subcategoria','Sazonalidade',`Status loja base ${st.orig}`,`Status loja ${st.nova}`,'Acao'].map(csvCell).join(';')];
  for(const i of rows)L.push([b.cod[i],b.desc[i],b.dDept[b.dept[i]],b.dCat[b.cat[i]],b.dSub[b.sub[i]],b.dSaz[b.saz[i]],o[i],d[i],o[i]&&!d[i]?'Ativar no destino':'Desativar no destino'].map(csvCell).join(';'));
  const url=URL.createObjectURL(new Blob(['﻿'+L.join('\r\n')],{type:'text/csv;charset=utf-8'}));
  const a=document.createElement('a');a.href=url;a.download=`divergencias_loja${st.nova}_base${st.orig}.csv`;document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),2000);
});

// ---------- entradas
function fillStores(){
  const b=B[st.base],dl=$('#lojas');dl.replaceChildren();
  [...b.stores].sort((x,y)=>x-y).forEach(s=>{const o=el('option');o.value=String(s);dl.append(o);});
}
const sb=$('#selBase');B.forEach((b,i)=>{const o=el('option','',b.name);o.value=i;sb.append(o);});
function numOrNull(v){return/^\d{1,4}$/.test(v.trim())?Number(v):null;}
$('#inNova').addEventListener('input',e=>{
  const n=numOrNull(e.target.value);st.nova=n;
  const b=B[st.base];
  if(n!=null&&b.idx.has(n)){const o=origemPadrao(b,n);st.orig=o;$('#inOrig').value=o==null?'':String(o);}
  render();
});
$('#inOrig').addEventListener('input',e=>{st.orig=numOrNull(e.target.value);render();});
sb.addEventListener('change',()=>{st.base=Number(sb.value);fillStores();const b=B[st.base];
  if(b.idx.has(st.nova)&&!b.idx.has(st.orig)){const o=origemPadrao(b,st.nova);st.orig=o;$('#inOrig').value=o==null?'':String(o);}
  render();});
$('#busca').addEventListener('input',e=>{st.q=e.target.value.slice(0,2000);if(st.tab==='geral'&&st.q.trim()){st.tab='itens';setTab();}render();});
$('#bUndo').addEventListener('click',undo);$('#bRedo').addEventListener('click',redo);$('#bClear').addEventListener('click',clearAll);
document.addEventListener('keydown',e=>{
  if(e.target.tagName==='INPUT'||e.target.tagName==='SELECT'){return;}
  if(e.ctrlKey&&e.key.toLowerCase()==='z'){e.preventDefault();undo();}
  else if(e.ctrlKey&&e.key.toLowerCase()==='y'){e.preventDefault();redo();}
});
function setTab(){
  document.querySelector('.top').classList.toggle('lost',st.tab==='perdidos');
  document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('on',t.dataset.tab===st.tab));
  $('#v-geral').classList.toggle('hidden',st.tab!=='geral');$('#v-itens').classList.toggle('hidden',st.tab!=='itens');$('#v-perdidos').classList.toggle('hidden',st.tab!=='perdidos');
}
document.querySelectorAll('.tab').forEach(t=>t.addEventListener('click',()=>{st.tab=t.dataset.tab;setTab();render();}));

const toast=(t,bad)=>{const e=$('#toast');e.textContent=t;e.classList.toggle('bad',!!bad);e.classList.remove('hidden');clearTimeout(toast.t);if(!bad)toast.t=setTimeout(()=>e.classList.add('hidden'),7000);};
async function importar(f){
  const ext=(f.name.split('.').pop()||'').toLowerCase();
  if(!['xlsx','csv','txt'].includes(ext))return toast('Formato não suportado. Use .xlsx, .csv ou .txt.',true);
  if(f.size>MAXB)return toast('Arquivo maior que 80 MB.',true);
  const idx=st.base,nome=B[idx].name;
  toast(`Importando "${f.name}" para a base ${nome}…`);
  await new Promise(r=>setTimeout(r,40));
  try{
    const buf=await f.arrayBuffer();
    const rows=ext==='xlsx'?await readXlsx(buf,nome):parseCsv(decodeText(buf));
    const raw=buildBase(rows,nome);raw.src=f.name.slice(0,120);raw.ts=Date.now();
    B[idx]=prep(raw);
    const ok=await saveBase(idx,raw);
    st.cat.clear();st.saz.clear();st.sub.clear();st.lj.clear();st.acao.clear();st.cod='';st.desc='';st.q='';$('#busca').value='';syncInputs();
    hist=[];hpos=-1;pushHist();
    const b=B[idx];
    if(!b.idx.has(st.orig)&&b.idx.has(st.nova)){const o=origemPadrao(b,st.nova);st.orig=o;$('#inOrig').value=o==null?'':String(o);}
    fillStores();render();
    toast(`Base ${nome} atualizada: ${fmt(b.n)} SKUs · ${b.stores.length} lojas${ok?'':' (não foi possível guardar no navegador; reimporte ao reabrir)'}.`);
  }catch(err){toast('Falha ao importar: '+(err&&err.message?err.message:'erro desconhecido'),true);}
}
$('#btnImp').addEventListener('click',()=>$('#fileImp').click());
$('#fileImp').addEventListener('change',e=>{const f=e.target.files[0];e.target.value='';if(f)importar(f);});


// ---------- itens perdidos (poucas lojas ativas)
let lrows=[],lshown=0,curAct=null,curN=0,actCache={b:null,key:'',arr:null,n:0};
const NEG=['Atacado','Varejo'];
const negDe=c=>c.startsWith('SM')?'Varejo':c.startsWith('AT')?'Atacado':null;
const LCOLS=[['cod','Código'],['desc','Descrição'],['cat','Categoria'],['sub','Subcategoria'],['saz','Sazonalidade'],['act','Lojas ativas'],['pct','% das lojas']];
function getAct(b){
  if(!st.neg.size&&!st.lj.size)return{arr:b.act,n:b.stores.length};
  const key=[...st.neg].sort().join(',')+'|'+[...st.lj].sort().join(',');
  if(actCache.b===b&&actCache.key===key)return actCache;
  const arr=new Uint16Array(b.n);let n=0;
  for(let j=0;j<b.stores.length;j++){const v=negDe(b.clusters[j]||'');if(st.neg.size&&(!v||!st.neg.has(v)))continue;if(st.lj.size&&!st.lj.has(String(b.stores[j])))continue;n++;const u=b.mat[j];for(let i=0;i<b.n;i++)arr[i]+=u[i];}
  actCache={b,key,arr,n};return actCache;
}
function lostBuckets(N){const raw=[[0,0],[1,1],[2,2],[3,3],[4,4],[5,5],[6,10],[11,20],[21,40],[41,80],[81,N-1],[N,N]];
  return raw.filter(x=>x[0]<=N).map(x=>[x[0],Math.min(x[1],N)]).filter(x=>x[0]<=x[1]);}
function drawLost(b){
  const{arr,n:N}=getAct(b);curAct=arr;curN=N;
  const BK=lostBuckets(N),H=new Int32Array(BK.length);
  const cs=st.cat.size>0,ss=st.saz.size>0,bs=st.sub.size>0;
  const codSet=parseCods(st.cod),words=st.desc.trim().toLowerCase().split(/\s+/).filter(Boolean);
  if(words.length&&!b.low)b.low=b.desc.map(x=>x.toLowerCase());
  const q=parseQ(b),mn=st.lmin===''?0:st.lmin,mx=st.lmax===''?1e9:st.lmax;
  const sub=st.neg.size>0||st.lj.size>0;
  const CT=new Int32Array(b.dCat.length),ZT=new Int32Array(b.dSaz.length),BT=new Int32Array(b.dSub.length);
  lrows=[];
  for(let i=0;i<b.n;i++){
    if((codSet&&!codSet.has(b.cod[i]))||(words.length&&!words.every(x=>b.low[i].includes(x)))||!q.ok(i))continue;
    const ci=b.cat[i],zi=b.saz[i],bi=b.sub[i];
    const fC=cs&&!st.cat.has(b.dCat[ci]),fS=ss&&!st.saz.has(b.dSaz[zi]),fB=bs&&!st.sub.has(b.dSub[bi]);
    const a=arr[i];if(sub&&a===0)continue;const ok=a>=mn&&a<=mx;
    if(ok){if(!fS&&!fB)CT[ci]++;if(!fC&&!fB)ZT[zi]++;if(!fC&&!fS)BT[bi]++;}
    if(fC||fS||fB)continue;
    for(let k=0;k<BK.length;k++)if(a>=BK[k][0]&&a<=BK[k][1]){H[k]++;break;}
    if(ok)lrows.push(i);
  }
  lastR={C:{t:CT},S:{t:ZT},SB:BT};
  $('#lMin').value=st.lmin;$('#lMax').value=st.lmax;
  $('#lostInfo').textContent=`${fmt(lrows.length)} itens · ${N} lojas${sub?' ('+[...(st.neg.size?[[...st.neg].sort().join(' + ')]:[]),...(st.lj.size?['lojas '+[...st.lj].sort((x,y)=>x-y).slice(0,6).join(', ')+(st.lj.size>6?'…':'')]:[])].join(' · ')+')':''}`;
  const host=$('#cHist');host.replaceChildren();
  const order=BK.map((x,k)=>k).filter(k=>H[k]>0).sort((x,y)=>H[y]-H[x]);
  const top=Math.max(1,...H);
  for(const k of order){
    const x=BK[k];
    const col=el('div','col'+(st.lmin===x[0]&&st.lmax===x[1]?' selb':''));
    const lab=x[0]===x[1]?(x[0]===N?`todas (${N})`:String(x[0])):`${x[0]}-${x[1]}`;
    col.title=`${lab} lojas ativas: ${fmt(H[k])} itens`;
    const bar=el('div','cbar');bar.style.height=Math.max(1,H[k]/top*100)+'%';
    col.append(el('div','ccnt',fmt(H[k])),bar,el('div','hlabx',lab));
    col.addEventListener('click',()=>{const same=st.lmin===x[0]&&st.lmax===x[1];st.lmin=same?'':x[0];st.lmax=same?'':x[1];render();});
    host.append(col);
  }
  drawLostTable(b);
}
function lval(b,i,k){
  switch(k){case 'cod':return b.cod[i];case 'desc':return b.desc[i];case 'cat':return b.dCat[b.cat[i]];case 'sub':return b.dSub[b.sub[i]];
    case 'saz':return b.dSaz[b.saz[i]];default:return curAct[i];}
}
function drawLostTable(b){
  const{k,d:dir}=st.sort2;
  const t=$('#thr2');t.replaceChildren();
  for(const[kk,l]of LCOLS){const th=el('th','',l+(k===kk?(dir>0?' ▲':' ▼'):''));
    th.addEventListener('click',()=>{st.sort2=k===kk?{k:kk,d:-dir}:{k:kk,d:1};drawLostTable(b);});t.append(th);}
  lrows.sort((x,y)=>{const a=lval(b,x,k),c=lval(b,y,k);return((a<c?-1:a>c?1:0)*dir)||(b.cod[x]-b.cod[y]);});
  $('#tb2').replaceChildren();lshown=0;moreLost();
}
function moreLost(){
  const b=B[st.base],tb=$('#tb2');
  const end=Math.min(lrows.length,lshown+150);
  for(let n=lshown;n<end;n++){
    const i=lrows[n],tr=el('tr','r');
    tr.append(el('td','',String(b.cod[i])),el('td','',b.desc[i]),el('td','',b.dCat[b.cat[i]]),el('td','',b.dSub[b.sub[i]]),el('td','',b.dSaz[b.saz[i]]),
      el('td','',String(curAct[i])),el('td','',pct(curAct[i],curN)));
    tr.addEventListener('click',()=>lostDetail(i,tr));tb.append(tr);
  }
  lshown=end;
}
$('#tblwrap2').addEventListener('scroll',e=>{const t=e.target;if(t.scrollTop+t.clientHeight>=t.scrollHeight-200&&lshown<lrows.length)moreLost();});
function lostDetail(i,tr){
  const b=B[st.base],tb=$('#tb2');
  const had=tr.nextSibling&&tr.nextSibling.classList&&tr.nextSibling.classList.contains('dtl');
  tb.querySelectorAll('tr.dtl').forEach(x=>x.remove());tb.querySelectorAll('tr.open').forEach(x=>x.classList.remove('open'));
  if(had)return;
  const G={},all=[];let tot=0;
  for(let j=0;j<b.stores.length;j++){
    if(b.mat[j][i]!==1)continue;tot++;all.push(b.stores[j]);
    const cl=b.clusters[j]||'—',ng=negDe(cl)||'Outros';
    ((G[ng]=G[ng]||{})[cl]=G[ng][cl]||[]).push(b.stores[j]);
  }
  const d=el('tr','dtl'),td=el('td');td.colSpan=LCOLS.length;
  const w=el('div','dwrap');
  w.append(el('b','',`Ativo em ${tot} de ${b.stores.length} lojas`));
  for(const ng of ['Atacado','Varejo','Outros']){
    if(!G[ng])continue;
    const n=Object.values(G[ng]).reduce((a,x)=>a+x.length,0),r=el('div','dng');
    r.append(el('span','dn',`${ng} (${n})`));
    for(const cl of Object.keys(G[ng]).sort()){
      const c=el('span','dcl');c.append(el('i','',cl+' '),document.createTextNode(G[ng][cl].sort((x,y)=>x-y).join(', ')));r.append(c);
    }
    w.append(r);
  }
  if(!tot)w.append(el('div','dng','Não está ativo em nenhuma loja.'));
  td.append(w);d.append(td);tr.classList.add('open');tr.after(d);
}
function exportLost(){
  const b=B[st.base];
  const L=[['COD_PRODUTO','DSC_PRODUTO','Departamento','Categoria','Subcategoria','Sazonalidade','Lojas ativas','Total de lojas'].map(csvCell).join(';')];
  for(const i of lrows)L.push([b.cod[i],b.desc[i],b.dDept[b.dept[i]],b.dCat[b.cat[i]],b.dSub[b.sub[i]],b.dSaz[b.saz[i]],curAct[i],curN].map(csvCell).join(';'));
  const url=URL.createObjectURL(new Blob(['﻿'+L.join('\r\n')],{type:'text/csv;charset=utf-8'}));
  const a=document.createElement('a');a.href=url;a.download='itens_poucas_lojas.csv';document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),2000);
}
const numIn=v=>{const t=v.trim();if(!/^\d{1,4}$/.test(t))return '';return Math.min(9999,parseInt(t,10));};
$('#lMin').addEventListener('input',e=>{st.lmin=numIn(e.target.value);render();});
$('#lMax').addEventListener('input',e=>{st.lmax=numIn(e.target.value);render();});
document.querySelectorAll('[data-lp]').forEach(btn=>btn.addEventListener('click',()=>{
  const v=btn.dataset.lp;if(v==='x'){st.lmin='';st.lmax='';}else if(v==='1'){st.lmin=1;st.lmax=1;}else{st.lmin='';st.lmax=Number(v);}render();}));

buildFbar();fillStores();
$('#inNova').value=String(st.nova);$('#inOrig').value=String(st.orig);
render();
})();
