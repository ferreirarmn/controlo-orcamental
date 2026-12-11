(function(){
"use strict";
const MES=['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'];
const MESL=['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
const GRUPOS=['Vencimento base','Isenção de horário (IHT)','Subsídios e abonos','Trab. suplementar e feriados','Prémios e formação não realizada','Duodécimos e compensações','Encargos (TSU)','Bolsa de estágio','Trabalho temporário','Prémio de assiduidade'];
const NG=GRUPOS.length, TTF='TRABALHO TEMPORÁRIO', FORA='Fora do perímetro';
const $=id=>document.getElementById(id);
const nf0=new Intl.NumberFormat('pt-PT',{maximumFractionDigits:0}), nf2=new Intl.NumberFormat('pt-PT',{minimumFractionDigits:2,maximumFractionDigits:2}), nf1=new Intl.NumberFormat('pt-PT',{minimumFractionDigits:1,maximumFractionDigits:1});
const eur=v=>nf0.format(Math.round(v||0))+' €', fte=v=>nf2.format(v||0), pct=v=>(v>0?'+':'')+nf1.format((v||0)*100)+'%';
const sgn=(v,f)=>(v>0?'+':'')+f(v);
const esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const num=v=>typeof v==='number'&&isFinite(v)?v:0;
const r2=v=>Math.round(v*100)/100, r3=v=>Math.round(v*1000)/1000;
const normF=s=>String(s==null?'':s).replace(/\(\s*A\s*\)/gi,'(A)').replace(/\s+/g,' ').trim().toUpperCase();
const normK=s=>String(s==null?'':s).normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/[^A-Za-z0-9&]+/g,' ').trim().toUpperCase();
const txt=v=>v==null?'':String(v).replace(/\s+/g,' ').trim();
const z12=()=>new Array(12).fill(0), zg=()=>new Array(NG).fill(0);

/* ---------- leitura da base de orçamento (ficheiro simplificado) ---------- */
function sheetRows(wb,name){const k=wb.SheetNames.find(n=>n.toLowerCase()===name.toLowerCase());return k?XLSX.utils.sheet_to_json(wb.Sheets[k],{header:1,defval:null,raw:true}):null}
function cols(hd){const m={}; (hd||[]).forEach((h,i)=>{const t=txt(h); if(t&&m[t]==null) m[t]=i}); return m}
function grupoDe(nome){const t=normK(nome);
  if(t.includes('ASSIDUIDADE')) return 9; if(t.startsWith('VENCIMENTO')) return 0; if(t.includes('IHT')||t.startsWith('ISENCAO')) return 1;
  if(t.includes('SUPLEMENTAR')) return 3; if(t.startsWith('PREMIO')) return 4; if(t.startsWith('SUBSIDIO')) return 2;
  if(t.startsWith('ESTAGIO')||t.startsWith('BOLSA')) return 7; if(t.startsWith('DUODECIMO')||t.startsWith('INDEMN')) return 5;
  if(t.startsWith('ENCARGO')) return 6; if(t.includes('TEMPORARIO')) return 8; return 2}
function parseBudget(buf){
  const wb=XLSX.read(buf,{type:'array'});
  const orc=sheetRows(wb,'Orc_2027'); if(!orc) throw new Error('Não encontrei a folha "Orc_2027". Carregue a base de orçamento no formato simplificado.');
  const H=cols(orc[3]); const need=['Área','Departamento','Função','Vínculo','FTE Jan','Fator absentismo','Custo Jan','Fator de atualização'];
  for(const n of need) if(H[n]==null) throw new Error('A folha "Orc_2027" não tem a coluna "'+n+'". Use a versão mais recente da base simplificada.');
  const rubCols=[]; (orc[3]||[]).forEach((h,i)=>{const t=txt(h); if(/\(€\/FTE·mês 2026\)$/.test(t)) rubCols.push([i,grupoDe(t)])});
  const cU=H['Universo'], cN=H['NUF'], cT=H['Tipo de linha'], cAc=H['Acerto ao vencimento mínimo'], cFe=H['Feriado (€/dia·FTE, 2026)'], cAj=H['Ajudas de custo (€/mês, sem TSU)'];
  const cRv=Object.keys(H).find(k=>k.startsWith('Revisão individual')); const iRv=cRv?H[cRv]:null;
  let aum=0, dias=z12(), ano=2027; const pr=sheetRows(wb,'Pressupostos')||[];
  for(const r of pr){ if(!r) continue; if(txt(r[1]).startsWith('Ano do orçamento')&&num(r[2])>2000) ano=Math.round(num(r[2])); if(txt(r[1]).startsWith('Aumento salarial geral')) aum=num(r[2]); if(txt(r[1]).startsWith('Dias de feriado pagos')) dias=dias.map((_,m)=>num(r[2+m])) }
  const agg=new Map(), master={}, univs=[]; const rub=[]; for(let m=0;m<12;m++) rub.push(zg()); let semValores=0, hasAss=rubCols.some(x=>x[1]===9);
  for(let i=4;i<orc.length;i++){const r=orc[i]; if(!r||!r[H['Área']]||!r[H['Vínculo']]) continue;
    const u=cU!=null&&r[cU]?txt(r[cU]):'', a=txt(r[H['Área']]), d=txt(r[H['Departamento']])||a, v=txt(r[H['Vínculo']]), f=v==='TT'?TTF:normF(r[H['Função']]);
    if(!univs.includes(u)) univs.push(u);
    const k=[u,a,d,f,v].join('|'); let o=agg.get(k); if(!o){o={u,a,d,f,v,fp:z12(),c:z12()};agg.set(k,o)}
    const fat=typeof r[H['Fator absentismo']]==='number'?r[H['Fator absentismo']]:1, fa=num(r[H['Fator de atualização']])||1;
    for(let m=0;m<12;m++){const x=num(r[H['FTE Jan']+m]); if(!x) continue; const cv=r[H['Custo Jan']+m]; if(typeof cv!=='number') semValores++;
      o.fp[m]+=x*fat; o.c[m]+=num(cv);
      for(const [ci,gi] of rubCols) rub[m][gi]+=x*fat*num(r[ci])*fa;
      rub[m][0]+=x*fat*((cAc!=null?num(r[cAc]):0)+(iRv!=null?num(r[iRv]):0));
      if(cAj!=null) rub[m][2]+=x*num(r[cAj]);
      if(cFe!=null) rub[m][3]+=x*fat*num(r[cFe])*dias[m]*(1+aum);
    }
    if(cN!=null&&r[cN]!=null&&(cT==null||txt(r[cT])==='Posição')) master[String(r[cN])]=[u,a,d,f,v];
  }
  if(!agg.size) throw new Error('A folha "Orc_2027" não tem linhas de orçamento.');
  if(semValores) throw new Error('O ficheiro não tem os valores calculados. Abra-o no Excel, guarde e volte a carregar.');
  const lines=[...agg.values()].map(o=>({u:o.u,a:o.a,d:o.d,f:o.f,v:o.v,fp:o.fp.map(r3),c:o.c.map(r2)}));
  const outros=[]; const ou=sheetRows(wb,'Outros_2027')||[]; const HO=cols(ou[3]);
  if(HO['Rubrica']!=null) for(let i=4;i<ou.length;i++){const r=ou[i]; if(!r||!r[HO['Área']]) continue; const c=[]; for(let m=0;m<12;m++) c.push(r2(num(r[HO['Jan']+m])));
    if(c.some(x=>x)){ c.forEach((x,m)=>{rub[m][4]+=x}); outros.push({u:HO['Universo']!=null&&r[HO['Universo']]?txt(r[HO['Universo']]):'',a:txt(r[HO['Área']]),d:txt(r[HO['Departamento']])||txt(r[HO['Área']]),r:txt(r[HO['Rubrica']])||'Outros',c})}}
  const y26={}, last={}; const re=sheetRows(wb,'Real_2026')||[]; const HR=cols(re[3]);
  if(HR['FTE Jan']!=null) for(let i=4;i<re.length;i++){const r=re[i]; if(!r||!r[HR['Área']]) continue;
    const u=HR['Universo']!=null&&r[HR['Universo']]?txt(r[HR['Universo']]):''; if(u===FORA) continue;
    const a=txt(r[HR['Área']]), d=txt(r[HR['Departamento']])||a, k=u+'|'+a; const y=y26[k]||(y26[k]=z12()); let lm=-1;
    for(let m=0;m<12;m++){y[m]+=num(r[HR['Custo Jan']+m]); if(num(r[HR['FTE Jan']+m])>0) lm=m}
    const n=r[HR['NUF']]; if(txt(r[HR['Tipo de linha']])==='Pessoa'&&n!=null&&!master[String(n)]){const s=String(n); if(last[s]==null||lm>=last[s]){last[s]=lm; master['~'+s]=[u,a,d,normF(r[HR['Função']]),txt(r[HR['Vínculo']])||'—']}}
  }
  const mn=sheetRows(wb,'Mapa_NUF')||[]; const HN=cols(mn[3]);
  if(HN['NUF']!=null) for(let i=4;i<mn.length;i++){const r=mn[i]; if(!r||r[HN['NUF']]==null||!r[HN['Departamento']]) continue; const s=String(r[HN['NUF']]); if(master[s]) continue;
    master[s]=[HN['Universo']!=null&&r[HN['Universo']]?txt(r[HN['Universo']]):(univs.filter(x=>x)[0]||''),txt(r[HN['Área']]),txt(r[HN['Departamento']]),normF(r[HN['Função']]),txt(r[HN['Vínculo']])||'—']}
  for(const k of Object.keys(master)) if(k[0]==='~'){ if(!master[k.slice(1)]) master[k.slice(1)]=master[k]; delete master[k] }
  for(const k in y26) y26[k]=y26[k].map(r2);
  const cc={}; const mc=sheetRows(wb,'Mapa_CC')||[];
  for(let i=4;i<mc.length;i++){const r=mc[i]; if(r&&r[0]&&r[1]) cc[normF(r[0])]=[txt(r[3]),txt(r[2]),txt(r[1])]}
  let titulo=''; const lm=sheetRows(wb,'Leia-me'); if(lm&&lm[0]&&lm[0][0]) titulo=String(lm[0][0]);
  return {year:ano,fmt:2,univs:univs.filter(x=>x),lines,outros,y26,cc,master,hasAss,rub:rub.map(x=>x.map(Math.round)),titulo};
}

/* ---------- leitura do ficheiro de FTE mensal ---------- */
function clsRubrica(h,hasAss){
  if(/^(VENC_BASE|DIF_VENCIMENTO|DIUTURN|ACERT_DIUTURN)/.test(h)) return 0;
  if(h==='ISENCAO') return 1;
  if(/^BOLSA_|_ESTAG$/.test(h)) return 7;
  if(/^(H_EX|HORAS_EXTRAS|D_EX|TRABALHO_NOCT|COMP_TRA_SUPL)/.test(h)) return 3;
  if(h==='BONUS') return hasAss?9:4;
  if(/^(PREM|COMISS|GRAT|FORMAC_N)/.test(h)) return 4;
  if(/^(INDEM|INDM|COMP_CESS|COMP_PRE|BANCO_HORAS)/.test(h)) return -1;
  return 2;
}
function ymOf(v){ if(v instanceof Date) return v.getFullYear()+'-'+String(v.getMonth()+1).padStart(2,'0');
  if(typeof v==='number'){const p=XLSX.SSF.parse_date_code(v); if(p) return p.y+'-'+String(p.m).padStart(2,'0')}
  if(typeof v==='string'){const m=v.match(/(\d{4})-(\d{2})/); if(m) return m[1]+'-'+m[2]} return null }
function yearOf(v){const s=ymOf(v); return s?+s.slice(0,4):null}
function parseFte(buf,bud){
  const wb=XLSX.read(buf,{type:'array'});
  const base=sheetRows(wb,'BASE'); if(!base) throw new Error('Não encontrei a folha "BASE" no ficheiro de FTE.');
  const hd=base[0].map(h=>h==null?'':String(h).trim()); const ix={}; hd.forEach((h,i)=>{if(h&&ix[h]==null) ix[h]=i});
  if(ix.CustoTotal==null){const i=hd.findIndex(h=>normK(h)==='CUSTO TOTAL'||normK(h)==='CUSTOTOTAL'); if(i>=0) ix.CustoTotal=i}
  for(const h of ['ID_EMPREGAD','N_CENTRO_CUSTO','N_CATEGORIA','DATA_IMPUTACAO','VENC_BASE','BRUTO','CONT_TSU_EMP','FTE','CustoTotal']) if(ix[h]==null) throw new Error('Falta a coluna "'+h+'" na folha BASE.');
  const rows=base.slice(1).filter(r=>r&&r[ix.ID_EMPREGAD]!=null&&r[0]);
  const cnt={}; rows.forEach(r=>{const y=ymOf(r[ix.DATA_IMPUTACAO]); if(y) cnt[y]=(cnt[y]||0)+1});
  const ym=Object.keys(cnt).sort((a,b)=>cnt[b]-cnt[a])[0]; if(!ym) throw new Error('Não consegui ler o mês de imputação (DATA_IMPUTACAO).');
  const yr=+ym.slice(0,4); const soc=String(rows[0][0]).trim();
  const duod=hd.map((h,i)=>/^DUOD_/.test(h)&&h!=='DUOD_FNG_SAZ'&&i>ix.BRUTO?i:-1).filter(i=>i>=0);
  const encs=hd.map((h,i)=>/^ENC_/.test(h)&&i>ix.BRUTO?i:-1).filter(i=>i>=0);
  const socU=((window.CONFIG||{}).sociedades||{})[soc]||(bud.univs.includes(soc)?[soc]:[]); const allowed=socU.filter(u=>bud.univs.includes(u));
  const uDef=bud.univs.length===1?bud.univs[0]:(allowed[0]||'');
  const agg=new Map(); const retro={n:0,cost:0}; const novos=new Set(); const semDept=new Set(); let nr=0;
  const after=n=>hd.findIndex((h,i)=>i>ix.CustoTotal&&normK(h)===n); const iGC=after('COMISSOES DE VENDA'), iGS=after('SS'), iGG=after('GRATIFICACOES'), iGT=iGG>=0?after('TOTAL'):-1; let grat=0;
  const add=(u,a,d,f,v,o)=>{const k=[u,a,d,f,v].join('|'); let x=agg.get(k); if(!x){x={u,a,d,f,v,fte:0,cost:0,g:zg(),n:0};agg.set(k,x)} x.fte+=o.fte;x.cost+=o.cost;x.n+=o.n||0; for(let i=0;i<NG;i++) x.g[i]+=o.g[i]};
  for(const r of rows){
    const custo=num(r[ix.CustoTotal]);
    if(ymOf(r[ix.DATA_IMPUTACAO])!==ym){retro.n++;retro.cost+=custo;continue}
    const nuf=String(r[ix.ID_EMPREGAD]); let u,a,d,f,v; const ms=bud.master[nuf];
    const bolsa=hd.some((h,i)=>/^BOLSA_/.test(h)&&num(r[i])>0), temVenc=num(r[ix.VENC_BASE])>0;
    const fFile=normF(r[ix.N_CATEGORIA]);
    const heur=()=>bolsa&&!temVenc?'Estágio':((ix.DUOD_CAD_CONT!=null&&num(r[ix.DUOD_CAD_CONT])!==0)||(ix.DUOD_FER_TRAB!=null&&num(r[ix.DUOD_FER_TRAB])!==0&&yearOf(r[ix.DATA_INI_ACT])===yr)?'Sazonal':'Quadro');
    if(ms){[u,a,d,f,v]=ms; if(v==='—'||!v) v=heur(); if(v==='Estágio'&&temVenc&&!bolsa){f=fFile;v=heur()}}
    else{ novos.add(nuf); const c=bud.cc[normF(r[ix.N_CENTRO_CUSTO])];
      if(c){u=c[0];a=c[1];d=c[2]} else {u=uDef; d=ix['DEPARTAMENTO RH']!=null&&r[ix['DEPARTAMENTO RH']]?txt(r[ix['DEPARTAMENTO RH']]):txt(r[ix.N_CENTRO_CUSTO])||'Sem departamento'; const l=bud.lines.find(x=>normK(x.d)===normK(d)&&(!u||x.u===u)); a=l?l.a:'Sem área no orçamento'; if(l){u=l.u;d=l.d} else semDept.add(d)}
      f=fFile; v=heur() }
    const g=zg();
    for(let i=ix.VENC_BASE;i<ix.BRUTO;i++){const x=r[i]; if(typeof x!=='number') continue; const c=clsRubrica(hd[i],bud.hasAss); if(c>=0) g[c]+=x}
    const t=num(r[ix.BRUTO])>0?num(r[ix.CONT_TSU_EMP])/num(r[ix.BRUTO]):0;
    const banco=ix.BANCO_HORAS!=null?num(r[ix.BANCO_HORAS]):0, ind=ix.INDM_CAD_CONT!=null?num(r[ix.INDM_CAD_CONT]):0;
    const dd=duod.reduce((s,i)=>s+num(r[i]),0), en=num(r[ix.CONT_TSU_EMP])+encs.reduce((s,i)=>s+num(r[i]),0);
    const s=banco*(1+t)+ind;  /* não recorrentes (banco de horas e indemnizações por caducidade): anulados contabilisticamente, ficam fora do custo */
    let gx=0; if(iGT>=0){gx=num(r[iGT]); g[4]-=(iGC>=0?num(r[iGC]):0)+(iGG>=0?num(r[iGG]):0); grat+=gx}  /* comissões e gratificações: não são custo da empresa */
    const comp=custo-s-gx; g[6]=en-banco*t-(iGS>=0&&iGT>=0?num(r[iGS]):0); g[5]=dd; g[5]+=comp-g.reduce((x,y)=>x+y,0); nr+=s;
    add(u,a,d,f,v,{fte:num(r[ix.FTE]),cost:comp,g,n:1});
  }
  /* trabalho temporário e HC aprovado: folha FTE */
  const hc=[]; const fs=sheetRows(wb,'FTE');
  const cand=[]; for(const l of bud.lines){ if(allowed.length&&l.u&&!allowed.includes(l.u)) continue; cand.push([normK(l.d),l,l.v==='TT'?0:1,allowed.indexOf(l.u)]) } cand.sort((x,y)=>(x[3]-y[3])||(x[2]-y[2]));
  const alias={'SPA':'THALASSO','SPA LIMPEZA':'THALASSO','LIMPEZA SPA':'THALASSO','THALASSOTERAPIA':'THALASSO','RESTAURANTE NV':'RESTAURANTE','RECEPCAO':'RECECAO','HSK':'HOUSEKEEPING'};
  const mapTT=l=>{let k=normK(l); const ks=[k,alias[k]].filter(Boolean); for(const q of ks){const h=cand.find(x=>x[0]===q)||cand.find(x=>x[0].startsWith(q)||q.startsWith(x[0])); if(h) return h[1]} return null};
  if(fs){ let hr=-1,L=-1; for(let i=0;i<Math.min(fs.length,8)&&hr<0;i++){const r=fs[i]||[]; for(let j=0;j<r.length;j++) if(typeof r[j]==='string'&&r[j].trim().toUpperCase()==='DEPARTAMENTO'){hr=i;L=j;break}}
    if(hr>=0) for(let i=hr+1;i<fs.length;i++){const r=fs[i]; if(!r||r[L]==null) break; const lab=String(r[L]).trim(); if(/^TOTAL/i.test(lab)) break;
      const e={l:lab,hc:r2(num(r[L+1])),chc:r2(num(r[L+2])),fte:r2(num(r[L+3])),cr:r2(num(r[L+4]))}; hc.push(e);
      if(/^TT\s/i.test(lab)&&(e.fte||e.cr)){const g=zg(); g[8]=e.cr; const l=mapTT(lab.replace(/^TT\s+/i,''));
        if(l) add(l.u,l.a,l.d,TTF,'TT',{fte:e.fte,cost:e.cr,g,n:0}); else add(uDef,'Sem área no orçamento','TT não afeto',TTF,'TT',{fte:e.fte,cost:e.cr,g,n:0})}
    }}
  const out=[...agg.values()].map(x=>({u:x.u,a:x.a,d:x.d,f:x.f,v:x.v,fte:r3(x.fte),cost:r2(x.cost),n:x.n,g:x.g.map(r2)}));
  return {ym,soc,rows:out,retro:{n:retro.n,cost:r2(retro.cost)},novos:novos.size,semDept:[...semDept],nr:r2(nr),grat:r2(grat),hc};
}

/* ---------- estado ---------- */
const CFG=window.CONFIG||{};
const S={units:{},months:{},unit:null,ym:null,mode:'mes',est:'orc',open:new Set(),canWrite:false,loaded:false,needLogin:false,busy:false};
function flash(t,warn){const m=$('msg'); m.textContent=t; m.className='note'+(warn?' warn':''); m.hidden=!t}
function pref(k,v){try{if(v===undefined) return localStorage.getItem('eo_'+k); localStorage.setItem('eo_'+k,v)}catch(e){return null}}
const ymList=()=>[...new Set(Object.values(S.months[S.unit]||{}).map(d=>d.ym))].sort();
const docsOf=ym=>Object.values(S.months[S.unit]||{}).filter(d=>d.ym===ym);
function pickMonth(){const ks=ymList(); if(!ks.includes(S.ym)) S.ym=ks[ks.length-1]||null}

/* ---------- autenticação e Microsoft Graph (só leitura) ---------- */
const GRAPH='https://graph.microsoft.com/v1.0', SCOPES=['User.Read','Sites.Read.All'];
const inFrame=(()=>{try{return window.self!==window.top}catch(e){return true}})();
let MSAL=null, ACCOUNT=null, SP={drive:null,root:null,webUrl:''};
async function initAuth(){
  MSAL=new msal.PublicClientApplication({auth:{clientId:CFG.clientId,authority:'https://login.microsoftonline.com/'+CFG.tenantId,redirectUri:CFG.redirectUri||(location.origin+location.pathname)},cache:{cacheLocation:'localStorage'}});
  if(MSAL.initialize) await MSAL.initialize();
  const r=await MSAL.handleRedirectPromise(); if(r&&r.account) ACCOUNT=r.account;
  if(!ACCOUNT){const a=MSAL.getAllAccounts(); if(a.length) ACCOUNT=a[0]}
  return !!ACCOUNT;
}
async function login(){ if(inFrame){const r=await MSAL.loginPopup({scopes:SCOPES}); ACCOUNT=r.account; return true} await MSAL.loginRedirect({scopes:SCOPES}); return false }
async function token(){
  try{return (await MSAL.acquireTokenSilent({scopes:SCOPES,account:ACCOUNT})).accessToken}
  catch(e){ if(inFrame) return (await MSAL.acquireTokenPopup({scopes:SCOPES,account:ACCOUNT})).accessToken; await MSAL.acquireTokenRedirect({scopes:SCOPES,account:ACCOUNT}); throw new Error('A renovar a sessão…') }
}
async function g(path){
  const r=await fetch(path.startsWith('http')?path:GRAPH+path,{headers:{Authorization:'Bearer '+await token()}});
  if(!r.ok){let m=''; try{m=(await r.json()).error.message}catch(e){} const e=new Error('o SharePoint respondeu '+r.status+(m?' ('+m+')':'')); e.status=r.status; throw e}
  return r.json();
}
const enc=p=>p.split('/').filter(Boolean).map(encodeURIComponent).join('/');
async function openRoot(){
  if(CFG.pastaUrl){ const b=btoa(unescape(encodeURIComponent(CFG.pastaUrl))).replace(/=+$/,'').replace(/\//g,'_').replace(/\+/g,'-');
    const it=await g('/shares/u!'+b+'/driveItem'); SP.drive=it.parentReference.driveId; SP.root=it.id; SP.webUrl=it.webUrl; return }
  const site=await g('/sites/'+CFG.sharepointHost+':/'+enc(CFG.sitePath)+'?$select=id,webUrl');
  const drives=(await g('/sites/'+site.id+'/drives?$select=id,name,webUrl')).value;
  const want=normK(CFG.biblioteca||'Documentos');
  const d=drives.find(x=>normK(x.name)===want)||drives.find(x=>normK(decodeURIComponent((x.webUrl||'').split('/').pop()))===want);
  if(!d) throw new Error('não encontrei a biblioteca "'+(CFG.biblioteca||'Documentos')+'" no site (bibliotecas: '+drives.map(x=>x.name).join(', ')+')');
  SP.drive=d.id;
  const root=CFG.pasta?await g('/drives/'+d.id+'/root:/'+enc(CFG.pasta)):await g('/drives/'+d.id+'/root');
  SP.root=root.id; SP.webUrl=root.webUrl;
}
async function children(id){
  let out=[], url='/drives/'+SP.drive+'/items/'+id+'/children?$top=200';
  while(url){const r=await g(url); out=out.concat(r.value||[]); url=r['@odata.nextLink']||null}
  return out;
}
async function listXlsx(id,path,depth){
  let out=[];
  for(const it of await children(id)){
    if(it.folder&&depth<4){ if(/^(arquivo|archive|old|antigos?)$/i.test(it.name.trim())) continue; out=out.concat(await listXlsx(it.id,path+it.name+'/',depth+1)) }
    else if(it.file&&/\.xls[xm]$/i.test(it.name)&&!/^~\$/.test(it.name)) out.push({id:it.id,name:it.name,path,eTag:it.eTag||it.lastModifiedDateTime,mod:it.lastModifiedDateTime,webUrl:it.webUrl,dl:it['@microsoft.graph.downloadUrl']||null,size:it.size});
  }
  return out;
}
async function download(f){
  let r;
  if(f.dl) r=await fetch(f.dl); 
  if(!r||!r.ok) r=await fetch(GRAPH+'/drives/'+SP.drive+'/items/'+f.id+'/content',{headers:{Authorization:'Bearer '+await token()}});
  if(!r.ok) throw new Error('não foi possível descarregar ('+r.status+')');
  return new Uint8Array(await r.arrayBuffer());
}
/* cache local (por utilizador e browser): evita voltar a descarregar ficheiros que não mudaram */
const cget=k=>{try{const v=localStorage.getItem('eo_c_'+k); return v?JSON.parse(v):null}catch(e){return null}};
const cset=(k,v)=>{try{localStorage.setItem('eo_c_'+k,JSON.stringify(v))}catch(e){}};
function splitName(n){const m=n.match(/^\s*([A-Za-z0-9_]{2,8})\s*[-–·]\s*(.+)$/); return m?[m[1].toUpperCase(),m[2].trim()]:[n.trim().toUpperCase().replace(/[^A-Z0-9_]/g,'').slice(0,8)||n,n.trim()]}
async function loadUnits(){
  const its=(await children(SP.root)).filter(x=>x.folder).sort((a,b)=>a.name.localeCompare(b.name,'pt'));
  const o={}; for(const it of its){const [code,name]=splitName(it.name); o[code]={name,folderId:it.id,webUrl:it.webUrl,loaded:false,budget:null,files:[],bfile:null}}
  S.units=o;
}
async function loadUnit(code){
  const U=S.units[code]; S.busy=true; render();
  try{
    flash('A ler a pasta '+code+' · '+U.name+' no SharePoint…');
    const fs=await listXlsx(U.folderId,'',0); const pool=[]; let done=0;
    const kindOf=async f=>{ const c=cget(f.id); if(c&&c.eTag===f.eTag&&c.kind) return c.kind;
      const buf=await download(f); f.buf=buf; const wb=XLSX.read(buf,{type:'array',bookSheets:true}); const sn=wb.SheetNames.map(x=>x.toLowerCase());
      const k=sn.includes('orc_2027')?'budget':(sn.includes('base')?'fte':'outro'); cset(f.id,{eTag:f.eTag,kind:k}); return k };
    for(const f of fs){ try{f.kind=await kindOf(f)}catch(e){f.kind='erro';f.err=e.message} done++; flash('A ler a pasta '+code+' no SharePoint… '+done+' de '+fs.length+' ficheiros') }
    const buds=fs.filter(f=>f.kind==='budget').sort((a,b)=>b.mod.localeCompare(a.mod));
    fs.forEach(f=>{f.status=f.kind==='outro'?'Ignorado: não é base de orçamento nem ficheiro de FTE':(f.kind==='erro'?'Erro: '+f.err:'')});
    buds.slice(1).forEach(f=>f.status='Ignorado: há uma base de orçamento mais recente');
    U.budget=null; U.bfile=buds[0]||null; S.months[code]={};
    if(U.bfile){ const f=U.bfile, c=cget('b_'+f.id);
      try{ if(c&&c.eTag===f.eTag) U.budget=c.data; else { U.budget=parseBudget(f.buf||await download(f)); delete U.budget.titulo; cset('b_'+f.id,{eTag:f.eTag,data:U.budget}) } f.status='Usado (base de orçamento)'; }
      catch(e){ f.status='Erro: '+e.message; U.budget=null } }
    if(U.budget){
      const best={};
      for(const f of fs.filter(x=>x.kind==='fte')){
        const ck='m_'+f.id, c=cget(ck); let doc=null;
        try{ if(c&&c.eTag===f.eTag&&c.bud===U.bfile.eTag) doc=c.data; else { doc=parseFte(f.buf||await download(f),U.budget); cset(ck,{eTag:f.eTag,bud:U.bfile.eTag,data:doc}) } }
        catch(e){ f.status='Erro: '+e.message; continue }
        doc.file=f.name; doc.path=f.path; doc.loadedAt=f.mod; doc.webUrl=f.webUrl; doc.id=doc.ym+'_'+String(doc.soc).replace(/[^A-Za-z0-9]/g,'');
        f.soc=doc.soc; f.ym=doc.ym;
        const prev=best[doc.id], hasF=d=>(d.hc||[]).length>0, per=' para '+MESL[+doc.ym.slice(5,7)-1]+' de '+doc.ym.slice(0,4);
        const why=x=>hasF(x.doc)&&!hasF(doc)?'Ignorado: há outro ficheiro da sociedade '+doc.soc+per+' com a folha FTE (trabalho temporário)':'Ignorado: há um ficheiro mais recente da sociedade '+doc.soc+per;
        if(prev&&(hasF(prev.doc)!==hasF(doc)?hasF(prev.doc):prev.f.mod>=f.mod)){ f.status=why(prev); continue }
        if(prev) prev.f.status=hasF(doc)&&!hasF(prev.doc)?'Ignorado: há outro ficheiro da sociedade '+doc.soc+per+' com a folha FTE (trabalho temporário)':'Ignorado: há um ficheiro mais recente da sociedade '+doc.soc+per;
        best[doc.id]={f,doc}; f.status=hasF(doc)?'Usado':'Usado (sem folha FTE: o trabalho temporário deste mês fica a zero)';
      }
      for(const k in best) S.months[code][k]=best[k].doc;
    }
    fs.forEach(f=>{delete f.buf}); U.files=fs; U.loaded=true; U.readAt=new Date().toISOString();
    const nb=fs.filter(f=>/^Erro/.test(f.status)).length;
    flash(U.budget?(nb?nb+' ficheiro(s) com erro: ver a lista de ficheiros no fim da página.':''):(U.bfile?'A base de orçamento tem erros: ver a lista de ficheiros no fim da página.':'Não encontrei a base de orçamento na pasta desta unidade (um Excel com a folha Orc_2027).'),!!nb||!U.budget);
  }catch(e){ flash('Não foi possível ler a pasta da unidade: '+e.message,true) }
  S.busy=false; pickMonth(); render();
}
async function setUnit(u){S.unit=u; pref('unit',u||''); S.ym=null; S.open=new Set(); if(u&&S.units[u]&&!S.units[u].loaded) await loadUnit(u); pickMonth(); render()}
async function boot(){
  render();
  if(!window.msal){S.loaded=true; flash('Não foi possível carregar a biblioteca de autenticação da Microsoft (lib/msal-browser.min.js).',true); render(); return}
  if(!CFG.clientId||/[X]{4}/.test(CFG.clientId+CFG.tenantId)){S.loaded=true; flash('Falta preencher o ficheiro config.js (tenantId, clientId e localização da pasta no SharePoint). Ver o LEIA-ME.',true); render(); return}
  try{
    if(!(await initAuth())){S.needLogin=true; S.loaded=true; render(); return}
    await start();
  }catch(e){S.loaded=true; flash('Erro de autenticação: '+e.message,true); render()}
}
async function start(){
  S.needLogin=false; S.loaded=false; render();
  try{ flash('A abrir a pasta de controlo orçamental no SharePoint…'); await openRoot(); await loadUnits(); S.loaded=true; flash('');
    const ids=Object.keys(S.units).sort(); const p=pref('unit'); await setUnit(S.units[p]?p:(ids[0]||null)) }
  catch(e){ S.loaded=true; flash('Não foi possível abrir a pasta no SharePoint: '+e.message+'. Confirme o config.js e as permissões.',true); render() }
}

/* ---------- cálculo da comparação: mês, acumulado ou estimativa de fecho ---------- */
function compare(mode){
  mode=mode||S.mode;
  const bud=S.units[S.unit].budget; if(!S.ym||!docsOf(S.ym).length) return null;
  const yr=S.ym.slice(0,4), mi=+S.ym.slice(5,7)-1, fecho=mode==='fecho';
  const yms=mode==='mes'?[S.ym]:ymList().filter(k=>k.slice(0,4)===yr&&k<=S.ym);
  const mis=yms.map(k=>+k.slice(5,7)-1), n=yms.length;
  const bm=fecho?[0,1,2,3,4,5,6,7,8,9,10,11]:mis, nb=bm.length, rem=fecho?bm.filter(m=>!mis.includes(m)):[];
  const keys=new Map(); const get=(u,a,d,f,v)=>{const k=[u,a,d,f,v].join('|'); let o=keys.get(k); if(!o){o={u,a,d,f,v,bf:0,bc:0,rf:0,rc:0,ry:0,by:0,eb:0};keys.set(k,o)} return o};
  const bg=zg(), rg=zg();
  for(const l of bud.lines){const o=get(l.u,l.a,l.d,l.f,l.v); for(const m of bm){o.bf+=l.fp[m]/nb;o.bc+=l.c[m]} for(const m of mis) o.by+=l.c[m]; for(const m of rem){o.rf+=l.fp[m]/nb;o.eb+=l.c[m]}}
  for(const m of bm) for(let i=0;i<NG;i++) bg[i]+=bud.rub[m][i];
  for(const x of bud.outros){const o=get(x.u,x.a,x.d,'OUTROS CUSTOS ('+x.r.toUpperCase()+')','—'); for(const m of bm) o.bc+=x.c[m]; for(const m of mis) o.by+=x.c[m]; for(const m of rem) o.eb+=x.c[m]}
  const socs=new Set();
  for(const k of yms) for(const dc of docsOf(k)){socs.add(dc.soc); for(const r of dc.rows){const o=get(r.u||'',r.a,r.d,r.f,r.v); o.rf+=r.fte/nb;o.rc+=r.cost;o.ry+=r.cost; for(let i=0;i<NG;i++) rg[i]+=num(r.g[i])}}
  let kt=1;
  if(fecho){ /* meses em falta: orçamento, ou orçamento ajustado ao desvio acumulado da área */
    const ar=new Map(); for(const o of keys.values()){const k=o.u+'|'+o.a; const x=ar.get(k)||{ry:0,by:0}; x.ry+=o.ry;x.by+=o.by; ar.set(k,x)}
    let e0=0,e1=0;
    for(const o of keys.values()){const x=ar.get(o.u+'|'+o.a); const k=S.est==='tend'&&x.ry>0&&x.by>0?Math.max(0.5,Math.min(1.5,x.ry/x.by)):1; e0+=o.eb; o.eb*=k; e1+=o.eb; o.rc+=o.eb}
    kt=e0?e1/e0:1; for(const m of rem) for(let i=0;i<NG;i++) rg[i]+=bud.rub[m][i]*kt;
  }
  const multi=bud.univs.length>1; const N=(m,k,mk)=>{let o=m.get(k); if(!o){o=mk();m.set(k,o)} return o};
  const us=new Map(); const Z=()=>({bf:0,bc:0,rf:0,rc:0,ry:0,eb:0});
  for(const o of keys.values()){
    const U=N(us,o.u,()=>Object.assign({u:o.u,areas:new Map()},Z()));
    const A=N(U.areas,o.a,()=>Object.assign({u:o.u,a:o.a,depts:new Map()},Z()));
    const D=N(A.depts,o.d,()=>Object.assign({u:o.u,a:o.a,d:o.d,id:[o.u,o.a,o.d].join('|'),rows:[]},Z()));
    for(const x of [U,A,D]){x.bf+=o.bf;x.bc+=o.bc;x.rf+=o.rf;x.rc+=o.rc;x.ry+=o.ry;x.eb+=o.eb} D.rows.push(o)}
  const tot=Z(); for(const U of us.values()){tot.bf+=U.bf;tot.bc+=U.bc;tot.rf+=U.rf;tot.rc+=U.rc;tot.ry+=U.ry;tot.eb+=U.eb}
  let y26=0; for(const k in bud.y26) for(const m of bm) y26+=bud.y26[k][m];
  const ao=[...new Set(bud.lines.map(l=>l.u+'|'+l.a))]; const ix=(u,a)=>{const i=ao.indexOf(u+'|'+a); return i<0?999:i};
  const ul=[...us.values()].sort((x,y)=>{const i=bud.univs.indexOf(x.u),j=bud.univs.indexOf(y.u);return (i<0?99:i)-(j<0?99:j)});
  ul.forEach(U=>{U.al=[...U.areas.values()].sort((x,y)=>ix(U.u,x.a)-ix(U.u,y.a)); U.al.forEach(A=>{A.dl=[...A.depts.values()].sort((x,y)=>x.d.localeCompare(y.d,'pt')); A.dl.forEach(D=>D.rows.sort((x,y)=>(Math.abs(y.bc)+Math.abs(y.rc))-(Math.abs(x.bc)+Math.abs(x.rc))))})});
  const semOrc=[...keys.values()].filter(o=>o.ry&&!o.bc&&!o.bf).length;
  const per=mode==='mes'?MESL[mi]+' de '+yr:(mode==='ytd'?(n>1?MES[mis[0]]+'–'+MES[mi]+' '+yr+' ('+n+' meses carregados)':MES[mi]+' '+yr+' (1 mês carregado)'):'fecho de '+yr+' ('+n+(n>1?' meses reais':' mês real')+' + '+rem.length+' estimados)');
  return {mode,fecho,per,yr,mi,yms,mis,rem,n,nb,kt,ul,tot,rg,bg,y26,semOrc,bud,multi,socs:[...socs],docs:docsOf(S.ym)};
}
function filesPanel(U){
  if(!U||!U.files||!U.files.length) return '';
  const fs=U.files.slice().sort((a,b)=>(a.kind==='budget'?0:1)-(b.kind==='budget'?0:1)||String(b.ym||'').localeCompare(String(a.ym||''))||String(a.soc||'').localeCompare(String(b.soc||''))||a.name.localeCompare(b.name));
  let h='<div class="panel"><div class="phead"><h2>Ficheiros lidos da pasta '+esc(S.unit+' · '+U.name)+'</h2><span class="small">Lidos em '+new Date(U.readAt).toLocaleString('pt-PT',{dateStyle:'short',timeStyle:'short'})+'. O mês e a sociedade vêm do próprio ficheiro.</span></div><div class="scroll"><table class="files"><thead><tr><th>Ficheiro</th><th>Subpasta</th><th>Tipo</th><th>Sociedade</th><th>Mês</th><th>Alterado em</th><th>Situação</th></tr></thead><tbody>';
  for(const f of fs){const ok=/^Usado/.test(f.status), err=/^Erro/.test(f.status);
    h+='<tr><td><a href="'+esc(f.webUrl)+'" target="_blank" rel="noopener">'+esc(f.name)+'</a></td><td>'+esc(f.path||'—')+'</td><td>'+({budget:'Base de orçamento',fte:'Ficheiro de FTE',outro:'Outro',erro:'—'}[f.kind]||'—')+'</td><td>'+esc(f.soc||'')+'</td><td>'+(f.ym?MES[+f.ym.slice(5,7)-1]+' '+f.ym.slice(0,4):'')+'</td><td>'+new Date(f.mod).toLocaleString('pt-PT',{dateStyle:'short',timeStyle:'short'})+'</td><td><span class="pill '+(ok?'ok':(err?'over':'ok'))+'">'+esc(f.status||'')+'</span></td></tr>'}
  return h+'</tbody></table></div></div>';
}
function pill(dv,base){ if(!base&&!dv) return '<span class="pill ok">—</span>'; if(!base) return '<span class="pill over">▲ Sem orçamento</span>'; const p=dv/Math.abs(base);
  if(p>0.03) return '<span class="pill over">▲ Acima '+pct(p)+'</span>'; if(p<-0.03) return '<span class="pill under">▼ Abaixo '+pct(p)+'</span>'; return '<span class="pill ok">● Em linha '+pct(p)+'</span>' }
function cells(o){const df=o.rf-o.bf, dc=o.rc-o.bc;
  return '<td>'+fte(o.bf)+'</td><td>'+fte(o.rf)+'</td><td class="'+(df>0.005?'pos':df<-0.005?'neg':'')+'">'+sgn(df,fte)+'</td><td>'+eur(o.bc)+'</td><td>'+eur(o.rc)+'</td><td class="'+(dc>0.5?'pos':dc<-0.5?'neg':'')+'">'+sgn(dc,eur)+'</td><td>'+pill(dc,o.bc)+'</td>'}

/* ---------- gráfico mensal ---------- */
function chart(c){
  const bud=c.bud, yr=c.yr;
  const b=z12(); for(const l of bud.lines) for(let m=0;m<12;m++) b[m]+=l.c[m]; for(const x of bud.outros) for(let m=0;m<12;m++) b[m]+=x.c[m];
  const r=new Array(12).fill(null); for(const d of Object.values(S.months[S.unit]||{})) if(d.ym.slice(0,4)===yr){const m=+d.ym.slice(5,7)-1; r[m]=(r[m]||0)+d.rows.reduce((s,x)=>s+x.cost,0)}
  const max=Math.max(...b,...r.map(x=>x||0),1); const step=Math.pow(10,Math.floor(Math.log10(max))); const top=Math.ceil(max/(step/2))*(step/2);
  const W=1100,H=240,L=52,R=8,T=10,B=26, pw=(W-L-R)/12, y=v=>T+(H-T-B)*(1-v/top);
  let s='<svg viewBox="0 0 '+W+' '+H+'" width="100%" role="img" aria-label="Custo mensal: orçamento e real">';
  for(let i=0;i<=4;i++){const v=top*i/4; s+='<line x1="'+L+'" x2="'+(W-R)+'" y1="'+y(v)+'" y2="'+y(v)+'" stroke="var(--line)" stroke-width="1"/><text x="'+(L-6)+'" y="'+(y(v)+4)+'" text-anchor="end">'+nf0.format(v/1000)+' k€</text>'}
  const bw=Math.min(26,pw*0.3);
  const bar=(x,v,fill)=>{const h=Math.max(0,y(0)-y(v)); return h<4?'':'<path d="M'+x+' '+y(0)+' v'+(-(h-3))+' q0 -3 3 -3 h'+(bw-6)+' q3 0 3 3 v'+(h-3)+' z" fill="'+fill+'"/>'};
  for(let m=0;m<12;m++){const cx=L+pw*m+pw/2, sel=m===c.mi;
    if(sel) s+='<rect x="'+(L+pw*m+2)+'" y="'+T+'" width="'+(pw-4)+'" height="'+(H-T-B)+'" fill="var(--accent-soft)" rx="4"/>';
    s+=bar(cx-bw-1,b[m],'var(--orc)'); if(r[m]!=null&&(!c.fecho||c.mis.includes(m))) s+=bar(cx+1,r[m],'var(--real)'); else if(c.fecho) s+=bar(cx+1,b[m]*c.kt,'var(--est)');
    s+='<text x="'+cx+'" y="'+(H-8)+'" text-anchor="middle"'+(sel?' style="fill:var(--ink);font-weight:600"':'')+'>'+MES[m]+'</text>';
    s+='<rect class="hit" data-m="'+m+'" x="'+(L+pw*m)+'" y="'+T+'" width="'+pw+'" height="'+(H-T)+'" fill="transparent"'+(r[m]!=null?' style="cursor:pointer"':'')+'/>';
  }
  s+='<line x1="'+L+'" x2="'+(W-R)+'" y1="'+y(0)+'" y2="'+y(0)+'" stroke="var(--line2)" stroke-width="1"/></svg>';
  return {svg:s,b,r};
}

/* ---------- desenho ---------- */
function render(){
  const us=Object.keys(S.units).sort(); const su=$('selUnit');
  su.innerHTML=us.length?us.map(u=>'<option value="'+esc(u)+'"'+(u===S.unit?' selected':'')+'>'+esc(u+' · '+(S.units[u].name||''))+'</option>').join(''):'<option>—</option>'; su.disabled=!us.length;
  const ks=S.unit?ymList().reverse():[]; const sm=$('selMonth');
  sm.innerHTML=ks.length?ks.map(k=>'<option value="'+k+'"'+(k===S.ym?' selected':'')+'>'+MESL[+k.slice(5,7)-1]+' '+k.slice(0,4)+'</option>').join(''):'<option>—</option>'; sm.disabled=!ks.length;
  $('btnMes').setAttribute('aria-pressed',S.mode==='mes'); $('btnYtd').setAttribute('aria-pressed',S.mode==='ytd'); $('btnFecho').setAttribute('aria-pressed',S.mode==='fecho'); $('lblEst').hidden=S.mode!=='fecho'; $('selEst').value=S.est;
  const temMes=!!(S.unit&&S.ym&&docsOf(S.ym).length); $('btnXls').hidden=!temMes; $('btnPpt').hidden=!temMes;
  $('btnRefresh').hidden=!S.unit||S.needLogin; $('btnRefresh').disabled=S.busy; const af=$('aFolder'); const UU=S.units[S.unit]; af.hidden=!UU; if(UU) af.href=UU.webUrl;
  $('who').textContent=ACCOUNT?(ACCOUNT.name||ACCOUNT.username):''; $('btnLogout').hidden=!ACCOUNT;
  const el=$('content');
  if(S.needLogin){el.innerHTML='<div class="panel empty"><h2>Entrar</h2><p>A app lê as bases de orçamento e os ficheiros de FTE na pasta de controlo orçamental do SharePoint, com a sua conta Microsoft.</p><div class="row" style="justify-content:center"><button class="primary" id="btnLogin">Entrar com a conta Microsoft</button></div></div>'; $('btnLogin').onclick=async()=>{try{if(await login()) await start()}catch(e){flash('Não foi possível entrar: '+e.message,true)}}; return}
  if(!S.loaded||S.busy){el.innerHTML='<div class="panel empty">A ler o SharePoint…</div>';return}
  if(!S.unit){el.innerHTML='<div class="panel empty"><h2>Ainda não há unidades na pasta</h2><ol><li>Crie na pasta de controlo orçamental uma pasta por unidade, com o código e o nome (ex.: <b>PDR - Zona PDR</b>).</li><li>Coloque nela a base de orçamento simplificada (Excel com a folha Orc_2027).</li><li>Coloque os ficheiros de FTE de cada mês (folhas FTE e BASE), em qualquer subpasta; o mês e a sociedade são lidos do próprio ficheiro.</li></ol></div>';return}
  const UN=S.units[S.unit];
  if(!UN.budget){el.innerHTML='<div class="panel empty"><h2>'+esc(S.unit+' · '+UN.name)+': sem base de orçamento</h2><p>Coloque na pasta da unidade a base de orçamento simplificada (Excel com a folha Orc_2027) e carregue em Atualizar.</p></div>'+filesPanel(UN);return}
  const c=compare();
  if(!c){el.innerHTML='<div class="panel empty"><h2>'+esc(UN.name||S.unit)+': base de orçamento lida, sem ficheiros de FTE</h2><p>Coloque os ficheiros de FTE do mês na pasta da unidade e carregue em Atualizar.</p></div>'+filesPanel(UN);return}
  const t=c.tot, dc=t.rc-t.bc, df=t.rf-t.bf, per=c.per, lr=c.fecho?'estimado':'real', lrs=c.fecho?'est.':'real';
  let h='';
  if(+c.yr!==c.bud.year) h+='<div class="note">O ficheiro carregado é de '+c.yr+'. Está comparado com o orçamento de '+c.bud.year+' do mesmo mês, como referência. A partir de janeiro de '+c.bud.year+' a comparação é direta.</div>';
  if(c.fecho) h+='<div class="note">Estimativa de fecho: os '+c.n+' meses carregados entram ao valor real; nos '+c.rem.length+' em falta, '+estTxt()+'.</div>';
  if(c.multi) h+='<div class="note">Esta unidade tem vários universos ('+esc(c.bud.univs.join(', '))+'). Sociedades com ficheiro de FTE carregado neste período: '+esc(c.socs.join(', '))+'. Os universos e áreas sem ficheiro carregado aparecem só com orçamento. Orçamento e real são custos próprios, antes das imputações entre universos e para fora da zona (essas estão na folha Movimentos da base de orçamento).</div>';
  h+='<div class="kpis">'
   +'<div class="kpi"><div class="l">Custo '+lr+' · '+esc(per)+'</div><div class="v">'+eur(t.rc)+'</div><div class="d">Orçamento '+eur(t.bc)+'</div></div>'
   +'<div class="kpi"><div class="l">Desvio de custo</div><div class="v">'+sgn(dc,eur)+'</div><div class="d">'+pill(dc,t.bc)+'</div></div>'
   +'<div class="kpi"><div class="l">FTE '+lr+(c.mode!=='mes'?' (média)':'')+'</div><div class="v">'+fte(t.rf)+'</div><div class="d">Orçamento '+fte(t.bf)+' · desvio '+sgn(df,fte)+'</div></div>'
   +'<div class="kpi"><div class="l">Custo por FTE</div><div class="v">'+eur(t.rf?t.rc/t.rf/c.nb:0)+'</div><div class="d">Orçamento '+eur(t.bf?t.bc/t.bf/c.nb:0)+' por FTE·mês</div></div></div>';
  const ch=chart(c);
  h+='<div class="panel"><div class="phead"><h2>Custo mensal · orçamento '+c.bud.year+' e real '+c.yr+'</h2><div class="legend"><span><span class="sw" style="background:var(--orc)"></span>Orçamento</span><span><span class="sw" style="background:var(--real)"></span>Real</span>'+(c.fecho?'<span><span class="sw" style="background:var(--est)"></span>Estimativa</span>':'')+'</div></div><div class="chartbox" id="chartbox">'+ch.svg+'<div class="tip" id="tip" hidden></div></div></div>';
  h+='<div class="panel"><div class="phead"><h2>Por '+(c.multi?'universo, ':'')+'área, departamento e função · '+esc(per)+'</h2><span class="small">Clique num departamento para ver as funções. FTE do orçamento após absentismo.</span></div><div class="scroll"><table><thead><tr><th>'+(c.multi?'Universo / área':'Área')+' / departamento / função</th><th>FTE orç.</th><th>FTE '+lrs+'</th><th>Δ FTE</th><th>Custo orç.</th><th>Custo '+lrs+'</th><th>Δ €</th><th>Desvio</th></tr></thead><tbody>';
  for(const U of c.ul){ if(c.fecho) h+='<div class="note">Estimativa de fecho: os '+c.n+' meses carregados entram ao valor real; nos '+c.rem.length+' em falta, '+estTxt()+'.</div>';
  if(c.multi) h+='<tr class="univ"><td>'+esc(U.u||'Sem universo')+'</td>'+cells(U)+'</tr>';
    for(const A of U.al){ h+='<tr class="area"><td>'+esc(A.a)+'</td>'+cells(A)+'</tr>';
      for(const D of A.dl){const op=S.open.has(D.id); h+='<tr class="dept" tabindex="0" data-d="'+esc(D.id)+'" aria-expanded="'+op+'"><td><span class="car">'+(op?'▾':'▸')+'</span>'+esc(D.d)+'</td>'+cells(D)+'</tr>';
        if(op) for(const o of D.rows) h+='<tr class="fn"><td>'+esc(o.f==='—'?'':o.f)+(o.v!=='—'?'<span class="tag">'+esc(o.v)+'</span>':'')+(o.ry&&!o.bc&&!o.bf?'<span class="tag">sem orçamento</span>':'')+'</td>'+cells(o)+'</tr>' } } }
  h+='<tr class="tot"><td>Total da unidade</td>'+cells(t)+'</tr></tbody></table></div></div>';
  h+='<div class="two"><div class="panel"><div class="phead"><h2>Por rubrica de custo · '+esc(per)+'</h2></div><div class="scroll"><table><thead><tr><th>Rubrica</th><th>Orçamento</th><th>'+(c.fecho?'Estimado':'Real')+'</th><th>Δ €</th><th>Peso</th></tr></thead><tbody>';
  const rt=c.rg.reduce((a,b)=>a+b,0), bt=c.bg.reduce((a,b)=>a+b,0);
  GRUPOS.forEach((g,i)=>{ if(i===9&&!c.bg[i]&&!c.rg[i]) return; const d=c.rg[i]-c.bg[i]; h+='<tr><td>'+esc(g)+'</td><td>'+eur(c.bg[i])+'</td><td>'+eur(c.rg[i])+'</td><td class="'+(d>0.5?'pos':d<-0.5?'neg':'')+'">'+sgn(d,eur)+'</td><td>'+(rt?nf1.format(c.rg[i]/rt*100)+'%':'—')+'</td></tr>'});
  h+='<tr class="tot"><td>Total</td><td>'+eur(bt)+'</td><td>'+eur(rt)+'</td><td>'+sgn(rt-bt,eur)+'</td><td></td></tr></tbody></table></div><p class="small" style="margin:10px 0 0">No orçamento, os acertos ao vencimento mínimo e as revisões individuais estão no vencimento base, as ajudas de custo nos subsídios, os feriados no trabalho suplementar e feriados e os outros custos em valor nos prémios.</p></div>';
  const ds=c.docs, sum=f=>ds.reduce((s,d)=>s+f(d),0), sd=[].concat(...ds.map(d=>d.semDept||[]));
  h+='<div class="panel"><div class="phead"><h2>Ficheiros de '+MESL[c.mi]+' de '+c.yr+'</h2></div><dl>'
   +'<dt>Ficheiros</dt><dd>'+ds.map(d=>esc((d.soc||'')+': '+(d.file||'—'))).join('<br>')+'</dd>'
   +'<dt>Última alteração no SharePoint</dt><dd>'+(ds[0].loadedAt?new Date(ds.map(d=>d.loadedAt).sort().pop()).toLocaleString('pt-PT',{dateStyle:'short',timeStyle:'short'}):'—')+'</dd>'
   +(Object.keys(c.bud.y26).length?'<dt>Mesmo período no fecho 2026</dt><dd>'+eur(c.y26)+'</dd>':'')
   +'<dt>Não recorrentes isolados (fora do custo)</dt><dd>'+eur(sum(d=>d.nr||0))+'</dd>'
   +(sum(d=>d.grat||0)?'<dt>Comissões e gratificações excluídas (não são custo da empresa)</dt><dd>'+eur(sum(d=>d.grat||0))+'</dd>':'')
   +'<dt>Retroativos de meses anteriores (fora do mês)</dt><dd>'+(sum(d=>d.retro?d.retro.n:0)?sum(d=>d.retro.n)+' linhas · '+eur(sum(d=>d.retro.cost)):'nenhum')+'</dd>'
   +'<dt>Pessoas novas (classificadas pelo centro de custo)</dt><dd>'+sum(d=>d.novos||0)+'</dd>'
   +'<dt>Linhas reais sem orçamento na função</dt><dd>'+c.semOrc+'</dd></dl>'
   +(sd.length?'<p class="note warn" style="margin:12px 0 0">Departamentos ou centros de custo sem correspondência no orçamento: '+esc(sd.join(', '))+'. Acrescente-os à folha Mapa_CC da base de orçamento e volte a carregar.</p>':'')
   +'<p class="small" style="margin:12px 0 0">Custo real = CustoTotal da folha BASE sem os não recorrentes (banco de horas e indemnizações por caducidade, anulados contabilisticamente), mais o trabalho temporário da folha FTE. Só entram as linhas imputadas ao mês.</p>'
   +(S.canWrite?'<div class="row"><button id="btnDel">Remover este mês</button></div>':'')+'</div></div>';
  h+=filesPanel(UN);
  el.innerHTML=h;
  el.querySelectorAll('tr.dept').forEach(tr=>{const go=()=>{const d=tr.dataset.d; S.open.has(d)?S.open.delete(d):S.open.add(d); render()}; tr.onclick=go; tr.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();go()}}});
  const tip=$('tip'), box=$('chartbox');
  box.querySelectorAll('.hit').forEach(r=>{const m=+r.dataset.m;
    r.onmousemove=e=>{const bb=box.getBoundingClientRect(); const rv=ch.r[m]; tip.innerHTML='<b>'+MESL[m]+'</b><br>Orçamento '+c.bud.year+': '+eur(ch.b[m])+(c.fecho&&!c.mis.includes(m)?'<br>Estimativa: '+eur(ch.b[m]*c.kt):rv!=null?'<br>Real '+c.yr+': '+eur(rv)+'<br>Desvio: '+sgn(rv-ch.b[m],eur)+' ('+pct(ch.b[m]?(rv-ch.b[m])/ch.b[m]:0)+')':'<br>Real: mês não carregado'); tip.hidden=false; const x=e.clientX-bb.left; tip.style.left=Math.max(0,Math.min(bb.width-190,x+12))+'px'; tip.style.top=Math.max(0,e.clientY-bb.top-70)+'px'};
    r.onmouseleave=()=>{tip.hidden=true};
    r.onclick=()=>{const k=c.yr+'-'+String(m+1).padStart(2,'0'); if(docsOf(k).length){S.ym=k;render()}}});
  const bd=$('btnDel'); if(bd) bd.onclick=()=>{$('dlgDelInfo').textContent='Remover '+MESL[c.mi]+' de '+c.yr+' da unidade '+S.unit+' ('+ds.length+(ds.length>1?' ficheiros':' ficheiro')+')? Os ficheiros podem ser carregados de novo mais tarde.'; $('dlgDel').showModal()};
}

/* ---------- exportação para Excel e PowerPoint ---------- */
const VIEWS=[['mes','Mês'],['ytd','Acumulado'],['fecho','Estimativa de fecho']];
const estTxt=()=>S.est==='tend'?'meses em falta = orçamento ajustado ao desvio acumulado de cada área (entre −50% e +50%)':'meses em falta = orçamento';
async function saveFile(name,data){
  const a=document.createElement('a'); a.href=URL.createObjectURL(data instanceof Blob?data:new Blob([data])); a.download=name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(()=>URL.revokeObjectURL(a.href),4000); flash('Ficheiro exportado: '+name+'.');
}
function flatRows(c){ const out=[]; const R=(nivel,o,u,a,d,f,v)=>out.push({nivel,u,a,d,f,v,bf:o.bf,rf:o.rf,bc:o.bc,rc:o.rc,ry:o.ry,eb:o.eb});
  for(const U of c.ul){ if(c.multi) R('Universo',U,U.u,'','','','');
    for(const A of U.al){ R('Área',A,U.u,A.a,'','','');
      for(const D of A.dl){ R('Departamento',D,U.u,A.a,D.d,'','');
        for(const o of D.rows) R('Função',o,U.u,A.a,D.d,o.f==='—'?'':o.f,o.v==='—'?'':o.v) } } }
  out.push(Object.assign({nivel:'Total',u:'',a:'',d:'',f:'',v:''},c.tot)); return out }
function monthly(c){ const bud=c.bud, b=z12(), bf=z12(), r=new Array(12).fill(null), rf=new Array(12).fill(null);
  for(const l of bud.lines) for(let m=0;m<12;m++){b[m]+=l.c[m];bf[m]+=l.fp[m]} for(const x of bud.outros) for(let m=0;m<12;m++) b[m]+=x.c[m];
  for(const d of Object.values(S.months[S.unit]||{})) if(d.ym.slice(0,4)===c.yr&&d.ym<=S.ym){const m=+d.ym.slice(5,7)-1; r[m]=(r[m]||0)+d.rows.reduce((s,x)=>s+x.cost,0); rf[m]=(rf[m]||0)+d.rows.reduce((s,x)=>s+x.fte,0)}
  return {b,bf,r,rf} }
function exportData(){ const cs={}; for(const [k] of VIEWS){cs[k]=compare(k); if(!cs[k]) return null} return cs }
function fileStem(c){return 'Controlo_Orcamental_'+S.unit+'_'+c.yr+'-'+String(c.mi+1).padStart(2,'0')}
async function exportXlsx(){
  const cs=exportData(); if(!cs){flash('Carregue primeiro um ficheiro de FTE.',true);return}
  const c0=cs.mes, un=S.units[S.unit].name||S.unit, wb=XLSX.utils.book_new(), E='#,##0;[Red]-#,##0', F2='0.00;[Red]-0.00', P='0.0%;[Red]-0.0%';
  const fmt=(ws,cols,z,r0)=>{const rg=XLSX.utils.decode_range(ws['!ref']); for(let r=r0;r<=rg.e.r;r++) for(const cI of cols){const cell=ws[XLSX.utils.encode_cell({r,c:cI})]; if(cell&&cell.t==='n') cell.z=z}};
  /* Resumo */
  const kp=VIEWS.map(([k,nm])=>{const t=cs[k].tot; return [nm,cs[k].per,r2(t.bf),r2(t.rf),r2(t.rf-t.bf),r2(t.bc),r2(t.rc),r2(t.rc-t.bc),t.bc?(t.rc-t.bc)/t.bc:0]});
  const ds=c0.docs, sum=f=>ds.reduce((s,d)=>s+f(d),0);
  const res=[['CONTROLO ORÇAMENTAL DE PESSOAL · '+un+' ('+S.unit+')'],['Mês de referência: '+MESL[c0.mi]+' de '+c0.yr+' · orçamento de '+c0.bud.year+' · extraído em '+new Date().toLocaleString('pt-PT',{dateStyle:'short',timeStyle:'short'})],[],
    ['Visão','Período','FTE orçamento','FTE real / estimado','Δ FTE','Custo orçamento (€)','Custo real / estimado (€)','Δ €','Δ %'],...kp,[],
    ['Notas'],['Estimativa de fecho: meses carregados ao valor real; '+estTxt()+'.'],
    ['Custo real: CustoTotal da folha BASE sem não recorrentes (banco de horas e indemnizações por caducidade) e sem comissões e gratificações, mais o trabalho temporário da folha FTE.'],
    ['FTE do orçamento: após absentismo. No acumulado e no fecho, o FTE é a média mensal do período.'],
    ['Ficheiros do mês: '+ds.map(d=>(d.soc||'')+' · '+(d.file||'')).join('; ')],
    ['Não recorrentes isolados no mês (€): '+Math.round(sum(d=>d.nr||0))+' · comissões e gratificações excluídas (€): '+Math.round(sum(d=>d.grat||0))+' · retroativos fora do mês (€): '+Math.round(sum(d=>d.retro?d.retro.cost:0))]];
  if(+c0.yr!==c0.bud.year) res.push(['Atenção: os ficheiros são de '+c0.yr+' e estão comparados com o orçamento de '+c0.bud.year+' do mesmo mês, como referência.']);
  if(c0.multi) res.push(['Sociedades com ficheiro carregado: '+c0.socs.join(', ')+'. Universos e áreas sem ficheiro aparecem só com orçamento.']);
  let ws=XLSX.utils.aoa_to_sheet(res); ws['!cols']=[{wch:22},{wch:44},{wch:14},{wch:18},{wch:10},{wch:20},{wch:24},{wch:14},{wch:9}];
  fmt(ws,[2,3,4],F2,4); fmt(ws,[5,6,7],E,4); fmt(ws,[8],P,4); XLSX.utils.book_append_sheet(wb,ws,'Resumo');
  /* uma folha por visão */
  for(const [k,nm] of VIEWS){ const c=cs[k], lr=c.fecho?'estimado':'real';
    const hd=['Nível','Universo','Área','Departamento','Função','Vínculo','FTE orçamento','FTE '+lr,'Δ FTE','Custo orçamento (€)','Custo '+lr+' (€)','Δ €','Δ %'].concat(c.fecho?['do qual real (€)','do qual estimado (€)']:[]);
    const aoa=[[nm.toUpperCase()+' · '+c.per+' · '+un],[c.fecho?'Estimativa: '+estTxt()+'.':'FTE do orçamento após absentismo.'],[],hd];
    flatRows(c).forEach((x,i)=>{const r=i+5; const row=[x.nivel,x.u,x.a,x.d,x.f,x.v,r3(x.bf),r3(x.rf),{t:'n',f:'H'+r+'-G'+r,v:r3(x.rf-x.bf)},r2(x.bc),r2(x.rc),{t:'n',f:'K'+r+'-J'+r,v:r2(x.rc-x.bc)},{t:'n',f:'IF(J'+r+'=0,0,L'+r+'/ABS(J'+r+'))',v:x.bc?(x.rc-x.bc)/Math.abs(x.bc):0}]; if(c.fecho) row.push(r2(x.ry),r2(x.eb)); aoa.push(row)});
    ws=XLSX.utils.aoa_to_sheet(aoa); ws['!cols']=[{wch:13},{wch:12},{wch:28},{wch:26},{wch:36},{wch:9},{wch:13},{wch:13},{wch:9},{wch:17},{wch:17},{wch:13},{wch:8},{wch:15},{wch:17}];
    ws['!autofilter']={ref:XLSX.utils.encode_range({s:{r:3,c:0},e:{r:aoa.length-1,c:hd.length-1}})}; ws['!freeze']={xSplit:0,ySplit:4};
    fmt(ws,[6,7,8],F2,4); fmt(ws,[9,10,11,13,14],E,4); fmt(ws,[12],P,4); XLSX.utils.book_append_sheet(wb,ws,nm.slice(0,31)) }
  /* rubricas */
  const hr=['Rubrica']; VIEWS.forEach(([k,nm])=>hr.push(nm+' · orçamento (€)',nm+' · '+(k==='fecho'?'estimado':'real')+' (€)',nm+' · Δ €'));
  const ar=[['CUSTO POR RUBRICA · '+un+' · '+MESL[c0.mi]+' de '+c0.yr],[],hr];
  GRUPOS.forEach((g,i)=>{ if(!VIEWS.some(([k])=>cs[k].bg[i]||cs[k].rg[i])) return; const row=[g]; VIEWS.forEach(([k])=>row.push(r2(cs[k].bg[i]),r2(cs[k].rg[i]),r2(cs[k].rg[i]-cs[k].bg[i]))); ar.push(row)});
  const tr=['Total']; VIEWS.forEach(([k])=>{const b=cs[k].bg.reduce((x,y)=>x+y,0), r=cs[k].rg.reduce((x,y)=>x+y,0); tr.push(r2(b),r2(r),r2(r-b))}); ar.push(tr);
  ws=XLSX.utils.aoa_to_sheet(ar); ws['!cols']=[{wch:36}].concat(new Array(9).fill({wch:22})); fmt(ws,[1,2,3,4,5,6,7,8,9],E,3); XLSX.utils.book_append_sheet(wb,ws,'Rubricas');
  /* mensal */
  const M=monthly(cs.fecho), kt=cs.fecho.kt;
  const am=[['EVOLUÇÃO MENSAL · '+un+' · '+c0.yr],['Meses sem ficheiro carregado: estimativa ('+estTxt()+').'],[],['Mês','Situação','Custo orçamento (€)','Custo real / estimado (€)','Δ €','Δ %','FTE orçamento','FTE real','Δ FTE']];
  let sb=0,sr=0; for(let m=0;m<12;m++){const real=M.r[m]!=null, v=real?M.r[m]:M.b[m]*kt; sb+=M.b[m]; sr+=v; const r=m+5;
    am.push([MES[m],real?'Real':'Estimativa',r2(M.b[m]),r2(v),{t:'n',f:'D'+r+'-C'+r,v:r2(v-M.b[m])},{t:'n',f:'IF(C'+r+'=0,0,E'+r+'/C'+r+')',v:M.b[m]?(v-M.b[m])/M.b[m]:0},r3(M.bf[m]),real?r3(M.rf[m]):null,real?{t:'n',f:'H'+r+'-G'+r,v:r3(M.rf[m]-M.bf[m])}:null])}
  am.push(['Total','',{t:'n',f:'SUM(C5:C16)',v:r2(sb)},{t:'n',f:'SUM(D5:D16)',v:r2(sr)},{t:'n',f:'D17-C17',v:r2(sr-sb)},{t:'n',f:'IF(C17=0,0,E17/C17)',v:sb?(sr-sb)/sb:0}]);
  ws=XLSX.utils.aoa_to_sheet(am); ws['!cols']=[{wch:8},{wch:12},{wch:20},{wch:24},{wch:13},{wch:9},{wch:15},{wch:10},{wch:9}]; fmt(ws,[2,3,4],E,4); fmt(ws,[5],P,4); fmt(ws,[6,7,8],F2,4); XLSX.utils.book_append_sheet(wb,ws,'Mensal');
  const buf=XLSX.write(wb,{bookType:'xlsx',type:'array',compression:true});
  await saveFile(fileStem(c0)+'.xlsx',new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
}
async function exportPptx(){
  const cs=exportData(); if(!cs){flash('Carregue primeiro um ficheiro de FTE.',true);return}
  if(!window.PptxGenJS){flash('Não foi possível carregar o gerador de PowerPoint. Verifique a ligação e volte a abrir a página.',true);return}
  const c0=cs.mes, un=S.units[S.unit].name||S.unit, p=new PptxGenJS(); p.layout='LAYOUT_WIDE';
  const INK='0F1B1E',INK2='4B5A5E',ACC='17616F',SOFT='E3EFF1',LINE='C5D0D2',RED='B42323',BG='F6F8F8',FONT='Arial';
  const e0=v=>nf0.format(Math.round(v||0)), f2=v=>nf2.format(v||0), sg=(v,f)=>(v>0?'+':'')+f(v), pc=(d,b)=>b?pct(d/Math.abs(b)):'—';
  const col=d=>Math.abs(d)<0.5?INK:(d>0?RED:ACC);
  const head=(s,t,sub)=>{s.background={color:'FFFFFF'}; s.addText(t,{x:0.5,y:0.35,w:12.3,h:0.6,fontFace:FONT,fontSize:24,bold:true,color:INK}); if(sub) s.addText(sub,{x:0.5,y:0.95,w:12.3,h:0.35,fontFace:FONT,fontSize:12,color:INK2}); s.addShape(p.ShapeType.line,{x:0.5,y:1.38,w:12.33,h:0,line:{color:LINE,width:1}});
    s.addText(un+' · '+MESL[c0.mi]+' de '+c0.yr,{x:0.5,y:7.0,w:8,h:0.3,fontFace:FONT,fontSize:9,color:INK2}); s.slideNumber={x:12.2,y:7.0,w:0.6,h:0.3,fontFace:FONT,fontSize:9,color:INK2}};
  const H=t=>({text:t,options:{bold:true,color:'FFFFFF',fill:{color:ACC},fontFace:FONT,fontSize:10,align:'right',valign:'middle'}});
  const H0=t=>{const h=H(t); h.options.align='left'; return h};
  const C=(t,o)=>({text:t,options:Object.assign({fontFace:FONT,fontSize:10,color:INK,align:'right',valign:'middle'},o||{})});
  const rowOf=(label,o,opt)=>{const dc=o.rc-o.bc, df=o.rf-o.bf, b=Object.assign({},opt||{}); return [C(label,Object.assign({align:'left'},b)),C(f2(o.bf),b),C(f2(o.rf),b),C(sg(df,f2),Object.assign({},b,{color:Math.abs(df)<0.005?INK:(df>0?RED:ACC)})),C(e0(o.bc),b),C(e0(o.rc),b),C(sg(dc,e0),Object.assign({},b,{color:col(dc)})),C(pc(dc,o.bc),Object.assign({},b,{color:col(dc)}))]};
  const cut=(t,n)=>t.length>n?t.slice(0,n-1)+'…':t;
  const TOT={bold:true,fill:{color:SOFT}}, BORDER={type:'solid',color:LINE,pt:0.5};
  /* 1 · capa */
  let s=p.addSlide(); s.background={color:ACC};
  s.addText('Controlo orçamental de pessoal',{x:0.7,y:2.3,w:11.9,h:0.9,fontFace:FONT,fontSize:38,bold:true,color:'FFFFFF'});
  s.addText(un+' ('+S.unit+')',{x:0.7,y:3.25,w:11.9,h:0.6,fontFace:FONT,fontSize:24,color:'FFFFFF'});
  s.addText('Mês, acumulado e estimativa de fecho · '+MESL[c0.mi]+' de '+c0.yr+' · orçamento de '+c0.bud.year,{x:0.7,y:4.0,w:11.9,h:0.4,fontFace:FONT,fontSize:14,color:'D5E8EB'});
  s.addText('Extraído em '+new Date().toLocaleDateString('pt-PT'),{x:0.7,y:6.6,w:6,h:0.3,fontFace:FONT,fontSize:10,color:'D5E8EB'});
  /* 2 · síntese */
  s=p.addSlide(); const tf=cs.fecho.tot, dF=tf.rc-tf.bc;
  head(s,'Estimativa de fecho '+(Math.abs(dF)<0.5?'em linha com o':(dF>0?'acima do':'abaixo do'))+' orçamento em '+e0(Math.abs(dF))+' € ('+pc(dF,tf.bc)+')','Custo com pessoal e FTE nas três visões');
  VIEWS.forEach(([k,nm],i)=>{const t=cs[k].tot, d=t.rc-t.bc, x=0.5+i*4.18;
    s.addShape(p.ShapeType.rect,{x,y:1.65,w:3.97,h:2.25,fill:{color:BG},line:{color:LINE,width:0.75}});
    s.addText(nm.toUpperCase(),{x:x+0.2,y:1.75,w:3.6,h:0.3,fontFace:FONT,fontSize:10,bold:true,color:INK2});
    s.addText(e0(t.rc)+' €',{x:x+0.2,y:2.05,w:3.6,h:0.6,fontFace:FONT,fontSize:26,bold:true,color:INK});
    s.addText('Orçamento '+e0(t.bc)+' €',{x:x+0.2,y:2.65,w:3.6,h:0.3,fontFace:FONT,fontSize:11,color:INK2});
    s.addText((d>0?'▲ ':'▼ ')+sg(d,e0)+' € ('+pc(d,t.bc)+')',{x:x+0.2,y:2.98,w:3.6,h:0.35,fontFace:FONT,fontSize:13,bold:true,color:col(d)});
    s.addText('FTE '+f2(t.rf)+' · orçamento '+f2(t.bf)+' ('+sg(t.rf-t.bf,f2)+')',{x:x+0.2,y:3.4,w:3.6,h:0.3,fontFace:FONT,fontSize:10,color:INK2}) });
  const sy=[[H0('Visão'),H('FTE orç.'),H('FTE real / est.'),H('Δ FTE'),H('Custo orç. (€)'),H('Custo real / est. (€)'),H('Δ €'),H('Δ %')]];
  VIEWS.forEach(([k,nm])=>sy.push(rowOf(nm+' · '+cs[k].per,cs[k].tot)));
  s.addTable(sy,{x:0.5,y:4.2,w:12.33,colW:[4.3,1.0,1.3,0.9,1.4,1.5,1.0,0.93],rowH:0.36,border:BORDER});
  s.addText('Estimativa de fecho: meses carregados ao valor real; '+estTxt()+'.'+(+c0.yr!==c0.bud.year?' Ficheiros de '+c0.yr+' comparados com o orçamento de '+c0.bud.year+' do mesmo mês, como referência.':''),{x:0.5,y:6.05,w:12.33,h:0.6,fontFace:FONT,fontSize:10,color:INK2,valign:'top'});
  /* 3 · evolução mensal */
  s=p.addSlide(); head(s,'Evolução mensal do custo: orçamento, real e estimativa','Meses sem ficheiro carregado ao valor estimado');
  const M=monthly(cs.fecho), kt=cs.fecho.kt;
  s.addChart(p.charts.BAR,[{name:'Orçamento',labels:MES,values:M.b.map(Math.round)},{name:'Real',labels:MES,values:M.r.map(v=>v==null?0:Math.round(v))},{name:'Estimativa',labels:MES,values:M.r.map((v,m)=>v==null?Math.round(M.b[m]*kt):0)}],
    {x:0.5,y:1.55,w:12.33,h:5.3,barDir:'col',barGrouping:'clustered',barGapWidthPct:60,chartColors:['AAB6B9','2A78D6','9EC5F4'],showLegend:true,legendPos:'b',legendFontFace:FONT,legendFontSize:10,catAxisLabelFontFace:FONT,catAxisLabelFontSize:10,valAxisLabelFontFace:FONT,valAxisLabelFontSize:10,valAxisLabelFormatCode:'#,##0',valGridLine:{color:'E1E6E7',size:0.5},catGridLine:{style:'none'}});
  /* 4–9 · por área e maiores desvios, em cada visão */
  for(const [k,nm] of VIEWS){ const c=cs[k], lr=c.fecho?'est.':'real';
    const hdr=l=>[H0(l),H('FTE orç.'),H('FTE '+lr),H('Δ FTE'),H('Custo orç. (€)'),H('Custo '+lr+' (€)'),H('Δ €'),H('Δ %')];
    const rows=[]; for(const U of c.ul){ if(c.multi) rows.push(rowOf(U.u||'Sem universo',U,{bold:true})); for(const A of U.al) rows.push(rowOf(cut((c.multi?'    ':'')+A.a,56),A)) }
    for(let i=0;i<rows.length||i===0;i+=13){ s=p.addSlide(); head(s,nm+': '+(c.multi?'universos e áreas':'áreas')+(i?' (continuação)':''),c.per.charAt(0).toUpperCase()+c.per.slice(1));
      const part=[hdr(c.multi?'Universo / área':'Área')].concat(rows.slice(i,i+13)); if(i+13>=rows.length) part.push(rowOf('Total',c.tot,TOT));
      s.addTable(part,{x:0.5,y:1.6,w:12.33,colW:[4.3,1.0,1.1,0.9,1.5,1.5,1.1,0.93],rowH:0.32,border:BORDER}) }
    const dl=[]; for(const U of c.ul) for(const A of U.al) for(const D of A.dl) if(Math.abs(D.rc-D.bc)>=1) dl.push(D);
    dl.sort((a,b)=>Math.abs(b.rc-b.bc)-Math.abs(a.rc-a.bc));
    s=p.addSlide(); head(s,nm+': os 10 maiores desvios de custo por departamento',c.per.charAt(0).toUpperCase()+c.per.slice(1));
    const part=[hdr('Departamento')].concat(dl.slice(0,10).map(D=>rowOf(cut(D.d+'  ·  '+(c.multi?D.u+' / ':'')+D.a,56),D)));
    if(dl.length) s.addTable(part,{x:0.5,y:1.6,w:12.33,colW:[4.3,1.0,1.1,0.9,1.5,1.5,1.1,0.93],rowH:0.34,border:BORDER}); else s.addText('Sem desvios de custo por departamento neste período.',{x:0.5,y:1.7,w:12,h:0.4,fontFace:FONT,fontSize:12,color:INK2});
  }
  /* rubricas */
  s=p.addSlide(); head(s,'Custo por rubrica nas três visões','Orçamento, real ou estimado e desvio em euros');
  const rr=[[H0('Rubrica')].concat(...VIEWS.map(([k,nm])=>[H({mes:'Mês',ytd:'Acum.',fecho:'Fecho'}[k]+' orç.'),H(k==='fecho'?'Fecho est.':({mes:'Mês',ytd:'Acum.'}[k]+' real')),H('Δ €')]))];
  GRUPOS.forEach((g,i)=>{ if(!VIEWS.some(([k])=>cs[k].bg[i]||cs[k].rg[i])) return; const r=[C(g,{align:'left'})]; VIEWS.forEach(([k])=>{const d=cs[k].rg[i]-cs[k].bg[i]; r.push(C(e0(cs[k].bg[i])),C(e0(cs[k].rg[i])),C(sg(d,e0),{color:col(d)}))}); rr.push(r)});
  const tr=[C('Total',Object.assign({align:'left'},TOT))]; VIEWS.forEach(([k])=>{const b=cs[k].bg.reduce((x,y)=>x+y,0), r=cs[k].rg.reduce((x,y)=>x+y,0); tr.push(C(e0(b),TOT),C(e0(r),TOT),C(sg(r-b,e0),Object.assign({},TOT,{color:col(r-b)})))}); rr.push(tr);
  s.addTable(rr,{x:0.5,y:1.6,w:12.33,colW:[3.33,1.1,1.0,0.9,1.1,1.0,0.9,1.1,1.0,0.9],rowH:0.36,border:BORDER});
  /* notas */
  s=p.addSlide(); head(s,'Notas de leitura','Como foram calculados os valores');
  const ds=c0.docs, sum=f=>ds.reduce((x,d)=>x+f(d),0);
  const notes=['Orçamento: base de orçamento de '+c0.bud.year+' da unidade (uma linha por posição); FTE após absentismo.',
    'Real: ficheiro de FTE mensal (folha BASE, linhas imputadas ao mês) mais o trabalho temporário da folha FTE.',
    'Fora do custo real: não recorrentes (banco de horas e indemnizações por caducidade; '+e0(sum(d=>d.nr||0))+' € no mês)'+(sum(d=>d.grat||0)?' e comissões e gratificações ('+e0(sum(d=>d.grat||0))+' € no mês)':'')+'.',
    'Acumulado: soma dos meses com ficheiro carregado até ao mês de referência ('+cs.ytd.n+'); o FTE é a média mensal.',
    'Estimativa de fecho: meses carregados ao valor real; '+estTxt()+'.',
    'Ficheiros do mês: '+ds.map(d=>(d.soc||'')+' · '+(d.file||'')).join('; ')+'.'];
  if(+c0.yr!==c0.bud.year) notes.push('Os ficheiros são de '+c0.yr+' e estão comparados com o orçamento de '+c0.bud.year+' do mesmo mês, apenas como referência.');
  if(c0.multi) notes.push('Sociedades com ficheiro carregado: '+c0.socs.join(', ')+'. Os universos e áreas sem ficheiro aparecem só com orçamento, o que reduz o real e a estimativa.');
  s.addText(notes.map(t=>({text:t,options:{bullet:true,breakLine:true,paraSpaceAfter:8}})),{x:0.5,y:1.6,w:12.33,h:5.2,fontFace:FONT,fontSize:13,color:INK,valign:'top'});
  const blob=await p.write({outputType:'blob'});
  await saveFile(fileStem(c0)+'.pptx',blob);
}

/* ---------- eventos ---------- */
$('selUnit').onchange=e=>{setUnit(e.target.value)};
$('selMonth').onchange=e=>{S.ym=e.target.value;render()};
$('btnMes').onclick=()=>{S.mode='mes';render()}; $('btnYtd').onclick=()=>{S.mode='ytd';render()}; $('btnFecho').onclick=()=>{S.mode='fecho';render()};
$('selEst').onchange=e=>{S.est=e.target.value;render()};
const busy=async(b,fn)=>{b.disabled=true; try{await fn()}catch(err){flash('Não foi possível gerar o ficheiro ('+(err.message||err)+').',true)} b.disabled=false};
$('btnXls').onclick=e=>busy(e.currentTarget,exportXlsx); $('btnPpt').onclick=e=>busy(e.currentTarget,exportPptx);
$('btnRefresh').onclick=async()=>{ if(S.unit&&S.units[S.unit]){ S.units[S.unit].loaded=false; await setUnit(S.unit) } };
$('btnLogout').onclick=()=>{ try{ inFrame?MSAL.logoutPopup({account:ACCOUNT}):MSAL.logoutRedirect({account:ACCOUNT}) }catch(e){} };
window.EO={parseBudget,parseFte,S,render};
boot();
})();
