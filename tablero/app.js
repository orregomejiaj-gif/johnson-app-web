'use strict';
const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const money=n=>'$'+Math.round(n||0).toLocaleString('es-CO');
const short=n=>Math.abs(n)>=1e6?'$'+(n/1e6).toLocaleString('es-CO',{maximumFractionDigits:1})+' M':money(n);
const pct=n=>isFinite(n)?(n*100).toLocaleString('es-CO',{maximumFractionDigits:1})+'%':'—';
const dlabel=s=>{const d=new Date(Math.round((s-25569)*864e5));return String(d.getUTCDate()).padStart(2,'0')+'/'+String(d.getUTCMonth()+1).padStart(2,'0')};
const ym=s=>{const d=new Date(Math.round((s-25569)*864e5));return d.getUTCFullYear()*12+d.getUTCMonth()};
const num=v=>typeof v==='number'&&isFinite(v)?v:0;
const store={get(k,d){try{return JSON.parse(localStorage.getItem(k))??d}catch{return d}},set(k,v){try{localStorage.setItem(k,JSON.stringify(v))}catch{}}};

let M=null;
const UI={tab:'vamos',sev:0,cat:'',dsel:0,sinSub:false,fp:'',estado:'',q:{punto:'',vend:'',texto:'',desde:'',hasta:'',grupo:'cliente'},sim:store.get('sim',{}),sel:null,day:null,ar:'',as:'',per:'mes',extra:0};

/* ---------- lectura del Excel ---------- */
function parse(buf){
  const wb=XLSX.read(buf,{type:'array',cellFormula:false,cellHTML:false,cellText:false});
  const find=n=>{const k=wb.SheetNames.find(s=>s.trim().toLowerCase()===n.toLowerCase());if(!k)throw new Error('Falta la hoja "'+n+'"');return XLSX.utils.sheet_to_json(wb.Sheets[k],{header:1,raw:true,defval:null,range:'A1:'+XLSX.utils.encode_cell({r:XLSX.utils.decode_range(wb.Sheets[k]['!ref']).e.r,c:25})})};
  const panel=find('Panel'), ej=find('ejecucion'), dh=find('Dias Habiles'), par=find('Parametros'), mt=find(wb.SheetNames.some(n=>n.trim().toLowerCase()==='comisiones')?'comisiones':'metas');
  const H=ej[0].map(h=>String(h||'').trim().toLowerCase());
  const col=n=>{const i=H.findIndex(h=>h.startsWith(n));if(i<0)throw new Error('En "ejecucion" falta la columna '+n);return i};
  const cs=n=>H.findIndex(h=>h.startsWith(n));
  const c={u:cs('valor unit'),dsc:cs('descuento'),v:col('vendedor'),doc:col('documento'),f:col('fecha'),t:col('tercero'),d:col('descrip'),q:col('cantidad'),n:col('venta neta'),tipo:col('tipo doc'),k:col('clave'),a:col('área')};
  let rows=ej.slice(1).filter(r=>r[c.v]&&typeof r[c.f]==='number').map(r=>({v:r[c.v],doc:r[c.doc],f:Math.floor(r[c.f]),t:r[c.t]||'',d:r[c.d]||'',q:num(r[c.q]),n:num(r[c.n]),u:c.u>=0?num(r[c.u]):0,dsc:c.dsc>=0&&typeof r[c.dsc]==='number'?r[c.dsc]:0,tipo:r[c.tipo],k:String(r[c.k]||''),a:String(r[c.a]||'')}));
  if(!rows.length)throw new Error('La hoja "ejecucion" no tiene ventas');
  const max=rows.reduce((m,r)=>Math.max(m,r.f),0), mes=ym(max);
  rows=rows.filter(r=>ym(r.f)===mes);
  const subV=new Set(rows.filter(r=>SUB.test(r.a)).map(r=>r.v));rows=rows.filter(r=>!SUB.test(r.a));
  const days=dh.slice(13,44).filter(r=>typeof r[1]==='number').map(r=>({f:r[1],tipo:r[3],w:num(r[4])}));
  if(!days.length||ym(days[0].f)!==mes)throw new Error('Los días hábiles no corresponden al mes de las ventas. Abra el Excel, deje que recalcule y guarde.');
  const corte=Math.min(max,days[days.length-1].f);
  const total=days.reduce((s,d)=>s+d.w,0), trans=days.filter(d=>d.f<=corte).reduce((s,d)=>s+d.w,0);
  // tablas del Panel
  const hp=panel.findIndex(r=>r[1]==='Punto'&&r[2]==='Meta mes'), ha=panel.findIndex(r=>r[1]==='Punto'&&r[2]==='Asesor');
  if(hp<0||ha<0)throw new Error('No encontré las tablas de puntos y asesores en "Panel"');
  const puntos=[];let tot=null,subP={venta:0,meta:0,proy:0},nsP={venta:0,meta:0,proy:0};
  for(let i=hp+1;i<ha;i++){const r=panel[i];if(!r[1])continue;if(String(r[1]).startsWith('Total')){tot=r;break}if(SUB.test(r[1]))subP={venta:num(r[4]),meta:num(r[2]),proy:num(r[6])};else{puntos.push({p:r[1],meta:num(r[2])});nsP.venta+=num(r[4]);nsP.meta+=num(r[2]);nsP.proy+=num(r[6])}}
  if(!tot)throw new Error('Falta la fila "Total equipo" en Panel (¿el Excel se guardó sin recalcular?)');
  const lineas=[];
  for(let i=ha+1;i<panel.length;i++){const r=panel[i];if(!r[1]||!r[2])break;if(SUB.test(r[1]))continue;lineas.push({p:r[1],n:r[2],meta:num(r[3]),key:r[1]+'|'+r[2]})}
  // semáforo y comisiones
  const pv=label=>{const r=par.find(r=>String(r[7]||'').startsWith(label));return r?r[8]:null};
  const verde=pv('Verde')??1, amarillo=pv('Amarillo')??0.85;
  const hc=par.findIndex(r=>r[0]==='Punto / Cumplimiento');
  const escala={};if(hc>=0){const th=par[hc].slice(1,5),fl=[];for(let i=hc+1;i<par.length&&par[i][0]&&typeof par[i][1]==='number';i++)fl.push(i);const vivos=[0,1,2,3].filter(j=>typeof th[j]==='number'&&fl.some(i=>typeof par[i][1+j]==='number'));for(const i of fl)escala[par[i][0]]=vivos.map(j=>[num(th[j]),num(par[i][1+j])])}
  let lider=null;const th=mt[1],pc=mt[2];
  if(th&&pc&&String(mt[0][12]||'').startsWith('Líder'))lider={punto:'Placa Centro',esc:[14,15,16,17,18].map(j=>[num(th[j]),num(pc[j])/100])};
  const festivos=par.slice(17).map(r=>r[0]).filter(v=>typeof v==='number');
  const mesMeta=String(mt[0][1]||''),mesAviso=String(mt[0][2]||'');
  const sinSub=Math.abs(num(tot[4])-nsP.venta)<2&&Math.abs(num(tot[6])-nsP.proy)<2; /* el total del Panel puede excluir o incluir Subdistribución */
  const xl={venta:sinSub?num(tot[4]):num(tot[4])-subP.venta,meta:sinSub?num(tot[2]):num(tot[2])-subP.meta,proy:sinSub?num(tot[6]):num(tot[6])-subP.proy,com:num(panel[9]&&panel[9][5])};
  const metasHoja=(()=>{const k=wb.SheetNames.find(x=>x.trim().toLowerCase()==='metas');if(!k)return null;const r=XLSX.utils.sheet_to_json(wb.Sheets[k],{header:1,raw:true,defval:null});const hi=r.findIndex(x=>x[0]==='Área'&&x[1]==='Línea');if(hi<0)return null;const meses=r[hi].slice(2).map(x=>String(x||'').trim()).filter(Boolean);const filas=[];for(let i=hi+1;i<r.length;i++){const x=r[i];if(!x[0]||/^control/i.test(String(x[0]))||x[1]==='Diferencia')break;filas.push({p:String(x[0]).trim(),n:String(x[1]||'').trim(),v:meses.map((_,j)=>typeof x[2+j]==='number'?x[2+j]:null)})}return {meses,filas}})();
  const asig=new Map();try{const k=wb.SheetNames.find(x=>x.trim().toLowerCase()==='asesores');if(k){const r=XLSX.utils.sheet_to_json(wb.Sheets[k],{header:1,raw:true,defval:null});const hi=r.findIndex(x=>x.some((c,i)=>/^vendedor/i.test(String(c||'').trim())&&/^punto/i.test(String(x[i+1]||'').trim())));if(hi>=0){const ci=r[hi].findIndex(c=>/^vendedor/i.test(String(c||'').trim()));for(let i=hi+1;i<r.length;i++){const v=r[i][ci],p=r[i][ci+1];if(typeof v!=='string'||!v.trim())break;if(typeof p==='string'&&p.trim()&&!/^sin asignar$/i.test(p.trim())&&!SUB.test(p))asig.set(v,p.trim())}}}}catch(e){}
  return {asig,metasHoja,festivos,mesMeta,mesAviso,all:rows.filter(r=>r.f<=corte),rows:rows.filter(r=>r.f<=corte),max:corte,days,corte,total,trans,rest:total-trans,puntos,lineas,verde,amarillo,escala,lider,xl,subV};
}

/* ---------- cálculos ---------- */
/* v187 (otra sesión): personas que reparten la comisión del equipo aunque la meta solo se asigne a algunas */
const PERSONAS_EQUIPO=n=>/^peleter/i.test(n)?5:/^artesano/i.test(n)?3:0;
const esEquipo=p=>/pelet|artes/i.test(String(p||''));
const rate=(esc,c)=>(esc||[]).reduce((a,[t,p])=>c+1e-9>=t?p:a,0);
const estado=(meta,proy)=>!meta?['Sin meta','n']:proy/meta>=M.verde?['En meta','g']:proy/meta>=M.amarillo?['En riesgo','y']:['Crítico','r'];
function calc(meta,venta){
  const esp=meta*M.trans/M.total, proy=M.trans?venta/M.trans*M.total:0, falta=Math.max(meta-venta,0);
  return {meta,venta,esp,proy,falta,vsEsp:esp?venta/esp:NaN,av:meta?venta/meta:NaN,pp:meta?proy/meta:NaN,dia:M.rest?falta/M.rest:falta,est:estado(meta,proy)};
}
const sum=(a,f)=>a.reduce((s,x)=>s+f(x),0);
const EQUIPO=/^(peleter[ií]a|artesano)/i;
function model(sim){
  const ov=sim?UI.sim:{};
  const lineas=M.lineas.map(l=>{const meta=ov[l.key]??l.meta;const r=calc(meta,sum(M.rows.filter(x=>x.k===l.key),x=>x.n));
    r.com=meta?rate(M.escala[l.p],r.av)*r.venta:0;r.comx=meta?rate(M.escala[l.p],r.pp)*r.proy:0;return {...l,...r}});
  const puntos=M.puntos.map(p=>{const ls=lineas.filter(l=>l.p===p.p);
    const base=sum(M.lineas.filter(l=>l.p===p.p),l=>l.meta), cambio=sum(ls,l=>l.meta)-base;
    const r=calc(Math.max(p.meta+cambio,0),sum(M.rows.filter(x=>x.a===p.p),x=>x.n));
    let otC=0,otX=0;
    if(esEquipo(p.p)){ /* meta global: el punto cumple o no cumple; el pago se reparte por igual entre las personas del equipo (incluida la fila «Otros») */
      const mi=ls.filter(l=>!/vacante/i.test(l.n)),hayOt=mi.some(l=>/^otros$/i.test(l.n)),n=Math.max(mi.length+(hayOt?0:1),PERSONAS_EQUIPO(p.p),1),esc_=M.escala[p.p];
      const pool=r.meta?rate(esc_,r.av)*r.venta:0,poolx=r.meta?rate(esc_,r.pp)*r.proy:0;
      for(const l of ls){const m=mi.includes(l);l.eq={n,av:r.av,pp:r.pp,meta:r.meta,venta:r.venta,pool,poolx};l.com=m?pool/n:0;l.comx=m?poolx/n:0}
      if(!hayOt){otC=pool/n;otX=poolx/n}
    }

    r.com=sum(ls,l=>l.com)+otC;r.comx=sum(ls,l=>l.comx)+otX;
    const esLider=M.lider&&M.lider.punto===p.p&&r.meta;
    r.lider=esLider?rate(M.lider.esc,r.av)*r.venta:0;r.com+=r.lider;r.comx+=esLider?rate(M.lider.esc,r.pp)*r.proy:0;
    return {...p,...r}});
  const inc=puntos.filter(p=>!(UI.sinSub&&!p.meta));
  const t=calc(sum(inc,p=>p.meta),sum(inc,p=>p.venta));t.com=sum(puntos,p=>p.com);t.comx=sum(puntos,p=>p.comx);
  return {lineas,puntos,t};
}

/* ---------- vistas ---------- */
const badge=e=>`<span class="b ${e[1]}">${{g:'✓',y:'▲',r:'✕',n:'•'}[e[1]]} ${e[0]}</span>`;
const bar=(v,e,mark,txt)=>`<div class="bar${txt?' det':''}"><i class="${e[1]}${txt&&(v||0)<.22?' lo':''}" style="width:${Math.max(0,Math.min((v||0)*100,100))}%">${txt?`<b>${txt}</b>`:''}</i>${mark!=null?`<u style="left:${Math.min(mark*100,100)}%"></u>`:''}</div>`;
const kpi=(l,v,s,cls='')=>`<div class="kpi ${cls}"><small>${l}</small><b>${v}</b><span>${s}</span></div>`;
const opts=(a,s)=>a.map(x=>`<option ${x===s?'selected':''} value="${esc(x)}">${esc(x)}</option>`).join('');
function alerts(m){
  const a=[];
  const sm=m.puntos.filter(p=>!p.meta&&p.venta);
  if(sm.length){const con=calc(m.t.meta,sum(m.puntos.filter(p=>p.meta),p=>p.venta));
    a.push(`<b>${esc(sm.map(p=>p.p).join(', '))}</b> vende ${short(sum(sm,p=>p.venta))} y no tiene meta. Sumándolo, el equipo proyecta <b>${pct(calc(m.t.meta,sum(m.puntos,p=>p.venta)).pp)}</b>; sin él, <b>${pct(con.pp)}</b>.`)}
  m.lineas.filter(l=>l.meta&&/vacante/i.test(l.n)).forEach(l=>a.push(`${esc(l.p)}: cuota vacante de ${short(l.meta)} sin responsable.`));
  const cero=M.days.filter(d=>d.f<=M.corte&&d.w>0&&!M.rows.some(r=>r.f===d.f));
  if(cero.length)a.push(`Días hábiles sin ventas registradas: <b>${cero.map(d=>dlabel(d.f)).join(', ')}</b>. Verifique si falta cargar información.`);
  const sa=sum(M.rows.filter(r=>!M.puntos.some(p=>p.p===r.a)),r=>r.n);if(sa)a.push(`${money(sa)} en ventas sin punto asignado (hoja Asesores).`);
  return a.length?`<div class="card warn"><h3>Alertas</h3><ul>${a.map(x=>`<li>${x}</li>`).join('')}</ul></div>`:'';
}
/* alcance seleccionado: equipo, área o asesor */
function scope(){
  const m=model(),l=UI.as&&m.lineas.find(x=>x.key===UI.as),p=!l&&UI.ar&&m.puntos.find(x=>x.p===UI.ar);
  const sinMeta=a=>UI.sinSub&&!(M.puntos.find(x=>x.p===a)||{}).meta;
  const inc=l?r=>r.k===l.key:p?r=>r.a===p.p:r=>!sinMeta(r.a);
  const s=l?{...l,name:l.n+' · '+l.p}:p?{...p,name:p.p}:{...m.t,name:'Todo el equipo'};
  return {...s,m,inc,linea:l,rows:M.rows.filter(inc)};
}
function serie(s){
  let av=0,ae=0;const byDay=new Map();s.rows.forEach(r=>byDay.set(r.f,(byDay.get(r.f)||0)+r.n));
  return M.days.map(d=>{const md=s.meta*d.w/M.total,v=byDay.get(d.f)||0,past=d.f<=M.corte;ae+=md;if(past)av+=v;return {f:d.f,w:d.w,md,v,ae,av:past?av:null,past}});
}
function timeline(s){
  const D=serie(s),ult=D.filter(d=>d.past).length-1,ritmo=M.trans?s.venta/M.trans:0;
  let acum=0;const tw=D.map((d,i)=>{if(i>ult)acum+=d.w;return acum});
  const proy=D.map((d,i)=>i<ult?null:s.venta+ritmo*tw[i]);
  const need=D.map((d,i)=>i<ult||!s.meta?null:s.venta+(M.rest?Math.max(s.meta-s.venta,0)/M.rest*tw[i]:0));
  const W=900,H=300,L=64,R=92,B=24,top=Math.max(s.meta,s.proy,s.venta,1)*1.08,X=i=>L+i*(W-L-R)/(D.length-1),Y=v=>H-B-v/top*(H-B-10);
  const path=a=>a.map((v,i)=>v==null?'':(a[i-1]==null?'M':'L')+X(i).toFixed(1)+' '+Y(v).toFixed(1)).join('');
  const ends=[[proy.at(-1),'Proyección '],...(s.meta?[[s.meta,'Meta ']]:[])].sort((a,b)=>b[0]-a[0]);
  let last=-99;const lbl=ends.map(([v,t])=>{const y=Math.max(Y(v),last+26);last=y;return `<text x="${W-R+6}" y="${y}">${t}</text><text x="${W-R+6}" y="${y+12}" class="val">${short(v)}</text>`}).join('');
  const step=(W-L-R)/(D.length-1);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Línea de tiempo de venta, meta y proyección">
  ${[0,.25,.5,.75,1].map(q=>`<line x1="${L}" x2="${W-R}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${D.map((d,i)=>i%5?'':`<text x="${X(i)}" y="${H-6}" text-anchor="middle">${dlabel(d.f)}</text>`).join('')}
  <line x1="${X(ult)}" x2="${X(ult)}" y1="8" y2="${H-B}" class="gr" style="stroke:#8a8f98"/><text x="${X(ult)+4}" y="16">corte</text>
  <path d="${path(D.map(d=>s.meta?d.ae:null))}" class="le"/><path d="${path(need)}" class="ln"/><path d="${path(proy)}" class="lp"/><path d="${path(D.map(d=>d.av))}" class="lr" fill="none"/>
  ${ult>=0?`<circle cx="${X(ult)}" cy="${Y(s.venta)}" r="5" class="pt"/>`:''}${lbl}
  ${D.map((d,i)=>`<rect class="hit" x="${X(i)-step/2}" y="0" width="${step}" height="${H-B}" ${d.past?`data-day="${d.f}"`:''} data-tip="${dlabel(d.f)}|${d.past?'Vamos: '+money(d.av)+'|Venta del día: '+money(d.v):'Proyectado: '+money(proy[i])}${s.meta?'|Deberíamos ir: '+money(d.ae):''}"/>`).join('')}</svg>
  <div class="leg"><span class="k1"></span>Cómo vamos <span class="k2"></span>Cómo deberíamos ir <span class="kp"></span>Proyección al ritmo actual <span class="kn"></span>Camino para cumplir</div>`;
}
function diario(s){
  const D=serie(s);
  const W=560,H=240,L=64,B=24,top=Math.max(...D.map(d=>Math.max(d.v,d.md)),1)*1.3,bw=(W-L-8)/D.length,Y=v=>H-B-Math.max(v,0)/top*(H-B-8);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Venta diaria frente a meta diaria">
  ${[0,.5,1].map(q=>`<line x1="${L}" x2="${W-8}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${D.map((d,i)=>{const x=L+i*bw,y=Y(d.v),h=H-B-y,r=Math.min(4,h,bw/3);return (d.past&&h>0?`<path d="M${x+2} ${H-B}V${y+r}q0-${r} ${r}-${r}H${x+bw-2-r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${!s.meta||!d.md?'#2a78d6':d.v>=d.md?'#1baf7a':d.v>=d.md*.85?'#eda100':'#d03b3b'}"/>`+(d.v>0?`<text transform="rotate(-90 ${x+bw/2+3} ${y-4})" x="${x+bw/2+3}" y="${y-4}" style="font-size:9px;font-weight:700;fill:#17241f;paint-order:stroke;stroke:#fff;stroke-width:3px">${short(d.v).replace(' M','M')}</text>`:''):'')+(s.meta&&d.md?`<line x1="${x+1}" x2="${x+bw-1}" y1="${Y(d.md)}" y2="${Y(d.md)}" stroke="#17241f" stroke-width="2"/>`:'')+(i%7?'':`<text x="${x+bw/2}" y="${H-6}" text-anchor="middle">${dlabel(d.f)}</text>`)+`<rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" ${d.past?`data-day="${d.f}"`:''} data-tip="${dlabel(d.f)}|Venta: ${d.past?money(d.v):'pendiente'}|Meta del día: ${money(d.md)}"/>`}).join('')}</svg>
  <div class="leg"><span style="background:#1baf7a"></span>Cumplió la meta del día <span style="background:#eda100"></span>Entre 85% y 100% <span style="background:#d03b3b"></span>Por debajo del 85% <span style="background:#17241f"></span>Meta del día</div>`;
}
function gauge(s){
  const v=s.meta?Math.min(s.pp,1.3):0,R=90,cx=120,cy=110,pt=(f,r=R)=>[cx-r*Math.cos(Math.PI*f/1.3),cy-r*Math.sin(Math.PI*f/1.3)];
  const arc=(a,b)=>`M${pt(a)}A${R} ${R} 0 0 1 ${pt(b)}`,col={g:'#0ca30c',y:'#fab219',r:'#d03b3b',n:'#8a8f98'}[s.est[1]];
  return `<svg viewBox="0 0 240 140" style="max-width:340px;display:block;margin:auto" role="img" aria-label="Proyección ${pct(s.pp)} de la meta">
  <path d="${arc(0,1.3)}" fill="none" stroke="#e8edeb" stroke-width="18"/>${v>0?`<path d="${arc(0,v)}" fill="none" stroke="${col}" stroke-width="18"/>`:''}
  <line x1="${pt(1,76)[0]}" y1="${pt(1,76)[1]}" x2="${pt(1,104)[0]}" y2="${pt(1,104)[1]}" stroke="#17241f" stroke-width="3"/><text x="${pt(1,114)[0]}" y="${pt(1,114)[1]}" text-anchor="middle">100%</text>
  <text x="${cx}" y="${cy-8}" text-anchor="middle" style="font-size:28px;font-weight:700;fill:#17241f">${s.meta?pct(s.pp):'—'}</text><text x="${cx}" y="${cy+12}" text-anchor="middle">proyección de cierre</text></svg><div style="text-align:center">${badge(s.est)}</div>`;
}
function gaugeAv(p){
  const r=p.esp?p.venta/p.esp:0,e=estado(p.esp,p.venta),v=Math.min(r,1.3),R=90,cx=120,cy=110,pt=(f,r2=R)=>[cx-r2*Math.cos(Math.PI*f/1.3),cy-r2*Math.sin(Math.PI*f/1.3)];
  const arc=(a,b)=>`M${pt(a)}A${R} ${R} 0 0 1 ${pt(b)}`,col={g:'#0ca30c',y:'#fab219',r:'#d03b3b',n:'#8a8f98'}[e[1]];
  return `<svg viewBox="0 0 240 140" style="max-width:340px;display:block;margin:auto" role="img" aria-label="Llevamos ${pct(r)} de lo que deberíamos llevar">
  <path d="${arc(0,1.3)}" fill="none" stroke="#e8edeb" stroke-width="18"/>${v>0?`<path d="${arc(0,v)}" fill="none" stroke="${col}" stroke-width="18"/>`:''}
  <line x1="${pt(1,76)[0]}" y1="${pt(1,76)[1]}" x2="${pt(1,104)[0]}" y2="${pt(1,104)[1]}" stroke="#17241f" stroke-width="3"/><text x="${pt(1,114)[0]}" y="${pt(1,114)[1]}" text-anchor="middle">100%</text>
  <text x="${cx}" y="${cy-8}" text-anchor="middle" style="font-size:28px;font-weight:700;fill:#17241f">${p.esp?pct(r):'—'}</text><text x="${cx}" y="${cy+12}" text-anchor="middle">de lo que deberíamos llevar</text></svg>
  <div style="text-align:center"><span class="b ${e[1]}">${{g:'✓ Al día',y:'▲ Algo atrasado',r:'✕ Atrasado',n:'• Sin meta'}[e[1]]}</span><div class="nota" style="margin-top:6px">Llevamos <b>${money(p.venta)}</b> de <b>${money(p.esp)}</b></div></div>`;
}
function gaugeReal(p){
  const r=p.meta?p.venta/p.meta:0,e=estado(p.esp,p.venta),v=Math.min(r,1.3),R=90,cx=120,cy=110,pt=(f,r2=R)=>[cx-r2*Math.cos(Math.PI*f/1.3),cy-r2*Math.sin(Math.PI*f/1.3)];
  const arc=(a,b)=>`M${pt(a)}A${R} ${R} 0 0 1 ${pt(b)}`,col={g:'#0ca30c',y:'#fab219',r:'#d03b3b',n:'#8a8f98'}[e[1]],f=p.meta?Math.min(p.esp/p.meta,1.3):0;
  return `<svg viewBox="0 0 240 140" style="max-width:340px;display:block;margin:auto" role="img" aria-label="Llevamos vendido ${pct(r)} de la meta del mes">
  <path d="${arc(0,1.3)}" fill="none" stroke="#e8edeb" stroke-width="18"/>${v>0?`<path d="${arc(0,v)}" fill="none" stroke="${col}" stroke-width="18"/>`:''}
  <line x1="${pt(1,76)[0]}" y1="${pt(1,76)[1]}" x2="${pt(1,104)[0]}" y2="${pt(1,104)[1]}" stroke="#17241f" stroke-width="3"/><text x="${pt(1,114)[0]}" y="${pt(1,114)[1]}" text-anchor="middle">100%</text>
  ${f>0?`<line x1="${pt(f,74)[0]}" y1="${pt(f,74)[1]}" x2="${pt(f,106)[0]}" y2="${pt(f,106)[1]}" stroke="#2a78d6" stroke-width="3" stroke-dasharray="3 2"/>`:''}
  <text x="${cx}" y="${cy-8}" text-anchor="middle" style="font-size:28px;font-weight:700;fill:#17241f">${p.meta?pct(r):'—'}</text><text x="${cx}" y="${cy+12}" text-anchor="middle">de la meta, vendido a hoy</text></svg>
  <div style="text-align:center"><span class="b ${e[1]}">${{g:'✓ Al día',y:'▲ Algo atrasado',r:'✕ Atrasado',n:'• Sin meta'}[e[1]]}</span><div class="nota" style="margin-top:6px">Llevamos <b>${money(p.venta)}</b> · debería ir en <b style="color:#2a78d6">${money(p.esp)}</b> (línea azul)</div></div>`;
}
function periodo(s){
  const dow=f=>(new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7;
  const ini={dia:M.corte,semana:M.corte-dow(M.corte),mes:M.days[0].f}[UI.per];
  const v=sum(s.rows.filter(r=>r.f>=ini),r=>r.n),mt=s.meta*sum(M.days.filter(d=>d.f>=ini&&d.f<=M.corte),d=>d.w)/M.total;
  return `<div class="card"><h3>Desempeño del período <span class="seg">${[['dia','Día'],['semana','Semana'],['mes','Mes a la fecha']].map(([k,t])=>`<button data-per="${k}" class="${UI.per===k?'on':''}">${t}</button>`).join(' ')}</span></h3>
  <p>${dlabel(ini)} a ${dlabel(M.corte)}: vendido <b>${money(v)}</b>${s.meta?` de <b>${money(mt)}</b> que tocaba (${mt?pct(v/mt):'—'}). ${v>=mt?'Por encima en '+money(v-mt):'Faltan '+money(mt-v)}.`:' (sin meta).'}</p>${s.meta?bar(mt?v/mt:0,[0,v>=mt*M.verde?'g':v>=mt*M.amarillo?'y':'r']):''}</div>`;
}
const rank=(items,attr)=>{const max=Math.max(...items.map(x=>x.pp||0),1.2);return items.sort((a,b)=>(b.pp||0)-(a.pp||0)).map(x=>`<div class="row" ${attr(x)} data-tip="${esc(x.n||x.p)}|Vamos: ${money(x.venta)}|Deberíamos ir: ${money(x.esp)}|Proyección: ${money(x.proy)}"><span>${esc(x.n||x.p)}</span>${bar((x.pp||0)/max,x.est,1/max,x.meta?pct(x.pp):'')}<em>${x.meta?pct(x.pp):'Sin meta'} ${badge(x.est).replace(/ (En meta|En riesgo|Crítico|Sin meta)</,'<')}</em></div>`).join('')};
const celda=v=>Math.abs(v)<1?'0':Math.abs(v)>=999500?(v/1e6).toLocaleString('es-CO',{maximumFractionDigits:1})+' M':Math.abs(v)>=1000?Math.round(v/1000).toLocaleString('es-CO')+' mil':Math.round(v).toLocaleString('es-CO');
/* ventas de personas sin línea de meta: en el Excel quedan como "Otros" (suman al área y al equipo) */
function otros(){
  const conMeta=new Set(M.lineas.map(l=>l.key));
  return M.rows.filter(x=>!conMeta.has(x.k)&&(!UI.ar||x.a===UI.ar)&&!(UI.sinSub&&!(M.puntos.find(p=>p.p===x.a)||{}).meta));
}
const areaDe=x=>x.a||'Sin asignar';
function otrosCard(){
  if(UI.as)return '';
  const rs=otros();if(!rs.length)return '';
  const todas=M.rows.filter(x=>(!UI.ar||x.a===UI.ar)&&!(UI.sinSub&&!(M.puntos.find(p=>p.p===x.a)||{}).meta)),total=sum(rs,x=>x.n),venta=sum(todas,x=>x.n);
  const conMeta=new Set(M.lineas.map(l=>l.key)),tienen=new Set(M.rows.filter(x=>conMeta.has(x.k)).map(x=>x.v));
  const per=group(rs,x=>x.v+'\u0001'+areaDe(x)),areas=[...new Set(todas.map(areaDe))].map(a=>{const t=sum(todas.filter(x=>areaDe(x)===a),x=>x.n),o=sum(rs.filter(x=>areaDe(x)===a),x=>x.n);return {a,t,o}}).filter(x=>x.o).sort((a,b)=>b.o-a.o);
  return `<div class="card otros"><h3>Otros: ventas de personas sin meta <small>(suman al área y al equipo · clic en una persona para ver su venta)</small></h3>
  <p class="big"><b>${money(total)}</b> · ${venta?pct(total/venta):'—'} de la venta${UI.ar?' de '+esc(UI.ar):''}</p>
  <div class="sc"><table><tr><th>Área</th><th>Vendido por asesores con meta</th><th>Vendido en Otros</th><th>Total del área</th></tr>${areas.map(x=>`<tr data-punto="${esc(x.a)}"><td>${esc(x.a)}</td><td>${money(x.t-x.o)}</td><td><b>${money(x.o)}</b></td><td>${money(x.t)}</td></tr>`).join('')}</table></div>
  <div class="sc"><table><tr><th>Persona</th><th>Área donde suma</th><th>Venta</th><th>% de Otros</th><th>Documentos</th></tr>${per.map(o=>{const [v,a]=o.k.split('\u0001');return `<tr data-f="mv:${esc(v)}"><td>${esc(v)}${tienen.has(v)?' <small>(antes de cambiar de área)</small>':''}</td><td>${esc(a)}</td><td>${money(o.n)}</td><td>${total?pct(o.n/total):'—'}</td><td>${o.docs.size}</td></tr>`}).join('')}</table></div></div>`;
}
/* filas "Otros" del mapa diario */
function filasOtros(){
  if(UI.as||UI.estado&&UI.estado!=='Sin meta')return '';
  const rs=otros();
  return [...new Set(rs.map(areaDe))].map(a=>`<tr class="fo" data-punto="${esc(a)}"><td>Otros (sin meta)</td><td>${esc(a)}</td><td>—</td><td>${short(sum(rs.filter(x=>areaDe(x)===a),x=>x.n))}</td><td>—</td><td>—</td><td>—</td><td>${badge(['Sin meta','n'])}</td><td></td></tr>`).join('');
}
function calorOtros(ds){
  if(UI.as)return '';
  const rs=otros();
  return [...new Set(rs.map(areaDe))].map(a=>{let ceros=0;const tds=ds.map(d=>{const v=sum(rs.filter(x=>x.f===d.f&&areaDe(x)===a),x=>x.n);if(v<1)ceros++;return `<td><i style="background:${v<1?'#000':'#d5dcda'};color:${v<1?'#fff':'#17241f'}" data-day="${d.f}" data-tip="Otros · ${esc(a)} · ${dlabel(d.f)}|Venta: ${money(v)}|Sin meta asignada">${celda(v)}</i></td>`}).join('');return `<tr class="fo"><td>Otros · ${esc(a)}</td>${tds}<td class="ceros">${ceros}</td></tr>`}).join('');
}
function calor(lines){
  const ds=M.days.filter(d=>d.f<=M.corte&&d.w>0);
  /* [fondo, texto] según el cumplimiento del día; negro = no vendió */
  const color=(v,q)=>v<1?['#000','#fff']:[['#d03b3b','#fff'],['#ec9a9a','#17241f'],['#f0efec','#17241f'],['#86b6ef','#17241f'],['#2a78d6','#fff']][q<.4?0:q<.85?1:q<1.15?2:q<1.6?3:4];
  return `<div class="sc"><table class="heat"><tr><th>Asesor</th>${ds.map(d=>`<th>${wd(d.f)} ${dlabel(d.f).slice(0,2)}</th>`).join('')}<th>Días en 0</th></tr>${lines.filter(l=>l.meta).map(l=>{let ceros=0;const tds=ds.map(d=>{const v=sum(M.rows.filter(r=>r.f===d.f&&r.k===l.key),r=>r.n),md=l.meta*d.w/M.total,[bg,fg]=color(v,v/md);if(v<1)ceros++;return `<td><i style="background:${bg};color:${fg}" data-day="${d.f}" data-tip="${esc(l.n)} · ${dlabel(d.f)}|Venta: ${money(v)}|Meta del día: ${money(md)}|${pct(v/md)}">${celda(v)}</i></td>`}).join('');return `<tr><td data-line="${esc(l.key)}">${esc(l.n)}</td>${tds}<td class="ceros">${ceros}</td></tr>`}).join('')}${calorOtros(ds)}</table></div>
  <div class="leg"><span style="background:#000"></span>sin ventas (0) <span style="background:#d03b3b"></span>menos de 40% <span style="background:#ec9a9a"></span>40–85% <span style="background:#f0efec;outline:1px solid #c3cbc8"></span>cerca de la meta <span style="background:#86b6ef"></span>115–160% <span style="background:#2a78d6"></span>más de 160% de la meta del día <span style="background:#d5dcda"></span>Otros (sin meta)</div>`;
}
/* comisiones */
function extraHTML(){
  const s=scope();if(!s.linea||!s.meta)return '';
  const q=s.linea.eq,total=(q?q.venta:s.venta)+UI.extra,av=total/(q?q.meta:s.meta),c=rate(M.escala[s.linea.p],av)*total/(q?q.n||1:1);
  return q?`<p>Si el punto vende <b>${money(UI.extra)}</b> más, queda en <b>${money(total)}</b> (${pct(av)} de la meta global) y a cada integrante le tocaría <b style="font-size:22px">${money(c)}</b></p>`:`<p>Si vendo <b>${money(UI.extra)}</b> más de lo que llevo, quedo en <b>${money(total)}</b> (${pct(av)} de la meta) y mi comisión sería <b style="font-size:22px">${money(c)}</b></p>`;
}
function tiers(esc_,meta,venta,proy,n=1){
  if(!meta)return '<p>Sin meta asignada: no hay comisión calculable.</p>';
  if(!esc_.some(([,p])=>p))return '<p>El Excel no tiene porcentaje de comisión definido para esta área.</p>';
  const pp=venta/meta,act=esc_.filter(([t])=>pp+1e-9>=t).length-1;
  return `<div class="sc"><table class="tiers"><tr><th>Si llego a</th><th>Debo vender</th><th>Me falta</th><th>Por día desde hoy</th><th>% comisión</th><th>${n>1?'Ganaría c/u':'Ganaría'}</th></tr>${esc_.map(([t,p],i)=>{const req=t*meta,f=Math.max(req-venta,0);return `<tr class="${i===act?'on':''}"><td>${pct(t)}${i===act?' ← nivel en que voy':''}</td><td>${money(req)}</td><td>${money(f)}</td><td>${money(M.rest?f/M.rest:f)}</td><td>${(p*100).toLocaleString('es-CO',{maximumFractionDigits:2})}%</td><td><b>${money(req*p/n)}</b></td></tr>`}).join('')}</table></div>${n>1?`<small>Meta global del punto: si el punto cumple, la comisión total se reparte por igual entre ${n} personas. Si el punto no cumple, nadie comisiona.</small>`:''}`;
}
const lider=m=>m.puntos.find(p=>M.lider&&p.p===M.lider.punto);

/* v78 · Rotación de personal comercial: activos e inactivos según ventas (y Empleados si está disponible) */
var _ROT=null;
function rotData(){
  const AH=store.get('asigHist',{}),key=[HS.rows.length,M.corte,M.rows.length,EMPL?EMPL.length:0,JSON.stringify(AH)].join('|');
  if(_ROT&&_ROT.key===key)return _ROT;
  const V=new Map(),em=empMap();
  for(const r of todas(true)){let o=V.get(r.v);if(!o){o={v:r.v,f0:r.f,f1:r.f,y:{},mm:new Set(),n:0};V.set(r.v,o)}
    if(r.f<o.f0)o.f0=r.f;if(r.f>o.f1)o.f1=r.f;const c=cdia(r.f);o.y[c.y]=(o.y[c.y]||0)+(r.n||0);o.mm.add(c.y*12+c.mo);o.n+=r.n||0}
  const lista=[...V.values()].filter(o=>o.n>0).map(o=>{const e=em.get(tokKey(o.v)),dias=Math.round(M.corte-o.f1);
    return {...o,a:areaVend(o.v,AH,null),dias,act:dias<=30,emp:e?(e.activo?'Activo':'Inactivo'):'No aparece',cargo:e?e.cargo:'',meses:o.mm.size}});
  const ys=[...new Set(lista.flatMap(o=>Object.keys(o.y).map(Number)))].sort(),y0=ys[0];
  const porAnio=ys.map(y=>{const ven=lista.filter(o=>(o.y[y]||0)>0),ing=y===y0?null:lista.filter(o=>cdia(o.f0).y===y),sal=lista.filter(o=>cdia(o.f1).y===y&&!o.act);
    return {y,ven:ven.length,ing:ing?ing.length:null,sal:sal.length,rot:ven.length?sal.length/ven.length:0}});
  const areas=[...new Set(lista.map(o=>o.a))].sort().map(a=>{const L=lista.filter(o=>o.a===a);return {a,act:L.filter(o=>o.act).length,ina:L.filter(o=>!o.act).length,tot:L.length,ven:ys.map(y=>L.filter(o=>(o.y[y]||0)>0).length),sal:ys.map(y=>L.filter(o=>cdia(o.f1).y===y&&!o.act).length)}});
  return _ROT={key,lista,ys,y0,porAnio,areas};
}
function vRot(){
  if(!HS)return '<div class="card"><p>Cargando el histórico de ventas… este informe se arma cuando termina de descargar.</p></div>';
  const D=rotData(),f=UI.rot||'',L=D.lista.filter(o=>!f||(f==='act'?o.act:!o.act)).sort((a,b)=>b.f1-a.f1),act=D.lista.filter(o=>o.act).length,ina=D.lista.length-act;
  const ult=D.porAnio[D.porAnio.length-1],emp=EMPL?EMPL.length:0;
  const K=`<div class="hero">${kpi('Vendedores activos',nf(act),'con ventas en los últimos 30 días al corte '+fecha(M.corte))}${kpi('Vendedores inactivos',nf(ina),'sin ventas hace más de 30 días')}${kpi('Salidas en '+ult.y,nf(ult.sal),'vendedores que dejaron de vender este año')}${kpi('Rotación '+ult.y,pct(ult.rot),'salidas ÷ vendedores del año')}</div>`;
  const T1=anTabla(['Año','Vendedores con ventas','Ingresos (primera venta)','Salidas (última venta)','Rotación'],D.porAnio.map(r=>`<tr><td style="text-align:left"><b>${r.y}</b></td><td>${nf(r.ven)}</td><td>${r.ing==null?'—':nf(r.ing)}</td><td>${nf(r.sal)}</td><td>${pct(r.rot)}</td></tr>`),'<p class="lee">Ingresos: la primera venta de la persona cae en ese año ('+D.y0+' no se calcula porque es el primer año del histórico). Salidas: su última venta cae en ese año y hoy está inactiva. Subdistribución no se incluye.</p>');
  const T2=anTabla(['Área','Activos hoy','Inactivos','Total históricos',...D.ys.map(y=>'Vendían en '+y)],D.areas.map(r=>`<tr><td style="text-align:left">${esc(r.a)}</td><td>${nf(r.act)}</td><td>${nf(r.ina)}</td><td>${nf(r.tot)}</td>${r.ven.map(v=>`<td>${nf(v)}</td>`).join('')}</tr>`));
  const T3=anTabla(['Vendedor','Área','Estado','Primera venta','Última venta','Días sin vender','Meses con ventas',...D.ys.map(y=>'Venta '+y),'En Empleados'],L.slice(0,200).map(o=>`<tr><td style="text-align:left">${esc(o.v)}</td><td>${esc(o.a)}</td><td>${o.act?'🟢 Activo':'⚪ Inactivo'}</td><td>${fecha(o.f0)}</td><td>${fecha(o.f1)}</td><td>${nf(o.dias)}</td><td>${o.meses}</td>${D.ys.map(y=>`<td>${o.y[y]?short(o.y[y]):'—'}</td>`).join('')}<td>${o.emp}${o.cargo?' · '+esc(o.cargo):''}</td></tr>`),L.length>200?`<p class="lee">Se muestran 200 de ${L.length}; el Excel trae todos.</p>`:'');
  return `<div class="card"><h3>🔄 Rotación de personal comercial</h3><p class="lee">Se calcula con las ventas de todo el histórico: una persona está <b>activa</b> si vendió en los últimos 30 días antes del corte y <b>inactiva</b> si no. ${emp?`Se cruza con la tabla Empleados (${nf(emp)} registros) para mostrar si sigue activa en nómina.`:'La tabla Empleados no está disponible en esta sesión; el estado sale solo de las ventas.'} El área de cada persona sale de la hoja Asesores y, si no está allí, de Empleados.</p><button class="btn np" data-rotxl="1">⬇ Rotación en Excel</button></div>${K}<div class="card"><h3>Por año</h3>${T1}</div><div class="card"><h3>Por área</h3>${T2}</div><div class="card"><h3>Detalle por vendedor</h3><div class="filters np"><select data-rot="1"><option value="">Todos</option><option value="act"${f==='act'?' selected':''}>Solo activos</option><option value="ina"${f==='ina'?' selected':''}>Solo inactivos</option></select></div>${T3}</div>`;
}
function excelRot(){const D=rotData();
  xlsxMulti('rotacion-personal-comercial.xlsx',[
   {hoja:'Por año',rows:[['Año','Vendedores con ventas','Ingresos','Salidas','Rotación'],...D.porAnio.map(r=>[r.y,r.ven,r.ing==null?'':r.ing,r.sal,+r.rot.toFixed(4)])]},
   {hoja:'Por área',rows:[['Área','Activos hoy','Inactivos','Total',...D.ys.map(y=>'Vendían '+y),...D.ys.map(y=>'Salieron '+y)],...D.areas.map(r=>[r.a,r.act,r.ina,r.tot,...r.ven,...r.sal])]},
   {hoja:'Vendedores',rows:[['Vendedor','Área','Estado','Primera venta','Última venta','Días sin vender','Meses con ventas',...D.ys.map(y=>'Venta '+y),'En Empleados','Cargo'],...D.lista.sort((a,b)=>b.f1-a.f1).map(o=>[o.v,o.a,o.act?'Activo':'Inactivo',fecha(o.f0),fecha(o.f1),o.dias,o.meses,...D.ys.map(y=>Math.round(o.y[y]||0)),o.emp,o.cargo])]}])}
document.addEventListener('click',e=>{if(e.target.closest('[data-rotxl]')&&HS)excelRot()});
document.addEventListener('change',e=>{if(e.target.dataset?.pfxm){const m=store.get('pfxMap',{});m[e.target.dataset.pfxm]=e.target.value;store.set('pfxMap',m);render(true);return}if(e.target.dataset?.rot!==undefined){UI.rot=e.target.value;render(true)}});

/* v80 · Seguimiento del mes medido por prefijo de factura (informe aparte para comparar contra el seguimiento por asesor) */
function vPre(){
  if(!HS)return '<div class="card"><p>Cargando el histórico de ventas… este informe cruza las devoluciones con sus facturas y se arma cuando termina de descargar.</p></div>';
  const D=anData(),mdl=model(),nz=a=>a==='Externos'?'Logística y Externos':a,PM=pfxMapa();
  const pa={},pp={},px=new Map(),st=new Map();let tot=0;
  for(const r of M.rows){const g=D.cruza(r);tot+=r.n;pa[nz(r.a||'Sin asignar')]=(pa[nz(r.a||'Sin asignar')]||0)+r.n;pp[g.ap]=(pp[g.ap]||0)+r.n;
    let o=px.get(g.pf);if(!o)px.set(g.pf,o={n:0,l:0});o.n+=r.n;o.l++;
    if(g.st!=='Factura'){let q=st.get(g.st);if(!q)st.set(g.st,q={n:0,l:0});q.n+=r.n;q.l++}}
  const meta={};for(const p of mdl.puntos)meta[nz(p.p)]=(meta[nz(p.p)]||0)+(p.meta||0);
  const nom=[...new Set([...Object.keys(pa),...Object.keys(pp),...Object.keys(meta)])].sort();
  const cum=(v,m)=>m?pct(v/m):'—',dif=x=>(x>=0?'+':'−')+short(Math.abs(x));
  const filas=nom.map(n=>{const a=pa[n]||0,b=pp[n]||0,m=meta[n]||0;return [n,m,a,b,b-a,m?(b-a)/m:null,cum(a,m),cum(b,m)]});
  const T1=anTabla(['Punto','Meta del mes','Venta por asesor (seguimiento actual)','Venta por prefijo','Diferencia','Diferencia en puntos de meta','Cumplimiento por asesor','Cumplimiento por prefijo'],filas.map(f=>`<tr><td style="text-align:left">${esc(f[0])}</td><td>${f[1]?money(f[1]):'—'}</td><td>${money(f[2])}</td><td>${money(f[3])}</td><td>${dif(f[4])}</td><td>${f[5]==null?'—':(f[5]>=0?'+':'−')+pct(Math.abs(f[5]))}</td><td>${f[6]}</td><td>${f[7]}</td></tr>`),`<p class="nota">Total del mes: ${money(tot)} (igual en las dos formas). La meta de cada punto es la del Excel, armada por asesor; «Externos» se compara con «Logística y Externos». Subdistribución no se incluye. Telemercadeo no tiene prefijo propio, por eso su venta pasa a otros puntos.</p>`);
  const T2=anTabla(['Prefijo','Punto que le asigna','Líneas','Venta neta'],[...px.entries()].sort((x,y)=>Math.abs(y[1].n)-Math.abs(x[1].n)).map(([k,o])=>`<tr><td style="text-align:left">${esc(k)}</td><td>${esc(PM[k]||'Se cruza con su factura')}</td><td>${nf(o.l)}</td><td>${money(o.n)}</td></tr>`),'<p class="nota">Las equivalencias se cambian en Comportamiento de clientes › Comparativo anual › Prefijos y cuadre.</p>');
  const T3=anTabla(['Cómo se cruzó la devolución / nota','Líneas','Valor'],[...st.entries()].map(([k,o])=>`<tr><td style="text-align:left">${esc(k)}</td><td>${nf(o.l)}</td><td>${money(o.n)}</td></tr>`));
  return `<div class="card"><h3>🧾 Mes medido por prefijo de factura</h3><p class="lee">Informe de comparación: usa las mismas ventas del seguimiento de diciembre, pero cada una cuenta en el punto de su prefijo (FEM = Placa Centro, FEP = Peletería, FED = Logística y Externos, ART = Artesano) y las devoluciones toman el punto de su factura de origen. El seguimiento, las metas y las comisiones no cambian.</p><button class="btn np" data-prexl="1">⬇ Este informe en Excel</button></div><div class="card"><h3>Comparación por punto</h3>${T1}</div><div class="card"><h3>Por prefijo</h3>${T2}</div><div class="card"><h3>Devoluciones y notas crédito</h3>${T3}</div>`;
}
document.addEventListener('click',e=>{if(!e.target.closest('[data-prexl]'))return;const t=document.querySelectorAll('#view table');const rows=[];t.forEach((tb,i)=>{const r=[...tb.rows].map(x=>[...x.cells].map(c=>c.innerText.trim()));if(r.length)rows.push({hoja:['Por punto','Por prefijo','Devoluciones'][i]||'Hoja '+(i+1),rows:r})});xlsxMulti('mes-por-prefijo.xlsx',rows)});
function vAsesores(){
  const m=model();
  const ls=m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as)&&(!UI.estado||l.est[0]===UI.estado)).sort((a,b)=>(a.pp||0)-(b.pp||0));
  const com=store.get('compromisos',{});
  return `<div class="filters"><select id="fe"><option value="">Todos los estados</option>${opts(['Crítico','En riesgo','En meta','Sin meta'],UI.estado)}</select></div>
  ${UI.sel?detalle(m):''}
  <div class="card"><h3>Seguimiento por asesor <small>(de menor a mayor proyección; clic para ver detalle)</small></h3><div class="sc"><table><tr><th>Asesor</th><th>Punto</th><th>Meta</th><th>Venta</th><th>% meta</th><th>Proyectado</th><th>Requerido/día</th><th>Estado</th><th>Compromiso</th></tr>
  ${ls.map(l=>`<tr><td><a href="#" data-sel="${esc(l.key)}">${esc(l.n)}</a></td><td>${esc(l.p)}</td><td>${short(l.meta)}</td><td>${short(l.venta)}</td><td>${pct(l.av)}</td><td>${pct(l.pp)}</td><td>${l.meta?short(l.dia):'—'}</td><td>${badge(l.est)}</td><td><input class="com" data-c="${esc(l.key)}" value="${esc(com[l.key]||'')}" placeholder="Acción / fecha"></td></tr>`).join('')}${filasOtros()}</table></div></div>${otrosCard()}`;
}
function group(rows,f){const g=new Map();rows.forEach(r=>{const k=f(r),o=g.get(k)||{k,n:0,q:0,docs:new Set()};o.n+=r.n;o.q+=r.q;o.docs.add(r.doc);g.set(k,o)});return [...g.values()].sort((a,b)=>b.n-a.n)}
const gtable=(g,title,max=100)=>`<div class="sc"><table><tr><th>${title}</th><th>Venta neta</th><th>Documentos</th><th>Cantidad</th></tr>${g.slice(0,max).map(o=>`<tr ${({Cliente:'mc',Producto:'mp',Vendedor:'mv'})[title]&&UI.tab!=='consultas'?`data-f="${({Cliente:'mc',Producto:'mp',Vendedor:'mv'})[title]}:${esc(o.k)}"`:''}><td>${esc(o.k)}</td><td>${money(o.n)}</td><td>${o.docs.size}</td><td>${o.q.toLocaleString('es-CO',{maximumFractionDigits:1})}</td></tr>`).join('')}</table></div>${g.length>max?`<small>Se muestran ${max} de ${g.length}. En Consultas puede exportar el detalle.</small>`:''}`;
function detalle(m){
  const l=m.lineas.find(x=>x.key===UI.sel);if(!l){UI.sel=null;return ''}
  const rs=M.rows.filter(r=>r.k===l.key);
  return `<div class="card sel"><h3>${esc(l.n)} · ${esc(l.p)} <button data-close>Cerrar</button></h3>
  <p>Le faltan <b>${money(l.falta)}</b>; necesita <b>${money(l.dia)}</b> por día hábil (lleva ${money(M.trans?l.venta/M.trans:0)}).</p>
  <div class="two"><div>${gtable(group(rs,r=>r.t),'Top clientes',8)}</div><div>${gtable(group(rs,r=>r.d),'Top productos',8)}</div></div></div>`;
}
const qKeys={cliente:['Cliente',r=>r.t],producto:['Producto',r=>r.d],vendedor:['Vendedor',r=>r.v],punto:['Punto',r=>r.a],dia:['Día',r=>dlabel(r.f)],documento:['Documento',r=>r.doc]};
function qRows(){
  const q=UI.q,words=q.texto.toLowerCase().split(/\s+/).filter(Boolean);
  const dd=r=>new Date(Math.round((r.f-25569)*864e5)).toISOString().slice(0,10);
  return M.rows.filter(r=>(!UI.ar||r.a===UI.ar)&&(!UI.as||r.k===UI.as)&&(!q.punto||r.a===q.punto)&&(!q.vend||r.v===q.vend)&&(!hay('mp')||r.d===UI.mp)&&(!hay('mc')||r.t===UI.mc)&&(!hay('mv')||r.v===UI.mv)&&(!q.desde||dd(r)>=q.desde)&&(!q.hasta||dd(r)<=q.hasta)&&words.every(w=>(r.t+' '+r.d+' '+r.doc+' '+r.v).toLowerCase().includes(w)));
}
function qResult(){
  const rs=qRows(),[t,f]=qKeys[UI.q.grupo];
  return `<div class="kpis">${kpi('Venta neta',money(sum(rs,r=>r.n)),'')}${kpi('Documentos',new Set(rs.map(r=>r.doc)).size,'')}${kpi('Clientes',new Set(rs.map(r=>r.t)).size,'')}</div><div class="card">${gtable(group(rs,f),t)}</div>`;
}
function vConsultas(){
  const q=UI.q;
  return `<div class="filters"><input id="q_texto" type="search" placeholder="Buscar cliente, NIT, producto, factura…" value="${esc(q.texto)}">
  <select id="q_vend"><option value="">Todos los vendedores</option>${opts([...new Set(M.rows.map(r=>r.v))].sort(),q.vend)}</select>
  <input id="q_desde" type="date" value="${q.desde}" aria-label="Desde"><input id="q_hasta" type="date" value="${q.hasta}" aria-label="Hasta">
  <select id="q_grupo">${Object.entries(qKeys).map(([k,v])=>`<option value="${k}" ${k===q.grupo?'selected':''}>Agrupar por ${v[0].toLowerCase()}</option>`).join('')}</select>
  <button id="csvq">Exportar CSV</button></div><div id="qres">${qResult()}</div>`;
}
function simSummary(){
  const a=model(false).t,b=model(true).t,s=model(true);
  return `<div class="kpis">${kpi('Meta equipo',short(b.meta),'Oficial '+short(a.meta))}${kpi('Proyectado',pct(b.pp),'Oficial '+pct(a.pp),b.est[1])}${kpi('Requerido por día',short(b.dia),'Oficial '+short(a.dia))}</div>`;
}
function vMetas(){
  const s=scope(),m=s.m,U=[1,1.2];
  const celdas=(meta,venta)=>U.map(t=>{const req=t*meta,f=Math.max(req-venta,0),d=M.rest?f/M.rest:f;return f<=0?`<td class="ok"><b>✓ Alcanzado</b><small>vendido ${pct(venta/meta)}</small></td>`:`<td><b>${money(d)}</b><small>por día · falta ${short(f)}</small></td>`}).join('');
  const fila=(n,meta,venta,attr='',tot=false)=>`<tr${tot?' class="tot"':''} ${attr}><td><b>${esc(n)}</b></td><td>${short(meta)}</td><td>${short(venta)} <small>(${pct(meta?venta/meta:0)})</small></td><td>${money(M.trans?venta/M.trans:0)}</td>${celdas(meta,venta)}</tr>`;
  const cab=p=>`<tr><th>${p}</th><th>Meta</th><th>Vendido</th><th>Llevamos por día</th>${U.map(t=>`<th>Para cerrar al ${Math.round(t*100)}%</th>`).join('')}</tr>`;
  const areas=bloques(m).filter(p=>p.meta),ls=lineasVista(m).filter(l=>l.meta&&!/vacante/i.test(l.n));
  if(!s.meta)return '<div class="card">Sin meta asignada para esta selección.</div>';
  const t100=M.rest?Math.max(s.meta-s.venta,0)/M.rest:0,t120=M.rest?Math.max(1.2*s.meta-s.venta,0)/M.rest:0;
  const porArea=[...new Set(ls.map(l=>l.p))].map(p=>({p,ls:ls.filter(l=>l.p===p)}));
  return `<h3>Meta diaria · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3>
  <div class="kpis">${kpi('Para cerrar al 100%',money(t100)+' por día','Faltan '+M.rest.toLocaleString('es-CO')+' días hábiles · hoy llevamos '+money(M.trans?s.venta/M.trans:0)+' por día')}${kpi('Para cerrar al 120%',money(t120)+' por día','Falta '+short(Math.max(1.2*s.meta-s.venta,0))+' para el 120%')}</div>
  <div class="card"><h3>Cuánto hay que vender por día, por área <small>(se recalcula cada vez que se actualiza la ejecución)</small></h3><div class="sc"><table class="tiers">${cab(UI.ar||UI.as?'Asesor':'Área')}
  ${(UI.ar||UI.as?ls.map(l=>({p:l.n,meta:l.meta,venta:l.venta})):areas).map(p=>fila(p.p,p.meta,p.venta,UI.ar||UI.as?'':`data-f="ar:${esc(p.p)}" style="cursor:pointer"`)).join('')}${fila('Total',s.meta,s.venta,'',true)}</table></div></div>
  ${UI.ar||UI.as?'':porArea.map(a=>`<div class="card area" style="--c:${colorArea(a.p)}"><h3>${esc(a.p)} <small>por asesor</small></h3><div class="sc"><table class="tiers">${cab('Asesor')}${a.ls.map(l=>fila(l.n,l.meta,l.venta)).join('')}</table></div></div>`).join('')}
  <p class="nota">Los días hábiles cuentan el sábado como medio día y excluyen domingos y festivos.</p>`;
}
function csv(name,data){
  const safe=v=>{let s=String(v??'');if(typeof v!=='number'&&/^[=+\-@]/.test(s))s="'"+s;return '"'+s.replace(/"/g,'""')+'"'};
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['﻿'+data.map(r=>r.map(safe).join(';')).join('\r\n')],{type:'text/csv;charset=utf-8'}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000);
}
function setDay(){
  const f=UI.day&&UI.day<M.max&&UI.day>=M.days[0].f?UI.day:M.max;
  M.corte=f;M.rows=M.all.filter(r=>r.f<=f);M.trans=sum(M.days.filter(d=>d.f<=f),d=>d.w);M.rest=M.total-M.trans;
}
/* ----- v176: el líder y el asesor ven todos los informes con el filtro fijo (punto o nombre) ----- */
let LOCK=null;
const nrmP=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9 ]/g,' ').split(/\s+/).filter(Boolean);
const mismaPers=(a,b)=>{const x=nrmP(a),y=nrmP(b);if(!x.length||!y.length)return false;const [c,l]=x.length<=y.length?[x,y]:[y,x];return c.every(t=>l.includes(t))};
function bloquear(){
  if(!limitado()){LOCK=null;return true}
  if(!M)return false;
  if(!LOCK||LOCK.M!==M){
    let ar='',as='';
    if(YO.rol==='lider'){const p=M.puntos.find(p=>nrmP(p.p).join(' ')===nrmP(YO.punto).join(' '))||M.puntos.find(p=>mismaPers(p.p,YO.punto));ar=p?p.p:''}
    else{const l=M.lineas.find(l=>nrmP(l.n).join(' ')===nrmP(YO.nombre).join(' '))||M.lineas.find(l=>mismaPers(l.n,YO.nombre));if(l){ar=l.p;as=l.key}}
    if(!ar){LOCK=null;$('#app').hidden=true;$('#empty').hidden=false;aviso(YO.rol==='lider'?'No encontramos su punto en el archivo':'No encontramos su nombre en el archivo',YO.rol==='lider'?'El punto «'+(YO.punto||'')+'» no aparece en el Excel de seguimiento. Pida a Coordinación que revise su perfil.':'«'+YO.nombre+'» no aparece como asesor en el Excel de seguimiento. Pida a Coordinación que revise su perfil.');return false}
    const nombres=M.lineas.filter(l=>l.p===ar&&(!as||l.key===as)).map(l=>l.n);
    LOCK={M,ar,as,permite:n=>nombres.some(x=>mismaPers(x,n))};
  }
  UI.ar=LOCK.ar;
  if(LOCK.as)UI.as=LOCK.as;else if(UI.as){const l=M.lineas.find(l=>l.key===UI.as);if(!l||l.p!==LOCK.ar)UI.as=''}
  return true;
}
function filtros(){
  const ds=M.days.filter(d=>d.f>=M.days[0].f&&d.f<=M.max);
  $('#gf').innerHTML=`<label>Área<select id="gar" ${LOCK?'disabled':''}>${LOCK?'':'<option value="">Todo el equipo</option>'}${opts(M.puntos.map(p=>p.p).filter(p=>!LOCK||p===LOCK.ar),UI.ar)}</select></label>
  <label>Asesor<select id="gas" ${LOCK&&LOCK.as?'disabled':''}>${LOCK&&LOCK.as?'':'<option value="">Todos</option>'}${M.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!LOCK||!LOCK.as||l.key===LOCK.as)).map(l=>`<option value="${esc(l.key)}" ${l.key===UI.as?'selected':''}>${esc(l.n)} · ${esc(l.p)}</option>`).join('')}</select></label>
  <div class="grow tl"><div>Línea de tiempo · <b id="dlb"></b></div><div class="dual" id="dual"><input type="range" id="gdes" min="0" max="${ds.length-1}" value="0" aria-label="Día de partida"><input type="range" id="gday" min="0" max="${ds.length-1}" value="${ds.findIndex(d=>d.f===M.corte)}" aria-label="Día final"></div><small class="tlh">Mueva la bolita izquierda para el día de partida y la derecha para el día final.</small></div>
  <button id="play">${playing?'❚❚ Pausar':'▶ Reproducir mes'}</button><button id="clear">Limpiar filtros</button>`;
}
const MESL=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
function render(keep){
  if(!M)return;
  if(!bloquear())return;
  if(/otro mes/i.test(M.mesAviso||'')&&String(M.mesMeta).toLowerCase()===MESL[ym(M.corte)%12]+' '+Math.floor(ym(M.corte)/12))M.mesAviso='';
  $('#empty').hidden=true;$('#app').hidden=false;
  // cuadre contra el Excel: siempre con la última fecha y sin filtros
  const d0=UI.day,sn=UI.sinSub;UI.day=null;UI.sinSub=false;setDay();const all=model().t;UI.day=d0;UI.sinSub=sn;setDay();
  const ok=Math.abs(all.venta-M.xl.venta)<2&&Math.abs(all.meta-M.xl.meta)<2&&Math.abs(all.proy-M.xl.proy)<2;
  const comOk=Math.abs(all.comx-M.xl.com)<2,eqPts=M.puntos.some(p=>esEquipo(p.p));
  $('#check').className='b '+(ok?'g':'r');$('#check').textContent=ok?(comOk||!eqPts?'✓ Cuadra con la hoja Panel':'✓ Cuadra (comisión de Peletería/Artesano por equipo)'):'⚠ No cuadra con Panel: recalcule y guarde el Excel';
  $('#corte').textContent=`${M.mesMeta?'Metas: '+M.mesMeta+(M.mesAviso.startsWith('⚠')?' '+M.mesAviso:'')+' · ':''}Corte ${dlabel(M.corte)} · día hábil ${M.trans} de ${M.total}`;
  if(!keep)filtros();
  pintarFiltros();
  const urg=alertas().filter(a=>a.sev===1).length;UI.urg=urg;
  pintarNav();
  $('#view').innerHTML={informe:vInforme,cresumen:vCartera,top:vTop,anios:vAnios,cbuscar:vBuscar,bprod:vBProd,enlaces:vEnlaces,ccontacto:vContacto,cventas:vVentas,dia:vDia,precios:vPrecios,alertas:vAlertas,diario:vDiario,ayer:vAyer,semanal:vSemanal,semanas:vSemanas,comp:vComp,prod:vProd,calidad:vCalidad,carta:vCarta,plan:vPlan,promesas:vPromesas,cierres:vCierres,accesos:vAccesos,vform:vVform,vlista:vVlista,turnos:vTurnos,kresumen:vKres,kclientes:vKcli,kvendedor:vKven,krevisar:vKrev,cequipo:vEquipo,cescala:vEscala,filtro:vFiltro,vamos:vVamos,deber:vDeber,proy:vProy,brechas:vBrechas,asesores:vAsesores,rot:vRot,pre:vPre,consultas:vConsultas,metas:vMetas}[hayMeta()&&seccion(UI.tab)==='meta'&&!['consultas','metas','rot','pre'].includes(UI.tab)?'filtro':UI.tab]();
  if(seccion(UI.tab)==='comisiones')$('#view').insertAdjacentHTML('afterbegin','<div class="card warn" id="avcom"><p>⚠️ <b>Estos valores son aproximados.</b> Podrían tener cambios en el proceso de liquidación según las políticas establecidas.</p></div>');
  marcarSeleccion();
  contactosEnListas();colapsables();
  graficasAnchas();
  if(UI.tab==='turnos')pintarMapaTurnos();
}
const SEC={meta:['Seguimiento de meta mensual','Cómo va el mes en curso',{vamos:'📍 Cómo vamos',deber:'🎯 Cómo deberíamos ir',proy:'📈 Proyección',brechas:'⚠️ Brechas',carta:'✉️ Carta de metas',alertas:'🔔 Alertas',diario:'📅 Día a día',ayer:'🕘 Días anteriores',semanal:'📆 Semanal',semanas:'🗓️ Lectura por semanas',comp:'📊 Comparativo',prod:'🏆 Productos',asesores:'👥 Asesores',rot:'🔄 Rotación de personal',pre:'🧾 Por prefijo',informe:'🖨️ Informe',consultas:'🔎 Consultas',metas:'🎯 Meta diaria',calidad:'🩺 Calidad de datos'}],
  clientes:['Comportamiento de clientes','Todo el año, cliente por cliente',{cresumen:'📊 Comportamiento clientes',top:'🏆 Top clientes',anios:'📅 Comparativo anual',cbuscar:'🔎 Buscar cliente',bprod:'📦 Buscar producto',enlaces:'🔗 Enlazar clientes',ccontacto:'📞 A quién contactar',cventas:'📈 Ventas por mes',dia:'🗓️ Buscar un día',precios:'💲 Uso de precios',plan:'🗺️ Plan de visitas'}],
  comisiones:['Comisiones','Cuánto se gana y cómo subir',{cequipo:'💰 Equipo por área',cescala:'🪜 Escala y simulador',cierres:'📚 Cierres de mes',accesos:'📤 Publicar resúmenes'}],
  cartera:['Cartera','Lo que nos deben los clientes',{kresumen:'📊 Resumen de cartera',kclientes:'👥 Clientes que deben',kvendedor:'🧑‍💼 Por vendedor y área',krevisar:'⚠️ Por revisar',promesas:'🤝 Promesas'}],
  visitas:['Gestión externa','Asesores externos en la calle',{vform:'⏱ Mi turno y visitas',vlista:'🗂️ Visitas registradas',turnos:'🧭 Turnos en vivo'}]};
const seccion=t=>Object.keys(SEC).find(k=>SEC[k][2][t]);
const ultima={};
/* en celular las gráficas anchas se deslizan de lado para que la letra se lea */
function graficasAnchas(){
  document.querySelectorAll('#view svg[viewBox]').forEach(g=>{const w=g.viewBox.baseVal.width;if(w<400||g.parentElement.classList.contains('gxw'))return;
    const c=document.createElement('div');c.className='gxw '+(w>=800?'gxl':w>=500?'gxm':'gxs');g.before(c);c.append(g);if(g.querySelector('[data-mes]'))c.scrollLeft=c.scrollWidth});
  document.querySelector('#sub .on')?.scrollIntoView({block:'nearest',inline:'center'});
}
function marcarSeleccion(){
  document.querySelectorAll('#view [data-f]').forEach(el=>{const v=el.dataset.f,i=v.indexOf(':'),k=v.slice(0,i);if(hay(k)&&String(UI[k])===v.slice(i+1))el.classList.add('elegido')});
}
function ir(tab){if(tab===UI.tab)return;stop();UI.tab=tab;UI.cq=UI.cs=UI.cli='';UI.csin=false;if(tab==='ccontacto'&&!cesSel().every(x=>REC.includes(x)))UI.ce='';UI.cp=0;UI.sel=null;UI.estado='';
  if(seccion(tab)!=='meta'){UI.day=null;UI.sinSub=false}ultima[seccion(tab)]=tab}
function pintarNav(){
  const act=seccion(UI.tab);
  const corta={meta:['📊','Meta'],clientes:['👥','Clientes'],comisiones:['💰','Comisión'],cartera:['🧾','Cartera'],visitas:['📍','Gestión externa']};
  $('#sec').innerHTML=Object.entries(SEC).filter(([k])=>k!=='visitas'||verExterna()).map(([k,[t,d,tabs]])=>`<button class="${k===act?'on':''}" data-i="${corta[k][0]}" data-s="${corta[k][1]}" data-tab="${ultima[k]||Object.keys(tabs)[0]}"><b>${t}${k==='meta'&&UI.urg?` <i>${UI.urg}</i>`:''}</b><span>${d}</span></button>`).join('');
  $('#sub').innerHTML=Object.entries(SEC[act][2]).filter(([k])=>(k!=='accesos'&&k!=='cierres')||esGestor()).map(([k,t])=>`<button class="${k===UI.tab?'on':''}" data-tab="${k}">${t}</button>`).join('');
  document.body.dataset.sec=act;
  $('#corte').hidden=false;
}
let playing=null;
function stop(){clearInterval(playing);playing=null}
function play(){
  if(playing){stop();render();return}
  const ds=M.days.filter(d=>d.f<=M.max);let i=0;
  const step=()=>{UI.day=ds[i].f;if(i===ds.length-1){stop();UI.day=null}render();i++};
  playing=setInterval(step,800);step();
}


/* ========== análisis diario, alertas y oportunidades ========== */
const fam=d=>(String(d).split(' ')[1]||'').toLowerCase();
const code=d=>String(d).split(' ')[0];
const isSvc=d=>/^S289\b|domicilio|flete|transporte/i.test(d);
const workdays=()=>M.days.filter(d=>d.w>0&&d.f<=M.corte);
const wd=f=>['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'][(new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7];
function dayStats(rows,f){
  const r=rows.filter(x=>x.f===f),docs=group(r,x=>x.doc),pos=docs.filter(d=>d.n>0),n=sum(r,x=>x.n);
  return {f,n,docs:pos.length,cli:new Set(r.map(x=>x.t)).size,ticket:pos.length?sum(pos,d=>d.n)/pos.length:0,dev:-sum(r.filter(x=>x.n<0),x=>x.n),lpd:pos.length?r.filter(x=>x.n>0).length/pos.length:0};
}
const ticketOf=rows=>{const d=group(rows,x=>x.doc).filter(d=>d.n>0);return {docs:d.length,ticket:d.length?sum(d,x=>x.n)/d.length:0}};
function hoy(){const n=new Date();return Math.floor(Date.UTC(n.getFullYear(),n.getMonth(),n.getDate())/864e5)+25569}

function alertas(){
  const s=scope(),out=[],add=(sev,cat,titulo,detalle,key)=>out.push({sev,cat,titulo,detalle,key});
  const lines=s.m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as));
  const ds=workdays(),last3=ds.slice(-3),prev=ds.slice(0,-3);
  if(!UI.day){const atraso=M.days.filter(d=>d.w>0&&d.f>M.corte&&d.f<hoy()).length;
    if(atraso)add(1,'Datos','Información desactualizada',`El corte es ${dlabel(M.corte)} y hay ${atraso} día(s) hábil(es) sin cargar.`)}
  lines.forEach(l=>{
    const q=l.n+' · '+l.p,rs=M.rows.filter(r=>r.k===l.key);
    if(/vacante/i.test(l.n)){add(1,'Meta',q,`${money(l.meta)} de meta sin responsable. Reasígnela o repártala.`,l.key);return}
    if(!l.meta){if(l.venta>0)add(2,'Meta',q,`Vende ${money(l.venta)} y no tiene meta.`,l.key);return}
    const sin=[...ds].reverse().findIndex(d=>rs.some(r=>r.f===d.f&&r.n>0)),dias=sin<0?ds.length:sin;
    if(dias>=2)add(1,'Actividad',q,`Lleva ${dias} días hábiles sin ventas.`,l.key);
    if(l.est[1]==='r')add(1,'Ritmo',q,`Proyecta ${pct(l.pp)}. Debe pasar de ${money(M.trans?l.venta/M.trans:0)} a ${money(l.dia)} por día.`,l.key);
    else if(l.est[1]==='y')add(2,'Ritmo',q,`Proyecta ${pct(l.pp)}. Le faltan ${money(Math.max(l.meta-l.proy,0))} sobre su ritmo para llegar a 100%.`,l.key);
    else add(3,'Logro',q,`Va en meta: proyecta ${pct(l.pp)}.`,l.key);
    if(prev.length>=3){const prom=a=>sum(rs.filter(r=>a.some(d=>d.f===r.f)),r=>r.n)/sum(a,d=>d.w),a=prom(last3),b=prom(prev);
      if(b>0&&a<b*.7)add(2,'Tendencia',q,`Bajó de ${money(b)} a ${money(a)} por día hábil en sus últimos 3 días.`,l.key);
      if(b>0&&a>b*1.3)add(3,'Tendencia',q,`Subió de ${money(b)} a ${money(a)} por día hábil en sus últimos 3 días.`,l.key)}
    const br=sum(rs.filter(r=>r.n>0),r=>r.n),dv=-sum(rs.filter(r=>r.n<0),r=>r.n);
    if(br&&dv/br>.05)add(2,'Devoluciones',q,`Devoluciones y notas por ${money(dv)} (${pct(dv/br)} de su venta).`,l.key);
  });
  const tot=sum(s.rows,r=>r.n),top=group(s.rows,r=>r.t)[0];
  if(top&&tot>0&&top.n/tot>.2)add(2,'Concentración',s.name,`Un solo cliente (${top.k}) pesa ${pct(top.n/tot)} de la venta.`);
  const cero=ds.filter(d=>!s.rows.some(r=>r.f===d.f));
  if(cero.length)add(1,'Datos',s.name,`Días hábiles sin ninguna venta: ${cero.map(d=>dlabel(d.f)).join(', ')}. Verifique la carga.`);
  if(M.mesAviso.startsWith('⚠'))add(1,'Datos','Metas del mes',`${M.mesMeta}: ${M.mesAviso.slice(2)}. Revise la celda B1 de la hoja comisiones.`);
  return out.sort((a,b)=>a.sev-b.sev);
}
const SEV={1:['Urgente','r','✕'],2:['Atención','y','▲'],3:['Positivo','g','✓']};

function palancas(s){
  const t=ticketOf(s.rows),docDia=M.trans?t.docs/M.trans:0;
  if(!s.meta||!t.ticket||!M.rest)return '';
  if(s.falta<=0)return '<div class="card"><h3>Palancas para cumplir</h3><p>La meta ya está cumplida.</p></div>';
  const nd=s.dia/t.ticket,up=docDia?s.dia/(docDia*t.ticket)-1:0,mix=Math.sqrt(1+Math.max(up,0))-1;
  const box=(t_,v,d)=>`<div class="lever"><small>${t_}</small><b>${v}</b><span>${d}</span></div>`;
  return `<div class="card"><h3>Tres caminos para cumplir <small>(${money(s.dia)} por día hábil)</small></h3><div class="levers">
  ${box('A. Más ventas',up>0?nd.toFixed(1)+' docs/día':'Mantener',`Hoy: ${docDia.toFixed(1)} documentos por día, al mismo ticket de ${money(t.ticket)}`)}
  ${box('B. Ticket más alto',up>0?money(s.dia/docDia):'Mantener',`Hoy: ${money(t.ticket)} por documento, con los mismos ${docDia.toFixed(1)} al día`)}
  ${box('C. Combinado',up>0?'+'+pct(mix)+' y +'+pct(mix):'Mantener','Subir en esa proporción el número de documentos y el ticket')}</div></div>`;
}
function cascada(lines){
  const g=lines.filter(l=>l.meta).map(l=>({l,gap:Math.max(l.meta-l.proy,0)})).filter(x=>x.gap>0).sort((a,b)=>b.gap-a.gap),tot=sum(g,x=>x.gap);
  if(!tot)return '<p>Nadie proyecta quedar por debajo de su meta.</p>';
  let ac=0;return g.map(x=>{const left=ac/tot*100,w=x.gap/tot*100;ac+=x.gap;return `<div class="row" data-line="${esc(x.l.key)}" data-tip="${esc(x.l.n)}|Faltaría al cierre: ${money(x.gap)}|${pct(x.gap/tot)} de la brecha|Acumulado: ${pct(ac/tot)}"><span>${esc(x.l.n)}</span><div class="wf"><i style="left:${left}%;width:${w}%"></i></div><em>${short(x.gap)} · ${pct(x.gap/tot)}</em></div>`}).join('');
}
function seguimientoClientes(s){
  const ds=workdays();if(ds.length<5)return [];
  const lim=ds.at(-4).f;
  return group(s.rows,r=>r.t).filter(c=>c.n>0&&!/consumidor final|^222222/i.test(c.k)).map(c=>{const rs=s.rows.filter(r=>r.t===c.k);const u=rs.reduce((m,r)=>Math.max(m,r.f),0);return {...c,u,v:rs.find(r=>r.f===u).v}}).filter(c=>c.u<lim).slice(0,15);
}
function cruzada(l){
  const mine=new Set(M.rows.filter(r=>r.k===l.key).map(r=>code(r.d)));
  const peers=M.rows.filter(r=>r.a===l.p&&r.k!==l.key&&r.n>0&&!isSvc(r.d));
  return group(peers,r=>r.d).filter(g=>!mine.has(code(g.k))).slice(0,5);
}
function planTexto(l){
  const c=[],x=cruzada(l).slice(0,3),t=ticketOf(M.rows.filter(r=>r.k===l.key));
  return [`Plan del día · ${l.n} (${l.p})`,`Voy: ${money(l.venta)} de ${money(l.meta)} (${pct(l.av)}).`,`Meta de hoy: ${money(l.dia)}${t.ticket?` (≈ ${Math.ceil(l.dia/t.ticket)} ventas de ${money(t.ticket)})`:''}.`,
    c.length?'Contactar: '+c.map(o=>o.k.replace(/^\S+\s/,'')).join(', ')+'.':'',x.length?'Ofrecer: '+x.map(o=>o.k.replace(/^\S+\s/,'')).join(', ')+'.':''].filter(Boolean).join('\n');
}
function vAlertas(){
  const s=scope(),al=alertas(),f=UI.sev||0,cats=[...new Set(al.map(a=>a.cat))];
  const list=al.filter(a=>(!f||a.sev===f)&&(!UI.cat||a.cat===UI.cat));
  const lines=s.m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as));
  const plan=s.linea&&s.meta&&!/vacante/i.test(s.linea.n)?s.linea:null;
  return `<div class="sevs">${[1,2,3].map(k=>`<button class="sv ${SEV[k][1]} ${f===k?'on':''}" data-sev="${k}"><b>${al.filter(a=>a.sev===k).length}</b>${SEV[k][2]} ${SEV[k][0]}</button>`).join('')}</div>
  <div class="grid2"><div class="card"><h3>Alertas · ${esc(s.name)} <select id="cat"><option value="">Todos los tipos</option>${opts(cats,UI.cat)}</select></h3><div class="scroll">${list.map(a=>`<div class="al ${SEV[a.sev][1]}" ${a.key?`data-line="${esc(a.key)}"`:''}><span>${SEV[a.sev][2]} ${a.cat}</span><b>${esc(a.titulo)}</b><p>${esc(a.detalle)}</p></div>`).join('')||'<p>Sin alertas con este filtro.</p>'}</div></div>
  <div class="card"><h3>Dónde está la brecha <small>(suma de quienes no llegan a su meta)</small></h3>${cascada(lines)}</div></div>
  ${palancas(s)}
  ${plan?`<div class="card plan"><h3>Plan del día <button data-copy="${esc(plan.key)}">Copiar para enviar</button></h3><pre>${esc(planTexto(plan))}</pre></div>
  <div class="card"><h3>Venta cruzada <small>(productos que venden sus compañeros de ${esc(plan.p)} y esta línea no ha vendido este mes)</small></h3>${cruzada(plan).length?gtable(cruzada(plan),'Producto',5):'<p>Sin sugerencias: no hay otros productos en el área.</p>'}</div>`:'<div class="card">Elija un asesor para ver su plan del día y sus oportunidades de venta cruzada.</div>'}`;
}

/* ---------- comportamiento diario ---------- */
function mini(data,key,title,fmt){
  const W=420,H=130,B=18,top=Math.max(...data.map(d=>d[key]),1)*1.15,bw=W/Math.max(data.length,1),prom=sum(data,d=>d[key])/(data.length||1),last=data.at(-1);
  return `<div class="card"><h3>${title} <small>último: ${last?fmt(last[key]):'—'} · promedio: ${fmt(prom)}</small></h3><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${title} por día">
  ${data.map((d,i)=>{const h=Math.max(d[key],0)/top*(H-B),x=i*bw,y=H-B-h,r=Math.min(4,h);return `${h>0?`<path d="M${x+3} ${H-B}V${y+r}q0-${r} ${r}-${r}H${x+bw-3-r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${d.f===UI.dsel?'#104281':'#2a78d6'}"/>`:''}<text x="${x+bw/2}" y="${H-4}" text-anchor="middle">${dlabel(d.f).slice(0,2)}</text><rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" data-dsel="${d.f}" data-tip="${wd(d.f)} ${dlabel(d.f)}|${title}: ${fmt(d[key])}"/>`}).join('')}
  <line x1="0" x2="${W}" y1="${H-B-prom/top*(H-B)}" y2="${H-B-prom/top*(H-B)}" class="le"/></svg></div>`;
}


/* cuánto hay que vender por día para cerrar al 85 / 100 / 120 % */
function cardMetaDia(){
  const s=scope(),ps=(UI.ar||UI.as?lineasVista(s.m).map(l=>({p:l.n,meta:l.meta,venta:l.venta,key:l.key})):bloques(s.m)).filter(p=>p.meta);
  if(!s.meta||!ps.length)return '';
  const T=[...new Set(Object.values(M.escala).flat().map(x=>x[0]).filter(Boolean))].sort((a,b)=>a-b),U=T.length?T:[.85,1,1.2];
  const cells=(meta,venta)=>U.map(t=>{const req=t*meta,f=Math.max(req-venta,0),d=M.rest?f/M.rest:f;return f<=0?`<td class="ok"><b>✓ Alcanzado</b><small>vendido ${pct(venta/meta)}</small></td>`:`<td><b>${money(d)}</b><small>por día · falta ${short(f)}</small></td>`}).join('');
  const fila=(n,meta,venta,extra='',tot=false)=>`<tr${tot?' class="tot"':''} ${extra}><td><b>${esc(n)}</b></td><td>${short(meta)}</td><td>${short(venta)} <small>(${pct(venta/meta)})</small></td><td>${money(M.trans?venta/M.trans:0)}</td>${cells(meta,venta)}</tr>`;
  return `<div class="card"><h3>¿Cuánto hay que vender por día para cerrar al ${U.map(t=>Math.round(t*100)+'%').join(', ').replace(/, ([^,]*)$/,' o $1')}? <small>(${M.rest.toLocaleString('es-CO')} días hábiles restantes; se recalcula con cada actualización de la ejecución)</small></h3>
  <div class="sc"><table class="tiers"><tr><th>${UI.ar||UI.as?'Asesor':'Área'}</th><th>Meta</th><th>Vendido</th><th>Llevamos por día</th>${U.map(t=>`<th>Para cerrar al ${Math.round(t*100)}%</th>`).join('')}</tr>
  ${ps.map(p=>fila(p.p,p.meta,p.venta,p.key?'':`data-f="ar:${esc(p.p)}" style="cursor:pointer"`)).join('')}${ps.length>1?fila('Total',s.meta,s.venta,'',true):''}</table></div></div>`;
}
const vVamos=()=>vVamos0()+cardMetaDia();
const vBrechas=()=>vBrechas0()+cardMetaDia();
/* ========== ventas por día anterior y por semana ========== */
const wkOf=f=>f-((new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7);
const clsQ=q=>!isFinite(q)?'n':q>=1?'g':q>=M.amarillo?'y':'r';
function semanasDe(s){
  const g=new Map();
  M.days.forEach(d=>{const k=wkOf(d.f);let o=g.get(k);if(!o){o={k,ini:d.f,fin:d.f,wt:0,dias:[]};g.set(k,o)}o.ini=Math.min(o.ini,d.f);o.fin=Math.max(o.fin,d.f);o.wt+=d.w;o.dias.push(d)});
  return [...g.values()].sort((a,b)=>a.ini-b.ini).map(o=>{
    const rs=s.rows.filter(r=>r.f>=o.ini&&r.f<=o.fin),wp=sum(o.dias.filter(d=>d.f<=M.corte),d=>d.w),t=ticketOf(rs);
    const porDia=o.dias.map(d=>({f:d.f,w:d.w,past:d.f<=M.corte,n:sum(rs.filter(r=>r.f===d.f),r=>r.n),md:s.meta*d.w/M.total}));
    return {...o,rs,wp,venta:sum(rs,r=>r.n),meta:s.meta*o.wt/M.total,esp:s.meta*wp/M.total,docs:t.docs,ticket:t.ticket,cli:new Set(rs.map(r=>r.t)).size,porDia,
      est:wp===0?'futura':wp<o.wt?'en curso':'cerrada',lab:dlabel(o.ini)+' al '+dlabel(o.fin)};
  });
}
function vAyer(){
  const s=scope(),ws=workdays();
  if(!ws.length)return '<div class="card">Sin días hábiles en el período.</div>';
  let ae=0,av=0;
  const data=ws.map((d,i)=>{const st=dayStats(s.rows,d.f),md=s.meta*d.w/M.total;ae+=md;av+=st.n;return {...st,md,w:d.w,ae,av,q:md?st.n/md:NaN}}).map((d,i,a)=>({...d,ant:a[i-1]})).filter(d=>d.f>=desdeF());
  if(!data.length)return '<div class="card">Sin días hábiles en el período.</div>';
  const sel=data.find(d=>d.f===UI.dsel)||data.at(-1),ant=sel.ant;
  const dl=(k)=>{if(!ant||!ant[k])return 'Sin día anterior';const v=sel[k]/ant[k]-1;return (v>=0?'▲ ':'▼ ')+pct(Math.abs(v))+' vs '+dlabel(ant.f)};
  const rs=s.rows.filter(r=>r.f===sel.f),vsDia=sel.md?(sel.n>=sel.md?'Por encima en '+money(sel.n-sel.md):'Faltó '+money(sel.md-sel.n)):'Sin meta';
  const sinVenta=data.filter(d=>d.w>0&&d.n<=0).length;
  return `<div class="kpis">${kpi((sel.f===data.at(-1).f?'Último día con ventas · ':'')+wd(sel.f)+' '+dlabel(sel.f),money(sel.n),dl('n'),clsQ(sel.q)==='n'?'':clsQ(sel.q))}${kpi('Meta de ese día',s.meta?money(sel.md):'—',s.meta?pct(sel.q)+' · '+vsDia:'Sin meta')}${kpi('Acumulado del mes a ese día',money(sel.av),s.meta?'Tocaba '+money(sel.ae)+' · '+(sel.av>=sel.ae?'+':'−')+short(Math.abs(sel.av-sel.ae)):'')}${kpi('Días sin ventas',sinVenta,'de '+data.length+' hábiles transcurridos',sinVenta?'r':'g')}${kpiPeriodo(s)}</div>
  <div class="card"><h3>Ventas de los días anteriores <small>(toque un día para ver su detalle)</small></h3><div class="sc"><table><tr><th>Día</th><th>Venta</th><th>Meta del día</th><th>Cumplió</th><th>Vs día anterior</th><th>Acumulado</th><th>Debía ir</th><th>Documentos</th><th>Clientes</th><th>Ticket</th></tr>
  ${[...data].reverse().map(d=>{const dv=d.ant&&d.ant.n?d.n/d.ant.n-1:NaN;return `<tr data-dsel="${d.f}" class="${d.f===sel.f?'sel':''}" style="cursor:pointer"><td><b>${wd(d.f)} ${dlabel(d.f)}</b></td><td>${money(d.n)}</td><td>${s.meta?money(d.md):'—'}</td><td>${s.meta?`<span class="b ${clsQ(d.q)}">${pct(d.q)}</span>`:'—'}</td><td>${isFinite(dv)?(dv>=0?'▲ ':'▼ ')+pct(Math.abs(dv)):'—'}</td><td>${short(d.av)}</td><td>${s.meta?short(d.ae):'—'}</td><td>${d.docs}</td><td>${d.cli}</td><td>${money(d.ticket)}</td></tr>`}).join('')}</table></div></div>
  <div class="card"><h3>Detalle de ${wd(sel.f)} ${dlabel(sel.f)}</h3><div class="kpis">${kpi('Venta',money(sel.n),dl('n'))}${kpi('Documentos',sel.docs,dl('docs'))}${kpi('Ticket promedio',money(sel.ticket),dl('ticket'))}${kpi('Devoluciones y notas',money(sel.dev),'del día')}</div>
  <div class="two"><div>${gtable(group(rs,r=>r.v),'Vendedor',10)}</div><div>${gtable(group(rs,r=>r.t),'Cliente',10)}</div></div></div>`;
}
function vSemanal(){
  const s=scope(),W=semanasDe(s).filter(w=>w.est!=='futura'||s.meta);
  const hechas=W.filter(w=>w.est!=='futura'),cur=hechas.at(-1),prev=hechas.at(-2);
  if(!cur)return '<div class="card">Aún no hay semanas con ventas.</div>';
  const full=hechas.filter(w=>w.est==='cerrada'),best=[...full].sort((a,b)=>b.venta-a.venta)[0],worst=[...full].sort((a,b)=>a.venta-b.venta)[0],prom=full.length?sum(full,w=>w.venta)/full.length:0;
  const q=w=>w.esp?w.venta/w.esp:NaN;
  const Wd=560,H=210,L=8,B=34,top=Math.max(...W.map(w=>Math.max(w.venta,w.meta)),1)*1.12,bw=(Wd-L)/W.length,Y=v=>H-B-v/top*(H-B-14);
  const svg=`<svg viewBox="0 0 ${Wd} ${H}" role="img" aria-label="Venta por semana frente a la meta de la semana">${W.map((w,i)=>{const x=L+i*bw,h=Math.max(w.venta,0)/top*(H-B-14),y=H-B-h,r=Math.min(4,h),cc=w.est==='futura'?'#c9ced4':{g:'#1baf7a',y:'#eda100',r:'#d03b3b',n:'#2a78d6'}[clsQ(q(w))];
    return `<g data-tip="Semana ${esc(w.lab)}|Venta: ${money(w.venta)}|Meta de la semana: ${s.meta?money(w.meta):'—'}|Cumplimiento a la fecha: ${s.meta&&w.esp?pct(q(w)):'—'}">${h>0?`<path d="M${x+8} ${H-B}V${y+r}q0-${r} ${r}-${r}H${x+bw-8-r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${cc}"/>`:''}
    ${s.meta?`<line x1="${x+4}" x2="${x+bw-4}" y1="${Y(w.meta)}" y2="${Y(w.meta)}" stroke="#17241f" stroke-width="2" stroke-dasharray="5 3"/>`:''}
    <text x="${x+bw/2}" y="${Math.max(y-5,24)}" text-anchor="middle" class="val">${w.est==='futura'?'':short(w.venta)}</text>${s.meta&&w.esp&&w.est!=='futura'?`<text x="${x+bw/2}" y="${Math.max(y-5,24)-13}" text-anchor="middle" style="font-size:10px;font-weight:700;fill:${cc}">${pct(q(w))}</text>`:''}<text x="${x+bw/2}" y="${H-18}" text-anchor="middle">Sem ${i+1}</text><text x="${x+bw/2}" y="${H-5}" text-anchor="middle" style="font-size:9px">${esc(dlabel(w.ini))}–${esc(dlabel(w.fin))}</text></g>`}).join('')}</svg>`;
  const dias=['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'];
  return `<div class="kpis">${kpi('Semana en curso · '+cur.lab,money(cur.venta),s.meta&&cur.esp?pct(q(cur))+' de lo que tocaba a hoy ('+money(cur.esp)+')':'Sin meta',s.meta?clsQ(q(cur)):'')}${kpi('Vs semana anterior',prev?(cur.venta>=prev.venta?'▲ ':'▼ ')+pct(Math.abs(prev.venta?cur.venta/prev.venta-1:0)):'—',prev?(cur.est==='cerrada'?'Semana completa':'Semana aún en curso')+' · anterior: '+short(prev.venta):'Primera semana')}${kpi('Mejor semana cerrada',best?short(best.venta):'—',best?best.lab:'Aún no hay semanas cerradas','g')}${kpi('Promedio semanal',full.length?short(prom):'—',full.length?'en '+full.length+' semanas cerradas':'')}${kpiPeriodo(s)}</div>
  <div class="card"><h3>Venta por semana frente a la meta <small>(línea punteada = meta de la semana)</small></h3>${svg}</div>
  <div class="card"><h3>Mapa semana por semana <small>(cada cuadro es lo vendido ese día; el color es el cumplimiento de la meta del día)</small></h3><div class="sc"><table class="hm"><tr><th>Semana</th>${dias.map(d=>`<th>${d}</th>`).join('')}<th>Total</th></tr>
  ${W.map((w,i)=>`<tr><td><b>Sem ${i+1}</b><br><small>${esc(w.lab)}</small></td>${dias.map((_,j)=>{const d=w.porDia.find(x=>(wd(x.f))===dias[j]);if(!d)return '<td></td>';if(!d.past)return `<td class="hn">${d.w?'':'—'}</td>`;const qq=d.md?d.n/d.md:NaN;return `<td class="h${d.w===0&&d.n<=0?'n':d.n<=0?'k':clsQ(qq)}" data-dsel="${d.f}" style="cursor:pointer" title="${wd(d.f)} ${dlabel(d.f)}">${d.w===0&&d.n<=0?'—':celda(d.n)}</td>`}).join('')}<td><b>${short(w.venta)}</b></td></tr>`).join('')}</table></div><p><small>Negro = día hábil sin ventas. Gris = día que aún no llega.</small></p></div>
  <div class="card"><h3>Comparativo de semanas</h3><div class="sc"><table><tr><th>Semana</th><th>Venta</th><th>Meta de la semana</th><th>Cumplió</th><th>Vs semana anterior</th><th>Documentos</th><th>Clientes</th><th>Ticket</th></tr>
  ${W.filter(w=>w.est!=='futura').map((w,i,a)=>{const pv=a[i-1],dv=pv&&pv.venta&&w.est==='cerrada'?w.venta/pv.venta-1:NaN;return `<tr><td><b>${esc(w.lab)}</b> ${w.est==='en curso'?'<span class="b y">en curso</span>':''}</td><td>${money(w.venta)}</td><td>${s.meta?money(w.meta):'—'}</td><td>${s.meta&&w.esp?`<span class="b ${clsQ(q(w))}">${pct(q(w))}</span>`:'—'}</td><td>${isFinite(dv)?(dv>=0?'▲ ':'▼ ')+pct(Math.abs(dv)):'—'}</td><td>${w.docs}</td><td>${w.cli}</td><td>${money(w.ticket)}</td></tr>`}).join('')}</table></div></div>`;
}
function vSemanas(){
  const s=scope(),W=semanasDe(s),hechas=W.filter(w=>w.est!=='futura');
  if(!hechas.length)return '<div class="card">Aún no hay semanas con ventas.</div>';
  const q=w=>w.esp?w.venta/w.esp:NaN;
  const cards=hechas.map((w,i)=>{
    const pv=hechas[i-1],dd=w.porDia.filter(d=>d.past&&d.w>0),mj=[...dd].sort((a,b)=>b.n-a.n)[0],pe=[...dd].sort((a,b)=>a.n-b.n)[0],ceros=dd.filter(d=>d.n<=0);
    const vend=group(w.rs,r=>r.v),cli=group(w.rs,r=>r.t),tv=vend[0],tc=cli[0],tot=w.venta||1;
    const L=[];
    L.push(s.meta?`Vendió <b>${money(w.venta)}</b>${w.est==='cerrada'?` de <b>${money(w.meta)}</b> de meta (<b>${pct(q(w))}</b>).`:` frente a <b>${money(w.esp)}</b> que tocaba a hoy (<b>${pct(q(w))}</b>); la semana aún no termina.`}`:`Vendió <b>${money(w.venta)}</b> (sin meta).`);
    if(pv&&pv.est!=='futura'){const a=q(w),b=q(pv);L.push(s.meta&&isFinite(a)&&isFinite(b)?`Frente a la semana anterior el cumplimiento ${a>=b?'subió':'bajó'} ${Math.abs((a-b)*100).toLocaleString('es-CO',{maximumFractionDigits:1})} puntos (${pct(b)} → ${pct(a)}).`:`Semana anterior: ${money(pv.venta)}.`)}
    if(mj&&pe&&mj.f!==pe.f)L.push(`Mejor día: <b>${wd(mj.f)} ${dlabel(mj.f)}</b> con ${money(mj.n)}. Día más flojo: <b>${wd(pe.f)} ${dlabel(pe.f)}</b> con ${money(pe.n)}.`);
    if(ceros.length)L.push(`⚠️ Sin ventas en: ${ceros.map(d=>wd(d.f)+' '+dlabel(d.f)).join(', ')}.`);
    if(tv)L.push(`Quien más aportó: <b>${esc(tv.k)}</b> (${pct(tv.n/tot)} de la semana). Cliente que más compró: <b>${esc(tc.k)}</b> (${money(tc.n)}).`);
    L.push(`${w.docs} documentos · ${w.cli} clientes · ticket promedio ${money(w.ticket)}.`);
    return `<div class="card"><h3>Semana ${i+1} · ${esc(w.lab)} ${w.est==='en curso'?'<span class="b y">en curso</span>':''} ${s.meta&&w.esp?`<span class="b ${clsQ(q(w))}">${pct(q(w))}</span>`:''}</h3>${s.meta&&w.esp?bar(Math.min(q(w),1.2)/1.2,[0,clsQ(q(w))==='n'?'g':clsQ(q(w))],1/1.2):''}<ul class="lect">${L.map(x=>`<li>${x}</li>`).join('')}</ul></div>`}).reverse().join('');
  const falta=Math.max(s.meta-s.venta,0),pend=W.filter(w=>w.est!=='cerrada').map(w=>{const dr=sum(w.dias.filter(d=>d.f>M.corte),d=>d.w);return {w,dr,need:M.rest?falta*dr/M.rest:0}}).filter(x=>x.dr>0);
  const plan=s.meta?`<div class="card"><h3>Lo que falta para cerrar la meta, por semana</h3>${falta>0?`<p>Faltan <b>${money(falta)}</b> en <b>${M.rest}</b> días hábiles (${money(M.rest?falta/M.rest:0)} por día). Repartido por semana:</p><div class="sc"><table><tr><th>Semana</th><th>Días hábiles que faltan</th><th>Hay que vender</th></tr>${pend.map(x=>`<tr><td>${esc(x.w.lab)}</td><td>${x.dr.toLocaleString("es-CO")}</td><td><b>${money(x.need)}</b></td></tr>`).join('')}</table></div>`:'<p>✅ La meta del mes ya está cumplida.</p>'}</div>`:'';
  return plan+cards;
}
function vDiario(){
  const s=scope(),data=workdays().filter(d=>d.f>=desdeF()).map(d=>({...dayStats(s.rows,d.f),md:s.meta*d.w/M.total,w:d.w}));
  if(!data.length)return '<div class="card">Sin días hábiles en el período.</div>';
  const i=Math.max(data.findIndex(d=>d.f===UI.dsel),0),sel=data.some(d=>d.f===UI.dsel)?data[i]:data.at(-1),ant=data[data.indexOf(sel)-1];
  const delta=(k)=>{if(!ant||!ant[k])return 'Sin día anterior';const v=sel[k]/ant[k]-1;return (v>=0?'▲ ':'▼ ')+pct(Math.abs(v))+' vs '+dlabel(ant.f)};
  const hoyD=hoyS(),cur=d=>d.f===hoyD,cerr=data.filter(d=>!cur(d)),base=cerr.length?cerr:data; /* v180: el día de hoy está en curso: su venta es parcial y no cuenta como «flojo» ni como día incumplido */
  const rs=s.rows.filter(r=>r.f===sel.f),best=[...base].sort((a,b)=>b.n-a.n)[0],worst=[...base].sort((a,b)=>a.n-b.n)[0];
  const dows=['Lun','Mar','Mié','Jue','Vie','Sáb'].map(n=>{const a=base.filter(d=>wd(d.f)===n);return {n,v:a.length?sum(a,d=>d.n)/a.length:0,c:a.length}}).filter(x=>x.c),mx=Math.max(...dows.map(d=>d.v),1);
  const cum=base.filter(d=>d.md&&d.n>=d.md).length;
  return `<div class="kpis">${kpi('Días que cumplieron',s.meta?cum+' de '+base.length:'—','Meta diaria '+short(s.meta/M.total))}${kpi('Mejor día',short(best.n),wd(best.f)+' '+dlabel(best.f),'g')}${kpi('Día más flojo',short(worst.n),wd(worst.f)+' '+dlabel(worst.f),'r')}${kpi('Devoluciones y notas',short(sum(data,d=>d.dev)),pct(sum(data,d=>d.dev)/(sum(data,d=>d.n+d.dev)||1))+' de la venta')}${kpiPeriodo(s)}</div>
  <div class="card"><h3>Semáforo por día <small>(clic para abrir el día)</small></h3><div class="cal">${data.map(d=>{const q=d.md?d.n/d.md:NaN,en=cur(d),c=en||!d.md?'n':q>=1?'g':q>=M.amarillo?'y':'r';return `<button class="${c} ${d.f===sel.f?'on':''}" data-dsel="${d.f}"><small>${wd(d.f)} ${dlabel(d.f)}</small><b>${short(d.n)}</b><em>${en?'⏳ en curso':d.md?pct(q):'—'}</em></button>`}).join('')}</div></div>
  <div class="grid2">${mini(data,'n','Venta',short)}${mini(data,'docs','Documentos',v=>v.toLocaleString('es-CO',{maximumFractionDigits:0}))}${mini(data,'ticket','Ticket promedio',short)}${mini(data,'cli','Clientes',v=>v.toLocaleString('es-CO',{maximumFractionDigits:0}))}</div>
  <div class="card"><h3>Detalle de ${wd(sel.f)} ${dlabel(sel.f)}${cur(sel)?' <small>⏳ día en curso: la venta es parcial hasta el cierre del día</small>':''}</h3><div class="kpis">${kpi('Venta',money(sel.n),delta('n'))}${kpi('Documentos',sel.docs,delta('docs'))}${kpi('Ticket promedio',money(sel.ticket),delta('ticket'))}${kpi('Líneas por documento',sel.lpd.toFixed(1),delta('lpd'))}</div>
  <div class="two"><div>${gtable(group(rs,r=>r.v),'Vendedor',10)}</div><div>${gtable(group(rs,r=>r.t),'Cliente',10)}</div></div></div>
  <div class="card"><h3>Patrón por día de la semana <small>(venta promedio; con pocas semanas es solo orientativo)</small></h3>${dows.map(d=>`<div class="row"><span>${d.n} (${d.c})</span>${bar(d.v/mx,[0,'n'],null,short(d.v))}<em>${d.c} días</em></div>`).join('')}</div>`;
}
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-sev],[data-dsel],[data-copy]');if(!t)return;
  if(t.dataset.sev){UI.sev=UI.sev===+t.dataset.sev?0:+t.dataset.sev;render(true)}
  else if(t.dataset.dsel){UI.dsel=+t.dataset.dsel;render(true)}
  else{const l=model().lineas.find(x=>x.key===t.dataset.copy),txt=planTexto(l),ok=()=>{t.textContent='Copiado ✓'},fb=()=>{const a=document.createElement('textarea');a.value=txt;document.body.append(a);a.select();document.execCommand('copy');a.remove();ok()};
    navigator.clipboard?navigator.clipboard.writeText(txt).then(ok,fb):fb()}
});
document.addEventListener('change',e=>{if(e.target.id==='cat'){UI.cat=e.target.value;render(true)}});

/* ---------- eventos ---------- */
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-tab],[data-punto],[data-line],[data-day],[data-per],[data-sel],[data-close],#csvq,#csvm,#reset,#play,#clear');if(!t)return;
  if(t.id==='play'){play();return}
  if(t.id==='clear'){stop();FSEC[seccion(UI.tab)].forEach(quitar);UI.ar=UI.as=UI.estado=UI.cat=UI.kq=UI.cq='';UI.day=null;UI.des='';UI.sel=null;UI.sinSub=UI.csin=false;UI.sev=UI.extra=UI.cp=UI.kp=0;UI.q={punto:'',vend:'',texto:'',desde:'',hasta:'',grupo:'cliente'};render();return}
  if(t.dataset.line){const l=M.lineas.find(x=>x.key===t.dataset.line);UI.ar=l.p;UI.as=l.key;ir('vamos');UI.ar=l.p;UI.as=l.key;render();scrollTo(0,0);return}
  if(t.dataset.day){stop();UI.day=+t.dataset.day;render();return}
  if(t.dataset.per){UI.per=t.dataset.per;render();return}
  if(t.dataset.tab){ir(t.dataset.tab);render()}
  else if(t.dataset.punto){UI.ar=t.dataset.punto;UI.as='';ir('vamos');render();scrollTo(0,0)}
  else if(t.dataset.sel){e.preventDefault();UI.sel=t.dataset.sel;render();scrollTo(0,0)}
  else if(t.hasAttribute('data-close')){UI.sel=null;render()}
  else if(t.id==='reset'){UI.sim={};store.set('sim',{});render()}
  else if(t.id==='csvq')csv('consulta_ventas.csv',[['Fecha','Vendedor','Punto','Documento','Cliente','Producto','Cantidad','Venta neta'],...qRows().map(r=>[dlabel(r.f),r.v,r.a,r.doc,r.t,r.d,r.q,Math.round(r.n)])]);
  else if(t.id==='csvm'){const com=store.get('compromisos',{});csv('escenario_metas.csv',[['Punto','Asesor','Meta simulada','Venta','% proyectado','Requerido por día','Comisión','Compromiso'],...model(true).lineas.map(l=>[l.p,l.n,l.meta,Math.round(l.venta),pct(l.pp),Math.round(l.dia),Math.round(l.com),com[l.key]||''])])}
});
document.addEventListener('input',e=>{
  const t=e.target;
  if(t.id==='gday'){stop();const ds=M.days.filter(d=>d.f<=M.max),d=ds[+t.value];UI.day=d.f===M.max?null:d.f;if(UI.des&&UI.des>d.f)UI.des=d.f<=ds[0].f?'':d.f;render(true);return}
  if(t.id==='gdes'){stop();const ds=M.days.filter(d=>d.f<=M.max),i=Math.min(+t.value,Math.max(ds.findIndex(d=>d.f===M.corte),0));UI.des=i?ds[i].f:'';render(true);return}
  if(t.id==='extra'){UI.extra=+t.value;$('#sim2').innerHTML=extraHTML();return}
  if(t.id.startsWith('q_')){UI.q[t.id.slice(2)]=t.value;$('#qres').innerHTML=qResult()}
  else if(t.dataset.sim){const v=t.value===''?undefined:Math.max(+t.value,0);if(v===undefined)delete UI.sim[t.dataset.sim];else UI.sim[t.dataset.sim]=v;store.set('sim',UI.sim);$('#sim').innerHTML=simSummary()}
  else if(t.dataset.c){const c=store.get('compromisos',{});c[t.dataset.c]=t.value;store.set('compromisos',c)}
});
document.addEventListener('change',e=>{
  const t=e.target;
  if(t.id==='sinSub'){UI.sinSub=t.checked;render()}
  else if(t.id==='gar'){UI.ar=t.value;UI.as='';UI.sel=null;render()}
  else if(t.id==='gas'){UI.as=t.value;UI.extra=0;if(t.value)UI.ar=M.lineas.find(l=>l.key===t.value).p;UI.sel=null;render()}
  else if(t.id==='fe'){UI.estado=t.value;render()}
  else if(t.id==='pn'){UI.pn=+t.value;const y=scrollY;render(true);scrollTo(0,y)}
  else if(t.id==='fosl'){UI.fo=+t.max-(+t.value);render(true)}
  else if(t.id==='rmes'){UI.rm=+t.value;UI.rd={};const y=scrollY;render(true);scrollTo(0,y)}
  else if(t.id==='rcap'){UI.rc=+t.value;UI.rd={};const y=scrollY;render(true);scrollTo(0,y)}
});

/* ---------- vínculo con el archivo ---------- */
const status=(s,bad)=>{$('#status').textContent=s;$('#status').className=bad?'bad':''};
async function load(file){
  try{const m=parse(new Uint8Array(await file.arrayBuffer()));M=m;render();status(`${file.name} · leído ${new Date().toLocaleTimeString('es-CO')}`);return true}
  catch(err){console.error(err);status('No se pudo leer: '+err.message,true);return false}
}
/* ---------- tooltip ---------- */
document.addEventListener('pointermove',e=>{
  const t=e.target.closest?.('[data-tip]'),tip=$('#tip');
  if(!t){tip.hidden=true;return}
  tip.hidden=false;tip.innerHTML=t.dataset.tip.split('|').map((x,i)=>i?`<div>${esc(x)}</div>`:`<b>${esc(x)}</b>`).join('')+(t.closest(FSEL)&&!t.closest('[data-cli]')?'<small>👆 Clic para filtrar</small>':t.closest('[data-cli]')?'<small>👆 Clic para abrir el cliente</small>':'');
  tip.style.left=Math.min(e.clientX+14,innerWidth-tip.offsetWidth-8)+'px';tip.style.top=Math.min(e.clientY+14,innerHeight-tip.offsetHeight-8)+'px';
});

/* ========== histórico y clientes ========== */
const SUB=/subdistribuci/i;
let HS=null, CL=null, clKey='';
const med=a=>{const s=[...a].sort((x,y)=>x-y),m=s.length>>1;return s.length%2?s[m]:(s[m-1]+s[m])/2};
const MES=['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
const moDe=s=>ym(s)%12;
const cid=t=>{const a=String(t).trim().split(/\s+/)[0];return /^\d{5,}/.test(a)?a:String(t).trim().toUpperCase()};
const anon=t=>/consumidor final|^222222/i.test(t);
function parseHist(buf,acc){
  const wb=XLSX.read(buf,{type:'array',dense:true,cellFormula:false,cellHTML:false,cellText:false});
  const A=acc||{rows:[],V:[],T:[],P:[],iv:new Map(),it:new Map(),ip:new Map(),hojas:[],vis:new Set()};
  const {rows,V,T,P,iv,it,ip,hojas}=A,antes=A.vis,nuevas=new Set();
  const id=(arr,map,v)=>{let i=map.get(v);if(i===undefined){i=arr.push(v)-1;map.set(v,i)}return i};
  for(const name of wb.SheetNames){
    const a=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null});if(!a.length){hojas.push({name,n:0});continue}
    const H=a[0].map(h=>String(h||'').trim().toLowerCase()),col=n=>H.findIndex(h=>h.startsWith(n));
    const c=[col('vendedor'),col('fecha'),col('tercero'),col('descrip'),col('cantidad'),col('venta neta'),col('documento')];
    if(c.slice(0,6).some(i=>i<0)){hojas.push({name,n:0,mal:1});continue}
    const n0=rows.length;let tot=0,rep=0;
    for(let k=1;k<a.length;k++){const r=a[k],v=r[c[0]],f=r[c[1]];if(!v||typeof f!=='number')continue;
      const ln=[id(V,iv,v),Math.floor(f),id(T,it,String(r[c[2]]||'')),id(P,ip,String(r[c[3]]||'')),num(r[c[4]]),num(r[c[5]]),c[6]<0?'':String(r[c[6]]??'')];
      if(acc){const q=ln.join('|');tot++;if(antes.has(q)){rep++;continue}nuevas.add(q)}
      rows.push(ln)}
    hojas.push({name:(A.arch?A.arch+' › ':'')+name,n:rows.length-n0,rep:tot>0&&rep===tot?1:0});
  }
  nuevas.forEach(q=>antes.add(q));
  if(!rows.length)throw new Error('No encontré ventas. Se necesitan las columnas Vendedor, Fecha, Tercero, Descripción, Cantidad y Venta Neta.');
  return A;
}
let _hm=null;function hsMax(){const y0=M?Math.floor(ym(M.corte)/12)*12:0,k=HS.rows.length+'|'+y0;if(_hm&&_hm.r===HS.rows&&_hm.k===k)return _hm.v;let m=0,g=0;for(const r of HS.rows){if(r[1]>g)g=r[1];if(r[1]>m&&ym(r[1])>=y0)m=r[1]}m=m||g;_hm={r:HS.rows,k,v:m};return m}
const hsSinAnio=()=>!!(M&&HS&&!HS.rows.some(r=>ym(r[1])>=Math.floor(ym(M.corte)/12)*12));

async function loadHist(files){
  files=[].concat(files);
  status('Leyendo el histórico, puede tardar unos segundos…');await new Promise(r=>setTimeout(r,60));
  try{let acc=files.length>1?{rows:[],V:[],T:[],P:[],iv:new Map(),it:new Map(),ip:new Map(),hojas:[],vis:new Set()}:null,r0=null;
    for(const f of files){if(acc)acc.arch=f.name.replace(/\.xlsx?$/i,'').slice(0,40);const r=parseHist(new Uint8Array(await f.arrayBuffer()),acc);if(!acc)r0=r;await new Promise(r=>setTimeout(r,20))}
    HS=r0||acc;delete HS.iv;delete HS.it;delete HS.ip;delete HS.vis;delete HS.arch;HS.name=files.map(f=>f.name).join(' + ');clKey='';
    status(`Histórico cargado: ${HS.rows.length.toLocaleString('es-CO')} líneas`);render();return true}
  catch(e){console.error(e);status('No se pudo leer el histórico: '+e.message,true);return false}
}
/* histórico (meses anteriores) + mes en curso */
function todas(todos){
  const mes=ym(M.corte),y0=Math.floor(mes/12)*12,a=HS.rows.filter(r=>ym(r[1])<mes&&(todos||ym(r[1])>=y0)&&!M.subV.has(HS.V[r[0]])).map(r=>({v:HS.V[r[0]],f:r[1],t:HS.T[r[2]],d:HS.P[r[3]],q:r[4],n:r[5],doc:r[6]}));
  const b=a.concat(M.rows);
  if(ENL===null)cargarEnl();
  return LMAP.size?b.map(r=>{const g=LMAP.get(cid(r.t));return g&&r.t!==g.n?{...r,t:g.n}:r}):b;
}
function duenos(){
  const m=new Map();M.all.forEach(r=>{const o=m.get(r.v)||{};o[r.k]=(o[r.k]||0)+1;m.set(r.v,o)});
  const out=new Map();m.forEach((o,v)=>{const k=Object.entries(o).sort((a,b)=>b[1]-a[1])[0][0];out.set(v,{k,a:k.split('|')[0]})});return out;
}
let CLI=[];
const serialMas=(f,dy)=>{const d=new Date(Math.round((f-25569)*864e5));return Date.UTC(d.getUTCFullYear()+dy,d.getUTCMonth(),d.getUTCDate())/864e5+25569};
function clientes(){
  if(!HS||!M)return [];
  const key=M.corte+'|'+M.all.length+'|'+HS.rows.length+'|'+LMAP.size;if(key===clKey)return CL;
  /* v51: todo el histórico (2024, 2025…) alimenta el comportamiento: ciclo de compra, primera compra, reactivados y tendencia contra el año anterior.
     Las cifras «del año» (rows, total, meses) siguen siendo del año en curso. */
  const g=new Map(),own=duenos(),mesAct=ym(M.corte),y0=Math.floor(mesAct/12)*12,anioAct=y0/12,corteAnt=serialMas(M.corte,-1);
  for(const r of todas(true)){if(anon(r.t))continue;const k=cid(r.t);let c=g.get(k);if(!c){c={k,t:r.t,rows:[],total:0,dias:[],mv:new Map(),pa:{},ytdAnt:0,ult:0,lastRow:null};g.set(k,c)}
    const m=ym(r.f);c.mv.set(m,(c.mv.get(m)||0)+r.n);
    if(r.n>0){c.dias.push(r.f);const y=Math.floor(m/12);c.pa[y]=(c.pa[y]||0)+r.n;if(y===anioAct-1&&r.f<=corteAnt)c.ytdAnt+=r.n}
    if(r.f>=c.ult){c.ult=r.f;c.lastRow=r}
    if(m>=y0){c.rows.push(r);c.total+=r.n}}
  const PMc=pfxMapa(),todosC=[...g.values()].map(c=>{
    const dias=[...new Set(c.dias)].sort((a,b)=>a-b);if(!dias.length||sum(Object.values(c.pa),x=>x)<=0)return null;
    const ult=dias.at(-1),rec=M.corte-ult,dr=dias.slice(-13),ciclo=dias.length>=3?med(dr.slice(1).map((d,i)=>d-dr[i])):null;
    const ini=ym(dias[0]),ini12=Math.max(ini,mesAct-12),nm=Math.max(mesAct-ini12,1);
    const ventana=(a,b)=>{let t=0;for(let m=a;m<b;m++)t+=c.mv.get(m)||0;return t},prom=ventana(ini12,mesAct+1)/(mesAct===ini12?1:nm);
    const rec3=ventana(mesAct-3,mesAct)/3,b0=Math.max(ini,mesAct-15),antes=b0<mesAct-3?ventana(b0,mesAct-3)/(mesAct-3-b0):0;
    const fr=dias.find(d=>d>=M.corte-90),pv=fr?dias.filter(d=>d<fr).at(-1):null,reactiv=!!(fr&&pv&&fr-pv>=180&&ini!==mesAct);
    let est;
    if(rec>365)est='Inactivo';
    else if(ini===mesAct)est='Nuevo';
    else if(reactiv)est='Reactivado';
    else if(ciclo===null)est=rec>60?'Ocasional':'Activo';
    else if(rec>90&&rec>2*ciclo)est='Perdido';
    else if(rec>21&&rec>2*Math.max(ciclo,7))est='En riesgo';
    else if(antes>0&&rec3<antes*.6)est='Comprando menos';
    else est='Activo';
    const last=c.lastRow,o=own.get(last.v);
    const pa=new Map();for(const r of c.rows){if((r.n||0)<=0||(r.q||0)<=0)continue;const pf=pfxDe(r.doc);if(!/^FV/.test(pf))continue;const pn=PMc[pf];if(pn)pa.set(pn,(pa.get(pn)||0)+r.n)}
    let areaPf=pa.size?[...pa.entries()].sort((a,b)=>b[1]-a[1])[0][0]:(PMc[pfxDe(last.doc)]||'');areaPf=areaPf&&areaPf!=='Sin clasificar'?areaPunto(areaPf):'';
    const anio=anioAct,mm=Array.from({length:mesAct%12+1},()=>({n:0,q:0,c:0,docs:new Set()})),todosDocs=new Set();
    for(const r of c.rows){const k=ym(r.f);if(Math.floor(k/12)!==anio||k>mesAct)continue;const x=mm[k%12];x.n+=r.n;x.q+=r.q;if(r.n>0){const d=(r.doc||'')+'#'+r.f;x.docs.add(d);todosDocs.add(d)}}
    mm.forEach(x=>{x.n=Math.round(x.n);x.c=x.docs.size;delete x.docs});
    const nc=todosDocs.size,activos=mm.filter(x=>x.n>0).length,cerr=mm.slice(0,mesAct%12),u3=sum(cerr.slice(-3),x=>x.n)/3,p3=sum(cerr.slice(-6,-3),x=>x.n)/3,tend=p3>0?u3/p3-1:null;
    const ytd=c.pa[anioAct]||0,vsAnt=c.ytdAnt>0?ytd/c.ytdAnt-1:null,mejorY=Object.entries(c.pa).sort((x,y)=>y[1]-x[1])[0];
    const {dias:_d,mv:_m,lastRow:_l,...base}=c;
    return {...base,al:(LMAP.get(c.k)?.m||[]).map(x=>x.n).join(' '),mm,nc,activos,tend,ticket:nc?c.total/nc:0,ult,rec,ciclo,prom,est,v:last.v,linea:o?.k||'',area:areaPf||o?.a||'',areaV:o?.a||'',sinVend:!o,compras:dias.length,primera:dias[0],ytd,vsAnt,mejorAnio:+mejorY[0],mejorVal:mejorY[1],vida:sum(Object.values(c.pa),x=>x),nAnios:Object.keys(c.pa).length};
  }).filter(Boolean);
  CL=todosC.filter(c=>c.est!=='Inactivo').sort((a,b)=>b.prom-a.prom);
  CLI=todosC.filter(c=>c.est==='Inactivo').sort((a,b)=>b.mejorVal-a.mejorVal);
  clKey=key;return CL;
}
const enAlcance=()=>clientes().filter(c=>(!UI.ar||c.area===UI.ar)&&(!UI.as||c.linea===UI.as));
const cesSel=()=>String(UI.ce||'').split('|').filter(Boolean);
const estOk=c=>{const s=cesSel();return !s.length||s.includes(c.est)};
const cesTxt=()=>cesSel().join(' + ');
const CEST=[['En riesgo','y','▲'],['Perdido','r','✕'],['Comprando menos','y','▼'],['Activo','g','✓'],['Reactivado','g','↩'],['Nuevo','g','★'],['Ocasional','n','•']];
const cbadge=e=>{const x=CEST.find(s=>s[0]===e);return `<span class="b ${x[1]}">${x[2]} ${e}</span>`};
const riesgo=a=>a.filter(c=>c.est==='En riesgo'||c.est==='Comprando menos');
const gestion=()=>store.get('gestion',{});
/* venta por mes del alcance y por día hábil */
function porMes(){
  const own=duenos(),fest=new Set(M.festivos),res=new Map();
  for(const r of todas()){const o=own.get(r.v);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const k=ym(r.f),x=res.get(k)||{k,n:0,max:0};x.n+=r.n;x.max=Math.max(x.max,r.f);res.set(k,x)}
  return [...res.values()].sort((a,b)=>a.k-b.k).map(x=>{let dh=0;for(let f=x.max;ym(f)===x.k;f--){const d=new Date(Math.round((f-25569)*864e5)).getUTCDay();if(!fest.has(f)&&d!==0)dh+=d===6?.5:1}
    return {...x,dh,dia:x.n/(dh||1),mes:MES[x.k%12],act:x.k===ym(M.corte)}});
}
function barrasMes(data,key,title){
  const W=560,H=200,B=20,top=Math.max(...data.map(d=>d[key]),1)*1.15,bw=W/data.length;
  return `<div class="card"><h3>${title}</h3><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${title}">${data.map((d,i)=>{const h=Math.max(d[key],0)/top*(H-B-16),x=i*bw,y=H-B-h;return `<rect x="${x+4}" y="${y}" width="${bw-8}" height="${h}" rx="4" fill="${d.act?'#104281':'#86b6ef'}"/><text x="${x+bw/2}" y="${y-4}" text-anchor="middle">${Math.round(d[key]/1e6)}</text><text x="${x+bw/2}" y="${H-5}" text-anchor="middle">${d.mes}${d.act?'*':''}</text><rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" data-mes="${d.k%12}" data-tip="${d.mes}${d.act?' (parcial)':''}|Venta: ${money(d.n)}|Días hábiles: ${d.dh}|Por día hábil: ${money(d.dia)}"/>`}).join('')}</svg><div class="leg">Cifras en millones. * Mes en curso, incompleto.</div></div>`;
}
const FREQ={'1':['Solo 1 mes',1,1],'2':['2 a 3 meses',2,3],'4':['4 a 7 meses',4,7],'8':['8 meses o más',8,99]};
const nmes=()=>ym(M.corte)%12+1;
const flecha=t=>t==null?'—':`<span class="${t>=0?'up':'down'}">${t>=0?'▲':'▼'} ${pct(Math.abs(t))}</span>`;
const miles=n=>Math.abs(n)>=1e6?(n/1e6).toLocaleString('es-CO',{maximumFractionDigits:1})+' M':n?Math.round(n/1e3).toLocaleString('es-CO')+' K':'·';
const METRICA={n:['Valor comprado',x=>x.n,miles],c:['Número de compras',x=>x.c,v=>v||'·'],q:['Unidades',x=>x.q,v=>v?Math.round(v).toLocaleString('es-CO'):'·']};
function lectura(c){
  const meses=nmes(),sin=c.mm.map((x,i)=>x.n>0?null:MES[i]).filter(Boolean),mejor=c.mm.reduce((a,x,i)=>x.n>c.mm[a].n?i:a,0);
  const t=[`Compró en <b>${c.activos} de ${meses} meses</b>, con ${c.nc} compras y un promedio de <b>${money(c.ticket)}</b> por compra.`,`Su mejor mes fue <b>${MES[mejor]}</b> (${money(c.mm[mejor].n)}).`];
  if(sin.length&&sin.length<meses)t.push(`Sin compras en: ${sin.join(', ')}.`);
  if(c.tend!=null)t.push(`Los últimos 3 meses cerrados van ${c.tend>=0?'<b>por encima</b>':'<b>por debajo</b>'} de los 3 anteriores en ${pct(Math.abs(c.tend))}.`);
  if(c.ciclo)t.push(`Compra cada ${Math.round(c.ciclo)} días y lleva ${c.rec} sin comprar${c.rec>c.ciclo*1.5?': <b>ya está atrasado</b>':''}.`);
  return t.join(' ');
}
function contactoLinea(c){
  if(!CONT)return `<p style="background:#f4f8fd;border-radius:8px;padding:8px 10px">📇 ${CONTERR?'<b>Contacto:</b> '+esc(CONTERR):'Cargando los datos de contacto del cliente… aparecerán aquí en unos segundos.'}</p>`;
  const x=ctc(c);
  if(!x)return `<p style="background:#f4f8fd;border-radius:8px;padding:8px 10px">📇 Este cliente no aparece en el archivo de contactos «${esc(CONT.name||'')}».</p>`;
  return `<p style="background:#f4f8fd;border-radius:8px;padding:8px 10px;line-height:1.7">📱 <b>Teléfono:</b> ${telsHtml(x)}<br>📍 <b>Dirección:</b> ${x.dir&&x.dir!=='0'?esc(x.dir):'<span style="color:#8a8f98">sin dirección</span>'}${x.ciu?' · <b>'+esc(x.ciu)+'</b>':''}${x.c1||x.c2?`<br><small>${x.c1?'Clasificación: '+esc(x.c1):''}${x.c1&&x.c2?' · ':''}${x.c2?'Asesor asignado: '+esc(x.c2):''}</small>`:''}</p>`;
}
function ventanaFicha(c){
  const g=UI.fg||'mes',hasta=Math.floor(M.corte),yr=f=>new Date(Math.round((f-25569)*864e5)).getUTCFullYear(),ini=f=>{const n=Math.floor(f);return n-((new Date((n-25569)*864e5).getUTCDay()+6)%7)},ok=UI.fo||0,dU=(y,m,d)=>Date.UTC(y,m,d)/864e5+25569;
  let a0,a1,et;
  if(g==='anio'){a0=Math.min(...c.rows.map(r=>r.f),hasta);a1=hasta;et='todos los años'}
  else if(g==='mes'){const y=UI.fy||yr(M.corte);if(typeof UI.fmes==='number'){a0=dU(y,UI.fmes,1);a1=Math.min(dU(y,UI.fmes+1,0),hasta);et=MES[UI.fmes]+' '+y}else{a0=dU(y,0,1);a1=Math.min(dU(y,11,31),hasta);et='año '+y}}
  else if(g==='sem'){const w1=ini(M.corte)-7*26*ok;a0=w1-7*25;a1=Math.min(w1+6,hasta);et='26 semanas'}
  else{const d1=hasta-45*ok;a0=d1-44;a1=d1;et='45 días'}
  return {g,a0,a1,et,txt:et+' · del '+fecha(Math.floor(a0))+' al '+fecha(Math.floor(a1)),rs:c.rows.filter(r=>r.f>=a0&&r.f<a1+1)};
}
function matrizProductos(c,V,max){
  let ser=serieCliente(c,V.g);
  if(V.g==='mes'&&typeof UI.fmes==='number'){const d0=Math.floor(V.a0),d1=Math.floor(V.a1),ks=Array.from({length:Math.max(d1-d0+1,0)},(_,i)=>d0+i);ser=ks.map(k=>({lab:dlabel(k)}));ser.keys=ks;ser.kf=f=>Math.floor(f);V.g2='dia'}
  const keys=ser.keys||[],kf=ser.kf,idx=new Map(keys.map((k,i)=>[k,i]));
  const pm=new Map();
  for(const r of V.rs){if(isSvc(r.d))continue;const i=idx.get(kf(r.f));if(i==null)continue;let o=pm.get(r.d);if(!o)pm.set(r.d,o={p:r.d,v:keys.map(()=>0),n:0,q:0});o.v[i]+=r.q;o.n+=r.n;o.q+=r.q}
  let L=[...pm.values()].sort((x,y)=>y.n-x.n);if(max)L=L.slice(0,max);
  let cols=keys.map((k,i)=>i);if(V.g==='dia'||V.g==='sem'||V.g2==='dia')cols=cols.filter(i=>L.some(o=>o.v[i]));
  return {L,cols,labs:ser.map(x=>x.lab)};
}
function fichaCliente(c){
  const V=ventanaFicha(c),meses=c.mm,max=Math.max(...meses.map(m=>m.n),1),ventas=V.rs.filter(r=>!isSvc(r.d));
  const prods=group(ventas,r=>r.d),prodsH=group(c.rows.filter(r=>!isSvc(r.d)),r=>r.d);
  const wDocs=new Set(V.rs.filter(r=>r.n>0).map(r=>(r.doc||'')+'#'+r.f)),wTot=sum(V.rs,r=>r.n),wNc=wDocs.size;
  const dejo=prodsH.filter(p=>{const rs=c.rows.filter(r=>r.d===p.k&&r.n>0);return new Set(rs.map(r=>ym(r.f))).size>=2&&M.corte-Math.max(...rs.map(r=>r.f))>60}).slice(0,5);
  const mios=new Set(c.rows.map(r=>code(r.d))),base=new Set(prodsH.slice(0,3).map(p=>p.k)),cnt=new Map();
  clientes().forEach(o=>{if(o.k===c.k||o.rows.filter(r=>base.has(r.d)).length<2)return;new Set(o.rows.filter(r=>r.n>0&&!isSvc(r.d)&&!mios.has(code(r.d))).map(r=>r.d)).forEach(d=>cnt.set(d,(cnt.get(d)||0)+1))});
  const sug=[...cnt].sort((a,b)=>b[1]-a[1]).slice(0,5);
  const li=(a,f,v)=>a.length?'<ul>'+a.map(x=>`<li>${f(x)}</li>`).join('')+'</ul>':`<p>${v}</p>`;
  const MP=matrizProductos(c,V,12);
  const facturas=[...V.rs.reduce((m,r)=>{const k=r.f+'#'+(r.doc||''),o=m.get(k)||{f:r.f,doc:r.doc,v:r.v,n:0,p:[]};o.n+=r.n;o.p.push(`${corto(r.d,30)} (${Math.round(r.q)})`);m.set(k,o);return m},new Map()).values()].sort((a,b)=>b.f-a.f);
  const dias=['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'].map(d=>[d,facturas.filter(x=>x.n>0&&wd(x.f)===d).length]).filter(x=>x[1]),md=Math.max(...dias.map(x=>x[1]),1);
  return `<div class="card sel" id="ficha"><h3>${esc(c.t)} ${cbadge(c.est)} <button data-cli="">Cerrar ficha</button> <button data-en="ficha" data-c="${esc(c.k)}">🔗 Enlazar con otro cliente</button></h3>${contactoLinea(c)}${enlInfo(c)}
  <p>${lectura(c)}</p><p>Última compra <b>${dlabel(c.ult)}</b>. Lo atendió ${esc(c.v)}${c.area?' · '+esc(c.area):''}.</p>
  <p>Cliente desde <b>${fecha(c.primera)}</b> (primera compra en el histórico) · ${c.compras} días con compra en total · comprado por año: ${Object.entries(c.pa).sort().map(([y,v])=>`<b>${y}</b> ${short(v)}`).join(' · ')}${c.vsAnt==null?'':` · lo que va del año frente al mismo período del año anterior: ${flecha(c.vsAnt)}`}.</p>
  <div class="kpis">${kpi('Comprado en el período',short(wTot),money(wTot))}${kpi('Número de compras',wNc,'en el período')}${kpi('Ticket promedio',wNc?short(wTot/wNc):'—','por compra')}${kpi('Tendencia 3 meses',flecha(c.tend),'contra los 3 anteriores')}</div>
  <p class="lee" style="background:#eef6ff;border-radius:8px;padding:8px 10px">📌 <b>Período que muestra esta ficha:</b> ${V.txt}. Los indicadores, la tabla de productos, «lo que más compra», «qué día compra» y la lista de compras siguen lo que usted elija arriba en «Ver las compras por…».</p>
  <div class="np" style="display:flex;gap:8px;flex-wrap:wrap;margin:6px 0"><button data-fxl="1">⬇ Descargar informe completo en Excel</button><button data-fpdf="1">🖨 Descargar en PDF</button></div>
  ${tablaPeriodo(c)}
  <h3>Qué lleva cada ${V.g==='anio'?'año':V.g==='mes'&&typeof UI.fmes!=='number'?'mes':V.g==='sem'?'semana':'día'} <small>(unidades, 12 productos principales del período${V.g==='dia'||V.g==='sem'||typeof UI.fmes==='number'?'; solo columnas con compra':''})</small></h3><div class="sc"><table class="mx"><tr><th>Producto</th>${MP.cols.map(i=>`<th>${esc(MP.labs[i])}</th>`).join('')}<th>Valor del período</th></tr>${MP.L.map(o=>`<tr><td>${esc(o.p)}</td>${MP.cols.map(i=>`<td class="${o.v[i]?'on':''}">${o.v[i]?Math.round(o.v[i]):'·'}</td>`).join('')}<td>${short(o.n)}</td></tr>`).join('')||'<tr><td colspan="9">Sin compras en el período.</td></tr>'}</table></div>
  <div class="two"><div><h3>Lo que más compra</h3>${li(prods.slice(0,6),p=>esc(p.k)+' · '+short(p.n),'Sin productos.')}<h3>Qué día compra</h3>${dias.map(([d,n])=>`<div class="row"><span>${d}</span>${bar(n/md,[0,'n'])}<em>${n}</em></div>`).join('')}</div>
  <div><h3>Dejó de llevar <small>(hace más de 60 días)</small></h3>${li(dejo,p=>esc(p.k),'Nada relevante.')}<h3>Para ofrecerle <small>(llevan clientes con compras parecidas)</small></h3>${li(sug,([p])=>esc(p),'Sin sugerencias.')}</div></div>
  <h3>Sus compras <small>(${facturas.length} documentos)</small></h3><div class="sc scroll"><table><tr><th>Fecha</th><th>Documento</th><th>Valor</th><th>Lo atendió</th><th>Productos (unidades)</th></tr>${facturas.slice(0,200).map(x=>`<tr><td>${dlabel(x.f)}</td><td>${esc(x.doc)}</td><td>${money(x.n)}</td><td>${esc(x.v)}</td><td>${esc(x.p.join(', '))}</td></tr>`).join('')}</table></div></div>`;
}
function tablaClientes(){
  const q=(UI.cq||'').toLowerCase().split(/\s+/).filter(Boolean);
  const a=cartera().filter(c=>(UI.tab!=='ccontacto'||REC.includes(c.est))&&(!UI.csin||c.sinVend)&&q.every(w=>(c.t+' '+c.v+' '+(c.al||'')).toLowerCase().includes(w)));
  const orden={total:c=>c.total,prom:c=>c.prom,nc:c=>c.nc,ticket:c=>c.ticket,rec:c=>c.rec,tend:c=>c.tend??-9e9,activos:c=>c.activos,nombre:c=>c.t};
  const k=UI.cs||'total';
  if(k==='ciudad'){const cx=c=>{const x=ctc(c)||{};return [(x.ciu||'zzz'),(x.dir||'')]};return a.sort((p,q)=>{const A=cx(p),B=cx(q);return A[0].localeCompare(B[0])||A[1].localeCompare(B[1])})}
  return a.sort(k==='nombre'?(x,y)=>x.t.replace(/^\d+\s*/,'').localeCompare(y.t.replace(/^\d+\s*/,'')):(x,y)=>orden[k](y)-orden[k](x));
}
function filasClientes(){
  const a=tablaClientes(),g=gestion(),E=['Pendiente','Llamado','Visitado','Hizo pedido','No le interesa'],PP=50,pags=Math.max(Math.ceil(a.length/PP),1),p=Math.min(UI.cp||0,pags-1),ver=a.slice(p*PP,p*PP+PP);
  const th=(k,t)=>`<th><a href="#" data-cs="${k}">${t}${(UI.cs||'total')===k?' ↓':''}</a></th>`,nombre=c=>`<td><a href="#" data-cli="${esc(c.k)}">${esc(c.t)}</a></td>`;
  let h;
  if(UI.tab==='ccontacto')h=`<tr>${th('nombre','Cliente')}<th>Estado</th>${th('prom','Compra mensual prom.')}<th>Última compra</th>${th('rec','Días sin comprar')}<th>Compra cada</th><th>Lo atendió</th>${CONT?th('ciudad','Ciudad')+'<th>Teléfono</th><th>Dirección</th>':''}<th>Gestión</th><th>Motivo / nota</th></tr>${ver.map(c=>`<tr>${nombre(c)}<td>${cbadge(c.est)}</td><td>${money(c.prom)}</td><td>${fecha(c.ult)}</td><td>${c.rec}</td><td>${c.ciclo?Math.round(c.ciclo)+' días':'—'}</td><td>${esc(c.v)}${c.sinVend?' <span class="b n">sin ventas este mes</span>':''}</td>${CONT?(x=>'<td>'+(x&&x.ciu?esc(x.ciu):'—')+'</td><td>'+(x?telsHtml(x):'—')+'</td><td>'+(x&&x.dir&&x.dir!=='0'?esc(x.dir):'—')+'</td>')(ctc(c)):''}<td><select data-ge="${esc(c.k)}">${opts(E,g[c.k]?.e||'Pendiente')}</select></td><td><input data-gn="${esc(c.k)}" value="${esc(g[c.k]?.n||'')}"></td></tr>`).join('')}`;
  else{const [,val,fmt]=METRICA[UI.cv||'n'];
    h=`<tr>${th('nombre','Cliente')}<th>Estado</th>${[...Array(nmes()).keys()].map(i=>`<th>${MES[i]}${i===nmes()-1?'*':''}</th>`).join('')}${th('total','Total año')}${th('nc','Compras')}${th('activos','Meses')}${th('ticket','Ticket')}${th('tend','Tendencia')}</tr>${ver.map(c=>{const mx=Math.max(...c.mm.map(val),1);return `<tr>${nombre(c)}<td>${cbadge(c.est)}</td>${c.mm.map((x,i)=>{const v=val(x);return `<td class="hc" style="background:rgba(42,120,214,${v>0?(.1+.55*v/mx).toFixed(2):0})" data-tip="${MES[i]}|${money(x.n)}|${x.c} compras|${Math.round(x.q)} unidades">${fmt(v)}</td>`}).join('')}<td><b>${short(c.total)}</b></td><td>${c.nc}</td><td>${c.activos}</td><td>${short(c.ticket)}</td><td>${flecha(c.tend)}</td></tr>`}).join('')}`}
  return `<div class="sc"><table class="mx">${h}</table></div><div class="pag"><button data-cp="${p-1}" ${p?'':'disabled'}>‹ Anterior</button><span>Página ${p+1} de ${pags} · ${a.length.toLocaleString('es-CO')} clientes · ${short(sum(a,c=>c.total))} en el año</span><button data-cp="${p+1}" ${p<pags-1?'':'disabled'}>Siguiente ›</button></div>`;
}
function analisisCartera(a){
  const n=nmes(),xf=cartera(['cf']),xt=cartera(['ft']),filas=[...Array(n).keys()].map(i=>{
    const hoy=a.filter(c=>c.mm[i].n>0),nuevos=hoy.filter(c=>c.mm.slice(0,i).every(x=>x.n<=0)).length,vuelven=i>1?hoy.filter(c=>c.mm[i-1].n<=0&&c.mm.slice(0,i-1).some(x=>x.n>0)).length:0;
    const antes=i?a.filter(c=>c.mm[i-1].n>0):[],siguen=antes.filter(c=>c.mm[i].n>0).length,venta=sum(a,c=>c.mm[i].n),compras=sum(a,c=>c.mm[i].c);
    return {i,clientes:hoy.length,nuevos:i?nuevos:null,vuelven:i>1?vuelven:null,dejan:i?antes.length-siguen:null,ret:antes.length?siguen/antes.length:null,venta,compras,ticket:compras?venta/compras:0}});
  const max=Math.max(...filas.map(f=>f.clientes),1),totF=sum(xf,c=>c.total)||1,totT=sum(xt,c=>c.total)||1,ord=[...xt].sort((x,y)=>y.total-x.total);
  const conc=[10,50,200].map(k=>[`Los ${k} que más compran`,sum(ord.slice(0,k),c=>c.total)/totT]);
  const fr=Object.entries(FREQ).map(([k,[t,lo,hi]])=>{const x=xf.filter(c=>c.activos>=lo&&c.activos<=hi);return [t,x.length,sum(x,c=>c.total)/totF,k]});
  const v=x=>x??'—';
  return `<div class="card"><h3>Comportamiento de los clientes mes a mes</h3><div class="sc"><table class="mx"><tr><th>Mes</th><th>Clientes que compraron</th><th></th><th>Nuevos</th><th>Vuelven tras no comprar</th><th>No repitieron</th><th>Retención</th><th>Compras</th><th>Ticket promedio</th><th>Venta</th></tr>${filas.map(f=>`<tr data-mes="${f.i}"><td>${MES[f.i]}${f.i===n-1?'*':''}</td><td><b>${f.clientes}</b></td><td style="width:18%">${bar(f.clientes/max,[0,'n'])}</td><td>${v(f.nuevos)}</td><td>${v(f.vuelven)}</td><td>${v(f.dejan)}</td><td>${f.ret==null?'—':pct(f.ret)}</td><td>${f.compras}</td><td>${short(f.ticket)}</td><td>${short(f.venta)}</td></tr>`).join('')}</table></div><small>* Mes en curso, incompleto: sus cifras de retención todavía van a subir. “No repitieron” compraron el mes anterior y no en este.</small></div>
  <div class="grid2"><div class="card"><h3>Con qué frecuencia compran</h3>${fr.map(([t,c,p,k])=>`<div class="row" data-f="cf:${k}"><span>${t}</span>${bar(p,[0,'n'],null,pct(p))}<em>${c} clientes · ${pct(p)} de la venta</em></div>`).join('')}</div><div class="card"><h3>Concentración de la venta</h3>${conc.map(([t,p],i)=>`<div class="row" data-f="ft:${[10,50,200][i]}"><span>${t}</span>${bar(p,[0,'n'])}<em>${pct(p)}</em></div>`).join('')}</div></div>`;
}
let HDESC=null;
const sinHist=()=>HDESC?`<div class="card" style="text-align:center"><h3>⏳ Descargando el histórico de ventas…</h3><p>${HDESC.listos} de ${HDESC.n} archivos listos${HDESC.fallos?' · '+HDESC.fallos+' con error (se reintenta)':''}. Esta pantalla se llena sola al terminar; no necesita hacer nada.</p></div>`:'<div class="card" style="text-align:center"><h3>Cargue el histórico de ventas</h3><p>Ponga en la carpeta de Drive el archivo de enero a noviembre (nombre con “historico” o “por_asesor”).</p><button data-hist>Seleccionar histórico</button></div>';
const fuente=()=>`${HS&&HS.fallo&&HS.fallo.length?`<div class="card warn"><p><b>⚠ Faltan datos:</b> no se pudo descargar ${HS.fallo.map(esc).join(', ')}. Los informes pueden salir incompletos; se reintenta cada minuto.</p></div>`:''}${hsSinAnio()?`<div class="card warn"><p><b>⚠ El histórico no trae ventas del año en curso.</b> Los estados de clientes salen mal hasta que cargue el archivo del año actual (HISTORICO ${Math.floor(ym(M.corte)/12)}).</p></div>`:''}<p class="nota">Histórico hasta ${dlabel(hsMax())} + mes en curso hasta ${dlabel(M.corte)}. No incluye consumidor final. <button data-hist>Cambiar histórico</button></p>`;
const o=(v,t,s)=>`<option value="${v}" ${String(s??'')===String(v)?'selected':''}>${t}</option>`;
const buscador=()=>`<input type="search" id="cq" placeholder="Nombre, NIT o vendedor" value="${esc(UI.cq||'')}">`;
document.addEventListener('click',e=>{
  if(e.target.closest('input[data-rt]'))return;
  const t=e.target.closest('[data-hist],[data-cli],[data-csin],[data-csv],[data-cs],[data-cp],[data-clim]');if(!t)return;
  if(t.hasAttribute('data-hist'))$('#hfile').click();
  else if(t.hasAttribute('data-csin')){if(UI.tab==='ccontacto')UI.csin=!UI.csin;else{ir('ccontacto');UI.csin=true}UI.cp=0;render()}
  else if(t.hasAttribute('data-cs')){e.preventDefault();UI.cs=t.dataset.cs;UI.cp=0;$('#ctab').innerHTML=filasClientes()}
  else if(t.hasAttribute('data-cp')){UI.cp=+t.dataset.cp;$('#ctab').innerHTML=filasClientes()}
  else if(t.hasAttribute('data-clim')){UI.cq=UI.ce=UI.fm=UI.cf=UI.ft=UI.fp=UI.fv=UI.ar=UI.as='';UI.cmm='si';UI.csin=false;UI.cp=0;render(true)}
  else if(t.hasAttribute('data-cli')){e.preventDefault();const k=t.dataset.cli;if(UI.tab!=='cbuscar'&&UI.tab!=='ccontacto')ir('cbuscar');UI.cli=k;render(true);scrollTo(0,0)}
  else bajarClientes()
});
document.addEventListener('change',e=>{const k=e.target.dataset.cf;if(k){UI[k]=e.target.value;UI.cp=0;render(true)}});
const guardaG=(k,f,v)=>{const g=gestion();g[k]={...g[k],[f]:v};store.set('gestion',g)};
document.addEventListener('input',e=>{if(e.target.id==='cq'){UI.cq=e.target.value;UI.cp=0;$('#ctab').innerHTML=filasClientes()}else if(e.target.dataset.gn)guardaG(e.target.dataset.gn,'n',e.target.value)});
document.addEventListener('change',e=>{if(e.target.dataset.ge)guardaG(e.target.dataset.ge,'e',e.target.value)});
$('#hfile').onchange=e=>{const f=e.target.files[0];if(f)loadHist(f);e.target.value=''};

/* ========== informe gráfico ========== */
const PAL=['#2a78d6','#008300','#e87ba4','#eda100','#1baf7a','#eb6834'];
const colorArea=a=>PAL[M.puntos.findIndex(p=>p.p===a)]||'#8a8f98';
const corto=(t,n=34)=>{t=String(t).replace(/^\S+\s/,'');return t.length>n?t.slice(0,n-1)+'…':t};
function dona(items,centro='venta',hd='Área'){
  const VH={'venta':'Vendido','por vender':'Falta por vender','al mes':'Compra mensual','comisión':'Comisión','por cobrar':'Por cobrar'},vh=VH[centro]||'Valor',its=items.filter(i=>i.v>0),hm=its.some(i=>i.m);
  const tot=sum(items,i=>Math.max(i.v,0));if(!tot)return '<p>Sin ventas.</p>';
  let a=-Math.PI/2;const R=90,r=56,C=100,P=(q,rad)=>(C+rad*Math.cos(q)).toFixed(2)+' '+(C+rad*Math.sin(q)).toFixed(2);
  const arcs=items.filter(i=>i.v>0).map(i=>{const a0=a,b=a+Math.min(i.v/tot,.9999)*Math.PI*2,big=b-a0>Math.PI?1:0,d=`M${P(a0,R)}A${R} ${R} 0 ${big} 1 ${P(b,R)}L${P(b,r)}A${r} ${r} 0 ${big} 0 ${P(a0,r)}Z`,m=(a0+b)/2,mx=C+(R+r)/2*Math.cos(m),my=C+(R+r)/2*Math.sin(m);a=b;
    return `<path d="${d}" fill="${i.c}" stroke="#fff" stroke-width="2" data-tip="${esc(i.n)}|${money(i.v)}|${pct(i.v/tot)}" ${i.f?`data-f="${esc(i.f)}"`:''}/>`+(i.v/tot>=.07?`<text x="${mx.toFixed(1)}" y="${(my+4).toFixed(1)}" text-anchor="middle" style="font-size:11px;font-weight:700;fill:#fff;pointer-events:none">${Math.round(i.v/tot*100)}%</text>`:'')}).join('');
  return `<div class="dona"><svg viewBox="0 0 200 200" role="img" aria-label="Participación de la venta">${arcs}<text x="100" y="98" text-anchor="middle" style="font-size:18px;font-weight:700;fill:#17241f">${short(tot)}</text><text x="100" y="116" text-anchor="middle">${centro}</text></svg>
  <table class="dl"><tr><th>${esc(hd)}</th><th>${esc(vh)}</th><th>Participación</th>${hm?'<th>Avance vs su meta</th>':''}</tr>${its.map(i=>`<tr ${i.f?`data-f="${esc(i.f)}"`:''}><td><s style="background:${i.c}"></s>${esc(i.n)}</td><td><strong>${short(i.v)}</strong></td><td>${pct(i.v/tot)}</td>${hm?`<td>${i.m?`<div class="mini"><div style="width:${Math.min(i.v/i.m,1)*100}%;background:${i.c}"></div></div>${pct(i.v/i.m)}`:'<span class="mut">Sin meta</span>'}</td>`:''}</tr>`).join('')}</table></div>`;
}
function agrupadas(ps){
  const W=900,H=290,L=64,B=50,top=Math.max(...ps.flatMap(p=>[p.meta,p.venta,p.proy]),1)*1.18,gw=(W-L)/ps.length,bw=Math.min((gw-16)/3,34),Y=v=>H-B-Math.max(v,0)/top*(H-B-10);
  const barra=(x,v,c,t,k)=>{const y=Y(v),h=H-B-y,r=Math.min(4,h);return h>0?`<path d="M${x} ${H-B}V${y+r}q0-${r} ${r}-${r}h${bw-2*r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${c}" ${k} data-tip="${t}|${money(v)}"/><text x="${x+bw/2}" y="${y-4}" text-anchor="middle" style="font-size:10px;font-weight:700;fill:#17241f">${short(v).replace(' M','M')}</text>`:''};
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Meta, venta y proyección por área">${[0,.25,.5,.75,1].map(q=>`<line x1="${L}" x2="${W}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${ps.map((p,i)=>{const x=L+i*gw+(gw-bw*3-4)/2;return barra(x,p.meta,'#c3cbc8',esc(p.p)+' · Meta',atr(p))+barra(x+bw+2,p.venta,'#104281',esc(p.p)+' · Venta',atr(p))+barra(x+2*bw+4,p.proy,'#5598e7',esc(p.p)+' · Proyección',atr(p))+`<text x="${L+i*gw+gw/2}" y="${H-28}" text-anchor="middle" style="font-weight:700;fill:#17241f">${esc(p.p)}</text><text x="${L+i*gw+gw/2}" y="${H-13}" text-anchor="middle" style="font-size:10px">${p.meta?`Lleva ${pct(p.venta/p.meta)} · proyecta ${pct(p.proy/p.meta)}`:'Sin meta'}</text>`}).join('')}</svg>
  <div class="leg"><span style="background:#c3cbc8"></span>Meta <span style="background:#104281"></span>Venta <span style="background:#5598e7"></span>Proyección</div>`;
}
const barrasH=(g,color='#2a78d6',key='')=>{const max=Math.max(...g.map(x=>x.n),1),tt=Math.max(g.reduce((a,x)=>a+Math.max(x.n,0),0),1);return g.map(x=>`<div class="row hb" ${x.key?`data-line="${esc(x.key)}"`:''} ${key?`data-f="${key}:${esc(x.k)}"`:''} data-tip="${esc(x.k)}|${money(x.n)}|${x.docs.size} documentos"><span>${esc(corto(x.k))}</span><div class="bar det"><i class="${x.n/max<.3?'lo':''}" style="width:${Math.max(x.n/max*100,0)}%;background:${color}"><b>${short(x.n)}</b></i></div><em>${pct(x.n/tt)}</em></div>`).join('')};
function pareto(rows){
  const g=group(rows,r=>r.t).filter(c=>c.n>0),tot=sum(g,c=>c.n);if(!tot)return '<p>Sin datos.</p>';
  const W=560,H=240,L=40,B=30;let ac=0,n80=0;const pts=[[0,0]];g.forEach((c,i)=>{ac+=c.n;if(!n80&&ac>=tot*.8)n80=i+1;pts.push([(i+1)/g.length,ac/tot])});
  const X=v=>L+v*(W-L-10),Y=v=>H-B-v*(H-B-10);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Concentración de clientes">${[0,.2,.4,.6,.8,1].map(q=>`<line x1="${L}" x2="${W-10}" y1="${Y(q)}" y2="${Y(q)}" class="gr"/><text x="${L-5}" y="${Y(q)+4}" text-anchor="end">${q*100}%</text><text x="${X(q)}" y="${H-14}" text-anchor="middle">${q*100}%</text>`).join('')}
  <path d="${pts.map((p,i)=>(i?'L':'M')+X(p[0]).toFixed(1)+' '+Y(p[1]).toFixed(1)).join('')}" class="lr" fill="none"/><circle cx="${X(n80/g.length)}" cy="${Y(.8)}" r="5" class="pt"/><text x="${(L+W)/2}" y="${H-1}" text-anchor="middle">% de los clientes (de mayor a menor compra)</text></svg>
  <p><b>${n80} de ${g.length} clientes</b> (${pct(n80/g.length)}) hacen el 80% de la venta.</p>`;
}
function mensualAreas(){
  if(!HS)return '<p>Aparece cuando esté cargado el histórico.</p>';
  const ar=UI.ar,as=UI.as;UI.as='';
  const out=M.puntos.filter(p=>!ar||p.p===ar).map(p=>{UI.ar=p.p;const h=porMes();if(!h.length)return '';const d=[...Array(ym(M.corte)%12+1).keys()].map(i=>h.find(x=>x.k%12===i)||{mes:MES[i],n:0,dia:0,act:i===moDe(M.corte)});
    const W=280,H=110,top=Math.max(...d.map(x=>x.dia),1)*1.2,bw=W/d.length;
    return `<div class="mm" data-punto="${esc(p.p)}"><b><s style="background:${colorArea(p.p)}"></s>${esc(p.p)}</b><svg viewBox="0 0 ${W} ${H}">${d.map((x,i)=>{const h=Math.max(x.dia,0)/top*(H-30);return `<rect x="${i*bw+2}" y="${H-16-h}" width="${bw-4}" height="${h}" rx="3" fill="${colorArea(p.p)}" opacity="${x.act?1:.55}" data-tip="${esc(p.p)} · ${x.mes}${x.act?' (parcial)':''}|Por día hábil: ${money(x.dia)}|Venta: ${money(x.n)}"/><text x="${i*bw+bw/2}" y="${H-3}" text-anchor="middle">${x.mes[0]}</text>`}).join('')}</svg><small>Este mes ${short(d.at(-1).dia)} por día</small></div>`}).join('');
  UI.ar=ar;UI.as=as;return `<div class="mms">${out}</div>`;
}
/* ========== plan de visitas por asesor ========== */
const normN=t=>String(t||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-z0-9]+/g,' ').trim();
function planVisitas(n=8){
  const hoyF=M.corte,cl=clientes(),debt=new Map();
  if(CAR)cclientes(cdocs(['ka','kv','ke','ks','kc','kn'])).forEach(c=>{if(c.neto>0)debt.set(c.k,c)});
  const vis=(VIS&&VIS.registros||[]).map(vfila),ultV=new Map();
  vis.forEach(v=>{const t=Date.parse(String(v.fh).replace(' ','T'))||Date.parse(v.fh);if(!t)return;const nm=normN(v.cliente);cl.forEach(c=>{if(!c.linea)return;const a=normN(c.t);if(a&&(nm===a||nm.includes(a)||a.includes(nm)&&nm.length>6||nm.includes(normN(c.k)))){const d=Math.floor(t/864e5)+25569;if(d>(ultV.get(c.k)||0))ultV.set(c.k,d)}})});
  return model().lineas.filter(l=>l.meta&&!/vacante/i.test(l.n)).map(l=>{
    const mios=cl.filter(c=>c.linea===l.key&&!/consumidor final|^222222/i.test(c.k)),mx=Math.max(...mios.map(c=>c.prom),1);
    const lista=mios.map(c=>{const d=debt.get(c.k),uv=ultV.get(c.k),dv=uv?hoyF-uv:null,motivos=[];let sc=Math.min(c.prom/mx,1)*40;
      if(c.est==='En riesgo'){sc+=30;motivos.push('🟠 En riesgo: '+c.rec+' días sin comprar'+(c.ciclo?' (compra cada '+Math.round(c.ciclo)+')':''))}
      else if(c.est==='Perdido'){sc+=25;motivos.push('🔴 Perdido: '+c.rec+' días sin comprar')}
      else if(c.est==='Comprando menos'){sc+=20;motivos.push('📉 Está comprando menos')}
      else if(c.ciclo&&c.rec>c.ciclo*1.2){sc+=15;motivos.push('⏰ Ya le toca pedir (cada '+Math.round(c.ciclo)+' días, van '+c.rec+')')}
      if(d){const venc=d.dias>0;sc+=venc?(d.dias>90?30:20):8;motivos.push('🧾 Debe '+short(d.neto)+(venc?' · vencido hace '+d.dias+' días':' · por vencer')+(c.rec<=60?' (sigue comprando: cobrar en la visita)':''))}
      if(dv===null)sc+=8;else if(dv>30)sc+=5;
      if(dv!==null&&dv<=7)sc=-1;
      return {c,d,dv,sc,motivos}}).filter(x=>x.sc>=35&&x.motivos.length).sort((a,b)=>b.sc-a.sc).slice(0,n);
    return {l,lista,total:mios.length}}).sort((a,b)=>a.l.p.localeCompare(b.l.p)||a.l.n.localeCompare(b.l.n));
}
function textoPlan(pl){
  const dia=M.rest?Math.max(pl.l.meta-pl.l.venta,0)/M.rest:0;
  return `*Plan de visitas · ${pl.l.n}* (${dlabel(M.corte)})\nLleva ${pct(pl.l.av)} de su meta. Para cerrar al 100% necesita vender ${money(dia)} por día.\n\n`+pl.lista.map((x,i)=>`${i+1}. ${x.c.t.replace(/^\d+\s*/,'')}\n   ${x.motivos.join(' · ').replace(/[🟠🔴📉⏰🧾]/gu,'').replace(/\s+/g,' ').trim()}`).join('\n')+'\n\n¡A vender! 💪';
}
/* ===== plan de visitas v65: externos = rutero mensual por lotes diarios; los demás = plan de contactabilidad (llamadas y WhatsApp); coordinación = rutas propias ===== */
const RUTA_EXT=['CARLOS RAFAEL CASALLAS AMADO','SANDRA MILENA GOMEZ MONTOYA'];
const FESTIVOS_RUTA=['2026-12-08','2026-12-25','2027-01-01','2027-01-11','2027-03-22','2027-03-25','2027-03-26','2027-05-01','2027-05-17','2027-06-07','2027-06-14','2027-07-05','2027-07-20','2027-08-07','2027-08-16'];
const tokN=x=>snm(x).split(' ').filter(w=>w.length>2);
const mismoAsesor=(a,b)=>{const A=tokN(a),B=tokN(b);if(!A.length||!B.length)return false;const [p,q]=A.length<=B.length?[A,B]:[B,A];return p.length>=2&&p.every(w=>q.includes(w))};
const esExtRuta=n=>RUTA_EXT.some(e=>mismoAsesor(e,n));
function diasRuta(off){
  const h=hoyBog();let y=+h.slice(0,4),m=+h.slice(5,7)-1+off;y+=Math.floor(m/12);m=((m%12)+12)%12;const out=[];
  for(let d=1;d<=31;d++){const dt=new Date(Date.UTC(y,m,d));if(dt.getUTCMonth()!==m)break;const w=dt.getUTCDay(),f=dt.toISOString().slice(0,10);
    if(w===0||FESTIVOS_RUTA.includes(f)||(off===0&&f<h))continue;out.push({f,w,peso:w===6?.5:1})}
  return out;
}
const diaTxt=f=>new Date(f+'T12:00:00Z').toLocaleDateString('es-CO',{weekday:'short',day:'numeric',month:'short',timeZone:'UTC'}).replace('.','');
const zonaCmp=(a,b)=>{const x=ctc(a)||{},y=ctc(b)||{};return snm(x.ciu).localeCompare(snm(y.ciu))||snm(x.dir).localeCompare(snm(y.dir))};
const estTxt=c=>c.est+(c.rec!=null?' · '+c.rec+' d sin comprar':'');
function bloqueRuta(id,titulo,sub,cls,dias,color){
  if(!CONT)return `<div class="card"><h3>${esc(titulo)}</h3><p>Cargando los datos de contacto (direcciones) para armar el rutero…</p></div>`;
  const con=cls.filter(c=>paradaMapa(c)).sort(zonaCmp),sin=cls.filter(c=>!paradaMapa(c));
  if(!dias.length)return `<div class="card"><h3>${esc(titulo)}</h3><p>No quedan días hábiles en este mes.</p></div>`;
  const W=sum(dias,d=>d.peso);let cum=0,i0=0;
  const lotes=dias.map(d=>{cum+=d.peso;const h=Math.round(con.length*cum/W);const l=con.slice(i0,h);i0=h;return {...d,lista:l}});
  const idx=(window.PLN=window.PLN||[]).length;window.PLN.push(null);
  const pinta=()=>{UI.rd=UI.rd||{};const hoy=hoyBog(),sel=lotes.find(l=>l.f===UI.rd[id])||lotes.find(l=>l.f>=hoy)||lotes[0];
  window.PLN[idx]={l:{n:titulo+' '+sel.f},lista:sel.lista.map(c=>({c,motivos:[estTxt(c)],dv:null})),lotes,sin,titulo};
  const ciu=[...new Set(sel.lista.map(c=>(ctc(c)||{}).ciu).filter(Boolean))].join(', ');
  return `<div class="card area" style="--c:${color||'#0a5d44'}"><h3>${esc(titulo)} <span>${cls.length} clientes · ${con.length} con dirección</span></h3><p class="lee">${sub}</p>
  <p class="lee"><b>Calendario del mes</b> (lunes a viernes completos, sábado medio día). Toque un día:</p>
  <div style="display:flex;flex-wrap:wrap;gap:6px;margin:6px 0 10px">${lotes.map(l=>`<button data-rdia="${esc(id+'|'+l.f)}" style="padding:6px 9px;border-radius:10px;border:1px solid #0a5d44;background:${l.f===sel.f?'#0a5d44':'#fff'};color:${l.f===sel.f?'#fff':'#0a5d44'};font-size:12px;line-height:1.2">${esc(diaTxt(l.f))}<br><b>${l.lista.length}</b>${l.w===6?' · ½':''}</button>`).join('')}</div>
  <h4 style="margin:6px 0">${esc(diaTxt(sel.f))} · ${sel.lista.length} visitas${ciu?' · '+esc(ciu):''}</h4>
  ${sel.lista.length?`<div class="sc"><table><tr><th>Ruta</th><th>#</th><th>Cliente</th><th>Ciudad</th><th>Teléfono</th><th>Dirección</th><th>Estado</th></tr>${sel.lista.map((c,i)=>{const x=ctc(c)||{};return `<tr><td><input type="checkbox" data-rt="${idx}" value="${i}" checked></td><td>${i+1}</td><td><a href="#" data-cli="${esc(c.k)}">${esc(c.t.replace(/^\d+\s*/,''))}</a></td><td>${esc(x.ciu||'—')}</td><td>${telsHtml(x)}</td><td>${esc(x.dir&&x.dir!=='0'?x.dir:'—')}</td><td>${cbadge(c.est)}</td></tr>`}).join('')}</table></div>`:'<p>Sin visitas este día.</p>'}
  <p><button data-ruta="${idx}">🗺 Ver ruta del día en el mapa</button> <button data-rxl="${idx}">⬇ Excel del día</button> <button data-rmes="${idx}">⬇ Excel de todo el mes</button></p><div id="rta${idx}"></div>
  ${sin.length?`<details class="cmp"><summary>📞 ${sin.length} clientes sin dirección en contactos (gestionar por llamada o WhatsApp)</summary><p class="lee">${sin.slice(0,60).map(c=>esc(c.t.replace(/^\d+\s*/,''))+' '+telsHtml(ctc(c))).join('<br>')}${sin.length>60?'<br>… y '+(sin.length-60)+' más (están en el Excel del mes)':''}</p></details>`:''}</div>`};
  (window.RBF=window.RBF||{})[id]=pinta;return `<div id="rb-${id}">${pinta()}</div>`;
}
/* ===== v81 · rutero de externos por zona, con prioridad, capacidad diaria y más detalle ===== */
const RUTA_INICIO='2027-01-12';
const ORIENTE=['retiro','la ceja','la union','el carmen de viboral','rionegro','guarne','marinilla','el santuario','san vicente','el penol','guatape','granada','san rafael','cocorna','san carlos','san luis','sonson','abejorral','narino','argelia','alejandria','concepcion'];
const RUTA_ZONAS={'CARLOS RAFAEL CASALLAS AMADO':{n:'Ruta Envigado',ciu:['envigado']},'SANDRA MILENA GOMEZ MONTOYA':{n:'Ruta Oriente · El Retiro y alrededores',ciu:ORIENTE}};
const zonaDe=e=>RUTA_ZONAS[RUTA_EXT.find(x=>mismoAsesor(x,e))]||{n:'Ruta',ciu:[]};
const ciuN=c=>snm((ctc(c)||{}).ciu||'');
const VIAS={cl:1,cll:1,clle:1,calle:1,cr:2,crr:2,crra:2,kr:2,krr:2,cra:2,carrera:2,dg:3,diag:3,tv:4,transv:4,av:5,avenida:5,cir:6,aut:7,vda:8,vereda:8,km:9};
function claveDir(c){const x=ctc(c)||{},d=snm(x.dir&&x.dir!=='0'?x.dir:''),m=d.match(/^([a-z]+)\.?\s*(\d+)/),zi=ORIENTE.indexOf(snm(x.ciu));return [zi<0?99:zi,snm(x.ciu),m?(VIAS[m[1]]||0):99,m?+m[2]:9999,d]}
const cmpClave=(a,b)=>{const A=claveDir(a),B=claveDir(b);for(let i=0;i<A.length;i++){if(A[i]<B[i])return -1;if(A[i]>B[i])return 1}return 0};
function ctxVis(){
  const debt=new Map(),cl=clientes(),ultV=new Map();
  if(CAR)cclientes(cdocs(['ka','kv','ke','ks','kc','kn'])).forEach(c=>{if(c.neto>0)debt.set(c.k,c)});
  (VIS&&VIS.registros||[]).map(vfila).forEach(v=>{const t=Date.parse(String(v.fh).replace(' ','T'))||Date.parse(v.fh);if(!t)return;const nm=normN(v.cliente);cl.forEach(c=>{if(!c.linea)return;const a=normN(c.t);if(a&&(nm===a||nm.includes(a)||a.includes(nm)&&nm.length>6||nm.includes(normN(c.k)))){const d=Math.floor(t/864e5)+25569;if(d>(ultV.get(c.k)||0))ultV.set(c.k,d)}})});
  return {debt,ultV};
}
function puntuaRuta(c,X,mx){
  const d=X.debt.get(c.k),uv=X.ultV.get(c.k),dv=uv?M.corte-uv:null,mo=[];let sc=Math.log10(1+Math.max(c.prom,0))/Math.log10(1+mx)*40;
  if(c.est==='En riesgo'){sc+=30;mo.push('🟠 En riesgo: '+c.rec+' días sin comprar'+(c.ciclo?' (compra cada '+Math.round(c.ciclo)+')':''))}
  else if(c.est==='Perdido'){sc+=15;mo.push('🔴 Perdido: '+c.rec+' días sin comprar')}
  else if(c.est==='Comprando menos'){sc+=20;mo.push('📉 Está comprando menos')}
  else if(c.ciclo&&c.rec>c.ciclo*1.2){sc+=15;mo.push('⏰ Ya le toca pedir (cada '+Math.round(c.ciclo)+' días, van '+c.rec+')')}
  else if(c.est==='Inactivo')sc-=20;
  if(d){const venc=d.dias>0;sc+=venc?(d.dias>90?30:20):8;mo.push('🧾 Debe '+short(d.neto)+(venc?' · vencido hace '+d.dias+' días':' · por vencer'))}
  if(dv===null)sc+=8;else if(dv>30)sc+=5;
  if(dv!==null&&dv<=7)sc=-1;
  if(!mo.length)mo.push(c.est==='Activo'||c.est==='Nuevo'||c.est==='Reactivado'?'🤝 Visita de relación: cliente '+c.est.toLowerCase()+', compra '+short(c.prom)+' al mes':'📍 Visita de seguimiento');
  return {sc,motivos:mo,d,dv};
}
function bloqueExt(e,cl,dueno,dias,color,X){
  const z=zonaDe(e),zc=z.ciu.map(snm),cap=UI.rc||12,id='e'+snm(e).replace(/ /g,'');
  if(!CONT)return `<div class="card"><h3>${esc(z.n)} · ${esc(e)}</h3><p>Cargando los datos de contacto (direcciones) para armar la ruta…</p></div>`;
  const enZona=cl.filter(c=>zc.includes(ciuN(c))),fuera=cl.filter(c=>dueno.get(c.k)===e&&!zc.includes(ciuN(c))&&paradaMapa(c));
  const mx=Math.max(...enZona.concat(fuera).map(c=>c.prom),1),info=new Map();
  enZona.concat(fuera).forEach(c=>info.set(c.k,{...puntuaRuta(c,X,mx),fz:zc.includes(ciuN(c))}));
  const conDir=enZona.filter(paradaMapa),sinDir=enZona.filter(c=>!paradaMapa(c));
  const cd=dias.map(d=>({...d,cap:Math.max(1,Math.round(cap*d.peso))})),capT=sum(cd,d=>d.cap);
  const porPri=a=>a.slice().sort((x,y)=>info.get(y.k).sc-info.get(x.k).sc||y.prom-x.prom);
  let elegidos=porPri(conDir).slice(0,capT);
  if(elegidos.length<capT)elegidos=elegidos.concat(porPri(fuera).slice(0,capT-elegidos.length));
  const ordenados=elegidos.slice().sort((a,b)=>(info.get(a.k).fz?0:1)-(info.get(b.k).fz?0:1)||cmpClave(a,b));
  let i0=0;const lotes=cd.map(d=>{const l=ordenados.slice(i0,i0+d.cap);i0+=d.cap;return {...d,lista:l}});
  const enRuta=new Set(elegidos.map(c=>c.k)),banco=porPri(conDir.filter(c=>!enRuta.has(c.k)));
  const idx=(window.PLN=window.PLN||[]).length;window.PLN.push(null);
  const pinta=()=>{UI.rd=UI.rd||{};const hoy=hoyBog(),sel=lotes.find(l=>l.f===UI.rd[id])||lotes.find(l=>l.f>=hoy&&l.lista.length)||lotes.find(l=>l.lista.length)||lotes[0];
    window.PLN[idx]={l:{n:z.n+' '+sel.f},lista:sel.lista.map(c=>({c,motivos:info.get(c.k).motivos,dv:info.get(c.k).dv})),lotes,sin:sinDir,titulo:z.n+' · '+e,info};
    const ciu={};sel.lista.forEach(c=>{const k=(ctc(c)||{}).ciu||'—';ciu[k]=(ciu[k]||0)+1});const ciuT=Object.entries(ciu).sort((a,b)=>b[1]-a[1]).map(([k,v])=>esc(k)+' ('+v+')').join(' · ');
    const pot=sum(sel.lista,c=>c.prom||0),deu=sum(sel.lista,c=>(info.get(c.k).d||{}).neto||0),est={};sel.lista.forEach(c=>est[c.est]=(est[c.est]||0)+1);
    const dia=l=>{const act=l.f===sel.f;return `<button data-rdia="${esc(id+'|'+l.f)}" style="padding:6px 9px;border-radius:10px;border:1px solid ${l.lista.length?'#0a5d44':'#c9ced6'};background:${act?'#0a5d44':'#fff'};color:${act?'#fff':l.lista.length?'#0a5d44':'#98a0ab'};font-size:12px;line-height:1.2">${esc(diaTxt(l.f))}<br><b>${l.lista.length}</b>${l.w===6?' · ½':''}</button>`};
    return `<div class="card area" style="--c:${color}"><h3>${esc(z.n)} <span>${esc(e)}</span></h3>
    <div class="hero" style="margin:6px 0">${kpi('Clientes en la zona',nf(enZona.length),nf(conDir.length)+' con dirección')}${kpi('En la ruta',nf(elegidos.length),(elegidos.filter(c=>!info.get(c.k).fz).length?nf(elegidos.filter(c=>info.get(c.k).fz).length)+' de la zona + '+nf(elegidos.filter(c=>!info.get(c.k).fz).length)+' de su cartera fuera de la zona · ':'por prioridad · ')+cap+' visitas por día')}${kpi('Fuera de la ruta',nf(banco.length),'para llamada o WhatsApp')}${kpi('Días de ruta',dias.length,'desde el '+diaTxt(dias[0].f))}</div>
    <p class="lee">Se visitan primero los clientes que más necesitan la visita (en riesgo, que compran menos, con cartera vencida, sin visita reciente) y los que más compran. Cada día agrupa la misma zona, ordenado por ciudad y por vía. Sábado cuenta medio día.</p>
    <p class="lee"><b>Calendario</b> (gris = sin visitas). Toque un día:</p>
    <div style="display:flex;flex-wrap:wrap;gap:6px;margin:6px 0 10px">${lotes.map(dia).join('')}</div>
    <h4 style="margin:6px 0">${esc(diaTxt(sel.f))} · ${sel.lista.length} visitas</h4>
    ${sel.lista.length?`<p class="lee">📍 ${ciuT}<br>💰 Compran al mes ${money(pot)} · 🧾 Cartera de estos clientes ${money(deu)} · ${Object.entries(est).map(([k,v])=>v+' '+esc(k.toLowerCase())).join(' · ')}</p>
    <div class="sc"><table><tr><th>Ruta</th><th>#</th><th>Cliente</th><th>Ciudad y dirección</th><th>Contacto</th><th>Estado y última compra</th><th>Compra al mes</th><th>Cartera</th><th>Por qué visitarlo</th><th>Resultado</th></tr>${sel.lista.map((c,i)=>{const x=ctc(c)||{},f=info.get(c.k);return `<tr><td><input type="checkbox" data-rt="${idx}" value="${i}" checked></td><td>${i+1}</td><td><a href="#" data-cli="${esc(c.k)}">${esc(c.t.replace(/^\d+\s*/,''))}</a>${x.c1?'<br><small>'+esc(x.c1)+'</small>':''}</td><td>${esc(x.ciu||'—')}<br><small>${esc(x.dir&&x.dir!=='0'?x.dir:'—')}</small></td><td>${telsHtml(x)}</td><td>${cbadge(c.est)}<br><small>${c.ult?'Última compra '+fecha(c.ult)+' ('+c.rec+' d)':''}</small></td><td>${short(c.prom)}<br><small>año ${short(c.total)}</small></td><td>${f.d?`<b>${short(f.d.neto)}</b>${f.d.dias>0?'<br><small>vencido '+f.d.dias+' d</small>':''}`:'—'}</td><td>${f.motivos.map(m=>'<div>'+esc(m)+'</div>').join('')}</td><td style="min-width:90px">&nbsp;</td></tr>`}).join('')}</table></div>`:'<p>Sin visitas este día (no hay más clientes para esta capacidad).</p>'}
    <p><button data-ruta="${idx}">🗺 Ver ruta del día en el mapa</button> <button data-rxl="${idx}">⬇ Excel del día</button> <button data-rmes="${idx}">⬇ Excel de todo el rutero</button></p><div id="rta${idx}"></div>
    ${banco.length?`<details class="cmp"><summary>📞 ${banco.length} clientes de la zona que no entran en la ruta (llamada o WhatsApp)</summary><div class="sc"><table><tr><th>Cliente</th><th>Ciudad</th><th>Contacto</th><th>Estado</th><th>Compra al mes</th></tr>${banco.slice(0,60).map(c=>{const x=ctc(c)||{};return `<tr><td><a href="#" data-cli="${esc(c.k)}">${esc(c.t.replace(/^\d+\s*/,''))}</a></td><td>${esc(x.ciu||'—')}</td><td>${telsHtml(x)}</td><td>${cbadge(c.est)}</td><td>${short(c.prom)}</td></tr>`}).join('')}</table></div>${banco.length>60?'<p class="lee">… y '+(banco.length-60)+' más (están en el Excel de todo el rutero).</p>':''}</details>`:''}
    ${sinDir.length?`<details class="cmp"><summary>⚠️ ${sinDir.length} clientes de la zona sin dirección en contactos</summary><p class="lee">${sinDir.slice(0,60).map(c=>esc(c.t.replace(/^\d+\s*/,''))+' '+telsHtml(ctc(c))).join('<br>')}</p></details>`:''}</div>`};
  (window.RBF=window.RBF||{})[id]=pinta;return `<div id="rb-${id}">${pinta()}</div>`;
}
function vPlan(){
  if(!HS)return sinHist();
  if(!VIS&&!visErr&&typeof clave!=='undefined'&&clave)cargarVisitas();
  const n=UI.pn||8,hoy=hoyBog();if(UI.rm==null)UI.rm=+hoy.slice(8,10)>=22?1:0;
  const dias=diasRuta(UI.rm),cl=clientes().filter(c=>!/consumidor final|^222222/i.test(c.t+' '+c.k));
  window.PLN=[];window.RBF={};
  const todos=planVisitas(n).filter(p=>(!UI.ar||p.l.p===UI.ar)&&(!UI.as||p.l.key===UI.as)),pls=todos.filter(p=>!esExtRuta(p.l.n));
  /* clientes de cada externo: asesor asignado en contactos o quien lo atendió; así ninguno queda sin dueño */
  const dueno=new Map();cl.forEach(c=>{const x=ctc(c);const e=RUTA_EXT.find(n=>x&&x.c2&&mismoAsesor(x.c2,n))||RUTA_EXT.find(n=>mismoAsesor(c.v,n));if(e)dueno.set(c.k,e)});
  const ext=(UI.as||UI.ar?RUTA_EXT.filter(e=>todos.some(p=>mismoAsesor(p.l.n,e))):RUTA_EXT);
  const sel=`<p>Mes del rutero: <select id="rmes"><option value="0" ${UI.rm===0?'selected':''}>Este mes (días que faltan)</option><option value="1" ${UI.rm===1?'selected':''}>Mes siguiente</option></select> · ${dias.length} días de ruta · Visitas por día de cada externo: <select id="rcap">${[8,10,12,15,20,25].map(v=>`<option value="${v}" ${v===(UI.rc||12)?'selected':''}>${v}</option>`).join('')}</select></p>`;
  const diasExt=dias.filter(d=>d.f>=RUTA_INICIO),X=ctxVis();
  const bExt=diasExt.length?ext.map(e=>bloqueExt(e,cl,dueno,diasExt,'#0a5d44',X)).join(''):`<div class="card"><h3>Rutero de asesores externos</h3><p>La ruta de los asesores externos inicia el <b>${esc(diaTxt(RUTA_INICIO))} de 2027</b>. Cambie a «Mes siguiente» para ver los días y las visitas de cada uno (Carlos en Envigado, Milena en Oriente).</p></div>`;
  let bCoord='';
  if(esGestor()&&!UI.as&&!UI.ar){
    const ord=cl.filter(c=>c.total>0).sort((a,b)=>b.total-a.total),gr=ord.slice(0,40),seg=ord.slice(40).filter(c=>c.est!=='Perdido').slice(0,120);
    bCoord=bloqueRuta('cg','Ruta de coordinación · clientes grandes e importantes','Los 40 clientes que más han comprado en el año: visita personal de la coordinación para cuidarlos.',gr,dias,'#7a3e9d')+bloqueRuta('cs','Ruta de coordinación · seguimiento y fidelización','Los siguientes 120 clientes por compra del año que siguen activos: seguimiento y fidelización para mantenerlos comprando.',seg,dias,'#1f6fb2');
  }
  const wa=(c,a)=>{const x=ctc(c);const cel=x&&x.tels.find(esMovil);return cel?`<a class="btn" target="_blank" rel="noopener" href="https://wa.me/57${cel}?text=${encodeURIComponent('Hola, buen día. Le escribe '+String(a).split(' ')[0].toLowerCase().replace(/^./,m=>m.toUpperCase())+' de Distribuciones Johnson. Quería saludarle y saber cómo le podemos colaborar con sus próximos pedidos.')}" onclick="event.stopPropagation()">💬 WhatsApp</a>`:(x&&x.tels.length?`<a class="btn" href="tel:${x.tels[0]}" onclick="event.stopPropagation()">📞 Llamar</a>`:'<small>sin teléfono</small>')};
  const bCont=pls.map(p=>`<div class="card area" style="--c:${colorArea(p.l.p)}"><h3>${esc(p.l.n)} <span>${esc(p.l.p)} · lleva ${pct(p.l.av)}</span></h3>${p.lista.length?`<div class="sc"><table><tr><th>#</th><th>Cliente</th><th>Teléfono</th><th>Por qué contactarlo</th><th>Compra al mes</th><th>Contactar</th></tr>${p.lista.map((x,i)=>`<tr data-cli="${esc(x.c.k)}"><td>${i+1}</td><td><a href="#" data-cli="${esc(x.c.k)}">${esc(x.c.t.replace(/^\d+\s*/,''))}</a></td><td>${CONT?telsHtml(ctc(x.c)):(x.d&&x.d.tel?esc(x.d.tel):'—')}</td><td>${x.motivos.map(m=>`<div>${esc(m)}</div>`).join('')}</td><td>${short(x.c.prom)}</td><td>${CONT?wa(x.c,p.l.n):''}</td></tr>`).join('')}</table></div><p><a class="btn" target="_blank" rel="noopener" href="https://wa.me/?text=${encodeURIComponent(textoPlan(p))}">💬 Enviar este plan por WhatsApp</a></p>`:'<p>No hay clientes que requieran contacto prioritario.</p>'}</div>`).join('');
  return `<div class="hero">${kpi('Asesores externos',ext.length,'con rutero mensual')}${kpi('Clientes en rutero',sum(ext,e=>cl.filter(c=>dueno.get(c.k)===e).length),'repartidos en '+dias.length+' días')}${kpi('Plan de contactabilidad',pls.filter(p=>p.lista.length).length,'asesores · llamadas y WhatsApp')}</div>
  <div class="card"><h3>Plan de visitas</h3><p>Los <b>asesores externos</b> tienen un <b>rutero del mes</b> con todos sus clientes asignados, dividido en lotes diarios por zona (para no perder ningún cliente). Los <b>demás asesores</b> tienen un <b>plan de contactabilidad</b>: llamadas y contacto por WhatsApp. La coordinación tiene sus rutas de clientes grandes y de seguimiento y fidelización.</p>${sel}
  <p>Clientes por asesor en contactabilidad: <select id="pn">${[5,8,12,20].map(v=>`<option value="${v}" ${v===n?'selected':''}>${v}</option>`).join('')}</select> <button id="pcsv">⬇ Exportar plan de contactabilidad</button>${VIS?'':' <small>(Cargando las visitas registradas…)</small>'}</p></div>
  ${bCoord}${bExt}
  ${bCont?`<h3 style="margin:14px 4px 4px">📞 Plan de contactabilidad (llamadas y WhatsApp)</h3>${bCont}`:''}`;
}
function vCalidad(){
  const C=[],add=(est,t,v,q)=>C.push({est,t,v,q});
  const A=M.rows,hoyF=hoy(),atraso=M.days.filter(d=>d.w>0&&d.f>M.max&&d.f<=hoyF).length;
  const all=(()=>{const d0=UI.day,sn=UI.sinSub;UI.day=null;UI.sinSub=false;setDay();const t=model().t;UI.day=d0;UI.sinSub=sn;setDay();return t})();
  const dif=(a,b)=>Math.abs(a-b)<2;
  add(dif(all.venta,M.xl.venta)&&dif(all.meta,M.xl.meta)&&dif(all.proy,M.xl.proy)&&(dif(all.comx,M.xl.com)||M.puntos.some(p=>esEquipo(p.p)))?'ok':'mal','Cuadre contra la hoja Panel',dif(all.venta,M.xl.venta)?'Venta, meta, proyección y comisión coinciden':'No coincide: venta app '+money(all.venta)+' vs Panel '+money(M.xl.venta),'Si no cuadra: abra el Excel, deje que recalcule y guarde.');
  add(atraso?'avisa':'ok','Ventas al día',atraso?'Faltan '+atraso+' día(s) hábil(es) por cargar (última venta: '+dlabel(M.max)+')':'Última venta cargada: '+dlabel(M.max),'Actualice la hoja ejecucion con las ventas más recientes.');
  const dset=new Set(A.map(r=>r.f)),sinV=M.days.filter(d=>d.w>0&&d.f<=M.max&&!dset.has(d.f));
  add(sinV.length?'avisa':'ok','Días hábiles sin ventas',sinV.length?sinV.map(d=>dlabel(d.f)).join(', '):'Ninguno','Verifique si falta cargar información de esos días.');
  const neg=A.filter(r=>r.n<0);add(neg.length>A.length*.03?'avisa':'ok','Devoluciones y notas',neg.length+' líneas · '+money(sum(neg,r=>r.n)),'Revise que sean devoluciones reales.');
  add(A.some(r=>!r.v||!r.t)?'mal':'ok','Ventas sin vendedor o sin cliente',String(A.filter(r=>!r.v||!r.t).length),'Complete esos datos en la hoja ejecucion.');
  const keys=new Set(M.lineas.map(l=>l.key)),huer=A.filter(r=>!keys.has(r.k));
  add(huer.length?'avisa':'ok','Ventas de vendedores sin meta (aparecen en «Otros»)',huer.length?huer.length+' líneas · '+money(sum(huer,r=>r.n)):'Ninguna','Si deberían tener meta, agréguelos al Panel y a la hoja de metas.');
  const sm=M.lineas.filter(l=>!l.meta&&!/vacante/i.test(l.n));add(sm.length?'avisa':'ok','Asesores sin meta',sm.length?sm.map(l=>l.n+' ('+l.p+')').join(', '):'Todos tienen meta','Sin meta no entran en el semáforo ni en comisiones.');
  add(dif(sum(M.lineas,l=>l.meta||0),sum(M.puntos,p=>p.meta||0))?'ok':'avisa','Metas de asesores = metas de áreas',dif(sum(M.lineas,l=>l.meta||0),sum(M.puntos,p=>p.meta||0))?money(sum(M.puntos,p=>p.meta||0)):'Asesores '+money(sum(M.lineas,l=>l.meta||0))+' vs áreas '+money(sum(M.puntos,p=>p.meta||0)),'Revise la hoja de metas.');
  const esc0=Object.entries(M.escala||{}).filter(([k])=>!SUB.test(k));add(esc0.length&&esc0.every(([,v])=>v.length)?'ok':'mal','Escala de comisiones',esc0.length?esc0.map(([k,v])=>k+': '+v.map(x=>Math.round(x[0]*100)+'%').join('/')).join(' · '):'No se leyó','Debe tener números en cada nivel (sin #REF!).');
  if(HS){const ult=hsMax();add(ym(ult)<ym(M.corte)-1?'avisa':'ok','Histórico de ventas',HS.rows.length.toLocaleString('es-CO')+' líneas · hasta '+dlabel(ult),'Debe incluir hasta el mes anterior.')}
  if(CAR){const D=cdocs(['ka','kv','ke','ks','kc','kn']),hk=new Set(clientes().map(c=>c.k)),ck=[...new Set(D.map(d=>d.k))],sh=ck.filter(k=>!hk.has(k)),cl=cclientes(D),mix=cl.filter(c=>c.deuda>0&&c.favor<0);
    add(D.some(d=>!d.vence)?'mal':'ok','Cartera: facturas sin vencimiento',String(D.filter(d=>!d.vence).length),'Complete la fecha de vencimiento.');
    add(D.some(d=>d.a==='Sin área')?'avisa':'ok','Cartera: vendedores sin área',String(new Set(D.filter(d=>d.a==='Sin área').map(d=>d.v)).size),'Agregue el vendedor al Panel.');
    add(sh.length?'avisa':'ok','Cartera: clientes sin historial de ventas',sh.length+' de '+ck.length+' · deben '+money(sum(D.filter(d=>sh.includes(d.k)&&d.n>0),d=>d.n)),'Posible NIT o nombre distinto; no se les puede mostrar comportamiento.');
    const fav=-sum(D.filter(d=>d.n<0),d=>d.n),deu=sum(D.filter(d=>d.n>0),d=>d.n);add(fav>deu*.3?'avisa':'ok','Cartera: saldos a favor sin cruzar',money(fav)+' contra '+money(deu)+' facturas pendientes · '+mix.length+' clientes deben y tienen saldo a favor','Cruce pagos y notas para que la cartera neta sea confiable.')}
  else add('avisa','Cartera','Archivo de cartera no cargado','Debe estar en la carpeta de Drive y llamarse cartera.');
  if(VIS&&VIS.registros){const pr=VIS.registros.filter(r=>/prueba/i.test(JSON.stringify(r))).length;add(pr?'avisa':'ok','Visitas de prueba',pr?pr+' registro(s) con la palabra prueba':'Ninguna','Bórrelas del archivo registro de visitas.')}
  const n={ok:C.filter(c=>c.est==='ok').length,avisa:C.filter(c=>c.est==='avisa').length,mal:C.filter(c=>c.est==='mal').length},ic={ok:'✅',avisa:'⚠️',mal:'⛔'};
  return `<div class="hero">${kpi('Verificaciones',C.length,'automáticas con los datos cargados')}${kpi('Correctas',n.ok,'','g')}${kpi('Por revisar',n.avisa,'No frenan la app','y')}${kpi('Con error',n.mal,'Corregir antes de decidir','r')}</div>
  <div class="card"><h3>Panel de calidad de datos <small>(se recalcula cada vez que se actualizan los archivos)</small></h3><div class="sc"><table><tr><th></th><th>Verificación</th><th>Resultado</th><th>Qué hacer</th></tr>${[...C].sort((a,b)=>({mal:0,avisa:1,ok:2}[a.est]-{mal:0,avisa:1,ok:2}[b.est])).map(c=>`<tr><td>${ic[c.est]}</td><td><b>${esc(c.t)}</b></td><td>${esc(c.v)}</td><td>${c.est==='ok'?'—':esc(c.q)}</td></tr>`).join('')}</table></div></div>`;
}
function vInforme(){
  const s=scope(),m=s.m,ps=bloques(m),rows=s.rows;
  const porArea=!UI.ar&&!UI.as?ps.map(p=>({n:p.p,v:p.venta,m:p.meta,c:colorArea(p.p),f:'ar:'+p.p})):group(rows,r=>r.v).slice(0,6).map((x,i)=>({n:corto(x.k,28)||x.k,v:x.n,c:PAL[i],f:'mv:'+x.k}));
  return `<div class="filters np"><button data-print>Imprimir o guardar PDF</button></div>
  <h3>Informe gráfico · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3>
  <div class="gauges">${ps.filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gauge(p)}</div>`).join('')}</div>
  <div class="card"><h3>Meta, venta y proyección ${porQue()}</h3>${agrupadas(ps)}</div>
  <div class="grid2"><div class="card"><h3>${!UI.ar&&!UI.as?'Participación por área':'Participación por vendedor (6 primeros)'}</h3>${dona(porArea,'venta',!UI.ar&&!UI.as?'Área':'Vendedor')}</div><div class="card"><h3>Concentración de clientes</h3>${pareto(rows)}</div></div>
  <div class="grid2"><div class="card"><h3>10 productos que más venden</h3>${barrasH(group(rows.filter(r=>!isSvc(r.d)),r=>r.d).slice(0,10))}</div><div class="card"><h3>10 clientes que más compran</h3>${barrasH(group(rows,r=>r.t).slice(0,10),'#104281')}</div></div>`;
}
document.addEventListener('click',e=>{if(e.target.closest('[data-print]'))print()});

/* ========== seguimiento del mes: cómo vamos · cómo deberíamos ir · proyección · brechas ========== */
const lineasVista=m=>m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as));
const puntosVista=m=>m.puntos.filter(p=>!UI.ar||p.p===UI.ar);
const bloques=m=>UI.as?m.lineas.filter(l=>l.key===UI.as).map(l=>({...l,p:l.n})):puntosVista(m);
const atr=p=>p.key?`data-line="${esc(p.key)}"`:`data-punto="${esc(p.p)}"`;
const porQue=()=>UI.as?'de la persona elegida':'por área';
/* barras con marcas: venta real, dónde debería ir (línea negra) y meta (línea punteada) */
function marcas(items,val='venta',ref='esp',refTxt='Debería ir'){
  const top=Math.max(...items.map(x=>Math.max(x[val],x.meta)),1)*1.04;
  return items.map(x=>{const ok=x[val]>=x[ref]*M.verde?'g':x[val]>=x[ref]*M.amarillo?'y':'r',nom=x.n||x.p;
    return `<div class="row mk" ${x.key?`data-line="${esc(x.key)}"`:`data-punto="${esc(x.p)}"`} data-tip="${esc(nom)}|${val==='proy'?'Proyección':'Vamos'}: ${money(x[val])}|${refTxt}: ${money(x[ref])}|Meta: ${money(x.meta)}"><span>${esc(nom)}</span><div class="bar det"><i class="${x.meta?ok:'n'}${x[val]/top<.2?' lo':''}" style="width:${Math.max(x[val],0)/top*100}%"><b>${x.meta?short(x[val])+' · '+pct(x[val]/x.meta):short(x[val])}</b></i>${x.meta?`<u style="left:${x[ref]/top*100}%"></u>${ref!=='meta'?`<u class="m" style="left:${x.meta/top*100}%"></u>`:''}`:''}</div><em>${x.meta?(x[ref]?pct(x[val]/x[ref]):'—')+'<small>de lo esperado</small>':'Sin meta'}</em></div>`}).join('');
}
function lineasSVG(series,labels,days,alto=260){
  const W=900,H=alto,L=64,B=24,top=Math.max(...series.flatMap(s=>s.v.filter(x=>x!=null)),1)*1.08,n=labels.length,X=i=>L+i*(W-L-12)/Math.max(n-1,1),Y=v=>H-B-v/top*(H-B-10);
  const step=(W-L-12)/Math.max(n-1,1);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${series.map(s=>s.n).join(' y ')}">${[0,.25,.5,.75,1].map(q=>`<line x1="${L}" x2="${W-12}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${labels.map((l,i)=>i%Math.ceil(n/8)?'':`<text x="${X(i)}" y="${H-6}" text-anchor="middle">${l}</text>`).join('')}
  ${series.map(s=>`<path d="${s.v.map((v,i)=>v==null?'':(i&&s.v[i-1]!=null?'L':'M')+X(i).toFixed(1)+' '+Y(v).toFixed(1)).join('')}" fill="none" stroke="${s.c}" stroke-width="2.5" ${s.d?'stroke-dasharray="6 5"':''}/>`).join('')}
  ${labels.map((l,i)=>`<rect class="hit" x="${X(i)-step/2}" y="0" width="${step}" height="${H-B}" ${days&&days[i]?`data-day="${days[i]}"`:''} data-tip="${l}|${series.filter(s=>s.v[i]!=null).map(s=>s.n+': '+money(s.v[i])).join('|')}"/>`).join('')}</svg>
  <div class="leg">${series.map(s=>`<span style="background:${s.c}"></span>${s.n}`).join(' ')}</div>`;
}
function diferencia(s){
  const D=serie(s).filter(d=>d.past),v=D.map(d=>d.av-d.ae),max=Math.max(...v.map(Math.abs),1),W=900,H=220,L=64,mid=100,bw=(W-L-8)/Math.max(D.length,1),h=x=>Math.abs(x)/max*86;
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Adelanto o atraso acumulado por día"><line x1="${L}" x2="${W-8}" y1="${mid}" y2="${mid}" stroke="#8a8f98"/><text x="${L-6}" y="${mid+4}" text-anchor="end">$0</text><text x="${L-6}" y="18" text-anchor="end">${short(max)}</text><text x="${L-6}" y="${mid+90}" text-anchor="end">-${short(max)}</text>
  ${D.map((d,i)=>`<rect x="${L+i*bw+3}" y="${v[i]>=0?mid-h(v[i]):mid}" width="${bw-6}" height="${h(v[i])}" rx="3" fill="${v[i]>=0?'#2a78d6':'#d03b3b'}"/><text x="${L+i*bw+bw/2}" y="${H-6}" text-anchor="middle">${dlabel(d.f).slice(0,2)}</text><rect class="hit" x="${L+i*bw}" y="0" width="${bw}" height="${H-18}" data-day="${d.f}" data-tip="${dlabel(d.f)}|${v[i]>=0?'Adelante':'Atrás'} ${money(Math.abs(v[i]))}|Acumulado real: ${money(d.av)}|Esperado: ${money(d.ae)}"/>`).join('')}</svg><div class="leg"><span style="background:#2a78d6"></span>Por encima de lo esperado <span style="background:#d03b3b"></span>Por debajo</div>`;
}
const excluir=s=>!UI.ar&&!UI.as?alerts(s.m):'';
function vVamos0(){
  const s=scope(),ls=lineasVista(s.m),ps=bloques(s.m),gap=s.venta-s.esp,rows=s.rows;
  const part=!UI.ar&&!UI.as?ps.map(p=>({n:p.p,v:p.venta,m:p.meta,c:colorArea(p.p),f:'ar:'+p.p})):group(rows,r=>r.v).slice(0,6).map((x,i)=>({n:corto(x.k,28)||x.k,v:x.n,c:PAL[i],f:'mv:'+x.k}));
  return `<h3>Cómo vamos · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3><div class="hero">
  ${kpi('Vendido',money(s.venta),s.meta?'Meta del mes '+money(s.meta):'Sin meta asignada')}
  ${kpi('Avance de la meta',s.meta?pct(s.av):'—',s.meta?(gap>=0?'▲ Adelante ':'▼ Atrás ')+money(Math.abs(gap))+' frente a lo esperado':'')}
  ${kpi('Clientes atendidos',new Set(rows.map(r=>r.t)).size.toLocaleString('es-CO'),new Set(rows.map(r=>r.doc)).size.toLocaleString('es-CO')+' documentos')}
  ${kpiPeriodo(s)}</div>
  <h3>Cómo vamos en realidad <small>(lo vendido a hoy frente a la meta del mes)</small></h3><div class="gauges">${ps.filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gaugeReal(p)}</div>`).join('')}</div>
  <h3>Cómo nos proyectamos al cierre</h3>
  <div class="gauges">${ps.filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gauge(p)}</div>`).join('')}</div>
  <div class="grid2"><div class="card"><h3>Venta por día</h3>${diario(s)}</div><div class="card"><h3>${!UI.ar&&!UI.as?'Participación por área':'Participación por vendedor'}</h3>${dona(part,'venta',!UI.ar&&!UI.as?'Área':'Vendedor')}</div></div>
  <div class="card"><h3>Avance por asesor <small>(línea negra: dónde debería ir · punteada: meta)</small></h3>${marcas(ls.map(l=>({...l})).sort((a,b)=>b.venta-a.venta))}</div>
  ${otrosCard()}
  <div class="grid2"><div class="card"><h3>10 productos que más venden</h3>${barrasH(group(rows,r=>r.d).slice(0,10),'#2a78d6','mp')}</div><div class="card"><h3>10 clientes del mes</h3>${barrasH(group(rows,r=>r.t).slice(0,10),'#1baf7a','mc')}</div></div>
  ${periodo(s)}${excluir(s)}`;
}
function vDeber(){
  const s=scope(),D=serie(s),gap=s.venta-s.esp,ls=lineasVista(s.m).filter(l=>l.meta),cum=ls.filter(l=>l.venta>=l.esp).length;
  return `<h3>Cómo deberíamos ir · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3><div class="hero">
  ${kpi('Deberíamos llevar',money(s.esp),pct(M.trans/M.total)+' del mes transcurrido ('+M.trans+' de '+M.total+' días hábiles)')}
  ${kpi('Llevamos',money(s.venta),s.esp?pct(s.venta/s.esp)+' de lo esperado':'—')}
  ${kpi(gap>=0?'Vamos adelante':'Vamos atrás',money(Math.abs(gap)),cum+' de '+ls.length+' asesores al día','' + (gap>=0?'g':'r'))}</div>
  <h3>Cómo vamos frente a lo que deberíamos llevar <small>(a hoy, no al cierre)</small></h3><div class="gauges">${bloques(s.m).filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gaugeAv(p)}</div>`).join('')}</div>
  <div class="card"><h3>Real frente a lo esperado, acumulado</h3>${lineasSVG([{n:'Real',c:'#2a78d6',v:D.map(d=>d.av)},{n:'Esperado',c:'#8a9a94',v:D.map(d=>d.ae),d:1}],D.map(d=>dlabel(d.f)),D.map(d=>d.past?d.f:''))}</div>
  <div class="card"><h3>Adelanto o atraso acumulado <small>(clic en un día para ver cómo íbamos)</small></h3>${diferencia(s)}</div>
  <div class="grid2"><div class="card"><h3>${UI.as?'La persona elegida':'Por área'}</h3>${marcas(bloques(s.m).map(p=>({...p})))}</div><div class="card"><h3>Por asesor, de más atrasado a más adelantado</h3>${marcas(ls.map(l=>({...l})).sort((a,b)=>a.venta/a.esp-b.venta/b.esp))}</div></div>
  <div class="card"><h3>Mapa diario: quién cumplió cada día</h3>${calor(ls)}</div>
  ${otrosCard()}`;
}
/* curva histórica: qué fracción de la venta del mes suele llevarse a esta altura (equipo, últimos 6 meses) */
let CURVA=null,CURVAK='';
function curvaHist(){
  const key=M.corte+'|'+M.trans+'|'+(HS?HS.rows.length:0);if(CURVA&&CURVAK===key)return CURVA;
  CURVAK=key;CURVA=null;if(!HS)return null;
  const r=M.trans/M.total,mes=ym(M.corte),por=new Map();
  for(const x of HS.rows){const m=ym(x[1]);if(m>=mes||m<mes-6||M.subV.has(HS.V[x[0]]))continue;let o=por.get(m);if(!o)por.set(m,o=new Map());o.set(x[1],(o.get(x[1])||0)+x[5])}
  const wdw=f=>{const d=(new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7;return d<5?1:d===5?.5:0};
  const meses=[];
  for(const [m,dias] of [...por].sort((a,b)=>a[0]-b[0])){const fs=[...dias.keys()].sort((a,b)=>a-b),tot=sum(fs,f=>dias.get(f));if(tot<=0||fs.length<15)continue;
    const f0=fs[0]-((new Date(Math.round((fs[0]-25569)*864e5)).getUTCDate())-1),nd=new Date(Date.UTC(Math.floor(m/12),m%12+1,0)).getUTCDate(),W=sum([...Array(nd).keys()],i=>wdw(f0+i));
    let cw=0,cs=0,share=0;for(let i=0;i<nd;i++){const f=f0+i,w=wdw(f);if(cw+w>r*W+1e-9)break;cw+=w;cs+=dias.get(f)||0}share=cs/tot;
    meses.push({m,share,tot})}
  if(meses.length<2)return null;
  const sh=meses.map(x=>x.share),prom=sum(sh,x=>x)/sh.length;
  CURVA={r,prom,min:Math.min(...sh),max:Math.max(...sh),meses};return CURVA;
}
function cardCurva(s){
  const c=curvaHist();if(!c||c.prom<.12)return `<div class="card"><h3>Proyección con la curva histórica</h3><p>Todavía no hay suficiente histórico de meses completos para calcularla.</p></div>`;
  const ph=s.venta/c.prom,pl=s.proy,lo=s.venta/c.max,hi=s.venta/c.min,f=v=>s.meta?pct(v/s.meta):'—';
  return `<div class="card"><h3>Dos proyecciones de cierre <small>(la curva histórica tiene en cuenta que el mes no se vende parejo)</small></h3>
  <div class="sc"><table class="tiers"><tr><th>Método</th><th>Cerraríamos en</th><th>% de la meta</th><th>Cómo se calcula</th></tr>
  <tr><td>📏 Ritmo lineal <small>(el que usa el Panel)</small></td><td>${money(pl)}</td><td>${f(pl)}</td><td>Lo vendido ÷ días hábiles transcurridos × días hábiles del mes</td></tr>
  <tr><td>📈 Curva histórica</td><td><b>${money(ph)}</b></td><td><b>${f(ph)}</b></td><td>Lo vendido ÷ ${pct(c.prom)}, que es lo que normalmente se lleva vendido el mes a esta altura (promedio de ${c.meses.length} meses)</td></tr></table></div>
  <p>Rango según el mejor y el peor mes de referencia: <b>${money(lo)}</b> a <b>${money(hi)}</b>. ${ph>pl*1.03?'La curva histórica es más optimista: en este equipo la venta suele concentrarse en la segunda parte del mes.':ph<pl*.97?'La curva histórica es más cautelosa: normalmente la primera parte del mes vende más que el resto.':'Ambos métodos coinciden.'}</p>
  <small>La curva es del equipo completo y cuenta sábados como medio día; no incluye festivos de meses anteriores. Úsela como segundo panorama, no como cifra oficial.</small></div>`;
}
function vProy(){
  const s=scope(),ult=workdays().slice(-5),w5=sum(ult,d=>d.w),r5=w5?sum(s.rows.filter(r=>ult.some(d=>d.f===r.f)),r=>r.n)/w5:0;
  const esc3=[['Al ritmo promedio del mes',s.proy],['Al ritmo de los últimos 5 días',s.venta+r5*M.rest],['Si subimos 15% el ritmo del mes',s.venta+(M.trans?s.venta/M.trans:0)*1.15*M.rest]];
  const top=Math.max(s.meta,...esc3.map(e=>e[1]),1)*1.05,ls=lineasVista(s.m).filter(l=>l.meta),en=ls.filter(l=>l.proy>=l.meta).length;
  return `<h3>Proyección de cierre · ${esc(s.name)}</h3><div class="hero">
  ${kpi('Cerraríamos en',money(s.proy),s.meta?pct(s.pp)+' de la meta':'Sin meta')}
  ${kpi('Meta del mes',s.meta?money(s.meta):'—',s.meta?(s.proy>=s.meta?'▲ Sobrarían ':'▼ Faltarían ')+money(Math.abs(s.meta-s.proy)):'')}
  ${kpi('Asesores que llegarían',en+' de '+ls.length,'al ritmo actual')}</div>
  ${cardCurva(s)}
  <div class="card"><h3>Línea de tiempo del mes</h3>${timeline(s)}</div>
  <div class="grid2"><div class="card"><h3>Escenarios de cierre <small>(línea negra: meta)</small></h3>${esc3.map(([t,v])=>`<div class="row mk" data-tip="${t}|${money(v)}${s.meta?'|'+pct(v/s.meta)+' de la meta':''}"><span>${t}</span><div class="bar"><i class="${!s.meta?'n':v>=s.meta*M.verde?'g':v>=s.meta*M.amarillo?'y':'r'}" style="width:${v/top*100}%"></i>${s.meta?`<u style="left:${s.meta/top*100}%"></u>`:''}</div><em>${short(v)}</em></div>`).join('')}</div>
  <div class="card"><h3>Velocímetro</h3>${gauge(s)}</div></div>
  <div class="card"><h3>Meta, venta y proyección ${porQue()}</h3>${agrupadas(bloques(s.m))}</div>
  <div class="card"><h3>Proyección por asesor <small>(línea negra: su meta)</small></h3>${marcas(ls.map(l=>({...l})).sort((a,b)=>b.pp-a.pp),'proy','meta','Meta')}</div>`;
}
function vBrechas0(){
  const s=scope(),ls=lineasVista(s.m),ps=bloques(s.m).filter(p=>p.meta),ritmo=M.trans?s.venta/M.trans:0;
  const pares=ps.map(p=>({p:p.p,key:p.key,a:M.trans?p.venta/M.trans:0,b:p.dia})),mx=Math.max(...pares.flatMap(x=>[x.a,x.b]),1);
  const falt=ps.filter(p=>p.falta>0).sort((a,b)=>b.falta-a.falta);
  return `<h3>Brechas · ${esc(s.name)}</h3><div class="hero">
  ${kpi('Falta para la meta',s.meta?money(s.falta):'—',s.meta?pct(s.falta/s.meta)+' de la meta':'Sin meta')}
  ${kpi('Hay que vender por día',s.meta?money(s.dia):'—',M.rest+' días hábiles restantes')}
  ${kpi('Hoy vendemos por día',money(ritmo),s.meta&&ritmo?(s.dia>ritmo?'Hay que subir '+pct(s.dia/ritmo-1):'El ritmo alcanza'):'')}</div>
  <div class="grid2"><div class="card"><h3>¿Dónde está lo que falta?</h3>${falt.length?dona(falt.map(p=>({n:p.p,v:p.falta,c:colorArea(p.key?UI.ar:p.p),f:p.key?'':'ar:'+p.p})),'por vender'):'<p>Todas las áreas cubren su meta.</p>'}</div>
  <div class="card"><h3>Ritmo diario: actual frente a necesario</h3>${pares.map(x=>`<div class="par" ${atr(x)} data-tip="${esc(x.p)}|Actual: ${money(x.a)}|Necesario: ${money(x.b)}"><b>${esc(x.p)}</b><div class="bar"><i style="width:${x.a/mx*100}%;background:#2a78d6"></i></div><em>${short(x.a)}</em><div class="bar"><i style="width:${x.b/mx*100}%;background:#d03b3b"></i></div><em>${short(x.b)}</em></div>`).join('')}<div class="leg"><span style="background:#2a78d6"></span>Actual <span style="background:#d03b3b"></span>Necesario</div></div></div>
  <div class="card"><h3>Lo que le falta a cada asesor para su meta</h3>${barrasH(ls.filter(l=>l.meta&&l.falta>0).sort((a,b)=>b.falta-a.falta).map(l=>({k:'· '+l.n,n:l.falta,docs:new Set(),key:l.key})),'#d03b3b').replace(/\|0 documentos/g,'')||'<p>Nadie tiene brecha.</p>'}</div>
  <div class="card"><h3>Brecha que quedaría al cierre <small>(al ritmo actual, quién pesa más)</small></h3>${cascada(ls)}</div>
  ${palancas(s)}`;
}

/* ========== clientes: lectura dinámica ========== */
const CCOL={'En riesgo':'#eb6834','Perdido':'#d03b3b','Comprando menos':'#eda100','Activo':'#008300','Nuevo':'#2a78d6','Reactivado':'#0f9d8a','Ocasional':'#8a8f98'};
const CQUE={'En riesgo':'Pasó más del doble de su ciclo normal sin comprar. Llamar esta semana.','Reactivado':'Volvió a comprar después de más de 6 meses sin hacerlo. Atiéndalo bien para que se quede.','Perdido':'Más de 90 días sin comprar. Visitar y entender el motivo.','Comprando menos':'Sigue comprando, pero 40% o más por debajo de antes. Revisar precio, surtido y competencia.','Activo':'Compra con normalidad. Proteger y ofrecer venta cruzada.','Nuevo':'Primera compra este mes. Asegurar la segunda.','Ocasional':'Pocas compras, sin ciclo definido.'};
const nit=(t,n=34)=>{t=String(t).replace(/^\d+\s*/,'');return t.length>n?t.slice(0,n-1)+'…':t};
/* fin del histórico, si no llega al último día del mes */
const corteHist=()=>{const u=hsMax();return ym(u)===ym(u+4)&&ym(u)<ym(M.corte)?u:null};
const enlace=c=>`<a href="#" data-cli="${esc(c.k)}">${esc(nit(c.t,38))}</a>`;
const tarjetas2=a=>{const tot=a.length||1;return `<div class="est">${CEST.map(([e,,i])=>{const x=a.filter(c=>c.est===e);return `<button class="${cesSel().includes(e)?'on':''}" style="--c:${CCOL[e]}" data-est="${e}"><span><i>${i}</i>${e}</span><b>${x.length.toLocaleString('es-CO')}</b><small>${short(sum(x,c=>c.prom))} al mes · ${pct(x.length/tot)}</small><u style="width:${x.length/tot*100}%"></u></button>`}).join('')}</div><p class="lee np" style="margin:6px 0">👆 Toque varias tarjetas para sumar clasificaciones y descargue el informe de esa selección. Atajos: <button data-estset="En riesgo|Perdido|Comprando menos">⚠️ A recuperar (en riesgo + perdido + comprando menos)</button> <button data-estset="Activo|Reactivado|Nuevo">✅ A mantener (activo + reactivado + nuevo)</button> <button data-estset="">Todas</button>${cesSel().length>1?' · <b>Selección: '+esc(cesTxt())+'</b>':''}</p>`};
/* meses de cada cliente: nuevo, repite (compró el mes anterior) o regresa */
function porTipo(a){
  return [...Array(nmes()).keys()].map(i=>{const r={i,nuevo:{c:0,v:0},repite:{c:0,v:0},regresa:{c:0,v:0}};
    a.forEach(c=>{const x=c.mm[i];if(x.n<=0)return;const t=i&&c.mm[i-1].n>0?'repite':c.mm.slice(0,i).some(m=>m.n>0)?'regresa':'nuevo';r[t].c++;r[t].v+=x.n});return r});
}
const TIPOS=[['repite','Repiten','#2a78d6'],['regresa','Regresan','#1baf7a'],['nuevo','Nuevos','#eda100']];
function apiladas(a,campo){
  const d=porTipo(a),W=900,H=250,L=84,B=22,top=Math.max(...d.map(m=>sum(TIPOS,t=>m[t[0]][campo])),1)*1.1,bw=(W-L)/d.length,fmt=campo==='v'?short:v=>Math.round(v).toLocaleString('es-CO');
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Clientes que repiten, regresan y nuevos por mes">${[0,.5,1].map(q=>`<line x1="${L}" x2="${W}" y1="${H-B-q*(H-B-10)}" y2="${H-B-q*(H-B-10)}" class="gr"/><text x="${L-6}" y="${H-B-q*(H-B-10)+4}" text-anchor="end">${fmt(top*q)}</text>`).join('')}
  ${d.map((m,i)=>{let y=H-B;const x=L+i*bw;return TIPOS.map(([k,,c])=>{const h=Math.max(m[k][campo],0)/top*(H-B-10);y-=h;return h>0?`<rect x="${x+8}" y="${y}" width="${bw-16}" height="${Math.max(h-2,0)}" rx="3" fill="${c}"/>`:''}).join('')+`<text x="${x+bw/2}" y="${H-6}" text-anchor="middle" ${hay('fm')&&+UI.fm===i?'style="font-weight:700;fill:#17241f"':''}>${MES[i]}${i===d.length-1?'*':''}</text><rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" data-mes="${i}" data-tip="${MES[i]}|${TIPOS.map(([k,t])=>t+': '+m[k].c+' · '+short(m[k].v)).join('|')}"/>`}).join('')}</svg>
  <div class="leg">${TIPOS.map(([,t,c])=>`<span style="background:${c}"></span>${t}`).join(' ')} · * mes en curso, incompleto</div>`;
}
function mapaClientes(a){
  if(!a.length)return '<p>Sin clientes.</p>';
  const W=900,H=330,L=64,B=34,mx=Math.max(...a.map(c=>c.rec),30),top=Math.max(...a.map(c=>c.prom),1),lo=Math.max(Math.min(...a.map(c=>Math.max(c.prom,1))),1e4),X=v=>L+Math.max(v,0)/mx*(W-L-14),Y=v=>H-B-(Math.log10(Math.max(v,lo))-Math.log10(lo))/(Math.log10(top)-Math.log10(lo)||1)*(H-B-12);
  const marcasY=[1e4,1e5,1e6,1e7,1e8].filter(v=>v>=lo&&v<=top);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Cada cliente según días sin comprar y compra mensual">${marcasY.map(v=>`<line x1="${L}" x2="${W-14}" y1="${Y(v)}" y2="${Y(v)}" class="gr"/><text x="${L-6}" y="${Y(v)+4}" text-anchor="end">${short(v)}</text>`).join('')}
  ${[0,30,60,90,180,270].filter(v=>v<=mx).map(v=>`<text x="${X(v)}" y="${H-18}" text-anchor="middle">${v}</text>`).join('')}<text x="${(W+L)/2}" y="${H-3}" text-anchor="middle">Días sin comprar → (a la derecha, más frío) · Alto = compra más al mes</text>
  ${a.map(c=>`<circle cx="${X(c.rec).toFixed(1)}" cy="${Y(c.prom).toFixed(1)}" r="4" fill="${CCOL[c.est]}" fill-opacity=".65" data-cli="${esc(c.k)}" data-tip="${esc(c.t)}|${c.est}|${money(c.prom)} al mes|${c.rec} días sin comprar"/>`).join('')}</svg>
  <div class="leg">${CEST.map(([e])=>`<em data-est="${e}"><span style="background:${CCOL[e]}"></span>${e}</em>`).join(' ')} · toque un punto para abrir el cliente</div>`;
}
function lecturaCartera(a,todos){
  const tot=sum(todos,c=>c.prom)||1,v=sum(a,c=>c.prom),li=[];
  if(!a.length)return '<p>No hay clientes con este filtro.</p>';
  if(!UI.ce){const r=todos.filter(c=>['En riesgo','Comprando menos','Perdido'].includes(c.est)),ac=todos.filter(c=>c.est==='Activo'),ord=[...todos].sort((x,y)=>y.total-x.total),t10=sum(ord.slice(0,10),c=>c.total)/(sum(todos,c=>c.total)||1);
    li.push(`<b>${todos.length.toLocaleString('es-CO')} clientes</b> en total; <b>${ac.length.toLocaleString('es-CO')} activos</b> aportan el ${pct(sum(ac,c=>c.prom)/tot)} de la compra mensual.`,
    `<b>${r.length.toLocaleString('es-CO')} necesitan gestión</b> (en riesgo, comprando menos o perdidos): representan <b>${short(sum(r,c=>c.prom))} al mes</b>.`,
    `Los 10 más grandes hacen el ${pct(t10)} de la venta del año.`,
    todos.filter(c=>c.est==='Reactivado').length?`<b>${todos.filter(c=>c.est==='Reactivado').length.toLocaleString('es-CO')} clientes reactivados</b>: volvieron a comprar este trimestre después de más de 6 meses.`:'',
    CLI.length?`Además hay <b>${CLI.length.toLocaleString('es-CO')} clientes inactivos</b> (más de 12 meses sin comprar) que en su mejor año compraron <b>${short(sum(CLI,c=>c.mejorVal))}</b>: están al final de esta página para recuperarlos.`:'',
    'Toque un estado arriba para que las gráficas muestren solo ese grupo.');}
  else{const dias=med(a.map(c=>c.rec)),area=group(a.map(c=>({k:c.area||'Sin área',n:c.prom,q:0,doc:c.k})),x=>x.k)[0];
    li.push(`<b>${a.length.toLocaleString('es-CO')} clientes ${cesTxt().toLowerCase()}</b>: ${short(v)} al mes, ${pct(v/tot)} de la compra mensual de todos los clientes.`,
    `La mitad lleva <b>${Math.round(dias)} días o más</b> sin comprar.`,area?`Donde más pesa: <b>${esc(area.k)}</b> (${short(area.n)} al mes).`:'',cesSel().length===1?CQUE[UI.ce]:'');}
  return `<ul>${li.filter(Boolean).map(t=>`<li>${t}</li>`).join('')}</ul>`;
}
function lecturaMes(a){
  const n=nmes(),i=hay('fm')?+UI.fm:Math.max(n-2,0),t=porTipo(a),m=t[i],hoy=a.filter(c=>c.mm[i].n>0),ant=i?a.filter(c=>c.mm[i-1].n>0):[],venta=sum(a,c=>c.mm[i].n),va=i?sum(a,c=>c.mm[i-1].n):0,dej=ant.filter(c=>c.mm[i].n<=0);
  const dif=i?a.map(c=>({c,d:c.mm[i].n-c.mm[i-1].n})).filter(x=>x.d):[],sub=[...dif].sort((x,y)=>y.d-x.d).slice(0,6).filter(x=>x.d>0),baj=[...dif].sort((x,y)=>x.d-y.d).slice(0,6).filter(x=>x.d<0);
  const lista=(l,cls)=>l.length?l.map(x=>`<div class="mov">${enlace(x.c)}<b class="${cls}">${x.d>0?'+':'-'}${short(Math.abs(x.d))}</b></div>`).join(''):'<p>Sin datos.</p>';
  const fa=FSEC.clientes.filter(hay).map(k=>FNOM[k]+': '+fTexto(k)),aviso=fa.length?`<p class="warn" style="margin:6px 0"><b>⚠️ Este informe está filtrado</b> (${esc(fa.join(' · '))}): solo cuenta ${a.length.toLocaleString('es-CO')} clientes, por eso las cifras pueden salir en 0 o bajas. <button data-clim>Quitar filtros y ver todos los clientes</button></p>`:'';
  return `<div class="card"><h3>Lectura mes a mes <small>(elija un mes)</small></h3>${aviso}<div class="pills">${[...Array(n).keys()].map(k=>`<button data-mes="${k}" class="${k===i?'on':''}">${MES[k]}${k===n-1?'*':''}</button>`).join('')}</div>
  <p class="lee">En <b>${MES[i]}</b> compraron <b>${hoy.length.toLocaleString('es-CO')} clientes</b>${i?` (${flecha(ant.length?hoy.length/ant.length-1:null)} frente a ${MES[i-1]})`:''} por <b>${short(venta)}</b>${i&&va?` (${flecha(venta/va-1)})`:''}. ${i?`${m.repite.c} repitieron, ${m.regresa.c} regresaron y ${m.nuevo.c} fueron nuevos. <b>${dej.length}</b> que compraron en ${MES[i-1]} no volvieron (${short(sum(dej,c=>c.mm[i-1].n))}).`:''}${i===n-1?' <small>Mes incompleto: todavía puede cambiar.</small>':''}</p>${corteHist()&&ym(corteHist())%12===i?`<p class="nota">⚠ El histórico solo llega al ${dlabel(corteHist())}: a ${MES[i]} le faltan días y la comparación sale más baja de lo real.</p>`:''}
  ${i?`<div class="two"><div><h3>▲ Los que más subieron</h3>${lista(sub,'up')}</div><div><h3>▼ Los que más bajaron</h3>${lista(baj,'down')}</div></div>`:''}</div>`;
}
function productos(a){
  const g=group(a.flatMap(c=>c.rows.filter(r=>!isSvc(r.d))),r=>r.d).slice(0,12);
  return `<div class="card"><h3>Qué compran <small>(toque un producto para ver quiénes lo llevan)</small></h3>${barrasH(g,'#2a78d6','fp')}</div>`;
}
function listaFiltrada(a){
  if(!hayCli())return '';
  const l=[...a].sort((x,y)=>y.total-x.total),max=25;
  return `<div class="card" id="lfil"><h3>Clientes de este filtro: ${a.length.toLocaleString('es-CO')} <small>(toque un nombre para abrir su ficha)</small></h3>${l.length?`<div class="sc"><table><tr><th>Cliente</th><th>Estado</th><th>Comprado en el año</th><th>Compra mensual prom.</th><th>Última compra</th><th>Días sin comprar</th><th>Lo atendió</th></tr>${l.slice(0,max).map(c=>`<tr><td>${enlace(c)}</td><td>${cbadge(c.est)}</td><td>${money(c.total)}</td><td>${money(c.prom)}</td><td>${fecha(c.ult)}</td><td>${c.rec}</td><td>${esc(c.v)}</td></tr>`).join('')}</table></div>`:'<p>Ningún cliente cumple todos los filtros a la vez. Quite uno arriba.</p>'}${l.length>max?`<p><button data-ver>Ver los ${a.length.toLocaleString('es-CO')} en la lista completa</button></p>`:''}</div>`;
}

/* ===== v51: historia de clientes con todos los años del histórico ===== */
function historiaClientes(todos){
  const ys=[...new Set(todos.concat(CLI).flatMap(c=>Object.keys(c.pa).map(Number)))].sort();
  if(ys.length<2)return `<div class="card"><h3>📚 Historia de clientes</h3><p class="nota">El histórico solo trae ${ys.length?'el año '+ys[0]:'un año'}. Cuando estén 2024 y 2025 en la carpeta, aquí aparece cómo ha cambiado la cartera de clientes año a año.</p></div>`;
  const all=todos.concat(CLI),ya=ys.at(-1),cut=dlabel(M.corte).slice(0,5);
  const rows=ys.map((y,i)=>{const act=all.filter(c=>(c.pa[y]||0)>0),venta=sum(act,c=>c.pa[y]),ant=i?all.filter(c=>(c.pa[ys[i-1]]||0)>0):[],ret=ant.filter(c=>(c.pa[y]||0)>0),nuevos=i?act.filter(c=>!ys.slice(0,i).some(z=>(c.pa[z]||0)>0)):null;
    const top=[...act].sort((a,b)=>b.pa[y]-a.pa[y]),t10=venta?sum(top.slice(0,10),c=>c.pa[y])/venta:0;
    return `<tr><td><b>${y}</b>${y===ya?' <small>(hasta '+cut+')</small>':''}</td><td>${act.length.toLocaleString('es-CO')}</td><td>${money(venta)}</td><td>${nuevos==null?'—':nuevos.length.toLocaleString('es-CO')}</td><td>${i&&ant.length?pct(ret.length/ant.length)+' <small>('+ret.length.toLocaleString('es-CO')+' de '+ant.length.toLocaleString('es-CO')+')</small>':'—'}</td><td>${pct(t10)}</td></tr>`}).join('');
  const ytdA=sum(all,c=>c.ytdAnt),ytdN=sum(all,c=>c.ytd),vr=ytdA?ytdN/ytdA-1:null;
  const conA=all.filter(c=>c.ytdAnt>0),perd=conA.filter(c=>c.ytd<=0),baj=conA.filter(c=>c.ytd>0&&c.ytd<c.ytdAnt*.7),suben=conA.filter(c=>c.ytd>c.ytdAnt*1.3),nu=all.filter(c=>c.ytd>0&&c.ytdAnt<=0);
  const lista=(a,f)=>a.length?a.slice(0,8).map(c=>`<div class="mov">${enlaceC(c)}<b>${f(c)}</b></div>`).join(''):'<p>Sin datos.</p>';
  return `<div class="card"><h3>📚 Historia de clientes <small>(todos los años del histórico)</small></h3>
  <div class="sc"><table><tr><th>Año</th><th>Clientes que compraron</th><th>Venta</th><th>Clientes nuevos</th><th>Siguieron del año anterior</th><th>Peso de los 10 mayores</th></tr>${rows}</table></div>
  <p class="nota">«Nuevos» = primera compra registrada en el histórico. Si el primer año del histórico es 2024, ese año no se puede separar entre nuevos y antiguos.</p>
  <p class="lee">Del 01/01 al ${cut}: ${ya} lleva <b>${short(ytdN)}</b> frente a <b>${short(ytdA)}</b> del mismo período de ${ya-1} (${flecha(vr)}). De los ${conA.length.toLocaleString('es-CO')} clientes que ya compraban en ${ya-1}: <b>${perd.length.toLocaleString('es-CO')}</b> aún no compran en ${ya} (${short(sum(perd,c=>c.ytdAnt))} en ${ya-1}), <b>${baj.length.toLocaleString('es-CO')}</b> compran 30% o más por debajo y <b>${suben.length.toLocaleString('es-CO')}</b> compran 30% o más por encima. ${nu.length.toLocaleString('es-CO')} clientes compran este año sin haber comprado en ${ya-1} en este período.</p></div>
  <div class="grid2"><div class="card"><h3>▼ Compraban en ${ya-1} y aún no en ${ya}</h3>${lista([...perd].sort((a,b)=>b.ytdAnt-a.ytdAnt),c=>short(c.ytdAnt)+' en '+(ya-1))}</div>
  <div class="card"><h3>▲ Más crecieron frente a ${ya-1}</h3>${lista([...suben].sort((a,b)=>(b.ytd-b.ytdAnt)-(a.ytd-a.ytdAnt)),c=>'+'+short(c.ytd-c.ytdAnt))}</div></div>`;
}
const enlaceC=c=>c.est==='Inactivo'?esc(nit(c.t,34)):`<a href="#" data-cli="${esc(c.k)}">${esc(nit(c.t,34))}</a>`;
function reactivacion(){
  if(!CLI.length)return '';
  const top=CLI.slice(0,25);
  return `<div class="card"><h3>♻️ Para recuperar: clientes inactivos <small>(más de 12 meses sin comprar · ${CLI.length.toLocaleString('es-CO')} clientes)</small></h3>
  <p class="lee">Fueron clientes reales en los años del histórico: en su mejor año compraron <b>${short(sum(CLI,c=>c.mejorVal))}</b> entre todos. Estos son los 25 más grandes.</p>
  <div class="sc"><table><tr><th>Cliente</th><th>Mejor año</th><th>Compró ese año</th><th>Última compra</th><th>Días sin comprar</th><th>Lo atendía</th></tr>${top.map(c=>`<tr><td>${esc(nit(c.t,40))}</td><td>${c.mejorAnio}</td><td>${money(c.mejorVal)}</td><td>${fecha(c.ult)}</td><td>${c.rec}</td><td>${esc(c.v)}${c.area?' · '+esc(c.area):''}</td></tr>`).join('')}</table></div></div>`;
}

/* ===== v52: filtro por asesor (quién atendía al cliente) ===== */
function panelAsesor(){
  if(limitado())return '';
  const base=cartera(['ce','fv']),REC3=['En riesgo','Comprando menos','Perdido'],m=new Map();
  for(const c of base){const x=m.get(c.v)||{v:c.v,n:0,r:0,p:0,cm:0,val:0};x.n++;if(c.est==='Perdido'){x.p++;x.val+=c.prom}else if(c.est==='En riesgo'){x.r++;x.val+=c.prom}else if(c.est==='Comprando menos'){x.cm++;x.val+=c.prom}m.set(c.v,x)}
  for(const c of CLI){if(UI.ar&&c.area!==UI.ar)continue;if(UI.as&&c.linea!==UI.as)continue;const x=m.get(c.v)||{v:c.v,n:0,r:0,p:0,cm:0,val:0,ina:0};x.ina=(x.ina||0)+1;m.set(c.v,x)}
  const lista=[...m.values()].sort((a,b)=>(b.p+b.r)-(a.p+a.r)||b.val-a.val),sel=UI.fv&&m.get(UI.fv);
  const opt=lista.map(x=>`<option value="${esc(x.v)}"${UI.fv===x.v?' selected':''}>${esc(nit(x.v,40))} · ${x.p} perdidos, ${x.r} en riesgo${x.ina?', '+x.ina+' inactivos':''}</option>`).join('');
  let h=`<div class="card"><h3>🧑‍💼 Clientes por asesor <small>(quién atendió al cliente en su última compra)</small></h3><div class="filters"><select data-cf="fv"><option value="">Todos los asesores</option>${opt}</select>${UI.fv?'<button data-cf-x="fv">Quitar filtro</button>':''}</div>`;
  if(!sel){
    h+=`<div class="sc"><table><tr><th>Asesor</th><th>Clientes</th><th>Perdidos</th><th>En riesgo</th><th>Comprando menos</th><th>Inactivos (+12 meses)</th><th>Compra mensual en juego</th></tr>${lista.map(x=>`<tr class="clic" data-fv="${esc(x.v)}"><td><a href="#" data-fv="${esc(x.v)}">${esc(nit(x.v,40))}</a></td><td>${x.n}</td><td>${x.p}</td><td>${x.r}</td><td>${x.cm}</td><td>${x.ina||0}</td><td>${money(x.val)}</td></tr>`).join('')}</table></div><small>Toque un asesor para ver uno por uno los clientes que atendía y hoy están perdidos o en riesgo.</small></div>`;
    return h;
  }
  const lost=base.filter(c=>REC3.includes(c.est)).sort((a,b)=>(a.est==='Perdido'?0:a.est==='En riesgo'?1:2)-(b.est==='Perdido'?0:b.est==='En riesgo'?1:2)||b.prom-a.prom),ina=CLI.filter(c=>c.v===UI.fv);
  h+=`<p class="lee"><b>${esc(UI.fv)}</b> atendía ${sel.n.toLocaleString('es-CO')} clientes activos en el último año: <b>${sel.p}</b> perdidos, <b>${sel.r}</b> en riesgo y <b>${sel.cm}</b> comprando menos (${short(sel.val)} de compra mensual en juego)${ina.length?`, y <b>${ina.length}</b> inactivos hace más de 12 meses`:''}.</p>
  <div class="sc"><table><tr><th>Cliente</th><th>Estado</th><th>Compra mensual prom.</th><th>Última compra</th><th>Días sin comprar</th><th>Compra cada</th><th>Mejor año</th></tr>${lost.map(c=>`<tr><td>${enlace(c)}</td><td>${cbadge(c.est)}</td><td>${money(c.prom)}</td><td>${fecha(c.ult)}</td><td>${c.rec}</td><td>${c.ciclo?Math.round(c.ciclo)+' días':'—'}</td><td>${c.mejorAnio}: ${short(c.mejorVal)}</td></tr>`).join('')||'<tr><td colspan="7">Sin clientes perdidos o en riesgo.</td></tr>'}</table></div>
  ${ina.length?`<h4>Inactivos (más de 12 meses sin comprar)</h4><div class="sc"><table><tr><th>Cliente</th><th>Mejor año</th><th>Compró ese año</th><th>Última compra</th></tr>${ina.slice(0,30).map(c=>`<tr><td>${esc(nit(c.t,40))}</td><td>${c.mejorAnio}</td><td>${money(c.mejorVal)}</td><td>${fecha(c.ult)}</td></tr>`).join('')}</table></div>`:''}
  <button data-csv-fv>Exportar esta lista</button></div>`;
  return h;
}
document.addEventListener('click',e=>{const t=e.target.closest('[data-fv],[data-cf-x],[data-csv-fv]');if(!t)return;
  if(t.hasAttribute('data-csv-fv')){const a=cartera(['ce']).filter(c=>['En riesgo','Comprando menos','Perdido'].includes(c.est)).concat(CLI.filter(c=>c.v===UI.fv));csv('clientes-'+(UI.fv||'asesor').replace(/\s+/g,'-')+'.csv',[['Cliente','Estado','Compra mensual prom.','Última compra','Días sin comprar','Mejor año','Vendedor','Teléfono','Dirección','Ciudad'],...a.map(c=>{const x=ctc(c)||{};return [c.t,c.est,Math.round(c.prom),fecha(c.ult),c.rec,c.mejorAnio+': '+Math.round(c.mejorVal),c.v,telsTxt(x),x.dir||'',x.ciu||'']})]);return}
  e.preventDefault();if(t.hasAttribute('data-cf-x'))UI.fv='';else UI.fv=t.dataset.fv;UI.cp=0;render(true)});

function explicaEstados(){
  const f=(e,t)=>`<tr><td>${cbadge(e)}</td><td>${t}</td></tr>`;
  return `<details class="card" open><summary><b>ℹ️ ¿Cómo se clasifica cada cliente?</b></summary>
  <p class="lee">Cada cliente se mide con <b>todo su historial</b> (2024, 2025 y 2026). Primero se calcula su <b>ritmo de compra</b>: cada cuántos días suele comprar (la mitad de los intervalos entre sus últimas 13 compras). Luego se compara con los días que lleva sin comprar. El sistema revisa los estados en este orden y se queda con el primero que se cumpla:</p>
  <div class="sc"><table><tr><th>Estado</th><th>Cuándo se asigna</th></tr>
  ${f('Nuevo','Su <b>primera compra</b> en todo el histórico fue este mes.')}
  ${f('Reactivado','Había pasado <b>6 meses o más sin comprar</b> y volvió a hacerlo en los últimos 90 días. Hay que atenderlo bien para que se quede.')}
  ${f('Ocasional','Tiene menos de 3 compras, así que no se le puede medir un ritmo, y lleva <b>más de 60 días</b> sin comprar.')}
  ${f('Perdido','Lleva <b>más de 90 días</b> sin comprar y además más del doble de su ritmo habitual. Si compraba cada 20 días, se considera perdido cuando pasa de 90.')}
  ${f('En riesgo','Lleva <b>más de 21 días</b> sin comprar y más del doble de su ritmo (mínimo 7 días). Aún se puede recuperar con una llamada esta semana.')}
  ${f('Comprando menos','Sigue comprando dentro de su ritmo, pero en los <b>últimos 3 meses compró menos del 60%</b> de su promedio de los 12 meses anteriores.')}
  ${f('Activo','Compra dentro de su ritmo normal y sin caída fuerte. También los de pocas compras que compraron en los últimos 60 días.')}
  <tr><td><span class="b n">⌛ Inactivo</span></td><td>Más de <b>12 meses</b> sin comprar. No cuenta en los estados de arriba; aparece en la lista «Para recuperar» y en el filtro por asesor.</td></tr></table></div>
  <p class="nota">«Compra mensual» = promedio de los últimos 12 meses. «Atendía» = el vendedor de su última compra. Si el histórico de 2024 y 2025 no está cargado, los clientes se miden solo con lo que haya y pueden salir como «Nuevo».</p></details>`;
}

/* ===== v54: todos los informes se pueden ocultar y desplegar (toque el título) ===== */
let COLS=null;
const colCargar=()=>{if(COLS)return COLS;try{COLS=new Set(JSON.parse(localStorage.getItem('tb_col')||'[]'))}catch{COLS=new Set()}return COLS};
const colGuardar=()=>{try{localStorage.setItem('tb_col',JSON.stringify([...colCargar()].slice(-300)))}catch{}};
function colapsables(){
  if(!document.getElementById('colcss')){const st=document.createElement('style');st.id='colcss';st.textContent='#view h3.colh{cursor:pointer;user-select:none}#view h3.colh .colb{display:inline-block;transition:transform .15s;margin-right:4px;color:#6b7280}#view .card.colapsada>*:not(h3){display:none!important}#view .card.colapsada h3 .colb{transform:rotate(-90deg)}#view .card.colapsada{padding-bottom:10px}#view .card.colapsada>h3{margin-bottom:0}';document.head.appendChild(st)}
  const C=colCargar();
  document.querySelectorAll('#view .card').forEach(c=>{
    if(c.tagName==='DETAILS'||c.closest('.gauges'))return;
    const h=c.querySelector(':scope > h3');if(!h||h.classList.contains('colh'))return;
    const k=UI.tab+'|'+h.textContent.replace(/\s+/g,' ').trim().slice(0,60);
    h.classList.add('colh');h.dataset.colk=k;h.title='Toque el título para ocultar o desplegar este informe';
    h.insertAdjacentHTML('afterbegin','<span class="colb">▾</span>');
    if(C.has(k))c.classList.add('colapsada');
  });
}
document.addEventListener('click',e=>{
  const h=e.target.closest('#view h3.colh');if(!h||e.target.closest('button,a,select,input,label'))return;
  const c=h.parentElement,C=colCargar(),k=h.dataset.colk;
  c.classList.toggle('colapsada');if(c.classList.contains('colapsada'))C.add(k);else C.delete(k);colGuardar();
});

/* ===== v56: precios usados por los clientes (ventas del mes en curso contra el inventario) ===== */
let INV=null,INVERR='',PRK='',PRR=null;
const ncod=s=>String(s||'').trim().toUpperCase().replace(/\s+/g,' ');
function parseInv(buf){
  const wb=XLSX.read(buf,{type:'array',cellFormula:false,cellHTML:false}),byC=new Map(),byD=new Map();let n=0;
  for(const name of wb.SheetNames){
    const a=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null});
    let hi=-1,P=[],ic=-1,id=-1;
    for(let i=0;i<Math.min(a.length,25);i++){const H=(a[i]||[]).map(h=>String(h||'').trim().toLowerCase());
      const ps=[1,2,3,4].map(k=>H.findIndex(h=>new RegExp('^precio\\s*[_ -]?'+k+'\\b').test(h)||new RegExp('^(lista|p)\\s*'+k+'$').test(h)));
      if(ps.filter(x=>x>=0).length>=2){hi=i;P=ps;ic=H.findIndex(h=>/^(c[oó]digo|codigo|ref|referencia|sku|item)/.test(h));id=H.findIndex(h=>/descrip|nombre|producto|art[ií]culo/.test(h));break}}
    if(hi<0)continue;
    for(const r of a.slice(hi+1)){
      const pr=P.map(i=>i>=0?(typeof r[i]==='number'?r[i]:parseFloat(String(r[i]||'').replace(/[^\d.,-]/g,'').replace(/\.(?=\d{3}\b)/g,'').replace(',','.'))||0):0);
      if(!pr.some(x=>x>0))continue;
      const cod=ic>=0?ncod(r[ic]):'',des=id>=0?ncod(r[id]):'';
      if(cod)byC.set(cod,pr);if(des)byD.set(des.replace(/^[A-Z]{1,3}\d{1,6}\s+/,''),pr);n++}
  }
  if(!n)throw new Error('No encontré precios en el inventario. Se necesitan las columnas Código, Descripción y Precio1…Precio4.');
  return {byC,byD,n};
}
async function loadInv(file){
  try{INV=parseInv(new Uint8Array(await file.arrayBuffer()));INV.name=file.name;INVERR='';PRK='';return true}
  catch(e){console.error(e);INVERR=e.message;return false}
}

/* inventario desde Supabase (tabla inventario, precio1..4); se lee en vivo con la sesión de la app, nunca se guarda en el código */
async function loadInvSupa(){
  const k=await sesionApp();if(!k)return false;
  const byC=new Map(),byD=new Map();let n=0,desde=0;
  for(;;){
    const r=await fetch(SUPA_U+'/rest/v1/inventario?select=codigo,descripcion,precio1,precio2,precio3,precio4&activo=eq.true&order=codigo',{headers:{apikey:SUPA_K,Authorization:'Bearer '+k,Range:desde+'-'+(desde+999),'Range-Unit':'items'}});
    if(!r.ok)throw new Error('Supabase inventario: '+r.status);
    const a=await r.json();
    for(const x of a){const pr=[x.precio1,x.precio2,x.precio3,x.precio4].map(v=>+v||0);if(!pr.some(v=>v>0))continue;
      const cod=ncod(x.codigo),des=ncod(x.descripcion);if(cod)byC.set(cod,pr);if(des)byD.set(des.replace(/^[A-Z]{1,3}\d{1,6}\s+/,''),pr);n++}
    if(a.length<1000)break;desde+=1000;
  }
  if(!n)throw new Error('El inventario de Supabase no trae precios.');
  INV={byC,byD,n,name:'inventario en Supabase'};INVERR='';PRK='';return true;
}
function listaDe(d){
  const t=String(d||'').trim(),m=t.match(/^([A-Za-z]{1,3}\d{1,6})\s+(.*)$/),cod=m?ncod(m[1]):'';
  return (cod&&INV.byC.get(cod))||INV.byD.get(ncod(m?m[2]:t))||null;
}
const ptier=(u,L)=>{const ok=[];L.forEach((p,i)=>{if(p>0){for(const x of [p,p/1.19,p/1.08,p/1.05]){if(Math.abs(u-x)<=Math.max(2,x*0.012)){ok.push(i+1);break}}}});return ok};
function precios(){
  const key=(INV?INV.name+INV.n:'')+'|'+M.rows.length+'|'+M.corte+'|'+LMAP.size+'|'+(UI.ar||'')+'|'+(UI.as||'');if(PRK===key&&PRR)return PRR;const own0=duenos();
  const T={1:0,2:0,3:0,4:0},lines=[],noInv=new Map(),cli=new Map(),vend=new Map(),sinU=[];let tot=0,sinMatch=0,sinProd=0,okN=0,vOk=0,vNo=0,vNoProd=0;
  for(const r of M.rows){
    if(!(r.n>0)||!(r.q>0)||/^S\d/i.test(r.d)||!pasaFiltro(r,own0))continue;               // sin devoluciones ni servicios (fletes, domicilios)
    const u=r.u>0?r.u:r.n/r.q,L=listaDe(r.d);tot++;
    const v=vend.get(r.v)||{v:r.v,1:0,2:0,3:0,4:0,0:0,x:0};vend.set(r.v,v);
    if(!L){sinProd++;vNoProd+=r.n;v.x+=r.n;const k=r.d.replace(/\s+/g,' ').trim().slice(0,60);const z=noInv.get(k)||{d:k,n:0,c:0};z.n+=r.n;z.c++;noInv.set(k,z);continue}
    const ok=ptier(u,L);
    if(!ok.length){sinMatch++;vNo+=r.n;v[0]+=r.n;lines.push({r,u,L,cerca:L.map((p,i)=>p>0?{i:i+1,d:Math.abs(u-p)/p}:null).filter(Boolean).sort((a,b)=>a.d-b.d)[0]});continue}
    const t=ok[0];okN++;vOk+=r.n;T[t]++;v[t]+=r.n;
    if(!anon(r.t)){const k=cid(r.t),c=cli.get(k)||{k,t:r.t,v:{1:0,2:0,3:0,4:0},v0:0,n:0,vend:new Set()};c.v[t]+=r.n;c.n++;c.vend.add(r.v);cli.set(k,c)}
  }
  for(const l of lines)if(!anon(l.r.t)){const k=cid(l.r.t),c=cli.get(k)||{k,t:l.r.t,v:{1:0,2:0,3:0,4:0},v0:0,n:0,vend:new Set()};c.v0+=l.r.n;cli.set(k,c)}
  const C=[...cli.values()].map(c=>{const e=Object.entries(c.v).sort((a,b)=>b[1]-a[1])[0];c.dom=e[1]>0?+e[0]:0;c.tot=sum(Object.values(c.v),x=>x)+c.v0;c.usa={1:c.v[1]>0,2:c.v[2]>0,3:c.v[3]>0,4:c.v[4]>0};return c});
  PRR={tot,okN,sinMatch,sinProd,vOk,vNo,vNoProd,lines:lines.sort((a,b)=>b.r.n-a.r.n),noInv:[...noInv.values()].sort((a,b)=>b.n-a.n),C,vend:[...vend.values()].sort((a,b)=>sum([1,2,3,4,0],k=>b[k])-sum([1,2,3,4,0],k=>a[k]))};
  PRK=key;return PRR;
}
function panelPrecios(){
  if(limitado())return '';
  const head=`<div class="card"><h3>💲 Precios que usan los clientes <small>(ventas del mes en curso contra el inventario)</small></h3>`;
  if(!INV)return head+`<p class="lee">${INVERR?'⚠️ '+esc(INVERR):'Cargando el inventario con los precios 1 a 4 desde Supabase… Si no aparece en unos segundos, vuelva a abrir el tablero desde la app Johnson.'}</p></div>`;
  if(!M.rows.some(r=>r.u>0))return head+`<p class="lee">⚠️ La hoja «ejecucion» no trae la columna <b>Valor Unit</b>; sin ella no se puede saber el precio de cada venta.</p></div>`;
  const P=precios(),C=P.C,ids=C.filter(c=>c.dom>0),n1=ids.filter(c=>c.dom===1),n2=ids.filter(c=>c.dom===2),n3=ids.filter(c=>c.dom===3),n4=ids.filter(c=>c.dom===4),n34=n3.concat(n4),ning=C.filter(c=>c.dom===0);
  const val=(a,k)=>sum(a,c=>k?c.v[k]:c.v[1]+c.v[2]+c.v[3]+c.v[4]),tg=sum(P.vend,v=>v[1]+v[2]+v[3]+v[4]);
  const card=(k,t,a,col)=>`<button class="${UI.pr===k?'on':''}" style="--c:${col}" data-pr="${k}"><span><i>💲</i>${t}</span><b>${a.length.toLocaleString('es-CO')}</b><small>${short(sum(a,c=>c.v[1]+c.v[2]+c.v[3]+c.v[4]))} · clientes</small></button>`;
  const usan=k=>C.filter(c=>c.usa[k]).length;
  let h=head+`<p class="lee">Se cruzaron <b>${P.tot.toLocaleString('es-CO')}</b> líneas de venta de ${MESX[ym(M.corte)%12]} con el inventario (<b>${INV.n.toLocaleString('es-CO')}</b> productos, archivo «${esc(INV.name)}»). El precio de cada venta es el «Valor Unit» comparado con los precios 1 a 4 del producto. Cada cliente se ubica en el precio donde más compró en el mes.</p>
  <div class="est">${card('1','Precio 1',n1,'#2a78d6')}${card('2','Precio 2',n2,'#1baf7a')}${card('34','Precios 3 y 4',n34,'#eb6834')}${card('0','Sin coincidencia',ning,'#d03b3b')}</div>
  <div class="sc"><table><tr><th>Precio</th><th>Clientes (su precio principal)</th><th>Clientes que lo usaron alguna vez</th><th>Venta del mes</th><th>% de la venta</th></tr>
  ${[1,2,3,4].map(k=>{const a=ids.filter(c=>c.dom===k),vv=C.reduce((s,c)=>s+c.v[k],0);return `<tr><td><b>Precio ${k}</b></td><td>${a.length.toLocaleString('es-CO')}</td><td>${usan(k).toLocaleString('es-CO')}</td><td>${money(vv)}</td><td>${pct(tg?vv/tg:0)}</td></tr>`}).join('')}</table></div>
  <p class="nota">Un cliente puede comprar con varios precios; aquí se cuenta una vez en el precio donde más compró y, en la segunda columna, en todos los que usó. Si dos precios del inventario son iguales, la venta se asigna al más bajo. «Sin coincidencia» = clientes cuya compra del mes no coincide con ningún precio de lista.</p>`;
  if(UI.pr){
    const g={'1':n1,'2':n2,'34':n34,'0':ning}[UI.pr]||[],ord=[...g].sort((a,b)=>b.tot-a.tot).slice(0,60);
    h+=`<h4>${{'1':'Clientes con Precio 1','2':'Clientes con Precio 2','34':'Clientes con Precios 3 y 4','0':'Clientes sin coincidencia de precio'}[UI.pr]} <small>(${g.length.toLocaleString('es-CO')}${g.length>60?' · los 60 que más compraron':''})</small></h4>
    <div class="sc"><table><tr><th>Cliente</th><th>Precio principal</th><th>P1</th><th>P2</th><th>P3</th><th>P4</th><th>Sin coincidencia</th><th>Vendedor</th>${CONT?'<th>Contacto</th>':''}</tr>${ord.map(c=>`<tr><td>${enlaceC({...c,est:'x'})}</td><td>${c.dom?'Precio '+c.dom:'—'}</td><td>${money(c.v[1])}</td><td>${money(c.v[2])}</td><td>${money(c.v[3])}</td><td>${money(c.v[4])}</td><td>${money(c.v0)}</td><td>${esc(nit([...c.vend].join(', '),36))}</td>${CONT?'<td>'+contactoCel(c)+'</td>':''}</tr>`).join('')||'<tr><td colspan="9">Sin clientes.</td></tr>'}</table></div>`;
  }
  h+=`<h4>Por vendedor <small>(venta del mes por precio usado)</small></h4><div class="sc"><table><tr><th>Vendedor</th><th>Precio 1</th><th>Precio 2</th><th>Precio 3</th><th>Precio 4</th><th>Sin coincidencia</th><th>Producto sin precio en inventario</th></tr>${P.vend.slice(0,25).map(v=>`<tr><td>${esc(nit(v.v,36))}</td><td>${money(v[1])}</td><td>${money(v[2])}</td><td>${money(v[3])}</td><td>${money(v[4])}</td><td${v[0]>0?' style="color:#d03b3b"':''}>${money(v[0])}</td><td>${money(v.x)}</td></tr>`).join('')}</table></div></div>`;
  // alerta
  const al=P.lines;
  h+=`<div class="card ${al.length?'warn':''}"><h3>🚨 Alerta: ventas con un precio que no coincide con ninguna lista <small>(${al.length.toLocaleString('es-CO')} líneas · ${short(P.vNo)})</small></h3>${al.length?`<p class="lee">En estas ventas el valor unitario facturado <b>no es igual al Precio 1, 2, 3 ni 4</b> del inventario. Puede ser un precio digitado a mano, un descuento aplicado al precio o un inventario desactualizado. Revíselas (las 40 de mayor valor):</p>
  <div class="sc"><table><tr><th>Fecha</th><th>Factura</th><th>Cliente</th><th>Vendedor</th><th>Producto</th><th>Cant.</th><th>Precio facturado</th><th>Lista P1</th><th>P2</th><th>P3</th><th>P4</th><th>Más cercano</th></tr>${al.slice(0,40).map(x=>`<tr><td>${dlabel(x.r.f)}</td><td>${esc(x.r.doc||'')}</td><td>${esc(nit(x.r.t,28))}</td><td>${esc(nit(x.r.v,22))}</td><td>${esc(nit(x.r.d,34))}</td><td>${x.r.q}</td><td><b>${money(x.u)}</b></td>${x.L.map(p=>`<td>${p>0?money(p):'—'}</td>`).join('')}<td>${x.cerca?'P'+x.cerca.i+' ('+(x.cerca.d*100).toFixed(1).replace('.',',')+'% de diferencia)':'—'}</td></tr>`).join('')}</table></div><button data-csv-pr>Exportar todas las alertas</button>`:'<p>✓ Todas las ventas del mes coinciden con alguno de los cuatro precios del inventario.</p>'}
  ${P.noInv.length?`<h4>Productos vendidos que no están en el inventario <small>(${P.sinProd.toLocaleString('es-CO')} líneas · ${short(P.vNoProd)})</small></h4><div class="sc"><table><tr><th>Producto</th><th>Líneas</th><th>Venta</th></tr>${P.noInv.slice(0,12).map(x=>`<tr><td>${esc(x.d)}</td><td>${x.c}</td><td>${money(x.n)}</td></tr>`).join('')}</table></div>`:''}</div>`;
  return h;
}
document.addEventListener('click',e=>{
  const b=e.target.closest('[data-pr]');
  if(b){UI.pr=UI.pr===b.dataset.pr?'':b.dataset.pr;render(true);return}
  if(e.target.closest('[data-csv-pr]')&&INV){const P=precios();csv('alerta-precios.csv',[['Fecha','Factura','Cliente','Vendedor','Producto','Cantidad','Precio facturado','Precio 1','Precio 2','Precio 3','Precio 4'],...P.lines.map(x=>[fecha(x.r.f),x.r.doc,x.r.t,x.r.v,x.r.d,x.r.q,Math.round(x.u),...x.L.map(p=>Math.round(p))])])}
});
function vPrecios(){return panelPrecios()||'<div class="card"><p>Este informe es solo para Coordinación.</p></div>'}
function vCartera(){
  if(!HS)return sinHist();
  const todos=cartera(['ce']),a=cartera(),sinMes=cartera(['fm']),sv=riesgo(todos).concat(todos.filter(c=>c.est==='Perdido')).filter(c=>c.sinVend);
  const porEst=CEST.map(([e])=>({n:e,v:sum(todos.filter(c=>c.est===e),c=>c.prom),c:CCOL[e],f:'ce:'+e}));
  const top=[...a].sort((x,y)=>y.total-x.total).slice(0,12),mx=Math.max(...top.map(c=>c.total),1);
  return `${fuente()}${explicaEstados()}${tarjetas2(todos)}<p class="lee" style="margin:8px 0"><button data-xl>⬇ Descargar en Excel</button> la base con el filtro actual: <b>${esc(descFiltro())}</b> · ${tablaClientes().length.toLocaleString('es-CO')} clientes${CONT?' · incluye teléfono, dirección y ciudad':''}</p>${panelAsesor()}
  <div class="card lect" style="--c:${CCOL[UI.ce]||'#0f6b52'}"><h3>Lectura · ${UI.ce?cesTxt():'todos los clientes'}</h3>${lecturaCartera(a,todos)}</div>
  ${listaFiltrada(a)}
  <div class="grid2"><div class="card"><h3>Compra mensual por estado</h3>${dona(porEst,'al mes','Estado')}</div>
  <div class="card"><h3>Los 12 que más han comprado</h3>${top.map(c=>`<div class="row hb clic" data-cli="${esc(c.k)}" data-tip="${esc(c.t)}|${money(c.total)} en el año|${c.est}"><span>${esc(nit(c.t,30))}</span><div class="bar"><i style="width:${c.total/mx*100}%;background:${CCOL[c.est]}"></i></div><em>${short(c.total)}</em></div>`).join('')}</div></div>
  <div class="card"><h3>Mapa de clientes</h3>${mapaClientes(a)}</div>
  <div class="card"><h3>¿Quién compra cada mes? <span class="seg"><button data-met="c" class="${UI.met!=='v'?'on':''}">Clientes</button> <button data-met="v" class="${UI.met==='v'?'on':''}">Venta</button></span></h3>${apiladas(sinMes,UI.met||'c')}</div>
  ${productos(a)}
  ${lecturaMes(sinMes)}
  ${sv.length&&!UI.ce?`<div class="card warn"><b>${sv.length} clientes en riesgo o perdidos fueron atendidos por alguien que no registra ventas este mes</b> (${short(sum(sv,c=>c.prom))} de compra mensual). <button data-csin>Ver y reasignar</button></div>`:''}
  ${analisisCartera(a)}
  ${historiaClientes(todos)}${reactivacion()}`;
}
const chips=(lista,vacio)=>`<div class="pills"><button data-chip="" class="${UI.ce?'':'on'}">${vacio}</button>${lista.map(e=>`<button data-chip="${e}" style="--c:${CCOL[e]}" class="${cesSel().includes(e)?'on':''}"><s style="background:${CCOL[e]}"></s>${e}</button>`).join('')}</div>`;
const FG={anio:'Año',mes:'Mes',sem:'Semana',dia:'Día'};
function serieCliente(c,g){
  const rs=c.rows.filter(r=>r.f<=M.corte),ag=(kf,lab,keys)=>{const m=new Map(keys.map(k=>[k,{lab:lab(k),n:0,q:0,docs:new Set()}]));
    rs.forEach(r=>{const x=m.get(kf(r.f));if(!x)return;x.n+=r.n;x.q+=r.q;if(r.n>0)x.docs.add((r.doc||'')+'#'+r.f)});
    const out=[...m.entries()].map(([k,x])=>({lab:x.lab,full:fecha(k),n:Math.round(x.n),q:x.q,c:x.docs.size}));out.kf=kf;out.keys=keys;return out};
  const yr=f=>new Date(Math.round((f-25569)*864e5)).getUTCFullYear();
  if(g==='anio'){const y0=Math.min(...rs.map(r=>yr(r.f)),yr(M.corte)),y1=yr(M.corte);return ag(f=>yr(f),y=>String(y),Array.from({length:y1-y0+1},(_,i)=>y0+i))}
  const ok=UI.fo||0;
  if(g==='sem'){const ini=f=>{const n=Math.floor(f);return n-((new Date((n-25569)*864e5).getUTCDay()+6)%7)},w1=ini(M.corte)-7*26*ok;return ag(f=>ini(f),w=>'Sem '+dlabel(w),Array.from({length:26},(_,i)=>w1-7*(25-i)))}
  if(g==='dia'){const d1=Math.floor(M.corte)-45*ok;return ag(f=>Math.floor(f),d=>dlabel(d),Array.from({length:45},(_,i)=>d1-44+i))}
  const yS=UI.fy||yr(M.corte);
  const kM=Array.from({length:12},(_,i)=>yS*12+i);
  if(yS===yr(M.corte)){const o=c.mm.map((m,i)=>({lab:MES[i],full:MES[i],n:m.n,q:m.q,c:m.c,mi:i}));o.kf=f=>ym(f);o.keys=kM;return o}
  const o=ag(f=>ym(f),k=>MES[k%12],kM).map((x,i)=>({...x,mi:i}));o.kf=f=>ym(f);o.keys=kM;return o;
}
function graficasCliente(c){
  const g=UI.fg||'mes',ser=serieCliente(c,g);
  const bar1=(t,val,fmt,col)=>{const d=ser.map(val),n=d.length,bw=Math.max(g==='mes'||g==='anio'?35:22,420/n),W=bw*n,H=170,B=22,top=Math.max(...d,1)*1.18,k=Math.max(1,Math.ceil(30/bw)),fs=n>20?9:11;
    return `<div class="card"><h3>${t}</h3><div class="sc"><svg viewBox="0 0 ${W} ${H}" style="min-width:${Math.min(W,900)}px;width:100%" role="img" aria-label="${t}">${d.map((v,i)=>{const h=Math.max(v,0)/top*(H-B),lb=ser[i].lab;return `<rect ${g==='mes'?`data-fmes="${i}" style="cursor:pointer;${UI.fmes===i?'stroke:#222;stroke-width:2':''}"`:''} x="${i*bw+2}" y="${H-B-h}" width="${bw-4}" height="${h}" rx="2" fill="${col}"><title>${esc(lb)}: ${v?fmt(v):'—'}</title></rect>${v&&(n<=20||h>14)?`<text style="font-size:${fs}px" x="${i*bw+bw/2}" y="${H-B-h-3}" text-anchor="middle">${fmt(v)}</text>`:''}${i%k===0||n<=12?`<text style="font-size:${fs}px" x="${i*bw+bw/2}" y="${H-6}" text-anchor="middle">${esc(lb.replace('Sem ',''))}</text>`:''}`}).join('')}</svg></div></div>`};
  if(UI.fok!==c.k){UI.fok=c.k;UI.fo=0;UI.fmes=null;UI.fy=0}
  const prim=Math.floor(Math.min(...c.rows.map(r=>r.f),M.corte)),tam=g==='sem'?182:45,maxK=Math.max(0,Math.ceil((Math.floor(M.corte)-prim+1)/tam)-1);if((UI.fo||0)>maxK)UI.fo=maxK;
  const fo=UI.fo||0,ft=g==='anio'?'cada año':g==='mes'?'cada mes':g==='sem'?'cada semana':'cada día';
  const rango=(g==='sem'||g==='dia')?`<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-top:6px"><button data-fo="1" ${fo>=maxK?'disabled':''}>‹ Lote anterior</button><input type="range" id="fosl" min="0" max="${maxK}" value="${maxK-fo}" style="flex:1;min-width:140px" ${maxK?'':'disabled'} aria-label="Línea del tiempo"><button data-fo="-1" ${fo<=0?'disabled':''}>Lote siguiente ›</button></div><p class="lee"><b>${ser[0].full}</b> al <b>${ser[ser.length-1].full}</b> · lote ${maxK-fo+1} de ${maxK+1} (${g==='sem'?'26 semanas':'45 días'} cada uno). Mueva la línea del tiempo para ir atrás en la historia del cliente.</p>`:'';
  const ys=[...new Set(c.rows.map(r=>new Date(Math.round((r.f-25569)*864e5)).getUTCFullYear()).concat([new Date(Math.round((M.corte-25569)*864e5)).getUTCFullYear()]))].sort(),yAct=UI.fy||ys[ys.length-1];
  const chipsMes=g==='mes'?`<div style="margin-top:8px"><span class="seg">${ys.map(y=>`<button data-fy="${y}" class="${yAct===y?'on':''}">${y}</button>`).join(' ')}</span></div><div style="display:flex;flex-wrap:wrap;gap:6px;margin:8px 0">${MES.map((m,i)=>`<button data-fmes="${i}" style="padding:6px 10px;border-radius:10px;border:1px solid #0a5d44;background:${UI.fmes===i?'#0a5d44':'#fff'};color:${UI.fmes===i?'#fff':'#0a5d44'}">${m}</button>`).join('')}${UI.fmes!=null?'<button data-fmes="x">✕ Quitar mes</button>':''}</div><p class="lee">Toque un mes (aquí o en la barra) para ver ese mes desglosado por semanas y por días.</p>`:'';
  return `<div class="card"><h3>Ver las compras por <span class="seg">${Object.entries(FG).map(([k,v])=>`<button data-fg="${k}" class="${g===k?'on':''}">${v}</button>`).join(' ')}</span></h3><p class="lee">${g==='mes'?'Meses del año elegido.':g==='anio'?'Todos los años del histórico.':g==='sem'?'Semanas de lunes a domingo; la etiqueta es el lunes de la semana.':'Día por día, para ver los huecos entre compras.'}</p>${rango}${chipsMes}</div>
  <div class="grid2">${bar1('Cuánto compró '+ft+' (millones)',x=>x.n,v=>(v/1e6).toLocaleString('es-CO',{maximumFractionDigits:1}),'#2a78d6')}${bar1('Cuántas veces compró '+ft,x=>x.c,v=>v,'#1baf7a')}</div>${g==='mes'?detalleMes(c,yAct):''}`;
}
function detalleMes(c,y){
  const m=UI.fmes;if(m==null||m==='x')return '';
  const ser=g=>0,ini=f=>{const n=Math.floor(f);return n-((new Date((n-25569)*864e5).getUTCDay()+6)%7)},a0=Date.UTC(y,m,1)/864e5+25569,a1=Math.min(Date.UTC(y,m+1,0)/864e5+25569,Math.floor(M.corte));
  if(a0>M.corte)return `<div class="card"><h3>${MES[m]} ${y}</h3><p>Ese mes aún no ha ocurrido.</p></div>`;
  const rs=c.rows.filter(r=>r.f>=a0&&r.f<a1+1),mk=(keys,kf,lab)=>{const mp=new Map(keys.map(k=>[k,{lab:lab(k),full:fecha(k),n:0,q:0,docs:new Set()}]));rs.forEach(r=>{const x=mp.get(kf(r.f));if(!x)return;x.n+=r.n;x.q+=r.q;if(r.n>0)x.docs.add((r.doc||'')+'#'+r.f)});return [...mp.values()].map(x=>({lab:x.lab,full:x.full,n:Math.round(x.n),q:x.q,c:x.docs.size}))};
  const dkeys=Array.from({length:a1-Math.floor(a0)+1},(_,i)=>Math.floor(a0)+i),wkeys=[...new Set(dkeys.map(ini))];
  const dias=mk(dkeys,f=>Math.floor(f),d=>dlabel(d)),sems=mk(wkeys,ini,w=>'Sem '+dlabel(Math.max(w,Math.floor(a0))));
  const tot=sum(dias,x=>x.n),nc=sum(dias,x=>x.c),mx=Math.max(...dias.map(x=>x.n),1),ms=Math.max(...sems.map(x=>x.n),1);
  const bars=(sr,t,val,fmt,col)=>{const d=sr.map(val),n=d.length,bw=Math.max(n>12?20:40,420/n),W=bw*n,H=150,B=20,top=Math.max(...d,1)*1.18,k=Math.max(1,Math.ceil(28/bw));return `<div class="card"><h3>${t}</h3><div class="sc"><svg viewBox="0 0 ${W} ${H}" style="min-width:${Math.min(W,900)}px;width:100%">${d.map((v,i)=>{const h=Math.max(v,0)/top*(H-B);return `<rect x="${i*bw+2}" y="${H-B-h}" width="${bw-4}" height="${h}" rx="2" fill="${col}"><title>${esc(sr[i].lab)}: ${v?fmt(v):'—'}</title></rect>${v&&(n<=16||h>14)?`<text style="font-size:${n>16?9:11}px" x="${i*bw+bw/2}" y="${H-B-h-3}" text-anchor="middle">${fmt(v)}</text>`:''}${i%k===0?`<text style="font-size:${n>16?9:11}px" x="${i*bw+bw/2}" y="${H-5}" text-anchor="middle">${esc(sr[i].lab.replace('Sem ',''))}</text>`:''}`}).join('')}</svg></div></div>`};
  const mm=v=>(v/1e6).toLocaleString('es-CO',{maximumFractionDigits:1});
  return `<div class="card sel"><h3>📅 ${MES[m]} ${y} desglosado <button data-fmes="x">✕ Quitar mes</button></h3><div class="kpis">${kpi('Comprado en el mes',short(tot),money(tot))}${kpi('Compras',nc,'facturas con venta')}${kpi('Días con compra',dias.filter(x=>x.c).length,'de '+dias.length+' días')}${kpi('Ticket promedio',nc?short(tot/nc):'—','por compra')}</div></div>
  <div class="grid2">${bars(sems,'Por semana (millones)',x=>x.n,mm,'#2a78d6')}${bars(dias,'Por día (millones)',x=>x.n,mm,'#1baf7a')}</div>
  <div class="grid2"><div class="card"><h3>Semanas del mes</h3><div class="sc"><table class="mx"><tr><th>Semana</th><th>Comprado</th><th></th><th>Compras</th><th>Ticket</th></tr>${sems.map(x=>`<tr><td>${esc(x.lab)}</td><td>${money(x.n)}</td><td style="width:35%">${bar(x.n/ms,[0,'n'])}</td><td>${x.c}</td><td>${x.c?short(x.n/x.c):'—'}</td></tr>`).join('')}</table></div></div>
  <div class="card"><h3>Días con compra</h3><div class="sc"><table class="mx"><tr><th>Día</th><th>Comprado</th><th></th><th>Compras</th><th>Unidades</th></tr>${dias.filter(x=>x.n||x.c).map(x=>`<tr><td>${esc(x.full)}</td><td>${money(x.n)}</td><td style="width:35%">${bar(x.n/mx,[0,'n'])}</td><td>${x.c}</td><td>${Math.round(x.q).toLocaleString('es-CO')}</td></tr>`).join('')||'<tr><td colspan="5">Sin compras en este mes.</td></tr>'}</table></div></div></div>`;
}
function tablaPeriodo(c){
  const g=UI.fg||'mes',ser=serieCliente(c,g),mx=Math.max(...ser.map(m=>m.n),1),rows=g==='dia'?ser.filter(m=>m.n||m.c).reverse():(g==='sem'?ser.slice().reverse():ser);
  return `<h3>Comportamiento ${g==='anio'?'año a año':g==='mes'?'mes a mes':g==='sem'?'semana a semana':'día a día'}${g==='dia'?' <small>(solo días con compra del lote)</small>':''}</h3><div class="sc"><table class="mx"><tr><th>${FG[g]}</th><th>Comprado</th><th></th><th>Compras</th><th>Unidades</th><th>Ticket</th></tr>${rows.length?rows.map(m=>`<tr><td>${esc(m.lab)}</td><td>${money(m.n)}</td><td style="width:40%">${bar(m.n/mx,[0,'n'])}</td><td>${m.c}</td><td>${Math.round(m.q).toLocaleString('es-CO')}</td><td>${m.c?short(m.n/m.c):'—'}</td></tr>`).join(''):'<tr><td colspan="6">Sin compras en este período.</td></tr>'}</table></div>`;
}

/* ===== v60: contactos de clientes (teléfono, dirección, ciudad) desde el archivo «listado contactos clientes» de la carpeta de Drive ===== */
let CONT=null,CONTERR='';
const idDe=v=>{const m=String(v||'').match(/\d{3,}/);return m?m[0]:''};
function telsDe(v){
  return String(v==null?'':v).split(/[\/,;]|\s-\s|\s{2,}/).map(x=>x.replace(/\D/g,'')).filter(x=>x.length>=7&&x.length<=12&&!/^0+$/.test(x)).filter((x,i,a)=>a.indexOf(x)===i);
}
function parseContactos(buf){
  const wb=XLSX.read(buf,{type:'array',cellFormula:false,cellHTML:false}),m=new Map();let n=0;
  for(const name of wb.SheetNames){
    const a=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null});
    let hi=-1,H=[];for(let i=0;i<Math.min(a.length,12);i++){const h=(a[i]||[]).map(x=>String(x||'').trim().toLowerCase());if(h.some(x=>x.startsWith('identific'))&&h.some(x=>x.startsWith('nombre'))){hi=i;H=h;break}}
    if(hi<0)continue;
    const c=p=>H.findIndex(x=>x.startsWith(p)),ci={n:c('nombre'),id:c('identific'),dir:c('direcc'),tel:c('tel'),ciu:c('ciudad'),c1:c('clasificacion1'),c2:c('clasificacion2')};
    for(const r of a.slice(hi+1)){
      const k=idDe(r[ci.id]);if(!k)continue;
      const o={n:String(r[ci.n]||'').replace(/^"+|"+$/g,'').trim(),dir:String(r[ci.dir]??'').trim(),tels:telsDe(r[ci.tel]),ciu:String(r[ci.ciu]??'').trim(),c1:ci.c1>=0?String(r[ci.c1]??'').trim():'',c2:ci.c2>=0?String(r[ci.c2]??'').trim():''};
      const p=m.get(k);if(p){if(!p.tels.length)p.tels=o.tels;if(!p.dir)p.dir=o.dir;if(!p.ciu)p.ciu=o.ciu;continue}
      m.set(k,o);n++;
    }
  }
  if(!n)throw new Error('No encontré contactos. Se necesitan las columnas Nombre, Identificacion, Dirección, Teléfonos y Ciudad.');
  return {m,n,conTel:[...m.values()].filter(x=>x.tels.length).length};
}
async function loadContactos(file){
  try{CONT=parseContactos(new Uint8Array(await file.arrayBuffer()));CONT.name=file.name;CONTERR='';return true}
  catch(e){console.error(e);CONTERR=e.message;return false}
}
const ctc=c=>CONT?CONT.m.get(idDe(c&&c.k!=null?c.k:c))||null:null;
const esMovil=t=>/^3\d{9}$/.test(t);
const waTel=t=>'https://wa.me/57'+t;
const telFmt=t=>t.length===10?t.replace(/(\d{3})(\d{3})(\d{4})/,'$1 $2 $3'):t;
function telsHtml(x){
  if(!x||!x.tels.length)return '<span style="color:#8a8f98">sin teléfono</span>';
  return x.tels.map(t=>esMovil(t)?`<a target="_blank" rel="noopener" href="${waTel(t)}" title="Abrir WhatsApp" onclick="event.stopPropagation()">💬 ${telFmt(t)}</a>`:`<a href="tel:${t}" onclick="event.stopPropagation()">📞 ${telFmt(t)}</a>`).join(' · ');
}
const telsTxt=x=>x&&x.tels?x.tels.join(' / '):'';
function fichaContacto(c){
  if(!CONT)return CONTERR?`<div class="card warn">📇 <b>Contacto:</b> ${esc(CONTERR)}</div>`:'';
  const x=ctc(c);
  if(!x)return `<div class="card"><h3>📇 Datos de contacto</h3><p>Este cliente no aparece en el archivo «${esc(CONT.name)}».</p></div>`;
  return `<div class="card lect" style="--c:#2a78d6"><h3>📇 Datos de contacto</h3><p>📱 ${telsHtml(x)}</p><p>📍 ${x.dir&&x.dir!=='0'?esc(x.dir):'<span style="color:#8a8f98">sin dirección</span>'}${x.ciu?' · '+esc(x.ciu):''}</p>${x.c1||x.c2?`<p><small>${x.c1?'Clasificación: '+esc(x.c1):''}${x.c1&&x.c2?' · ':''}${x.c2?'Asesor asignado: '+esc(x.c2):''}</small></p>`:''}</div>`;
}
const contactoCel=c=>{const x=ctc(c);return x?`${telsHtml(x)}${x.ciu||x.dir?'<br><small>'+esc([x.dir&&x.dir!=='0'?x.dir:'',x.ciu].filter(Boolean).join(' · '))+'</small>':''}`:'<span style="color:#8a8f98">—</span>'};
function cobContactos(lista){
  if(!CONT)return '';
  const t=lista.length,con=lista.filter(c=>{const x=ctc(c);return x&&x.tels.length}).length;
  return `<p><small>📇 ${con.toLocaleString('es-CO')} de ${t.toLocaleString('es-CO')} clientes de esta lista tienen teléfono en el archivo de contactos.</small></p>`;
}

const paradaMapa=c=>{const x=ctc(c);if(!x)return '';const d=(x.dir&&x.dir!=='0'?x.dir:'').replace(/\s+/g,' ').trim();return d?d+', '+(x.ciu||'')+', Colombia':''};
const mapaUrl=q=>'https://www.google.com/maps/search/?api=1&query='+encodeURIComponent(q);
function paradasMarcadas(i){const p=(window.PLN||[])[i];if(!p)return [];return [...document.querySelectorAll('input[data-rt="'+i+'"]:checked')].map(b=>p.lista[+b.value]).filter(Boolean)}
document.addEventListener('click',e=>{
  const rd=e.target.closest('[data-rdia]');if(rd){const [id,f]=rd.dataset.rdia.split('|');UI.rd=UI.rd||{};UI.rd[id]=f;const bl=document.getElementById('rb-'+id);if(bl&&window.RBF&&window.RBF[id]){bl.innerHTML=window.RBF[id]()}else{const y=scrollY;render(true);scrollTo(0,y)}return}
  const rm=e.target.closest('[data-rmes]');
  if(rm){const p=(window.PLN||[])[+rm.dataset.rmes];if(!p)return;const rows=[['Fecha','Día','Orden','Cliente','Clasificación','Estado','Última compra','Compra al mes','Cartera','Por qué visitarlo','Teléfono','Dirección','Ciudad','Ver en mapa']];
    p.lotes.forEach(l=>l.lista.forEach((c,k)=>{const x=ctc(c)||{},q=paradaMapa(c);const f=p.info&&p.info.get(c.k);rows.push([l.f,diaTxt(l.f),k+1,c.t.replace(/^\d+\s*/,''),x.c1||'',estTxt(c),c.ult?fecha(c.ult):'',Math.round(c.prom||0),f&&f.d?Math.round(f.d.neto):'',f?f.motivos.join(' · ').replace(/[🟠🔴📉⏰🧾🤝📍]/gu,'').replace(/\s+/g,' ').trim():'',telsTxt(x),x.dir||'',x.ciu||'',q?mapaUrl(q):''])}));
    (p.sin||[]).forEach(c=>{const x=ctc(c)||{};rows.push(['SIN DIRECCIÓN','','',c.t.replace(/^\d+\s*/,''),x.c1||'',estTxt(c),c.ult?fecha(c.ult):'',Math.round(c.prom||0),'','',telsTxt(x),'',x.ciu||'',''])});
    xlsx('rutero-mes-'+p.titulo.toLowerCase().replace(/[^a-z0-9áéíóúñ]+/g,'-').slice(0,60)+'.xlsx',rows,'Rutero del mes');return}
  const r=e.target.closest('[data-ruta]');
  if(r){const i=+r.dataset.ruta,st=paradasMarcadas(i).map(x=>({n:x.c.t.replace(/^\d+\s*/,''),q:paradaMapa(x.c)})).filter(x=>x.q),box=document.getElementById('rta'+i);
    if(!st.length){box.innerHTML='<p class="lee">Marque al menos una parada con dirección.</p>';return}
    const tr=[];for(let a=0;a<st.length;a+=10)tr.push(st.slice(a,a+10));
    box.innerHTML='<p class="lee">Ruta en Google Maps, en el orden de la tabla ('+st.length+' paradas; Google admite 10 por ruta). Se abre desde su ubicación actual:</p>'+tr.map((g,k)=>{const dest=g[g.length-1].q,way=g.slice(0,-1).map(x=>x.q).join('|');
      return '<p><a class="btn" target="_blank" rel="noopener" href="https://www.google.com/maps/dir/?api=1&travelmode=driving&destination='+encodeURIComponent(dest)+(way?'&waypoints='+encodeURIComponent(way):'')+'">🗺 Ruta '+(tr.length>1?(k+1)+' (paradas '+(k*10+1)+'–'+(k*10+g.length)+')':'')+'</a></p>'}).join('')+'<ol class="lee">'+st.map(x=>'<li>'+esc(x.n)+' — <a target="_blank" rel="noopener" href="'+mapaUrl(x.q)+'">ver en mapa</a></li>').join('')+'</ol>';return}
  const xl=e.target.closest('[data-rxl]');
  if(xl){const i=+xl.dataset.rxl,p=(window.PLN||[])[i];if(!p)return;const sel=paradasMarcadas(i);
    xlsx('rutero-'+p.l.n.toLowerCase().replace(/[^a-z0-9áéíóúñ]+/g,'-')+'.xlsx',[['Orden','Cliente','Teléfono','Dirección','Ciudad','Por qué visitarlo','Compra al mes','Última visita','Ver en mapa'],...sel.map((x,k)=>{const c=ctc(x.c)||{},q=paradaMapa(x.c);return [k+1,x.c.t.replace(/^\d+\s*/,''),telsTxt(c),c.dir||'',c.ciu||'',x.motivos.join(' · ').replace(/[🟠🔴📉⏰🧾]/gu,'').replace(/\s+/g,' ').trim(),Math.round(x.c.prom||0),x.dv==null?'—':fecha(M.corte-x.dv),q?mapaUrl(q):'']})],'Rutero')}
});
function xlsx(name,rows,hoja){
  const ws=XLSX.utils.aoa_to_sheet(rows);
  ws['!cols']=rows[0].map((h,i)=>({wch:Math.min(42,Math.max(String(h).length+2,...rows.slice(1,300).map(r=>String(r[i]??'').length+1)))}));
  ws['!autofilter']={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:rows.length-1,c:rows[0].length-1}})};
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,String(hoja||'Datos').replace(/[\\\/\?\*\[\]:]/g,'').slice(0,31));
  XLSX.writeFile(wb,name);
}
function datosClientes(lista){
  const g=gestion(),ms=[...Array(nmes()).keys()];
  return [['Cliente','Identificación','Estado','Última compra','Días sin comprar','Teléfono','Dirección','Ciudad','Asesor que lo atendió (última compra)','Asesor asignado (contactos)','Clasificación (contactos)','Área actual','Compra mensual prom.','Total año','Compras','Meses con compra','Ticket promedio','Compra cada (días)',...ms.map(i=>'Valor '+MES[i]),...ms.map(i=>'Compras '+MES[i]),'Gestión','Nota'],
   ...lista.map(c=>{const x=ctc(c)||{};return [String(c.t).replace(/^\d+\s*/,''),String(c.k),c.est,fecha(c.ult),c.rec,telsTxt(x),x.dir&&x.dir!=='0'?x.dir:'',x.ciu||'',c.v,x.c2||'',x.c1||'',c.area||'',Math.round(c.prom),Math.round(c.total),c.nc,c.activos,Math.round(c.ticket),c.ciclo?Math.round(c.ciclo):'',...c.mm.map(m=>Math.round(m.n)),...c.mm.map(m=>m.c),g[c.k]?.e||'Pendiente',g[c.k]?.n||'']})];
}
const descFiltro=()=>[UI.ce&&'estado «'+cesTxt()+'»',UI.fv&&'atendía «'+UI.fv+'»',UI.ar&&'área «'+UI.ar+'»',UI.cq&&'búsqueda «'+UI.cq+'»'].filter(Boolean).join(', ')||'todos los clientes';
function contactosEnListas(){
  if(!CONT)return;
  document.querySelectorAll('#view td > a[data-cli], #view .mov > a[data-cli]').forEach(a=>{
    const p=a.parentElement;if(p.querySelector('.ctl,a[href^="https://wa.me"],a[href^="tel:"]'))return;
    const t=a.closest('table');if(t&&/Contacto|Teléfono/.test(t.rows[0]?t.rows[0].innerText:''))return;
    const x=ctc({k:a.dataset.cli});if(!x)return;
    const d=document.createElement('div');d.className='ctl';d.innerHTML='<small>'+telsHtml(x)+(x.dir&&x.dir!=='0'||x.ciu?'<br>📍 '+esc([x.dir&&x.dir!=='0'?x.dir:'',x.ciu].filter(Boolean).join(' · ')):'')+'</small>';
    a.after(d);
  });
}
function bajarClientes(){const l=tablaClientes();if(!l.length)return;const sl=cesSel(),nom=(UI.tab==='ccontacto'?'rutero-clientes-':'clientes-')+(sl.join('-')||'todos').toLowerCase().replace(/\s+/g,'-')+'.xlsx';
  if(sl.length>1)xlsxMulti(nom,[{hoja:'Selección completa',rows:datosClientes(l)},...sl.map(e=>({hoja:e,rows:datosClientes(l.filter(c=>c.est===e))})).filter(h=>h.rows.length>1)]);
  else xlsx(nom,datosClientes(l),sl[0]||'Clientes')}
document.addEventListener('click',e=>{if(e.target.closest('[data-xl]'))bajarClientes()});
const volver=c=>`<p><button data-cli="">‹ Volver a la lista</button> <span class="b" style="background:${CCOL[c.est]}22">${c.est}</span></p>${graficasCliente(c)}${fichaCliente(c)}`;
function carteraDe(c){
  if(!CAR)return `<div class="card warn">🧾 <b>Cartera:</b> todavía no se ha cargado el archivo de cartera, por eso no se puede cruzar este cliente.</div>`;
  const docs=cdocs(['ka','kv','ke','ks','kc','kn']).filter(d=>d.k===c.k),cl=cclientes(docs)[0];
  if(!cl)return `<div class="card lect" style="--c:#1baf7a"><h3>🧾 Cartera de este cliente</h3><p><b>✓ Sin saldo en cartera.</b> No aparece con facturas pendientes en el archivo de cartera.</p></div>`;
  const venc=sum(cl.docs.filter(d=>d.n>0&&d.dias>0),d=>d.n),est=cl.neto>0?(cl.dias>180?'Cartera vencida hace más de 180 días':cl.dias>0?'Tiene facturas vencidas':'Al día, con facturas por vencer'):'Saldo a favor del cliente';
  return `<h3 style="margin:18px 0 6px">🧾 Cartera de este cliente · <span style="color:${cl.neto>0&&cl.dias>0?'#d03b3b':'#0f6b52'}">${est}</span></h3>${cl.neto>0?`<p>${cl.compra?'<span class="b g">Sigue comprando</span> compró en los últimos 60 días: se puede cobrar en la próxima venta.':'<span class="b r">Dejó de comprar</span> lleva más de 60 días sin comprar y tiene deuda: priorice la gestión de cobro.'} Vencido: <b>${money(venc)}</b>.</p>`:''}${detalleCliente(cl)}`;
}
function vBuscar(){
  if(!HS)return sinHist();
  const sel=UI.cli&&clientes().find(c=>c.k===UI.cli);
  if(sel)return volver(sel)+carteraDe(sel);
  return `${fuente()}<div class="card"><h3>Buscar y filtrar clientes</h3><div class="filters">${buscador()}</div>${chips(CEST.map(e=>e[0]),'Todos')}<div class="filters">
  <select data-cf="cmm">${o('si','Compraron en',UI.cmm||'si')}${o('no','NO compraron en',UI.cmm)}</select>
  <select data-cf="fm">${o('','cualquier mes',UI.fm)}${[...Array(nmes()).keys()].map(i=>o(i,MES[i],UI.fm)).join('')}</select>
  <select data-cf="cf">${o('','Cualquier frecuencia',UI.cf)}${Object.entries(FREQ).map(([k,x])=>o(k,x[0],UI.cf)).join('')}</select>
  <select data-cf="cv">${Object.entries(METRICA).map(([k,x])=>o(k,x[0],UI.cv||'n')).join('')}</select>
  <button data-clim>Limpiar</button><button data-csv>Exportar lista</button></div><small>Toque un cliente para ver su ficha con gráficas. Toque un encabezado para ordenar.</small><div id="ctab">${filasClientes()}</div></div>`;
}
function vContacto(){
  if(!HS)return sinHist();
  const sel=UI.cli&&clientes().find(c=>c.k===UI.cli);
  if(sel)return volver(sel);
  const cl=seguimientoClientes(scope()),base=cartera(['ce']).filter(c=>REC.includes(c.est)&&(!UI.csin||c.sinVend)),a=base.filter(estOk);
  const top=a.slice(0,10),mx=Math.max(...top.map(c=>c.prom),1),g=gestion(),hechos=base.filter(c=>g[c.k]?.e&&g[c.k].e!=='Pendiente').length;
  return `<div class="hero">${kpi('Por recuperar',base.length.toLocaleString('es-CO')+' clientes',short(sum(base,c=>c.prom))+' de compra mensual','r')}${kpi('Ya gestionados',hechos.toLocaleString('es-CO'),pct(hechos/(base.length||1))+' de la lista (en este computador)')}${kpi('Los 10 primeros valen',short(sum(top,c=>c.prom)),'al mes: empiece por ellos','y')}</div>
  ${panelAsesor()}<div class="card"><h3>Prioridad de llamada <small>(toque uno para abrirlo)</small></h3>${chips(REC,'Todos')}${top.map(c=>`<div class="row hb clic" data-cli="${esc(c.k)}" data-tip="${esc(c.t)}|${c.est}|${money(c.prom)} al mes|${c.rec} días sin comprar|${esc(c.v)}"><span>${esc(nit(c.t,30))}</span><div class="bar"><i style="width:${c.prom/mx*100}%;background:${CCOL[c.est]}"></i></div><em>${short(c.prom)}</em></div>`).join('')}</div>
  <div class="card"><h3>Lista de gestión</h3>${cobContactos(base)}<div class="filters">${buscador()}<button data-csin>${UI.csin?'Ver todos':'Solo sin vendedor activo'}</button><button data-clim>Limpiar</button><button data-csv>Exportar lista</button><button data-xl>⬇ Descargar en Excel (para rutero)</button></div><div id="ctab">${filasClientes()}</div></div>
  <div class="card"><h3>Compraron este mes y llevan más de 3 días hábiles sin volver</h3>${cl.length?`<div class="sc"><table><tr><th>Cliente</th><th>Compró en el mes</th><th>Última compra</th><th>Lo atendió</th></tr>${cl.map(c=>`<tr><td>${esc(c.k)}</td><td>${money(c.n)}</td><td>${dlabel(c.u)}</td><td>${esc(c.v)}</td></tr>`).join('')}</table></div>`:'<p>No hay clientes en esta condición.</p>'}</div>`;
}

/* ===== v51: ventas de un día específico ===== */
const sDeIso=i=>{const [y,m,d]=i.split('-').map(Number);return Date.UTC(y,m-1,d)/864e5+25569},isoDe=s=>new Date(Math.round((s-25569)*864e5)).toISOString().slice(0,10);
const DSEMF=['domingo','lunes','martes','miércoles','jueves','viernes','sábado'];
function resumenDia(f,rs){
  const x=rs.filter(r=>r.f===f&&!anon(r.t)),y=rs.filter(r=>r.f===f&&anon(r.t));
  const venta=sum(x.concat(y),r=>r.n),docs=new Set(x.concat(y).filter(r=>r.n>0).map(r=>r.doc||r.t));
  return {f,venta,x,y,docs:docs.size,cli:new Set(x.filter(r=>r.n>0).map(r=>cid(r.t))).size,fin:sum(y,r=>r.n)};
}
function vDia(){
  if(!HS)return sinHist();
  if(limitado())return `<div class="card"><h3>🗓️ Buscar un día</h3><p>Esta consulta está disponible para Coordinación.</p></div>`;
  const own0=duenos(),rs=todas(true).filter(r=>pasaFiltro(r,own0)),minF=rs.reduce((m,r)=>r.f<m?r.f:m,Infinity),f=Math.min(Math.max(UI.dia?sDeIso(UI.dia):M.corte,minF),M.corte),iso=isoDe(f),d=resumenDia(f,rs);
  const sem=resumenDia(f-7,rs),an=resumenDia(serialMas(f,-1),rs),fw=new Date(Math.round((f-25569)*864e5)).getUTCDay();
  const grp=(arr,fk,top=10)=>{const m=new Map();for(const r of arr){if(r.n<=0)continue;const k=fk(r);m.set(k,(m.get(k)||0)+r.n)}return [...m].sort((a,b)=>b[1]-a[1]).slice(0,top)};
  const own=duenos(),todos=d.x.concat(d.y);
  const tabla=(t,a,col)=>`<div class="card"><h3>${t}</h3>${a.length?`<div class="sc"><table><tr><th>${col}</th><th>Venta</th></tr>${a.map(([k,v])=>`<tr><td>${esc(nit(k,44))}</td><td>${money(v)}</td></tr>`).join('')}</table></div>`:'<p>Sin ventas.</p>'}</div>`;
  const cmp=(a,t)=>a.venta>0?`${t}: <b>${money(a.venta)}</b> (${flecha(d.venta/a.venta-1)})`:`${t}: sin ventas`;
  const dev=sum(todos.filter(r=>r.n<0),r=>r.n);
  return `${fuente()}<div class="card"><h3>🗓️ Buscar un día específico de ventas</h3>
  <p><label>Fecha <input id="dia_f" type="date" value="${iso}" min="${isoDe(minF)}" max="${isoDe(M.corte)}"></label> <button data-dia="-1">◀ Día anterior</button> <button data-dia="1">Día siguiente ▶</button> <button data-dia="0">Último día con datos</button></p>
  <p class="lee"><b>${DSEMF[fw]} ${fecha(f)}</b>: ${d.venta?`vendimos <b>${money(d.venta)}</b> en <b>${d.docs.toLocaleString('es-CO')}</b> facturas a <b>${d.cli.toLocaleString('es-CO')}</b> clientes identificados${d.fin?` (más ${money(d.fin)} de consumidor final)`:''}${dev<0?`; devoluciones/notas: ${money(dev)}`:''}.`:'no hay ventas registradas ese día (domingo, festivo o sin datos).'}
  <br>${cmp(sem,'El mismo día de la semana anterior ('+fecha(f-7)+')')} · ${cmp(an,'Misma fecha del año anterior')}.</p></div>
  <div class="grid2">${tabla('Por vendedor',grp(todos,r=>r.v),'Vendedor')}${tabla('Por área',grp(todos,r=>own.get(r.v)?.a||'Sin área'),'Área')}</div>
  <div class="grid2">${tabla('Clientes que más compraron',grp(d.x,r=>r.t),'Cliente')}${tabla('Productos más vendidos',grp(todos,r=>r.d),'Producto')}</div>`;
}
document.addEventListener('change',e=>{if(e.target.id==='dia_f'&&e.target.value){UI.dia=e.target.value;render(true)}});
document.addEventListener('click',e=>{const t=e.target.closest('[data-dia]');if(!t)return;const v=+t.dataset.dia,cur=UI.dia?sDeIso(UI.dia):M.corte;UI.dia=v?isoDe(Math.min(Math.max(cur+v,0),M.corte)):'';render(true)});
function vVentas(){
  if(!HS)return sinHist();
  const data=porMes(),a=cartera(['fm']),f=cartera();
  if(hayCli())data.forEach(d=>{d.n=sum(a,c=>c.mm[d.k%12]?.n||0);d.dia=d.n/(d.dh||1)});
  return `${fuente()}<div class="grid2">${barrasMes(data,'n','Venta por mes')}${barrasMes(data,'dia','Venta por día hábil (comparación justa)')}</div>
  <div class="card"><h3>Venta de clientes identificados: repiten, regresan y nuevos</h3>${apiladas(a,'v')}</div>
  ${productos(f)}
  ${lecturaMes(a)}
  ${hayCli()?'':`<div class="card"><h3>Venta por día hábil, por área <small>(según el área actual de cada vendedor; no incluye vendedores sin ventas este mes)</small></h3>${mensualAreas()}</div>`}`;
}
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-estset],[data-est],[data-mes],[data-met],[data-chip],[data-ver],[data-fg],[data-fo],[data-fy],[data-fmes]');if(!t)return;
  if(t.hasAttribute('data-estset')){UI.ce=t.dataset.estset;UI.cp=0}
  else if(t.hasAttribute('data-est')){const sl=cesSel(),e1=t.dataset.est;UI.ce=(sl.includes(e1)?sl.filter(x=>x!==e1):[...sl,e1]).join('|');UI.cp=0}
  else if(t.hasAttribute('data-mes'))UI.mes=+t.dataset.mes;
  else if(t.hasAttribute('data-met'))UI.met=t.dataset.met;
  else if(t.hasAttribute('data-fg')){UI.fg=t.dataset.fg;UI.fo=0}
  else if(t.hasAttribute('data-fy')){UI.fy=+t.dataset.fy;UI.fmes=null}
  else if(t.hasAttribute('data-fmes')){const v=t.dataset.fmes;UI.fmes=v==='x'||UI.fmes===+v?null:+v}
  else if(t.hasAttribute('data-fo'))UI.fo=Math.max(0,(UI.fo||0)+ +t.dataset.fo);
  else if(t.hasAttribute('data-chip')){const c1=t.dataset.chip,sl=cesSel();UI.ce=!c1?'':(sl.includes(c1)?sl.filter(x=>x!==c1):[...sl,c1]).join('|');UI.cp=0}
  else{const est=UI.ce;ir('cbuscar');UI.ce=est;scrollTo(0,0)}
  render(true);
});


/* ========== comparativo: punto / asesor / vendedor frente a otros períodos ========== */
const ymIni=k=>Math.floor(Date.UTC(Math.floor(k/12),k%12,1)/864e5)+25569, ymFin=k=>ymIni(k+1)-1;
const MESN=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const fLarga=s=>{const d=new Date(Math.round((s-25569)*864e5));return d.getUTCDate()+' '+MESN[d.getUTCMonth()]+' '+d.getUTCFullYear()};
const tc=s=>String(s||'').toLowerCase().replace(/(^|\s)\S/g,c=>c.toUpperCase());
function dhw(f0,f1){const fest=new Set(M.festivos);let n=0;for(let f=f0;f<=f1;f++){if(fest.has(f))continue;const d=new Date(Math.round((f-25569)*864e5)).getUTCDay();n+=d===0?0:d===6?.5:1}return n}
const hace12=f=>{const d=new Date(Math.round((f-25569)*864e5));return Math.floor(Date.UTC(d.getUTCFullYear()-1,d.getUTCMonth(),d.getUTCDate())/864e5)+25569};
function periodos(){
  const cm=ym(M.corte),b=UI.cb||'mes',dn=M.corte-ymIni(cm),clip=(k,n)=>Math.min(ymIni(k)+n,ymFin(k));
  if(b==='sem'){const s0=cm-cm%6;return {A:[ymIni(s0),M.corte],B:[ymIni(s0-6),ymFin(s0-1)],tit:'semestre anterior (completo)',tA:'Semestre actual',tB:'Semestre anterior'}}
  if(b==='anio')return {A:[ymIni(cm),M.corte],B:[ymIni(cm-12),clip(cm-12,dn)],tit:'mismo mes del año anterior',full:[ymIni(cm-12),ymFin(cm-12)],tA:'Este mes',tB:'Año anterior'};
  if(b==='acum'){const y0=cm-cm%12;return {A:[ymIni(y0),M.corte],B:[ymIni(y0-12),hace12(M.corte)],tit:'mismo período del año anterior',tA:'Año en curso',tB:'Año anterior'}}
  return {A:[ymIni(cm),M.corte],B:[ymIni(cm-1),clip(cm-1,dn)],tit:'mes anterior (mismos días)',full:[ymIni(cm-1),ymFin(cm-1)],tA:'Este mes',tB:'Mes anterior'};
}
const varP=(a,b)=>b>0?a/b-1:null;
function vComp(){
  if(!HS)return sinHist();
  const P=periodos(),own=duenos(),cd=UI.cd||'punto',rs=todas(),inR=(f,x)=>f>=x[0]&&f<=x[1];
  const dueno=r=>r.k?{k:r.k,a:r.a}:own.get(r.v); /* mes en curso: área según la fecha de cada venta (como el Panel); meses anteriores: área actual del vendedor */
  const nombre=r=>{const o=dueno(r);if(cd==='punto')return o?o.a:'Sin área actual';if(cd==='linea')return o?o.k.split('|')[1]+' · '+o.a:'Sin línea actual';return tc(r.v)+(o?' · '+o.a:'')};
  const g=new Map();let hayB=false;
  for(const r of rs){const o=dueno(r);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const a=inR(r.f,P.A),b=inR(r.f,P.B),c=P.full&&inR(r.f,P.full);if(!a&&!b&&!c)continue;if(b)hayB=true;
    const k=nombre(r),x=g.get(k)||{k,A:0,B:0,C:0};if(a)x.A+=r.n;if(b)x.B+=r.n;if(c)x.C+=r.n;g.set(k,x)}
  const dA=dhw(...P.A),dB=dhw(...P.B);
  const L=[...g.values()].filter(x=>Math.abs(x.A)>1||Math.abs(x.B)>1).map(x=>({...x,pa:x.A/(dA||1),pb:x.B/(dB||1)})).sort((a,b)=>b.A-a.A||b.B-a.B);
  const T=L.reduce((t,x)=>({A:t.A+x.A,B:t.B+x.B,C:t.C+x.C}),{A:0,B:0,C:0}),TA=T.A/(dA||1),TB=T.B/(dB||1);
  const seg=(attr,opts,cur)=>`<span class="seg">${opts.map(([k,t])=>`<button class="${k===cur?'on':''}" data-${attr}="${k}">${t}</button>`).join('')}</span>`;
  const ctr=`<div class="card"><div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Comparar contra:</b>${seg('cb',[['mes','Mes anterior'],['sem','Semestre anterior'],['anio','Mismo mes año anterior'],['acum','Año anterior (acumulado)']],UI.cb||'mes')}</div>
  <div class="pills" style="margin:0"><b style="margin-right:6px">Ver por:</b>${seg('cd',[['punto','Punto de venta'],['linea','Asesor (línea de meta)'],['vend','Vendedor']],cd)}</div>
  <p class="nota" style="margin:8px 0 0">${P.tA}: <b>${fLarga(P.A[0])} – ${fLarga(P.A[1])}</b> · ${P.tB}: <b>${fLarga(P.B[0])} – ${fLarga(P.B[1])}</b>. Días hábiles (sábado = medio día, sin festivos): ${dA.toLocaleString('es-CO')} frente a ${dB.toLocaleString('es-CO')}. Incluye todas las ventas del vendedor, también consumidor final; sin Subdistribución. En el mes en curso el área es la de cada venta (igual al Panel); en meses anteriores, la actual del vendedor.</p></div>`;
  if(!hayB||T.B<=0)return ctr+`<div class="card"><h3>Todavía no hay con qué comparar</h3><p>El histórico no tiene ventas de ${P.tB.toLowerCase()} (${fLarga(P.B[0])} – ${fLarga(P.B[1])}). ${/anio|acum/.test(UI.cb||'')?'Esta comparación se activa sola en enero de 2027, porque el histórico de 2026 ya queda guardado.':'Cargue un histórico que llegue a ese período.'}</p></div>`;
  const ok=L.filter(x=>x.B>0&&x.A>0),mej=[...ok].sort((a,b)=>(b.pa/b.pb)-(a.pa/a.pb))[0],peor=[...ok].sort((a,b)=>(a.pa/a.pb)-(b.pa/b.pb))[0],vT=varP(TA,TB),vTot=varP(T.A,T.B);
  const kp=`<div class="hero">${kpi(P.tA,money(T.A),`${short(TA)} por día hábil`)}${kpi(P.tB,money(T.B),`${short(TB)} por día hábil`)}${kpi('Cambio por día hábil',flecha(vT),`Total: ${flecha(vTot)} · ${T.A>=T.B?'+':'−'}${short(Math.abs(T.A-T.B))}`)}${P.full&&T.C?kpi('Cierre del período anterior',money(T.C),`Lo de hoy equivale a ${pct(T.A/T.C)} de ese cierre`):''}</div>`;
  const lectura=`<div class="card"><p class="lee" style="margin:0">Por día hábil el equipo vende <b>${short(TA)}</b> frente a <b>${short(TB)}</b> en el ${P.tB.toLowerCase()}: ${vT==null?'sin referencia':`<b>${vT>=0?'sube':'baja'} ${pct(Math.abs(vT))}</b>`}.${mej&&peor&&mej.k!==peor.k?` Quien más mejora: <b>${esc(mej.k)}</b> (${flecha(varP(mej.pa,mej.pb))}). Quien más cae: <b>${esc(peor.k)}</b> (${flecha(varP(peor.pa,peor.pb))}).`:''}</p></div>`;
  const mx=Math.max(...L.map(x=>Math.max(x.pa,x.pb)),1);
  const bar=(v,c)=>`<span class="mini"><div style="width:${Math.max(0,v)/mx*100}%;background:${c}"></div></span>`;
  const fila=(x,t)=>`<tr ${t?'style="font-weight:700;background:#f3f5f4"':''}><td>${esc(x.k)}</td><td>${money(x.A)}</td><td>${money(x.B)}</td><td class="${x.A-x.B>=0?'up':'down'}">${x.A-x.B>=0?'+':'−'}${money(Math.abs(x.A-x.B))}</td><td>${flecha(varP(x.A,x.B))}</td><td>${bar(x.pa,'#104281')}${short(x.pa)}</td><td>${bar(x.pb,'#9fb8d6')}${short(x.pb)}</td><td>${flecha(varP(x.pa,x.pb))}</td></tr>`;
  const tabla=`<div class="card"><h3>${P.tA} frente a ${P.tB.toLowerCase()}</h3><div class="sc"><table class="dl"><tr><th>${cd==='punto'?'Punto de venta':cd==='linea'?'Asesor':'Vendedor'}</th><th>${P.tA}</th><th>${P.tB}</th><th>Diferencia</th><th>Cambio</th><th>Por día hábil · actual</th><th>Por día hábil · anterior</th><th>Cambio por día</th></tr>${L.map(x=>fila(x)).join('')}${fila({k:'Total',...T,pa:TA,pb:TB},1)}</table></div>${L.some(x=>/^Sin (área|línea)/.test(x.k)||/Sin área actual/.test(x.k))?'<p class="nota">«Sin área / línea actual» agrupa las ventas de vendedores del histórico que no tienen ventas en el mes en curso (ya no están o todavía no venden).</p>':''}</div>`;
  /* evolución mensual (últimos 12 meses con venta) */
  const cm=ym(M.corte),ks=[...Array(12).keys()].map(i=>cm-11+i),mk=new Map();
  for(const r of rs){const k=ym(r.f);if(k<cm-11||k>cm)continue;const o=dueno(r);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const n=nombre(r),m=mk.get(n)||{k:n,v:{}};m.v[k]=(m.v[k]||0)+r.n;mk.set(n,m)}
  const dm=k=>dhw(ymIni(k),Math.min(ymFin(k),M.corte)),porDia=(UI.cm||'dia')==='dia';
  const kv=ks.filter(k=>[...mk.values()].some(m=>Math.abs(m.v[k]||0)>1)),val=(m,k)=>(m.v[k]||0)/(porDia?dm(k)||1:1);
  const ML=[...mk.values()].sort((a,b)=>sum(kv,k=>b.v[k]||0)-sum(kv,k=>a.v[k]||0));
  const lab=k=>MES[k%12]+(k%12===0||k===kv[0]?' '+String(Math.floor(k/12)).slice(-2):'')+(k===cm?'*':'');
  const matriz=`<div class="card"><h3>Evolución mensual <small>(${porDia?'venta por día hábil':'venta total'} · * mes en curso, parcial)</small></h3><p style="margin:0 0 8px">${seg('cm',[['dia','Por día hábil'],['total','Venta total']],UI.cm||'dia')}</p><div class="sc"><table class="mx"><tr><th>${cd==='punto'?'Punto de venta':cd==='linea'?'Asesor':'Vendedor'}</th>${kv.map(k=>`<th>${lab(k)}</th>`).join('')}</tr>${ML.map(m=>{const vals=kv.map(k=>val(m,k)),top=Math.max(...vals.map(Math.abs),1);return `<tr><td>${esc(m.k)}</td>${vals.map(v=>`<td style="background:rgba(42,120,214,${(.06+.5*Math.max(v,0)/top).toFixed(2)})">${v?short(v):'·'}</td>`).join('')}</tr>`}).join('')}</table></div></div>`;
  return ctr+kp+lectura+tabla+matriz;
}
document.addEventListener('click',e=>{const t=e.target.closest('[data-cb],[data-cd],[data-cm]');if(!t)return;
  if(t.dataset.cb)UI.cb=t.dataset.cb;if(t.dataset.cd)UI.cd=t.dataset.cd;if(t.dataset.cm)UI.cm=t.dataset.cm;render(true)});

/* ========== productos más vendidos y de mayor rotación por punto ========== */
const pasaFiltro=(r,own)=>{const o=r.k?{a:r.a,k:r.k}:own.get(r.v);return !((UI.ar&&o?.a!==UI.ar)||(UI.as&&o?.k!==UI.as))};
function vProd(){
  if(!HS)return sinHist();
  const own=duenos(),cm=ym(M.corte),pp=UI.pp||'mes',met=UI.pm||'valor',pq=UI.pq||'';
  const dow=new Date(Math.round((M.corte-25569)*864e5)).getUTCDay(),lun=M.corte-((dow+6)%7);
  const diasMes=[...new Set(M.rows.map(r=>r.f))].sort((a,b)=>b-a),dia=diasMes.includes(UI.pdia)?UI.pdia:M.corte;
  const y0=cm-cm%12,per={dia:{r:[dia,dia],t:'Día '+fLarga(dia)},sem:{r:[lun,M.corte],t:'Semana del '+fLarga(lun)+' al '+fLarga(M.corte)},mes:{r:[ymIni(cm),M.corte],t:'Mes en curso ('+fLarga(ymIni(cm))+' al '+fLarga(M.corte)+')'},mant:{r:[ymIni(cm-1),ymFin(cm-1)],t:'Mes anterior completo'},sems:{r:[ymIni(cm-cm%6),M.corte],t:'Semestre en curso'},anio:{r:[ymIni(y0),M.corte],t:'Año en curso ('+fLarga(ymIni(y0))+' al '+fLarga(M.corte)+')'}}[pp]||{};
  const [d0,d1]=per.r,g=new Map(),totP=new Map();
  for(const r of todas()){
    if(r.f<d0||r.f>d1)continue;const o=r.k?{a:r.a}:own.get(r.v),p=o?o.a:'Sin área actual';
    if(p==='Subdistribución'||/domicilio/i.test(r.d)||!pasaFiltro(r,own))continue;
    const code=(String(r.d).match(/^[A-Za-z]{1,3}\d+/)||[r.d])[0].toUpperCase(),key=p+'|'+code;
    let x=g.get(key);if(!x)g.set(key,x={p,code,d:r.d,n:0,q:0,docs:new Set(),dias:new Set()});
    x.n+=r.n;x.q+=r.q;if(r.n>0){x.docs.add(r.doc);x.dias.add(r.f)}totP.set(p,(totP.get(p)||0)+r.n)}
  const porP=new Map();g.forEach(x=>{if(!porP.has(x.p))porP.set(x.p,[]);porP.get(x.p).push({...x,fac:x.docs.size,nd:x.dias.size})});
  const diasHab=Math.max(1,dhw(d0,d1)),orden={valor:(a,b)=>b.n-a.n,unid:(a,b)=>b.q-a.q,rot:(a,b)=>b.fac-a.fac||b.nd-a.nd||b.n-a.n}[met];
  const puntos=[...porP.keys()].filter(p=>!pq||p===pq).sort((a,b)=>(totP.get(b)||0)-(totP.get(a)||0));
  const seg=(attr,opts,cur)=>`<span class="seg">${opts.map(([k,t])=>`<button class="${k===cur?'on':''}" data-${attr}="${k}">${t}</button>`).join('')}</span>`;
  const todosP=[...porP.keys()].sort((a,b)=>(totP.get(b)||0)-(totP.get(a)||0));
  const ctr=`<div class="card"><div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Período:</b>${seg('pp',[['dia','Un día'],['sem','Esta semana'],['mes','Este mes'],['mant','Mes anterior'],['sems','Semestre'],['anio','Año']],pp)}
  ${pp==='dia'?`<select data-pdia style="margin-left:8px">${diasMes.map(f=>`<option value="${f}" ${f===dia?'selected':''}>${fLarga(f)}</option>`).join('')}</select>`:''}</div>
  <div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Punto:</b>${seg('pq',[['','Todos'],...todosP.map(p=>[p,p])],pq)}</div>
  <div class="pills" style="margin:0"><b style="margin-right:6px">Ordenar por:</b>${seg('pm',[['valor','Lo que más dinero deja'],['rot','Mayor rotación (más facturas)'],['unid','Más unidades']],met)}</div>
  <p class="nota" style="margin:8px 0 0"><b>${per.t}</b>. <b>Rotación</b> = en cuántas facturas distintas se vendió el producto y en cuántos días hubo venta: lo que se vende todos los días y a muchos clientes rota más que lo que se vende en una sola factura grande. Las unidades no se pueden comparar entre productos distintos (metros, rollos, cajas). Incluye consumidor final; sin Subdistribución ni domicilios. Las devoluciones restan. En meses anteriores el punto es el actual del vendedor.</p></div>`;
  if(!puntos.length)return ctr+'<div class="card"><h3>Sin ventas en este período</h3></div>';
  const N=pq?30:10,card=p=>{const L=porP.get(p).filter(x=>x.n>0||x.fac>0).sort(orden),top=L.slice(0,N),mx=Math.max(...top.map(x=>met==='unid'?x.q:met==='rot'?x.fac:x.n),1),rot=[...L].sort((a,b)=>b.fac-a.fac||b.nd-a.nd||b.n-a.n)[0],mas=[...L].sort((a,b)=>b.n-a.n)[0],tp=totP.get(p)||0;
    const val=x=>met==='unid'?x.q:met==='rot'?x.fac:x.n;
    return `<div class="card area" style="--c:${colorArea(p)}"><h3>${esc(p)} <small>vendió ${short(tp)}</small></h3>
    <p class="lee" style="margin:0 0 8px">${mas?`💰 Más vendido: <b>${esc(mas.d)}</b> (${short(mas.n)}).`:''} ${rot?`🔄 Mayor rotación: <b>${esc(rot.d)}</b> (${rot.fac} facturas en ${rot.nd} ${rot.nd===1?'día':'días'}).`:''}</p>
    <div class="sc"><table class="dl"><tr><th>#</th><th>Producto</th><th>Vendido</th><th>% del punto</th><th>Unidades</th><th>Facturas</th><th>Días con venta</th></tr>${top.map((x,i)=>`<tr><td class="mut">${i+1}</td><td style="white-space:normal;min-width:180px">${esc(x.d)}</td><td><span class="mini"><div style="width:${Math.max(0,val(x))/mx*100}%;background:#104281"></div></span>${short(x.n)}</td><td>${tp>0?pct(x.n/tp):'—'}</td><td>${x.q.toLocaleString('es-CO',{maximumFractionDigits:1})}</td><td>${x.fac}</td><td>${x.nd}</td></tr>`).join('')}</table></div>${!pq&&L.length>N?`<p class="nota">Se muestran ${N} de ${L.length} productos. Elija el punto arriba para ver más.</p>`:''}</div>`};
  return ctr+puntos.map(card).join('');
}
document.addEventListener('click',e=>{const t=e.target.closest('[data-pp],[data-pq],[data-pm]');if(!t)return;
  if(t.dataset.pp)UI.pp=t.dataset.pp;if('pq' in t.dataset)UI.pq=t.dataset.pq;if(t.dataset.pm)UI.pm=t.dataset.pm;render(true)});
document.addEventListener('change',e=>{if('pdia' in e.target.dataset){UI.pdia=+e.target.value;render(true)}});

/* ========== buscar un producto: quién lo compró y cuándo ========== */
const sinAc=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
function bpDatos(){
  const own=duenos(),cm=ym(M.corte),y0=cm-cm%12,per=UI.bpp||'anio';
  const [d0,d1]={anio:[ymIni(y0),M.corte],mes:[ymIni(cm),M.corte],mant:[ymIni(cm-1),ymFin(cm-1)],d90:[M.corte-89,M.corte],sems:[ymIni(cm-cm%6),M.corte]}[per]||[0,M.corte];
  const w=sinAc(UI.bpq).split(/\s+/).filter(Boolean);
  if(!w.length)return null;
  const rs=[];
  for(const r of todas()){
    if(r.f<d0||r.f>d1)continue;const o=r.k?{a:r.a}:own.get(r.v),p=o?o.a:'Sin área actual';
    if(p==='Subdistribución'||!pasaFiltro(r,own))continue;
    const h=sinAc(r.d);if(!w.every(x=>h.includes(x)))continue;
    rs.push({...r,p})}
  return {rs,d0,d1};
}
function bpHtml(){
  const D=bpDatos();
  if(!D)return '<div class="card"><p class="lee">Escriba arriba el nombre o el código del producto (por ejemplo <i>soga fique</i>, <i>melamina carvalo</i> o <i>C014</i>). Puede escribir varias palabras en cualquier orden.</p></div>';
  const {rs}=D;if(!rs.length)return '<div class="card"><h3>No se encontró ese producto en el período elegido</h3><p class="nota">Pruebe con menos palabras, sin tildes, o cambie el período a «Todo el año».</p></div>';
  const prods=new Map(),cli=new Map();
  for(const r of rs){
    const code=(String(r.d).match(/^[A-Za-z]{1,3}\d+/)||[r.d])[0].toUpperCase();
    let x=prods.get(code);if(!x)prods.set(code,x={code,d:r.d,n:0,q:0,c:new Set()});x.n+=r.n;x.q+=r.q;x.c.add(r.t);
    let c=cli.get(r.t);if(!c)cli.set(r.t,c={t:r.t,n:0,q:0,docs:new Set(),ult:0,pri:1e9,ps:new Set(),v:new Set()});
    c.n+=r.n;c.q+=r.q;if(r.n>0){c.docs.add(r.doc);c.ult=Math.max(c.ult,r.f);c.pri=Math.min(c.pri,r.f)}c.ps.add(r.p);c.v.add(r.v)}
  const PL=[...prods.values()].sort((a,b)=>b.n-a.n),CL=[...cli.values()].filter(c=>c.docs.size).sort((a,b)=>b.ult-a.ult||b.n-a.n);
  const dev=rs.filter(r=>r.n<0).length,tot=sum(rs,r=>r.n),q=x=>x.toLocaleString('es-CO',{maximumFractionDigits:1});
  const det=[...rs].sort((a,b)=>b.f-a.f||String(a.doc).localeCompare(String(b.doc))),MAXD=300;
  return `<div class="kpis">${kpi('Vendido',money(tot),'neto del período')}${kpi('Clientes que lo compraron',CL.length,'')}${kpi('Facturas',new Set(rs.filter(r=>r.n>0).map(r=>r.doc)).size,dev?dev+' devolución(es) restan':'')}${kpi('Última compra',CL.length?fLarga(Math.max(...CL.map(c=>c.ult))):'—',CL.length?esc(CL.sort((a,b)=>b.ult-a.ult)[0].t):'')}</div>
  ${PL.length>1?`<div class="card"><h3>Productos que coinciden <small>(${PL.length} · toque uno para ver solo ese)</small></h3><div class="sc"><table class="dl"><tr><th>Producto</th><th>Vendido</th><th>Unidades</th><th>Clientes</th></tr>${PL.slice(0,15).map(p=>`<tr data-bpq="${esc(p.code)}" style="cursor:pointer"><td style="white-space:normal">${esc(p.d)}</td><td>${short(p.n)}</td><td>${q(p.q)}</td><td>${p.c.size}</td></tr>`).join('')}</table></div>${PL.length>15?`<p class="nota">Se muestran 15 de ${PL.length}. Escriba más palabras para afinar.</p>`:''}</div>`:`<p class="lee" style="margin:6px 2px"><b>${esc(PL[0].d)}</b></p>`}
  <div class="card"><h3>Quién lo compró <small>(del más reciente al más antiguo)</small></h3><div class="sc"><table class="dl"><tr><th>Cliente</th><th>Última compra</th><th>Primera compra</th><th>Facturas</th><th>Unidades</th><th>Vendido</th><th>Punto</th></tr>${CL.slice(0,60).map(c=>`<tr><td style="white-space:normal;min-width:160px">${esc(c.t)}</td><td>${fLarga(c.ult)}</td><td>${fLarga(c.pri)}</td><td>${c.docs.size}</td><td>${q(c.q)}</td><td>${short(c.n)}</td><td>${esc([...c.ps].join(', '))}</td></tr>`).join('')}</table></div>${CL.length>60?`<p class="nota">Se muestran 60 de ${CL.length} clientes. Descargue el CSV para ver todos.</p>`:''}</div>
  <div class="card"><h3>Detalle de cada compra <small>(${det.length.toLocaleString('es-CO')} líneas${det.length>MAXD?' · se muestran las '+MAXD+' más recientes':''})</small></h3><div class="sc"><table class="dl"><tr><th>Fecha</th><th>Factura</th><th>Cliente</th><th>Producto</th><th>Cant.</th><th>Valor</th><th>Vendedor</th></tr>${det.slice(0,MAXD).map(r=>`<tr${r.n<0?' class="neg"':''}><td>${fLarga(r.f)}</td><td>${esc(r.doc)}</td><td style="white-space:normal;min-width:150px">${esc(r.t)}</td><td style="white-space:normal;min-width:150px">${esc(r.d)}</td><td>${q(r.q)}</td><td>${r.n<0?'−'+short(-r.n):short(r.n)}</td><td>${esc(r.v)}</td></tr>`).join('')}</table></div></div>`;
}
function vBProd(){
  if(!HS)return sinHist();
  const op=[['anio','Todo el año'],['sems','Este semestre'],['d90','Últimos 90 días'],['mant','Mes anterior'],['mes','Este mes']],per=UI.bpp||'anio';
  return `<div class="filters"><input id="bpq" type="search" placeholder="Nombre o código del producto (ej. soga fique, C014)" value="${esc(UI.bpq||'')}" autocomplete="off">
  <select id="bpp">${op.map(([k,t])=>`<option value="${k}" ${k===per?'selected':''}>${t}</option>`).join('')}</select><button id="bpcsv">Exportar CSV</button></div>
  <p class="nota" style="margin:4px 2px 8px">Busca en todas las ventas desde enero hasta el corte (${fLarga(M.corte)}), incluido consumidor final. Sin Subdistribución. Las devoluciones aparecen en negativo.</p><div id="bpres">${bpHtml()}</div>`;
}
(()=>{let tm;
  document.addEventListener('input',e=>{if(e.target.id!=='bpq')return;UI.bpq=e.target.value;clearTimeout(tm);tm=setTimeout(()=>{const r=document.querySelector('#bpres');if(r)r.innerHTML=bpHtml()},250)});
  document.addEventListener('change',e=>{if(e.target.id!=='bpp')return;UI.bpp=e.target.value;const r=document.querySelector('#bpres');if(r)r.innerHTML=bpHtml()});
  document.addEventListener('click',e=>{
    const t=e.target.closest('[data-bpq]');if(t){UI.bpq=t.dataset.bpq;const i=document.querySelector('#bpq');if(i)i.value=UI.bpq;document.querySelector('#bpres').innerHTML=bpHtml();return}
    if(e.target.id==='bpcsv'){const D=bpDatos();if(!D||!D.rs.length)return;csv('compras-producto.csv',[['Fecha','Factura','Cliente','Producto','Cantidad','Valor neto','Vendedor','Punto'],...[...D.rs].sort((a,b)=>b.f-a.f).map(r=>[fLarga(r.f),r.doc,r.t,r.d,r.q,Math.round(r.n),r.v,r.p])])}});
})();

/* ========== enlazar clientes: varios nombres o NIT que son el mismo cliente ========== */
let ENL=null,enlCarg=false,enlErr='',LMAP=new Map(),TERC=null,TKEY='',enMsg='';
const enlGuardados=()=>store.get('enlaces',[]);
function aplicarEnl(l){ENL=(l||[]).filter(g=>g&&Array.isArray(g.m)&&g.m.length>1);LMAP=new Map();ENL.forEach(g=>g.m.forEach(x=>LMAP.set(x.c,g)));clKey='';TERC=null}
function cargarEnl(){
  if(enlCarg||ENL!==null)return;enlCarg=true;
  const lee=(SERV()&&clave&&(!YO||!limitado()))?pedir({accion:'enlaces'}).then(d=>{if(!Array.isArray(d.enlaces))throw new Error('El servicio aún no está actualizado');aplicarEnl(d.enlaces.map(f=>{try{return JSON.parse(f[1])}catch{return null}}));enlErr=''}):Promise.reject(new Error('Sin conexión con el servicio'));
  lee.catch(e=>{enlErr=e.message;aplicarEnl(enlGuardados())}).finally(()=>{enlCarg=false;try{if(M&&HS)render(true)}catch{}});
}
async function guardarEnl(nuevo,mensaje){
  const lista=nuevo.filter(g=>g.m.length>1);
  try{await enviarK({accion:'enlaces_guardar',enlaces:lista.map(g=>JSON.stringify(g))});enMsg=mensaje+' ✓ Guardado para todos.';enlErr='';store.set('enlaces',[])}
  catch(e){store.set('enlaces',lista);enMsg=mensaje+' Quedó guardado solo en este navegador ('+e.message+').';enlErr=e.message}
  aplicarEnl(lista);render(true);
}
function terceros(){
  const key=M.corte+'|'+HS.rows.length+'|'+M.rows.length;if(TERC&&TKEY===key)return TERC;
  const g=new Map(),mes=ym(M.corte),add=(t,n,f)=>{if(!t||anon(t))return;const k=cid(t);let x=g.get(k);if(!x)g.set(k,x={c:k,n:t,tot:0,ult:0});x.tot+=n;if(n>0&&f>=x.ult){x.ult=f;x.n=t}};
  HS.rows.forEach(r=>{if(ym(r[1])<mes&&!M.subV.has(HS.V[r[0]]))add(HS.T[r[2]],r[5],r[1])});M.rows.forEach(r=>add(r.t,r.n,r.f));
  TKEY=key;return TERC=[...g.values()].filter(x=>x.tot>0).sort((a,b)=>b.tot-a.tot);
}
const ENS=()=>UI.en||(UI.en={q:'',sel:[],p:''});
const nomLimpio=t=>String(t).replace(/^\d{5,}\s*/,'');
const STOPW=new Set('sas ltda limitada cia compania colombia medellin antioquia comercializadora distribuciones inversiones grupo empresa servicios industrias sociedad comercial hermanos hijos and the para'.split(' '));
function sugerenciasEnl(){
  const m=new Map();
  terceros().forEach(t=>{new Set(sinAc(nomLimpio(t.n)).split(/[^a-z0-9]+/).filter(w=>w.length>=4&&!/^\d+$/.test(w)&&!STOPW.has(w))).forEach(w=>{if(!m.has(w))m.set(w,[]);m.get(w).push(t)})});
  return [...m].filter(([w,a])=>a.length>=2&&a.length<=5&&new Set(a.map(t=>(LMAP.get(t.c)||{id:t.c}).id||t.c)).size>1)
    .map(([w,a])=>({w,a,tot:sum(a,t=>t.tot)})).sort((x,y)=>y.tot-x.tot).slice(0,25);
}
function enRes(){
  const E=ENS(),w=sinAc(E.q).split(/\s+/).filter(Boolean);
  if(!w.length)return '<p class="nota">Escriba parte del nombre o el NIT de uno de los clientes.</p>';
  const ya=new Set(E.sel.map(x=>x.c)),r=terceros().filter(t=>!ya.has(t.c)&&w.every(x=>sinAc(t.n).includes(x))).slice(0,10);
  if(!r.length)return '<p class="nota">No encontré clientes con ese texto.</p>';
  return `<div class="sc"><table class="dl"><tr><th>Cliente</th><th>Comprado en el año</th><th>Última compra</th><th></th></tr>${r.map(t=>{const g=LMAP.get(t.c);return `<tr><td style="white-space:normal">${esc(t.n)}${g?` <small>(ya enlazado con ${esc(nomLimpio(g.n))})</small>`:''}</td><td>${short(t.tot)}</td><td>${fLarga(t.ult)}</td><td><button data-en="add" data-c="${esc(t.c)}">+ Agregar</button></td></tr>`}).join('')}</table></div>`;
}
function enSel(){
  const E=ENS();
  if(!E.sel.length)return '<p class="nota">Todavía no ha elegido ningún cliente.</p>';
  const p=E.sel.some(x=>x.c===E.p)?E.p:E.sel[0].c;
  return `<table class="dl"><tr><th>Cliente elegido</th><th>Nombre principal</th><th></th></tr>${E.sel.map(x=>`<tr><td style="white-space:normal">${esc(x.n)}</td><td><input type="radio" name="enp" data-en="princ" data-c="${esc(x.c)}" ${x.c===p?'checked':''}></td><td><button data-en="quita" data-c="${esc(x.c)}">✕</button></td></tr>`).join('')}</table>
  <p style="margin:8px 0 0"><button data-en="enlazar" ${E.sel.length<2?'disabled':''}>🔗 Enlazar ${E.sel.length>1?'estos '+E.sel.length+' clientes':'(elija al menos 2)'}</button> <button data-en="limpia">Vaciar</button></p>`;
}
function vEnlaces(){
  if(!HS)return sinHist();
  if(ENL===null){cargarEnl();return '<div class="card"><p>Cargando enlaces…</p></div>'}
  const E=ENS(),sug=sugerenciasEnl(),tp=new Map(terceros().map(t=>[t.c,t]));
  return `${enMsg?`<div class="card"><p>${esc(enMsg)}</p></div>`:''}${enlErr&&!ENL.length?`<div class="card warn"><p>Aviso: ${esc(enlErr)}. Los enlaces se guardarán solo en este navegador hasta que el servicio se actualice.</p></div>`:''}
  <div class="card"><h3>🔗 Enlazar clientes</h3><p class="lee">Use esto cuando una misma empresa le compra con distintos nombres: la empresa, su dueño, un empleado, otro NIT. Al enlazarlos, el tablero los suma como <b>un solo cliente</b> en Comportamiento de clientes (compras, frecuencia, último mes, estado) y en Buscar cliente. Las facturas no se modifican, solo cómo se agrupan.</p>
  <label><b>1. Busque el cliente</b></label> <input type="search" id="enq" placeholder="Nombre o NIT (ej. durga)" value="${esc(E.q)}" autocomplete="off" style="min-width:260px"><div id="enres">${enRes()}</div>
  <p style="margin:12px 0 4px"><b>2. Elegidos</b> <small>(marque cuál nombre quiere que se vea)</small></p><div id="ensel">${enSel()}</div></div>
  <div class="card"><h3>Clientes ya enlazados <small>(${ENL.length})</small></h3>${ENL.length?ENL.map(g=>`<div class="card" style="margin:8px 0"><h3>${esc(nomLimpio(g.n))} <small>${g.m.length} nombres</small> <button data-en="desenlaza" data-id="${esc(g.id)}">Desenlazar todo</button> <button data-en="edita" data-id="${esc(g.id)}">Agregar más</button></h3>
  <table class="dl"><tr><th>Nombre en la factura</th><th>Comprado en el año</th><th>Última compra</th><th></th></tr>${g.m.map(x=>{const t=tp.get(x.c);return `<tr><td style="white-space:normal">${esc(x.n)}${x.c===g.c?' <b>★</b>':''}</td><td>${t?short(t.tot):'—'}</td><td>${t?fLarga(t.ult):'—'}</td><td><button data-en="sacar" data-id="${esc(g.id)}" data-c="${esc(x.c)}">Quitar</button></td></tr>`}).join('')}</table></div>`).join(''):'<p class="nota">Aún no hay clientes enlazados.</p>'}</div>
  ${sug.length?`<div class="card"><h3>Posibles mismos clientes <small>(nombres que comparten una palabra · revise antes de enlazar)</small></h3><div class="sc"><table class="dl"><tr><th>Palabra</th><th>Clientes</th><th></th></tr>${sug.map(s=>`<tr><td>${esc(s.w)}</td><td style="white-space:normal">${s.a.map(t=>esc(nomLimpio(t.n))+' <small>('+short(t.tot)+')</small>').join(' · ')}</td><td><button data-en="sug" data-w="${esc(s.w)}">Revisar</button></td></tr>`).join('')}</table></div></div>`:''}`;
}
function enlInfo(c){
  const g=LMAP.get(c.k);if(!g)return '';
  return `<p>🔗 <b>Cliente enlazado</b>: reúne ${g.m.length} nombres: ${g.m.map(x=>esc(nomLimpio(x.n))).join(' · ')}.</p>`;
}
document.addEventListener('input',e=>{if(e.target.id!=='enq')return;ENS().q=e.target.value;const r=$('#enres');if(r)r.innerHTML=enRes()});
document.addEventListener('click',async e=>{
  const t=e.target.closest('[data-en]');if(!t)return;const a=t.dataset.en,E=ENS(),c=t.dataset.c;
  const sel=()=>{const x=$('#ensel');if(x)x.innerHTML=enSel();const r=$('#enres');if(r)r.innerHTML=enRes()};
  const nom=k=>(terceros().find(x=>x.c===k)||{n:k}).n;
  if(a==='add'){if(!E.sel.some(x=>x.c===c)){const g=LMAP.get(c);(g?g.m:[{c,n:nom(c)}]).forEach(x=>{if(!E.sel.some(y=>y.c===x.c))E.sel.push({c:x.c,n:x.n})});if(g&&!E.p)E.p=g.c;if(!E.p)E.p=c}sel()}
  else if(a==='quita'){E.sel=E.sel.filter(x=>x.c!==c);sel()}
  else if(a==='princ'){E.p=c}
  else if(a==='limpia'){E.sel=[];E.p='';E.q='';enMsg='';render(true)}
  else if(a==='ficha'){const g=LMAP.get(c);E.sel=(g?g.m:[{c,n:nom(c)}]).map(x=>({c:x.c,n:x.n}));E.p=g?g.c:c;E.q='';enMsg='';UI.tab!=='enlaces'?(ir('enlaces'),UI.en=E):render(true);scrollTo(0,0)}
  else if(a==='edita'){const g=ENL.find(x=>x.id===t.dataset.id);if(g){E.sel=g.m.map(x=>({c:x.c,n:x.n}));E.p=g.c;E.q='';enMsg='';render(true);scrollTo(0,0)}}
  else if(a==='sug'){const s=sugerenciasEnl().find(x=>x.w===t.dataset.w);if(s){E.sel=s.a.map(x=>({c:x.c,n:x.n}));E.p=s.a[0].c;E.q='';enMsg='';render(true);scrollTo(0,0)}}
  else if(a==='enlazar'){
    if(E.sel.length<2)return;t.disabled=true;
    const p=E.sel.find(x=>x.c===E.p)||E.sel[0],ids=new Set(E.sel.map(x=>x.c)),otros=[],mem=new Map(E.sel.map(x=>[x.c,x.n]));
    ENL.forEach(g=>{if(g.m.some(x=>ids.has(x.c)))g.m.forEach(x=>{if(!mem.has(x.c))mem.set(x.c,x.n)});else otros.push(g)});
    const g={id:Math.random().toString(36).slice(2,10),c:p.c,n:p.n,m:[...mem].map(([c,n])=>({c,n}))};
    E.sel=[];E.p='';E.q='';await guardarEnl([...otros,g],'Se enlazaron '+g.m.length+' nombres como «'+nomLimpio(g.n)+'».')}
  else if(a==='desenlaza'){if(!confirm('¿Separar de nuevo estos nombres en clientes distintos?'))return;await guardarEnl(ENL.filter(g=>g.id!==t.dataset.id),'Se desenlazó el grupo.')}
  else if(a==='sacar'){const g=ENL.find(x=>x.id===t.dataset.id);if(!g)return;const m=g.m.filter(x=>x.c!==c),np=m.find(x=>x.c===g.c)||m[0];
    await guardarEnl(ENL.map(x=>x.id===g.id?{...g,m,c:np?np.c:g.c,n:np?np.n:g.n}:x),'Se quitó el nombre del enlace.')}
});


/* ========== comparativo anual (varios años del histórico) ========== */
const DSEM=['Dom','Lun','Mar','Mié','Jue','Vie','Sáb'],MESX=['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
let _AN=null;
const nf=n=>Math.round(n||0).toLocaleString('es-CO');
const vr=(a,b)=>b>0?a/b-1:null;
const cdia=(()=>{const m=new Map();return s=>{let r=m.get(s);if(!r){const d=new Date(Math.round((s-25569)*864e5));r={y:d.getUTCFullYear(),mo:d.getUTCMonth(),dd:d.getUTCDate(),wd:d.getUTCDay()};m.set(s,r)}return r}})();
/* v78 · Empleados (Supabase) y área por vendedor: los históricos se cruzan por ÁREA, no por asesor */
var EMPL=null,_EMPM=null,_EMPK=null;
const tokKey=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z ]/g,' ').split(/\s+/).filter(Boolean).sort().join(' ');
async function loadEmp(){
  const k=await sesionApp();if(!k)return false;
  const r=await fetch(SUPA_U+'/rest/v1/empleados?select=*',{headers:{apikey:SUPA_K,Authorization:'Bearer '+k}});
  if(!r.ok)throw new Error('Supabase empleados: '+r.status);
  const a=await r.json(),g=(x,re)=>{const k=Object.keys(x).find(c=>re.test(c));return k?x[k]:null};
  EMPL=a.map(x=>{const nom=x.nombre||x.nombres||x.name||x.empleado||g(x,/^nombre/i)||'',est=String(x.estado||x.status||'');
    return {n:String(nom),area:String(x.area||x['área']||x.punto||x.dependencia||g(x,/^[aá]rea/i)||''),cargo:String(x.cargo||x.rol||''),activo:x.activo!==undefined&&x.activo!==null?!!x.activo&&!/inactiv|retir|desactiv/i.test(est):!/inactiv|retir|desactiv/i.test(est),ingreso:g(x,/ingreso|inicio/i),retiro:g(x,/retiro|salida|fin_/i)}}).filter(x=>x.n);
  _EMPM=null;return EMPL.length>0;
}
function empMap(){if(_EMPM&&_EMPK===EMPL)return _EMPM;const m=new Map();(EMPL||[]).forEach(e=>{const k=tokKey(e.n),o=m.get(k);if(!o||(e.activo&&!o.activo))m.set(k,e)});_EMPK=EMPL;return _EMPM=m}
function areaPunto(a){
  const t=String(a||'').trim();if(!t)return '';const k=tokKey(t).replace(/ /g,'');
  const ps=(M&&M.puntos||[]).map(p=>p.p),h=ps.find(p=>tokKey(p).replace(/ /g,'')===k)||ps.find(p=>{const q=tokKey(p).replace(/ /g,'');return q.length>3&&(q.includes(k)||k.includes(q))});
  return h||t.toLowerCase().replace(/(^|\s)\S/g,c=>c.toUpperCase());
}
function areaVend(v,AH,o){
  const e=empMap().get(tokKey(v));
  return (M.asig&&M.asig.get(v))||(AH&&AH[v])||(e&&e.area&&areaPunto(e.area))||o?.a||'Sin punto asignado';
}
/* v79 · Medición por prefijo de facturación y cruce de devoluciones/notas con su factura de origen */
var PMODE='ase';
const PFX_PUNTOS=['Placa Centro','Peletería','Logística y Externos','Artesano','Sin clasificar'];
const PFXD={'FV FEM':'Placa Centro','FV POSM':'Placa Centro','FV FEP':'Peletería','FV POSP':'Peletería','FV FED':'Logística y Externos','FV POSD':'Logística y Externos','FV ART':'Artesano','DMC PNC':'Placa Centro','DMC DART':'Artesano','NCCL PNCA':'Placa Centro'};
const pfxDe=d=>String(d||'').trim().replace(/\s*\d+$/,'').trim()||'(sin prefijo)';
const pfxMapa=()=>({...PFXD,...store.get('pfxMap',{})});
function anData(){
  const AH=store.get('asigHist',{}),own=duenos(),key=[HS.rows.length,M.corte,M.rows.length,LMAP.size,UI.ar||'',UI.as||'',JSON.stringify(AH),EMPL?EMPL.length:0,JSON.stringify(store.get('pfxMap',{}))].join('|');
  if(_AN&&_AN.key===key)return _AN;
  const cd=cdia(M.corte),recs=[],PM=pfxMapa(),ix1=new Map(),ix2=new Map(),push=(m,k,v)=>{let a=m.get(k);if(!a)m.set(k,a=[]);a.push(v)},uni=r=>Math.round(Math.abs((r.n||0)/(r.q||1)));
  for(const r of todas(true)){const pf=pfxDe(r.doc);if(!/^FV/.test(pf)||(r.q||0)<=0||(r.n||0)<=0)continue;const k=String(r.t)+'|'+String(r.d);push(ix1,k+'|'+r.q+'|'+uni(r),{f:r.f,pf});push(ix2,k,{f:r.f,pf})}
  const ult=(a,f)=>{let b=null;if(a)for(const x of a)if(x.f<=f&&(!b||x.f>b.f))b=x;return b};
  const cruza=r=>{const pf=pfxDe(r.doc),fac=/^FV/.test(pf)&&(r.q||0)>0&&(r.n||0)>0;if(fac)return {pf,ap:PM[pf]||'Sin clasificar',st:'Factura'};const k=String(r.t)+'|'+String(r.d),ex=ult(ix1.get(k+'|'+Math.abs(r.q||0)+'|'+uni(r)),r.f);if(ex&&!anon(r.t))return {pf,ap:PM[ex.pf]||'Sin clasificar',st:'Exacta',org:ex.pf};if(PM[pf])return {pf,ap:PM[pf],st:'Por su prefijo'};const pr=anon(r.t)?null:ult(ix2.get(k),r.f);if(pr)return {pf,ap:PM[pr.pf]||'Sin clasificar',st:'Probable',org:pr.pf};if(ex)return {pf,ap:PM[ex.pf]||'Sin clasificar',st:'Probable',org:ex.pf};return {pf,ap:'Sin origen',st:'Sin origen'}};
  for(const r of todas(true)){const o=own.get(r.v);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const c=cdia(r.f);recs.push({y:c.y,mo:c.mo,dd:c.dd,wd:c.wd,f:r.f,v:r.v,a:areaVend(r.v,AH,o),...cruza(r),t:r.t,q:r.q||0,n:r.n||0,doc:r.doc||'',cod:String(r.d||'').trim().split(/\s+/)[0]||'?',d:String(r.d||''),ck:anon(r.t)?'':cid(r.t)})}
  const ys=[...new Set(recs.map(r=>r.y))].sort();
  return _AN={key,recs,ys,cm:cd.mo,cd:cd.dd,ya:cd.y,cruza};
}
function anAgg(D,S){
  const out={};
  for(const y of D.ys)out[y]={n:0,q:0,docs:new Set(),cli:new Map(),area:new Map(),ven:new Map(),pro:new Map(),mN:Array(12).fill(0),mQ:Array(12).fill(0),mD:Array.from({length:12},()=>new Set()),mC:Array.from({length:12},()=>new Set()),wd:Array(7).fill(0),wdD:Array.from({length:7},()=>new Set()),ter:[0,0,0],dias:new Map(),ult:new Map()};
  for(const r of D.recs){
    if(S.modo==='ytd'&&(r.mo>D.cm||(r.mo===D.cm&&r.dd>D.cd)))continue;
    const ra=S.pm==='pre'?r.ap:r.a;if((S.fa&&ra!==S.fa)||(S.fv&&r.v!==S.fv)||(S.fp&&r.cod!==S.fp)||(S.fc&&r.ck!==S.fc))continue;
    const g=out[r.y],an=anon(r.t),k=an?null:cid(r.t);
    g.mN[r.mo]+=r.n;g.mQ[r.mo]+=r.q;if(r.doc)g.mD[r.mo].add(r.doc);if(k)g.mC[r.mo].add(k);
    if(S.mes>=0&&r.mo!==S.mes)continue;
    g.n+=r.n;g.q+=r.q;if(r.doc)g.docs.add(r.doc);
    g.area.set(ra,(g.area.get(ra)||0)+r.n);g.ven.set(r.v,(g.ven.get(r.v)||0)+r.n);
    g.wd[r.wd]+=r.n;g.wdD[r.wd].add(r.f);g.ter[r.dd<=10?0:r.dd<=20?1:2]+=r.n;g.dias.set(r.f,(g.dias.get(r.f)||0)+r.n);
    let p=g.pro.get(r.cod);if(!p)g.pro.set(r.cod,p={n:0,q:0,nom:r.d});p.n+=r.n;p.q+=r.q;
    if(k){let c=g.cli.get(k);if(!c)g.cli.set(k,c={t:r.t,n:0,f:0});c.n+=r.n;if(r.f>c.f)c.f=r.f}}
  return out;
}
const cmed=(g,med)=>med==='q'?g.mQ:med==='f'?g.mD.map(s=>s.size):med==='c'?g.mC.map(s=>s.size):g.mN;
const fmed=(v,med)=>med==='n'?short(v):nf(v);
const MEDN={n:'Venta ($)',q:'Unidades',f:'Facturas',c:'Clientes activos'};
function anBarras(ser,med,W=900,H=280){
  const L=64,B=26,top=Math.max(...ser.flatMap(s=>s.v),1)*1.1,gw=(W-L)/12,bw=Math.min(24,(gw-10)/ser.length);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${MEDN[med]} por mes">${[0,.5,1].map(t=>`<line x1="${L}" x2="${W}" y1="${H-B-t*(H-B-14)}" y2="${H-B-t*(H-B-14)}" class="gr"/><text x="${L-4}" y="${H-B-t*(H-B-14)+4}" text-anchor="end">${t?fmed(top*t/1.1,med):0}</text>`).join('')}${MES.map((m,i)=>`<text x="${L+i*gw+gw/2}" y="${H-8}" text-anchor="middle" data-anmes="${i}" style="cursor:pointer">${m}</text>`).join('')}${ser.map((s,j)=>s.v.map((v,i)=>{const h=v/top*(H-B-14),x=L+i*gw+(gw-bw*ser.length)/2+j*bw;return v>0?`<rect x="${x}" y="${H-B-h}" width="${bw-2}" height="${h}" rx="3" fill="${s.c}" data-anmes="${i}" data-tip="${s.n} · ${MESX[i]}|${med==='n'?money(v):nf(v)}"/>`:''}).join('')).join('')}</svg>`;
}
function anLineas(ser,med,W=900,H=260){
  const L=64,B=26,top=Math.max(...ser.flatMap(s=>s.v.filter(x=>x!=null)),1)*1.08,X=i=>L+(W-L-20)*i/11,Y=v=>H-B-v/top*(H-B-14);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Acumulado por mes">${[0,.5,1].map(t=>`<line x1="${L}" x2="${W}" y1="${H-B-t*(H-B-14)}" y2="${H-B-t*(H-B-14)}" class="gr"/><text x="${L-4}" y="${H-B-t*(H-B-14)+4}" text-anchor="end">${t?fmed(top*t/1.08,med):0}</text>`).join('')}${MES.map((m,i)=>`<text x="${X(i)}" y="${H-8}" text-anchor="middle">${m}</text>`).join('')}${ser.map(s=>{const pts=s.v.map((v,i)=>v==null?null:[X(i),Y(v)]).filter(Boolean);return `<polyline fill="none" stroke="${s.c}" stroke-width="2.5" stroke-linejoin="round" points="${pts.map(p=>p.join(',')).join(' ')}"/>${s.v.map((v,i)=>v==null?'':`<circle cx="${X(i)}" cy="${Y(v)}" r="4.5" fill="${s.c}" stroke="#fff" stroke-width="2" data-tip="${s.n} · hasta ${MESX[i]}|${med==='n'?money(v):nf(v)}"/>`).join('')}`}).join('')}</svg>`;
}
const anMini=(v,max,c)=>`<span style="display:inline-block;width:110px;vertical-align:middle"><span style="display:block;height:8px;border-radius:4px;background:${c};width:${Math.max(2,Math.min(100,Math.abs(v)/Math.max(max,1)*100))}%"></span></span>`;
function anTabla(cab,filas,extra=''){return `<div class="sc"><table class="mx"><tr>${cab.map((h,i)=>`<th${i?'':' style="text-align:left"'}>${h}</th>`).join('')}</tr>${filas.length?filas.join(''):`<tr><td colspan="${cab.length}">Sin datos</td></tr>`}</table></div>${extra}`}
const anFila=c=>`<tr>${c.map((x,i)=>`<td${i?'':' style="text-align:left"'}>${x}</td>`).join('')}</tr>`;
function vAnios(){
  if(!HS)return sinHist();
  const S=UI.an=Object.assign({sec:'res',med:'n',modo:'ytd',mes:-1,pm:'ase'},UI.an||{});PMODE=S.pm;
  const hojas=(HS.hojas||[]).map(h=>`<span class="b ${h.n?'g':'y'}">${esc(h.name)}: ${h.n?nf(h.n)+' líneas':h.mal?'sin las columnas esperadas':h.rep?'repetida (ya estaba en otro archivo)':'vacía'}</span>`).join(' ');
  const cab=`<details class="cmp"><summary>Hojas leídas del histórico (${(HS.hojas||[]).length})</summary><p>${hojas||'—'}</p>${HS.fallo&&HS.fallo.length?`<p class="nota" style="color:#b3261e">No se pudo descargar: ${HS.fallo.map(esc).join(', ')}.</p>`:''}</details>`;
  const D=anData();
  if(D.ys.length<2)return fuente()+cab+`<div class="card warn"><p>Para comparar años se necesitan ventas de al menos dos años. Hoy solo hay datos de <b>${D.ys.join(', ')||'ningún año'}</b>. Revise que cada archivo «histórico» tenga un año distinto (las líneas repetidas entre archivos se descartan).</p></div>`;
  const ys=D.ys;if(S.B==null||!ys.includes(S.B))S.B=ys[ys.length-1];if(S.A!=null&&ys.includes(S.A)&&S.A>=S.B)S.B=ys.find(y=>y>S.A);if(S.A==null||!ys.includes(S.A))S.A=ys[Math.max(ys.indexOf(S.B)-1,0)];
  const {A,B}=S,AG=anAgg(D,S),a=AG[A],b=AG[B],col=y=>PAL[ys.indexOf(y)%PAL.length],cm=D.cm,cd=D.cd;
  const cut=S.modo==='ytd'?`del 01/01 al ${String(cd).padStart(2,'0')}/${String(cm+1).padStart(2,'0')}`:'año completo';
  const per=(S.mes>=0?MESX[S.mes]+' · ':'')+cut;
  const sel=(k,lab,opts)=>`<label>${lab}<select data-an="${k}">${opts.map(([v,t])=>`<option value="${v}" ${String(S[k])===String(v)?'selected':''}>${t}</option>`).join('')}</select></label>`;
  const ctl=`<div class="card anctl np" style="display:flex;gap:12px;flex-wrap:wrap;align-items:end">${sel('A','Año base',ys.slice(0,-1).map(y=>[y,y]))}${sel('B','Comparar con',ys.filter(y=>y>S.A).map(y=>[y,y]))}${sel('modo','Período',[['ytd','Hasta la misma fecha ('+String(cd).padStart(2,'0')+'/'+String(cm+1).padStart(2,'0')+')'],['full','Año completo']])}${sel('mes','Mes',[[-1,'Todo el período'],...MESX.map((m,i)=>[i,m])])}${sel('pm','Medir los puntos por',[['ase','Asesor / área (como el reporte de ventas)'],['pre','Prefijo de factura']])}${sel('med','Medida (gráficos)',Object.entries(MEDN))}<button data-anxl-all="1" title="Excel con todas las secciones y los filtros activos">⬇ Informe completo en Excel</button><button data-anpdf="1">🖨 PDF</button></div>`;
  const SECS=[['res','🧭 Resumen'],['des','🔬 Desglose detallado'],['mes','📅 Meses y tendencia'],['are','🏢 Áreas y asesores'],['cli','👥 Clientes'],['pro','📦 Productos'],['rit','⏱ Ritmo de ventas'],['est','🌦 Estacionalidad'],['pre','🧾 Prefijos y cuadre']];
  const nav=`<div class="pills" style="margin:8px 0">${SECS.map(([k,t])=>`<button class="${S.sec===k?'on':''}" data-ansec="${k}">${t}</button>`).join('')}</div>`;
  const ctx={S,D,AG,A,B,a,b,col,per,ys};
  const body={des:anDes,res:anRes,mes:anMes,are:anAreas,cli:anCli,pro:anPro,rit:anRit,est:anEst,pre:anPre}[S.sec](ctx);
  const FL=[['fa','Área',S.fa],['fv','Asesor',S.fv],['fp','Producto',S.fp],['fc','Cliente',S.fc]].filter(x=>x[2]);
  const chips=FL.length?`<div class="card" style="padding:8px 12px"><b>Filtros activos:</b> ${FL.map(([k,l,v])=>`<span class="b g">${l}: ${esc(k==='fc'?(D.recs.find(r=>r.ck===v)?.t||v):k==='fp'?(D.recs.find(r=>r.cod===v)?.d||v):v)} <a href="#" data-anclr="${k}">✕</a></span>`).join(' ')} <a href="#" data-anclr="all">Quitar todos</a></div>`:'';
  return fuente()+cab+ctl+chips+nav+`<p class="nota">Período: <b>${per}</b> · comparando <b style="color:${col(A)}">${A}</b> contra <b style="color:${col(B)}">${B}</b>. Sigue los filtros de Área y Asesor de arriba. No incluye Subdistribución; el análisis por cliente excluye consumidor final.</p><div id="anbody">${body}</div>`;
}
function anRes({D,AG,A,B,a,b,col,per,ys,S}){
  const m=g=>({n:g.n,q:g.q,f:g.docs.size,c:g.cli.size,t:g.docs.size?g.n/g.docs.size:0,pc:g.cli.size?[...g.cli.values()].reduce((s,x)=>s+x.n,0)/g.cli.size:0}),ma=m(a),mb=m(b);
  const kp=(l,k,fm)=>{const v=vr(mb[k],ma[k]);return kpi(l,fm(mb[k]),`${A}: ${fm(ma[k])} · `+(v==null?'—':(v>=0?'▲ ':'▼ ')+pct(Math.abs(v))),v==null?'':v>=0?'g':'r')};
  const K=`<div class="kpis">${kp('Venta','n',short)}${kp('Unidades','q',nf)}${kp('Facturas','f',nf)}${kp('Clientes activos','c',nf)}${kp('Ticket por factura','t',short)}${kp('Venta por cliente','pc',short)}</div>`;
  const filas=[['Venta',y=>AG[y].n,short],['Unidades',y=>AG[y].q,nf],['Facturas',y=>AG[y].docs.size,nf],['Clientes activos',y=>AG[y].cli.size,nf],['Ticket por factura',y=>AG[y].docs.size?AG[y].n/AG[y].docs.size:0,short],['Venta por cliente',y=>AG[y].cli.size?[...AG[y].cli.values()].reduce((s,x)=>s+x.n,0)/AG[y].cli.size:0,short],['Días con venta',y=>AG[y].dias.size,nf],['Venta por día con venta',y=>AG[y].dias.size?AG[y].n/AG[y].dias.size:0,short]].map(([l,f,fm])=>anFila([l,...ys.map(y=>fm(f(y))),...ys.slice(1).map((y,i)=>flecha(vr(f(y),f(ys[i]))))]));
  const T=anTabla(['Indicador',...ys,...ys.slice(1).map((y,i)=>`${y} vs ${ys[i]}`)],filas);
  const cA=new Set(a.cli.keys()),cB=new Set(b.cli.keys()),ret=[...cB].filter(k=>cA.has(k)),nue=[...cB].filter(k=>!cA.has(k)),per_=[...cA].filter(k=>!cB.has(k));
  const antes=new Set();for(const y of ys)if(y<A)for(const k of AG[y].cli.keys())antes.add(k);
  const rea=nue.filter(k=>antes.has(k)),nuev=nue.filter(k=>!antes.has(k));
  const vB=k=>b.cli.get(k)?.n||0,vA=k=>a.cli.get(k)?.n||0;
  const cartera=`<div class="grid2"><div class="card"><h3>Movimiento de clientes ${A} → ${B}</h3>${anTabla(['Grupo','Clientes','Venta '+A,'Venta '+B],[anFila(['✅ Retenidos (compraron en ambos)',nf(ret.length),short(sum(ret,vA)),short(sum(ret,vB))]),anFila(['🆕 Nuevos (nunca antes)',nf(nuev.length),'—',short(sum(nuev,vB))]),anFila(['↩️ Reactivados (de años anteriores)',nf(rea.length),'—',short(sum(rea,vB))]),anFila(['⚠️ Perdidos (no compraron en '+B+')',nf(per_.length),short(sum(per_,vA)),'—'])],`<p class="nota">Retención de clientes: <b>${cA.size?pct(ret.length/cA.size):'—'}</b> · retención de venta: <b>${sum([...cA],vA)?pct(sum(ret,vA)/sum([...cA],vA)):'—'}</b> de lo que se vendía en ${A}.</p>`)}</div>
  <div class="card"><h3>Qué explica el cambio en la venta</h3>${(()=>{const d=b.n-a.n,cr=sum(ret,k=>vB(k)-vA(k)),cn=sum(nue,vB),cp=-sum(per_,vA);const mx=Math.max(Math.abs(cr),Math.abs(cn),Math.abs(cp),1);return anTabla(['Efecto','Valor',''],[anFila(['Clientes que siguen (más / menos compra)',(cr>=0?'+':'')+short(cr),anMini(cr,mx,cr>=0?'#1baf7a':'#d03b3b')]),anFila(['Clientes nuevos y reactivados','+'+short(cn),anMini(cn,mx,'#1baf7a')]),anFila(['Clientes perdidos','−'+short(-cp),anMini(cp,mx,'#d03b3b')]),anFila(['<b>Cambio total</b> (incluye consumidor final)',`<b>${d>=0?'+':'−'}${short(Math.abs(d))}</b>`,''])],`<p class="nota">El consumidor final no entra en los efectos por cliente, por eso la suma puede diferir del cambio total.</p>`)})()}</div></div>`;
  /* hallazgos */
  const H=[],mA=a.mN,mB=b.mN,lim=S.modo==='ytd'?D.cm:11;
  const ch=[];for(let i=0;i<=lim;i++)if(mA[i]>0&&mB[i]>0&&!(B===D.ya&&i===D.cm&&S.modo==='full'))ch.push([i,mB[i]/mA[i]-1]);
  if(S.mes<0&&ch.length>1){ch.sort((x,y)=>y[1]-x[1]);H.push(`📈 Mejor mes: <b>${MESX[ch[0][0]]}</b> (${(ch[0][1]>=0?'+':'')+pct(ch[0][1])} frente a ${A}). Mes más flojo: <b>${MESX[ch[ch.length-1][0]]}</b> (${(ch[ch.length-1][1]>=0?'+':'')+pct(ch[ch.length-1][1])}).`)}
  const ar=[...new Set([...a.area.keys(),...b.area.keys()])].map(k=>({k,d:(b.area.get(k)||0)-(a.area.get(k)||0),a:a.area.get(k)||0})).sort((x,y)=>y.d-x.d);
  if(ar.length>1){H.push(`🏢 Área que más aportó al cambio: <b>${esc(ar[0].k)}</b> (${ar[0].d>=0?'+':'−'}${short(Math.abs(ar[0].d))}). La que más cayó o menos creció: <b>${esc(ar[ar.length-1].k)}</b> (${ar[ar.length-1].d>=0?'+':'−'}${short(Math.abs(ar[ar.length-1].d))}).`)}
  const top=(g,n)=>{const v=[...g.cli.values()].map(x=>x.n).sort((x,y)=>y-x),t=v.reduce((s,x)=>s+x,0);return t?v.slice(0,n).reduce((s,x)=>s+x,0)/t:0};
  H.push(`🎯 Concentración: los 10 mayores clientes pesaban <b>${pct(top(a,10))}</b> de la venta en ${A} y <b>${pct(top(b,10))}</b> en ${B}${top(b,10)>top(a,10)?' (más dependencia de pocos clientes)':' (menos dependencia)'}.`);
  H.push(`👥 ${nf(nuev.length)} clientes nuevos aportaron ${short(sum(nuev,vB))} en ${B}; se perdieron ${nf(per_.length)} clientes que vendían ${short(sum(per_,vA))} en ${A}.`);
  const tk=vr(mb.t,ma.t),cl=vr(mb.c,ma.c);if(tk!=null&&cl!=null)H.push(`🧾 La venta cambió por dos vías: clientes activos <b>${cl>=0?'+':''}${pct(cl)}</b> y ticket por factura <b>${tk>=0?'+':''}${pct(tk)}</b>.`);
  const pr=[...new Set([...a.pro.keys(),...b.pro.keys()])].map(k=>({k,d:(b.pro.get(k)?.n||0)-(a.pro.get(k)?.n||0),nom:(b.pro.get(k)||a.pro.get(k)).nom})).sort((x,y)=>y.d-x.d);
  if(pr.length)H.push(`📦 Producto que más sumó: <b>${esc(nomP(pr[0].nom))}</b> (+${short(pr[0].d)}). El que más restó: <b>${esc(nomP(pr[pr.length-1].nom))}</b> (−${short(Math.abs(pr[pr.length-1].d))}).`);
  return K+`<div class="card"><h3>Hallazgos automáticos</h3><ul class="hall">${H.map(h=>`<li>${h}</li>`).join('')}</ul></div><div class="card"><h3>Todos los años</h3>${T}</div>`+cartera;
}
const nomP=d=>String(d).replace(/^\S+\s*/,'').trim()||String(d);
function anMes({D,AG,A,B,col,ys,S}){
  const med=S.med,ser=ys.map(y=>({n:y,c:col(y),v:cmed(AG[y],med)}));
  const acum=ys.map(y=>{let t=0;const v=cmed(AG[y],med).map((x,i)=>{t+=x;return (S.modo==='ytd'&&y===D.ya&&i>D.cm)||(y===D.ya&&S.modo==='full'&&i>D.cm)?null:t});return {n:y,c:col(y),v}});
  const leg=ys.map(y=>`<span style="margin-right:12px"><i style="display:inline-block;width:12px;height:12px;border-radius:3px;background:${col(y)};vertical-align:-1px"></i> ${y}</span>`).join('');
  const meses=`<div class="pills" style="margin:6px 0"><button class="${S.mes<0?'on':''}" data-anmes="-1">Todo</button>${MES.map((m,i)=>`<button class="${S.mes===i?'on':''}" data-anmes="${i}">${m}</button>`).join('')}</div>`;
  const tot=y=>sum(cmed(AG[y],med),x=>x);
  const filas=MESX.map((m,i)=>{const v=y=>cmed(AG[y],med)[i];return anFila([m+(D.ya&&ys.includes(D.ya)&&i===D.cm?'*':''),...ys.map(y=>v(y)?fmedF(v(y),med):'—'),...ys.slice(1).map((y,j)=>v(y)&&v(ys[j])&&!(y===D.ya&&i===D.cm)?flecha(vr(v(y),v(ys[j]))):'—')])}).concat([anFila(['<b>Total</b>',...ys.map(y=>`<b>${fmedF(tot(y),med)}</b>`),...ys.slice(1).map((y,j)=>flecha(vr(tot(y),tot(ys[j]))))])]);
  return `<div class="card"><h3>${MEDN[med]} por mes</h3><p class="nota">${leg} · toque un mes para ver el detalle de ese mes en todas las vistas.</p>${meses}<div style="display:block;width:100%">${anBarras(ser,med)}</div></div>
  <div class="card"><h3>Acumulado del año · ${MEDN[med]}</h3><p class="nota">${leg}</p><div style="display:block;width:100%">${anLineas(acum,med)}</div></div>
  <div class="card"><h3>Tabla mes a mes</h3>${anTabla(['Mes',...ys,...ys.slice(1).map((y,j)=>`${y} vs ${ys[j]}`)],filas,`<p class="nota">*${MESX[D.cm]} ${D.ya} es parcial (hasta el ${String(D.cd).padStart(2,'0')}/${String(D.cm+1).padStart(2,'0')}); no se compara.</p>`)}</div>`;
}
const fmedF=(v,med)=>med==='n'?money(v):nf(v);
function anPre({D,A,B,S}){
  const PM=pfxMapa(),filtro=r=>!((S.modo==='ytd'&&(r.mo>D.cm||(r.mo===D.cm&&r.dd>D.cd)))||(S.mes>=0&&r.mo!==S.mes)||(S.fv&&r.v!==S.fv)||(S.fp&&r.cod!==S.fp)||(S.fc&&r.ck!==S.fc));
  const T={ase:{},pre:{}},pf=new Map(),st=new Map(),px=new Set();
  for(const r of D.recs){if(!filtro(r))continue;if(r.y!==A&&r.y!==B)continue;
    for(const [m,a] of [['ase',r.a==='Externos'?'Logística y Externos':r.a],['pre',r.ap]]){const o=T[m][a]=T[m][a]||{[A]:0,[B]:0};o[r.y]+=r.n}
    let o=pf.get(r.pf);if(!o)pf.set(r.pf,o={[A]:0,[B]:0,docs:new Set()});o[r.y]+=r.n;px.add(r.pf);
    if(r.st!=='Factura'){const k=r.st;let q=st.get(k);if(!q)st.set(k,q={[A]:0,[B]:0,n:0});q[r.y]+=r.n;q.n++}}
  const pts=[...new Set([...Object.keys(T.ase),...Object.keys(T.pre)])].sort(),g=(m,p,y)=>(T[m][p]||{})[y]||0;
  const dif=(x,y)=>(x-y>=0?'+':'−')+short(Math.abs(x-y));
  const C=anTabla(['Punto',A+' por asesor',A+' por prefijo','Diferencia',B+' por asesor',B+' por prefijo','Diferencia'],pts.map(p=>`<tr><td style="text-align:left">${esc(p)}</td><td>${money(g('ase',p,A))}</td><td>${money(g('pre',p,A))}</td><td>${dif(g('pre',p,A),g('ase',p,A))}</td><td>${money(g('ase',p,B))}</td><td>${money(g('pre',p,B))}</td><td>${dif(g('pre',p,B),g('ase',p,B))}</td></tr>`),`<p class="nota">Mismo total, repartido de dos formas: «por asesor» sigue la hoja Asesores (aquí «Externos» se muestra como «Logística y Externos» para poder compararlo); «por prefijo» sigue la equivalencia de abajo. Los totales de ambas columnas son iguales.</p>`);
  const PX=[...pf.entries()].sort((x,y)=>Math.abs(y[1][B])-Math.abs(x[1][B]));
  const TP=anTabla(['Prefijo','Punto que le asigna',A,B],PX.map(([k,o])=>`<tr><td style="text-align:left">${esc(k)}</td><td><select data-pfxm="${esc(k)}">${[...PFX_PUNTOS].map(p=>`<option value="${esc(p)}"${(PM[k]||'Sin clasificar')===p?' selected':''}>${esc(p)}</option>`).join('')}</select></td><td>${money(o[A])}</td><td>${money(o[B])}</td></tr>`),'<p class="nota">DMC PNC = Placa Centro, DMC DART = Artesano y NCCL PNCA = Placa Centro son supuestos por confirmar. Los cambios se guardan en este navegador.</p>');
  const TS=anTabla(['Cómo se cruzó la devolución / nota','Líneas','Valor '+A,'Valor '+B],[...st.entries()].map(([k,o])=>`<tr><td style="text-align:left">${esc(k)}</td><td>${nf(o.n)}</td><td>${money(o[A])}</td><td>${money(o[B])}</td></tr>`),'<p class="nota"><b>Exacta</b>: misma factura (cliente, producto, cantidad y valor) anterior a la devolución. <b>Por su prefijo</b>: no se halló la factura y se usa el punto de su propio prefijo. <b>Probable</b>: mismo cliente y producto, pero no la misma cantidad o valor. <b>Sin origen</b>: no se pudo ubicar.</p>');
  return `<div class="card"><h3>Cuadre: por asesor vs por prefijo</h3>${C}</div><div class="card"><h3>Equivalencia de prefijos</h3>${TP}</div><div class="card"><h3>Devoluciones y notas crédito</h3>${TS}</div>`;
}
function anAreas({AG,A,B,a,b,col,S}){
  const mk=(ga,gb)=>[...new Set([...ga.keys(),...gb.keys()])].map(k=>({k,a:ga.get(k)||0,b:gb.get(k)||0})).map(o=>({...o,d:o.b-o.a,v:vr(o.b,o.a)}));
  const ar=mk(a.area,b.area).sort((x,y)=>y.b-x.b),tb=b.n||1,mx=Math.max(...ar.map(o=>Math.abs(o.d)),1);
  const TA=anTabla(['Punto de venta',A,B,'Cambio $','Cambio %','Aporte al cambio','Part. '+B],ar.map(o=>anFila([`<a href="#" data-andr="are|${esc(o.k)}">${esc(o.k)}</a>`,money(o.a),money(o.b),(o.d>=0?'+':'−')+short(Math.abs(o.d)),flecha(o.v),anMini(o.d,mx,o.d>=0?'#1baf7a':'#d03b3b'),pct(o.b/tb)])));
  const own=duenos(),ve=mk(a.ven,b.ven).sort((x,y)=>y.b-x.b);
  const ordena=S.ord||'b';if(ordena==='d')ve.sort((x,y)=>y.d-x.d);else if(ordena==='dn')ve.sort((x,y)=>x.d-y.d);
  const TV=anTabla(['Asesor','Área actual del asesor',A,B,'Cambio $','Cambio %','Part. '+B],ve.slice(0,40).map(o=>anFila([`<a href="#" data-andr="ase|${esc(o.k)}">${esc(o.k)}</a>`,esc(own.get(o.k)?.a||'(ya no está / sin área)'),money(o.a),money(o.b),(o.d>=0?'+':'−')+short(Math.abs(o.d)),flecha(o.v),pct(o.b/tb)])));
  const ord=`<label>Ordenar asesores por <select data-an="ord">${[['b','Venta '+B],['d','Mayor crecimiento $'],['dn','Mayor caída $']].map(([v,t])=>`<option value="${v}" ${ordena===v?'selected':''}>${t}</option>`).join('')}</select></label>`;
  const AH=store.get('asigHist',{}),sinP=mk(a.ven,b.ven).filter(o=>(o.a||o.b)&&areaVend(o.k,AH,own.get(o.k))==='Sin punto asignado').sort((x,y)=>y.a+y.b-x.a-x.b).slice(0,25),pts=[...new Set([...(M.asig?M.asig.values():[])])].sort();
  const asigC=sinP.length?`<div class="card warn"><h3>Vendedores sin punto asignado (${sinP.length})</h3><p class="nota">Estos vendedores no están en la hoja «Asesores» del Excel (por ejemplo, asesores que ya no trabajan). Su venta no se puede ubicar en un punto. Si usted sabe a qué punto pertenecían, asígnelo aquí y el comparativo los cuenta en ese punto (queda guardado en este navegador).</p>${anTabla(['Vendedor',A,B,'Asignar a'],sinP.map(o=>anFila([esc(o.k),money(o.a),money(o.b),`<select data-anasig="${esc(o.k)}"><option value="">Elegir punto…</option>${pts.map(p=>`<option>${esc(p)}</option>`).join('')}</select>`])))}</div>`:'';
  return asigC+`<div class="card"><h3>Por punto de venta</h3>${TA}<p class="nota">Igual que en el reporte de ventas: cada venta cuenta en el punto que la hoja «Asesores» del Excel le asigna al vendedor (venta neta, con devoluciones), y se aplica igual a todos los años. Los vendedores que no están en esa hoja aparecen como «Sin punto asignado», como «sin asignar» en el reporte. No incluye Subdistribución.</p></div><div class="card"><h3>Por asesor (los 40 mayores)</h3>${ord}${TV}</div>`;
}
function anCli({D,AG,A,B,a,b,col,ys,S}){
  const tB=sum([...b.cli.values()],x=>x.n)||1,tA=sum([...a.cli.values()],x=>x.n)||1;
  const pareto=g=>{const v=[...g.cli.values()].map(x=>x.n).sort((x,y)=>y-x),t=v.reduce((s,x)=>s+x,0)||1,c=n=>pct(v.slice(0,n).reduce((s,x)=>s+x,0)/t);return [c(10),c(50),c(100),nf(v.length)]};
  const PA=pareto(a),PB=pareto(b);
  const bandas=[['Más de $50 M',5e7,1e12],['$10 M a $50 M',1e7,5e7],['$1 M a $10 M',1e6,1e7],['Menos de $1 M',-1e12,1e6]];
  const TB=anTabla(['Tamaño del cliente (venta del período)','Clientes '+A,'Venta '+A,'Clientes '+B,'Venta '+B],bandas.map(([l,lo,hi])=>{const f=(g)=>{const x=[...g.cli.values()].filter(c=>c.n>=lo&&c.n<hi);return [nf(x.length),short(sum(x,c=>c.n))]};return anFila([l,...f(a),...f(b)])}));
  const m=[...new Set([...a.cli.keys(),...b.cli.keys()])].map(k=>({k,t:(b.cli.get(k)||a.cli.get(k)).t,a:a.cli.get(k)?.n||0,b:b.cli.get(k)?.n||0,fa:a.cli.get(k)?.f||0})).map(o=>({...o,d:o.b-o.a}));
  const L=(arr,f)=>anTabla(['Cliente',A,B,'Cambio'],arr.slice(0,15).map(o=>anFila([`<a href="#" data-cli="${esc(o.k)}">${esc(nomLimpio(o.t))}</a> <a href="#" data-andr="cli|${esc(o.k)}" title="Ver solo este cliente en todo el informe">🔎</a>`,money(o.a),money(o.b),f(o)])));
  const up=o=>`<span class="up">+${money(o.d)}</span>`,dn=o=>`<span class="down">−${money(Math.abs(o.d))}</span>`;
  const topB=[...m].sort((x,y)=>y.b-x.b);
  return `<div class="grid2"><div class="card"><h3>Concentración de la venta</h3>${anTabla(['Indicador',A,B],[anFila(['Clientes activos',PA[3],PB[3]]),anFila(['Peso de los 10 mayores',PA[0],PB[0]]),anFila(['Peso de los 50 mayores',PA[1],PB[1]]),anFila(['Peso de los 100 mayores',PA[2],PB[2]])])}</div><div class="card"><h3>Clientes por tamaño</h3>${TB}</div></div>
  <div class="card"><h3>Buscar un cliente en todos los años</h3><input id="ancli" placeholder="Nombre o NIT del cliente" style="width:100%;max-width:420px"><div id="ancres" style="margin-top:8px">${anBuscaCli('',D,S)}</div></div>
  <div class="card"><h3>15 mayores clientes en ${B}</h3>${L(topB,o=>o.a?flecha(vr(o.b,o.a)):'<span class="up">nuevo</span>')}</div>
  <div class="grid2"><div class="card"><h3>Los que más crecieron</h3>${L([...m].filter(o=>o.a&&o.b&&o.d>0).sort((x,y)=>y.d-x.d),up)}</div><div class="card"><h3>Los que más bajaron</h3>${L([...m].filter(o=>o.a&&o.b&&o.d<0).sort((x,y)=>x.d-y.d),dn)}</div></div>
  <div class="grid2"><div class="card"><h3>Nuevos en ${B}</h3>${L([...m].filter(o=>!o.a&&o.b).sort((x,y)=>y.b-x.b),up)}</div><div class="card"><h3>Compraron en ${A} y no en ${B}</h3>${anTabla(['Cliente',A,'Última compra en '+A],[...m].filter(o=>o.a&&!o.b).sort((x,y)=>y.a-x.a).slice(0,15).map(o=>anFila([`<a href="#" data-cli="${esc(o.k)}">${esc(nomLimpio(o.t))}</a> <a href="#" data-andr="cli|${esc(o.k)}" title="Ver solo este cliente en todo el informe">🔎</a>`,money(o.a),o.fa?dlabel(o.fa)+'/'+A:'—'])))}</div></div>`;
}
function anBuscaCli(q,D,S){
  q=q.trim().toLowerCase();if(q.length<3)return '<p class="nota">Escriba al menos 3 letras para ver su historia año por año.</p>';
  const m=new Map();for(const r of D.recs){if(anon(r.t)||!String(r.t).toLowerCase().includes(q))continue;const k=cid(r.t);let o=m.get(k);if(!o)m.set(k,o={k,t:r.t,y:{}});o.y[r.y]=(o.y[r.y]||0)+r.n}
  const arr=[...m.values()].sort((x,y)=>sum(Object.values(y.y),z=>z)-sum(Object.values(x.y),z=>z)).slice(0,20);
  return anTabla(['Cliente',...D.ys,'Total'],arr.map(o=>anFila([`<a href="#" data-cli="${esc(o.k)}">${esc(nomLimpio(o.t))}</a>`,...D.ys.map(y=>o.y[y]?money(o.y[y]):'—'),`<b>${money(sum(Object.values(o.y),z=>z))}</b>`])),'<p class="nota">Venta de año completo de cada año (no sigue el filtro de período).</p>');
}
function anPro({D,AG,A,B,a,b,col,ys}){
  const m=[...new Set([...a.pro.keys(),...b.pro.keys()])].map(k=>{const pa=a.pro.get(k),pb=b.pro.get(k);return {k,nom:(pb||pa).nom,a:pa?.n||0,b:pb?.n||0,qa:pa?.q||0,qb:pb?.q||0,d:(pb?.n||0)-(pa?.n||0)}});
  const L=(arr,f)=>anTabla(['Producto',A,B,'Unid. '+A,'Unid. '+B,'Cambio'],arr.slice(0,20).map(o=>anFila([`<a href="#" data-andr="pro|${esc(o.k)}">${esc(nomP(o.nom))}</a> <small>${esc(o.k)}</small>`,money(o.a),money(o.b),nf(o.qa),nf(o.qb),f(o)])));
  const up=o=>`<span class="up">+${short(o.d)}</span>`,dn=o=>`<span class="down">−${short(Math.abs(o.d))}</span>`;
  const fam=new Map();for(const [g,y] of[[a,A],[b,B]])for(const [k,p] of g.pro){const f=(k[0]||'?').toUpperCase();let o=fam.get(f);if(!o)fam.set(f,o={a:0,b:0,n:0});o[y===A?'a':'b']+=p.n;o.n++}
  const FA=anTabla(['Familia (letra del código)',A,B,'Cambio %','Aporte'],[...fam.entries()].sort((x,y)=>y[1].b-x[1].b).slice(0,12).map(([k,o])=>anFila([k,money(o.a),money(o.b),flecha(vr(o.b,o.a)),(o.b-o.a>=0?'+':'−')+short(Math.abs(o.b-o.a))])));
  return `<div class="card"><h3>Buscar un producto en todos los años</h3><input id="anpro" placeholder="Código o nombre del producto" style="width:100%;max-width:420px"><div id="anpres" style="margin-top:8px">${anBuscaPro('',D)}</div></div>
  <div class="card"><h3>20 productos que más venden en ${B}</h3>${L([...m].sort((x,y)=>y.b-x.b),o=>o.a?flecha(vr(o.b,o.a)):'<span class="up">nuevo</span>')}</div>
  <div class="grid2"><div class="card"><h3>Los que más crecieron</h3>${L([...m].filter(o=>o.d>0).sort((x,y)=>y.d-x.d),up)}</div><div class="card"><h3>Los que más cayeron</h3>${L([...m].filter(o=>o.d<0).sort((x,y)=>x.d-y.d),dn)}</div></div>
  <div class="grid2"><div class="card"><h3>Productos nuevos en ${B}</h3>${L([...m].filter(o=>!o.a&&o.b).sort((x,y)=>y.b-x.b),up)}</div><div class="card"><h3>Vendían en ${A} y ya no en ${B}</h3>${L([...m].filter(o=>o.a&&!o.b).sort((x,y)=>y.a-x.a),dn)}</div></div>
  <div class="card"><h3>Por familia de producto</h3>${FA}<p class="nota">La familia se toma de la primera letra del código del producto (P, T…).</p></div>`;
}
function anBuscaPro(q,D){
  q=q.trim().toLowerCase();if(q.length<3)return '<p class="nota">Escriba al menos 3 letras para ver el producto año por año.</p>';
  const m=new Map();for(const r of D.recs){if(!(r.d.toLowerCase().includes(q)))continue;let o=m.get(r.cod);if(!o)m.set(r.cod,o={nom:r.d,y:{},q:{}});o.y[r.y]=(o.y[r.y]||0)+r.n;o.q[r.y]=(o.q[r.y]||0)+r.q}
  const arr=[...m.entries()].sort((x,y)=>sum(Object.values(y[1].y),z=>z)-sum(Object.values(x[1].y),z=>z)).slice(0,20);
  return anTabla(['Producto',...D.ys.map(y=>y+' $'),...D.ys.map(y=>y+' unid.')],arr.map(([k,o])=>anFila([`${esc(nomP(o.nom))} <small>${esc(k)}</small>`,...D.ys.map(y=>o.y[y]?money(o.y[y]):'—'),...D.ys.map(y=>o.q[y]?nf(o.q[y]):'—')])),'<p class="nota">Año completo de cada año.</p>');
}
function anRit({D,AG,A,B,col,ys,S}){
  const leg=ys.map(y=>`<span style="margin-right:12px"><i style="display:inline-block;width:12px;height:12px;border-radius:3px;background:${col(y)};vertical-align:-1px"></i> ${y}</span>`).join('');
  const prom=(g,i)=>g.wdD[i].size?g.wd[i]/g.wdD[i].size:0;
  const W=900,H=240,L=64,B_=26,top=Math.max(...ys.flatMap(y=>DSEM.map((_,i)=>prom(AG[y],i))),1)*1.1,gw=(W-L)/7,bw=Math.min(34,(gw-14)/ys.length);
  const svg=`<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Venta promedio por día de la semana">${[0,.5,1].map(t=>`<line x1="${L}" x2="${W}" y1="${H-B_-t*(H-B_-14)}" y2="${H-B_-t*(H-B_-14)}" class="gr"/><text x="${L-4}" y="${H-B_-t*(H-B_-14)+4}" text-anchor="end">${t?short(top*t/1.1):0}</text>`).join('')}${DSEM.map((d,i)=>`<text x="${L+i*gw+gw/2}" y="${H-8}" text-anchor="middle">${d}</text>`).join('')}${ys.map((y,j)=>DSEM.map((_,i)=>{const v=prom(AG[y],i),h=v/top*(H-B_-14);return v>0?`<rect x="${L+i*gw+(gw-bw*ys.length)/2+j*bw}" y="${H-B_-h}" width="${bw-2}" height="${h}" rx="3" fill="${col(y)}" data-tip="${y} · ${DSEM[i]}|Promedio por día: ${money(v)}|${AG[y].wdD[i].size} días con venta"/>`:''}).join('')).join('')}</svg>`;
  const TS=anTabla(['Indicador',...ys],[anFila(['Días con venta',...ys.map(y=>nf(AG[y].dias.size))]),anFila(['Venta promedio por día con venta',...ys.map(y=>short(AG[y].dias.size?AG[y].n/AG[y].dias.size:0))]),anFila(['Mejor día',...ys.map(y=>{const e=[...AG[y].dias.entries()].sort((p,q)=>q[1]-p[1])[0];return e?`${dlabel(e[0])} · ${short(e[1])}`:'—'})]),anFila(['Días de 1 al 10 del mes',...ys.map(y=>pct(AG[y].ter[0]/(AG[y].n||1)))]),anFila(['Días de 11 al 20',...ys.map(y=>pct(AG[y].ter[1]/(AG[y].n||1)))]),anFila(['Días de 21 al fin de mes',...ys.map(y=>pct(AG[y].ter[2]/(AG[y].n||1)))])]);
  const TD=anTabla(['Día de la semana',...ys.map(y=>y+' · promedio'),'Cambio '+B+' vs '+A],DSEM.map((d,i)=>anFila([d,...ys.map(y=>prom(AG[y],i)?short(prom(AG[y],i)):'—'),flecha(vr(prom(AG[B],i),prom(AG[A],i)))])));
  return `<div class="card"><h3>Venta promedio por día de la semana</h3><p class="nota">${leg}</p><div style="display:block;width:100%">${svg}</div>${TD}</div><div class="card"><h3>Ritmo del período</h3>${TS}<p class="nota">El promedio divide la venta entre los días en que hubo ventas, así no se afecta por festivos o domingos.</p></div>`;
}
function anEst({D,AG,A,B,col,ys,S}){
  const compl=ys.filter(y=>y<D.ya),base=compl.length?compl:ys;
  const idx=Array(12).fill(0),med=S.med==='n'?'n':S.med;
  const sh=y=>{const v=cmed(AG[y],med),t=v.reduce((s,x)=>s+x,0)/12||1;return v.map(x=>x/t)};
  base.forEach(y=>{const s=sh(y);s.forEach((x,i)=>idx[i]+=x/base.length)});
  const color=v=>{if(!v)return '#f1f3f2';const t=Math.max(-1,Math.min(1,v-1));return t>=0?`rgba(27,175,122,${.15+t*.7})`:`rgba(208,59,59,${.15+(-t)*.7})`};
  const H=anTabla(['Año',...MES],ys.map(y=>{const v=cmed(AG[y],med),t=v.reduce((s,x)=>s+x,0)/12||1,parcial=y===D.ya&&S.modo==='ytd';return `<tr><td style="text-align:left"><b>${y}</b>${parcial?' *':''}</td>${v.map((x,i)=>`<td style="background:${parcial&&i>D.cm?'#f1f3f2':color(x/t)};text-align:center" title="${MESX[i]} ${y}: ${fmedF(x,med)}">${x&&!(parcial&&i>D.cm)?(x/t*100).toFixed(0):'—'}</td>`).join('')}</tr>`}),`<p class="nota">100 = el promedio mensual de ese año. Verde: mes por encima del promedio; rojo: por debajo. *El año en curso es parcial: su promedio se calcula con los meses que van.</p>`);
  const ord=idx.map((v,i)=>({i,v})).sort((x,y)=>y.v-x.v);
  const IX=anTabla(['Mes','Índice estacional','',''],idx.map((v,i)=>anFila([MESX[i],(v*100).toFixed(0),anMini(v,1.4,v>=1?'#1baf7a':'#d03b3b'),v>=1.1?'🔥 mes fuerte':v<=.9?'🧊 mes flojo':'normal'])),`<p class="nota">Promedio de ${base.map(y=>y).join(', ')} (${compl.length?'años completos':'incluye el año en curso'}). Útil para fijar metas y planear inventario.</p>`);
  return `<div class="card"><h3>Mapa de calor de meses · ${MEDN[med]}</h3>${H}</div><div class="grid2"><div class="card"><h3>Índice estacional</h3>${IX}</div><div class="card"><h3>Meses más fuertes y más flojos</h3>${anTabla(['Posición','Mes','Índice'],[...ord.slice(0,3).map((o,k)=>anFila(['🔝 '+(k+1),MESX[o.i],(o.v*100).toFixed(0)])),...ord.slice(-3).reverse().map((o,k)=>anFila(['🔻 '+(k+1),MESX[o.i],(o.v*100).toFixed(0)]))])}</div></div>`;
}
document.addEventListener('change',e=>{if(e.target.dataset?.anasig&&e.target.value){const m=store.get('asigHist',{});m[e.target.dataset.anasig]=e.target.value;store.set('asigHist',m);render(true);return}const k=e.target.dataset?.an;if(!k)return;const v=e.target.value;UI.an=UI.an||{};UI.an[k]=['A','B','mes'].includes(k)?+v:v;if(k==='B'&&UI.an.A>=UI.an.B)UI.an.A=null;render(true)});
document.addEventListener('click',e=>{const s=e.target.closest('[data-ansec]');if(s){UI.an=UI.an||{};UI.an.sec=s.dataset.ansec;render(true);return}const fx=e.target.closest('[data-fxl],[data-fpdf]');if(fx){const c=clientes().find(x=>x.k===UI.cli);if(c){if(fx.dataset.fxl)excelFicha(c);else window.print()}return}const dr=e.target.closest('[data-andr]');if(dr){e.preventDefault();const [d,...kk]=dr.dataset.andr.split('|');UI.an=UI.an||{};UI.an[{are:'fa',ase:'fv',pro:'fp',cli:'fc'}[d]]=kk.join('|');UI.an.sec='des';render(true);scrollTo(0,0);return}const cl=e.target.closest('[data-anclr]');if(cl){UI.an=UI.an||{};if(cl.dataset.anclr==='all')UI.an.fa=UI.an.fv=UI.an.fp=UI.an.fc='';else UI.an[cl.dataset.anclr]='';render(true);return}if(e.target.closest('[data-anxl-all]')){excelComparativo();return}if(e.target.closest('[data-anpdf]')){window.print();return}const xl=e.target.closest('[data-anxl]');if(xl&&window.ANX){xlsx(window.ANX.n,window.ANX.r,'Comparativo');return}const m=e.target.closest('[data-anmes]');if(m){UI.an=UI.an||{};UI.an.mes=+m.dataset.anmes;if(UI.tab==='anios')render(true)}});
document.addEventListener('input',e=>{if(e.target.id==='ancli'){const r=$('#ancres');if(r)r.innerHTML=anBuscaCli(e.target.value,anData(),UI.an)}if(e.target.id==='anpro'){const r=$('#anpres');if(r)r.innerHTML=anBuscaPro(e.target.value,anData())}});

/* ========== top clientes: del mejor al peor, con la escala de tiempo móvil ========== */
function topDatos(){
  const A=enAlcance(),n=nmes(),e=Math.min(UI.te==null?n-1:UI.te,n-1),ts=Math.min(UI.ts==null?Math.max(e-2,0):UI.ts,e),w=0;
  const val=(c,a,b)=>{let s=0;for(let i=Math.max(a,0);i<=b&&i<n;i++)s+=c.mm[i].n;return s};
  const ini=k=>ts;
  const rank=k=>{const L=A.map(c=>({c,v:val(c,ini(k),k)})).filter(x=>x.v>0).sort((a,b)=>b.v-a.v||b.c.total-a.c.total);const m=new Map();L.forEach((x,i)=>m.set(x.c.k,{p:i+1,v:x.v}));return {L,m}};
  return {A,n,e,ts,w,rank,ini,val};
}
let TSL='';
function vTop(solo){
  if(!HS)return sinHist();
  const D=topDatos(),{n,e,ts,w}=D,cur=D.rank(e),prev=e>0?D.rank(e-1):{L:[],m:new Map()},tot=sum(cur.L,x=>x.v),a0=D.ini(e);
  let ac0=0;cur.L.forEach((x,i)=>{x.p=i+1;ac0+=x.v;x.ac=ac0});
  const nomT=c=>nomLimpio(c.t),q=(UI.tq||'').toLowerCase().split(/\s+/).filter(Boolean);
  const rows=cur.L.filter(x=>q.every(t=>(x.c.t+' '+(x.c.al||'')).toLowerCase().includes(t)));
  const PP=50,pags=Math.max(Math.ceil(rows.length/PP),1),pg=Math.min(UI.tp||0,pags-1);
  const mf=k=>MES[k]+(k===n-1?'*':''),perT=(k)=>ts===k?mf(k):mf(ts)+' a '+mf(k);
  const camb=(id,p)=>{const o=prev.m.get(id);if(!o)return e<=ts?'—':'<span class="up">★ nuevo</span>';const d=o.p-p;return d>0?`<span class="up">▲ ${d}</span>`:d<0?`<span class="down">▼ ${-d}</span>`:'<span class="mut">＝</span>'};
  const tabla=`<div class="sc"><table class="mx"><tr><th>Puesto</th><th style="text-align:left">Cambio</th><th style="text-align:left">Cliente</th><th>Comprado (${perT(e)})</th><th>% del total</th><th>% acumulado</th><th>Antes (${e>ts?perT(e-1):'—'})</th><th>Variación</th><th>Estado</th><th>Lo atendió</th></tr>
  ${rows.slice(pg*PP,pg*PP+PP).map(x=>{const o=prev.m.get(x.c.k),var_=o&&o.v>0?x.v/o.v-1:null;return `<tr><td><b>${x.p}</b></td><td style="text-align:left;white-space:nowrap">${camb(x.c.k,x.p)}${o&&o.p!==x.p?` <small class="mut">(era ${o.p})</small>`:''}</td><td style="text-align:left"><a href="#" data-cli="${esc(x.c.k)}">${esc(nomT(x.c))}</a>${x.c.al?' 🔗':''}</td><td>${money(x.v)}</td><td>${tot?pct(x.v/tot):'—'}</td><td>${tot?pct(x.ac/tot):'—'}</td><td>${o?money(o.v):'—'}</td><td>${flecha(var_)}</td><td>${cbadge(x.c.est)}</td><td>${esc(x.c.v||'')}</td></tr>`}).join('')}</table></div>
  <div class="pag"><button data-tpg="${pg-1}" ${pg?'':'disabled'}>‹ Anterior</button><span>Página ${pg+1} de ${pags} · ${rows.length.toLocaleString('es-CO')} clientes · ${money(tot)} en el período</span><button data-tpg="${pg+1}" ${pg<pags-1?'':'disabled'}>Siguiente ›</button></div>`;
  /* gráfico de puestos de los 10 mejores a lo largo del tiempo */
  const top10=cur.L.slice(0,10),k0=Math.max(ts,e-11),ks=[];for(let k=k0;k<=e;k++)ks.push(k);
  const rk=new Map(ks.map(k=>[k,k===e?cur:D.rank(k)])),MAXP=15,W=900,H=320,L=34,R=230,B=26,X=i=>L+i*(W-L-R)/Math.max(ks.length-1,1),Y=p=>14+(Math.min(p,MAXP+1)-1)*(H-B-20)/MAXP;
  const bump=ks.length<2?'<p class="nota">Mueva la escala hasta un mes posterior a enero para ver cómo cambian los puestos.</p>':`<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Puesto de los 10 mejores clientes mes a mes">
  ${[1,5,10,15].map(p=>`<line x1="${L}" x2="${W-R}" y1="${Y(p)}" y2="${Y(p)}" class="gr"/><text x="${L-8}" y="${Y(p)+4}" text-anchor="end">${p}</text>`).join('')}
  ${ks.map((k,i)=>`<text x="${X(i)}" y="${H-6}" text-anchor="middle">${mf(k)}</text>`).join('')}
  ${top10.map((x,j)=>{const col=PAL[j%PAL.length],pts=ks.map((k,i)=>{const o=rk.get(k).m.get(x.c.k);return {i,k,p:o?o.p:null,v:o?o.v:0}});
    const path=pts.map((s,i)=>s.p==null?'':(i&&pts[i-1].p!=null?'L':'M')+X(s.i).toFixed(1)+' '+Y(s.p).toFixed(1)).join('');
    return `<path d="${path}" fill="none" stroke="${col}" stroke-width="2.5"/>${pts.filter(s=>s.p!=null).map(s=>`<circle cx="${X(s.i)}" cy="${Y(s.p)}" r="${s.p>MAXP?3:4.5}" fill="${s.p>MAXP?'#fff':col}" stroke="${col}" stroke-width="2" data-tip="${esc(nomLimpio(x.c.t))}|${perT(s.k)}: puesto ${s.p}|${money(s.v)}"/>`).join('')}<text x="${W-R+10}" y="${Y(pts.at(-1).p||MAXP+1)+4}" fill="currentColor">${x.p}. ${esc(corto(x.c.t,28))}</text>`}).join('')}</svg>`;
  const subes=cur.L.filter(x=>{const o=prev.m.get(x.c.k);return o&&o.p>x.p&&x.p<=50}).sort((a,b)=>(prev.m.get(b.c.k).p-b.p)-(prev.m.get(a.c.k).p-a.p)).slice(0,3),bajas=cur.L.filter(x=>{const o=prev.m.get(x.c.k);return o&&o.p<x.p&&o.p<=50}).sort((a,b)=>(b.p-prev.m.get(b.c.k).p)-(a.p-prev.m.get(a.c.k).p)).slice(0,3),nuevos=cur.L.filter(x=>!prev.m.has(x.c.k)).length;
  const lee=`<p class="lee">En <b>${perT(e)}</b> compraron ${cur.L.length.toLocaleString('es-CO')} clientes por ${money(tot)}. Los 10 primeros reúnen el <b>${tot?pct(sum(top10,x=>x.v)/tot):'—'}</b> del valor.${e>0?` Entre los 50 primeros, frente al período anterior: ${subes.length?'suben más '+subes.map(x=>`<b>${esc(corto(x.c.t,24))}</b> (+${prev.m.get(x.c.k).p-x.p})`).join(', ')+'; ':''}${bajas.length?'bajan más '+bajas.map(x=>`<b>${esc(corto(x.c.t,24))}</b> (−${x.p-prev.m.get(x.c.k).p})`).join(', ')+'; ':''}${nuevos} cliente(s) vuelven a aparecer o son nuevos.`:''}</p>`;
  const pill=(k,t)=>`<button class="${(k?e-ts+1===k:ts===0)?'on':''}" data-tw="${k}">${t}</button>`;
  TSL=perT(e);
  const cuerpo=`<div class="card">${lee}</div><div class="card"><h3>Puesto de los 10 mejores, mes a mes <small>(puesto 1 arriba · toque un punto)</small></h3>${bump}</div>
  <div class="card"><h3>Todos los clientes, del mejor al peor</h3><input type="search" id="tq" placeholder="Buscar en el ranking (nombre o NIT)" value="${esc(UI.tq||'')}" autocomplete="off" style="margin-bottom:8px">${tabla}</div>`;
  if(solo)return cuerpo;
  return `<div class="card"><div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Atajos:</b><span class="seg">${pill(1,'Un mes')}${pill(3,'Trimestre móvil')}${pill(6,'Semestre móvil')}${pill(0,'Acumulado desde enero')}</span></div>
  <div class="grow tl" style="max-width:640px"><div>Línea de tiempo · <b id="tsl">${perT(e)}</b></div><div class="dual" id="tdual" style="--a:${ts/Math.max(n-1,1)*100}%;--b:${e/Math.max(n-1,1)*100}%"><input type="range" id="tsd" min="0" max="${n-1}" value="${ts}" aria-label="Mes de partida"><input type="range" id="tse" min="0" max="${n-1}" value="${e}" aria-label="Mes final"></div><small class="tlh">Mueva la bolita izquierda para el mes de partida y la derecha para el mes final.</small></div>
  <p class="nota" style="margin:8px 0 0">Elija el mes de partida y el mes final. «Cambio» compara contra el mismo período terminando un mes antes. ${MES[n-1]}* es parcial (hasta el ${dlabel(M.corte)}). Los clientes enlazados cuentan como uno solo (🔗). Sigue los filtros de área y vendedor.</p></div>
  <div id="topres">${cuerpo}</div>`;
}
(()=>{let tm;
  document.addEventListener('input',e=>{
    if(e.target.id==='tse'||e.target.id==='tsd'){const a=$('#tsd'),b=$('#tse'),nn=Math.max(+b.max,1);let s0=+a.value,e0=+b.value;if(e.target.id==='tsd'&&s0>e0)e0=s0;if(e.target.id==='tse'&&e0<s0)s0=e0;a.value=s0;b.value=e0;UI.ts=s0;UI.te=e0;UI.tp=0;const dd=$('#tdual');dd.style.setProperty('--a',s0/nn*100+'%');dd.style.setProperty('--b',e0/nn*100+'%');const r=$('#topres');if(r){r.innerHTML=vTop(1);$('#tsl').textContent=TSL}}
    else if(e.target.id==='tq'){UI.tq=e.target.value;UI.tp=0;clearTimeout(tm);tm=setTimeout(()=>{const r=$('#topres');if(r){r.innerHTML=vTop(1);const i=$('#tq');if(i){i.focus();i.setSelectionRange(i.value.length,i.value.length)}}},250)}});
  document.addEventListener('click',e=>{const t=e.target.closest('[data-tw],[data-tpg]');if(!t)return;
    if('tw' in t.dataset){const k=+t.dataset.tw,ee=Math.min(UI.te==null?nmes()-1:UI.te,nmes()-1);UI.ts=k?Math.max(ee-k+1,0):0;UI.tp=0}else UI.tp=+t.dataset.tpg;render(true)});
})();

/* ========== turnos en vivo de asesores externos ========== */
let TUR=null,turErr='',turCarg=false,turHab=null,turMapa=null,turCapa=null,turTimer=null;
async function cargarTurnos(){
  if(turCarg)return;turCarg=true;
  try{const d=await pedir({accion:'turnos'});if(!d.envivo)throw new Error('El servicio todavía no tiene los turnos activados (falta actualizar el Apps Script).');TUR={...d,t:Date.now()};turErr='';if(!turHab)turHab=new Set(d.habilitados)}
  catch(e){turErr=e.message}
  turCarg=false;if(UI.tab==='turnos'&&!document.activeElement.matches('#view input,#view select'))render(true);
}
const tHora=s=>s?String(s).slice(11,16):'—';
const tMin=(a,b)=>{const t=x=>new Date(String(x).replace(' ','T')+'-05:00').getTime();return Math.max(0,Math.round((t(b)-t(a))/6e4))};
const tDur=m=>m<60?m+' min':Math.floor(m/60)+' h '+(m%60)+' min';
/* horas trabajadas = tiempo en turno menos break y almuerzo, por asesor y día */
function resumenTurnos(){
  const por=new Map();
  [...TUR.eventos].sort((a,b)=>String(a[1]).localeCompare(String(b[1]))).forEach(r=>{
    const dia=String(r[1]).slice(0,10),k=r[2]+'|'+dia;let o=por.get(k);if(!o){o={a:r[2],dia,ini:null,fin:null,tr:0,br:0,al:0,ult:null,est:null};por.set(k,o)}
    const ev=r[3],h=r[1];
    if(o.est&&o.ult){const m=tMin(o.ult,h);if(o.est==='trabajo')o.tr+=m;else if(o.est==='break')o.br+=m;else if(o.est==='almuerzo')o.al+=m}
    if(ev==='inicio'){o.ini=o.ini||h;o.est='trabajo'}else if(ev==='reanudar')o.est='trabajo';else if(ev==='break')o.est='break';else if(ev==='almuerzo')o.est='almuerzo';else{o.fin=h;o.est=null}
    o.ult=h});
  por.forEach(o=>{if(o.est&&o.ult){const m=tMin(o.ult,TUR.ahora);if(o.est==='trabajo')o.tr+=m;else if(o.est==='break')o.br+=m;else o.al+=m}});
  return [...por.values()].sort((a,b)=>b.dia.localeCompare(a.dia)||a.a.localeCompare(b.a));
}
function vTurnos(){
  if(!clave&&!YO)return `<div class="card warn">Abra la plataforma con su enlace completo para ver los turnos.</div>`;
  if(!TUR||Date.now()-TUR.t>25000&&!turCarg)cargarTurnos();
  if(!TUR)return `<div class="card ${turErr?'warn':''}">${esc(turErr||'Cargando turnos…')} ${turErr?'<button data-tr>Reintentar</button>':''}</div>`;
  const E={'En turno':'🟢','Break':'⏸','Almuerzo':'🍽','Fuera de turno':'⚪'};
  const ahoraMs=new Date(TUR.ahora.replace(' ','T')+'-05:00').getTime();
  const hace=s=>{if(!s)return '—';const m=Math.round((ahoraMs-new Date(String(s).replace(' ','T')+'-05:00').getTime())/6e4);return m<1?'ahora':m<60?'hace '+m+' min':'hace '+Math.floor(m/60)+' h'};
  const vivo=[...TUR.envivo].sort((a,b)=>(b[1]==='En turno')-(a[1]==='En turno')||String(a[0]).localeCompare(b[0]));
  const en=vivo.filter(r=>r[1]==='En turno').length;
  const res=resumenTurnos(),hoy=TUR.ahora.slice(0,10);
  return `<div class="hero">${kpi('En turno',en,'Compartiendo ubicación ahora')}${kpi('En pausa',vivo.filter(r=>r[1]==='Break'||r[1]==='Almuerzo').length,'Break o almuerzo: sin ubicación')}${kpi('Con botón de turno',(TUR.habilitados||[]).length,'Asesores habilitados')}</div>
  <div class="card"><h3>🧭 Ubicación en vivo <small>(se actualiza sola cada 30 s · ${esc(tHora(TUR.ahora))})</small></h3>
  <div id="turmapa" style="height:380px;border-radius:12px;background:#e8eeec"></div>
  <p class="nota">La posición se recibe solo mientras el asesor está en turno con la página abierta. En break, almuerzo o fuera de turno el celular no la envía y el servicio la descarta. Si el celular se bloquea o cierra la página, el punto queda en la última posición y se ve “hace X min”.</p></div>
  <div class="card"><h3>Estado de los asesores</h3><div class="sc"><table><tr><th>Asesor</th><th>Estado</th><th>Turno desde</th><th>Última señal</th><th>Precisión</th><th>Mapa</th></tr>${vivo.length?vivo.map(r=>{const sin=r[1]==='En turno'&&r[5]&&(ahoraMs-new Date(String(r[5]).replace(' ','T')+'-05:00').getTime())>10*6e4;return `<tr><td><b>${esc(r[0])}</b></td><td>${E[r[1]]||''} ${esc(r[1])}${sin?' <small style="color:#b02a2a">⚠ sin señal</small>':''}</td><td>${r[1]==='Fuera de turno'?'—':esc(tHora(r[6]))}</td><td>${esc(hace(r[5]))}</td><td>${r[4]?'±'+esc(r[4])+' m':'—'}</td><td>${r[2]?`<a href="https://www.google.com/maps?q=${r[2]},${r[3]}" target="_blank" rel="noopener">Ver mapa</a>`:'—'}${r[1]!=='Fuera de turno'&&esGestor()?` <button data-tc="${esc(r[0])}" style="margin-left:6px;background:#b02a2a;color:#fff;border:0;border-radius:8px;padding:5px 10px">⏹ Cerrar turno</button>`:''}</td></tr>`}).join(''):'<tr><td colspan="6">Nadie ha iniciado turno todavía.</td></tr>'}</table></div></div>
  <div class="card"><h3>Horas por día <small>(últimos 7 días)</small></h3><div class="sc"><table><tr><th>Día</th><th>Asesor</th><th>Inicio</th><th>Fin</th><th>Trabajado</th><th>Break</th><th>Almuerzo</th></tr>${res.length?res.map(o=>`<tr><td>${esc(o.dia===hoy?'Hoy':o.dia)}</td><td>${esc(o.a)}</td><td>${esc(tHora(o.ini))}</td><td>${o.fin?esc(tHora(o.fin)):(o.dia===hoy?'<small>en curso</small>':'<small style="color:#b02a2a">sin cerrar</small>')}</td><td><b>${tDur(o.tr)}</b></td><td>${tDur(o.br)}</td><td>${tDur(o.al)}</td></tr>`).join(''):'<tr><td colspan="7">Sin turnos registrados.</td></tr>'}</table></div></div>
  ${esGestor()?turConfig():''}`;
}
function turConfig(){
  const own=duenos(),g=new Map();own.forEach((o,v)=>{if(!g.has(o.a))g.set(o.a,[]);g.get(o.a).push(v)});
  (TUR.habilitados||[]).forEach(h=>{if(![...own.keys()].some(v=>sinAc(v)===sinAc(h))){if(!g.has('Otros'))g.set('Otros',[]);g.get('Otros').push(h)}});
  const sel=turHab||new Set(),marc=v=>[...sel].some(x=>sinAc(x)===sinAc(v));
  const areas=[...g].sort((a,b)=>(/extern/i.test(b[0]))-(/extern/i.test(a[0]))||a[0].localeCompare(b[0]));
  return `<div class="card lect" style="--c:#0f6b52"><h3>Quién tiene el botón de turno</h3><p>Solo los asesores marcados ven el botón en su pantalla de visitas (por defecto, los externos). Marque o quite a quien aplique y guarde. El asesor debe escribir su nombre igual al de esta lista; al abrir el formulario se lo completa solo.</p>
  ${areas.map(([a,vs])=>`<details ${/extern/i.test(a)||vs.some(marc)?'open':''}><summary><b>${esc(a)}</b> <small>(${vs.filter(marc).length}/${vs.length})</small></summary><div style="display:flex;flex-wrap:wrap;gap:6px 18px;margin:6px 0">${vs.sort().map(v=>`<label style="font-weight:400"><input type="checkbox" data-th="${esc(v)}" ${marc(v)?'checked':''}> ${esc(v)}</label>`).join('')}</div></details>`).join('')}
  <p><button data-ths>💾 Guardar quién tiene el botón</button> <span id="thm"></span></p></div>`;
}
function pintarMapaTurnos(){
  const el=document.getElementById('turmapa');if(!el||!TUR)return;
  const dibujar=()=>{
    if(turMapa&&turMapa._container!==el){turMapa.remove();turMapa=null}
    if(!turMapa){turMapa=L.map(el).setView([6.25,-75.57],11);L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:19,attribution:'© OpenStreetMap'}).addTo(turMapa);turCapa=L.layerGroup().addTo(turMapa)}
    turCapa.clearLayers();const pts=[],col={'En turno':'#008300','Break':'#e8a317','Almuerzo':'#e8a317','Fuera de turno':'#8a9692'};
    const tr=new Map();TUR.trazas.forEach(r=>{if(!tr.has(r[1]))tr.set(r[1],[]);tr.get(r[1]).push([+r[3],+r[4]])});
    tr.forEach(l=>{if(l.length>1)L.polyline(l,{color:'#0f6b52',weight:2,opacity:.45,dashArray:'4 6'}).addTo(turCapa)});
    TUR.envivo.forEach(r=>{if(!r[2]&&!r[3])return;const p=[+r[2],+r[3]];pts.push(p);
      L.circleMarker(p,{radius:9,color:'#fff',weight:2,fillColor:col[r[1]]||'#8a9692',fillOpacity:.95}).bindTooltip(`<b>${esc(r[0])}</b><br>${esc(r[1])} · ${esc(tHora(r[5]))}`,{permanent:pts.length<=12,direction:'top',offset:[0,-8]}).addTo(turCapa)});
    if(pts.length&&!turMapa._ajustado){turMapa.fitBounds(pts,{padding:[40,40],maxZoom:15});turMapa._ajustado=true}
    setTimeout(()=>turMapa&&turMapa.invalidateSize(),50);
  };
  if(window.L)return dibujar();
  if(!document.getElementById('leafcss')){const l=document.createElement('link');l.id='leafcss';l.rel='stylesheet';l.href='https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.css';document.head.appendChild(l)}
  if(!window._leafCargando){window._leafCargando=true;const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.js';s.onload=()=>{window._leafCargando=false;pintarMapaTurnos()};s.onerror=()=>{window._leafCargando=false;el.innerHTML='<p style="padding:20px">No se pudo cargar el mapa. Use los enlaces “Ver mapa” de la tabla.</p>'};document.head.appendChild(s)}
}
setInterval(()=>{if(UI.tab==='turnos'&&!document.hidden&&clave)cargarTurnos()},30000);
document.addEventListener('click',async e=>{
  const tc=e.target.closest('[data-tc]');if(tc){const n=tc.dataset.tc;if(!confirm('¿Cerrar el turno de '+n+'? Úselo cuando el asesor no pudo marcar el fin (celular descargado, sin señal…). Quedará registrado que lo cerró usted.'))return;tc.disabled=true;try{await enviarK({accion:'turno_cerrar',asesor:n});TUR=null;cargarTurnos()}catch(er){alert('No se pudo cerrar el turno: '+er.message);tc.disabled=false}return}
  if(e.target.closest('[data-tr]')){turErr='';TUR=null;cargarTurnos();render(true)}
  const b=e.target.closest('[data-ths]');if(b){
    const lista=[...document.querySelectorAll('[data-th]:checked')].map(x=>x.dataset.th);
    b.disabled=true;$('#thm').textContent='Guardando…';
    try{await enviarK({accion:'turno_habilitados_guardar',asesores:lista});turHab=new Set(lista);if(TUR)TUR.habilitados=lista;$('#thm').textContent='✓ Guardado: '+lista.length+' asesor(es) con botón de turno'}
    catch(er){$('#thm').textContent='No se pudo guardar: '+er.message}b.disabled=false}
});

/* ========== mi turno (gestión externa): inicio, break, almuerzo y fin con ubicación en vivo ========== */
const TU={est:'Fuera de turno',desde:'',hab:null,lista:[],ult:0,pos:null,w:null,wl:null,msg:'',nom:'',ini:false,ocup:false};
const snm=x=>String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ').trim();
const personal=()=>YO&&YO.nombre&&!/llave/i.test(YO.nombre);
const tuNom=()=>{if(personal())return TU.nom||YO.nombre;if(TU.nom)return TU.nom;try{const g=localStorage.getItem('turnoNom');if(g)return g}catch{}return YO&&YO.nombre&&!/llave/i.test(YO.nombre)?YO.nombre:''};
const tuLlamar=async d=>{const r=await fetch(SERV(),{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({...d,v:VIS.clave})});if(!r.ok)throw new Error('red');return r.json()};
function tuPintar(){const el=document.getElementById('tupanel');if(el)el.innerHTML=tuHtml();try{tuChip()}catch{}}
async function tuCargar(){
  if(!esExterno()){TU.hab=false;return}
  if(!VIS||!VIS.clave)return;
  const nom=tuNom();
  try{const r=await tuLlamar({accion:'turno_config',asesor:nom});TU.lista=r.asesores||[];
    const n=snm(nom),tk=n.split(' ').filter(Boolean);let x=TU.lista.find(y=>snm(y)===n);
    if(!x&&tk.length>=2){const c=TU.lista.filter(y=>{const t=snm(y).split(' ');return tk.every(w=>t.includes(w))});if(c.length===1)x=c[0]}
    TU.hab=!!x;
    if(!x&&personal()&&esGestor()&&!TU.auto){TU.auto=true;await enviarK({accion:'turno_habilitados_guardar',asesores:[...TU.lista,YO.nombre]});return tuCargar()}
    if(x){TU.nom=x;try{localStorage.setItem('turnoNom',x)}catch{}const e=await tuLlamar({accion:'turno_config',asesor:x});TU.est=e.estado||'Fuera de turno';TU.desde=e.desde||''}
    TU.msg=''}catch(e){TU.msg='No se pudo consultar el turno: '+(e.message==='red'?'sin conexión':e.message)}
  tuVigia();tuPintar();
}
function tuUbicar(){
  if(TU.w!==null||!navigator.geolocation)return;
  TU.w=navigator.geolocation.watchPosition(p=>{TU.pos=p;tuPing()},e=>{TU.msg=e.code===1?'Falta permitir la ubicación en el navegador (candado junto a la dirección).':'Sin ubicación todavía, se sigue intentando.';tuPintar()},{enableHighAccuracy:true,maximumAge:0,timeout:20000});
}
function tuParar(){if(TU.w!==null&&navigator.geolocation)navigator.geolocation.clearWatch(TU.w);TU.w=null}
async function tuVigia(){
  if(TU.est==='En turno'&&TU.hab){tuUbicar();try{if('wakeLock'in navigator&&!TU.wl){TU.wl=await navigator.wakeLock.request('screen');TU.wl.addEventListener('release',()=>TU.wl=null)}}catch{}}
  else{tuParar();try{TU.wl&&TU.wl.release()}catch{}TU.wl=null}
}
async function tuPing(){
  if(TU.est!=='En turno'||!TU.hab||!TU.pos||Date.now()-TU.ult<55000||!VIS)return;
  TU.ult=Date.now();const c=TU.pos.coords;
  try{const r=await tuLlamar({accion:'turno_ping',asesor:TU.nom,lat:c.latitude,lng:c.longitude,precision:c.accuracy});if(r.estado&&r.estado!==TU.est){TU.est=r.estado;tuVigia()}}catch{TU.ult=0}
  tuPintar();
}
setInterval(()=>{if(TU.est==='En turno')tuPing()},30000);
const tuPos=()=>new Promise(ok=>{if(!navigator.geolocation)return ok(null);navigator.geolocation.getCurrentPosition(p=>ok(p),()=>ok(TU.pos&&Date.now()-TU.pos.timestamp<180000?TU.pos:null),{enableHighAccuracy:true,timeout:15000,maximumAge:30000})});
async function tuEvento(ev){
  if(TU.ocup||!TU.hab)return;TU.ocup=true;TU.msg='Registrando…';tuPintar();
  const p=await tuPos();
  if(!p&&ev==='inicio'){TU.msg='No hay ubicación. Active el GPS y permita la ubicación en el navegador, y vuelva a intentar.';TU.ocup=false;tuPintar();return}
  const c=p?p.coords:{latitude:0,longitude:0,accuracy:0};
  try{const r=await tuLlamar({accion:'turno_evento',asesor:TU.nom,evento:ev,id:Date.now().toString(36)+Math.random().toString(36).slice(2,6),lat:c.latitude,lng:c.longitude,precision:c.accuracy,capturado:new Date().toLocaleString('es-CO')});
    if(r.error)throw new Error(r.error==='permiso'?'su nombre no está habilitado':r.error);
    TU.est=r.estado||TU.est;if(ev==='inicio')TU.desde=new Date().toLocaleString('sv-SE',{timeZone:'America/Bogota'});
    if(p)TU.pos=p;TU.ult=0;TU.msg=''}
  catch(e){TU.msg='No se pudo registrar: '+(e.message==='red'||e.message==='Failed to fetch'?'sin conexión, intente de nuevo':e.message)}
  TU.ocup=false;await tuVigia();tuPintar();tuPing();
}

/* ----- barra superior: estado del turno y cerrar turno ----- */
function tuChip(){
  let c=document.getElementById('tchip');
  if(!c){c=document.createElement('button');c.id='tchip';c.className='alt';const s=document.getElementById('salir');s.parentNode.insertBefore(c,s)}
  if(!TU.hab||!esExterno()){c.hidden=true;return}
  c.hidden=false;c.className='alt tchip '+(TU.est==='En turno'?'en':TU.est==='Fuera de turno'?'':'pa');
  c.innerHTML=TU.est==='Fuera de turno'?'▶ Iniciar turno':`${TU.est==='En turno'?'🟢':'⏸'} <b id="tchipc">${tuCrono()}</b> · ⏹ Cerrar turno`;
}
setInterval(()=>{const e=document.getElementById('tchipc');if(e)e.textContent=tuCrono()},1000);
document.addEventListener('click',async e=>{
  const c=e.target.closest('#tchip');if(!c)return;
  if(TU.est==='Fuera de turno'){ir('vform');return}
  if(confirm('¿Cerrar su turno ahora? Se detiene la ubicación y queda registrada la hora de fin.'))tuEvento('fin');
});
document.getElementById('salir').addEventListener('click',async e=>{
  if(TU.hab&&TU.est!=='Fuera de turno'&&!TU.saliendo){e.stopImmediatePropagation();e.preventDefault();
    if(!confirm('Tiene un turno abierto. ¿Cerrar el turno y salir?'))return;
    await tuEvento('fin');if(TU.est!=='Fuera de turno')return;TU.saliendo=true;document.getElementById('salir').click()}
},true);
const tuCrono=()=>{if(!TU.desde||TU.est==='Fuera de turno')return '00:00:00';const t=new Date(TU.desde.replace(' ','T')+'-05:00').getTime(),s=Math.max(0,Math.floor((Date.now()-t)/1000));return [Math.floor(s/3600),Math.floor(s%3600/60),s%60].map(x=>String(x).padStart(2,'0')).join(':')};
setInterval(()=>{const e=document.getElementById('tucrono');if(e)e.textContent=tuCrono()},1000);
function tuHtml(){
  if(!esExterno())return '';
  if(!VIS||!VIS.clave)return '<div class="tu"><h3>⏱ Mi turno</h3><p class="sub">Cargando…</p></div>';
  if(TU.hab===null)return '<div class="tu"><h3>⏱ Mi turno</h3><p class="sub">Consultando…</p></div>';
  if(!TU.hab&&personal())return `<div class="tu"><h3>⏱ Mi turno</h3><p class="est">Turno no habilitado</p><p class="sub">Su perfil (${esc(YO.nombre)}) no tiene el botón de turno. ${esGestor()?'Se activa solo; si no aparece, actualice la página.':'Pídale a la coordinación que lo habilite.'}</p><p class="nt">${esc(TU.msg)}</p></div>`;
  if(!TU.hab)return `<div class="tu"><h3>⏱ Mi turno</h3><p class="est">¿Quién es usted?</p><p class="sub">Escriba su nombre como aparece en la lista de asesores.</p><input id="tunom" value="${esc(tuNom())}" placeholder="Nombre y apellido"><button class="bt2" data-tunom>Buscar</button>${esGestor()?`<button class="bt2" data-tuhab style="background:rgba(255,255,255,.25);color:#fff">Habilitarme el turno</button>`:''}<p class="nt">${esc(TU.msg)}</p></div>`;
  const e=TU.est,d=TU.ocup?'disabled':'',b=(ev,i,t,c)=>`<button data-tu="${ev}" class="${c||''}" ${d}><span>${i}</span>${t}</button>`;
  const cls=e==='En turno'?'en':e==='Fuera de turno'?'':'pa';
  const t=e==='En turno'?'En turno':e==='Break'?'En break':e==='Almuerzo'?'En almuerzo':'Fuera de turno';
  const bt=e==='Fuera de turno'?`<div class="una">${b('inicio','▶️','Iniciar turno','gr')}</div>`:e==='En turno'?b('break','☕','Break')+b('almuerzo','🍽️','Almuerzo')+`<div class="una">${b('fin','⏹️','Fin de turno','fn')}</div>`:`<div class="una">${b('reanudar','▶️','Volver a labores','gr')}</div><div class="una">${b('fin','⏹️','Fin de turno','fn')}</div>`;
  return `<div class="tu ${cls}"><h3>Mi turno · <small>${esc(TU.nom)}</small></h3><div class="est"><i class="pt"></i>${t}</div>
  <div class="cr" id="tucrono">${tuCrono()}</div><p class="sub">${e==='Fuera de turno'?'Marque “Iniciar turno” al comenzar sus labores':'Turno desde las '+esc(TU.desde.slice(11,16))+(e==='En turno'&&TU.ult?' · última señal '+new Date(TU.ult).toLocaleTimeString('es-CO',{hour:'2-digit',minute:'2-digit'}):'')}</p>
  <div class="bt">${bt}</div><p class="nt">${e==='En turno'?'📍 Compartiendo ubicación. Mantenga esta pestaña abierta; puede moverse por la plataforma.':'📍 La ubicación está en pausa.'} ${esc(TU.msg)}</p></div>`;
}
document.addEventListener('click',async e=>{
  if(e.target.closest('[data-vnom]')&&TU.nom){try{localStorage.setItem('asesorVisita',JSON.stringify(TU.nom))}catch{}}
  const b=e.target.closest('[data-tu]');if(b){tuEvento(b.dataset.tu);return}
  if(e.target.closest('[data-tunom]')){const v=($('#tunom')||{}).value||'';TU.nom=v.trim();try{localStorage.setItem('turnoNom',TU.nom)}catch{}TU.hab=null;tuPintar();tuCargar();return}
  if(e.target.closest('[data-tuhab]')){const n=tuNom();if(!n){TU.msg='Escriba su nombre primero.';tuPintar();return}
    try{await enviarK({accion:'turno_habilitados_guardar',asesores:[...(TU.lista||[]).filter(x=>snm(x)!==snm(n)),n]});TU.nom=n;TU.hab=null;tuPintar();tuCargar()}catch(er){TU.msg='No se pudo habilitar: '+er.message;tuPintar()}}
});

/* ========== comisiones por área (el líder va dentro de su punto) ========== */
function fichaLider(lid){
  return `<div class="lider"><div><b>Líder de ${esc(lid.p)}</b><small>Sobre lo vendido por el punto: lleva ${lid.meta?pct(lid.av):'—'} de la meta</small></div><strong>${money(lid.lider)}</strong></div>`;
}
function vEquipo(){
  const s=scope(),ls=lineasVista(s.m),lid=lider(s.m),areas=puntosVista(s.m).filter(p=>!UI.as||ls.some(l=>l.p===p.p));
  const al100=p=>sum(s.m.lineas.filter(l=>l.p===p.p),l=>rate(M.escala[l.p],1)*l.meta)+(lid&&lid.p===p.p?rate(M.lider.esc,1)*p.meta:0);
  const comp=areas.map(p=>({n:p.p,a:p.com,b:al100(p)})),mx=Math.max(...comp.flatMap(x=>[x.a,x.b]),1),max=Math.max(...ls.map(l=>l.av||0),1);
  const vistoEq=new Set(),cerca=ls.map(l=>{const q=l.eq,av=q?q.av:l.av,mt=q?q.meta:l.meta,vt=q?q.venta:l.venta,nx=(M.escala[l.p]||[]).find(([t,p])=>t>av+1e-9&&p);if(!nx||!mt||/vacante/i.test(l.n))return null;if(q){if(vistoEq.has(l.p))return null;vistoEq.add(l.p)}return {l:q?{...l,n:'Equipo '+l.p,av,meta:mt,venta:vt}:l,t:nx[0],extra:nx[0]*mt-vt,gana:nx[0]*mt*nx[1]}}).filter(x=>x&&x.extra>0).sort((a,b)=>a.extra/a.l.meta-b.extra/b.l.meta).slice(0,6);
  const dosP=`<div class="card"><h3>Dos panoramas de comisión <small>(una sola fórmula, dos puntos de partida)</small></h3><div class="sc"><table class="tiers"><tr><th>Área</th><th>🔵 Real: lo vendido a hoy</th><th>🟡 Proyectada: si mantenemos el ritmo</th><th>⚪ Si todos cumplen el 100%</th></tr>${comp.map(x=>{const p=areas.find(a=>a.p===x.n);return `<tr data-punto="${esc(x.n)}"><td>${esc(x.n)}</td><td>${money(x.a)}</td><td>${money(p?p.comx:0)}</td><td>${money(x.b)}</td></tr>`}).join('')}<tr class="tot"><td>Total</td><td>${money(sum(comp,x=>x.a))}</td><td>${money(sum(areas,p=>p.comx))}</td><td>${money(sum(comp,x=>x.b))}</td></tr></table></div><small>🔵 Es lo que ya se ganó con las ventas ejecutadas al ${dlabel(M.corte)}. 🟡 Es lo que pagaría el cierre del mes si se sostiene el ritmo de venta actual (es la cifra de la hoja Panel de Excel). Ninguna de las dos es el pago final: el pago real se define al cerrar el mes.</small></div>`;
  return `<div class="hero">${kpi('🔵 Comisión real a hoy · '+esc(s.name),money(s.com),'Sobre lo vendido al '+dlabel(M.corte))}${kpi('🟡 Comisión proyectada al cierre',money(s.comx),'Si se mantiene el ritmo actual · igual al Panel','y')}${kpi('Si cada uno cumple el 100%',money(sum(comp,x=>x.b)),UI.as?'Total del área':'Personas y líder')}${kpi('Personas que comisionan',ls.filter(l=>l.com>0).length+' de '+ls.length,'hoy · '+ls.filter(l=>l.comx>0).length+' al cierre proyectado')}</div>
  ${dosP}
  ${personaHTML()}
  <div class="grid2"><div class="card"><h3>Comisión ganada por área</h3>${comp.some(x=>x.a>0)?dona(comp.map(x=>({n:x.n,v:x.a,c:colorArea(x.n),f:'ar:'+x.n})),'comisión'):'<p>Todavía nadie llega al cumplimiento mínimo que paga comisión. Abajo está cuánto le falta a cada uno.</p>'}</div>
  <div class="card"><h3>Ganada frente a cumplir el 100%</h3>${comp.map(x=>`<div class="par" data-punto="${esc(x.n)}" data-tip="${esc(x.n)}|Ganada: ${money(x.a)}|Al 100%: ${money(x.b)}"><b>${esc(x.n)}</b><div class="bar"><i style="width:${x.a/mx*100}%;background:#2a78d6"></i></div><em>${short(x.a)}</em><div class="bar"><i style="width:${x.b/mx*100}%;background:#c3cbc8"></i></div><em>${short(x.b)}</em></div>`).join('')}<div class="leg"><span style="background:#2a78d6"></span>Ganada <span style="background:#c3cbc8"></span>Al 100%</div></div></div>
  ${areas.map(p=>{const gente=ls.filter(l=>l.p===p.p).sort((a,b)=>b.com-a.com);return `<div class="card area" style="--c:${colorArea(p.p)}"><h3>${esc(p.p)} <span>${money(UI.as?sum(gente,l=>l.com):p.com)}</span></h3>${lid&&lid.p===p.p&&!UI.as?fichaLider(lid):''}${gente.map(l=>{const min=(M.escala[l.p]||[]).find(([,p])=>p),falta=min&&l.meta?min[0]*l.meta-l.venta:0;
    return `<div class="row com-r" data-com="${esc(l.key)}" data-tip="${esc(l.n)}|Lleva ${l.meta?pct(l.av):'—'}|Comisión ganada ${money(l.com)}|Toque para ver su escala"><span>${esc(l.n)}</span>${bar((l.av||0)/max,[0,l.com>0?'g':'y'],min?min[0]/max:null)}<em><b>${money(l.com)}</b><small>${!l.meta?'Sin meta':!min?'Sin porcentaje':l.com>0?'Lleva '+pct(l.av):'Lleva '+pct(l.av)+' · le faltan '+short(falta)}</small><small>Proyectada: ${money(l.comx)}</small></em></div>`}).join('')}</div>`}).join('')}
  <div class="card"><h3>Quiénes están más cerca de comisionar o subir de nivel</h3>${cerca.length?`<div class="sc"><table><tr><th>Asesor</th><th>Área</th><th>Lleva</th><th>Siguiente nivel</th><th>Le falta vender</th><th>Comisionaría</th></tr>${cerca.map(x=>`<tr data-line="${esc(x.l.key)}"><td>${esc(x.l.n)}</td><td>${esc(x.l.p)}</td><td>${pct(x.l.av)}</td><td>${pct(x.t)}</td><td>${money(x.extra)}</td><td><b>${money(x.gana)}</b></td></tr>`).join('')}</table></div>`:'<p>Nadie tiene un nivel superior pendiente.</p>'}</div>`;
}
function vEscala(){
  const s=scope(),lid=lider(s.m),q=s.linea&&s.linea.eq,Mq=q?q.meta:s.meta,Vq=q?q.venta:s.venta,Aq=q?q.av:s.av,nq=q?q.n||1:1,next=s.linea&&Mq&&(M.escala[s.linea.p]||[]).find(([t,p])=>t>Aq+1e-9&&p);
  if(!s.linea)return `<div class="card"><h3>Elija una persona</h3><div class="pills">${lineasVista(s.m).map(l=>`<button data-com="${esc(l.key)}">${esc(l.n)} · ${esc(l.p)}</button>`).join('')}</div></div>
    ${lid&&(!UI.ar||UI.ar===lid.p)?`<div class="card area" style="--c:${colorArea(lid.p)}"><h3>${esc(lid.p)}</h3>${fichaLider(lid)}</div>`:''}`;
  return `<div class="hero">${kpi('🔵 Comisión real a hoy · '+esc(s.name),money(s.com),'Sobre lo vendido al '+dlabel(M.corte))}${kpi('🟡 Comisión proyectada al cierre',money(s.comx),'Proyecta '+(s.meta?pct(s.pp):'—')+' de la meta','y')}${kpi(q?'Siguiente nivel (c/u)':'Siguiente nivel',next?money(next[0]*Mq*next[1]/nq):'—',next?'Al llegar a '+pct(next[0])+': el punto debe vender '+money(Math.max(next[0]*Mq-Vq,0))+' más':'No hay un nivel superior')}${kpi(q?'Cumplimiento del punto (meta global)':'Cumplimiento real',Mq?pct(Aq):'—',money(Vq)+(Mq?' de '+money(Mq):''))}</div>
  <div class="grid2"><div class="card"><h3>Velocímetro</h3>${gauge(s)}</div><div class="card"><h3>Simulador: ¿y si vendo más?</h3><input type="range" id="extra" min="0" max="${Math.round(Math.max(s.meta*1.3-s.venta,s.meta*.3))}" step="500000" value="${UI.extra}"><div id="sim2">${extraHTML()}</div></div></div>
  <div class="card"><h3>Mi escala de comisión</h3>${tiers(M.escala[s.linea.p]||[],Mq,Vq,s.proy,nq)}</div>`;
}

/* ========== filtro cruzado: toda gráfica, barra o fila filtra las demás ========== */
const REC=['En riesgo','Comprando menos','Perdido'];
const hay=k=>UI[k]!==undefined&&UI[k]!==null&&UI[k]!=='';
const hayMeta=()=>['mp','mc','mv'].some(hay);
const hayCli=()=>['ce','fm','cf','ft','fp','fv'].some(hay);
/* clientes del área/asesor con todos los filtros, menos los que se pidan omitir */
function cartera(sin=[]){
  const u=k=>!sin.includes(k)&&hay(k);
  let base=enAlcance();
  if(u('ft'))base=[...base].sort((x,y)=>y.total-x.total).slice(0,+UI.ft);
  return base.filter(c=>(!u('ce')||estOk(c))&&(!u('fv')||c.v===UI.fv)&&(!u('fm')||((c.mm[+UI.fm]?.n>0)===(UI.cmm!=='no')))&&(!u('cf')||(c.activos>=FREQ[UI.cf][1]&&c.activos<=FREQ[UI.cf][2]))&&(!u('fp')||c.rows.some(r=>r.d===UI.fp&&r.n>0)));
}
const FNOM={ar:'Área',as:'Asesor',day:'Corte',mv:'Vendedor',mp:'Producto',mc:'Cliente',ce:'Estado',fm:'Mes',cf:'Frecuencia',ka:'Área',kv:'Vendedor',ke:'Edad',ks:'Empresa',kc:'Cliente',kn:'Compra',va:'Asesor',ft:'Los que más compran',fp:'Producto',des:'Desde',fv:'Atendía'};
const FSEC={meta:['ar','as','day','des','mv','mp','mc'],clientes:['ar','as','fv','ce','fm','cf','ft','fp'],comisiones:['ar','as','day'],cartera:['ka','kv','ke','ks','kc','kn'],visitas:['va']};
function fTexto(k){
  const v=UI[k];
  if(k==='ce')return cesTxt();
  if(k==='as')return M.lineas.find(l=>l.key===v)?.n||v;
  if(k==='day')return 'al '+dlabel(v);
  if(k==='des')return dlabel(v);
  if(k==='fm')return (UI.cmm==='no'?'NO compraron en ':'compraron en ')+MES[+v];
  if(k==='cf')return FREQ[v][0];
  if(k==='ke')return EDADES[v][0];
  if(k==='kc')return corte2(CAR.docs.find(d=>d.k===v)?.t||v,40);
  if(k==='kn')return v==='si'?'Siguen comprando (últimos 60 días)':'Dejaron de comprar (más de 60 días)';
  if(k==='ka'||k==='kv'||k==='ks'||k==='va')return v;
  if(k==='ft')return 'Los '+v;
  return corto(v,40)&&(k==='mp'||k==='fp'||k==='mc'?corto(v,40):v);
}
const desdeF=()=>{const a=M.days[0].f;return UI.des&&UI.des>a&&UI.des<=M.corte?UI.des:a};
function rangoVenta(s){const d0=desdeF(),rows=s.rows.filter(r=>r.f>=d0&&r.f<=M.corte),v=sum(rows,r=>r.n),w=M.days.filter(d=>d.w>0&&d.f>=d0&&d.f<=M.corte);return {d0,v,n:w.length,prom:w.length?v/w.length:0,todo:d0===M.days[0].f&&M.corte===M.max}}
function kpiPeriodo(s){const p=rangoVenta(s);return kpi('Total vendido · '+(p.todo?'todo el mes':'días seleccionados'),money(p.v),`Del ${dlabel(p.d0)} al ${dlabel(M.corte)} · ${p.n} ${p.n===1?'día hábil':'días hábiles'} · ${short(p.prom)} por día`+(s.meta?` · ${pct(p.v/s.meta)} de la meta`:''))}
function sliderSync(){
  const ds=M.days.filter(d=>d.f<=M.max),a=$('#gdes'),b=$('#gday');if(!a||!b)return;
  const ie=Math.max(ds.findIndex(d=>d.f===M.corte),0),is=Math.min(Math.max(ds.findIndex(d=>d.f===desdeF()),0),ie),n=Math.max(ds.length-1,1);
  a.value=is;b.value=ie;$('#dual').style.setProperty('--a',(is/n*100)+'%');$('#dual').style.setProperty('--b',(ie/n*100)+'%');
  $('#dlb').textContent=is===ie?'Solo el '+dlabel(ds[ie].f):'Del '+dlabel(ds[is].f)+' al '+dlabel(ds[ie].f)+' · '+(ie-is+1)+' días';
}
function pintarFiltros(){sliderSync();
  const on=FSEC[seccion(UI.tab)].filter(hay);
  $('#chips').innerHTML=on.length?`<b>Filtrando:</b>${on.map(k=>`<button data-x="${k}">${FNOM[k]}: ${esc(fTexto(k))} <i>✕</i></button>`).join('')}<button class="todo" data-x="*">Quitar todos</button>`:'<span>👆 Toque cualquier gráfica, barra o fila para filtrar.</span>';
}
function quitar(k){
  if(k==='*'){FSEC[seccion(UI.tab)].forEach(quitar);UI.ce='';return}
  if(k==='day')UI.day=null;else UI[k]='';
  if(k==='ar')UI.as='';if(k==='fm')UI.cmm='si';
}
function filtrar(k,v){
  stop();
  if(k==='day'){v=+v;UI.day=UI.day===v||v===M.max?null:v;return}
  if(k==='ce'){const sl=cesSel();UI.ce=(sl.includes(v)?sl.filter(x=>x!==v):[...sl,v]).join('|');UI.cp=0;UI.kp=0;return}
  const igual=String(UI[k]??'')===String(v);UI[k]=igual?'':v;UI.cp=0;UI.kp=0;
  if(k==='kc'&&!igual){UI.tab='kclientes';UI.kq='';ultima.cartera='kclientes'}
  if(k==='ar')UI.as='';
  if(k==='as'&&!igual)UI.ar=M.lineas.find(l=>l.key===v).p;
  if(k==='fm')UI.cmm='si';
}
const FATR={punto:'ar',line:'as',com:'as',day:'day',est:'ce',mes:'fm'};
const FSEL=Object.keys(FATR).map(a=>`[data-${a}]`).join(',')+',[data-f]';
document.addEventListener('click',e=>{
  if(!M)return;
  const x=e.target.closest('[data-x]');
  let t=null;
  if(!x){
    if(e.target.closest('input,select,textarea,summary,[data-cli],[data-tab]'))return;
    t=e.target.closest(FSEL);if(!t)return;
  }
  e.stopPropagation();e.preventDefault();
  const y=scrollY;
  const tab0=UI.tab;
  if(x)quitar(x.dataset.x);
  else if(t.dataset.f){const i=t.dataset.f.indexOf(':');filtrar(t.dataset.f.slice(0,i),t.dataset.f.slice(i+1))}
  else{const a=Object.keys(FATR).find(a=>t.dataset[a]!==undefined);filtrar(FATR[a],t.dataset[a])}
  $('#tip').hidden=true;render();scrollTo(0,UI.tab!==tab0||(t&&t.dataset.f?.startsWith('kc:'))?0:y);
},true);

/* mes en curso filtrado por producto, cliente o vendedor */
function vFiltro(){
  const s=scope(),base=s.rows,fil=sin=>base.filter(r=>(sin==='mp'||!hay('mp')||r.d===UI.mp)&&(sin==='mc'||!hay('mc')||r.t===UI.mc)&&(sin==='mv'||!hay('mv')||r.v===UI.mv)),rows=fil();
  const v=sum(rows,r=>r.n),tot=sum(base,r=>r.n),ds=workdays(),dia=ds.map(d=>sum(rows.filter(r=>r.f===d.f),r=>r.n)),mx=Math.max(...dia,1),W=900,H=220,bw=W/Math.max(ds.length,1);
  const areas=M.puntos.map(p=>({n:p.p,v:sum(rows.filter(r=>r.a===p.p),r=>r.n),c:colorArea(p.p),f:'ar:'+p.p}));
  const top=(t,key,f,color)=>`<div class="card"><h3>${t}</h3>${barrasH(group(fil(key),f).slice(0,10),color,key)||'<p>Sin datos.</p>'}</div>`;
  return `<div class="card warn">Las metas se definen por área y asesor, no por producto ni cliente: esta vista muestra la venta filtrada. Quite esos filtros para volver a comparar con la meta.</div>
  <div class="hero">${kpi('Venta filtrada',money(v),tot?pct(v/tot)+' de la venta de '+esc(s.name):'')}${kpi('Clientes',new Set(rows.map(r=>r.t)).size.toLocaleString('es-CO'),new Set(rows.map(r=>r.doc)).size.toLocaleString('es-CO')+' documentos')}${kpi('Unidades',Math.round(sum(rows,r=>r.q)).toLocaleString('es-CO'),'Corte '+dlabel(M.corte))}</div>
  <div class="card"><h3>Venta por día</h3><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Venta filtrada por día">${ds.map((d,i)=>{const h=Math.max(dia[i],0)/mx*(H-40);return `<rect x="${i*bw+6}" y="${H-20-h}" width="${bw-12}" height="${h}" rx="4" fill="#2a78d6"/>${dia[i]>0?`<text x="${i*bw+bw/2}" y="${H-20-h-4}" text-anchor="middle" style="font-size:10px;font-weight:700;fill:#17241f">${short(dia[i])}</text>`:''}<text x="${i*bw+bw/2}" y="${H-5}" text-anchor="middle">${dlabel(d.f)}</text><rect class="hit" x="${i*bw}" y="0" width="${bw}" height="${H-20}" data-day="${d.f}" data-tip="${dlabel(d.f)}|${money(dia[i])}"/>`}).join('')}</svg></div>
  <div class="grid2"><div class="card"><h3>Por área</h3>${dona(areas)}</div>${top('Por vendedor','mv',r=>r.v,'#104281')}</div>
  <div class="grid2">${top('Productos','mp',r=>r.d,'#2a78d6')}${top('Clientes','mc',r=>r.t,'#1baf7a')}</div>`;
}
/* ficha rápida de la persona filtrada en comisiones */
function personaHTML(){
  const s=scope();if(!s.linea)return '';
  return `<div class="grid2"><div class="card"><h3>${esc(s.name)}</h3>${gauge(s)}</div><div class="card"><h3>Simulador: ¿y si vende más?</h3><input type="range" id="extra" min="0" max="${Math.round(Math.max(s.meta*1.3-s.venta,s.meta*.3))}" step="500000" value="${UI.extra}"><div id="sim2">${extraHTML()}</div></div></div>
  <div class="card"><h3>Escala de comisión de ${esc(s.linea.n)}</h3>${s.linea.eq?tiers(M.escala[s.linea.p]||[],s.linea.eq.meta,s.linea.eq.venta,s.proy,s.linea.eq.n||1):tiers(M.escala[s.linea.p]||[],s.meta,s.venta,s.proy)}</div>`;
}

/* ========== conexión con Google Drive (solo lectura) ========== */
const DRV='https://www.googleapis.com/drive/v3/files';
const CFG=()=>({...(window.CONFIG||{}),...store.get('cfg',{})});
/* Ingreso único: el tablero NO tiene login propio. Usa la sesión de la app principal (Supabase) que está guardada en este navegador;
   el servicio pregunta a Supabase quién es y qué rol/punto tiene. Si no hay sesión, vuelve a la app para ingresar allí. */
const SERV=()=>(window.CONFIG||{}).servicio||'';
const SUPA_U='https://szvwifbubllehrpouval.supabase.co',SUPA_K='sb_publishable_28VnZf5SirVgiuYCVRhrLQ_Pe5sOl4n';
let clave='',UID0=null,RENOV=null;
const authApp=()=>{try{return JSON.parse(localStorage.getItem('nb_auth')||'null')}catch{return null}};
const volverApp=()=>{location.replace('../')};
async function sesionApp(){
  const a=authApp();if(!a||!a.at)return '';
  if(UID0===null)UID0=a.uid||'';else if((a.uid||'')!==UID0){location.reload();throw new Error('Cambió la persona en la app: recargando')} /* en la app entró otra persona */
  if(a.exp-60000>Date.now())return a.at;
  if(!RENOV)RENOV=(async()=>{try{const r=await fetch(SUPA_U+'/auth/v1/token?grant_type=refresh_token',{method:'POST',headers:{apikey:SUPA_K,'Content-Type':'application/json'},body:JSON.stringify({refresh_token:a.rt})}),j=await r.json();if(!r.ok||!j.access_token)return '';const n={...a,at:j.access_token,rt:j.refresh_token||a.rt,exp:Date.now()+(j.expires_in||3600)*1000};localStorage.setItem('nb_auth',JSON.stringify(n));return n.at}catch(e){return ''}finally{RENOV=null}})();
  return await RENOV;
}
function sinAcceso(){clave='';YO=null;copia('clear');$('#app').hidden=true;$('#empty').hidden=false;aviso('Sin acceso al tablero comercial','Su usuario no tiene un rol con acceso al tablero. Si cree que es un error, pida a Coordinación que revise su rol en la app Johnson.')}
async function pedir(params){
  const k=await sesionApp();if(!k){volverApp();throw new Error('Ingrese primero en la app Johnson')}
  const r=await fetch(SERV()+'?'+new URLSearchParams({k,...params}));
  if(!r.ok)throw new Error('El servicio respondió '+r.status);
  const d=await r.json();
  if(d.error){if(d.error==='clave')sinAcceso();throw new Error(d.error==='clave'?'Su usuario no tiene acceso al tablero comercial.':'No encontré el archivo en la carpeta')}
  return d;
}
let token='', tokenClient=null, vistos={}, ciclo=null, leyendo=false;
const folderId=v=>(String(v||'').match(/folders\/([\w-]+)/)||[,String(v||'').trim()])[1];
/* copia de los archivos en este navegador, para abrir con datos sin esperar a Google */
const db=()=>new Promise((ok,no)=>{const r=indexedDB.open('metas',1);r.onupgradeneeded=()=>r.result.createObjectStore('f');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)});
async function copia(modo,k,v){try{const d=await db();return await new Promise((ok,no)=>{const st=d.transaction('f',modo==='get'?'readonly':'readwrite').objectStore('f'),r=modo==='get'?st.get(k):modo==='put'?st.put(v,k):st.clear();r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)})}catch(e){console.warn(e)}}
const conectado=()=>{$('#open').textContent='Actualizar ahora';$('#salir').hidden=false};
const aviso=(t,p)=>{$('#empty h3').textContent=t;$('#empty p').textContent=p};
async function arrancar(){
  if(SERV()){document.body.classList.add('auto');aviso('Cargando la información…','Se conecta automáticamente. La primera vez puede tardar un minuto.')}
  const s=store.get('tk',null),a=SERV()?null:await copia('get','act'),h=SERV()?null:await copia('get','his'),k=SERV()?null:await copia('get','car');
  if(a&&await load(new File([a.blob],a.name))){vistos.act=a.ver;$('#salir').hidden=false;if(h&&await loadHist(new File([h.blob],h.name)))vistos.his=h.ver;if(k&&await loadCartera(new File([k.blob],k.name)))vistos.car=k.ver;
    status(`Datos guardados del ${new Date(a.fecha).toLocaleString('es-CO',{dateStyle:'short',timeStyle:'short'})}.${SERV()?'':' Pulse Conectar Drive para actualizar.'}`)}
  if(SERV()){
    try{localStorage.removeItem('clave')}catch(e){}
    if(clave=await sesionApp()){status('Conectando…');sincronizar()}
    else volverApp();
  }
  else if(s&&s.exp>Date.now()){token=s.t;conectado();sincronizar()}
}
function conectar(silencioso){
  const c=CFG();
  if(!c.clientId||!c.folderId){$('#cfg').showModal();return}
  if(!window.google?.accounts){status('No cargó el inicio de sesión de Google. Revise la conexión y recargue.',true);return}
  if(!/^[\w-]+$/.test(folderId(c.folderId))){status('El ID de la carpeta no es válido',true);return}
  tokenClient=google.accounts.oauth2.initTokenClient({client_id:c.clientId,scope:'https://www.googleapis.com/auth/drive.readonly',
    callback:r=>{if(r.error){status('Google no autorizó el acceso: '+r.error,true);return}token=r.access_token;store.set('tk',{t:token,exp:Date.now()+((+r.expires_in||3600)-60)*1000});conectado();sincronizar()},
    error_callback:()=>status('Se cerró la ventana de Google. Pulse Conectar para intentarlo de nuevo.',true)});
  tokenClient.requestAccessToken(silencioso?{prompt:''}:{});
}
async function api(url){
  const r=await fetch(url,{headers:{Authorization:'Bearer '+token}});
  if(r.status===401){token='';store.set('tk',null);$('#open').textContent='Reconectar Drive';throw new Error('La sesión venció. Pulse Reconectar Drive.')}
  if(r.status===403||r.status===404)throw new Error('Su cuenta no tiene acceso a la carpeta, o la API de Drive no está activada ('+r.status+').');
  if(!r.ok)throw new Error('Drive respondió '+r.status);
  return r;
}
async function listar(){
  if(clave)return (await pedir({})).files;
  const q=encodeURIComponent(`'${folderId(CFG().folderId)}' in parents and trashed=false`);
  const r=await api(`${DRV}?q=${q}&orderBy=modifiedTime desc&pageSize=100&fields=files(id,name,mimeType,modifiedTime)&supportsAllDrives=true&includeItemsFromAllDrives=true`);
  return (await r.json()).files||[];
}
async function bajar(f,n=3){for(let i=1;;i++){try{return await bajar1(f)}catch(e){if(i>=n)throw e;await new Promise(r=>setTimeout(r,1500*i))}}}
async function bajar1(f){
  if(clave)return new File([Uint8Array.from(atob((await pedir({id:f.id})).base64),c=>c.charCodeAt(0))],f.name);
  const hoja=f.mimeType==='application/vnd.google-apps.spreadsheet';
  const url=hoja?`${DRV}/${f.id}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`:`${DRV}/${f.id}?alt=media&supportsAllDrives=true`;
  return new File([await (await api(url)).blob()],f.name);
}
async function sincronizar(){
  clearTimeout(ciclo);if((!token&&!clave)||leyendo)return;leyendo=true;
  try{
    if(clave&&!YO&&SERV())await identificar();
    const fs=(await listar()).filter(f=>/\.xls[xm]$/i.test(f.name)||f.mimeType==='application/vnd.google-apps.spreadsheet').sort((a,b)=>b.modifiedTime.localeCompare(a.modifiedTime));
    const act=fs.find(f=>/seguimiento/i.test(f.name)), car=fs.find(f=>/cartera/i.test(f.name)&&f!==act), hiss=fs.filter(f=>f!==act&&f!==car&&/hist[oó]ric|por_asesor|enero/i.test(f.name)),cont=fs.find(f=>/contactos/i.test(f.name)&&f!==act&&f!==car&&!hiss.includes(f)),inv=fs.find(f=>/inventario|lista.?de.?precios|precios/i.test(f.name)&&f!==act&&f!==car&&!hiss.includes(f)),his=hiss[0],hver=hiss.map(f=>f.id+f.modifiedTime).join(',');
    if(!act)throw new Error('En la carpeta no hay un Excel cuyo nombre contenga "seguimiento"');
    const ocupado=playing||document.activeElement.matches('#view input:not([type=range]):not([type=checkbox]):not([type=radio])');
    if(!ocupado&&vistos.act!==act.id+act.modifiedTime){status('Descargando '+act.name+'…');const f=await bajar(act);if(await load(f)){vistos.act=act.id+act.modifiedTime;!limitado()&&await copia('put','act',{blob:f,name:f.name,ver:vistos.act,fecha:act.modifiedTime})}}
    if(!cont&&!CONT)CONTERR='El servicio de Drive todavía no entrega el archivo «listado contactos clientes». Coordinación debe autorizarlo en el servicio (cambio pendiente).';
    if(!ocupado&&cont&&M&&vistos.cont!==cont.id+cont.modifiedTime){try{status('Descargando los contactos de clientes…');const f=await bajar(cont);if(await loadContactos(f)){vistos.cont=cont.id+cont.modifiedTime;render(true)}}catch(e){console.error(e);CONTERR='No se pudo leer el archivo de contactos: '+e.message}}
    if(!ocupado&&M&&!limitado()&&!EMPL&&(Date.now()-(vistos.empT||0)>6e5)){vistos.empT=Date.now();try{if(await loadEmp())render(true)}catch(e){console.error(e)}}
    if(!ocupado&&M&&!limitado()&&(!INV||INV.name!=='inventario en Supabase')&&(Date.now()-(vistos.invT||0)>6e5||!INV)){vistos.invT=Date.now();try{if(await loadInvSupa())render(true)}catch(e){console.error(e);if(!INV)INVERR=e.message}}
    if(!ocupado&&inv&&M&&!limitado()&&(!INV||INV.name!=='inventario en Supabase')&&vistos.inv!==inv.id+inv.modifiedTime){try{const f=await bajar(inv);if(await loadInv(f)){vistos.inv=inv.id+inv.modifiedTime;render(true)}}catch(e){console.error(e);INVERR=e.message}}
    if(!ocupado&&his&&M&&vistos.his!==hver){const fl=[],mal=[];
      HDESC={n:hiss.length,listos:0,fallos:0};if(!HS&&typeof render==='function')render();
      status('Descargando el histórico ('+hiss.length+' archivos)…');
      const rs=await Promise.all(hiss.map(async h=>{try{const f=await bajar(h);HDESC.listos++;status('Descargando el histórico: '+HDESC.listos+' de '+HDESC.n+'…');if(!HS)render();return f}catch(e){console.error(e);HDESC.fallos++;mal.push(h.name);if(!HS)render();return null}}));
      for(const f of rs)if(f)fl.push(f);HDESC=null;
      if(!fl.length)throw new Error('No se pudo descargar el histórico «'+mal[0]+'». Si el archivo trae varios años, Google no deja exportar archivos de más de 10 MB: guarde un archivo por año (histórico 2024, histórico 2025…) en la misma carpeta.');
      if(mal.length&&HS){status('No se pudo descargar «'+mal.join('», «')+'». Se mantienen los datos anteriores y se reintenta en un minuto.',true);throw new Error('No se pudo descargar «'+mal.join('», «')+'». Se mantienen los datos anteriores y se reintenta en un minuto.')}
      if(await loadHist(fl)){vistos.his=mal.length?'':hver;HS.fallo=mal;!limitado()&&await copia('put','his',{files:fl.map(f=>({blob:f,name:f.name})),blob:fl[0],name:fl[0].name,ver:hver})}}
    if(!ocupado&&car&&M&&vistos.car!==car.id+car.modifiedTime){const f=await bajar(car);if(await loadCartera(f)){vistos.car=car.id+car.modifiedTime;!limitado()&&await copia('put','car',{blob:f,name:f.name,ver:vistos.car})}}
    if(M&&!ocupado)status(`${clave?'Conectado':'Drive conectado'} · ventas hasta el ${dlabel(M.max)} · archivo del ${new Date(act.modifiedTime).toLocaleString('es-CO',{dateStyle:'short',timeStyle:'short'})}${his?'':' · sin histórico en la carpeta'} · revisado ${new Date().toLocaleTimeString('es-CO')}`);
  }catch(e){console.error(e);status(e.message,true);if(SERV()&&!M)aviso('No fue posible cargar la información',e.message)}
  finally{leyendo=false;if(token||clave)ciclo=setTimeout(sincronizar,playing||document.activeElement.matches('#view input:not([type=range]):not([type=checkbox]):not([type=radio])')?10000:60000)}
}
$('#open').onclick=$('#open2').onclick=()=>token||clave?sincronizar():conectar(false);
$('#salir').onclick=async()=>{try{sessionStorage.setItem('sso_off','1')}catch(x){}const t=token;token='';clave='';store.set('clave','');clearTimeout(ciclo);store.set('tk',null);await copia('clear');if(t&&window.google)google.accounts.oauth2.revoke(t,()=>{});location.reload()};
$('#ajustes').onclick=()=>{const c=CFG();$('#c_id').value=c.clientId||'';$('#c_folder').value=c.folderId||'';$('#cfg').showModal()};
$('#c_ok').onclick=()=>{store.set('cfg',{clientId:$('#c_id').value.trim(),folderId:folderId($('#c_folder').value)});vistos={};$('#cfg').close();status('Datos guardados. Pulse Conectar Drive.')};
$('#c_no').onclick=()=>$('#cfg').close();
$('#manual').onclick=()=>$('#file').click();
$('#file').onchange=e=>{const f=e.target.files[0];if(f)load(f);e.target.value=''};
document.addEventListener('click',e=>{const t=e.target.closest('[data-com]');if(!t)return;const l=M.lineas.find(x=>x.key===t.dataset.com);ir('cescala');UI.ar=l.p;UI.as=l.key;UI.extra=0;render();scrollTo(0,0)});
/* ========== cartera (cuentas por cobrar) ========== */
let CAR=null;
const hoyS=()=>Math.floor((Date.now()-new Date().getTimezoneOffset()*6e4)/864e5)+25569;
const fecha=s=>s?dlabel(s)+'/'+new Date(Math.round((s-25569)*864e5)).getUTCFullYear():'—';
const EDADES=[['Por vencer',-1e9,0,'#1baf7a'],['1 a 60 días',1,60,'#8fbdf0'],['61 a 90 días',61,90,'#5598e7'],['91 a 180 días',91,180,'#2a78d6'],['181 a 365 días',181,365,'#1c5cab'],['Más de 1 año',366,1e9,'#0d366b']];
const AREACOL={'Placa Centro':'#2a78d6','Peletería':'#e87ba4','Artesano':'#eda100','Logística':'#1baf7a','Asesor externo':'#008300','Contabilidad y caja':'#d03b3b','Varias áreas':'#eb6834','Sin área':'#8a8f98'};
function areaCartera(s){
  s=String(s||'').trim().toLowerCase();
  if(!s)return 'Sin área';
  if(/contab|caja/.test(s))return 'Contabilidad y caja';
  if(/\sy\s*/.test(s))return 'Varias áreas';
  if(/placa/.test(s))return 'Placa Centro';if(/pelet/.test(s))return 'Peletería';if(/artes/.test(s))return 'Artesano';if(/logis/.test(s))return 'Logística';if(/extern/.test(s))return 'Asesor externo';
  return 'Sin área';
}
function parseCartera(buf){
  const wb=XLSX.read(buf,{type:'array',cellFormula:false,cellHTML:false});
  const areas={};let docs=null;
  for(const name of wb.SheetNames){
    const a=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null});if(!a.length)continue;
    const H=a[0].map(h=>String(h||'').trim().toLowerCase()),col=n=>H.findIndex(h=>h.startsWith(n));
    const c={t:col('nombres'),id:col('identific'),v:col('vendedor'),e:col('empresa'),doc:col('doc'),num:col('num'),f:col('fecha'),vence:col('fecha vence'),val:col('valor total'),tel:col('telefono'),ciu:col('ciudad')};
    c.t=H.indexOf('nombres');c.num=H.indexOf('num');c.f=H.indexOf('fecha');
    if(!docs&&c.id>=0&&c.val>=0&&c.v>=0){
      const last=H.indexOf('numdias'),nota=H.indexOf('notas')>=0?H.indexOf('notas'):last>=0?last+1:-1;
      docs=a.slice(1).filter(r=>r[c.t]&&typeof r[c.val]==='number').map(r=>{
        const nombre=String(r[c.t]).trim(),nid=String(r[c.id]||'').split('-')[0].replace(/\D/g,'');
        const vence=num(r[c.vence])||num(r[c.f]);
        return {k:nid||nombre.toUpperCase(),t:nombre,v:String(r[c.v]||'').trim().replace(/^-$/,'')||'Sin vendedor',e:String(r[c.e]||'').trim(),tipo:String(r[c.doc]||'').trim(),num:String(r[c.num]||'').trim(),f:num(r[c.f]),vence,n:r[c.val],tel:String(r[c.tel]||'').replace(/^tel:\s*/i,'').trim(),ciu:String(r[c.ciu]||'').trim(),nota:nota<0?'':String(r[nota]??'').trim()}});
    }else if(H[0]==='vendedor'&&c.val<0){a.slice(1).forEach(r=>{if(r[0])areas[String(r[0]).trim()]=areaCartera(r[1])})}
  }
  if(!docs||!docs.length)throw new Error('No encontré la cartera. Se necesitan las columnas Nombres, Identificacion, Vendedor y Valor Total.');
  docs.forEach(d=>d.a=areas[d.v]||'Sin área');
  return {docs:docs.filter(d=>!SUB.test(d.a))};
}
async function loadCartera(file){
  try{CAR=parseCartera(new Uint8Array(await file.arrayBuffer()));CAR.name=file.name;render();return true}
  catch(e){console.error(e);status('No se pudo leer la cartera: '+e.message,true);return false}
}
/* documentos con edad y filtros aplicados */
let ULT=null,ULTK=null;
function ultimaCompra(k){
  const cl=clientes();if(ULTK!==cl){ULTK=cl;ULT=new Map(cl.map(c=>{let u=0;c.rows.forEach(r=>{if(r.n>0&&r.f>u)u=r.f});return [c.k,u]}))}
  return ULT.get(k)||0;
}
function cdocs(sin=[]){
  const hoy=hoyS(),on=k=>UI[k]&&!sin.includes(k);
  return CAR.docs.map(d=>{const dias=d.vence?hoy-d.vence:0;return {...d,dias,ed:EDADES.findIndex(e=>dias>=e[1]&&dias<=e[2])}})
    .filter(d=>(!LOCK||LOCK.permite(d.v))&&(!on('ka')||d.a===UI.ka)&&(!on('kv')||d.v===UI.kv)&&(!on('ks')||d.e===UI.ks)&&(!on('ke')||(d.n>0&&d.ed===+UI.ke))&&(!on('kc')||d.k===UI.kc)&&(!on('kn')||((u=>u>0&&hoy-u<=60)(ultimaCompra(d.k))===(UI.kn==='si'))));
}
function cclientes(docs){
  const g=new Map();docs.forEach(d=>{let c=g.get(d.k);if(!c){c={k:d.k,t:d.t,deuda:0,favor:0,neto:0,nf:0,dias:0,v:{},tel:d.tel,ciu:d.ciu,docs:[]};g.set(d.k,c)}
    c.docs.push(d);c.neto+=d.n;if(d.n>0){c.deuda+=d.n;c.nf++;c.dias=Math.max(c.dias,d.dias)}else c.favor+=d.n;c.v[d.v]=(c.v[d.v]||0)+Math.abs(d.n)});
  const ventas=new Map(clientes().map(c=>[c.k,c])),hoy=hoyS();
  return [...g.values()].map(c=>{const h=ventas.get(c.k);let ult=0;if(h)h.rows.forEach(r=>{if(r.n>0&&r.f>ult)ult=r.f});
    return {...c,vend:Object.entries(c.v).sort((a,b)=>b[1]-a[1])[0][0],ult,compra:ult&&hoy-ult<=60}}).sort((a,b)=>b.neto-a.neto);
}
const corte2=(t,n=34)=>t.length>n?t.slice(0,n-1)+'…':t;
function filas(list,f,color,max=12){
  const top=Math.max(...list.map(x=>x.n),1);
  return list.slice(0,max).map(x=>`<div class="row hb" ${f?`data-f="${f}:${esc(x.k)}"`:''} data-tip="${esc(x.label||x.k)}|${money(x.n)}${x.sub?'|'+esc(x.sub):''}"><span>${esc(corte2(x.label||x.k))}</span><div class="bar"><i style="width:${Math.max(x.n/top*100,0)}%;background:${x.c||color}"></i></div><em>${short(x.n)}</em></div>`).join('')||'<p>Sin datos con estos filtros.</p>';
}
function agrupa(docs,f){const g=new Map();docs.forEach(d=>{const k=f(d),o=g.get(k)||{k,n:0,c:new Set()};o.n+=d.n;o.c.add(d.k);g.set(k,o)});return [...g.values()].map(o=>({...o,sub:o.c.size+' clientes',c:undefined})).sort((a,b)=>b.n-a.n)}
const sinCar=()=>`<div class="card warn">${CAR?'':'Todavía no se ha cargado el archivo de cartera. Debe estar en la carpeta de Drive y llamarse <b>cartera</b>.'}</div>`;
function kpisCartera(docs,cl){
  const pos=docs.filter(d=>d.n>0),deuda=sum(pos,d=>d.n),favor=sum(docs.filter(d=>d.n<0),d=>d.n),v180=sum(pos.filter(d=>d.dias>180),d=>d.n),deben=cl.filter(c=>c.neto>0);
  const base=cclientes(cdocs(['kn'])).filter(c=>c.neto>0),sg=base.filter(c=>c.compra),dj=base.filter(c=>!c.compra),bt=(v,t,x)=>`<button data-f="kn:${v}" class="${UI.kn===v?'on':''}">${t} <b>${x.length}</b><small>${short(sum(x,c=>c.neto))}</small></button>`;
  const selK=`<div class="card"><h3>¿Siguen comprando? <small>(clientes que deben, según su última compra en los últimos 60 días)</small></h3><div class="pills kcomp"><button data-x="kn" class="${UI.kn?'':'on'}">Todos <b>${base.length}</b><small>${short(sum(base,c=>c.neto))}</small></button>${bt('si','✓ Siguen comprando',sg)}${bt('no','Dejaron de comprar',dj)}</div></div>`;
  return selK+`<div class="hero">${kpi('Facturas pendientes de cobro',money(deuda),pos.length+' documentos','r')}${kpi('Saldos a favor / pagos sin cruzar','−'+money(-favor),'Restan a la cartera: revisar','y')}${kpi('Cartera neta',money(deuda+favor),'Lo que suma el archivo')}${kpi('Clientes que deben',deben.length,'Deben '+short(sum(deben,c=>c.neto))+' neto')}${kpi('Vencido hace más de 180 días',short(v180),deuda?pct(v180/deuda)+' de las facturas':'—','r')}</div>`;
}
function vKres(){
  if(!CAR)return sinCar();
  const docs=cdocs(),cl=cclientes(docs),pos=docs.filter(d=>d.n>0);
  const edades=EDADES.map((e,i)=>({n:e[0],v:sum(cdocs(['ke']).filter(d=>d.n>0&&d.ed===i),d=>d.n),c:e[3],f:'ke:'+i}));
  const areas=agrupa(cdocs(['ka']).filter(d=>d.n>0),d=>d.a).map(x=>({n:x.k,v:x.n,c:AREACOL[x.k],f:'ka:'+x.k}));
  const deben=cl.filter(c=>c.neto>0),total=sum(deben,c=>c.neto),top5=sum(deben.slice(0,5),c=>c.neto),sig=deben.filter(c=>c.compra);
  return `${kpisCartera(docs,cl)}
  ${total?`<div class="card lect" style="--c:#d03b3b"><h3>Lectura rápida</h3><ul><li><b>5 clientes</b> concentran el <b>${pct(top5/total)}</b> de lo que deben los clientes. Empiece por ellos.</li><li><b>${sig.length} clientes</b> deben ${short(sum(sig,c=>c.neto))} y <b>compraron en los últimos 60 días</b>: se puede cobrar en la próxima venta.</li></ul></div>`:''}
  <div class="grid2"><div class="card"><h3>Edad de la deuda <small>(días desde el vencimiento, a hoy)</small></h3>${dona(edades,'por cobrar','Edad de la deuda')}</div><div class="card"><h3>Deuda por área</h3>${dona(areas,'por cobrar')}</div></div>
  <div class="grid2"><div class="card"><h3>Quiénes más deben <small>(clic para ver sus facturas)</small></h3>${filas(deben.map(c=>({k:c.k,label:c.t,n:c.neto,sub:c.nf+' facturas · hasta '+c.dias+' días'})),'kc','#d03b3b',10)}</div>
  <div class="card"><h3>Deuda por vendedor</h3>${filas(agrupa(cdocs(['kv']).filter(d=>d.n>0),d=>d.v),'kv','#104281',10)}</div></div>
  <div class="card"><h3>Por empresa</h3>${filas(agrupa(cdocs(['ks']).filter(d=>d.n>0),d=>d.e),'ks','#2a78d6')}</div>
  ${cardClientesK()}`;
}
function detalleCliente(c){
  const d=[...c.docs].sort((a,b)=>a.vence-b.vence);
  return `<div class="card lect" style="--c:#d03b3b"><h3>${esc(c.t)}</h3><p>${c.ciu?esc(c.ciu)+' · ':''}${c.tel?'Tel. '+esc(c.tel)+' · ':''}Vendedor: ${esc(c.vend)} · Última compra: <b>${fecha(c.ult)}</b></p>
  <div class="kpis">${kpi('Debe (neto)',money(c.neto),c.nf+' facturas','r')}${kpi('Facturas pendientes',money(c.deuda),'La más antigua: '+c.dias+' días')}${kpi('A favor del cliente',money(c.favor),'Por cruzar')}</div>
  <div class="sc"><table><tr><th>Documento</th><th>Fecha</th><th>Vence</th><th>Días</th><th>Valor</th><th>Novedad</th></tr>${d.map(x=>`<tr><td>${esc(x.tipo)} ${esc(x.num)}</td><td>${fecha(x.f)}</td><td>${fecha(x.vence)}</td><td>${x.n>0?x.dias:'—'}</td><td>${money(x.n)}</td><td class="nov">${esc(x.nota)}</td></tr>`).join('')}</table></div></div>`;
}
function buscarK(cl){const q=(UI.kq||'').trim().toLowerCase();return q?cl.filter(c=>(c.t+' '+c.k+' '+c.vend).toLowerCase().includes(q)):cl}
function tablaK(){
  const cl=buscarK(cclientes(cdocs())).filter(c=>UI.kc||UI.kq||c.neto>0),PP=20,n=Math.max(Math.ceil(cl.length/PP),1);UI.kp=Math.min(UI.kp||0,n-1);
  return `<div class="sc"><table><tr><th>Cliente</th><th>Debe (neto)</th><th>Facturas</th><th>Días más antiguo</th><th>Vendedor</th><th>Última compra</th></tr>${cl.slice(UI.kp*PP,UI.kp*PP+PP).map(c=>`<tr data-f="kc:${esc(c.k)}" data-tip="${esc(c.t)}|${money(c.neto)}"><td><b>${esc(c.t)}</b></td><td>${money(c.neto)}</td><td>${c.nf}</td><td>${c.dias}</td><td>${esc(c.vend)}</td><td>${fecha(c.ult)}${c.compra?' <span class="b g">Sigue comprando</span>':''}</td></tr>`).join('')}</table></div>
  <div class="pag"><button data-kp="-1" ${UI.kp?'':'disabled'}>← Anterior</button><span>${cl.length} clientes · página ${UI.kp+1} de ${n}</span><button data-kp="1" ${UI.kp<n-1?'':'disabled'}>Siguiente →</button></div>`;
}
function cardClientesK(){
  const n=buscarK(cclientes(cdocs())).filter(c=>c.neto>0||UI.kc).length,f=['ka','kv','ke','ks','kn','kc'].filter(hay).map(k=>FNOM[k]+': '+fTexto(k));
  return `<div class="card" id="kcard"><h3>Clientes con deuda <small>(${f.length?'con los filtros aplicados':'todos'} · clic en una fila para ver sus facturas)</small></h3><p><input id="kq" type="search" placeholder="Buscar por nombre, NIT/cédula o vendedor" value="${esc(UI.kq||'')}" style="min-width:300px"> <button id="kcsv" class="exp">⬇ Exportar ${n} clientes (según filtros)</button></p>${f.length?`<p class="mut">Filtros: ${esc(f.join(' · '))}</p>`:''}<div id="ktabla">${tablaK()}</div></div>`;
}
function vKcli(){
  if(!CAR)return sinCar();
  const docs=cdocs(),cl=cclientes(docs);
  return `${kpisCartera(docs,cl)}${UI.kc&&cl[0]?detalleCliente(cl[0]):''}
  ${cardClientesK()}`;
}
function vKven(){
  if(!CAR)return sinCar();
  const docs=cdocs(),cl=cclientes(docs),g=new Map();
  docs.forEach(d=>{const o=g.get(d.v)||{v:d.v,a:d.a,deuda:0,favor:0,viejo:0,c:new Set()};if(d.n>0){o.deuda+=d.n;o.c.add(d.k);if(d.dias>180)o.viejo+=d.n}else o.favor+=d.n;g.set(d.v,o)});
  const l=[...g.values()].sort((a,b)=>b.deuda-a.deuda);
  return `${kpisCartera(docs,cl)}
  <div class="grid2"><div class="card"><h3>Facturas pendientes por vendedor</h3>${filas(l.map(o=>({k:o.v,n:o.deuda,sub:o.c.size+' clientes',c:AREACOL[o.a]})),'kv','#104281',15)}</div>
  <div class="card"><h3>Facturas pendientes por área</h3>${filas(agrupa(docs.filter(d=>d.n>0),d=>d.a).map(x=>({...x,c:AREACOL[x.k]})),'ka','#2a78d6')}</div></div>
  <div class="card"><h3>Detalle por vendedor</h3><div class="sc"><table><tr><th>Vendedor</th><th>Área</th><th>Clientes</th><th>Facturas pendientes</th><th>Más de 180 días</th><th>Saldos a favor</th><th>Neto</th></tr>${l.map(o=>`<tr data-f="kv:${esc(o.v)}"><td>${esc(o.v)}</td><td>${esc(o.a)}</td><td>${o.c.size}</td><td>${money(o.deuda)}</td><td>${money(o.viejo)}</td><td>${money(o.favor)}</td><td><b>${money(o.deuda+o.favor)}</b></td></tr>`).join('')}</table></div></div>
  ${cardClientesK()}`;
}
function vKrev(){
  if(!CAR)return sinCar();
  const docs=cdocs(),favor=docs.filter(d=>d.n<0).sort((a,b)=>a.n-b.n),cont=docs.filter(d=>d.a==='Contabilidad y caja'),dif=docs.filter(d=>d.n>0&&/jur[ií]dic|no quiere pagar|moros|no contesta|no se logra contactar|no ha pagado/i.test(d.nota)),min=docs.filter(d=>d.n>0&&d.n<=5000);
  const tabla=(l,max=25)=>l.length?`<div class="sc"><table><tr><th>Cliente</th><th>Documento</th><th>Valor</th><th>A nombre de</th><th>Novedad</th></tr>${l.slice(0,max).map(d=>`<tr data-f="kc:${esc(d.k)}"><td>${esc(d.t)}</td><td>${esc(d.tipo)} ${esc(d.num)}</td><td>${money(d.n)}</td><td>${esc(d.v)}</td><td class="nov">${esc(d.nota)}</td></tr>`).join('')}</table></div>${l.length>max?`<p class="nota">Se muestran ${max} de ${l.length}, los de mayor valor.</p>`:''}`:'<p>Nada con estos filtros.</p>';
  return `<div class="hero">${kpi('Saldos a favor / sin cruzar',money(sum(favor,d=>d.n)),favor.length+' documentos','y')}${kpi('A nombre de contabilidad o caja',money(sum(cont,d=>d.n)),cont.length+' documentos: asignar al asesor','r')}${kpi('Cobro difícil según la novedad',money(sum(dif,d=>d.n)),dif.length+' facturas','r')}${kpi('Saldos de $5.000 o menos',money(sum(min,d=>d.n)),min.length+' documentos para ajuste')}</div>
  <div class="card"><h3>Cobro difícil <small>(jurídico, no contesta, no quiere pagar)</small></h3>${tabla([...dif].sort((a,b)=>b.n-a.n))}</div>
  <div class="card"><h3>Saldos a favor y pagos sin cruzar</h3>${tabla(favor)}</div>
  <div class="card"><h3>Saldos a nombre de contabilidad o caja</h3>${tabla([...cont].sort((a,b)=>Math.abs(b.n)-Math.abs(a.n)))}</div>`;
}
document.addEventListener('input',e=>{if(e.target.id==='kq'){UI.kq=e.target.value;UI.kp=0;$('#ktabla').innerHTML=tablaK()}});
document.addEventListener('click',e=>{
  if(e.target.id==='pcsv'){const pls=planVisitas(UI.pn||8).filter(p=>(!UI.ar||p.l.p===UI.ar)&&(!UI.as||p.l.key===UI.as)&&!esExtRuta(p.l.n));csv('plan_de_visitas.csv',[['Asesor','Área','#','Cliente','NIT','Por qué visitarlo','Compra al mes','Última visita','Deuda','Teléfono','Dirección','Ciudad'],...pls.flatMap(p=>p.lista.map((x,i)=>[p.l.n,p.l.p,i+1,x.c.t,x.c.k,x.motivos.join(' | '),Math.round(x.c.prom),x.dv===null?'Sin visita':fecha(M.corte-x.dv),x.d?Math.round(x.d.neto):0,telsTxt(ctc(x.c)||{}),(ctc(x.c)||{}).dir||'',(ctc(x.c)||{}).ciu||'']))]);return}
  const p=e.target.closest('[data-kp]');if(p){UI.kp=(UI.kp||0)+ +p.dataset.kp;$('#ktabla').innerHTML=tablaK();return}
  if(e.target.id==='kcsv'){const f=['ka','kv','ke','ks','kn','kc'].filter(hay),cl=buscarK(cclientes(cdocs())).filter(c=>c.neto>0||UI.kc),slug=f.map(k=>String(UI[k]).replace(/[^A-Za-z0-9]+/g,'-').slice(0,18)).join('_');
    csv('cartera'+(slug?'_'+slug:'')+'.csv',[['Cliente','NIT o cédula','Teléfono','Ciudad','Vendedor','Debe neto','Facturas','Días más antiguo','Última compra','¿Sigue comprando? (60 días)','Filtros aplicados'],...cl.map(c=>[c.t,c.k,c.tel,c.ciu,c.vend,Math.round(c.neto),c.nf,c.dias,c.ult?fecha(c.ult):'',c.compra?'Sí':'No',f.map(k=>FNOM[k]+': '+fTexto(k)).join(' | ')||'Ninguno'])])}
});
/* ========== visitas de asesores externos ========== */
let VIS=null,visErr='',visCargando=false;
let visT=0;
async function cargarVisitas(){
  if(visCargando)return;visCargando=true;visT=Date.now();
  try{const d=await pedir({accion:'visitas'});if(!d.registros)throw new Error('El registro de visitas todavía no está activado.');VIS={...d,t:Date.now()};visErr=''}
  catch(e){visErr=e.message;VIS=VIS&&{...VIS,t:Date.now()}}
  visCargando=false;
  if(VIS&&VIS.clave&&!TU.ini){TU.ini=true;tuCargar()}
  if((seccion(UI.tab)==='visitas'||UI.tab==='plan')&&!document.activeElement.matches('#view input'))render(true);
}
const enlaceVisita=()=>VIS?new URL('visita.html#v='+VIS.clave,location.href).href:'';
function pideVisitas(){
  if(!clave)return `<div class="card">Conectando con el servicio…</div>`;
  if(!VIS&&!visCargando||VIS&&Date.now()-VIS.t>60000)cargarVisitas();
  return VIS?'':`<div class="card ${visErr?'warn':''}">${esc(visErr||'Cargando…')} ${visErr?'<button data-vr>Reintentar</button>':''}</div>`;
}
/* se conecta y carga solo: sin clave todavía espera; si falla, reintenta cada 12 s */
setInterval(()=>{if(!clave||visCargando||!M)return;if(Date.now()-visT>(VIS?60000:visErr?12000:3000))cargarVisitas()},3000);
function vVform(){
  const falta=pideVisitas();if(falta)return falta;
  const u=enlaceVisita(),wa='https://wa.me/?text='+encodeURIComponent('Registre aquí cada visita a clientes: '+u);
  if(!TU.ini){TU.ini=true;tuCargar()}
  const hoy=hoyBog(),mias=VIS.registros.map(vfila).filter(x=>x.fh.startsWith(hoy)&&(!TU.nom||snm(x.asesor)===snm(TU.nom))),todasHoy=VIS.registros.map(vfila).filter(x=>x.fh.startsWith(hoy));
  const ir=`visita.html#v=${VIS.clave}`;
  return `<div id="tupanel">${tuHtml()||(esGestor()?'<div class="card"><h3>⏱ Turnos de los asesores externos</h3><p>El botón <b>Iniciar turno / Break / Almuerzo / Fin de turno</b> lo ve cada asesor externo al entrar con su enlace. Usted, desde coordinación, ve quién está en turno y dónde en <b>🧭 Turnos en vivo</b>.</p></div>':'')}</div>
  <a class="cta" href="${esc(u)}" target="_blank" rel="noopener" data-vnom><span>📍</span>Registrar una visita</a>
  <div class="gx"><div class="m"><b>${mias.length}</b><small>Mis visitas hoy</small></div><div class="m"><b>${todasHoy.length}</b><small>Visitas del equipo hoy</small></div></div>
  <details class="cmp"><summary>🔗 Enlace para los asesores externos</summary><p>Solo sirve para <b>registrar visitas y marcar turno</b>: no muestra ventas, comisiones ni cartera. Pídales guardarlo en la pantalla de inicio del celular.</p>
  <p><input id="venlace" readonly value="${esc(u)}" style="width:100%"></p><p><button data-vc>Copiar enlace</button> <a class="boton" href="${esc(wa)}" target="_blank" rel="noopener">Enviar por WhatsApp</a></p></details>`;
}
const vfila=r=>({id:r[0],fh:String(r[1]),asesor:String(r[2]),cliente:String(r[3]),atiende:r[4],logro:r[5],pend:r[6],obs:r[7],lat:+r[8],lng:+r[9],prec:r[10],acc:String(r[13]??''),res:String(r[14]??''),prox:String(r[15]??'')});
function vVlista(){
  const falta=pideVisitas();if(falta)return falta;
  const todas=VIS.registros.map(vfila).reverse(),l=todas.filter(x=>!UI.va||x.asesor===UI.va);
  const d=new Date(),iso=x=>new Date(x-x.getTimezoneOffset()*6e4).toISOString().slice(0,10),hoy=iso(d),semana=iso(new Date(d-6*864e5));
  const g=new Map();todas.forEach(x=>g.set(x.asesor,(g.get(x.asesor)||0)+1));const top=Math.max(...g.values(),1);
  return `<div class="hero">${kpi('Visitas hoy',l.filter(x=>x.fh.startsWith(hoy)).length,'Registradas en el día')}${kpi('Últimos 7 días',l.filter(x=>x.fh.slice(0,10)>=semana).length,new Set(l.filter(x=>x.fh.slice(0,10)>=semana).map(x=>x.cliente.toLowerCase())).size+' clientes distintos')}${kpi('Total registradas',l.length,UI.va?esc(UI.va):g.size+' asesores')}</div>
  ${todas.length?`<div class="card"><h3>Visitas por asesor <small>(clic para filtrar)</small></h3>${[...g].sort((a,b)=>b[1]-a[1]).map(([k,n])=>`<div class="row hb" data-f="va:${esc(k)}" data-tip="${esc(k)}|${n} visitas"><span>${esc(k)}</span><div class="bar"><i style="width:${n/top*100}%;background:#0f6b52"></i></div><em>${n}</em></div>`).join('')}</div>`:''}
  ${l.some(x=>x.acc)?(()=>{const con=l.filter(x=>x.acc),c=new Map();con.forEach(x=>x.acc.split(' | ').forEach(a=>c.set(a,(c.get(a)||0)+1)));return `<div class="card"><h3>Acciones realizadas <small>(en ${con.length} visitas con checklist)</small></h3>${[...c].sort((a,b)=>b[1]-a[1]).map(([a,n])=>`<div class="row hb"><span>${esc(a)}</span><div class="bar"><i style="width:${n/con.length*100}%;background:#0f6b52"></i></div><em>${pct(n/con.length)}</em></div>`).join('')}</div>`})():''}
  <div class="card"><h3>Visitas registradas</h3><p><button data-vr>Actualizar</button> <button data-vx>Exportar</button> <a class="boton" href="${esc(VIS.hoja)}" target="_blank" rel="noopener">Abrir en Google Sheets</a></p>
  ${l.length?`<div class="sc"><table><tr><th>Fecha y hora</th><th>Asesor</th><th>Cliente</th><th>Atendió</th><th>Resultado</th><th>Acciones realizadas</th><th>Próxima visita</th><th>Logro</th><th>Pendientes</th><th>Observación</th><th>Ubicación</th></tr>${l.slice(0,100).map(x=>`<tr><td>${esc(x.fh.slice(0,16))}</td><td>${esc(x.asesor)}</td><td><b>${esc(x.cliente)}</b></td><td>${esc(x.atiende)}</td><td>${esc(x.res)||'—'}</td><td class="nov">${x.acc?x.acc.split(' | ').map(a=>'✓ '+esc(a)).join('<br>'):'—'}</td><td>${esc(x.prox)||'—'}</td><td class="nov">${esc(x.logro)}</td><td class="nov">${esc(x.pend)}</td><td class="nov">${esc(x.obs)}</td><td><a href="https://www.google.com/maps?q=${x.lat},${x.lng}" target="_blank" rel="noopener">Ver mapa</a><br><small>±${esc(x.prec)} m</small></td></tr>`).join('')}</table></div>${l.length>100?'<p class="nota">Se muestran las 100 más recientes.</p>':''}`:'<p>Todavía no hay visitas registradas.</p>'}</div>`;
}
document.addEventListener('click',e=>{
  if(e.target.closest('[data-vr]')){visErr='';if(VIS)VIS.t=0;else render(true);cargarVisitas()}
  if(e.target.closest('[data-vc]')){const i=$('#venlace');i.select();navigator.clipboard?.writeText(i.value).catch(()=>document.execCommand('copy'));e.target.textContent='Copiado ✓'}
  if(e.target.closest('[data-vx]'))csv('visitas.csv',[['Fecha y hora','Asesor','Cliente','Atendió','Logro','Pendientes','Observación','Latitud','Longitud','Precisión (m)','Resultado','Acciones realizadas','Próxima visita'],...VIS.registros.map(vfila).filter(x=>!UI.va||x.asesor===UI.va).map(x=>[x.fh,x.asesor,x.cliente,x.atiende,x.logro,x.pend,x.obs,String(x.lat),String(x.lng),x.prec,x.res,x.acc,x.prox])]);
});
/* ---------- v28: accesos por persona, promesas de pago, cierres de mes y vista del asesor ---------- */
let YO=null,PROM=null,promCarg=false,promErr='',CIE=null,cieCarg=false,cieErr='',USR=null,ACC=null,usrCarg=false,usrErr='',RES=null,nuevaClave=null,pubMsg=null;
const esExterno=()=>!!YO&&YO.rol==='asesor'&&/externo/i.test(YO.sup||''),verExterna=()=>esGestor()||esExterno();
const limitado=()=>!!YO&&(YO.rol==='asesor'||YO.rol==='lider'),esAdmin=()=>!YO||YO.rol==='admin',esGestor=()=>!YO||!limitado();
const hoyBog=(mas=0)=>new Date(Date.now()+mas*864e5).toLocaleDateString('en-CA',{timeZone:'America/Bogota'});
const ERRK={permiso:'Su acceso no permite esta acción',datos:'Revise los datos del formulario',clave:'Su usuario no tiene acceso al tablero',grande:'El resumen es demasiado grande',accion:'El servicio aún no está actualizado',existe:'Ya existe una persona con esa cédula',credenciales:'La clave actual no es correcta',corta:'La clave debe tener mínimo 6 caracteres',bloqueado:'Demasiados intentos. Espere 15 minutos.'};
async function enviarK(d){
  const k=await sesionApp();if(!k){volverApp();throw new Error('Ingrese primero en la app Johnson')}
  const r=await fetch(SERV(),{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({k,...d})});
  const j=await r.json();if(j.error)throw new Error(ERRK[j.error]||j.error);return j;
}
const enlaceBase=()=>location.origin+location.pathname.replace(/[^/]*$/,'');
async function identificar(){
  if(YO||!clave||!SERV())return;
  const y=await pedir({accion:'yo'});
  if(!y.rol)return; // servicio anterior: se comporta como llave maestra
  YO=y;try{$('#salir').title='Sesión de '+y.nombre}catch{}
  try{const ini=n=>String(n||'').split(/\s+/).filter(Boolean).slice(0,2).map(x=>x[0]).join('').toUpperCase();$('#pjAv').textContent=ini(y.nombre)||'·';$('#pjN').textContent=String(y.nombre||'').split(/\s+/).slice(0,2).join(' ').toUpperCase();$('#pjR').textContent=({admin:'Administrador',coord:'Coordinación',lider:'Líder de punto',asesor:'Asesor'})[y.rol]||y.rol||''}catch{}
  if(limitado())await copia('clear');
}
let PTO=null;
/* ----- vista del líder: solo su punto (el servicio filtra por el rol en Supabase) ----- */
function vLider(){
  const L=((PTO&&PTO.asesores)||[]).filter(x=>x&&x.resumen);
  if(!L.length)return `<div class="card warn"><h3>Hola, ${esc(YO.nombre)} <small>Líder · ${esc(YO.punto||'')}</small></h3><p>Todavía no hay resúmenes publicados para su punto. Coordinación los publica después de cada actualización.</p></div>`;
  const t=L.reduce((a,x)=>({meta:a.meta+(+x.resumen.meta||0),venta:a.venta+(+x.resumen.venta||0),proy:a.proy+(+x.resumen.proy||0)}),{meta:0,venta:0,proy:0});
  const av=t.meta?t.venta/t.meta:0,pp=t.meta?t.proy/t.meta:0,c=L[0].resumen.corte||'';
  return `<div class="card"><h3>Hola, ${esc(YO.nombre)} <small>Líder · ${esc(YO.punto||'')} · datos al ${esc(c)}</small></h3></div>
  <div class="hero">${kpi('Meta del punto',short(t.meta),esc(YO.punto||''))}${kpi('Lleva vendido',short(t.venta),pct(av)+' de la meta')}${kpi('Proyección al cierre',short(t.proy),pct(pp)+' de la meta')}${kpi('Asesores',L.length,'en su punto')}</div>
  <div class="card"><h3>👥 Asesores de ${esc(YO.punto||'su punto')}</h3><div class="sc"><table><tr><th>Asesor</th><th>Meta</th><th>Vendido</th><th>% de meta</th><th>Proyección</th><th>Necesita por día</th></tr>${[...L].sort((a,b)=>(b.resumen.av||0)-(a.resumen.av||0)).map(x=>`<tr><td>${esc(x.asesor)}</td><td>${money(x.resumen.meta)}</td><td>${money(x.resumen.venta)}</td><td>${pct(x.resumen.av)}</td><td>${pct(x.resumen.pp)}</td><td>${short(x.resumen.dia)}</td></tr>`).join('')}</table></div></div>`;
}
async function modoAsesor(){
  const [r,p,pt]=await Promise.all([pedir({accion:'resumen'}),pedir({accion:'promesas'}),YO.rol==='lider'?pedir({accion:'resumen_punto'}):Promise.resolve(null)]);
  PROM=p.promesas||[];RES=r;PTO=pt;
  $('#empty').hidden=true;$('#app').hidden=false;
  $('#view').innerHTML=(YO.rol==='lider'?vLider():'')+vAsesor();
  status(`Sesión de ${YO.nombre} · resumen del ${RES.actualizado||'—'} · revisado ${new Date().toLocaleTimeString('es-CO',{hour:'2-digit',minute:'2-digit'})}`);
}
/* ----- promesas ----- */
function cargarProm(){if(promCarg)return;promCarg=true;pedir({accion:'promesas'}).then(d=>{PROM=d.promesas||[];promErr=''}).catch(e=>{promErr=e.message}).finally(()=>{promCarg=false;render(true)})}
function clientesProm(){
  if(limitado()&&!CAR){const r=RES&&RES.resumen;return r?[...(r.car||[]).map(c=>({k:c.k,t:c.t,v:c.neto})),...(r.plan||[]).filter(c=>c.k).map(c=>({k:c.k,t:c.t,v:0}))]:[]}
  if(!CAR)return [];return cclientes(cdocs(['ka','kv','ke','ks','kc','kn'])).filter(c=>c.neto>0).map(c=>({k:c.k,t:c.t,v:c.neto}));
}
function vPromForm(){
  const cl=clientesProm(),vistos=new Set();
  return `<div class="card"><h3>🤝 Registrar promesa de pago</h3><p>Quedan guardadas en la hoja “Promesas” del archivo de gestión.</p>
  <div class="frm"><label>Cliente<input id="pm-cli" list="pm-lista" placeholder="Escriba el nombre o el NIT" autocomplete="off"></label>
  <datalist id="pm-lista">${cl.filter(c=>!vistos.has(c.k)&&vistos.add(c.k)).map(c=>`<option value="${esc(c.k)} · ${esc(c.t.replace(/^\d+\s*/,''))}">${c.v?'Debe '+esc(short(c.v)):''}</option>`).join('')}</datalist>
  <label>Valor prometido<input id="pm-val" type="number" min="1" inputmode="numeric" placeholder="Ej. 1500000"></label>
  <label>Fecha prometida<input id="pm-fec" type="date" value="${hoyBog(3)}" min="${hoyBog()}"></label>
  <label>Nota<input id="pm-nota" maxlength="300" placeholder="Quién promete, cómo pagará…"></label></div>
  <p><button data-pm="crear" class="pri">Guardar promesa</button> <span id="pm-msg"></span></p></div>`;
}
function vPromTabla(){
  if(promErr)return `<div class="card warn"><p>No pude leer las promesas: ${esc(promErr)} <button data-pm="recargar">Reintentar</button></p></div>`;
  if(!PROM){cargarProm();return `<div class="card"><p>Cargando promesas…</p></div>`}
  const h=hoyBog(),l=[...PROM].sort((a,b)=>(a[8]==='Pendiente'?0:1)-(b[8]==='Pendiente'?0:1)||String(a[6]).localeCompare(String(b[6])));
  return `<div class="card"><h3>Promesas registradas <small>(${l.length})</small></h3>${l.length?`<div class="sc"><table><tr><th>Cliente</th><th>Valor</th><th>Fecha prometida</th><th>Registró</th><th>Nota</th><th>Estado</th><th></th></tr>
  ${l.map(r=>{const pend=r[8]==='Pendiente',venc=pend&&String(r[6])<h,hoy=pend&&String(r[6])===h;
    return `<tr><td>${esc(r[4])}<br><small>${esc(r[3])}</small></td><td>${money(r[5])}</td><td>${esc(r[6])} ${venc?'<span class="b r">Vencida</span>':hoy?'<span class="b y">Vence hoy</span>':''}</td><td>${esc(r[2])}<br><small>${esc(String(r[1]).slice(0,10))}</small></td><td>${esc(r[7])}</td>
    <td><span class="b ${r[8]==='Cumplida'?'g':r[8]==='Incumplida'?'r':'y'}">${esc(r[8])}</span></td>
    <td>${pend?`<button data-pm="Cumplida" data-id="${esc(r[0])}">✓ Cumplió</button> <button data-pm="Incumplida" data-id="${esc(r[0])}">✕ Incumplió</button> <button data-pm="Reprogramada" data-id="${esc(r[0])}">⏭ +3 días</button>`:''}</td></tr>`}).join('')}</table></div>`:'<p>Aún no hay promesas registradas.</p>'}</div>`;
}
function vPromesas(){
  if(!CAR)return sinCar();
  const l=PROM||[],h=hoyBog(),pend=l.filter(r=>r[8]==='Pendiente'),venc=pend.filter(r=>String(r[6])<h),cum=l.filter(r=>r[8]==='Cumplida'),inc=l.filter(r=>r[8]==='Incumplida');
  return `<div class="hero">${kpi('Promesas pendientes',pend.length,short(sum(pend,r=>+r[5]))+' prometidos')}${kpi('Vencidas sin cerrar',venc.length,short(sum(venc,r=>+r[5])),venc.length?'r':'')}${kpi('Cumplidas',cum.length,short(sum(cum,r=>+r[5])))}${kpi('Nivel de cumplimiento',cum.length+inc.length?pct(cum.length/(cum.length+inc.length)):'—',inc.length+' incumplidas')}</div>${vPromForm()}${vPromTabla()}${vMiClave()}`;
}
/* ----- vista del asesor ----- */
function vAsesor(){
  const r=RES&&RES.resumen;
  if(!r&&YO.rol==='lider')return `${vPromForm()}${vPromTabla()}`;
  if(!r)return `<div class="card warn"><h3>Hola, ${esc(YO.nombre)}</h3><p>Todavía no hay un resumen publicado para usted. Coordinación lo publica después de cada actualización.</p></div>${vPromForm()}${vPromTabla()}${vMiClave()}`;
  return `<div class="card"><h3>Hola, ${esc(YO.nombre)} <small>${esc(r.p)} · datos al ${esc(r.corte)}</small></h3></div>
  <div class="hero">${kpi('Su meta',short(r.meta),esc(r.p))}${kpi('Lleva vendido',short(r.venta),pct(r.av)+' de su meta')}${kpi('Proyección al cierre',short(r.proy),pct(r.pp)+' de su meta')}${kpi('Necesita por día',short(r.dia),r.rest+' días hábiles por delante')}</div>
  <div class="card"><h3>🗺️ Clientes para visitar</h3>${(r.plan||[]).length?`<div class="sc"><table><tr><th>#</th><th>Cliente</th><th>Por qué visitarlo</th><th>Compra al mes</th><th>Última visita</th></tr>${r.plan.map((x,i)=>`<tr><td>${i+1}</td><td>${esc(x.t)}${x.tel?'<br><small>Tel. '+esc(x.tel)+'</small>':''}</td><td>${(x.m||[]).map(m=>`<div>${esc(m)}</div>`).join('')}</td><td>${short(x.prom)}</td><td>${x.dv==null?'Sin visita registrada':'hace '+x.dv+' d'}</td></tr>`).join('')}</table></div>`:'<p>No hay clientes priorizados por ahora.</p>'}</div>
  <div class="card"><h3>🧾 Sus clientes con deuda</h3>${(r.car||[]).length?`<div class="sc"><table><tr><th>Cliente</th><th>Debe</th><th>Días vencido</th><th>Teléfono</th></tr>${r.car.map(c=>`<tr><td>${esc(c.t)}</td><td>${money(c.neto)}</td><td>${c.dias>0?c.dias:'Al día'}</td><td>${esc(c.tel||'')}</td></tr>`).join('')}</table></div>`:'<p>Ninguno de sus clientes tiene deuda registrada.</p>'}</div>
  ${vPromForm()}${vPromTabla()}${vMiClave()}`;
}
/* ----- cierres de mes ----- */
function mesCierre(){const v=ym(M.corte);return Math.floor(v/12)+'-'+String(v%12+1).padStart(2,'0')}
function modeloCierre(){const d0=UI.day,sn=UI.sinSub;UI.day=null;UI.sinSub=false;setDay();const m=model();UI.day=d0;UI.sinSub=sn;setDay();return m}
function cargarCie(){if(cieCarg)return;cieCarg=true;pedir({accion:'cierres'}).then(d=>{CIE=d.cierres||[];cieErr=''}).catch(e=>{cieErr=e.message}).finally(()=>{cieCarg=false;render(true)})}
function filasCierre(){
  const m=modeloCierre();
  return [['total','Total','',m.t.meta,m.t.venta,m.t.av,m.t.com,m.t.comx],...m.puntos.filter(p=>p.meta).map(p=>['area',p.p,p.p,p.meta,p.venta,p.av,p.com,p.comx]),...m.lineas.filter(l=>l.meta&&!/vacante/i.test(l.n)).map(l=>['asesor',l.n,l.p,l.meta,l.venta,l.av,l.com,l.comx])];
}
function matrizCierres(tipo,meses){
  const nom=[...new Set(CIE.filter(r=>r[1]===tipo).map(r=>r[2]+'|'+r[3]))];
  return `<div class="sc"><table><tr><th>${tipo==='area'?'Área':'Asesor'}</th>${meses.map(m=>`<th>${m}</th>`).join('')}</tr>${nom.map(k=>{const [n,a]=k.split('|');return `<tr><td>${esc(n)}${tipo==='asesor'?'<br><small>'+esc(a)+'</small>':''}</td>${meses.map(m=>{const r=CIE.find(x=>x[0]===m&&x[1]===tipo&&x[2]===n&&x[3]===a);return `<td>${r?pct(+r[6]):'—'}</td>`}).join('')}</tr>`}).join('')}</table></div>`;
}
function vCierres(){
  if(!esGestor())return `<div class="card warn"><p>Esta sección es solo para coordinación.</p></div>`;
  if(cieErr)return `<div class="card warn"><p>No pude leer los cierres: ${esc(cieErr)} <button data-ci="recargar">Reintentar</button></p></div>`;
  if(!CIE){cargarCie();return `<div class="card"><p>Cargando cierres…</p></div>`}
  const meses=[...new Set(CIE.map(r=>String(r[0])))].sort(),tot=meses.map(m=>CIE.find(r=>String(r[0])===m&&r[1]==='total')).filter(Boolean),mes=mesCierre(),ya=meses.includes(mes);
  return `<div class="card"><h3>📚 Cierre de mes</h3><p>Guarda la foto del mes (meta, venta, cumplimiento y comisión por área y por asesor) para comparar mes contra mes. Si guarda otra vez el mismo mes, se reemplaza.</p>
  <p>Mes en pantalla: <b>${mes}</b> · corte ${dlabel(M.corte)} · día hábil ${M.trans} de ${M.total}. ${M.trans<M.total?'<span class="b y">El mes aún no termina</span>':'<span class="b g">Mes completo</span>'}${ya?' <span class="b n">Ya hay un cierre guardado de este mes</span>':''}</p>
  <p><button data-ci="guardar" class="pri">💾 Guardar cierre de ${mes}</button> <span id="ci-msg"></span></p></div>
  ${tot.length?`<div class="card"><h3>Comportamiento mensual</h3><div class="sc"><table><tr><th>Mes</th><th>Meta</th><th>Vendido</th><th>Cumplimiento</th><th>Variación de venta</th><th>Comisión real</th><th>Corte</th></tr>${tot.map((r,i)=>{const p=tot[i-1],v=p&&+p[5]?(+r[5]-+p[5])/+p[5]:null;return `<tr><td>${esc(r[0])}</td><td>${money(r[4])}</td><td>${money(r[5])}</td><td>${pct(+r[6])}</td><td>${v==null?'—':`<span style="color:${v>=0?'#0f6b52':'#d03b3b'}">${v>=0?'▲':'▼'} ${pct(Math.abs(v))}</span>`}</td><td>${money(r[7])}</td><td>${esc(r[9])}</td></tr>`}).join('')}</table></div></div>
  <div class="card"><h3>Cumplimiento por área</h3>${matrizCierres('area',meses)}</div><div class="card"><h3>Cumplimiento por asesor</h3>${matrizCierres('asesor',meses)}</div>`:'<div class="card"><p>Todavía no hay cierres guardados.</p></div>'}`;
}
/* ----- accesos (solo administrador) ----- */
function cargarUsr(){}
function armarResumenes(){
  const pls=planVisitas(8),debt=new Map(),res={};
  if(CAR)cclientes(cdocs(['ka','kv','ke','ks','kc','kn'])).forEach(c=>{if(c.neto>0)debt.set(c.k,c)});
  const cl=clientes();
  pls.forEach(pl=>{const l=pl.l,rest=M.rest||0;
    res[l.key]={n:l.n,p:l.p,meta:Math.round(l.meta),venta:Math.round(l.venta),av:l.av,proy:Math.round(l.proy),pp:l.pp,dia:Math.round(rest?Math.max(l.meta-l.venta,0)/rest:0),rest,corte:dlabel(M.corte),
      plan:pl.lista.map(x=>({k:x.c.k,t:x.c.t.replace(/^\d+\s*/,''),m:x.motivos.map(s=>s.replace(/[🟠🔴📉⏰🧾]/gu,'').trim()),prom:Math.round(x.c.prom),dv:x.dv,tel:x.d&&x.d.tel||''})),
      car:cl.filter(c=>c.linea===l.key&&debt.has(c.k)).map(c=>debt.get(c.k)).sort((a,b)=>b.neto-a.neto).slice(0,15).map(c=>({k:c.k,t:c.t.replace(/^\d+\s*/,''),neto:Math.round(c.neto),dias:c.dias,tel:c.tel||''}))}});
  return res;
}
/* ----- acciones ----- */
document.addEventListener('click',async e=>{
  const b=e.target.closest('[data-pm],[data-ci],[data-pub]');if(!b)return;
  const msg=(id,t,mal)=>{const s=$('#'+id);if(s){s.textContent=t;s.style.color=mal?'#d03b3b':'#0f6b52'}else status(t,mal)};
  try{
    if(b.dataset.pm){
      const a=b.dataset.pm;
      if(a==='recargar'){promErr='';PROM=null;return limitado()?cargarProm():render(true)}
      if(a==='crear'){
        const v=$('#pm-cli').value.trim(),i=v.indexOf(' · '),nit=i>0?v.slice(0,i):v,cli=i>0?v.slice(i+3):v;
        b.disabled=true;await enviarK({accion:'promesa_crear',nit,cliente:cli,valor:+$('#pm-val').value,fecha:$('#pm-fec').value,nota:$('#pm-nota').value});
        msg('pm-msg','Promesa guardada ✓');PROM=null;promErr='';cargarProm();return;
      }
      const o={accion:'promesa_estado',id:b.dataset.id,estado:a};if(a==='Reprogramada'){o.fecha=hoyBog(3)}
      b.disabled=true;await enviarK(o);PROM=null;cargarProm();return;
    }
    if(b.dataset.ci){
      if(b.dataset.ci==='recargar'){cieErr='';CIE=null;return render(true)}
      b.disabled=true;const r=await enviarK({accion:'cierre_guardar',mes:mesCierre(),corte:fecha(M.corte),filas:filasCierre()});
      msg('ci-msg','Cierre guardado ✓ ('+r.n+' filas)');CIE=null;cargarCie();return;
    }
    if(b.dataset.pub){
      b.disabled=true;const r=armarResumenes(),n=Object.keys(r).length;await enviarK({accion:'publicar_resumenes',resumenes:r});
      pubMsg=`<p><b>✓ ${n} resúmenes publicados.</b> Cada persona ve lo suyo al entrar a la app (asesor: su resumen; líder: su punto).</p>`;
      return render(true);
    }
  }catch(x){b.disabled=false;msg(b.dataset.pm?'pm-msg':b.dataset.ci?'ci-msg':b.dataset.pub?'pub-msg':'us-msg',x.message,true)}
});
function vMiClave(){return ''}
function vAccesos(){
  if(!esGestor())return `<div class="card warn"><p>Esta sección es solo para coordinación.</p></div>`;
  return `<div class="card"><h3>📤 Resumen para los asesores y líderes</h3><p>Después de actualizar la información, publique el resumen: cada asesor ve solo lo suyo y cada líder ve solo su punto. <b>Quién es cada persona, su rol y su punto se administran en la app Johnson (Supabase)</b>, no aquí.</p><p><button data-pub="1" class="pri">Publicar resúmenes ahora</button> <span id="pub-msg"></span></p>${pubMsg||''}</div>`;
}
/* ----- carta de metas ----- */
const CART={p:'0',m:'',cfg:Object.assign({empresa:'Distribuciones Johnson',lema:'Desde 1993',direccion:'',ciudad:'Medellín',firmante:'',cargoF:'Gerencia Comercial',escala:false,compromisos:[
  'Alcanzar o superar la meta de ventas asignada para el mes, realizando seguimiento diario a su avance.',
  'Brindar a sus clientes una atención oportuna y de calidad, cuidando la relación comercial de largo plazo.',
  'Gestionar activamente la cartera de sus clientes, procurando que los pagos se realicen dentro de los plazos acordados.',
  'Registrar de manera completa y oportuna sus visitas y gestiones comerciales en las herramientas dispuestas por la compañía.',
  'Reactivar a los clientes que han dejado de comprar y desarrollar nuevos clientes.',
  'Participar en las reuniones de seguimiento y comunicar con anticipación cualquier dificultad que afecte el cumplimiento.',
  'Actuar con ética, transparencia y espíritu de trabajo en equipo.'].join('\n')},store.get('carta',{}))};
function personasCarta(){
  const h=M&&M.metasHoja;if(!h)return [];
  const out=[];
  h.filas.forEach(f=>{
    const tot=/^total del punto/i.test(f.n),mm=f.n.match(/\(([^)]+)\)/);
    if(tot){if(!mm)return;out.push({nombre:mm[1].replace(/\s*\(líder\)/i,'').trim(),area:f.p,cargo:'Responsable del punto de venta '+f.p,v:f.v,punto:null});return}
    if(/vacante/i.test(f.n))return;
    const lid=/\(líder\)/i.test(f.n),tp=h.filas.find(x=>x.p===f.p&&/^total del punto/i.test(x.n));
    out.push({nombre:f.n.replace(/\s*\(líder\)/i,'').trim(),area:f.p,cargo:(lid?'Líder del equipo ':'Asesor comercial ')+'· '+f.p,v:f.v,punto:tp?tp.v:null});
  });
  return out.filter(p=>p.v.some(x=>x>0));
}
const MESES_ES=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const fechaLarga=()=>{const d=new Date(new Date().toLocaleString('en-US',{timeZone:'America/Bogota'}));return d.getDate()+' de '+MESES_ES[d.getMonth()]+' de '+d.getFullYear()};
const mayus=t=>t.charAt(0).toUpperCase()+t.slice(1);
function cartaHTML(p,mi,c,logo,conMem){
  const h=M.metasHoja,mes=h.meses[mi],meta=p.v[mi],actual=mes.toLowerCase()===MESES_ES[ym(M.corte)%12]+' '+Math.floor(ym(M.corte)/12);
  const filas=[['Meta de ventas asignada a usted',money(meta)]];
  if(p.punto&&p.punto[mi])filas.push(['Meta total del punto de venta '+p.area,money(p.punto[mi])]);
  if(actual&&M.total){filas.push(['Días hábiles del mes',String(M.total)]);filas.push(['Venta diaria promedio requerida',money(meta/M.total)])}
  const esc_=(M.escala[p.area]||[]).filter(([t,r])=>r>0);
  const comp=c.compromisos.split('\n').map(s=>s.trim()).filter(Boolean);
  return `<div class="carta">${conMem?'':`<div class="mem">${logo?`<img src="${logo}" alt="">`:''}<div><b>${esc(c.empresa)}</b><span>${esc(c.lema)}</span></div></div>`}
  <p class="der">${esc(c.ciudad)}, ${fechaLarga()}</p>
  <p>Señor(a)<br><b>${esc(p.nombre.toUpperCase())}</b><br>${esc(p.cargo)}<br>${esc(c.empresa)}<br>Ciudad</p>
  <p><b>Asunto: Socialización de metas comerciales — ${esc(mayus(mes))}</b></p>
  <p>Respetado(a) ${esc(p.nombre)}:</p>
  <p>Reciba un cordial saludo. Con el propósito de mantener una comunicación clara y transparente sobre los objetivos de la compañía, nos permitimos socializar formalmente la meta de ventas asignada a usted para el mes de <b>${esc(mes)}</b>, la cual constituye el referente para el seguimiento de su gestión comercial durante el período.</p>
  <table class="mt">${filas.map(f=>`<tr><td>${esc(f[0])}</td><td><b>${esc(f[1])}</b></td></tr>`).join('')}</table>
  <p>Para el logro de este objetivo, la compañía espera de usted los siguientes compromisos:</p>
  <ol>${comp.map(s=>`<li>${esc(s)}</li>`).join('')}</ol>
  ${c.escala&&esc_.length?`<p>El reconocimiento por cumplimiento se liquidará conforme a la escala vigente para su área:</p><table class="mt"><tr><td><b>Cumplimiento de la meta</b></td><td><b>Reconocimiento sobre la venta</b></td></tr>${esc_.map(([t,r])=>`<tr><td>Desde el ${pct(t)}</td><td>${(r*100).toLocaleString('es-CO',{maximumFractionDigits:2})}%</td></tr>`).join('')}</table>`:''}
  <p>Su gestión es fundamental para alcanzar los resultados del período. Reiteramos nuestra disposición para acompañarle y apoyarle en lo que requiera, y agradecemos su compromiso y dedicación con la compañía.</p>
  <p>Atentamente,</p><div class="fir"><span></span><b>${esc(c.firmante||'______________________')}</b><br>${esc(c.cargoF)}<br>${esc(c.empresa)}</div>
  <div class="rec">Recibido y aceptado:<br><br>Firma: ______________________________ &nbsp; C.C.: ________________ &nbsp; Fecha: ____________</div>
  ${conMem?'':`<div class="pie">${esc(c.empresa)}${c.direccion?' · '+esc(c.direccion):''}</div>`}</div>`;
}
const CSS_CARTA=`.carta{font:13px/1.5 Georgia,'Times New Roman',serif;color:#1d2733;background:#fff;padding:36px 48px;max-width:780px;margin:0 auto;box-sizing:border-box}.carta .mem{display:flex;align-items:center;gap:16px;border-bottom:3px solid #104281;padding-bottom:10px;margin-bottom:22px}.carta .mem img{height:64px}.carta .mem b{display:block;font-size:22px;color:#104281;letter-spacing:.5px}.carta .mem span{font-size:12px;color:#6b7785;font-style:italic}.carta .der{text-align:right}.carta p{margin:0 0 12px;text-align:justify}.carta ol{margin:0 0 12px;padding-left:22px}.carta li{margin-bottom:4px;text-align:justify}.carta table.mt{border-collapse:collapse;margin:4px 0 14px;width:100%}.carta .mt td{border:1px solid #b9c3cf;padding:6px 10px}.carta .mt tr td:first-child{background:#eef3f9;width:60%}.carta .fir{margin-top:34px}.carta .fir span{display:block;width:240px;border-top:1px solid #1d2733;margin-bottom:4px}.carta .rec{margin-top:26px;border:1px dashed #9aa6b4;padding:10px 12px;font-size:12px}.carta .pie{margin-top:22px;border-top:1px solid #b9c3cf;padding-top:6px;text-align:center;font-size:11px;color:#6b7785}`;
const CSS_MEM=`.cartaP{background:#fff center top/100% 100% no-repeat;padding:14% 8% 11% 13.4%;box-sizing:border-box;box-shadow:0 2px 10px rgba(0,0,0,.18);max-width:794px;margin:0 auto;min-height:1027px}.cartaP .carta{padding:0;max-width:none;background:none}`;
let membURL=null;
async function membData(){if(membURL!==null)return membURL;try{const b=await (await fetch('membrete.png')).blob();membURL=await new Promise(r=>{const f=new FileReader();f.onload=()=>r(f.result);f.readAsDataURL(b)})}catch{membURL=''}return membURL}
let logoURL=null;
async function logoData(){if(logoURL!==null)return logoURL;try{const b=await (await fetch('logo.jpg')).blob();logoURL=await new Promise(r=>{const f=new FileReader();f.onload=()=>r(f.result);f.readAsDataURL(b)})}catch{logoURL=''}return logoURL}
function leerCarta(){
  const c=CART.cfg;['empresa','lema','direccion','ciudad','firmante','cargoF','compromisos'].forEach(k=>{const el=$('#ct-'+k);if(el)c[k]=el.value});const e=$('#ct-escala');if(e)c.escala=e.checked;store.set('carta',c);
  CART.p=$('#ct-p').value;CART.m=$('#ct-m').value;
}
function seleccionCarta(){
  const ps=personasCarta(),mes=+CART.m;
  const lista=CART.p==='all'?ps.map((p,i)=>({p,i})).filter(x=>x.p.v[mes]>0):[{p:ps[+CART.p],i:+CART.p}].filter(x=>x.p&&x.p.v[mes]>0);
  return lista.map(x=>x.p);
}
async function pintarCarta(){
  leerCarta();const lg=await logoData(),mb=await membData(),sel=seleccionCarta(),box=$('#ct-prev');if(!box)return;
  box.innerHTML=sel.length?`<style>${CSS_CARTA}${CSS_MEM}</style><div class="cartaP" style="background-image:url(${mb})">${cartaHTML(sel[0],+CART.m,CART.cfg,lg,true)}</div>${sel.length>1?`<p class="np"><b>Se generarán ${sel.length} cartas</b> (una por persona, cada una en su hoja). Arriba ve la primera como muestra.</p>`:''}`:'<p>Esa persona no tiene meta asignada para el mes elegido.</p>';
}
function vCarta(){
  const h=M.metasHoja;
  if(!h)return `<div class="card warn"><h3>✉️ Carta de metas</h3><p>No encontré la hoja «metas» en el archivo de seguimiento, que es la fuente de las metas de cada persona.</p></div>`;
  const ps=personasCarta(),c=CART.cfg;
  if(!CART.m){const hoy=MESES_ES[ym(M.corte)%12]+' '+Math.floor(ym(M.corte)/12);const i=h.meses.findIndex(x=>x.toLowerCase()===hoy);CART.m=String(i>=0?i:0)}
  setTimeout(pintarCarta,0);
  return `<div class="card"><h3>✉️ Carta de metas del mes</h3><p>Genera una carta formal con membrete que socializa la meta de la persona elegida para el mes elegido, tomada de la hoja «metas», junto con los compromisos. Puede editar todo el texto antes de imprimir.</p>
  <div class="frm" id="ct-form"><label>Persona<select id="ct-p"><option value="all" ${CART.p==='all'?'selected':''}>— Todo el equipo (una carta por persona) —</option>${ps.map((p,i)=>`<option value="${i}" ${String(i)===CART.p?'selected':''}>${esc(p.nombre)} · ${esc(p.area)}</option>`).join('')}</select></label>
  <label>Mes<select id="ct-m">${h.meses.map((m,i)=>`<option value="${i}" ${String(i)===CART.m?'selected':''}>${esc(m)}</option>`).join('')}</select></label>
  <label>Empresa (membrete)<input id="ct-empresa" value="${esc(c.empresa)}"></label><label>Lema<input id="ct-lema" value="${esc(c.lema)}"></label><label>Dirección / teléfono (pie, opcional)<input id="ct-direccion" value="${esc(c.direccion)}"></label><label>Ciudad<input id="ct-ciudad" value="${esc(c.ciudad)}"></label>
  <label>Firma: nombre<input id="ct-firmante" value="${esc(c.firmante)}" placeholder="Nombre de quien firma"></label><label>Firma: cargo<input id="ct-cargoF" value="${esc(c.cargoF)}"></label></div>
  <label style="display:block;margin:8px 0">Compromisos (uno por línea)<textarea id="ct-compromisos" rows="7" style="width:100%;padding:9px;border:1px solid #c7d0db;border-radius:8px;font:inherit">${esc(c.compromisos)}</textarea></label>
  <label><input type="checkbox" id="ct-escala" ${c.escala?'checked':''}> Incluir la escala de reconocimiento (comisión) de su área</label>
  <p><button class="pri" data-ct="imprimir">🖨️ Imprimir / guardar PDF</button> <button data-ct="word">⬇ Descargar para Word</button></p></div>
  <div class="card"><div id="ct-prev" style="background:#e8edf3;padding:12px;border-radius:8px;overflow:auto"><p>Preparando la carta…</p></div></div>`;
}
document.addEventListener('input',e=>{if(e.target.closest('#ct-form,#ct-compromisos,#ct-escala'))pintarCarta()});
document.addEventListener('change',e=>{if(e.target.closest('#ct-form,#ct-escala'))pintarCarta()});
document.addEventListener('click',async e=>{
  const b=e.target.closest('[data-ct]');if(!b)return;
  leerCarta();const lg=await logoData(),mb=await membData(),sel=seleccionCarta();if(!sel.length)return;
  const word=b.dataset.ct==='word';
  const cuerpo=word?sel.map(p=>cartaHTML(p,+CART.m,CART.cfg,lg)).join('<div style="page-break-after:always"></div>')
    :sel.map(p=>`<table class="flujo"><thead><tr><td><div class="sp1"></div></td></tr></thead><tbody><tr><td class="cont">${cartaHTML(p,+CART.m,CART.cfg,lg,true)}</td></tr></tbody><tfoot><tr><td><div class="sp2"></div></td></tr></tfoot></table>`).join('<div style="page-break-after:always"></div>');
  const css=word?`@page{size:letter;margin:14mm}body{margin:0}${CSS_CARTA}.carta{max-width:none;padding:0}`:`@page{size:letter;margin:0}html,body{margin:0}body{-webkit-print-color-adjust:exact;print-color-adjust:exact}${CSS_CARTA}.fondo{position:fixed;left:0;top:0;width:216mm;height:279mm;z-index:-1}.flujo{width:100%;border-collapse:collapse}.sp1{height:30mm}.sp2{height:22mm}.cont{padding:0 17mm 0 29mm;vertical-align:top}.carta{max-width:none;padding:0;font-size:13px;line-height:1.45}.carta p{margin-bottom:9px}.carta li{margin-bottom:2px}.carta .fir{margin-top:20px}.carta .rec{margin-top:12px;padding:7px 10px}.carta .mt td{padding:4px 9px}`;
  const doc=`<!DOCTYPE html><html><head><meta charset="utf-8"><title>Carta de metas</title><style>${css}</style></head><body>${word?'':`<img class="fondo" src="${mb}" alt="">`}${cuerpo}</body></html>`;
  if(b.dataset.ct==='word'){
    const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['﻿',doc],{type:'application/msword'}));a.download='Carta de metas '+(sel.length>1?'equipo':sel[0].nombre)+' '+M.metasHoja.meses[+CART.m]+'.doc';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5000);return;
  }
  const f=document.createElement('iframe');f.style.cssText='position:fixed;right:0;bottom:0;width:0;height:0;border:0';document.body.append(f);
  f.contentDocument.open();f.contentDocument.write(doc);f.contentDocument.close();
  setTimeout(()=>{f.contentWindow.focus();f.contentWindow.print();setTimeout(()=>f.remove(),60000)},400);
});
arrancar();
document.getElementById('pjOut').addEventListener('click',()=>document.getElementById('salir').click());


/* v74/v77: desglose detallado del comparativo anual */
const ANDIM={are:['Punto de venta',r=>PMODE==='pre'?r.ap:r.a,r=>PMODE==='pre'?r.ap:r.a],ase:['Asesor',r=>r.v,r=>r.v],cli:['Cliente',r=>r.ck,r=>nomLimpio(r.t)],pro:['Producto',r=>r.cod,r=>nomP(r.d)],sem:['Día de la semana',r=>r.wd,r=>DSEM[r.wd]],mes:['Mes',r=>r.mo,r=>MESX[r.mo]],ter:['Tercio del mes',r=>r.dd<=10?0:r.dd<=20?1:2,r=>['Días 1–10','Días 11–20','Días 21–fin'][r.dd<=10?0:r.dd<=20?1:2]]};
function anDesMap(D,S,A,B,dim){
  const [dn,kf,lf]=ANDIM[dim],mp=new Map(),z=()=>({n:0,q:0,docs:new Set(),cli:new Set(),mN:Array(12).fill(0)});
  for(const r of D.recs){if(r.y!==A&&r.y!==B)continue;
    if(S.modo==='ytd'&&(r.mo>D.cm||(r.mo===D.cm&&r.dd>D.cd)))continue;if(S.mes>=0&&r.mo!==S.mes)continue;
    const ra=S.pm==='pre'?r.ap:r.a;if((S.fa&&ra!==S.fa)||(S.fv&&r.v!==S.fv)||(S.fp&&r.cod!==S.fp)||(S.fc&&r.ck!==S.fc))continue;
    if(dim==='cli'&&!r.ck)continue;const k=kf(r);let o=mp.get(k);
    if(!o)mp.set(k,o={k,l:lf(r),A:z(),B:z()});
    const g=r.y===A?o.A:o.B;g.n+=r.n;g.q+=r.q;if(r.doc)g.docs.add(r.doc);if(r.ck)g.cli.add(r.ck);g.mN[r.mo]+=r.n}
  return {dn,L:[...mp.values()].map(o=>({...o,d:o.B.n-o.A.n}))};
}
const anMA=g=>g.mN.filter(v=>v>0).length;
function anCmpCab(A,B,dn){return [dn,'Venta '+A,'Venta '+B,'Cambio $','Cambio %','Part. '+A,'Part. '+B,'Facturas '+A,'Facturas '+B,'Ticket '+A,'Ticket '+B,'Clientes '+A,'Clientes '+B,'Unid. '+A,'Unid. '+B,'Meses con venta '+A,'Meses con venta '+B,'Estado']}
function anCmpFila(o,tA,tB){return [o.l,Math.round(o.A.n),Math.round(o.B.n),Math.round(o.d),o.A.n>0?+(o.B.n/o.A.n-1).toFixed(4):'',tA?+(o.A.n/tA).toFixed(4):'',tB?+(o.B.n/tB).toFixed(4):'',o.A.docs.size,o.B.docs.size,o.A.docs.size?Math.round(o.A.n/o.A.docs.size):'',o.B.docs.size?Math.round(o.B.n/o.B.docs.size):'',o.A.cli.size,o.B.cli.size,Math.round(o.A.q),Math.round(o.B.q),anMA(o.A),anMA(o.B),o.A.n>0&&o.B.n<=0?'Dejó de vender':o.A.n<=0&&o.B.n>0?'Nuevo':o.d>=0?'Creció':'Bajó']}
function anDes({D,S,A,B,col}){
  const dim=S.dim||'are',vista=S.dv||'cmp',ord=S.dord||'b',{dn,L}=anDesMap(D,S,A,B,dim);
  L.sort(ord==='d'?(x,y)=>y.d-x.d:ord==='dn'?(x,y)=>x.d-y.d:ord==='a'?(x,y)=>y.A.n-x.A.n:ord==='n'?(x,y)=>String(x.l).localeCompare(String(y.l)):(x,y)=>y.B.n-x.B.n);
  if(dim==='sem'||dim==='mes'||dim==='ter')L.sort((x,y)=>x.k-y.k);
  const sA=sum(L,o=>o.A.n),sB=sum(L,o=>o.B.n),tA=sA||1,tB=sB||1,mx=Math.max(...L.map(o=>Math.abs(o.d)),1),MAXF=300;
  const lab=o=>{const t=esc(o.l);return ['are','ase','pro','cli'].includes(dim)?`<a href="#" data-andr="${dim}|${esc(o.k)}" title="Filtrar todo el informe por este valor">${t}</a>${dim==='cli'?` <a href="#" data-cli="${esc(o.k)}" title="Abrir la ficha del cliente">👤</a>`:''}`:t};
  let cab,filas,xr;
  if(vista==='cmp'){
    cab=[...anCmpCab(A,B,dn).slice(0,5),'Aporte al cambio',...anCmpCab(A,B,dn).slice(5)];
    xr=[anCmpCab(A,B,dn),...L.map(o=>anCmpFila(o,sA,sB))].slice(0);
    filas=L.slice(0,MAXF).map(o=>anFila([lab(o),money(o.A.n),money(o.B.n),(o.d>=0?'+':'−')+short(Math.abs(o.d)),flecha(vr(o.B.n,o.A.n)),anMini(o.d,mx,o.d>=0?'#1baf7a':'#d03b3b'),pct(o.A.n/tA),pct(o.B.n/tB),nf(o.A.docs.size),nf(o.B.docs.size),o.A.docs.size?short(o.A.n/o.A.docs.size):'—',o.B.docs.size?short(o.B.n/o.B.docs.size):'—',nf(o.A.cli.size),nf(o.B.cli.size),nf(o.A.q),nf(o.B.q),anMA(o.A),anMA(o.B),o.A.n>0&&o.B.n<=0?'Dejó de vender':o.A.n<=0&&o.B.n>0?'Nuevo':o.d>=0?'Creció':'Bajó']));
    filas.push(anFila(['<b>Total</b>',money(sA),money(sB),(sB-sA>=0?'+':'−')+short(Math.abs(sB-sA)),flecha(vr(sB,sA)),'','','','','','','','','','','','','','']));
  }else{
    const sel=vista==='mA'?'A':vista==='mB'?'B':null;
    cab=[dn,...MES,'Total'];
    const val=(o,i)=>sel?o[sel].mN[i]:o.B.mN[i]-o.A.mN[i];
    xr=[cab,...L.map(o=>[o.l,...MES.map((m,i)=>Math.round(val(o,i))),Math.round(sum(MES,(m,i)=>val(o,i)))])];
    filas=L.slice(0,MAXF).map(o=>anFila([lab(o),...MES.map((m,i)=>{const v=val(o,i);return v?(sel?short(v):`<span class="${v>=0?'up':'down'}">${v>=0?'+':'−'}${short(Math.abs(v))}</span>`):'—'}),`<b>${sel?short(o[sel].n):(o.d>=0?'+':'−')+short(Math.abs(o.d))}</b>`]));
    const tot=MES.map((m,i)=>sum(L,o=>val(o,i)));filas.push(anFila(['<b>Total</b>',...tot.map(v=>sel?short(v):(v>=0?'+':'−')+short(Math.abs(v))),'']));
  }
  window.ANX={n:`comparativo-${A}-vs-${B}-${dn.toLowerCase().replace(/\s+/g,'-')}.xlsx`,r:xr};
  const so=(k,l,o)=>`<label>${l}<select data-an="${k}">${o.map(([v,t])=>`<option value="${v}" ${String(S[k]??o[0][0])===String(v)?'selected':''}>${t}</option>`).join('')}</select></label>`;
  const ctl=`<div class="card anctl np" style="display:flex;gap:12px;flex-wrap:wrap;align-items:end">${so('dim','Desglosar por',Object.entries(ANDIM).map(([k,v])=>[k,v[0]]))}${so('dv','Vista',[['cmp','Comparativo '+A+' contra '+B],['mA','Mes a mes '+A],['mB','Mes a mes '+B],['dif','Diferencia mes a mes ('+B+' − '+A+')']])}${so('dord','Ordenar por',[['b','Venta '+B],['a','Venta '+A],['d','Mayor crecimiento $'],['dn','Mayor caída $'],['n','Nombre']])}<button data-anxl="1">⬇ Esta tabla en Excel</button></div>`;
  const res=`<div class="kpis">${kpi('Venta '+A,short(sA),'')}${kpi('Venta '+B,short(sB),'')}${kpi('Cambio',(sB-sA>=0?'+':'−')+short(Math.abs(sB-sA)),vr(sB,sA)==null?'':pct(vr(sB,sA)),sB-sA>=0?'g':'r')}${kpi(dn+'s',nf(L.length),L.filter(o=>o.A.n<=0&&o.B.n>0).length+' nuevos · '+L.filter(o=>o.A.n>0&&o.B.n<=0).length+' sin venta en '+B)}</div>`;
  return `${ctl}${res}<div class="card"><h3>${dn}: ${A} contra ${B}</h3>${anTabla(cab,filas,L.length>MAXF?`<p class="nota">Se muestran los primeros ${MAXF} de ${nf(L.length)}; el Excel trae todos.</p>`:'<p class="nota">Toque un nombre para filtrar todo el informe por ese valor (aparece arriba en «Filtros activos»); luego cambie «Desglosar por» para ir más a fondo: por ejemplo un asesor → sus clientes → sus productos.</p>')}</div>`;
}
/* Excel completo del comparativo anual: todas las secciones con los filtros activos */
function excelComparativo(){
  const D=anData(),S=UI.an||{},ys=D.ys,B=S.B??ys[ys.length-1],A=S.A??ys[Math.max(ys.indexOf(B)-1,0)],AG=anAgg(D,{...S,A,B}),a=AG[A],b=AG[B];
  const fl=[S.fa&&'Punto: '+S.fa,S.fv&&'Asesor: '+S.fv,S.fp&&'Producto: '+S.fp,S.fc&&'Cliente: '+S.fc,UI.ar&&'Área (filtro general): '+UI.ar,UI.as&&'Línea (filtro general): '+UI.as].filter(Boolean).join(' | ')||'Sin filtros';
  const per=(S.mes>=0?MESX[S.mes]+' · ':'')+(S.modo==='ytd'?'hasta la misma fecha ('+String(D.cd).padStart(2,'0')+'/'+String(D.cm+1).padStart(2,'0')+')':'año completo');
  const ind=[['Indicador',A,B,'Cambio $','Cambio %'],...[['Venta neta',g=>g.n],['Unidades',g=>g.q],['Facturas',g=>g.docs.size],['Clientes activos',g=>g.cli.size],['Ticket por factura',g=>g.docs.size?g.n/g.docs.size:0],['Días con venta',g=>g.dias.size]].map(([l,f])=>[l,Math.round(f(a)),Math.round(f(b)),Math.round(f(b)-f(a)),f(a)>0?+(f(b)/f(a)-1).toFixed(4):''])];
  const mes=[['Mes','Venta '+A,'Venta '+B,'Cambio $','Cambio %','Unidades '+A,'Unidades '+B,'Facturas '+A,'Facturas '+B,'Clientes '+A,'Clientes '+B],...MESX.map((m,i)=>[m,Math.round(a.mN[i]),Math.round(b.mN[i]),Math.round(b.mN[i]-a.mN[i]),a.mN[i]>0?+(b.mN[i]/a.mN[i]-1).toFixed(4):'',Math.round(a.mQ[i]),Math.round(b.mQ[i]),a.mD[i].size,b.mD[i].size,a.mC[i].size,b.mC[i].size])];
  const hojas=[{hoja:'Resumen',rows:[['Comparativo anual',A+' contra '+B],['Período',per],['Filtros',fl],['Generado',fecha(Math.floor(M.corte))+' (corte de datos)'],[],...ind]},{hoja:'Meses',rows:mes}];
  for(const [k,v] of Object.entries(ANDIM)){const {dn,L}=anDesMap(D,{...S,A,B},A,B,k);L.sort((x,y)=>y.B.n-x.B.n);if(k==='sem'||k==='mes'||k==='ter')L.sort((x,y)=>x.k-y.k);const sA=sum(L,o=>o.A.n),sB=sum(L,o=>o.B.n);
    hojas.push({hoja:'Por '+dn.toLowerCase(),rows:[anCmpCab(A,B,dn),...L.map(o=>anCmpFila(o,sA,sB))]});
    if(['are','ase','cli','pro'].includes(k))hojas.push({hoja:'Mes a mes '+dn.toLowerCase().slice(0,14),rows:[[dn,...MES.map(m=>m+' '+A),...MES.map(m=>m+' '+B)],...L.map(o=>[o.l,...o.A.mN.map(Math.round),...o.B.mN.map(Math.round)])]})}
  xlsxMulti(`comparativo-anual-${A}-vs-${B}-completo.xlsx`,hojas);
}

/* v77: informe completo de la ficha del cliente en Excel (varias hojas) */
function xlsxMulti(name,hojas){
  const wb=XLSX.utils.book_new();
  hojas.forEach(({hoja,rows})=>{if(!rows||!rows.length)return;const ws=XLSX.utils.aoa_to_sheet(rows);
    ws['!cols']=rows[0].map((h,i)=>({wch:Math.min(42,Math.max(String(h??'').length+2,...rows.slice(1,300).map(r=>String(r[i]??'').length+1)))}));
    if(rows.length>1&&rows[0].length>1)ws['!autofilter']={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:rows.length-1,c:rows[0].length-1}})};
    XLSX.utils.book_append_sheet(wb,ws,String(hoja).replace(/[\\\/\?\*\[\]:]/g,'').slice(0,31))});
  XLSX.writeFile(wb,name);
}
function excelFicha(c){
  const V=ventanaFicha(c),x=ctc(c)||{},ser=serieCliente(c,V.g),MP=matrizProductos(c,V,0),nm=String(c.t).replace(/^\d+\s*/,'');
  const docs=new Set(V.rs.filter(r=>r.n>0).map(r=>(r.doc||'')+'#'+r.f)),tot=sum(V.rs,r=>r.n);
  const res=[['Dato','Valor'],['Cliente',nm],['Identificación',String(c.k)],['Estado',c.est],['Teléfono',telsTxt(x)],['Dirección',x.dir&&x.dir!=='0'?x.dir:''],['Ciudad',x.ciu||''],['Asesor que lo atendió',c.v],['Área actual',c.area||''],['Primera compra',fecha(c.primera)],['Última compra',fecha(c.ult)],['Días sin comprar',c.rec],['Compra cada (días)',c.ciclo?Math.round(c.ciclo):''],['Período del informe',V.txt],['Comprado en el período',Math.round(tot)],['Compras en el período',docs.size],['Ticket promedio',docs.size?Math.round(tot/docs.size):''],...Object.entries(c.pa).sort().map(([y,v])=>['Comprado en '+y,Math.round(v)])];
  const per=[[FG[V.g],'Comprado','Compras','Unidades','Ticket'],...ser.map(m=>[m.full||m.lab,m.n,m.c,Math.round(m.q),m.c?Math.round(m.n/m.c):''])];
  const prod=[['Producto',...MP.cols.map(i=>MP.labs[i]),'Unidades período','Valor período'],...MP.L.map(o=>[o.p,...MP.cols.map(i=>o.v[i]||''),Math.round(o.q),Math.round(o.n)])];
  const lin=[['Fecha','Documento','Vendedor','Producto','Cantidad','Valor neto'],...V.rs.slice().sort((a,b)=>b.f-a.f).map(r=>[fecha(Math.floor(r.f)),r.doc||'',r.v||'',r.d,r.q,Math.round(r.n)])];
  xlsxMulti('cliente-'+nm.toLowerCase().replace(/[^a-z0-9áéíóúñ]+/g,'-').slice(0,40)+'.xlsx',[{hoja:'Resumen',rows:res},{hoja:'Por período',rows:per},{hoja:'Productos por período',rows:prod},{hoja:'Líneas de compra',rows:lin}]);
}
