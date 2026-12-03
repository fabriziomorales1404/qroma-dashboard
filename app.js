/* QROMA SSOMA Dashboard — fuente pública Github Pages, actualizaciones controladas por propietario. */
'use strict';
console.info('QROMA Dashboard - revisión y publicación Excel activas - 2026-12-02');
const $=id=>document.getElementById(id);
const ico=(id,cls='')=>`<svg class="icon ${cls}" aria-hidden="true"><use href="#icon-${id}"/></svg>`;
const esc=x=>String(x??'').replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
const fmt=n=>Number(n||0).toLocaleString('es-PE');
const pct=(done,meta)=>meta>0?(100*done/meta).toFixed(1).replace('.',',')+' %':'—';
const compact=x=>String(x??'').trim();
const norm=x=>compact(x).replace(/\u00a0/g,' ').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/\s+/g,' ').trim();
const canonArea=x=>{const a=norm(x);const d={'GESTION AMBIENTAL':'PTAR','PETAR':'PTAR','MANTO':'MANTENIMIENTO','ID':'I&D','I & D':'I&D','FRACCIO':'FRACCIONAMIENTO','SOLVENTES':'SOLVENTE','ALMACEN':'ALMACENES CENTRALES','DISTRIBUCION':'DISTRIBUCIÓN','PLASTICOS':'PLÁSTICOS'};return d[a]||compact(x).toUpperCase().replace(/GESTI[ÓO]N AMBIENTAL/ig,'PTAR')};
const normPlant=x=>{const p=norm(x);return p.includes('AGUSTINO')?'AGUSTINO':(p.includes('NANA')?'ÑAÑA':'')};
const yes=x=>['SI','YES','TRUE','1'].includes(norm(x));
const number=x=>{if(typeof x==='number')return Number.isFinite(x)?x:null;const m=compact(x).replace(',','.').match(/^\s*(\d+(?:\.\d+)?)\s*(?:\b|$|\()/);return m?Number(m[1]):null};
const isoDate=x=>{if(typeof x==='number'&&Number.isFinite(x)){return new Date(Date.UTC(1899,11,30)+Math.floor(x)*86400000).toISOString().slice(0,10)};let s=compact(x);if(!s)return null;let m=s.match(/^(\d{4})-(\d\d)-(\d\d)/);if(m)return`${m[1]}-${m[2]}-${m[3]}`;m=s.match(/^(\d\d?)\/(\d\d?)\/(\d{4})/);if(m)return`${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;let d=new Date(s);return isNaN(d)?null:d.toISOString().slice(0,10)};
const monday=s=>{const dt=new Date(`${s}T12:00:00Z`);const day=dt.getUTCDay()||7;dt.setUTCDate(dt.getUTCDate()-day+1);return dt.toISOString().slice(0,10)};
const dateWeek=s=>{const d=new Date(`${s}T12:00:00Z`),end=new Date(d);end.setUTCDate(d.getUTCDate()+6);const f=x=>`${String(x.getUTCDate()).padStart(2,'0')}/${String(x.getUTCMonth()+1).padStart(2,'0')}`;return `${f(d)} al ${f(end)}/${end.getUTCFullYear()}`};
const prettyWeek=s=>{const d=new Date(`${s}T12:00:00Z`),e=new Date(d);e.setUTCDate(e.getUTCDate()+6);const months=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];return d.getUTCMonth()===e.getUTCMonth()?`${d.getUTCDate()} al ${e.getUTCDate()} de ${months[e.getUTCMonth()]} de ${e.getUTCFullYear()}`:`${d.getUTCDate()} de ${months[d.getUTCMonth()]} al ${e.getUTCDate()} de ${months[e.getUTCMonth()]} de ${e.getUTCFullYear()}`};
const localDemo=(()=>{
  const week='2026-11-23', ag=[],nn=[];
  const sample=[4,null,null,6];
  for(let i=0;i<17;i++){
    const isTar=i<4,dt=new Date('2026-11-23T12:00:00Z');dt.setUTCDate(dt.getUTCDate()+[0,1,4,5,0,2,4,5,6,1,3,2,4,5,0,3,6][i]);
    ag.push({fecha:dt.toISOString().slice(0,10),semana:week,planta:'AGUSTINO',supervisor:i%2===0?'Supervisor A':'Supervisor B',turno:i<15?'Turno 1':'Turno 2',area:['ACUOSO','ALMACENES CENTRALES','PTAR','SOLVENTE','MANTENIMIENTO'][i%5],tar:isTar,tarQty:sample[i],tarDetalle:isTar&&sample[i]==null?'Actividad por revisar':String(sample[i]??''),arenga:i%3!==0,id:i+1});
  }
  for(let i=0;i<5;i++){
    const dt=new Date('2026-11-23T12:00:00Z');dt.setUTCDate(dt.getUTCDate()+i);
    nn.push({fecha:dt.toISOString().slice(0,10),semana:week,planta:'ÑAÑA',supervisor:i%2===0?'Supervisor C':'Supervisor D',turno:'Turno 1',area:['CALIDAD','MANTENIMIENTO','QUÍMICOS/RESINAS'][i%3],tar:i<2,tarQty:i===0?12:i===1?7:null,tarDetalle:i===0?'12':i===1?'7':'',arenga:i%2===0,id:18+i});
  }
  const agAreas=[['ACUOSO',3],['FRACCIONAMIENTO',3],['SOLVENTE',5],['PLÁSTICOS',2],['MANTENIMIENTO',4],['CALIDAD',2],['I&D',2],['PTAR',1],['EXCELENCIA',1],['PROYECTOS',2],['PLANEAMIENTO',1],['TI',1],['ALMACENES CENTRALES',4],['DISTRIBUCIÓN',2]];
  const goals=[{semana:week,planta:'AGUSTINO',indicador:'TAR',categoria:'TOTAL',meta:50},{semana:week,planta:'ÑAÑA',indicador:'TAR',categoria:'TOTAL',meta:100},...agAreas.map(([a,m])=>({semana:week,planta:'AGUSTINO',indicador:'ÁREAS',categoria:a,meta:m})),{semana:week,planta:'AGUSTINO',indicador:'TURNOS',categoria:'Turno 1',meta:20},{semana:week,planta:'AGUSTINO',indicador:'TURNOS',categoria:'Turno 2',meta:8},{semana:week,planta:'ÑAÑA',indicador:'TURNOS',categoria:'Turno 1',meta:6}];
  return {records:[...ag,...nn],goals};
})();
let records=[],goals=[],loadedReports=false,loadedGoals=false,localDraftTouched=false,lastPublishedAt=null;
const state={page:'tar',week:'2026-11-23',plant:'AGUSTINO',supervisor:'',shift:''};
function goal(indicator,category='TOTAL'){
 const list=goals.filter(g=>g.semana===state.week&&g.planta===state.plant&&norm(g.indicador)===norm(indicator)&&norm(g.categoria)===norm(category));
 return list.length?list.reduce((s,g)=>s+g.meta,0):null;
}
function allGoals(indicator){return goals.filter(g=>g.semana===state.week&&g.planta===state.plant&&norm(g.indicador)===norm(indicator))}
function chosen(){return records.filter(r=>r.semana===state.week&&r.planta===state.plant&&(!state.supervisor||r.supervisor===state.supervisor)&&(!state.shift||r.turno===state.shift))}
function sums(rs){return rs.reduce((s,r)=>s+((r.tar&&r.tarQty!==null&&r.tarQty>=0)?r.tarQty:0),0)}
function tarCount(rs){return rs.filter(r=>r.tar).length}
function pending(rs){return rs.filter(r=>r.tar&&r.tarQty===null)}
const kpi=(ic,title,value,color='')=>`<div class="metric"><div class="metric-heading">${ico(ic)}<span>${title}</span></div><div class="metric-value ${color}">${esc(value)}</div></div>`;
const panel=(title,icon,body,cls='')=>`<section class="panel ${cls}"><div class="panel-header">${ico(icon)}<span>${title}</span></div><div class="panel-body">${body}</div></section>`;
function progress(actual,target,label='trabajos'){
 let percent=target>0?actual/target*100:0;
 let ratio=target>0?Math.min(100,percent):0;
 let val=target>0?`${fmt(actual)} de ${fmt(target)}`:'Meta pendiente';
 return `<div class="progress-layout"><div class="main-progress"><div class="progress-top">${val}</div><div class="track"><div class="track-fill" style="width:${ratio}%"></div>${target>0?`<span class="track-tick" style="left:${Math.min(99.3,ratio?100:100)}%"></span>`:''}${actual>0&&ratio>9?`<span class="track-label">${fmt(actual)} ${label}</span>`:''}<span class="track-start">0</span><span class="track-tick-label">${target>0?'Meta: '+fmt(target):'Sin meta'}</span></div></div><div class="progress-card">${ico('target')}<div><strong>${pct(actual,target)}</strong><small>de cumplimiento</small></div></div></div>`;
}
function barrows(rows,maxShow=15){if(!rows.length)return `<div class="empty-state">No existen registros para esta selección.</div>`;const scale=Math.max(1,...rows.flatMap(r=>[r.v, r.target??0]));return`<div class="table-list">${rows.slice(0,maxShow).map(({name,v,target})=>{const tx=target!=null?`<span class="rail-goal" style="left:${Math.min(98.5,Math.max(1.5,target/scale*100))}%"><span class="rail-goal-number">${fmt(target)}</span></span>`:'';return`<div class="rowbar"><label title="${esc(name)}">${esc(name)}</label><div class="rail"><div class="rail-fill" style="width:${Math.min(100,v/scale*100)}%"></div>${tx}</div><span class="numbers">${fmt(v)}${target!=null?' / '+fmt(target):''}</span></div>`}).join('')}</div>`;}
function siteData(){const rows=chosen(), tGoal=goal('TAR'), completed=sums(rows),missing=pending(rows);return {rows,tGoal,completed,missing,tarYes:tarCount(rows),tarNo:rows.length-tarCount(rows)};}
function individualRecords(rows){
 const sorted=[...rows].sort((a,b)=>String(b.fecha||'').localeCompare(String(a.fecha||''))||String(b.id||'').localeCompare(String(a.id||'')));
 const body=sorted.map(r=>`<tr><td>${esc(r.fecha)}</td><td>${esc(r.planta)}</td><td>${esc(r.supervisor)}</td><td>${esc(r.turno)}</td><td>${esc(r.area)}</td><td>${r.tar?'Sí':'No'}</td><td>${r.tarQty!==null?fmt(r.tarQty):'—'}</td><td>${esc(r.tarDetalle||'')}</td><td>${r.arenga?'Sí':'No'}</td></tr>`).join('');
 return `<details class="records-details"><summary>${ico('document')} Ver registros individuales de la semana (${sorted.length})</summary><div class="record-table-wrap"><table class="record-table"><thead><tr><th>Fecha</th><th>Sede</th><th>Supervisor</th><th>Turno</th><th>Área</th><th>TAR</th><th>Trabajos</th><th>Detalle TAR</th><th>Arenga</th></tr></thead><tbody>${body||'<tr><td colspan="9">Sin registros</td></tr>'}</tbody></table></div></details>`;
}
function tarPage(){const {rows,tGoal,completed,missing,tarYes,tarNo}=siteData();const bySup={};for(const r of rows){if(r.tar){bySup[r.supervisor]=(bySup[r.supervisor]||0)+(r.tarQty??0)}};
 const named=Object.entries(bySup).sort((a,b)=>b[1]-a[1]).map(([name,v])=>({name,v}));const maxD=Math.max(1,...named.map(x=>x.v));
 const total=rows.length,pNo=total?tarNo/total*100:0;
 const pYes=total?tarYes/total*100:0;const donut=`<div class="donut-layout"><div class="donut" style="--no-pct:${pNo}%" role="img" aria-label="Respuestas No ${pNo.toFixed(1)} por ciento, Sí ${pYes.toFixed(1)} por ciento"><div class="donut-hole"><strong>${pYes.toFixed(1).replace('.',',')}%</strong><span>Respuestas Sí</span></div></div><div class="legend"><div class="legend-line"><span class="legend-dot"></span>No: ${pNo.toFixed(1).replace('.',',')}% <small>(${tarNo})</small></div><div class="legend-line"><span class="legend-dot blue"></span>Sí: ${pYes.toFixed(1).replace('.',',')}% <small>(${tarYes})</small></div></div></div>`;
 const daily=Array.from({length:7},()=>0);for(const r of rows){if(r.tar&&r.tarQty!==null){const day=new Date(`${r.fecha}T12:00:00Z`).getUTCDay();daily[(day+6)%7]+=r.tarQty}}const mx=Math.max(1,...daily);
 const bars=`<div class="daily-chart">${daily.map(v=>`<div class="daily-col"><b>${v||''}</b><div class="daily-fill" style="height:${v/mx*135}px"></div></div>`).join('')}</div><div class="day-labels">${['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'].map(x=>`<span>${x}</span>`).join('')}</div><div class="axis-note">Trabajos supervisados por día</div>`;
 let sup=`<div class="hbars">${named.length?named.map(({name,v})=>`<div class="hbar-row"><label title="${esc(name)}">${esc(name)}</label><div class="hbar-bg"><div class="hbar-val" style="width:${v/maxD*100}%"></div></div><b>${fmt(v)}</b></div>`).join(''):'<div class="empty-state">Sin trabajos TAR registrados</div>'}</div><div class="axis-note">Suma de trabajos, no formularios</div>`;
 const pendLabel=missing.length?`${missing.length} registros TAR sin cantidad numérica. ${missing.map(x=>x.tarDetalle&&x.tarDetalle.length<90?`<div>• ${esc(x.tarDetalle)}</div>`:'').join('')}`:'No hay registros TAR pendientes de cuantificar.';
 const summary=`<div class="status-item"><span class="circle-icon">${ico('check')}</span><span>Trabajos TAR cuantificados: <strong>${fmt(completed)}</strong></span></div><div class="status-item"><span class="circle-icon">${ico('check')}</span><span>Meta semanal: <strong>${tGoal!=null?fmt(tGoal):'Sin meta'}</strong></span></div><div class="status-item"><span class="circle-icon">${ico('check')}</span><span>Cumplimiento: <strong>${pct(completed,tGoal)}</strong></span></div><div class="status-item"><span class="circle-icon warn">!</span><span>Registros por revisar: <strong>${missing.length}</strong></span></div>`;
 const sidebar=`${panel('Resumen de la Semana','layers',summary)}${panel('Observaciones','document',`<div class="notes-list">${pendLabel}</div>${missing.length?'<div class="note-amber">El porcentaje representa lo cuantificado; es provisional hasta completar esas respuestas.</div>':''}`)}`;
 const bottom=`<div class="charts3">${panel('Trabajos TAR por Supervisor','users',sup,'chartbox')}${panel('DEDICACIÓN POR TRABAJOS DE ALTO RIESGO','clock',donut,'chartbox')}${panel('Trabajos TAR por día','calendar',bars,'chartbox')}</div>`;
 return `<div class="dashboard tar-dashboard"><div class="left-pane"><div class="metrics">${kpi('hardhat','Trabajos TAR supervisados',fmt(completed))}${kpi('target','Meta semanal TAR',tGoal==null?'—':fmt(tGoal))}${kpi('chart','Cumplimiento TAR',pct(completed,tGoal),'green')}${kpi('document','Registros TAR por revisar',fmt(missing.length),'amber')}</div>${bottom}${missing.length?'<div class="note-amber tar-review-note">* Resultado provisional: hay registros TAR sin cantidad numérica.</div>':''}</div><div class="right-pane">${sidebar}</div></div>${individualRecords(rows)}`;
}
function generalPage(){const {rows,tGoal,completed,missing}=siteData(), turnoGoals=allGoals('TURNOS'),areaGoals=allGoals('ÁREAS');const ar=rows.filter(r=>r.arenga).length;const sumsHead=`<div class="metrics">${kpi('clipboard','Registros de supervisión',fmt(rows.length))}${kpi('hardhat','Trabajos TAR cuantificados',fmt(completed))}${kpi('target','Meta TAR semanal',tGoal??'—')}${kpi('chart','Cumplimiento TAR',pct(completed,tGoal),'green')}</div>`;
 const stats=`${panel('CUMPLIMIENTO TAR','target',progress(completed,tGoal))}<div class="visual-spacer"></div>${panel('Indicadores complementarios','layers',`<div class="table-list"><div class="rowbar"><label>Arengas</label><div class="rail"><div class="rail-fill" style="width:${Math.min(100,ar/6*100)}%"></div><span class="rail-goal" style="left:99%"></span></div><b class="numbers">${ar} / 6</b></div><div class="rowbar"><label>Registros TAR</label><div class="rail"><div class="rail-fill" style="width:${rows.length?tarCount(rows)/rows.length*100:0}%"></div></div><b class="numbers">${tarCount(rows)}</b></div></div>`)}`;
 const summary=`<p><strong>${fmt(rows.length)}</strong> supervisiones registradas en ${esc(state.plant)}.</p><p><strong>${turnoGoals.length}</strong> metas por turno y <strong>${areaGoals.length}</strong> metas por área.</p><p><strong>${missing.length}</strong> respuestas TAR por revisar.</p><p class="small-caption">Selecciona los botones laterales para el desglose por indicador.</p>`;
 return `<div class="wide-layout"><div class="left-pane">${sumsHead}<div class="visual-spacer"></div>${stats}</div><div>${panel('Resumen de la Semana','clipboard',summary)}</div></div>${individualRecords(rows)}`;
}
function turnosPage(){const rows=chosen(),metas=allGoals('TURNOS');const names=[...new Set([...rows.map(x=>x.turno),...metas.map(x=>x.categoria)].filter(Boolean))].sort();const stats=names.map(name=>({name,v:rows.filter(r=>norm(r.turno)===norm(name)).length,target:goal('TURNOS',name)}));const allMeta=metas.length?metas.reduce((s,r)=>s+r.meta,0):null;return`<div class="left-pane"><div class="metrics">${kpi('users','Supervisiones realizadas',fmt(rows.length))}${kpi('target','Meta por turnos',allMeta??'—')}${kpi('chart','Cumplimiento por turnos',pct(rows.length,allMeta),'green')}${kpi('layers','Turnos reportados',fmt(names.length))}</div>${panel('SUPERVISIONES POR TURNO','users',`${barrows(stats)}<div class="progress-note">Barra verde = supervisiones registradas · rayita negra = meta semanal por turno.</div>`)}</div>${individualRecords(rows)}`;}
function areasPage(){const rows=chosen(),metas=allGoals('ÁREAS');const names=[...new Set([...metas.map(r=>canonArea(r.categoria)),...rows.map(r=>canonArea(r.area))].filter(Boolean))].sort((a,b)=>a.localeCompare(b,'es'));const stats=names.map(name=>({name,v:rows.filter(r=>norm(canonArea(r.area))===norm(name)).length,target:goal('ÁREAS',name)}));const totalMeta=metas.length?metas.reduce((s,r)=>s+r.meta,0):null;const covered=stats.filter(x=>x.target!=null).length;return`<div class="left-pane"><div class="metrics">${kpi('layers','Supervisiones por área',fmt(rows.length))}${kpi('target','Meta de áreas',totalMeta??'—')}${kpi('chart','Cumplimiento áreas',pct(rows.length,totalMeta),'green')}${kpi('clipboard','Áreas con meta',covered)}</div>${panel('SUPERVISIONES POR ÁREA','layers',`${barrows(stats,60)}<div class="progress-note">El gráfico incluye las áreas con meta aunque tengan cero registros.</div>`)}</div>${individualRecords(rows)}`;}
function arengasPage(){const rows=chosen(),yesRows=rows.filter(r=>r.arenga),days=[0,0,0,0,0,0,0];for(const r of yesRows){const day=new Date(`${r.fecha}T12:00:00Z`).getUTCDay();days[(day+6)%7]++}const sup={};for(const r of yesRows)sup[r.supervisor]=(sup[r.supervisor]||0)+1;const stats=Object.entries(sup).map(([name,v])=>({name,v})).sort((a,b)=>b.v-a.v);const chart=`<div class="daily-chart">${days.map(v=>`<div class="daily-col"><b>${v||''}</b><div class="daily-fill" style="height:${v/Math.max(1,...days)*130}px"></div></div>`).join('')}</div><div class="day-labels">${['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'].map(v=>`<span>${v}</span>`).join('')}</div>`;return`<div class="left-pane"><div class="metrics">${kpi('bullhorn','Arengas registradas',fmt(yesRows.length))}${kpi('target','Meta fija por sede',6)}${kpi('chart','Cumplimiento arengas',pct(yesRows.length,6),'green')}${kpi('clipboard','Supervisores que asistieron',stats.length)}</div>${panel('AVANCE SEMANAL DE ARENGAS','bullhorn',progress(yesRows.length,6,'arengas'))}<div class="charts3">${panel('Asistencias por supervisor','users',barrows(stats,60),'chartbox')}${panel('Asistencias por día','calendar',chart,'chartbox')}</div><div class="note-amber">Meta fija = 6 arengas por sede por semana. Si filtras un supervisor, el número registrado cambia, pero la meta sigue siendo de toda la sede.</div></div>${individualRecords(rows)}`;}
function selectorOptions(id,values,caption,keep){const el=$(id);el.innerHTML=`<option value="">${esc(caption)}</option>`+values.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');el.value=values.includes(keep)?keep:'';}
function syncFilters(resetWeek=false){const weeks=[...new Set([...records.map(r=>r.semana),...goals.map(g=>g.semana)].filter(Boolean))].sort().reverse();const wk=$('weekFilter');const prev=resetWeek?null:state.week;wk.innerHTML=weeks.map(w=>`<option value="${esc(w)}">${esc(dateWeek(w))}</option>`).join('');state.week=weeks.includes(prev)?prev:(weeks[0]||'2026-11-23');wk.value=state.week;
 const rs=records.filter(r=>r.semana===state.week&&r.planta===state.plant),su=[...new Set(rs.map(r=>r.supervisor).filter(Boolean))].sort(),turn=[...new Set(rs.map(r=>r.turno).filter(Boolean))].sort();selectorOptions('supervisorFilter',su,'Todas',state.supervisor);selectorOptions('shiftFilter',turn,'Todos',state.shift);state.supervisor=$('supervisorFilter').value;state.shift=$('shiftFilter').value;$('plantFilter').value=state.plant;
}
function render(){const titles={general:'PANEL GENERAL',turnos:'SUPERVISIONES POR TURNO',areas:'SUPERVISIONES POR ÁREAS',tar:'TRABAJOS DE ALTO RIESGO (TAR)',arengas:'ARENGAS'};$('pageTitle').textContent=titles[state.page];$('periodLabel').textContent=prettyWeek(state.week);$('statusLine').innerHTML=`<span class="status-dot ${loadedReports?'live':''}"></span>${loadedReports?'Supervisiones cargadas':'Sin datos publicados'} · ${loadedGoals?'Metas cargadas':'Sin metas publicadas'} · ${esc(state.plant)} · ${esc(dateWeek(state.week))}`;
 document.querySelectorAll('.nav-button').forEach(b=>{const active=b.dataset.page===state.page;b.classList.toggle('active',active);if(active)b.setAttribute('aria-current','page');else b.removeAttribute('aria-current')});
 const pages={general:generalPage,turnos:turnosPage,areas:areasPage,tar:tarPage,arengas:arengasPage};$('pageBody').innerHTML=pages[state.page]();}
for(const b of document.querySelectorAll('.nav-button'))b.addEventListener('click',()=>{state.page=b.dataset.page;render()});
$('weekFilter').addEventListener('change',e=>{state.week=e.target.value;state.supervisor='';state.shift='';syncFilters();render()});
$('plantFilter').addEventListener('change',e=>{state.plant=e.target.value;state.supervisor='';state.shift='';syncFilters();render()});
$('supervisorFilter').addEventListener('change',e=>{state.supervisor=e.target.value;render()});
$('shiftFilter').addEventListener('change',e=>{state.shift=e.target.value;render()});
$('openImport').addEventListener('click',()=>{$('importDialog').showModal()});
$('reportsFile').addEventListener('change',e=>{$('reportsName').textContent=e.target.files[0]?.name||'Ninguno'});
$('goalsFile').addEventListener('change',e=>{$('goalsName').textContent=e.target.files[0]?.name||'Ninguno'});
$('reloadPublished').addEventListener('click',async()=>{await loadPublished(true);$('importMessage').textContent='Se restauraron los datos publicados.';});

/* ZIP / XLSX reader: no hay dependencias externas. Requiere Chromium o Edge recientes. */
function u16(d,i){return d.getUint16(i,true)}function u32(d,i){return d.getUint32(i,true)}
async function unzip(buffer){const view=new DataView(buffer),bytes=new Uint8Array(buffer);let eocd=-1;for(let i=bytes.length-22;i>=Math.max(0,bytes.length-65558);i--)if(u32(view,i)===0x06054b50){eocd=i;break}if(eocd<0)throw Error('El archivo no es un ZIP/XLSX válido.');const count=u16(view,eocd+10),offset=u32(view,eocd+16),entries=new Map();let pos=offset;for(let i=0;i<count;i++){if(u32(view,pos)!==0x02014b50)throw Error('ZIP dañado.');const method=u16(view,pos+10),size=u32(view,pos+20),nameLen=u16(view,pos+28),extra=u16(view,pos+30),comment=u16(view,pos+32),localOff=u32(view,pos+42),name=new TextDecoder().decode(bytes.slice(pos+46,pos+46+nameLen));entries.set(name,{method,size,localOff});pos+=46+nameLen+extra+comment}
 async function extract(path){const entry=entries.get(path);if(!entry)throw Error('No se encontró '+path+' dentro del Excel.');const lo=entry.localOff,offset=lo+30+u16(view,lo+26)+u16(view,lo+28);const part=bytes.slice(offset,offset+entry.size);if(entry.method===0)return part;if(entry.method!==8)throw Error('Compresión ZIP no compatible.');try{return new Uint8Array(await new Response(new Blob([part]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer())}catch{throw Error('Tu navegador no permite leer este Excel. Abre el archivo en Chrome o Edge actualizado.')}}
 return {extract,has:path=>entries.has(path)};}
const dom=t=>new DOMParser().parseFromString(t,'application/xml');const txt=new TextDecoder();
const ns=(el,name)=>[...el.getElementsByTagName('*')].filter(n=>n.localName===name);
async function xlsxRows(file,preferred){const zip=await unzip(await file.arrayBuffer());const workbook=dom(txt.decode(await zip.extract('xl/workbook.xml')));const rels=dom(txt.decode(await zip.extract('xl/_rels/workbook.xml.rels')));const sheets=ns(workbook,'sheet');let sh=sheets.find(x=>norm(x.getAttribute('name'))===norm(preferred))||sheets[0];if(!sh)throw Error('El Excel no tiene hojas.');const rid=sh.getAttribute('r:id')||sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');const rel=ns(rels,'Relationship').find(x=>x.getAttribute('Id')===rid);let path=rel?.getAttribute('Target')||'worksheets/sheet1.xml';if(path.startsWith('/'))path=path.slice(1);else if(!path.startsWith('xl/'))path='xl/'+path;
 let shared=[];if(zip.has('xl/sharedStrings.xml')){const xml=dom(txt.decode(await zip.extract('xl/sharedStrings.xml')));shared=ns(xml,'si').map(si=>ns(si,'t').map(n=>n.textContent).join(''))}
 const xml=dom(txt.decode(await zip.extract(path)));const docRows=ns(xml,'sheetData')[0];if(!docRows)throw Error('Hoja sin celdas.');const res=[];for(const row of [...docRows.children].filter(x=>x.localName==='row')){let vals=[];for(const cell of [...row.children].filter(x=>x.localName==='c')){const ref=cell.getAttribute('r'),label=(ref.match(/[A-Z]+/)||[])[0];if(!label)continue;let ix=0;for(const c of label)ix=ix*26+c.charCodeAt(0)-64;ix--;let typ=cell.getAttribute('t');let val=ns(cell,'v')[0]?.textContent??'';if(typ==='s')val=shared[Number(val)]??'';else if(typ==='inlineStr')val=ns(cell,'t').map(n=>n.textContent).join('');else if(typ==='b')val=val==='1';else if(val!==''&&typ!=='str'&&typ!=='e')val=Number(val);vals[ix]=val}res.push(vals)}return res;}
function csvRows(content){const str=content.replace(/^\ufeff/,'');const first=str.split(/\r?\n/,1)[0],sep=(first.match(/;/g)||[]).length>(first.match(/,/g)||[]).length?';':',';const rows=[];let row=[],field='',quoted=false;for(let i=0;i<str.length;i++){const c=str[i];if(c==='"'){if(quoted&&str[i+1]==='"'){field+='"';i++}else quoted=!quoted}else if(c===sep&&!quoted){row.push(field);field=''}else if((c==='\n'||c==='\r')&&!quoted){if(c==='\r'&&str[i+1]==='\n')i++;row.push(field);if(row.some(x=>String(x).trim()))rows.push(row);row=[];field=''}else field+=c}row.push(field);if(row.some(x=>String(x).trim()))rows.push(row);return rows;}
async function readRows(file,preferred){return /\.csv$/i.test(file.name)?csvRows(await file.text()):xlsxRows(file,preferred)}
function objectRows(inputRows,matcher){const i=inputRows.findIndex(r=>r.some(v=>matcher(norm(v))));if(i<0)throw Error('No encontré los encabezados correctos. Revisa la hoja Excel.');const headers=inputRows[i].map(v=>norm(v));return inputRows.slice(i+1).filter(row=>row.some(v=>v!==undefined&&v!=='')).map(row=>{const obj={};headers.forEach((h,j)=>{if(h)obj[h]=row[j]});return obj});}
function pick(row,...starts){for(const start of starts){const key=Object.keys(row).find(k=>k===norm(start))||Object.keys(row).find(k=>k.startsWith(norm(start)));if(key)return row[key]}return null}
function reportRows(raw){const objects=objectRows(raw,h=>h==='HORA DE INICIO'||h==='FECHAHORA');const result=[];for(const r of objects){const day=isoDate(pick(r,'HORA DE INICIO','FECHAHORA','FECHA'));if(!day)continue;const areaAg=pick(r,'SELECCIONA EL AREA OBSERVADA - AGUSTINO','AREAAGUSTINO'),areaN=pick(r,'SELECCIONA EL AREA OBSERVADA - NANA','AREANANA');const plant=normPlant(pick(r,'SELECCIONA LA PLANTA','PLANTA'))||(compact(areaAg)?'AGUSTINO':compact(areaN)?'ÑAÑA':'');if(!plant)continue;const sup=compact(pick(r,'NOMBRES Y APELLIDOS','SUPERVISOR')).replace(/\s*-\s*\d+\s*$/,'').trim()||'Sin supervisor';const shift=compact(pick(r,'SELECCIONA EL TURNO SUPERVISION','TURNO'))||'Sin turno';const tar=yes(pick(r,'¿SE HA SUPERVISADO TRABAJO DE ALTO RIESGO','TRABAJOALTORIESGO'));const detail=pick(r,'¿CUANTO TRABAJOS DE ALTO RIESGO SUPERVISASTE?','TAR_DETALLE');const qty=tar?number(detail):null;result.push({id:pick(r,'ID'),fecha:day,semana:monday(day),planta:plant,supervisor:sup,turno:shift,area:canonArea(plant==='AGUSTINO'?areaAg:areaN),tar,tarQty:qty,tarDetalle:compact(detail),arenga:yes(pick(r,'¿SE ASISTIO A LA ARENGA DE TURNO?','ARENGA'))})}if(!result.length)throw Error('No encontré registros con fecha y sede válidas.');return result;}
function goalRows(raw){const objects=objectRows(raw,h=>h==='SEMANAINICIO');const out=[];for(const r of objects){const sem=isoDate(pick(r,'SEMANAINICIO'));const plant=normPlant(pick(r,'PLANTA'));const indicator=compact(pick(r,'INDICADOR'));const category=compact(pick(r,'CATEGORIA','CATEGORÍA'));const rawMeta=pick(r,'META');const meta=Number(rawMeta);if(sem&&plant&&indicator&&category&&rawMeta!==''&&rawMeta!==null&&rawMeta!==undefined&&Number.isFinite(meta)&&meta>=0){out.push({semana:monday(sem),planta:plant,indicador:indicator,categoria:indicator.toUpperCase()==='ÁREAS'?canonArea(category):category,meta})}}if(!out.length)throw Error('No se encontraron metas válidas en el Excel.');return out;}
$('importNow').addEventListener('click',async()=>{const rf=$('reportsFile').files[0],gf=$('goalsFile').files[0];if(!rf&&!gf){$('importMessage').classList.add('error');$('importMessage').textContent='Elige al menos un Excel para continuar.';return}const btn=$('importNow');btn.disabled=true;btn.textContent='Leyendo Excel…';$('importMessage').textContent='';try{
 const nextRecords=rf?reportRows(await readRows(rf,'REPORTES')):records;
 const nextGoals=gf?goalRows(await readRows(gf,'METAS')):goals;
 records=nextRecords;goals=nextGoals;if(rf)loadedReports=true;if(gf)loadedGoals=true;localDraftTouched=true;$('publishNow').disabled=!(loadedReports&&loadedGoals&&records.length&&goals.length);$('downloadJson').disabled=!(loadedReports&&loadedGoals&&records.length&&goals.length);state.supervisor='';state.shift='';syncFilters(true);render();$('importMessage').classList.remove('error');$('importMessage').textContent=`Vista previa lista: ${records.length} registros y ${goals.length} metas. AÚN NO está publicado para los demás. Pulsa PUBLICAR PARA TODOS.`;
 }catch(err){$('importMessage').classList.add('error');$('importMessage').textContent='Error: '+err.message;console.error(err)}finally{btn.disabled=false;btn.textContent='1. Revisar datos de Excel'}});

/* Publicación sincronizada mediante GitHub Contents API.
 * La clave jamás se guarda en el repositorio ni en localStorage.
 * GitHub Pages publica data/dashboard.json como archivo público. */
const GH_OWNER='fabriziomorales1404';
const GH_REPO='qroma-dashboard';
const GH_PATH='dashboard.json';
const GH_ENDPOINT=`https://api.github.com/repos/${GH_OWNER}/${GH_REPO}/contents/${GH_PATH}`;
const PUBLIC_URL='dashboard.json';
function exportPayload(){
 return {schemaVersion:1,publishedAt:new Date().toISOString(),source:'Excel QROMA importado manualmente',records,goals};
}
function verifyPayload(payload){
 if(!payload||payload.schemaVersion!==1||!Array.isArray(payload.records)||!Array.isArray(payload.goals))throw Error('El archivo publicado tiene un formato desconocido.');
 if(payload.records.length>80000||payload.goals.length>25000)throw Error('Demasiados registros para esta versión.');
 return payload;
}
function setPublished(payload){
 const data=verifyPayload(payload);
 records=data.records;goals=data.goals;loadedReports=records.length>0;loadedGoals=goals.length>0;localDraftTouched=false;
 lastPublishedAt=data.publishedAt||null;
 state.supervisor='';state.shift='';syncFilters(true);render();
 $('updateStamp').textContent=lastPublishedAt?'Publicación: '+new Date(lastPublishedAt).toLocaleString('es-PE',{dateStyle:'short',timeStyle:'short'}):'Datos publicados';
 $('publishNow').disabled=true;$('downloadJson').disabled=true;
}
async function loadPublished(force=false){
 if(localDraftTouched&&!force)return;
 const el=$('updateStamp');const previous=el.textContent;
 el.textContent='Consultando GitHub…';
 try{
   const res=await fetch(`${PUBLIC_URL}?v=${Date.now()}`,{cache:'no-store'});
   if(!res.ok){if(res.status===404){if(!loadedReports){el.textContent='Todavía no hay datos publicados';}else el.textContent=previous;return;}throw Error('HTTP '+res.status)}
   setPublished(await res.json());
 }catch(err){el.textContent=previous||'No se pudo consultar la actualización';console.warn('No fue posible leer los datos públicos:',err.message)}
}
function utf8ToB64(s){
 const bytes=new TextEncoder().encode(s);let bin='';const portion=0x6000;
 for(let i=0;i<bytes.length;i+=portion)bin+=String.fromCharCode(...bytes.subarray(i,i+portion));
 return btoa(bin);
}
function downloadPayload(){
 const blob=new Blob([JSON.stringify(exportPayload(),null,2)],{type:'application/json;charset=utf-8'});
 const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='dashboard.json';document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1500);
}
$('downloadJson').addEventListener('click',()=>{
 if(!loadedReports||!loadedGoals)return;downloadPayload();
 $('importMessage').textContent='JSON descargado. Alternativa: súbelo a la carpeta data del repositorio y confirma el cambio.';
});
$('refreshData').addEventListener('click',async()=>{if(localDraftTouched&&!confirm('Tienes cambios sin publicar. ¿Volver a los datos públicos?'))return;await loadPublished(true)});
$('publishNow').addEventListener('click',async()=>{
 const tokenInput=$('githubToken'),token=tokenInput.value.trim();
 const msg=$('importMessage'),btn=$('publishNow');
 if(!loadedReports||!loadedGoals||!localDraftTouched){msg.classList.add('error');msg.textContent='Primero carga y revisa los datos de Excel.';return;}
 if(!token){msg.classList.add('error');msg.textContent='Falta el token de GitHub. Debe tener permiso Contents: Read and write solo para qroma-dashboard.';return;}
 if(!confirm(`Publicar ${records.length} registros individuales y ${goals.length} metas en el repositorio PÚBLICO de GitHub para que TODOS vean la actualización?`))return;
 btn.disabled=true;btn.textContent='Publicando en GitHub…';msg.classList.remove('error');msg.textContent='Conectando con GitHub…';
 const headers={'Accept':'application/vnd.github+json','Authorization':`Bearer ${token}`,'X-GitHub-Api-Version':'2022-11-28'};
 try{
   const lookup=await fetch(GH_ENDPOINT+'?ref=main',{headers,cache:'no-store'});
   let sha;
   if(lookup.ok){sha=(await lookup.json()).sha;}
   else if(lookup.status!==404){throw Error(`GitHub rechazó la consulta (${lookup.status}). Comprueba tu token y el repositorio.`)}
   const payload=exportPayload();
   const body={message:'Actualizar datos SSOMA desde Excel',branch:'main',content:utf8ToB64(JSON.stringify(payload))};
   if(sha)body.sha=sha;
   msg.textContent='Guardando los registros en el repositorio…';
   const result=await fetch(GH_ENDPOINT,{method:'PUT',headers:{...headers,'Content-Type':'application/json'},body:JSON.stringify(body)});
   if(!result.ok){if(result.status===401||result.status===403)throw Error('Token sin permiso de escritura o vencido (HTTP '+result.status+').');if(result.status===409)throw Error('Conflicto al guardar. Vuelve a intentarlo.');throw Error('GitHub rechazó la publicación (HTTP '+result.status+').')}
   tokenInput.value='';
   lastPublishedAt=payload.publishedAt;localDraftTouched=false;
   $('updateStamp').textContent='Última publicación enviada: '+new Date(payload.publishedAt).toLocaleString('es-PE');
   msg.textContent=`¡Guardado en GitHub! ${records.length} registros y ${goals.length} metas. La publicación en GitHub Pages puede demorar unos minutos; todos verán la actualización al abrir o actualizar el enlace.`;
   $('downloadJson').disabled=true;
 }catch(error){msg.classList.add('error');msg.textContent='No se publicó: '+error.message;console.error('Error de publicación sin exponer credenciales:',error.message);}
 finally{btn.textContent='PUBLICAR PARA TODOS';btn.disabled=!localDraftTouched;tokenInput.value='';}
});
// Consulta inicial sin impedir que la página se abra si no existe archivo de datos.
syncFilters(true);render();loadPublished();
