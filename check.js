
// ===== ENGINE =====
let D=[],cols=[],S={};
let cc,sc,oc,pc,dc;
let curD='__all__',curC='__all__',curO='__all__';
let C={},tabLoaded={},loading=false;

const sleep=ms=>new Promise(r=>setTimeout(r,ms));

document.getElementById('f').onchange=async function(e){
  const f=e.target.files[0];if(!f)return;
  document.getElementById('uploadZone').innerHTML='<div class="loading"><span class="status-dot yellow"></span>Reading file...</div>';
  await sleep(20);
  const r=new FileReader();
  r.onload=async function(ev){
    try{
      const wb=XLSX.read(f.name.endsWith('.csv')?ev.target.result:new Uint8Array(ev.target.result),{type:f.name.endsWith('.csv')?'string':'array'});
      D=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''});cols=Object.keys(D[0]||{});
      if(!cols.length)return;
      document.getElementById('uploadZone').innerHTML='<div class="loading"><span class="status-dot yellow"></span>Analyzing schema...</div>';
      await sleep(10);
      autoMap();
      document.getElementById('app').style.display='block';
      document.getElementById('uploadZone').style.display='none';
      renderMap();
      await sleep(10);
      applyMap();
    }catch(e){alert('Error: '+e.message);document.getElementById('uploadZone').innerHTML='<div class="loading" style="color:#f87171">Error loading file. Try again.</div>';}
  };
  if(f.name.endsWith('.csv'))r.readAsText(f);else r.readAsArrayBuffer(f);
};

function detect(c){
  const v=D.map(r=>r[c]).filter(x=>x!==''&&x!=null);if(v.length<2)return;
  const s=c.toLowerCase(),u=new Set(v.map(String));
  if(['crime','type','subject','petition','nature','offence','offense'].some(k=>s.includes(k)))return'cr';
  if(['status','stage','disposal','outcome','result'].some(k=>s.includes(k)))return'st';
  if(['officer','name','io','investigating','handling','assigned','inspector','aho','sio'].some(k=>s.includes(k)))return'of';
  if(['post','rank','designation','role','position'].some(k=>s.includes(k)))return'po';
  if(['district','range','zone','division','region','jn'].some(k=>s.includes(k)))return'di';
  if(u.size<30&&u.size>1)return'ca';
}

function autoMap(){
  const m={},taken={};
  cols.forEach(c=>{const r=detect(c);if(r&&!m[r]){m[r]=c;taken[c]=1;}});
  const rest=cols.filter(c=>!taken[c]);let i=0;
  cc=m.cr||rest[i++]||cols[0];sc=m.st||rest[i++]||cols[0];
  oc=m.of||rest[i++]||cols[0];pc=m.po||rest[i++]||cols[0];
  dc=m.di||rest[i++]||cols[0];
}

function renderMap(){
  const o=cols.map(c=>`<option value="${c}">${c}</option>`).join('');
  const f=(id,label,val)=>`<div class="field"><label>${label}</label><select id="${id}">${o}</select></div>`;
  document.getElementById('mapRow').innerHTML=f('sCr','Crime Type',cc)+f('sSt','Status',sc)+f('sOf','Officer',oc)+f('sPo','Post/Rank',pc)+f('sDi','District',dc);
  document.getElementById('sCr').value=cc;document.getElementById('sSt').value=sc;
  document.getElementById('sOf').value=oc;document.getElementById('sPo').value=pc;
  document.getElementById('sDi').value=dc;
  document.getElementById('mapBtn').onclick=async()=>{if(loading)return;document.getElementById('mapBtn').disabled=true;document.getElementById('mapBtn').textContent='Processing...';await applyMap();document.getElementById('mapBtn').disabled=false;document.getElementById('mapBtn').textContent='Apply Mapping';};
}

async function applyMap(){
  cc=document.getElementById('sCr').value;sc=document.getElementById('sSt').value;
  oc=document.getElementById('sOf').value;pc=document.getElementById('sPo').value;
  dc=document.getElementById('sDi').value;
  curD='__all__';curC='__all__';curO='__all__';S={};C={};tabLoaded={};
  renderFilt();
  await sleep(10);
  renderSev();
  await sleep(10);
  fullUpdate();
}

function getD(){
  if(C.d)return C.d;
  let d=D;
  if(curD!=='__all__')d=d.filter(r=>String(r[dc])===curD);
  if(curC!=='__all__')d=d.filter(r=>String(r[cc])===curC);
  if(curO!=='__all__')d=d.filter(r=>String(r[oc])===curO);
  C.d=d;return d;
}
function clrCache(){C={};}

function isP(x){const s=String(x||'').toLowerCase();return s.includes('pend')||s.includes('open')||s.includes('invest')||s==='';}
function isR(x){const s=String(x||'').toLowerCase();return s.includes('resol')||s.includes('close')||s.includes('dispos')||s.includes('complete');}
function cntBy(d,c,l){const m={};for(let i=0;i<d.length;i++){const v=d[i][c];if(v!==''&&v!=null)m[v]=(m[v]||0)+1;}
  return Object.entries(m).sort((a,b)=>b[1]-a[1]).slice(0,l||999);}
function sd(a){const m=a.reduce((s,v)=>s+v,0)/a.length;return Math.sqrt(a.reduce((s,v)=>s+(v-m)**2,0)/a.length);}
function pRank(a,v){let b=0,e=0;for(let i=0;i<a.length;i++){if(a[i]<v)b++;else if(a[i]===v)e++;}return a.length?((b+0.5*e)/a.length)*100:0;}

function renderFilt(){
  const u=(c)=>[...new Set(D.map(r=>String(r[c]||'')))].filter(Boolean).sort();
  const o=(a,v)=>a.map(x=>`<option value="${x}"${x===v?' selected':''}>${x}</option>`).join('');
  document.getElementById('fBar').innerHTML=
    `<label>District</label><select onchange="curD=this.value;curC='__all__';curO='__all__';clrCache();renderFilt();fullUpdate()" ${loading?'disabled':''}><option value="__all__">All</option>${o(u(dc),curD)}</select>
     <label>Crime Type</label><select onchange="curC=this.value;clrCache();renderFilt();fullUpdate()" ${loading?'disabled':''}><option value="__all__">All</option>${o(u(cc),curC)}</select>
     <label>Officer</label><select onchange="curO=this.value;clrCache();renderFilt();fullUpdate()" ${loading?'disabled':''}><option value="__all__">All</option>${o(u(oc),curO)}</select>`;
}

function renderSev(){
  const c=[...new Set(D.map(r=>String(r[cc]||'')))].filter(Boolean).sort();
  if(!c.length)return;
  const clrs=['','#3b82f6','#22c55e','#eab308','#f97316','#ef4444'];
  document.getElementById('sevEdit').innerHTML=c.map(x=>{
    if(!S[x])S[x]=3;
    return `<span class="sev-item"><span style="color:${clrs[S[x]]}">${x}</span>
    <select onchange="S['${x.replace(/'/g,"\\'")}']=+this.value;clrCache();fullUpdate()">${[1,2,3,4,5].map(w=>`<option value="${w}"${S[x]===w?' selected':''}>${w}</option>`).join('')}</select><span class="tag tag-${S[x]}">${S[x]}</span></span>`;
  }).join('');
}

// ===== CHART RENDERERS (pure CSS) =====
function barChart(id,data,max,color){
  const m=max||(data.length?data[0][1]:1);
  document.getElementById(id).innerHTML=data.map(([l,v])=>{
    const p=(v/m)*100;
    return `<div class="bar-row"><span class="bar-label">${l}</span><div class="bar-track"><div class="bar-fill" style="width:${p}%;background:${color||'linear-gradient(90deg,#a78bfa,#7c3aed)'}"></div></div><span class="bar-value">${v.toLocaleString()}</span></div>`;
  }).join('');
}

function stackedBar(id,labels,s1,s2){
  const max=Math.max(...s1,...s2,1);
  document.getElementById(id).innerHTML=labels.map((l,i)=>{
    const v1=s1[i],v2=s2[i],t=v1+v2;
    const p1=v1/t*100,p2=v2/t*100;
    return `<div class="bar-row"><span class="bar-label">${l}</span><div class="bar-track" style="display:flex;overflow:hidden;background:rgba(255,255,255,0.02)">${v1?`<div style="height:100%;width:${p1}%;background:linear-gradient(90deg,#34d399,#059669);min-width:2px;transition:width .4s"></div>`:''}${v2?`<div style="height:100%;width:${p2}%;background:linear-gradient(90deg,#f87171,#dc2626);min-width:2px;transition:width .4s"></div>`:''}</div><span class="bar-value">${t.toLocaleString()}</span></div>`;
  }).join('');
}

function doughnut(id,data){
  const t=data.reduce((s,x)=>s+x[1],0);
  const clrs=['#a78bfa','#60a5fa','#34d399','#fbbf24','#f87171','#fb923c','#f472b6','#38bdf8','#94a3b8','#c084fc'];
  document.getElementById(id).innerHTML=data.map(([l,v],i)=>{
    const p=((v/t)*100).toFixed(1);
    return `<div class="bar-row"><span class="bar-label">${l}</span><div class="bar-track"><div class="bar-fill" style="width:${p}%;background:${clrs[i%10]}"></div></div><span class="bar-value">${v.toLocaleString()}</span><span class="bar-pct">${p}%</span></div>`;
  }).join('');
}

async function showTab(n){
  if(loading)return;
  document.querySelectorAll('.tab,.tab-content').forEach(el=>el.classList.remove('active'));
  document.querySelector(`[onclick*="'${n}'"]`).classList.add('active');
  document.getElementById('tab-'+n).classList.add('active');
  if(!tabLoaded[n]&&n!=='overview'){
    const d=getD();
    if(d&&d.length){
      if(n==='officers'){document.getElementById('ofcContainer').innerHTML='<div class="loading"><span class="status-dot yellow"></span>Computing officer rankings...</div>';await sleep(10);ofcRank(d);}
      if(n==='districts'){document.getElementById('distContainer').innerHTML='<div class="loading"><span class="status-dot yellow"></span>Computing district rankings...</div>';document.getElementById('typContainer').innerHTML='<div class="loading"><span class="status-dot yellow"></span></div>';await sleep(10);distRank(d);typDetail(d);}
    }
    tabLoaded[n]=true;
  }
}

// ===== MAIN (async with yield points) =====
async function fullUpdate(){
  const d=getD();if(!d||!d.length)return;
  loading=true;
  kpi(d);await sleep(5);
  barChart('densityChart',cntBy(d,dc,20),null);await sleep(5);
  const dl=cntBy(d,dc,15).map(x=>x[0]);
  stackedBar('clearanceChart',dl,
    dl.map(x=>{let c=0;for(let i=0;i<d.length;i++){if(String(d[i][dc])===x&&isR(d[i][sc]))c++;}return c;}),
    dl.map(x=>{let c=0;for(let i=0;i<d.length;i++){if(String(d[i][dc])===x&&isP(d[i][sc]))c++;}return c;}));
  await sleep(5);
  doughnut('crimeChart',cntBy(d,cc,12));await sleep(5);
  const pl=cntBy(d,pc,12).map(x=>x[0]);
  stackedBar('postChart',pl,
    pl.map(x=>{let c=0;for(let i=0;i<d.length;i++){if(String(d[i][pc])===x&&isP(d[i][sc]))c++;}return c;}),
    pl.map(x=>{let c=0;for(let i=0;i<d.length;i++){if(String(d[i][pc])===x&&isR(d[i][sc]))c++;}return c;}));
  await sleep(5);
  tabLoaded={};
  const at=document.querySelector('.tab-content.active')?.id;
  if(at==='tab-officers'){document.getElementById('ofcContainer').innerHTML='<div class="loading"><span class="status-dot yellow"></span>Computing officer rankings...</div>';await sleep(10);ofcRank(d);}
  if(at==='tab-districts'){document.getElementById('distContainer').innerHTML='<div class="loading"><span class="status-dot yellow"></span>Computing district rankings...</div>';document.getElementById('typContainer').innerHTML='<div class="loading"><span class="status-dot yellow"></span></div>';await sleep(10);distRank(d);typDetail(d);}
  loading=false;
}

function kpi(d){
  const di=new Set(d.map(r=>r[dc]).filter(Boolean)).size;
  const of=new Set(d.map(r=>r[oc]).filter(Boolean)).size;
  const cr=new Set(d.map(r=>r[cc]).filter(Boolean)).size;
  let p=0,r=0;for(let i=0;i<d.length;i++){if(isP(d[i][sc]))p++;if(isR(d[i][sc]))r++;}
  document.getElementById('kpiGrid').innerHTML=
    `<div class="kpi glass purple"><div class="num">${d.length.toLocaleString()}</div><div class="lbl">Total Cases</div><div class="sub">${cr} crime types</div></div>
     <div class="kpi glass blue"><div class="num">${di}</div><div class="lbl">Districts</div><div class="sub">${new Set(d.map(r=>r[pc]).filter(Boolean)).size} posts</div></div>
     <div class="kpi glass red"><div class="num">${p.toLocaleString()}</div><div class="lbl">Pending</div><div class="sub">${d.length?((p/d.length)*100).toFixed(1):0}% of total</div></div>
     <div class="kpi glass green"><div class="num">${r.toLocaleString()}</div><div class="lbl">Resolved</div><div class="sub">${d.length?((r/d.length)*100).toFixed(1):0}% clearance</div></div>
     <div class="kpi glass orange"><div class="num">${of}</div><div class="lbl">Officers</div><div class="sub">${of?Math.round(d.length/of):0} avg caseload</div></div>
     <div class="kpi glass pink"><div class="num">${d.length&&di?Math.round(d.length/di):0}</div><div class="lbl">Avg Density</div><div class="sub">cases per district</div></div>`;
}

// ===== OFFICER RANKING =====
function ofcRank(d){
  if(!oc||!sc||!cc){document.getElementById('ofcContainer').innerHTML='<div style="padding:20px;color:#555;text-align:center">Map columns first</div>';return;}
  const ofs=[...new Set(d.map(r=>String(r[oc]||'')))].filter(Boolean);
  if(!ofs.length){document.getElementById('ofcContainer').innerHTML='<div style="padding:20px;color:#555;text-align:center">No officer data found</div>';return;}

  const OM={},DC={};
  for(let i=0;i<d.length;i++){
    const r=d[i],o=String(r[oc]||'U'),ct=String(r[cc]||'U'),po=String(r[pc]||'U'),st=r[sc];
    if(!OM[o])OM[o]={po,t:0,p:0,r:0,cp:{},ct:{}};
    const m=OM[o];m.t++;if(isP(st)){m.p++;m.cp[ct]=(m.cp[ct]||0)+1;}if(isR(st))m.r++;
    m.ct[ct]=(m.ct[ct]||0)+1;if(isP(st))DC[ct]=(DC[ct]||0)+1;
  }

  const PG={};
  Object.entries(OM).forEach(([o,m])=>Object.entries(m.cp).forEach(([ct,pend]=>{const k=m.po+'|'+ct;if(!PG[k])PG[k]=[];PG[k].push(pend);})));

  const rows=Object.entries(OM).map(([name,m])=>{
    const t=m.t,p=m.p,rt=m.r,rate=t?(rt/t)*100:0;
    let ms=0,msc='';Object.entries(m.cp).forEach(([ct,pend])=>{const s=pend/(DC[ct]||1);if(s>ms){ms=s;msc=ct;}});
    let mp=100,mpc='';Object.entries(m.cp).forEach(([ct,pend])=>{const k=m.po+'|'+ct;const pg=PG[k]||[pend];const pc2=100-pRank(pg,pend);if(pc2<mp){mp=pc2;mpc=ct;}});
    let sw=0;Object.entries(m.cp).forEach(([ct,pend])=>sw+=pend*(S[ct]||3));
    const st=Object.entries(m.ct).sort((a,b)=>b[1]-a[1]);
    const sp=st.length?st[0][0]:'-',spP=st.length?((st[0][1]/t)*100).toFixed(0):'0';
    return{name,po:m.po,t,p,rt,rate,bs:(ms*100).toFixed(1),bsc:msc,pp:mp.toFixed(0),ppc:mpc,sw,sp,spP};
  }).sort((a,b)=>b.sw-a.sw);

  const mx=Math.max(...rows.map(r=>r.sw),1);
  let h='<table><thead><tr><th>Rank</th><th>Officer</th><th>Post</th><th>Caseload</th><th>Pending</th><th>Clearance</th><th>Backlog Share</th><th>Peer %ile</th><th>Severity Score</th><th>Specialist</th></tr></thead><tbody>';
  rows.slice(0,200).forEach((r,i)=>{
    const rk=i+1,rc=r.rate>=60?'#34d399':r.rate>=30?'#fbbf24':'#f87171';
    const sc2=+r.bs>=50?'#f87171':+r.bs>=25?'#fbbf24':'#34d399';
    h+=`<tr>
      <td>${rk<=3?`<span class="rank-badge rank-${rk}">${rk}</span>`:`<span class="rank-badge rank-n">${rk}</span>`}</td>
      <td><strong style="color:#e2e2f0">${r.name}</strong></td>
      <td style="color:#888">${r.po}</td>
      <td>${r.t}</td>
      <td><span class="status-dot red"></span>${r.p}</td>
      <td><span style="color:${rc};font-weight:500">${r.rate.toFixed(1)}%</span></td>
      <td><span style="color:${sc2}">${r.bs}%</span><span style="color:#555;font-size:8px;margin-left:2px">${r.bsc}</span></td>
      <td><span style="color:#60a5fa">${r.pp}th</span><span style="color:#555;font-size:8px;margin-left:2px">${r.ppc}</span></td>
      <td><span style="color:#f472b6;font-weight:600">${r.sw}</span><div class="mini-bar" style="width:${(r.sw/mx)*30}px;background:linear-gradient(90deg,#f472b6,#ec4899);margin-left:4px"></div></td>
      <td><span style="color:#fbbf24">${r.sp}</span><span style="color:#555;font-size:8px;margin-left:2px">${r.spP}%</span></td>
    </tr>`;
  });
  h+='</tbody></table>';
  document.getElementById('ofcContainer').innerHTML=h;
  if(rows.length>200)document.getElementById('ofcContainer').innerHTML+=`<div style="padding:8px;text-align:center;color:#555;font-size:10px">Showing top 200 of ${rows.length} officers</div>`;
}

// ===== DISTRICT RANKING =====
function distRank(d){
  if(!dc||!cc||!sc){document.getElementById('distContainer').innerHTML='<div style="padding:20px;color:#555;text-align:center">Map columns</div>';return;}
  const dis=[...new Set(d.map(r=>String(r[dc]||'')))].filter(Boolean);
  if(!dis.length){document.getElementById('distContainer').innerHTML='';return;}
  const cr=[...new Set(d.map(r=>String(r[cc]||'')))].filter(Boolean);

  const DM={};
  for(let i=0;i<d.length;i++){
    const r=d[i],di=String(r[dc]||''),ct=String(r[cc]||''),st=r[sc];
    if(!DM[di])DM[di]={t:0,p:0,r:0,crime:{}};
    const m=DM[di];m.t++;if(isP(st))m.p++;if(isR(st))m.r++;
    if(!m.crime[ct])m.crime[ct]={t:0,p:0,r:0};
    m.crime[ct].t++;if(isP(st))m.crime[ct].p++;if(isR(st))m.crime[ct].r++;
  }

  const CA={};
  cr.forEach(ct=>{const vals=dis.map(di=>DM[di].crime[ct]?DM[di].crime[ct].t:0);CA[ct]={avg:vals.reduce((s,v)=>s+v,0)/vals.length,std:sd(vals)||1};});

  const rows=dis.map(di=>{
    const m=DM[di],t=m.t,rt=t?(m.r/t)*100:0;
    const tc=Object.entries(m.crime).sort((a,b)=>b[1].t-a[1].t);
    const dom=tc.length?tc[0][0]:'-',domP=tc.length?(tc[0][1].t/t)*100:0;
    let mz=0,mzc='';cr.forEach(ct=>{const v=m.crime[ct]?m.crime[ct].t:0;a=CA[ct].avg,sd=CA[ct].std,z=sd?(v-a)/sd:0;if(z>mz){mz=z;mzc=ct;}});
    let wr=0,wrc='';cr.forEach(ct=>{const c=m.crime[ct];if(!c)return;const r2=c.r?c.p/c.r:(c.p>0?99:0);if(r2>wr){wr=r2;wrc=ct;}});
    return{name:di,t,p:m.p,r:m.r,rt,dom,domP,z:mz.toFixed(2),zc:mzc,wr:wr.toFixed(1),wrc};
  }).sort((a,b)=>b.t-a.t);

  let h='<table><thead><tr><th>#</th><th>District</th><th>Cases</th><th><span class="status-dot red"></span>Pending</th><th>Clearance</th><th>Dominant Crime</th><th>Z-Score</th><th>Worst O/C</th></tr></thead><tbody>';
  rows.forEach((r,i)=>{
    const rc=r.rt>=50?'#34d399':r.rt>=25?'#fbbf24':'#f87171';
    const vz=+r.z,vc=vz>=2?'#f87171':vz>=1?'#fbbf24':'#34d399';
    h+=`<tr>
      <td>${i<3?`<span class="rank-badge rank-${i+1}">${i+1}</span>`:`<span class="rank-badge rank-n">${i+1}</span>`}</td>
      <td><strong style="color:#a78bfa">${r.name}</strong></td>
      <td>${r.t}</td><td style="color:#f87171">${r.p}</td>
      <td><span style="color:${rc};font-weight:500">${r.rt.toFixed(1)}%</span></td>
      <td><span style="color:#fbbf24">${r.dom}</span><span style="color:#555;font-size:8px"> (${r.domP.toFixed(0)}%)</span></td>
      <td><span style="color:${vc}">${r.z}&sigma;</span><span style="color:#555;font-size:8px"> ${r.zc}</span></td>
      <td><span style="color:${+r.wr>=5?'#f87171':+r.wr>=2?'#fbbf24':'#34d399'}">${r.wr}:1</span><span style="color:#555;font-size:8px"> ${r.wrc}</span></td>
    </tr>`;
  });
  h+='</tbody></table>';
  document.getElementById('distContainer').innerHTML=h;
}

// ===== TYPOLOGY =====
function typDetail(d){
  if(!dc||!cc||!sc){document.getElementById('typContainer').innerHTML='';return;}
  const dis=[...new Set(d.map(r=>String(r[dc]||'')))].filter(Boolean).sort();
  const cr=[...new Set(d.map(r=>String(r[cc]||'')))].filter(Boolean).sort();
  if(!dis.length||!cr.length){document.getElementById('typContainer').innerHTML='';return;}

  const M={};dis.forEach(di=>{M[di]={};cr.forEach(c=>M[di][c]={p:0,r:0});});
  for(let i=0;i<d.length;i++){
    const r=d[i],di=String(r[dc]||''),ct=String(r[cc]||'');if(!M[di]||!M[di][ct])continue;
    if(isP(r[sc]))M[di][ct].p++;if(isR(r[sc]))M[di][ct].r++;
  }

  let h='<table><thead><tr><th>District</th>'+cr.map(c=>`<th style="font-size:8px;max-width:60px">${c}</th>`).join('')+'<th>Lead</th></tr></thead><tbody>';
  dis.forEach(di=>{
    let tc=0;for(let i=0;i<d.length;i++){if(String(d[i][dc])===di)tc++;}
    const tm=Object.entries(M[di]).map(([c,v])=>({c,v})).sort((a,b)=>(b.v.p+b.v.r)-(a.v.p+a.v.r));
    h+=`<tr><td><strong style="color:#a78bfa;font-size:10px">${di}</strong></td>`;
    cr.forEach(c=>{const {p,r}=M[di][c];const ratio=r?p/r:(p>0?99:0);const rc=ratio>=5?'#f87171':ratio>=2?'#fbbf24':'#34d399';
      h+=`<td style="font-size:9px"><span style="color:#666">${p}</span>/<span style="color:#34d399">${r}</span> <span style="color:${rc}">${typeof ratio==='number'?ratio.toFixed(1):ratio}</span></td>`;});
    h+=`<td style="color:#fbbf24;font-size:10px">${tm.length?tm[0].c:'-'}</td></tr>`;
  });
  h+='</tbody></table>';
  document.getElementById('typContainer').innerHTML=h;
}

