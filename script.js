// =================== XLSX LOAD GUARD ===================
function waitForXLSX(cb, tries) {
  tries = tries || 0;
  if (typeof XLSX !== 'undefined') { cb(); return; }
  if (tries > 40) { console.error('XLSX failed to load'); return; }
  setTimeout(function(){ waitForXLSX(cb, tries+1); }, 150);
}

// =================== TIMESTAMP HELPER (used for export filenames) ===================
function getTimestamp(){
  const d=new Date();
  const pad=n=>String(n).padStart(2,'0');
  return d.getFullYear()+pad(d.getMonth()+1)+pad(d.getDate())+'_'+pad(d.getHours())+pad(d.getMinutes())+pad(d.getSeconds());
}

// =================== RIB FABRIC KEYS ===================
const RIB_KEYS=['rib','riblc','rib11','rib11lyc','rib21','rib21lyc'];
const RIB_DEFAULT_GAUGE=18;

// =================== INTERLOCK FABRIC KEYS ===================
// Interlock uses Feeder × 2 internally for production calculations.
// The Feeder input field on screen is NOT multiplied — it always shows the entered value.
const INTERLOCK_KEYS=['interlock','interlocklyc'];
function isInterlockKey(key){return INTERLOCK_KEYS.includes(key);}

// =================== FEEDER AUTO-FILL RULES ===================
// Feeder auto-fills from Diameter for these fabric groups (still manually editable):
//   Single Jersey (sj/lsj):  Feeder = Dia × 3
//   Rib (all rib variants):  Feeder = Dia × 2
//   Interlock (both):        Feeder = Dia × 2  (calc formulas additionally use Feeder × 2 internally)
const FEEDER_AUTO_MULTIPLIER={
  sj:3,lsj:3,
  rib:2,riblc:2,rib11:2,rib11lyc:2,rib21:2,rib21lyc:2,
  interlock:2,interlocklyc:2
};

// =================== FABRICS CONFIG ===================
const FABRICS={
  fleece:{label:"Fleece — 3 Yarns",info:"Y1: Cotton | Y2: Lycra (Denier→Count auto) | Y3: Cotton",yarns:[{id:1,type:'count',sl:4.75,count:32},{id:2,type:'denier',sl:3.15,denier:75,count:70.87},{id:3,type:'count',sl:1.85,count:16}]},
  sj:{label:"Single Jersey — 1 Yarn",info:"One cotton yarn. Default Gauge: 24 | Feeder = 3 × Dia (auto, editable).",yarns:[{id:1,type:'count',sl:4.75,count:32}]},
  lsj:{label:"Lycra SJ — 2 Yarns",info:"Y1: Cotton | Y2: Lycra (Denier→Count auto). Default Gauge: 24 | Feeder = 3 × Dia (auto, editable).",yarns:[{id:1,type:'count',sl:4.75,count:32},{id:2,type:'denier',sl:3.15,denier:75,count:70.87}]},
  rib:{label:"Rib — 1 Yarn",info:"One cotton yarn. Default Gauge: 18 | Feeder = 2 × Dia (auto, editable).",yarns:[{id:1,type:'count',sl:4.75,count:32}]},
  riblc:{label:"Rib Lycra — 2 Yarns",info:"Y1: Cotton | Y2: Lycra. Default Gauge: 18 | Feeder = 2 × Dia (auto, editable).",yarns:[{id:1,type:'count',sl:4.75,count:32},{id:2,type:'denier',sl:3.15,denier:75,count:70.87}]},
  rib11:{label:"1/1 Rib — Special Needle",info:"Needle = 2 × π × Dia × Gauge. Default Gauge: 18 | Feeder = 2 × Dia (auto, editable).",yarns:[{id:1,type:'count',sl:4.75,count:32}]},
  rib11lyc:{label:"1/1 Rib Lycra — Special Needle",info:"Needle = 2 × π × Dia × Gauge. Y1: Cotton | Y2: Lycra. Default Gauge: 18 | Feeder = 2 × Dia.",yarns:[{id:1,type:'count',sl:4.75,count:32},{id:2,type:'denier',sl:3.15,denier:75,count:70.87}]},
  rib21:{label:"2/1 Rib — Special Needle",info:"Needle = 2 × π × Dia × Gauge × (2/3). Default Gauge: 18 | Feeder = 2 × Dia (auto, editable).",yarns:[{id:1,type:'count',sl:4.75,count:32}]},
  rib21lyc:{label:"2/1 Rib Lycra — Special Needle",info:"Needle = 2 × π × Dia × Gauge × (2/3). Y1: Cotton | Y2: Lycra. Default Gauge: 18 | Feeder = 2 × Dia.",yarns:[{id:1,type:'count',sl:4.75,count:32},{id:2,type:'denier',sl:3.15,denier:75,count:70.87}]},
  terry2:{label:"Terry 2 Thread",info:"Two cotton yarns. Default Gauge: 20.",yarns:[{id:1,type:'count',sl:4.75,count:32},{id:2,type:'count',sl:3.15,count:20}]},
  terry3:{label:"Terry 3 Thread",info:"Three cotton yarns. Default Gauge: 20.",yarns:[{id:1,type:'count',sl:4.75,count:32},{id:2,type:'count',sl:3.15,count:20},{id:3,type:'count',sl:1.85,count:16}]},
  interlock:{label:"Interlock — 1 Yarn",info:"One cotton yarn, Interlock structure. Default Gauge: 24 | Feeder = 2 × Dia (auto, editable). Calculation uses Feeder × 2 internally (screen value stays unchanged).",yarns:[{id:1,type:'count',sl:3.20,count:40}]},
  interlocklyc:{label:"Lycra Interlock — 2 Yarns",info:"Y1: Cotton | Y2: Lycra (Denier→Count auto). Default Gauge: 24 | Feeder = 2 × Dia (auto, editable). Calculation uses Feeder × 2 internally (screen value stays unchanged).",yarns:[{id:1,type:'count',sl:3.20,count:40},{id:2,type:'denier',sl:2.80,denier:20,count:265.75}]}
};

const FABRIC_GAUGE_DEFAULTS={
  fleece:20,sj:24,lsj:24,
  rib:18,riblc:18,rib11:18,rib11lyc:18,rib21:18,rib21lyc:18,
  terry2:20,terry3:20,
  interlock:24,interlocklyc:24
};

let feederManualOverride=false;

function isRibKey(key){return RIB_KEYS.includes(key);}

// =================== FEEDER AUTO-FILL (Dia-based) ===================
function autoFillFeeder(){
  const key=document.getElementById('fabricType').value;
  const dia=parseFloat(document.getElementById('dia').value);
  const feederEl=document.getElementById('feeder');
  const feederHint=document.getElementById('feederHint');
  const feederLabel=document.getElementById('feederAutoLabel');
  const mult=FEEDER_AUTO_MULTIPLIER[key];
  if(mult!==undefined&&!feederManualOverride&&!isNaN(dia)&&dia>0){
    const autoFeeder=mult*dia;
    feederEl.value=autoFeeder;
    feederEl.classList.add('auto-filled');
    feederLabel.textContent='auto';
    feederLabel.style.color='var(--green)';
    let hintTxt='= '+mult+' × '+dia+' (Dia) — edit to override';
    if(isInterlockKey(key))hintTxt+=' | Calc uses Feeder × 2 internally';
    feederHint.textContent=hintTxt;
    feederHint.className='param-hint hint-green';
  }
}

function onFeederManualInput(){
  const key=document.getElementById('fabricType').value;
  const feederEl=document.getElementById('feeder');
  const feederHint=document.getElementById('feederHint');
  const feederLabel=document.getElementById('feederAutoLabel');
  const mult=FEEDER_AUTO_MULTIPLIER[key];
  if(mult!==undefined){
    const dia=parseFloat(document.getElementById('dia').value);
    const autoVal=mult*(dia||0);
    const curVal=parseFloat(feederEl.value)||0;
    if(curVal!==autoVal){
      feederManualOverride=true;
      feederEl.classList.remove('auto-filled');
      feederLabel.textContent='manual';
      feederLabel.style.color='var(--amber)';
      feederHint.textContent='Manual override — delete/match to reset to '+mult+'×Dia';
      feederHint.className='param-hint';
      feederHint.style.color='var(--amber)';
    } else {
      feederManualOverride=false;
      feederEl.classList.add('auto-filled');
      feederLabel.textContent='auto';
      feederLabel.style.color='var(--green)';
      let hintTxt='= '+mult+' × '+dia+' (Dia)';
      if(isInterlockKey(key))hintTxt+=' | Calc uses Feeder × 2 internally';
      feederHint.textContent=hintTxt;
      feederHint.className='param-hint hint-green';
    }
  }
}

function clearFeederHints(){
  document.getElementById('feederHint').textContent='';
  document.getElementById('feederHint').className='param-hint';
  document.getElementById('feederAutoLabel').textContent='';
  document.getElementById('feeder').classList.remove('auto-filled');
  feederManualOverride=false;
}

// =================== NEEDLE ===================
function getNeedleCount(dia,gauge,fabricKey){
  if(isNaN(dia)||isNaN(gauge)||dia<=0||gauge<=0)return NaN;
  if(fabricKey==='rib11'||fabricKey==='rib11lyc')return Math.round(2*Math.PI*dia*gauge);
  if(fabricKey==='rib21'||fabricKey==='rib21lyc')return Math.round(2*Math.PI*dia*gauge*(2/3));
  return Math.round(Math.PI*dia*gauge);
}
function updateNeedles(){
  const dia=parseFloat(document.getElementById('dia').value);
  const gauge=parseFloat(document.getElementById('gauge').value);
  const fabricKey=document.getElementById('fabricType').value;
  if(isNaN(dia)||isNaN(gauge)||dia<=0||gauge<=0){
    document.getElementById('needleTotal').textContent='—';
    document.getElementById('needleDia').textContent='—';
    document.getElementById('needleGauge').textContent='—';
    document.getElementById('needleFormula').textContent='π × Dia × Gauge';
    return;
  }
  const total=getNeedleCount(dia,gauge,fabricKey);
  document.getElementById('needleTotal').textContent=total.toLocaleString();
  document.getElementById('needleDia').textContent=dia;
  document.getElementById('needleGauge').textContent=gauge;
  let fmlStr='π × Dia × Gauge';
  if(fabricKey==='rib11'||fabricKey==='rib11lyc')fmlStr='2 × π × Dia × Gauge';
  else if(fabricKey==='rib21'||fabricKey==='rib21lyc')fmlStr='2 × π × Dia × Gauge × 2/3';
  document.getElementById('needleFormula').textContent=`${fmlStr} = ${total.toLocaleString()}`;
}

// =================== FABRIC UI ===================
function updateFabricUI(){
  const key=document.getElementById('fabricType').value;
  const isCustom=key==='custom';
  feederManualOverride=false;

  document.getElementById('customSection').classList.toggle('hidden',!isCustom);
  document.getElementById('yarnHint').classList.toggle('hidden',isCustom);
  const yarnTableWrap=document.getElementById('yarnTableWrap');
  if(yarnTableWrap)yarnTableWrap.style.display=isCustom?'none':'block';

  if(FABRIC_GAUGE_DEFAULTS[key]!==undefined){
    document.getElementById('gauge').value=FABRIC_GAUGE_DEFAULTS[key];
    document.getElementById('gaugeHint').textContent='Default: '+FABRIC_GAUGE_DEFAULTS[key]+' GG';
    document.getElementById('gaugeHint').className='param-hint hint-green';
  } else {
    document.getElementById('gaugeHint').textContent='';
  }

  if(FEEDER_AUTO_MULTIPLIER[key]!==undefined){
    const dia=parseFloat(document.getElementById('dia').value)||34;
    const mult=FEEDER_AUTO_MULTIPLIER[key];
    const autoFeeder=mult*dia;
    document.getElementById('feeder').value=autoFeeder;
    document.getElementById('feeder').classList.add('auto-filled');
    document.getElementById('feederAutoLabel').textContent='auto';
    document.getElementById('feederAutoLabel').style.color='var(--green)';
    let hintTxt='= '+mult+' × '+dia+' (Dia) — edit to override';
    if(isInterlockKey(key))hintTxt+=' | Calc uses Feeder × 2 internally';
    document.getElementById('feederHint').textContent=hintTxt;
    document.getElementById('feederHint').className='param-hint hint-green';
  } else {
    clearFeederHints();
  }

  updateNeedles();

  const ribNote=document.getElementById('ribNeedleNote');
  if(key==='rib11'||key==='rib11lyc'){
    ribNote.innerHTML='<strong>1/1 Rib'+(key==='rib11lyc'?' Lycra':'')+' — Special Needle Formula</strong>N = 2 × π × Dia × Gauge &nbsp;(Double bed — all needles on both cylinders)';
    ribNote.classList.remove('hidden');
  } else if(key==='rib21'||key==='rib21lyc'){
    ribNote.innerHTML='<strong>2/1 Rib'+(key==='rib21lyc'?' Lycra':'')+' — Special Needle Formula</strong>N = 2 × π × Dia × Gauge × (2/3) &nbsp;(2 needles active for every 3)';
    ribNote.classList.remove('hidden');
  } else if(isInterlockKey(key)){
    ribNote.innerHTML='<strong>'+FABRICS[key].label.split('—')[0].trim()+' — Feeder × 2 in Calculation</strong>All production formulas (Method 1/2/3/3+) use Feeder × 2 internally. The Feeder field on screen is not changed (it auto-fills as 2 × Dia).';
    ribNote.classList.remove('hidden');
  } else {
    ribNote.classList.add('hidden');
  }

  if(isCustom){
    document.getElementById('fabricBadge').innerText='CUSTOM';
    document.getElementById('fabricInfoBox').querySelector('span:last-child').textContent='Custom — Add as many yarns as needed';
    if(!document.getElementById('customYarnBody').children.length)seedCustomDefaults();
    return;
  }
  const cfg=FABRICS[key];
  document.getElementById('fabricInfoBox').querySelector('span:last-child').textContent=`${cfg.label} — ${cfg.info}`;
  document.getElementById('fabricBadge').innerText=cfg.label.split('—')[0].trim().toUpperCase();
  const hasDenier=cfg.yarns.some(y=>y.type==='denier');
  document.getElementById('th-denier').style.display=hasDenier?'':'none';
  for(let i=1;i<=3;i++){
    const row=document.getElementById('row'+i);
    const ycfg=cfg.yarns.find(y=>y.id===i);
    if(!ycfg){row.style.display='none';continue;}
    row.style.display='';
    const isDen=ycfg.type==='denier';
    document.getElementById('sl'+i).value=ycfg.sl;
    const denEl=document.getElementById('denier'+i),cntEl=document.getElementById('count'+i);
    if(isDen&&hasDenier){denEl.value=ycfg.denier;denEl.disabled=false;cntEl.disabled=true;calcCount(i);}
    else{denEl.value=0;denEl.disabled=true;cntEl.disabled=false;cntEl.value=ycfg.count;}
    const tag=row.querySelector('.yarn-tag');
    if(tag){tag.textContent=isDen?'Lycra':'Cotton';tag.className='yarn-tag '+(isDen?'yt-lycra':'yt-cotton');}
  }
}
function calcCount(yid){const d=parseFloat(document.getElementById('denier'+yid)?.value)||0;if(d>0)document.getElementById('count'+yid).value=(5315/d).toFixed(2);}

function resetParams(){
  ['dia','gauge','feeder','rpm','hour'].forEach(id=>document.getElementById(id).value='');
  clearFeederHints();
  document.getElementById('gaugeHint').textContent='';
  updateNeedles();
}
function resetYarnFields(){
  const key=document.getElementById('fabricType').value;
  if(key==='custom'){document.getElementById('customYarnBody').innerHTML='';updateCBadge();return;}
  const cfg=FABRICS[key];if(!cfg)return;
  for(let i=1;i<=3;i++){const ycfg=cfg.yarns.find(y=>y.id===i);if(!ycfg)continue;document.getElementById('sl'+i).value='';document.getElementById('count'+i).value='';document.getElementById('denier'+i).value='';}
}
function resetAll(){
  document.getElementById('fabricType').value='fleece';
  feederManualOverride=false;
  updateFabricUI();
  document.getElementById('dia').value='34';document.getElementById('gauge').value='20';
  document.getElementById('feeder').value='34';document.getElementById('rpm').value='20';document.getElementById('hour').value='12';
  clearFeederHints();document.getElementById('gaugeHint').textContent='';
  updateNeedles();document.getElementById('resultsSection').classList.add('hidden');
}

// =================== CUSTOM YARNS ===================
let cSeq=0;
function seedCustomDefaults(){addCustomYarn({name:'Cotton 1',type:'cotton',sl:'4.75',count:'32'});addCustomYarn({name:'Lycra 1',type:'lycra',sl:'3.15',denier:'75'});}
function addCustomYarn(o={}){
  const id=++cSeq,n=o.name||'Yarn '+id,t=o.type||'cotton',sl=o.sl||'',dn=o.denier||'',cnt=o.count||'';
  const tbody=document.getElementById('customYarnBody');
  const tr=document.createElement('tr');tr.id='crow-'+id;
  tr.innerHTML=`<td>${id}</td><td><input type="text" id="cn-${id}" value="${n}" style="width:80px;padding:3px 5px;border:1px solid var(--border);border-radius:4px;font-size:10px"></td><td><select id="ct-${id}" onchange="toggleCT(${id})" style="padding:3px 5px;border:1px solid var(--border);border-radius:4px;font-size:10px"><option value="cotton" ${t==='cotton'?'selected':''}>Cotton</option><option value="lycra" ${t==='lycra'?'selected':''}>Lycra</option></select></td><td><input type="number" id="cc-${id}" value="${cnt}" step="0.01" style="width:60px;padding:3px 5px;border:1px solid var(--border);border-radius:4px;font-size:10px"></td><td><input type="number" id="cs-${id}" value="${sl}" step="0.01" style="width:55px;padding:3px 5px;border:1px solid var(--border);border-radius:4px;font-size:10px"></td><td><input type="number" id="cd-${id}" value="${dn}" step="0.01" oninput="cAC(${id})" style="width:60px;padding:3px 5px;border:1px solid var(--border);border-radius:4px;font-size:10px"></td><td><button class="btn btn-red btn-sm" onclick="rmCR(${id})">✕</button></td>`;
  tbody.appendChild(tr);toggleCT(id);updateCBadge();
}
function toggleCT(id){const t=document.getElementById('ct-'+id).value,d=document.getElementById('cd-'+id),c=document.getElementById('cc-'+id);if(t==='lycra'){d.disabled=false;c.disabled=true;cAC(id);}else{d.disabled=true;d.value='';c.disabled=false;}}
function cAC(id){const d=parseFloat(document.getElementById('cd-'+id).value)||0;if(d>0)document.getElementById('cc-'+id).value=(5315/d).toFixed(2);}
function rmCR(id){document.getElementById('crow-'+id).remove();updateCBadge();}
function updateCBadge(){const n=document.querySelectorAll('#customYarnBody tr').length;document.getElementById('customYarnCountBadge').innerText=n+' Yarns';}
function getCustomData(){const rows=[];document.querySelectorAll('#customYarnBody tr').forEach(tr=>{const id=tr.id.split('-')[1];rows.push({name:document.getElementById('cn-'+id).value,sl:parseFloat(document.getElementById('cs-'+id).value)||0,count:parseFloat(document.getElementById('cc-'+id).value)||0});});return rows;}

// =================== METHOD SWITCHING ===================
let activeMethod=0;
function switchMethod(idx){
  activeMethod=idx;
  document.querySelectorAll('.mtab').forEach(t=>t.classList.toggle('active',parseInt(t.dataset.method)===idx));
  document.querySelectorAll('.method-panel').forEach((p,i)=>p.classList.toggle('active',i===idx));
}

// =================== CALCULATE ===================
function calculateProduction(){
  const dia=parseFloat(document.getElementById('dia').value);
  const gauge=parseFloat(document.getElementById('gauge').value);
  const feeder=parseFloat(document.getElementById('feeder').value);
  const rpm=parseFloat(document.getElementById('rpm').value);
  const hour=parseFloat(document.getElementById('hour').value);
  if([dia,gauge,feeder,rpm,hour].some(isNaN)){alert("Fill all machine parameters");return;}
  const fabricKey=document.getElementById('fabricType').value;
  const needle=getNeedleCount(dia,gauge,fabricKey);
  // Feeder used inside every production formula. For Interlock fabrics this is
  // Feeder × 2, but the on-screen Feeder input always keeps the entered value.
  const feederCalc=isInterlockKey(fabricKey)?feeder*2:feeder;
  const K=0.0000946;
  let yarns=[];
  if(fabricKey==='custom'){yarns=getCustomData();}
  else{const cfg=FABRICS[fabricKey];if(!cfg)return;cfg.yarns.forEach(y=>{const sl=parseFloat(document.getElementById('sl'+y.id).value);const cnt=parseFloat(document.getElementById('count'+y.id).value);if(!isNaN(sl)&&!isNaN(cnt))yarns.push({name:'Yarn '+y.id,sl,count:cnt});});}
  if(!yarns.length){alert("No yarn data");return;}
  let t100=0,t85=0;
  const tbody=document.getElementById('resultsTable');tbody.innerHTML='';
  yarns.forEach(y=>{
    const r85=K*dia*gauge*feederCalc*rpm*y.sl/y.count*hour;
    const r100=r85/85*100;
    t85+=r85;t100+=r100;
    const tr=document.createElement('tr');
    tr.innerHTML=`<td><strong>${y.name}</strong></td><td class="monospace">${y.count.toFixed(2)}</td><td class="monospace">${y.sl.toFixed(2)}</td><td style="color:var(--green);font-weight:700;font-family:'JetBrains Mono',monospace">${r85.toFixed(2)} kg</td><td style="font-family:'JetBrains Mono',monospace">${r100.toFixed(2)} kg</td>`;
    tbody.appendChild(tr);
  });
  document.getElementById('total85').innerText=t85.toFixed(2)+' kg';
  document.getElementById('total100').innerText=t100.toFixed(2)+' kg';
  const m1Note=document.getElementById('m1InterlockNote');
  if(m1Note)m1Note.textContent=isInterlockKey(fabricKey)?` | Feeder used in calc = ${feeder} × 2 = ${feederCalc}`:'';
  let m2Html='';
  yarns.forEach(y=>{
    const perHr=((rpm*dia*gauge*feederCalc*y.sl)/0.000111)/y.count;
    const per12=perHr*12;
    m2Html+=`<div class="metric-card m-teal"><div class="mc-lbl">${y.name} / Hour</div><div class="mc-val">${perHr.toFixed(2)}</div><div class="mc-unit">kg/hr</div></div>`;
    m2Html+=`<div class="metric-card m-green"><div class="mc-lbl">${y.name} / 12h Shift</div><div class="mc-val">${per12.toFixed(2)}</div><div class="mc-unit">kg/shift</div></div>`;
  });
  document.getElementById('m2results').innerHTML=m2Html;
  let m3Html='',m3pHtml='';
  yarns.forEach(y=>{
    const m3_100=(needle*feederCalc*y.sl*rpm*hour*60*1.09*0.453)/(840*y.count*1000);
    const m3_85=m3_100*0.85;
    const m3p_100=(needle*feederCalc*y.sl*rpm*hour*29.6262)/(840*y.count*1000);
    const m3p_85=m3p_100*0.85;
    m3Html+=`<div class="metric-card"><div class="mc-lbl">${y.name} @ 85%</div><div class="mc-val">${m3_85.toFixed(2)}</div><div class="mc-unit">kg</div></div>`;
    m3Html+=`<div class="metric-card m-ink"><div class="mc-lbl">${y.name} @ 100%</div><div class="mc-val">${m3_100.toFixed(2)}</div><div class="mc-unit">kg</div></div>`;
    m3pHtml+=`<div class="metric-card"><div class="mc-lbl">${y.name} @ 85%</div><div class="mc-val">${m3p_85.toFixed(2)}</div><div class="mc-unit">kg</div></div>`;
    m3pHtml+=`<div class="metric-card m-ink"><div class="mc-lbl">${y.name} @ 100%</div><div class="mc-val">${m3p_100.toFixed(2)}</div><div class="mc-unit">kg</div></div>`;
  });
  document.getElementById('m3results').innerHTML=m3Html;
  document.getElementById('m3presults').innerHTML=m3pHtml;
  let allHtml='';
  yarns.forEach(y=>{
    const r85=K*dia*gauge*feederCalc*rpm*y.sl/y.count*hour;
    const r100=r85/85*100;
    const perHr=((rpm*dia*gauge*feederCalc*y.sl)/0.000111)/y.count;
    const per12=perHr*12;
    const m3_100=(needle*feederCalc*y.sl*rpm*hour*60*1.09*0.453)/(840*y.count*1000);
    const m3_85=m3_100*0.85;
    const m3p_100=(needle*feederCalc*y.sl*rpm*hour*29.6262)/(840*y.count*1000);
    const m3p_85=m3p_100*0.85;
    allHtml+=`<tr><td><strong>${y.name}</strong></td><td class="monospace">${y.count.toFixed(2)}</td><td class="monospace">${y.sl.toFixed(2)}</td><td style="color:var(--green);font-family:'JetBrains Mono',monospace">${r85.toFixed(2)}</td><td style="font-family:'JetBrains Mono',monospace">${r100.toFixed(2)}</td><td style="font-family:'JetBrains Mono',monospace">${perHr.toFixed(2)}</td><td style="font-family:'JetBrains Mono',monospace">${per12.toFixed(2)}</td><td style="font-family:'JetBrains Mono',monospace">${m3_85.toFixed(2)}</td><td style="font-family:'JetBrains Mono',monospace">${m3p_85.toFixed(2)}</td></tr>`;
  });
  document.getElementById('allMethodBody').innerHTML=allHtml;
  if(yarns.length>0){const y0=yarns[0];const qty=100;const counter=(y0.count*1000*qty)/(needle*feederCalc*y0.sl*0.00059);document.getElementById('counterResult').textContent=`Example (${y0.name}, 100 kg target): Counter = ${counter.toFixed(0)}`;}
  document.getElementById('resultsSection').classList.remove('hidden');
  window.lastProdData={yarns,total100:t100,total85:t85,dia,gauge,feeder,feederCalc,rpm,hour,needle,fabricKey};

  const perHour100=t100/hour;
  const tlInput=document.getElementById('tl_perHour');
  tlInput.value=perHour100.toFixed(4);
  tlInput.classList.add('auto-source');
  const badge=document.getElementById('tlSourceBadge');
  if(badge)badge.style.display='inline-flex';
  setTimeout(()=>{tlInput.classList.remove('auto-source');},3000);
  calcTimeline();

  const perMachineEl=document.getElementById('ma_perMachine');
  if(!perMachineEl.dataset.manualOverride){
    perMachineEl.value=t100.toFixed(4);
    perMachineEl.classList.add('auto-filled');
    setTimeout(()=>perMachineEl.classList.remove('auto-filled'),2500);
  }
  calcMachineAllocation();
}

function calcTube(){const cm=parseFloat(document.getElementById('tubeCm').value)||0;document.getElementById('tubeResult').textContent=(cm*2/2.54).toFixed(2)+'"';}

// =================== TIMELINE ===================
function calcTimeline(){
  const perHour=parseFloat(document.getElementById('tl_perHour').value);
  const target=parseFloat(document.getElementById('tl_target').value);
  const hoursPerDay=parseFloat(document.getElementById('tl_hoursPerDay').value);
  const machines=parseFloat(document.getElementById('tl_machines').value)||1;
  const effPct=parseFloat(document.getElementById('tl_efficiency').value)||85;
  const startDateVal=document.getElementById('tl_startDate').value;
  const kpiRow=document.getElementById('tlKpiRow'),tableBody=document.getElementById('tlTableBody'),noteBar=document.getElementById('tlNoteBar'),progressWrap=document.getElementById('tlProgressWrap'),dateCallout=document.getElementById('tlDateCallout'),formulaBar=document.getElementById('tlFormulaBar');
  if(isNaN(perHour)||perHour<=0||isNaN(target)||target<=0||isNaN(hoursPerDay)||hoursPerDay<=0){
    kpiRow.innerHTML='';tableBody.innerHTML='<tr><td colspan="7" style="text-align:center;padding:24px;color:#8b5cf6;font-family:Inter,sans-serif;font-size:11px">⚡ Calculate Production first, then fill all Timeline inputs above</td></tr>';
    noteBar.classList.add('hidden');progressWrap.classList.add('hidden');dateCallout.classList.add('hidden');
    formulaBar.innerHTML='<strong>Formula</strong>Fill inputs above to see the calculation formula';return;
  }
  const effFactor=effPct/100;
  const dailyOutput=perHour*hoursPerDay*machines*effFactor;
  const exactDays=target/dailyOutput;
  const daysNeeded=Math.ceil(exactDays);
  const totalOutput=dailyOutput*daysNeeded;
  const perHourActual=perHour*effFactor*machines;
  formulaBar.innerHTML=`<strong>Calculation Formula</strong>
Prod/Hour @ 100% = ${perHour.toFixed(3)} kg  |  Applied Efficiency = ${effPct}%  |  Machines = ${machines}
Daily Output = ${perHour.toFixed(3)} × ${effPct}% × ${hoursPerDay}h × ${machines} machine${machines>1?'s':''} = <strong>${dailyOutput.toFixed(2)} kg/day</strong>
Days Needed = ⌈ ${target} ÷ ${dailyOutput.toFixed(2)} ⌉ = <strong>${daysNeeded} days</strong>  |  Total Output = ${dailyOutput.toFixed(2)} × ${daysNeeded} = <strong>${totalOutput.toFixed(2)} kg</strong>`;
  let finishDateStr='',finishDateNote='',startDateObj=null;
  if(startDateVal){
    startDateObj=new Date(startDateVal+'T00:00:00');
    const finishDate=new Date(startDateObj);finishDate.setDate(finishDate.getDate()+daysNeeded-1);
    const opts={weekday:'long',year:'numeric',month:'long',day:'numeric'};finishDateStr=finishDate.toLocaleDateString('en-US',opts);
    const today=new Date();today.setHours(0,0,0,0);
    const diffDays=Math.ceil((finishDate-today)/86400000);
    if(diffDays>0)finishDateNote=`${diffDays} days from today`;else if(diffDays===0)finishDateNote='Completes today!';else finishDateNote=`${Math.abs(diffDays)} days ago`;
    dateCallout.classList.remove('hidden');
    document.getElementById('tlFinishDate').textContent=finishDateStr;
    document.getElementById('tlDateNote').textContent=finishDateNote;
    document.getElementById('tlTotalDaysCallout').textContent=daysNeeded;
  } else dateCallout.classList.add('hidden');
  const surplusKg=totalOutput-target;
  kpiRow.innerHTML=`
    <div class="tl-kpi highlight"><div class="tl-kl">⏳ Days Needed</div><div class="tl-kv">${daysNeeded}</div><div class="tl-ku">days to complete</div></div>
    <div class="tl-kpi"><div class="tl-kl">⚡ Prod/Hr @ 100%</div><div class="tl-kv" style="color:var(--purple)">${perHour.toFixed(2)}</div><div class="tl-ku">kg/hr (theoretical max)</div></div>
    <div class="tl-kpi"><div class="tl-kl">⚡ Actual Prod/Hr</div><div class="tl-kv" style="color:var(--purple)">${perHourActual.toFixed(2)}</div><div class="tl-ku">kg/hr @ ${effPct}% eff.</div></div>
    <div class="tl-kpi"><div class="tl-kl">🌅 Daily Output</div><div class="tl-kv" style="color:var(--purple)">${dailyOutput.toFixed(2)}</div><div class="tl-ku">kg/day (${machines} mc × ${hoursPerDay}h)</div></div>
    <div class="tl-kpi ${surplusKg>=0?'ok':'warn'}"><div class="tl-kl">📦 Total Output</div><div class="tl-kv">${totalOutput.toFixed(2)}</div><div class="tl-ku">${surplusKg>=0?'surplus':'short'}: ${Math.abs(surplusKg).toFixed(2)} kg</div></div>
    <div class="tl-kpi"><div class="tl-kl">🎯 Target</div><div class="tl-kv" style="color:var(--ink)">${target.toFixed(0)}</div><div class="tl-ku">kg required</div></div>
    <div class="tl-kpi"><div class="tl-kl">🔄 Exact Days</div><div class="tl-kv" style="color:var(--purple)">${exactDays.toFixed(2)}</div><div class="tl-ku">fractional</div></div>`;
  const lastDayFraction=((exactDays%1)||1)*100;
  progressWrap.classList.remove('hidden');
  document.getElementById('tlProgressLabel').textContent=`Day ${daysNeeded} utilization (last day)`;
  document.getElementById('tlProgressPct').textContent=lastDayFraction.toFixed(1)+'%';
  document.getElementById('tlProgressFill').style.width=lastDayFraction.toFixed(1)+'%';
  let rows='';let cumulative=0;const maxRows=Math.min(daysNeeded,60);
  for(let d=1;d<=maxRows;d++){
    const isLastDay=d===daysNeeded;const remaining=target-cumulative;
    const todayProd=isLastDay?Math.min(dailyOutput,remaining):dailyOutput;
    cumulative+=todayProd;const pct=Math.min((cumulative/target)*100,100);const stillRemaining=Math.max(target-cumulative,0);
    let dateCell='—';
    if(startDateObj){const dayDate=new Date(startDateObj);dayDate.setDate(dayDate.getDate()+d-1);dateCell=dayDate.toLocaleDateString('en-US',{month:'short',day:'numeric',year:'numeric'});}
    const statusText=isLastDay?(pct>=100?'✅ Target Met':'🔄 Partial Day'):'▶ Running';
    rows+=`<tr><td><span class="tl-day-badge ${isLastDay?'last-day':''}">${d}${isLastDay?' ✓':''}</span></td><td style="font-family:Inter,sans-serif;font-size:10px">${dateCell}</td><td><strong>${todayProd.toFixed(2)}</strong></td><td style="color:var(--purple);font-weight:700">${cumulative.toFixed(2)}</td><td style="color:${stillRemaining>0?'#9a4e10':'var(--green)'}">${stillRemaining.toFixed(2)}</td><td><div style="display:flex;align-items:center;gap:5px"><div style="flex:1;height:5px;background:#e9d5ff;border-radius:3px;min-width:50px"><div style="height:100%;width:${pct.toFixed(1)}%;background:linear-gradient(90deg,var(--purple),#a855f7);border-radius:3px"></div></div><span style="font-size:10px;color:var(--purple);min-width:36px">${pct.toFixed(1)}%</span></div></td><td class="${isLastDay&&pct>=100?'tl-status-ok':'tl-status-partial'}">${statusText}</td></tr>`;
  }
  if(daysNeeded>60)rows+=`<tr><td colspan="7" style="text-align:center;padding:10px;color:#8b5cf6;font-family:Inter,sans-serif;font-size:10px;background:#faf7ff">… and ${daysNeeded-60} more days (showing first 60 only)</td></tr>`;
  tableBody.innerHTML=rows;
  const tbl=document.getElementById('tlTable');let tfoot=tbl.querySelector('tfoot');if(!tfoot){tfoot=document.createElement('tfoot');tbl.appendChild(tfoot);}
  tfoot.innerHTML=`<tr><td colspan="2">TOTAL — ${daysNeeded} Days</td><td>${dailyOutput.toFixed(2)} kg/day avg</td><td>${totalOutput.toFixed(2)} kg</td><td>${Math.max(totalOutput-target,0).toFixed(2)} surplus</td><td>100.0%</td><td>${totalOutput>=target?'✅ MET':'❌ SHORT'}</td></tr>`;
  noteBar.classList.remove('hidden');
  const speedTip=machines>1?` with ${machines} machines running in parallel`:'';
  noteBar.innerHTML=`📌 Using 100% production rate (${perHour.toFixed(3)} kg/hr) × ${effPct}% efficiency${speedTip} = ${perHourActual.toFixed(3)} kg/hr actual &nbsp;|&nbsp; Daily: ${dailyOutput.toFixed(2)} kg/day &nbsp;|&nbsp; 🎯 Target ${target} kg reached on Day ${daysNeeded}${startDateVal?` (${finishDateStr})`:''}  &nbsp;|&nbsp; 🔢 Exact: ${exactDays.toFixed(3)} days — Day ${daysNeeded} runs at ${lastDayFraction.toFixed(1)}% capacity`;
}

// =================== MACHINE ALLOCATION ===================
function calcMachineAllocation(){
  const target=parseFloat(document.getElementById('ma_target').value);
  const eff=parseFloat(document.getElementById('ma_efficiency').value);
  const perMachine=parseFloat(document.getElementById('ma_perMachine').value);
  const available=parseFloat(document.getElementById('ma_available').value)||0;
  const effPct=isNaN(eff)?0:Math.min(Math.max(eff,0),100);
  document.getElementById('maEffPct').textContent=effPct+'%';
  const bar=document.getElementById('maEffBar');bar.style.width=effPct+'%';bar.style.background=effPct>=80?'var(--green)':effPct>=60?'#f59e0b':'var(--red)';
  if(isNaN(target)||target<=0||isNaN(eff)||eff<=0||isNaN(perMachine)||perMachine<=0){
    ['ma_effOutput','ma_targetDisp','ma_machinesNeeded','ma_availDisp','ma_surplus','ma_totalOut'].forEach(id=>{const el=document.getElementById(id);if(el)el.textContent='—';});
    document.getElementById('maBreakdownBody').innerHTML='';document.getElementById('maBreakdownFoot').innerHTML='';
    document.getElementById('maNoteRow').textContent='Enter Target, Efficiency and Per-Machine Output to see machine allocation.';return;
  }
  const effOutput=perMachine*(eff/100);
  const machinesNeeded=Math.ceil(target/effOutput);
  const totalAllOut=machinesNeeded*effOutput;
  const surplus=available-machinesNeeded;
  document.getElementById('maFormulaRow').textContent=`Per-Machine @100% = ${perMachine.toFixed(2)} kg  |  Eff. Output = ${perMachine.toFixed(2)} × (${eff}/100) = ${effOutput.toFixed(2)} kg  |  Machines Needed = ⌈${target} ÷ ${effOutput.toFixed(2)}⌉ = ${machinesNeeded}`;
  document.getElementById('ma_effOutput').textContent=effOutput.toFixed(2);
  document.getElementById('ma_targetDisp').textContent=target.toFixed(2);
  document.getElementById('ma_machinesNeeded').textContent=machinesNeeded;
  document.getElementById('ma_availDisp').textContent=available>0?available:'—';
  document.getElementById('ma_totalOut').textContent=totalAllOut.toFixed(2);
  const surplusCard=document.getElementById('ma_surplusCard'),surplusEl=document.getElementById('ma_surplus'),surplusLbl=document.getElementById('ma_surplusLbl'),surplusUnit=document.getElementById('ma_surplusUnit');
  if(available>0){
    surplusEl.textContent=Math.abs(surplus);
    if(surplus>0){surplusLbl.textContent='✅ Surplus';surplusUnit.textContent='machines free';surplusCard.style.background='var(--green-light)';surplusCard.style.borderColor='#99f6e4';surplusEl.style.color='var(--green)';}
    else if(surplus<0){surplusLbl.textContent='⚠️ Deficit';surplusUnit.textContent='more needed';surplusCard.style.background='var(--red-light)';surplusCard.style.borderColor='#fecaca';surplusEl.style.color='var(--red)';}
    else{surplusLbl.textContent='✔ Exact';surplusUnit.textContent='perfect match';surplusCard.style.background='var(--amber-light)';surplusCard.style.borderColor='#f8d5a8';surplusEl.style.color='#9a4e10';}
  } else{surplusEl.textContent='—';surplusLbl.textContent='Surplus / Deficit';}
  const maxRows=Math.min(machinesNeeded+2,20);let bodyHtml='';
  for(let m=1;m<=maxRows;m++){const tot=(m*effOutput);const diff=tot-target;const pct=((tot/target)*100).toFixed(1);const isTarget=m===machinesNeeded;const ok=tot>=target;bodyHtml+=`<tr style="${isTarget?'background:#dbeafe;font-weight:700':ok&&m>machinesNeeded?'background:#f0fdf4':''}"><td style="${isTarget?'color:var(--ink);font-weight:800':''}">${m}${isTarget?' 🏭':''}</td><td>${effOutput.toFixed(2)}</td><td>${tot.toFixed(2)}</td><td style="color:${diff>=0?'var(--green)':'var(--red)'}">${diff>=0?'+':''}${diff.toFixed(2)} (${pct}%)</td><td>${ok?'✅ Meets Target':'❌ Below'}</td></tr>`;}
  document.getElementById('maBreakdownBody').innerHTML=bodyHtml;
  document.getElementById('maBreakdownFoot').innerHTML=`<tr><td colspan="2">Needed: <strong>${machinesNeeded}</strong> | Available: <strong>${available>0?available:'—'}</strong></td><td><strong>${totalAllOut.toFixed(2)} kg</strong></td><td style="color:${totalAllOut>=target?'var(--green)':'var(--red)'}"><strong>${totalAllOut>=target?'✅ TARGET MET':'❌ SHORT'}</strong></td><td><strong>@ ${eff}% Eff.</strong></td></tr>`;
  const noteLines=[`📌 Per-Machine @100% = ${perMachine.toFixed(2)} kg  |  @ ${eff}% efficiency → ${effOutput.toFixed(2)} kg per machine.`,`🎯 To hit ${target} kg target → need ${machinesNeeded} machine${machinesNeeded!==1?'s':''}.`];
  if(available>0){if(surplus>0)noteLines.push(`✅ You have ${surplus} spare.`);else if(surplus<0)noteLines.push(`⚠️ Short by ${Math.abs(surplus)}.`);else noteLines.push(`✔ Available machines exactly match.`);}
  document.getElementById('maNoteRow').innerHTML=noteLines.join('<br>');
}

// =================== EXCEL EXPORT ===================
// Production Results sheet shows Method 1 ONLY. All cells get borders + autofit columns.
// A dedicated "Formula Reference" sheet lists every formula used across the app.
// Filename = Knit_Production_<FABRIC>_<timestamp>.xlsx
function exportProdExcel(){
  if(!window.lastProdData){alert("Please calculate production first.");return;}
  if(typeof XLSX==='undefined'){alert("Excel library is loading, please try again.");return;}
  const d=window.lastProdData;
  const K=0.0000946;
  const feederCalc=(typeof d.feederCalc==='number')?d.feederCalc:d.feeder;
  try{
    const wb=XLSX.utils.book_new();

    // Default thin border applied to every styled cell automatically via sc()
    const cellBorder={
      top:{style:'thin',color:{rgb:'B0BEC5'}},
      bottom:{style:'thin',color:{rgb:'B0BEC5'}},
      left:{style:'thin',color:{rgb:'B0BEC5'}},
      right:{style:'thin',color:{rgb:'B0BEC5'}}
    };
    function sc(ws,addr,v,s){
      if(!ws[addr])ws[addr]={};
      ws[addr].v=v;
      const style=s||{};
      ws[addr].s={...style,border:style.border||cellBorder};
      if(typeof v==='number')ws[addr].t='n';else ws[addr].t='s';
    }
    // Auto-fit column widths based on the longest visible value in each column
    function autofitCols(ws,numCols,startRow,endRow){
      const widths=[];
      for(let c=0;c<numCols;c++){
        let maxLen=8;
        for(let r=startRow;r<=endRow;r++){
          const cell=ws[XLSX.utils.encode_cell({c,r})];
          if(cell&&cell.v!==undefined&&cell.v!==null){
            const len=String(cell.v).length;
            if(len>maxLen)maxLen=len;
          }
        }
        widths.push({wch:Math.min(maxLen+3,48)});
      }
      ws['!cols']=widths;
    }

    const sDark={fill:{fgColor:{rgb:'0A2540'}},font:{bold:true,color:{rgb:'FFFFFF'},sz:11},alignment:{horizontal:'center',vertical:'center',wrapText:true}};
    const sTeal={fill:{fgColor:{rgb:'0EA5E9'}},font:{bold:true,color:{rgb:'FFFFFF'},sz:10},alignment:{horizontal:'center',vertical:'center'}};
    const sGreen={fill:{fgColor:{rgb:'0D9488'}},font:{bold:true,color:{rgb:'FFFFFF'},sz:10},alignment:{horizontal:'center',vertical:'center'}};
    const sPurple={fill:{fgColor:{rgb:'7C3AED'}},font:{bold:true,color:{rgb:'FFFFFF'},sz:10},alignment:{horizontal:'center',vertical:'center'}};
    const sAmber={fill:{fgColor:{rgb:'F59E0B'}},font:{bold:true,color:{rgb:'FFFFFF'},sz:10},alignment:{horizontal:'center',vertical:'center'}};
    const sLight={fill:{fgColor:{rgb:'E0F2FE'}},font:{bold:false,color:{rgb:'0A2540'},sz:10},alignment:{horizontal:'left',vertical:'center'}};
    const sVal={fill:{fgColor:{rgb:'FFFFFF'}},font:{bold:false,color:{rgb:'0A2540'},sz:10,name:'Courier New'},alignment:{horizontal:'right',vertical:'center'},numFmt:'0.00'};
    const sValBold={fill:{fgColor:{rgb:'DCFCE7'}},font:{bold:true,color:{rgb:'0D9488'},sz:11,name:'Courier New'},alignment:{horizontal:'right',vertical:'center'},numFmt:'0.00'};
    const sValGreen={fill:{fgColor:{rgb:'F0FDF4'}},font:{bold:true,color:{rgb:'0D9488'},sz:10,name:'Courier New'},alignment:{horizontal:'right',vertical:'center'},numFmt:'0.0000'};
    const sValBlue={fill:{fgColor:{rgb:'EFF6FF'}},font:{bold:false,color:{rgb:'1D4ED8'},sz:10,name:'Courier New'},alignment:{horizontal:'right',vertical:'center'},numFmt:'0.0000'};
    const sTitle={font:{bold:true,color:{rgb:'0A2540'},sz:16},alignment:{horizontal:'left',vertical:'center'}};
    const sSubtitle={font:{bold:false,color:{rgb:'0369A1'},sz:10},alignment:{horizontal:'left',vertical:'center'}};
    const sSectionHdr={fill:{fgColor:{rgb:'F0F9FF'}},font:{bold:true,color:{rgb:'0369A1'},sz:10},alignment:{horizontal:'left',vertical:'center'}};
    const sTotalRow={fill:{fgColor:{rgb:'0F172A'}},font:{bold:true,color:{rgb:'FFFFFF'},sz:11,name:'Courier New'},alignment:{horizontal:'right',vertical:'center'},numFmt:'0.0000'};
    const sTotalLabel={fill:{fgColor:{rgb:'0F172A'}},font:{bold:true,color:{rgb:'FFFFFF'},sz:11},alignment:{horizontal:'left',vertical:'center'}};

    // ═══════════ SHEET 1 — PRODUCTION RESULTS (METHOD 1 ONLY) ═══════════
    const ws1={};
    let r=0;
    function addr(c,row){return XLSX.utils.encode_cell({c,r:row});}
    sc(ws1,addr(0,0),'KNIT FABRIC PRODUCTION REPORT',sTitle);
    sc(ws1,addr(0,1),'Generated: '+new Date().toLocaleString(),sSubtitle);
    sc(ws1,addr(6,1),'Fabric: '+d.fabricKey.toUpperCase(),sSubtitle);
    r=3;
    ['Diameter (in)','Gauge (GG)','Feeder','RPM','Hours/Shift','Needle Count','Fabric Type'].forEach((h,i)=>{sc(ws1,XLSX.utils.encode_cell({c:i,r}),h,sDark);});
    r=4;
    [d.dia,d.gauge,d.feeder,d.rpm,d.hour,d.needle,d.fabricKey.toUpperCase()].forEach((v,i)=>{sc(ws1,XLSX.utils.encode_cell({c:i,r}),v,i<6?{...sVal,numFmt:'0.##'}:sLight);});
    if(feederCalc!==d.feeder){r=5;sc(ws1,addr(0,r),'Calc Feeder (×2 Interlock) = '+d.feeder+' × 2 = '+feederCalc,sSubtitle);}
    r+=2;
    sc(ws1,XLSX.utils.encode_cell({c:0,r}),'METHOD 1 — ORIGINAL FORMULA  (0.0000946 × Dia × Gauge × Feeder × RPM × SL / Count × Hours)',sSectionHdr);
    ws1['!merges']=[{s:{c:0,r},e:{c:4,r}}];
    r++;
    ['Yarn','Count (Ne)','SL (mm)','Output @ 85% (kg)','Output @ 100% (kg)'].forEach((h,i)=>{sc(ws1,XLSX.utils.encode_cell({c:i,r}),h,i===3?sGreen:i===4?sTeal:sDark);});
    let tot85=0,tot100=0;
    d.yarns.forEach(y=>{
      r++;
      const r85=K*d.dia*d.gauge*feederCalc*d.rpm*y.sl/y.count*d.hour;
      const r100=r85/85*100;
      tot85+=r85;tot100+=r100;
      sc(ws1,XLSX.utils.encode_cell({c:0,r}),y.name,sLight);
      sc(ws1,XLSX.utils.encode_cell({c:1,r}),+y.count.toFixed(4),sVal);
      sc(ws1,XLSX.utils.encode_cell({c:2,r}),+y.sl.toFixed(4),sVal);
      sc(ws1,XLSX.utils.encode_cell({c:3,r}),+r85.toFixed(4),sValGreen);
      sc(ws1,XLSX.utils.encode_cell({c:4,r}),+r100.toFixed(4),sValBlue);
    });
    r++;
    sc(ws1,XLSX.utils.encode_cell({c:0,r}),'TOTAL',sTotalLabel);
    sc(ws1,XLSX.utils.encode_cell({c:1,r}),'',sTotalRow);
    sc(ws1,XLSX.utils.encode_cell({c:2,r}),'',sTotalRow);
    sc(ws1,XLSX.utils.encode_cell({c:3,r}),+tot85.toFixed(4),sTotalRow);
    sc(ws1,XLSX.utils.encode_cell({c:4,r}),+tot100.toFixed(4),sTotalRow);
    const ws1LastRow=r;
    ws1['!ref']=XLSX.utils.encode_range({s:{c:0,r:0},e:{c:6,r:ws1LastRow}});
    autofitCols(ws1,7,0,ws1LastRow);
    XLSX.utils.book_append_sheet(wb,ws1,'Production Results');

    // ═══════════ SHEET 2 — PRODUCTION TIMELINE ═══════════
    const tlPerHour=parseFloat(document.getElementById('tl_perHour').value);
    const tlTarget=parseFloat(document.getElementById('tl_target').value);
    const tlHPD=parseFloat(document.getElementById('tl_hoursPerDay').value);
    const tlMachines=parseFloat(document.getElementById('tl_machines').value)||1;
    const tlEff=parseFloat(document.getElementById('tl_efficiency').value)||85;
    const tlStartDate=document.getElementById('tl_startDate').value;
    if(!isNaN(tlPerHour)&&tlPerHour>0&&!isNaN(tlTarget)&&tlTarget>0&&!isNaN(tlHPD)&&tlHPD>0){
      const ws2={};const effF=tlEff/100;const dailyOut=tlPerHour*tlHPD*tlMachines*effF;const exactD=tlTarget/dailyOut;const daysN=Math.ceil(exactD);const totalOut=dailyOut*daysN;
      r=0;sc(ws2,XLSX.utils.encode_cell({c:0,r}),'PRODUCTION TIMELINE',sTitle);
      r=1;sc(ws2,XLSX.utils.encode_cell({c:0,r}),'Prod/Hour @ 100%',sDark);sc(ws2,XLSX.utils.encode_cell({c:1,r}),+tlPerHour.toFixed(4),sVal);sc(ws2,XLSX.utils.encode_cell({c:2,r}),'Target (kg)',sDark);sc(ws2,XLSX.utils.encode_cell({c:3,r}),+tlTarget.toFixed(2),sValBold);sc(ws2,XLSX.utils.encode_cell({c:4,r}),'Hours/Day',sDark);sc(ws2,XLSX.utils.encode_cell({c:5,r}),+tlHPD.toFixed(1),sVal);
      r=2;sc(ws2,XLSX.utils.encode_cell({c:0,r}),'Machines',sDark);sc(ws2,XLSX.utils.encode_cell({c:1,r}),tlMachines,sVal);sc(ws2,XLSX.utils.encode_cell({c:2,r}),'Efficiency (%)',sDark);sc(ws2,XLSX.utils.encode_cell({c:3,r}),tlEff,sVal);sc(ws2,XLSX.utils.encode_cell({c:4,r}),'Daily Output (kg)',sDark);sc(ws2,XLSX.utils.encode_cell({c:5,r}),+dailyOut.toFixed(4),sValBold);
      r=3;sc(ws2,XLSX.utils.encode_cell({c:0,r}),'Days Needed',sDark);sc(ws2,XLSX.utils.encode_cell({c:1,r}),daysN,sValBold);sc(ws2,XLSX.utils.encode_cell({c:2,r}),'Exact Days',sDark);sc(ws2,XLSX.utils.encode_cell({c:3,r}),+exactD.toFixed(4),sVal);sc(ws2,XLSX.utils.encode_cell({c:4,r}),'Total Output (kg)',sDark);sc(ws2,XLSX.utils.encode_cell({c:5,r}),+totalOut.toFixed(4),sValBold);
      r=5;['Day','Date','Prod/Day (kg)','Cumulative (kg)','Remaining (kg)','Progress %','Status'].forEach((h,i)=>{sc(ws2,XLSX.utils.encode_cell({c:i,r}),h,sPurple);});
      let cumulative=0;let startDateObj2=tlStartDate?new Date(tlStartDate+'T00:00:00'):null;
      for(let day=1;day<=daysN;day++){
        r++;
        const isLast=day===daysN;const remaining=tlTarget-cumulative;const todayProd=isLast?Math.min(dailyOut,remaining):dailyOut;cumulative+=todayProd;const pct=Math.min((cumulative/tlTarget)*100,100);const stillRem=Math.max(tlTarget-cumulative,0);
        let dateStr='—';
        if(startDateObj2){const dd=new Date(startDateObj2);dd.setDate(dd.getDate()+day-1);dateStr=dd.toLocaleDateString('en-US',{month:'short',day:'numeric',year:'numeric'});}
        const sRow=isLast?{fill:{fgColor:{rgb:'DCFCE7'}},font:{bold:true,color:{rgb:'166534'},sz:10},alignment:{horizontal:'right',vertical:'center'},numFmt:'0.00'}:sVal;
        sc(ws2,XLSX.utils.encode_cell({c:0,r}),day,{...sRow,numFmt:'0'});
        sc(ws2,XLSX.utils.encode_cell({c:1,r}),dateStr,{...sRow,alignment:{horizontal:'left'},numFmt:'@'});
        sc(ws2,XLSX.utils.encode_cell({c:2,r}),+todayProd.toFixed(4),sRow);
        sc(ws2,XLSX.utils.encode_cell({c:3,r}),+cumulative.toFixed(4),isLast?sValBold:sValBlue);
        sc(ws2,XLSX.utils.encode_cell({c:4,r}),+stillRem.toFixed(4),sRow);
        sc(ws2,XLSX.utils.encode_cell({c:5,r}),+pct.toFixed(2),sRow);
        sc(ws2,XLSX.utils.encode_cell({c:6,r}),isLast?(pct>=100?'Target Met':'Partial Day'):'Running',isLast?sValBold:sLight);
      }
      r++;
      ['TOTAL','',(+dailyOut.toFixed(4)),(+totalOut.toFixed(4)),(+(Math.max(totalOut-tlTarget,0)).toFixed(4)),'100.00',totalOut>=tlTarget?'MET':'SHORT'].forEach((v,i)=>{sc(ws2,XLSX.utils.encode_cell({c:i,r}),v,i===0||i===6?sTotalLabel:sTotalRow);});
      const ws2LastRow=r;
      ws2['!ref']=XLSX.utils.encode_range({s:{c:0,r:0},e:{c:6,r:ws2LastRow}});
      autofitCols(ws2,7,0,ws2LastRow);
      XLSX.utils.book_append_sheet(wb,ws2,'Production Timeline');
    }

    // ═══════════ SHEET 3 — MACHINE ALLOCATION ═══════════
    const maTarget=parseFloat(document.getElementById('ma_target').value);
    const maEff=parseFloat(document.getElementById('ma_efficiency').value);
    const maPerMachine=parseFloat(document.getElementById('ma_perMachine').value);
    const maAvailable=parseFloat(document.getElementById('ma_available').value)||0;
    if(!isNaN(maTarget)&&maTarget>0&&!isNaN(maEff)&&maEff>0&&!isNaN(maPerMachine)&&maPerMachine>0){
      const ws3={};const effOut=maPerMachine*(maEff/100);const machN=Math.ceil(maTarget/effOut);const totalMaOut=machN*effOut;const surp=maAvailable-machN;
      r=0;sc(ws3,XLSX.utils.encode_cell({c:0,r}),'MACHINE ALLOCATION',sTitle);
      r=1;sc(ws3,XLSX.utils.encode_cell({c:0,r}),'Target (kg)',sDark);sc(ws3,XLSX.utils.encode_cell({c:1,r}),+maTarget.toFixed(2),sValBold);sc(ws3,XLSX.utils.encode_cell({c:2,r}),'Efficiency (%)',sDark);sc(ws3,XLSX.utils.encode_cell({c:3,r}),maEff,sVal);sc(ws3,XLSX.utils.encode_cell({c:4,r}),'Per Machine @100% (kg)',sDark);sc(ws3,XLSX.utils.encode_cell({c:5,r}),+maPerMachine.toFixed(4),sVal);
      r=2;sc(ws3,XLSX.utils.encode_cell({c:0,r}),'Eff. Output/Machine (kg)',sDark);sc(ws3,XLSX.utils.encode_cell({c:1,r}),+effOut.toFixed(4),sValBold);sc(ws3,XLSX.utils.encode_cell({c:2,r}),'Machines Needed',sDark);sc(ws3,XLSX.utils.encode_cell({c:3,r}),machN,sValBold);sc(ws3,XLSX.utils.encode_cell({c:4,r}),'Available',sDark);sc(ws3,XLSX.utils.encode_cell({c:5,r}),maAvailable>0?maAvailable:'—',sVal);
      r=4;['Machines','Eff. Output/Machine (kg)','Total Output (kg)','vs Target (kg)','% of Target','Status'].forEach((h,i)=>{sc(ws3,XLSX.utils.encode_cell({c:i,r}),h,sAmber);});
      const maxDisp=Math.min(machN+3,25);
      for(let m=1;m<=maxDisp;m++){
        r++;
        const tot=m*effOut;const diff=tot-maTarget;const pct=(tot/maTarget)*100;const isNeeded=m===machN;
        const rowStyle=isNeeded?{fill:{fgColor:{rgb:'DBEAFE'}},font:{bold:true,color:{rgb:'1E40AF'},sz:10,name:'Courier New'},alignment:{horizontal:'right',vertical:'center'},numFmt:'0.0000'}:sVal;
        sc(ws3,XLSX.utils.encode_cell({c:0,r}),m,{...rowStyle,numFmt:'0'});
        sc(ws3,XLSX.utils.encode_cell({c:1,r}),+effOut.toFixed(4),rowStyle);
        sc(ws3,XLSX.utils.encode_cell({c:2,r}),+tot.toFixed(4),rowStyle);
        sc(ws3,XLSX.utils.encode_cell({c:3,r}),+diff.toFixed(4),diff>=0?{...rowStyle,font:{...rowStyle.font,color:{rgb:'0D9488'}}}:{...rowStyle,font:{...rowStyle.font,color:{rgb:'DC2626'}}});
        sc(ws3,XLSX.utils.encode_cell({c:4,r}),+pct.toFixed(2),rowStyle);
        sc(ws3,XLSX.utils.encode_cell({c:5,r}),tot>=maTarget?'Meets Target':'Below',tot>=maTarget?{...rowStyle,font:{...rowStyle.font,color:{rgb:'0D9488'}}}:rowStyle);
      }
      const ws3LastRow=r;
      ws3['!ref']=XLSX.utils.encode_range({s:{c:0,r:0},e:{c:5,r:ws3LastRow}});
      autofitCols(ws3,6,0,ws3LastRow);
      XLSX.utils.book_append_sheet(wb,ws3,'Machine Allocation');
    }

    // ═══════════ SHEET 4 — FORMULA REFERENCE (ALL FORMULAS) ═══════════
    const ws4={};
    r=0;
    sc(ws4,XLSX.utils.encode_cell({c:0,r}),'KNITTING PRODUCTION — FORMULA REFERENCE',sTitle);
    r=1;sc(ws4,XLSX.utils.encode_cell({c:0,r}),'Generated: '+new Date().toLocaleString(),sSubtitle);
    r=3;
    ['#','Category','Formula Name','Formula','Notes'].forEach((h,i)=>{sc(ws4,XLSX.utils.encode_cell({c:i,r}),h,sDark);});
    const formulaRows=[
      ['1','Per-Hour Production','Per-Hour — Interlock','Feeder × Needle × 2 × RPM × SL × 60 / (840 × Count × 91 × 2.2046)','Interlock uses 2 needle beds'],
      ['2','Per-Hour Production','Per-Hour — All Fabrics','Feeder × Needle × RPM × SL × 60 × Hour × Eff / (10×2.54×36×840×Count×2.2046)','General single/double knit'],
      ['2A','Per-Hour Production','Per-Hour — Improvised','Feeder × Needle × RPM × SL × 60 × Hour × Eff / (1,693,344 × Count)','Constant = 10×2.54×36×840×2.2046'],
      ['3','Per-Hour Production','Method 2 (Calculator)','Per Hour = (RPM × Dia × Gauge × Feeder × SL / 0.000111) / Count ; Per Shift = Per Hour × 12','Used in Method 2 tab'],
      ['4','Needle-Based','Method 1 — Original (Calculator)','0.0000946 × Dia × Gauge × Feeder × RPM × SL / Count × Hour (@85%) ; @100% = ÷85×100','Used in Method 1 tab'],
      ['4A','Needle-Based','Method 3 — Original','Needle × Feeder × SL × RPM × Hour × 60 × 1.09 × 0.453 / (840 × Count × 1000) × Eff%','Used in Method 3 tab'],
      ['4B','Needle-Based','Method 3+ — Improvised','Needle × Feeder × SL × RPM × Hour × 29.6262 / (840 × Count × 1000) × Eff%','29.6262 = 60 × 1.09 × 0.453'],
      ['5','Needle Count','Standard','π × Dia × Gauge','Single Jersey / Rib / Interlock base'],
      ['6','Needle Count','1/1 Rib','2 × π × Dia × Gauge','Double bed — all needles active'],
      ['7','Needle Count','2/1 Rib','2 × π × Dia × Gauge × (2/3)','2 of every 3 needles active'],
      ['8','Counter Setting','Counter Target','Count × 1000 × Qty(kg) / (Needle × Feeder × SL × 0.00059)','Machine counter setting'],
      ['9','Conversion','Tube → Open Width','(Tube_cm × 2) / 2.54','Circular knit tube to flat width'],
      ['10','Conversion','Denier → Count (Ne)','Count = 5315 / Denier','Used for Lycra / Spandex yarn'],
      ['11','Feeder Auto-Fill','Single Jersey / Lycra SJ','Feeder = Dia × 3 (auto, editable)','Default Gauge = 24'],
      ['12','Feeder Auto-Fill','Rib (all variants)','Feeder = Dia × 2 (auto, editable)','Default Gauge = 18'],
      ['13','Feeder Auto-Fill','Interlock / Lycra Interlock','Feeder = Dia × 2 (auto, editable)','Default Gauge = 24; Calc uses Feeder × 2 internally'],
      ['14','Gauge Defaults','Fabric Gauge Defaults','Fleece = 20 | Single Jersey/Interlock = 24 | Rib = 18 | Terry = 20','Editable per fabric']
    ];
    formulaRows.forEach(row=>{
      r++;
      row.forEach((v,i)=>{
        let style;
        if(i===0)style={...sVal,alignment:{horizontal:'center',vertical:'center'}};
        else if(i===1)style=sTeal;
        else if(i===2)style=sLight;
        else if(i===3)style={...sVal,alignment:{horizontal:'left',vertical:'center'},font:{...sVal.font,color:{rgb:'0369A1'}}};
        else style={...sVal,alignment:{horizontal:'left',vertical:'center'},font:{...sVal.font,color:{rgb:'64748B'},sz:9}};
        sc(ws4,XLSX.utils.encode_cell({c:i,r}),v,style);
      });
    });
    const ws4LastRow=r;
    ws4['!ref']=XLSX.utils.encode_range({s:{c:0,r:0},e:{c:4,r:ws4LastRow}});
    autofitCols(ws4,5,0,ws4LastRow);
    XLSX.utils.book_append_sheet(wb,ws4,'Formula Reference');

    const fname='Knit_Production_'+d.fabricKey.toUpperCase()+'_'+getTimestamp()+'.xlsx';
    XLSX.writeFile(wb,fname);
  } catch(err){console.error('Excel export error:',err);alert('Export failed: '+err.message);}
}

// =================== PDF EXPORT — FORMAL PRODUCTION REPORT ===================
function exportProdPdf(){
  if(!window.lastProdData){alert("Please calculate production first.");return;}
  const d=window.lastProdData;
  const K=0.0000946;
  const feederCalc=(typeof d.feederCalc==='number')?d.feederCalc:d.feeder;
  const pdfFileName='Knit_Production_Report_'+d.fabricKey.toUpperCase()+'_'+getTimestamp();

  // Collect yarn data with all calculations
  const yarnData=d.yarns.map((y,i)=>{
    const m1_85=K*d.dia*d.gauge*feederCalc*d.rpm*y.sl/y.count*d.hour;
    const m1_100=m1_85/85*100;
    const m2_hr=((d.rpm*d.dia*d.gauge*feederCalc*y.sl)/0.000111)/y.count;
    const m2_shift=m2_hr*12;
    const m3p_100=(d.needle*feederCalc*y.sl*d.rpm*d.hour*29.6262)/(840*y.count*1000);
    const m3p_85=m3p_100*0.85;
    // Best estimate = average of M1 and M3+
    const best_100=(m1_100+m3p_100)/2;
    const best_85=(m1_85+m3p_85)/2;
    return {name:y.name,count:y.count,sl:y.sl,m1_85,m1_100,m2_hr,m2_shift,m3p_85,m3p_100,best_100,best_85};
  });

  const total_100=yarnData.reduce((a,y)=>a+y.m1_100,0);
  const total_85=yarnData.reduce((a,y)=>a+y.m1_85,0);
  const total_m3p_100=yarnData.reduce((a,y)=>a+y.m3p_100,0);
  const total_m3p_85=yarnData.reduce((a,y)=>a+y.m3p_85,0);

  // Timeline info
  const tlPerHour=parseFloat(document.getElementById('tl_perHour').value)||0;
  const tlTarget=parseFloat(document.getElementById('tl_target').value)||0;
  const tlHPD=parseFloat(document.getElementById('tl_hoursPerDay').value)||0;
  const tlMachines=parseFloat(document.getElementById('tl_machines').value)||1;
  const tlEff=parseFloat(document.getElementById('tl_efficiency').value)||85;
  const tlStartDate=document.getElementById('tl_startDate').value;
  let tlSection='';
  if(tlPerHour>0&&tlTarget>0&&tlHPD>0){
    const effF=tlEff/100;
    const dailyOut=tlPerHour*tlHPD*tlMachines*effF;
    const exactD=tlTarget/dailyOut;
    const daysN=Math.ceil(exactD);
    const totalOut=dailyOut*daysN;
    let finishStr='—';
    if(tlStartDate){
      const sd=new Date(tlStartDate+'T00:00:00');
      const fd=new Date(sd);fd.setDate(fd.getDate()+daysN-1);
      finishStr=fd.toLocaleDateString('en-US',{weekday:'long',year:'numeric',month:'long',day:'numeric'});
    }
    // Daily breakdown (up to 30 rows)
    let tlRows='';
    let cum=0;
    const sdObj=tlStartDate?new Date(tlStartDate+'T00:00:00'):null;
    const maxD=Math.min(daysN,30);
    for(let dd=1;dd<=maxD;dd++){
      const isLast=dd===daysN;
      const rem=tlTarget-cum;
      const prod=isLast?Math.min(dailyOut,rem):dailyOut;
      cum+=prod;
      const pct=Math.min((cum/tlTarget)*100,100);
      let dtStr='';
      if(sdObj){const dobj=new Date(sdObj);dobj.setDate(dobj.getDate()+dd-1);dtStr=dobj.toLocaleDateString('en-US',{month:'short',day:'numeric'});}
      const barW=Math.round(pct);
      tlRows+=`<tr class="${isLast?'last-row':''}">
        <td class="num">${dd}${isLast?' ✓':''}</td>
        <td>${dtStr||'—'}</td>
        <td class="num">${prod.toFixed(2)}</td>
        <td class="num strong-teal">${cum.toFixed(2)}</td>
        <td class="num">${Math.max(tlTarget-cum,0).toFixed(2)}</td>
        <td><div class="pbar-wrap"><div class="pbar-fill" style="width:${barW}%"></div><span class="pbar-lbl">${pct.toFixed(1)}%</span></div></td>
        <td class="num ${isLast?'status-done':'status-run'}">${isLast?(pct>=100?'Done':'Partial'):'Active'}</td>
      </tr>`;
    }
    if(daysN>30)tlRows+=`<tr><td colspan="7" style="text-align:center;color:#7c3aed;padding:6px;font-style:italic">… ${daysN-30} more days not shown</td></tr>`;

    tlSection=`
    <div class="section-break"></div>
    <div class="section-hdr purple">
      <div class="section-icon">📅</div>
      <div>
        <div class="section-title">Production Timeline</div>
        <div class="section-sub">Target fulfillment schedule — ${daysN} days needed</div>
      </div>
    </div>
    <div class="kpi-strip purple-strip">
      <div class="kpi-card kpi-purple">
        <div class="kpi-label">Days Required</div>
        <div class="kpi-value">${daysN}</div>
        <div class="kpi-unit">calendar days</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Target</div>
        <div class="kpi-value">${tlTarget.toLocaleString()}</div>
        <div class="kpi-unit">kg total</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Daily Output</div>
        <div class="kpi-value">${dailyOut.toFixed(1)}</div>
        <div class="kpi-unit">kg / day</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Machines</div>
        <div class="kpi-value">${tlMachines}</div>
        <div class="kpi-unit">× ${tlHPD}h / day</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Efficiency</div>
        <div class="kpi-value">${tlEff}%</div>
        <div class="kpi-unit">applied factor</div>
      </div>
      <div class="kpi-card kpi-green">
        <div class="kpi-label">Completion</div>
        <div class="kpi-value" style="font-size:11px;line-height:1.3">${finishStr||'Set start date'}</div>
        <div class="kpi-unit">estimated finish</div>
      </div>
    </div>
    <table class="data-table">
      <thead>
        <tr>
          <th class="th-num">Day</th>
          <th>Date</th>
          <th class="th-num">Prod/Day (kg)</th>
          <th class="th-num">Cumulative (kg)</th>
          <th class="th-num">Remaining (kg)</th>
          <th>Progress</th>
          <th class="th-num">Status</th>
        </tr>
      </thead>
      <tbody>${tlRows}</tbody>
      <tfoot>
        <tr>
          <td class="num" colspan="2">TOTAL — ${daysN} DAYS</td>
          <td class="num">${dailyOut.toFixed(2)} kg/day</td>
          <td class="num">${totalOut.toFixed(2)} kg</td>
          <td class="num">${Math.max(totalOut-tlTarget,0).toFixed(2)} surplus</td>
          <td colspan="2" class="num">${totalOut>=tlTarget?'TARGET MET':'SHORT'}</td>
        </tr>
      </tfoot>
    </table>`;
  }

  // Machine allocation section
  const maTarget=parseFloat(document.getElementById('ma_target').value)||0;
  const maEff=parseFloat(document.getElementById('ma_efficiency').value)||85;
  const maPerMachine=parseFloat(document.getElementById('ma_perMachine').value)||0;
  const maAvailable=parseFloat(document.getElementById('ma_available').value)||0;
  let maSection='';
  if(maTarget>0&&maEff>0&&maPerMachine>0){
    const effOut=maPerMachine*(maEff/100);
    const machN=Math.ceil(maTarget/effOut);
    const totalMaOut=machN*effOut;
    const surplus=maAvailable-machN;
    let maRows='';
    const maxM=Math.min(machN+3,15);
    for(let m=1;m<=maxM;m++){
      const tot=m*effOut;
      const diff=tot-maTarget;
      const pct=(tot/maTarget)*100;
      const isNeed=m===machN;
      maRows+=`<tr class="${isNeed?'highlight-row':''}">
        <td class="num">${m}${isNeed?' ←':''}</td>
        <td class="num">${effOut.toFixed(2)}</td>
        <td class="num">${tot.toFixed(2)}</td>
        <td class="num ${diff>=0?'strong-green':'strong-red'}">${diff>=0?'+':''}${diff.toFixed(2)} (${pct.toFixed(1)}%)</td>
        <td class="num ${tot>=maTarget?'status-done':'status-run'}">${tot>=maTarget?'Meets Target':'Below Target'}</td>
      </tr>`;
    }
    maSection=`
    <div class="section-break"></div>
    <div class="section-hdr amber">
      <div class="section-icon">🏭</div>
      <div>
        <div class="section-title">Machine Allocation</div>
        <div class="section-sub">Resource planning at ${maEff}% efficiency</div>
      </div>
    </div>
    <div class="kpi-strip amber-strip">
      <div class="kpi-card kpi-amber">
        <div class="kpi-label">Machines Needed</div>
        <div class="kpi-value">${machN}</div>
        <div class="kpi-unit">to meet target</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Target</div>
        <div class="kpi-value">${maTarget.toLocaleString()}</div>
        <div class="kpi-unit">kg required</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Eff. Output/Machine</div>
        <div class="kpi-value">${effOut.toFixed(2)}</div>
        <div class="kpi-unit">kg @ ${maEff}%</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Total Output</div>
        <div class="kpi-value">${totalMaOut.toFixed(2)}</div>
        <div class="kpi-unit">kg all machines</div>
      </div>
      <div class="kpi-card ${surplus>=0?'kpi-green':'kpi-red'}">
        <div class="kpi-label">${surplus>=0?'Surplus':'Deficit'}</div>
        <div class="kpi-value">${Math.abs(surplus)}</div>
        <div class="kpi-unit">machines ${surplus>=0?'free':'short'}</div>
      </div>
    </div>
    <table class="data-table">
      <thead>
        <tr>
          <th class="th-num">No. Machines</th>
          <th class="th-num">Eff. Output/Machine (kg)</th>
          <th class="th-num">Total Output (kg)</th>
          <th class="th-num">vs Target (kg)</th>
          <th class="th-num">Status</th>
        </tr>
      </thead>
      <tbody>${maRows}</tbody>
      <tfoot>
        <tr>
          <td class="num">Needed: ${machN}</td>
          <td class="num">${effOut.toFixed(2)}</td>
          <td class="num">${totalMaOut.toFixed(2)} kg</td>
          <td class="num ${totalMaOut>=maTarget?'strong-green':'strong-red'}">${totalMaOut>=maTarget?'TARGET MET':'SHORT'}</td>
          <td class="num">@ ${maEff}% Efficiency</td>
        </tr>
      </tfoot>
    </table>`;
  }

  // Yarn production rows
  const yarnRows=yarnData.map(y=>`
    <tr>
      <td class="yarn-name"><span class="ybadge">${y.name}</span></td>
      <td class="num">${y.count.toFixed(2)}</td>
      <td class="num">${y.sl.toFixed(2)}</td>
      <td class="num strong-teal">${y.m2_hr.toFixed(3)}</td>
      <td class="num">${(y.m2_hr*d.hour).toFixed(3)}</td>
      <td class="num prod-100">${y.m1_100.toFixed(3)}</td>
      <td class="num prod-85">${y.m1_85.toFixed(3)}</td>
    </tr>`).join('');

  const html=`<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>${pdfFileName}</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;800&family=JetBrains+Mono:wght@400;600&display=swap');
  *{margin:0;padding:0;box-sizing:border-box}
  body{font-family:'Inter',Arial,sans-serif;background:#fff;color:#0a2540;font-size:10px;-webkit-print-color-adjust:exact;print-color-adjust:exact}

  /* ── DOCUMENT HEADER ── */
  .doc-header{
    background:linear-gradient(135deg,#0a2540 0%,#0e3460 60%,#1a4a7a 100%);
    padding:20px 28px 16px;
    display:flex;align-items:flex-start;justify-content:space-between;
    border-bottom:4px solid #0ea5e9;
  }
  .doc-logo{display:flex;align-items:center;gap:12px}
  .doc-logo-icon{
    width:48px;height:48px;background:linear-gradient(135deg,#0ea5e9,#38bdf8);
    border-radius:10px;display:flex;align-items:center;justify-content:center;
    font-size:24px;box-shadow:0 0 20px rgba(14,165,233,.5);flex-shrink:0
  }
  .doc-title{color:#fff;font-size:17px;font-weight:800;letter-spacing:.5px;text-transform:uppercase;line-height:1.2}
  .doc-subtitle{color:rgba(14,165,233,.8);font-size:9px;margin-top:3px;letter-spacing:.3px}
  .doc-meta{text-align:right}
  .doc-meta-date{color:rgba(255,255,255,.6);font-size:9px;margin-bottom:4px}
  .doc-meta-badge{
    display:inline-block;background:rgba(14,165,233,.2);border:1px solid rgba(14,165,233,.4);
    color:#7dd3fc;padding:3px 10px;border-radius:20px;font-size:9px;font-weight:700;letter-spacing:.4px
  }

  /* ── MACHINE PARAMS STRIP ── */
  .params-strip{
    background:linear-gradient(90deg,#f0f9ff,#e0f2fe);
    border-bottom:2px solid #bae6fd;
    padding:10px 28px;
    display:flex;gap:0;flex-wrap:wrap;
  }
  .param-item{
    flex:1;min-width:90px;padding:6px 12px;
    border-right:1px solid #bae6fd;
  }
  .param-item:last-child{border-right:none}
  .param-lbl{font-size:8px;font-weight:700;color:#0369a1;text-transform:uppercase;letter-spacing:.5px;margin-bottom:2px}
  .param-val{font-family:'JetBrains Mono',monospace;font-size:14px;font-weight:700;color:#0a2540}
  .param-unit{font-size:7.5px;color:#64a5d0;margin-top:1px}
  .param-needle{background:linear-gradient(135deg,#0a2540,#0e3460)}
  .param-needle .param-lbl{color:rgba(14,165,233,.8)}
  .param-needle .param-val{color:#38bdf8}
  .param-needle .param-unit{color:rgba(255,255,255,.4)}

  /* ── CONTENT AREA ── */
  .content{padding:16px 28px 28px}

  /* ── SECTION HEADERS ── */
  .section-hdr{
    display:flex;align-items:center;gap:12px;
    padding:10px 16px;border-radius:8px 8px 0 0;
    margin-top:16px;margin-bottom:0;
  }
  .section-hdr.teal{background:linear-gradient(90deg,#0a2540,#0e3460);border-bottom:3px solid #0ea5e9}
  .section-hdr.purple{background:linear-gradient(90deg,#3b0764,#4c1d95);border-bottom:3px solid #7c3aed}
  .section-hdr.amber{background:linear-gradient(90deg,#451a03,#78350f);border-bottom:3px solid #f59e0b}
  .section-hdr.green{background:linear-gradient(90deg,#022c22,#064e3b);border-bottom:3px solid #0d9488}
  .section-icon{font-size:22px;flex-shrink:0}
  .section-title{font-size:12px;font-weight:800;color:#fff;text-transform:uppercase;letter-spacing:.5px}
  .section-sub{font-size:8.5px;color:rgba(255,255,255,.6);margin-top:2px}
  .section-break{margin-top:8px}

  /* ── KPI STRIPS ── */
  .kpi-strip{
    display:flex;gap:0;background:#f8fafc;
    border:1px solid #e2e8f0;border-top:none;
    border-radius:0 0 0 0;
    margin-bottom:0;flex-wrap:wrap;
  }
  .teal-strip{background:linear-gradient(90deg,#f0f9ff,#e7f5fd)}
  .purple-strip{background:linear-gradient(90deg,#faf5ff,#f3e8ff)}
  .amber-strip{background:linear-gradient(90deg,#fffbeb,#fef3c7)}
  .kpi-card{
    flex:1;min-width:90px;padding:10px 14px;
    border-right:1px solid #e2e8f0;
  }
  .kpi-card:last-child{border-right:none}
  .kpi-label{font-size:7.5px;font-weight:700;color:#64748b;text-transform:uppercase;letter-spacing:.5px;margin-bottom:3px}
  .kpi-value{font-family:'JetBrains Mono',monospace;font-size:18px;font-weight:700;color:#0a2540;line-height:1}
  .kpi-unit{font-size:8px;color:#94a3b8;margin-top:2px}
  .kpi-purple .kpi-value{color:#7c3aed}
  .kpi-purple{background:linear-gradient(135deg,#ede9fe,#f5f3ff)}
  .kpi-green .kpi-value{color:#0d9488}
  .kpi-green{background:linear-gradient(135deg,#d1fae5,#f0fdf4)}
  .kpi-amber .kpi-value{color:#b45309}
  .kpi-amber{background:linear-gradient(135deg,#fef3c7,#fffbeb)}
  .kpi-red .kpi-value{color:#dc2626}
  .kpi-red{background:linear-gradient(135deg,#fee2e2,#fef2f2)}
  .kpi-ink .kpi-value{color:#fff}
  .kpi-ink .kpi-label{color:rgba(255,255,255,.6)}
  .kpi-ink .kpi-unit{color:rgba(255,255,255,.4)}
  .kpi-ink{background:linear-gradient(135deg,#0a2540,#0e3460)}

  /* ── OUTPUT HEADLINE ── */
  .output-headline{
    background:linear-gradient(135deg,#0a2540 0%,#0e3460 50%,#1a4a7a 100%);
    border-radius:0;
    padding:14px 20px;
    display:flex;gap:0;
    border:none;border-top:none;
  }
  .ohl-item{flex:1;text-align:center;border-right:1px solid rgba(255,255,255,.1);padding:0 16px}
  .ohl-item:last-child{border-right:none}
  .ohl-eff{font-size:8px;font-weight:700;letter-spacing:.5px;text-transform:uppercase;margin-bottom:4px}
  .ohl-eff.e100{color:#38bdf8}
  .ohl-eff.e85{color:#0d9488}
  .ohl-val{font-family:'JetBrains Mono',monospace;font-size:26px;font-weight:700;line-height:1}
  .ohl-val.v100{color:#7dd3fc}
  .ohl-val.v85{color:#5eead4}
  .ohl-unit{font-size:8.5px;color:rgba(255,255,255,.4);margin-top:2px}
  .ohl-divider{width:1px;background:rgba(255,255,255,.15);margin:0 4px;align-self:stretch}

  /* ── MAIN DATA TABLE ── */
  .data-table{
    width:100%;border-collapse:collapse;font-size:10px;
    border:1px solid #e2e8f0;
    border-top:none;
  }
  .data-table thead th{
    background:linear-gradient(90deg,#1e293b,#334155);
    color:rgba(255,255,255,.85);
    padding:7px 10px;text-align:left;
    font-size:8.5px;font-weight:700;text-transform:uppercase;letter-spacing:.4px;
  }
  .th-num{text-align:right!important}
  .data-table tbody tr:nth-child(even){background:#f8fafc}
  .data-table tbody tr:hover{background:#f0f9ff}
  .data-table td{padding:6px 10px;border-bottom:1px solid #e9edf2}
  .data-table tfoot td{
    background:linear-gradient(90deg,#0a2540,#0e3460);
    color:#fff;font-weight:700;
    padding:8px 10px;font-family:'JetBrains Mono',monospace;
  }
  .highlight-row{background:#dbeafe!important;font-weight:700}
  .last-row td{background:#dcfce7!important;font-weight:700;color:#166534}

  /* YARN PRODUCTION TABLE SPECIFICS */
  .yarn-name{font-weight:700;font-size:10px}
  .ybadge{
    display:inline-block;padding:2px 8px;border-radius:20px;
    background:#e0f2fe;color:#0369a1;font-size:9px;font-weight:700
  }
  td.num{text-align:right;font-family:'JetBrains Mono',monospace}
  td.prod-100{
    text-align:right;font-family:'JetBrains Mono',monospace;
    font-weight:700;color:#0284c7;background:#eff6ff!important
  }
  td.prod-85{
    text-align:right;font-family:'JetBrains Mono',monospace;
    font-weight:700;color:#0d9488;background:#f0fdfa!important
  }
  .strong-teal{color:#0d9488;font-weight:700}
  .strong-green{color:#16a34a;font-weight:700}
  .strong-red{color:#dc2626;font-weight:700}

  /* PROGRESS BAR */
  .pbar-wrap{display:flex;align-items:center;gap:5px;min-width:80px}
  .pbar-fill{height:7px;background:linear-gradient(90deg,#7c3aed,#a855f7);border-radius:4px;min-width:2px}
  .pbar-lbl{font-size:9px;color:#7c3aed;font-weight:600;white-space:nowrap}

  /* STATUS BADGES */
  .status-done{color:#16a34a;font-weight:700}
  .status-run{color:#0284c7}

  /* ── FORMULA BOX ── */
  .formula-section{
    margin-top:14px;
    background:#f8fafc;border:1px solid #e2e8f0;border-left:4px solid #0ea5e9;
    border-radius:6px;padding:12px 16px;
  }
  .formula-title{font-size:9px;font-weight:700;color:#0369a1;text-transform:uppercase;letter-spacing:.5px;margin-bottom:8px}
  .formula-grid{display:grid;grid-template-columns:1fr 1fr;gap:8px}
  .formula-item{background:#fff;border:1px solid #e2e8f0;border-radius:5px;padding:8px 10px}
  .fml-name{font-size:8.5px;font-weight:700;color:#0a2540;margin-bottom:3px}
  .fml-expr{font-family:'JetBrains Mono',monospace;font-size:8px;color:#0369a1;line-height:1.6}

  /* ── FOOTER ── */
  .doc-footer{
    border-top:2px solid #e2e8f0;
    padding:10px 28px;
    display:flex;justify-content:space-between;align-items:center;
    background:#f8fafc;margin-top:20px;
  }
  .footer-left{font-size:8px;color:#94a3b8}
  .footer-right{font-size:8px;color:#94a3b8;text-align:right}
  .confidential{
    display:inline-block;border:1px solid #94a3b8;color:#94a3b8;
    padding:2px 8px;border-radius:3px;font-size:7.5px;font-weight:700;
    letter-spacing:.5px;text-transform:uppercase;margin-top:3px
  }

  @media print{
    @page{size:A4;margin:8mm}
    body{font-size:9.5px}
    .doc-header{padding:14px 20px 12px}
    .content{padding:10px 20px 20px}
    .params-strip{padding:8px 20px}
    .section-break{page-break-inside:avoid}
  }
</style>
</head>
<body>

<!-- ═══════════════ DOCUMENT HEADER ═══════════════ -->
<div class="doc-header">
  <div class="doc-logo">
    <div class="doc-logo-icon">🧵</div>
    <div>
      <div class="doc-title">Knit Fabric Production Report</div>
      <div class="doc-subtitle">Fabric: <strong>${d.fabricKey.toUpperCase()}</strong> &nbsp;|&nbsp; Needles: ${d.needle.toLocaleString()} &nbsp;|&nbsp; All production figures in kilograms (kg)${feederCalc!==d.feeder?` &nbsp;|&nbsp; Calc Feeder = ${d.feeder} × 2 = ${feederCalc}`:''}</div>
    </div>
  </div>
  <div class="doc-meta">
    <div class="doc-meta-date">Generated: ${new Date().toLocaleString('en-US',{weekday:'short',year:'numeric',month:'short',day:'numeric',hour:'2-digit',minute:'2-digit'})}</div>
    <div class="doc-meta-badge">PRODUCTION REPORT</div>
  </div>
</div>

<!-- ═══════════════ MACHINE PARAMETERS STRIP ═══════════════ -->
<div class="params-strip">
  <div class="param-item">
    <div class="param-lbl">Diameter</div>
    <div class="param-val">${d.dia}"</div>
    <div class="param-unit">inches</div>
  </div>
  <div class="param-item">
    <div class="param-lbl">Gauge</div>
    <div class="param-val">${d.gauge}</div>
    <div class="param-unit">GG</div>
  </div>
  <div class="param-item">
    <div class="param-lbl">Feeder</div>
    <div class="param-val">${d.feeder}</div>
    <div class="param-unit">${feederCalc!==d.feeder?`calc uses ×2 = ${feederCalc}`:'feeders'}</div>
  </div>
  <div class="param-item">
    <div class="param-lbl">RPM</div>
    <div class="param-val">${d.rpm}</div>
    <div class="param-unit">rev/min</div>
  </div>
  <div class="param-item">
    <div class="param-lbl">Hours / Shift</div>
    <div class="param-val">${d.hour}</div>
    <div class="param-unit">hours</div>
  </div>
  <div class="param-item param-needle">
    <div class="param-lbl">Needle Count</div>
    <div class="param-val">${d.needle.toLocaleString()}</div>
    <div class="param-unit">π × ${d.dia} × ${d.gauge}</div>
  </div>
</div>

<!-- ═══════════════ CONTENT ═══════════════ -->
<div class="content">

  <!-- ── PRODUCTION OUTPUT SECTION ── -->
  <div class="section-hdr teal" style="margin-top:0">
    <div class="section-icon">📊</div>
    <div>
      <div class="section-title">Production Output per Shift</div>
      <div class="section-sub">Per-yarn breakdown at 100% and 85% machine efficiency — total of all yarns combined</div>
    </div>
  </div>

  <!-- BIG OUTPUT NUMBERS -->
  <div class="output-headline">
    <div class="ohl-item">
      <div class="ohl-eff e100">◈ 100% Efficiency (Theoretical Max)</div>
      <div class="ohl-val v100">${total_100.toFixed(3)} <span style="font-size:14px">kg</span></div>
      <div class="ohl-unit">per ${d.hour}-hour shift — all yarns combined</div>
    </div>
    <div class="ohl-divider"></div>
    <div class="ohl-item">
      <div class="ohl-eff e85">◈ 85% Efficiency (Working Target)</div>
      <div class="ohl-val v85">${total_85.toFixed(3)} <span style="font-size:14px">kg</span></div>
      <div class="ohl-unit">per ${d.hour}-hour shift — all yarns combined</div>
    </div>
  </div>

  <!-- KPI CARDS -->
  <div class="kpi-strip teal-strip" style="border-top:1px solid #bae6fd">
    <div class="kpi-card kpi-ink">
      <div class="kpi-label">Per Hour @ 100%</div>
      <div class="kpi-value">${(total_100/d.hour).toFixed(3)}</div>
      <div class="kpi-unit">kg / hour</div>
    </div>
    <div class="kpi-card kpi-ink">
      <div class="kpi-label">Per Hour @ 85%</div>
      <div class="kpi-value">${(total_85/d.hour).toFixed(3)}</div>
      <div class="kpi-unit">kg / hour</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Total @ 100%</div>
      <div class="kpi-value" style="color:#0284c7">${total_100.toFixed(3)}</div>
      <div class="kpi-unit">kg / ${d.hour}h shift</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Total @ 85%</div>
      <div class="kpi-value" style="color:#0d9488">${total_85.toFixed(3)}</div>
      <div class="kpi-unit">kg / ${d.hour}h shift</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Efficiency Loss</div>
      <div class="kpi-value" style="color:#b45309">${(total_100-total_85).toFixed(3)}</div>
      <div class="kpi-unit">kg foregone @ 85%</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Yarns in Fabric</div>
      <div class="kpi-value">${d.yarns.length}</div>
      <div class="kpi-unit">yarn feeds</div>
    </div>
  </div>

  <!-- YARN-BY-YARN TABLE -->
  <table class="data-table">
    <thead>
      <tr>
        <th>Yarn</th>
        <th class="th-num">Count (Ne)</th>
        <th class="th-num">Stitch Length (mm)</th>
        <th class="th-num">Prod / Hour (kg)</th>
        <th class="th-num">Prod / ${d.hour}h Shift (kg)</th>
        <th class="th-num" style="background:#1e3a5f">OUTPUT @ 100%  (kg)</th>
        <th class="th-num" style="background:#134e4a">OUTPUT @ 85%  (kg)</th>
      </tr>
    </thead>
    <tbody>${yarnRows}</tbody>
    <tfoot>
      <tr>
        <td colspan="3">TOTAL — ALL YARNS</td>
        <td class="num">${(total_100/d.hour).toFixed(3)}</td>
        <td class="num">${total_100.toFixed(3)}</td>
        <td class="num" style="color:#7dd3fc">${total_100.toFixed(3)} kg</td>
        <td class="num" style="color:#5eead4">${total_85.toFixed(3)} kg</td>
      </tr>
    </tfoot>
  </table>

  <!-- FORMULA REFERENCE -->
  <div class="formula-section">
    <div class="formula-title">📐 Calculation Reference${feederCalc!==d.feeder?' — Interlock: Feeder used below = entered Feeder × 2':''}</div>
    <div class="formula-grid">
      <div class="formula-item">
        <div class="fml-name">Output @ 100%</div>
        <div class="fml-expr">0.0000946 × Dia × Gauge × Feeder × RPM × SL ÷ Count × Hours ÷ 0.85</div>
      </div>
      <div class="formula-item">
        <div class="fml-name">Output @ 85%</div>
        <div class="fml-expr">0.0000946 × Dia × Gauge × Feeder × RPM × SL ÷ Count × Hours</div>
      </div>
      <div class="formula-item">
        <div class="fml-name">Prod / Hour</div>
        <div class="fml-expr">(RPM × Dia × Gauge × Feeder × SL ÷ 0.000111) ÷ Count</div>
      </div>
      <div class="formula-item">
        <div class="fml-name">Needle Count</div>
        <div class="fml-expr">π × Diameter × Gauge = ${d.needle.toLocaleString()} needles</div>
      </div>
    </div>
  </div>

  ${tlSection}
  ${maSection}

</div><!-- /content -->

<!-- ═══════════════ FOOTER ═══════════════ -->
<div class="doc-footer">
  <div class="footer-left">
    <div><strong>Knit Fabric Production Calculator</strong> &nbsp;|&nbsp; Fabric: ${d.fabricKey.toUpperCase()} &nbsp;|&nbsp; Machine: ${d.dia}" Dia × ${d.gauge}GG × ${d.feeder} Feeders</div>
    <div style="margin-top:3px">Generated on ${new Date().toLocaleDateString('en-US',{weekday:'long',year:'numeric',month:'long',day:'numeric'})} at ${new Date().toLocaleTimeString()}</div>
  </div>
  <div class="footer-right">
    <div class="confidential">PRODUCTION DOCUMENT</div>
    <div style="margin-top:4px">All figures in kg &nbsp;|&nbsp; Needle Count: ${d.needle.toLocaleString()}</div>
  </div>
</div>

</body>
</html>`;

  const w=window.open('','_blank');
  w.document.write(html);
  w.document.close();
  try{w.document.title=pdfFileName;}catch(e){}
  setTimeout(()=>w.print(),600);
}

// =================== FORMULA REFERENCE PDF ===================
function exportFormulaPdf(){
  // Helper to render a proper stacked fraction (numerator / bar / denominator)
  function frac(num,den,note){
    return `<div class="frac-block">
      <div class="frac"><div class="frac-num">${num}</div><div class="frac-bar"></div><div class="frac-den">${den}</div></div>
      ${note?`<div class="frac-note">${note}</div>`:''}
    </div>`;
  }
  function simple(expr,note){
    return `<div class="simple-expr">${expr}${note?`<div class="frac-note">${note}</div>`:''}</div>`;
  }

  const fabricTag=(window.lastProdData&&window.lastProdData.fabricKey)?window.lastProdData.fabricKey.toUpperCase():'GENERAL';
  const pdfFileName='Knit_Formula_Reference_'+fabricTag+'_'+getTimestamp();

  const html=`<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>${pdfFileName}</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;800&family=JetBrains+Mono:wght@400;600;700&display=swap');
  *{margin:0;padding:0;box-sizing:border-box}
  body{font-family:'Inter',Arial,sans-serif;background:#fff;color:#0a2540;font-size:10px;-webkit-print-color-adjust:exact;print-color-adjust:exact}

  /* ── HEADER ── */
  .doc-header{
    background:linear-gradient(135deg,#0a2540 0%,#0e3460 60%,#1a4a7a 100%);
    padding:20px 28px 16px;
    display:flex;align-items:flex-start;justify-content:space-between;
    border-bottom:4px solid #0ea5e9;
  }
  .doc-logo{display:flex;align-items:center;gap:12px}
  .doc-logo-icon{
    width:48px;height:48px;background:linear-gradient(135deg,#0ea5e9,#38bdf8);
    border-radius:10px;display:flex;align-items:center;justify-content:center;
    font-size:24px;box-shadow:0 0 20px rgba(14,165,233,.5);flex-shrink:0
  }
  .doc-title{color:#fff;font-size:17px;font-weight:800;letter-spacing:.5px;text-transform:uppercase;line-height:1.2}
  .doc-subtitle{color:rgba(14,165,233,.8);font-size:9px;margin-top:3px;letter-spacing:.3px}
  .doc-meta{text-align:right}
  .doc-meta-date{color:rgba(255,255,255,.6);font-size:9px;margin-bottom:4px}
  .doc-meta-badge{
    display:inline-block;background:rgba(14,165,233,.2);border:1px solid rgba(14,165,233,.4);
    color:#7dd3fc;padding:3px 10px;border-radius:20px;font-size:9px;font-weight:700;letter-spacing:.4px
  }

  .content{padding:18px 28px 28px}

  /* ── SECTION HEADERS ── */
  .section-hdr{
    display:flex;align-items:center;gap:12px;
    padding:9px 16px;border-radius:8px 8px 0 0;
    margin-top:18px;margin-bottom:0;
  }
  .section-hdr:first-child{margin-top:0}
  .section-hdr.teal{background:linear-gradient(90deg,#0a2540,#0e3460);border-bottom:3px solid #0ea5e9}
  .section-hdr.purple{background:linear-gradient(90deg,#3b0764,#4c1d95);border-bottom:3px solid #7c3aed}
  .section-hdr.amber{background:linear-gradient(90deg,#451a03,#78350f);border-bottom:3px solid #f59e0b}
  .section-hdr.green{background:linear-gradient(90deg,#022c22,#064e3b);border-bottom:3px solid #0d9488}
  .section-icon{font-size:20px;flex-shrink:0}
  .section-title{font-size:11.5px;font-weight:800;color:#fff;text-transform:uppercase;letter-spacing:.5px}
  .section-sub{font-size:8.5px;color:rgba(255,255,255,.65);margin-top:2px}

  /* ── FORMULA CARD GRID ── */
  .fml-grid{
    display:grid;grid-template-columns:1fr 1fr;gap:10px;
    background:#f8fafc;border:1px solid #e2e8f0;border-top:none;
    padding:12px;
  }
  .fml-grid.single{grid-template-columns:1fr}
  .fml-card{
    background:#fff;border:1px solid #e2e8f0;border-radius:8px;
    padding:12px 14px;page-break-inside:avoid;
    box-shadow:0 1px 3px rgba(10,37,64,.06);
  }
  .fml-card-hdr{display:flex;align-items:center;gap:8px;margin-bottom:9px;padding-bottom:7px;border-bottom:1px dashed #cbd5e1}
  .fml-num-badge{
    width:20px;height:20px;border-radius:5px;background:linear-gradient(135deg,#0ea5e9,#38bdf8);
    color:#fff;font-size:10px;font-weight:800;display:flex;align-items:center;justify-content:center;flex-shrink:0
  }
  .fml-card-title{font-size:10.5px;font-weight:700;color:#0a2540}
  .fml-card-desc{font-size:8px;color:#64748b;margin-top:1px}

  /* ── FRACTION RENDERING ── */
  .frac-block{display:flex;flex-direction:column;align-items:center;padding:8px 4px}
  .frac{display:inline-flex;flex-direction:column;align-items:center;font-family:'JetBrains Mono',monospace}
  .frac-num,.frac-den{
    font-size:10px;font-weight:600;color:#0a2540;padding:2px 6px;white-space:nowrap;text-align:center;line-height:1.5
  }
  .frac-num{color:#0369a1}
  .frac-den{color:#7c3aed}
  .frac-bar{height:2px;background:#0a2540;width:100%;min-width:100%;margin:1px 0}
  .frac-note{font-size:8px;color:#94a3b8;margin-top:6px;text-align:center;font-style:italic;line-height:1.5}
  .simple-expr{
    font-family:'JetBrains Mono',monospace;font-size:10.5px;font-weight:600;color:#0a2540;
    background:#f0f9ff;border:1px solid #bae6fd;border-radius:6px;padding:9px 12px;text-align:center;line-height:1.6
  }
  .eff-tag{
    display:inline-block;margin-top:7px;background:#fff3e0;border:1px solid #f8d5a8;color:#9a4e10;
    font-size:8px;font-weight:700;padding:3px 9px;border-radius:12px
  }
  .const-tag{
    display:inline-block;margin-top:7px;background:#f0fdfa;border:1px solid #99f6e4;color:#0d9488;
    font-size:8px;font-weight:700;padding:3px 9px;border-radius:12px
  }

  /* ── FOOTER ── */
  .doc-footer{
    border-top:2px solid #e2e8f0;padding:10px 28px;
    display:flex;justify-content:space-between;align-items:center;
    background:#f8fafc;margin-top:22px;
  }
  .footer-left{font-size:8px;color:#94a3b8}
  .footer-right{font-size:8px;color:#94a3b8;text-align:right}
  .confidential{
    display:inline-block;border:1px solid #94a3b8;color:#94a3b8;
    padding:2px 8px;border-radius:3px;font-size:7.5px;font-weight:700;
    letter-spacing:.5px;text-transform:uppercase;margin-top:3px
  }

  @media print{
    @page{size:A4;margin:8mm}
    body{font-size:9.5px}
    .doc-header{padding:14px 20px 12px}
    .content{padding:12px 20px 20px}
    .fml-card{page-break-inside:avoid}
    .section-hdr{page-break-after:avoid}
  }
</style>
</head>
<body>

<div class="doc-header">
  <div class="doc-logo">
    <div class="doc-logo-icon">📐</div>
    <div>
      <div class="doc-title">Knitting Production — Formula Reference</div>
      <div class="doc-subtitle">All calculation methods used in this calculator, consolidated for quick reference</div>
    </div>
  </div>
  <div class="doc-meta">
    <div class="doc-meta-date">Generated: ${new Date().toLocaleString('en-US',{weekday:'short',year:'numeric',month:'short',day:'numeric',hour:'2-digit',minute:'2-digit'})}</div>
    <div class="doc-meta-badge">FORMULA SHEET</div>
  </div>
</div>

<div class="content">

  <!-- ═══ PRODUCTION RATE FORMULAS ═══ -->
  <div class="section-hdr teal">
    <div class="section-icon">⚙️</div>
    <div>
      <div class="section-title">Per-Hour Knitting Production</div>
      <div class="section-sub">Core production-rate formulas (kg / hour)</div>
    </div>
  </div>
  <div class="fml-grid">

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">1</div><div><div class="fml-card-title">Per-Hour Production — Interlock</div><div class="fml-card-desc">Interlock uses 2 needle beds, so Needle × 2</div></div></div>
      ${frac(
        'Feeder × Needle × 2 × RPM × S/L × 60 min × Efficiency',
        '840 × Yarn Count × 91 cm × 2.2046'
      )}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">2</div><div><div class="fml-card-title">Per-Hour Production — All Fabrics</div><div class="fml-card-desc">General formula for single / double knit</div></div></div>
      ${frac(
        'Feeder × Needle × RPM × S/L × 60 min × Hour × Efficiency',
        '10 × 2.54 × 36 × 840 × Yarn Count × 2.2046'
      )}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">2A</div><div><div class="fml-card-title">Per-Hour Production — Improvised</div><div class="fml-card-desc">Simplified constant form of Formula 2</div></div></div>
      ${frac(
        'Feeder × Needle × RPM × S/L × 60 min × Hour × Efficiency',
        '1,693,344 × Yarn Count'
      )}
      <div style="text-align:center"><span class="const-tag">Constant = 10 × 2.54 × 36 × 840 × 2.2046</span></div>
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">3</div><div><div class="fml-card-title">Method 3 — Per Hour / Per Shift</div><div class="fml-card-desc">Divisor-based method used in the calculator</div></div></div>
      ${frac('RPM × Dia × Gauge × Feeder × S/L','0.000111 × Count','Per Hour (kg/hr)')}
      ${simple('Per Shift (12h) = Per Hour × 12')}
    </div>

  </div>

  <!-- ═══ METHOD 4 (NEEDLE-BASED) ═══ -->
  <div class="section-hdr purple">
    <div class="section-icon">🧮</div>
    <div>
      <div class="section-title">Method 4 — Needle-Based Production</div>
      <div class="section-sub">Target 100% efficiency; 85% is the practically achieved rate</div>
    </div>
  </div>
  <div class="fml-grid">

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">4</div><div><div class="fml-card-title">Method 4 — Original</div><div class="fml-card-desc">Uses explicit constants 60, 1.09, 0.453</div></div></div>
      ${frac(
        'Needle × Feeder × S/L × RPM × Hour × 60 × 1.09 × 0.453',
        '840 × Count × 1000'
      )}
      <div style="text-align:center"><span class="eff-tag">Result × Efficiency % (target 100%, 85% achieved)</span></div>
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">4A</div><div><div class="fml-card-title">Method 4 — Improvised</div><div class="fml-card-desc">Combined constant replaces 60 × 1.09 × 0.453</div></div></div>
      ${frac(
        'Needle × Feeder × S/L × RPM × Hour × 29.6262',
        '840 × Count × 1000'
      )}
      <div style="text-align:center">
        <span class="const-tag">29.6262 = 60 × 1.09 × 0.453</span>
        <span class="eff-tag">Result × Efficiency % (target 100%, 85% achieved)</span>
      </div>
    </div>

  </div>

  <!-- ═══ NEEDLE COUNT ═══ -->
  <div class="section-hdr amber">
    <div class="section-icon">🪡</div>
    <div>
      <div class="section-title">Needle Count Formulas</div>
      <div class="section-sub">Based on cylinder diameter and machine gauge</div>
    </div>
  </div>
  <div class="fml-grid">

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">5</div><div><div class="fml-card-title">Needle Number — Standard</div><div class="fml-card-desc">Single Jersey / Rib / Interlock base formula</div></div></div>
      ${simple('Number of Needles = 3.1416 × Dia × Gauge')}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">6</div><div><div class="fml-card-title">Needle Number — 2/1 Rib</div><div class="fml-card-desc">Only 2 of every 3 needles are active</div></div></div>
      ${simple('Number of Needles = 3.1416 × Dia × Gauge × ⅔')}
    </div>

  </div>

  <!-- ═══ FEEDER AUTO-FILL & GAUGE DEFAULTS ═══ -->
  <div class="section-hdr teal">
    <div class="section-icon">🧵</div>
    <div>
      <div class="section-title">Feeder Auto-Fill &amp; Gauge Defaults</div>
      <div class="section-sub">Editable defaults applied per fabric type</div>
    </div>
  </div>
  <div class="fml-grid">

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">7</div><div><div class="fml-card-title">Single Jersey / Lycra SJ</div><div class="fml-card-desc">Default Gauge = 24</div></div></div>
      ${simple('Feeder = Dia × 3','Auto-filled, editable manually')}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">8</div><div><div class="fml-card-title">Rib (all variants)</div><div class="fml-card-desc">Default Gauge = 18</div></div></div>
      ${simple('Feeder = Dia × 2','Auto-filled, editable manually')}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">9</div><div><div class="fml-card-title">Interlock / Lycra Interlock</div><div class="fml-card-desc">Default Gauge = 24</div></div></div>
      ${simple('Feeder = Dia × 2','Auto-filled, editable manually. Calc uses Feeder × 2 internally')}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">10</div><div><div class="fml-card-title">Gauge Defaults by Fabric</div><div class="fml-card-desc">Applied automatically when fabric type changes</div></div></div>
      ${simple('Fleece = 20  |  Single Jersey / Interlock = 24  |  Rib = 18  |  Terry = 20')}
    </div>

  </div>

  <!-- ═══ COUNTER & CONVERSIONS ═══ -->
  <div class="section-hdr green">
    <div class="section-icon">📟</div>
    <div>
      <div class="section-title">Counter Setting &amp; Conversions</div>
      <div class="section-sub">Machine counter target, tube-to-open-width, denier-to-count</div>
    </div>
  </div>
  <div class="fml-grid">

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">11</div><div><div class="fml-card-title">Counter Setting</div><div class="fml-card-desc">Value entered into the machine counter to hit a target quantity</div></div></div>
      ${frac(
        'Count × 1000 × Quantity (kg)',
        'Needle × Feeder No. × Stitch Length × 0.00059',
        'Used to set a production target directly on the machine'
      )}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">12</div><div><div class="fml-card-title">Tube Diameter → Open Width</div><div class="fml-card-desc">Converts circular-knit tube width to flat open width</div></div></div>
      ${simple('Open Width (inch) = (Tube cm × 2) ÷ 2.54')}
    </div>

    <div class="fml-card">
      <div class="fml-card-hdr"><div class="fml-num-badge">13</div><div><div class="fml-card-title">Denier → Count (Ne)</div><div class="fml-card-desc">Used for Lycra / spandex yarn where Denier is known</div></div></div>
      ${simple('Count = 5315 ÷ Denier')}
    </div>

  </div>

</div><!-- /content -->

<div class="doc-footer">
  <div class="footer-left">
    <div><strong>Knit Fabric Production Calculator</strong> &nbsp;|&nbsp; Formula Reference Sheet</div>
    <div style="margin-top:3px">Generated on ${new Date().toLocaleDateString('en-US',{weekday:'long',year:'numeric',month:'long',day:'numeric'})} at ${new Date().toLocaleTimeString()}</div>
  </div>
  <div class="footer-right">
    <div class="confidential">REFERENCE DOCUMENT</div>
    <div style="margin-top:4px">13 formulas &nbsp;|&nbsp; 5 categories</div>
  </div>
</div>

</body>
</html>`;

  const w=window.open('','_blank');
  w.document.write(html);
  w.document.close();
  try{w.document.title=pdfFileName;}catch(e){}
  setTimeout(()=>w.print(),600);
}

// =================== INIT ===================
document.addEventListener('DOMContentLoaded',function(){
  updateFabricUI();updateNeedles();calcTube();
  const today=new Date();
  const yyyy=today.getFullYear(),mm=String(today.getMonth()+1).padStart(2,'0'),dd=String(today.getDate()).padStart(2,'0');
  document.getElementById('tl_startDate').value=`${yyyy}-${mm}-${dd}`;

  document.getElementById('fabricType').addEventListener('change',updateFabricUI);
  document.getElementById('calculateBtn').addEventListener('click',calculateProduction);
  document.getElementById('resetBtn').addEventListener('click',resetAll);
  document.getElementById('resetParamsBtn').addEventListener('click',function(){if(confirm('Clear machine parameters?'))resetParams();});
  document.getElementById('resetYarnBtn').addEventListener('click',function(){if(confirm('Clear yarn fields?'))resetYarnFields();});

  document.getElementById('exportExcelBtn').addEventListener('click',function(){
    waitForXLSX(exportProdExcel);
  });
  document.getElementById('exportPdfBtn').addEventListener('click',exportProdPdf);
  document.getElementById('exportFormulaPdfBtn').addEventListener('click',exportFormulaPdf);

  const pmEl=document.getElementById('ma_perMachine');
  if(pmEl){pmEl.addEventListener('input',function(){if(pmEl.value.trim())pmEl.dataset.manualOverride='1';else delete pmEl.dataset.manualOverride;});}

  calcMachineAllocation();
});

// Expose functions used by inline HTML handlers (oninput / onclick)
window.calcCount=calcCount;window.addCustomYarn=addCustomYarn;window.toggleCT=toggleCT;
window.cAC=cAC;window.rmCR=rmCR;window.calcMachineAllocation=calcMachineAllocation;
window.calcTube=calcTube;window.calcTimeline=calcTimeline;window.switchMethod=switchMethod;
window.onFeederManualInput=onFeederManualInput;window.autoFillFeeder=autoFillFeeder;
window.updateNeedles=updateNeedles;

// =================== SUPPORT MODAL (heart button) ===================
(function () {
  var badge = document.querySelector('.hdr-badge');
  var ov = document.getElementById('supportOverlay');
  if (badge) {
    var h = document.createElement('button');
    h.className = 'heart-btn'; h.type = 'button'; h.title = 'Support Me'; h.setAttribute('aria-label', 'Support Me');
    h.innerHTML = '<span class="material-icons-round">favorite</span>';
    badge.appendChild(h);
    h.addEventListener('click', function () {ov.classList.add('open');});
  }
  var close = function () {ov.classList.remove('open');};
  document.getElementById('supportClose').addEventListener('click', close);
  ov.addEventListener('click', function (e) {if (e.target === ov) close();});
  document.addEventListener('keydown', function (e) {if (e.key === 'Escape') close();});
  document.getElementById('spCopyBtn').addEventListener('click', function () {
    var b = this, n = document.getElementById('spNumber').textContent;
    var done = function () {b.textContent = 'Copied!'; setTimeout(function () {b.textContent = 'Copy';}, 1500);};
    if (navigator.clipboard) navigator.clipboard.writeText(n).then(done, done); else done();
  });
})();
