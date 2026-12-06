(() => {
  'use strict';
  const $ = selector => document.querySelector(selector);
  const esc = value => String(value ?? '').replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
  const fmt = value => Number(value || 0).toLocaleString();
  const pct = value => value == null ? 'N/A' : `${(Number(value) * 100).toFixed(1)}%`;
  const scopes = {national:'National regions',region:'Districts in region',district:'Facilities in district',facility:'Facilities nationwide'};
  const groupMetrics = [
    ['active_share','Active share','Share of all facilities labelled Active.'],
    ['median_rate','Median daily rate','Median daily recording rate among facilities with a reported rate.'],
    ['coverage','Rate availability','Share of facilities that have a reported daily-rate value.'],
    ['priority_share','Priority share','Share labelled At risk, Silent, or Dropped off. Lower is better.'],
    ['facility_count','Facility count','Number of facilities represented in this group.']
  ];
  const facilityMetrics = [
    ['rate','Daily recording rate','Source daily-rate value. Higher is generally better; the configured target is shown.'],
    ['days_since_last','Days since last record','Elapsed days from the source report. Lower is better.'],
    ['clients','Clients this window','Source client total for this facility in the current report window.'],
    ['rate_change','Daily rate change','Change in daily recording rate from the source report. Positive means increased.'],
    ['urgency','Follow-up urgency','Dropped off, Silent, and At risk facilities are ordered by follow-up priority.']
  ];
  const labels = new Map([...groupMetrics, ...facilityMetrics].map(item => [item[0], item[1]]));
  const style = document.createElement('style');
  style.textContent = `
    .ranking-guide{display:flex;gap:10px;align-items:flex-start;margin-bottom:12px;padding:12px 15px;border-left:3px solid #276696;color:#435762;font-size:11px;line-height:1.5}
    .ranking-guide strong{flex:0 0 auto;color:#1e3a5f}.ranking-controls{margin-bottom:12px}.ranking-controls .filterbar{flex-wrap:wrap;margin:0}.ranking-controls label{font-size:11px;color:#526574;font-weight:600}.ranking-controls select{min-width:150px}.rank-explain{margin-top:8px;color:#526574;font-size:10px;line-height:1.45}
    .rank-kpis{grid-template-columns:repeat(4,minmax(0,1fr));margin-bottom:12px}.rank-kpi{padding:13px 15px;border-top:3px solid #276696}.rank-kpi span{display:block;color:#637381;font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.04em}.rank-kpi strong{display:block;margin-top:8px;color:#1e3a5f;font-size:20px;line-height:1.25;overflow-wrap:anywhere}.rank-kpi small{display:block;margin-top:4px;color:#71808c;font-size:10px;line-height:1.4}
    .rank-chart-wrap{width:100%;overflow:auto}.ranking-chart{display:block;width:100%;min-width:600px;height:auto;max-height:650px}.rank-drill-list{display:flex;flex-wrap:wrap;gap:7px;margin-top:8px}.rank-drill{border:1px solid #276696;background:#fff;color:#276696;border-radius:3px;padding:7px 10px;font-size:10px;font-weight:600;cursor:pointer}.rank-drill:hover{background:#eaf3f8}.rank-table-panel{margin-top:12px}.rank-table-panel table{min-width:680px}.rank-table-panel td{vertical-align:middle}.rank-table-panel .rank-value{font-weight:700;color:#1e3a5f}.rank-order-badge{display:inline-block;padding:3px 6px;border-radius:3px;font-size:9px;font-weight:700}.rank-order-badge.green{background:#e9f5f1;color:#227c69}.rank-order-badge.amber{background:#fff5df;color:#805d00}.rank-order-badge.red{background:#fce7e9;color:#9e434c}.rank-order-badge.blue{background:#eaf3f8;color:#276696}
    @media(max-width:900px){.rank-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:600px){.ranking-guide{flex-direction:column}.ranking-controls .filterbar select{flex:1 1 100%;width:100%}.rank-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}.rank-kpi{padding:11px}.rank-kpi strong{font-size:17px}}
  `;
  document.head.appendChild(style);

  let rows = [], sharedRows = null, sharedWindowEnd = '', target = 0.8, loaded = false, rankedRows = [], currentMetric = 'active_share';
  let selectedScope = 'national';

  function populate(select, values, allLabel, previous='') {
    select.innerHTML = `<option value="">${esc(allLabel)}</option>` + values.map(value => `<option value="${esc(value)}">${esc(value)}</option>`).join('');
    if (values.includes(previous)) select.value = previous;
  }
  function syncSelectors() {
    const scope = $('#rankScope').value, regionSelect = $('#rankRegion'), districtSelect = $('#rankDistrict');
    const oldRegion = regionSelect.value, oldDistrict = districtSelect.value;
    const regions = [...new Set(rows.map(row => row.region).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
    populate(regionSelect, regions, 'Choose a region', oldRegion);
    const region = regionSelect.value;
    const districts = [...new Set(rows.filter(row => !region || row.region === region).map(row => row.district).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
    populate(districtSelect, districts, 'Choose a district', oldDistrict);
    regionSelect.classList.toggle('hidden', scope === 'national');
    districtSelect.classList.toggle('hidden', !['district','facility'].includes(scope));
    regionSelect.disabled = scope === 'national';
    districtSelect.disabled = scope === 'district' && !region;
  }
  function syncMetrics(reset=false) {
    const scope = $('#rankScope').value, select = $('#rankMetric'), previous = reset ? '' : select.value;
    const options = ['district','facility'].includes(scope) ? facilityMetrics : groupMetrics;
    select.innerHTML = options.map(([key,label]) => `<option value="${key}">${label}</option>`).join('');
    if (options.some(option => option[0] === previous)) select.value = previous;
    else select.value = ['district','facility'].includes(scope) ? 'rate' : 'active_share';
  }
  function summarize(list) {
    const rates = list.map(row => row.rate).filter(value => value != null && Number.isFinite(Number(value))).map(Number).sort((a,b)=>a-b);
    const n=list.length, active=list.filter(row=>row.status==='Active').length, flagged=list.filter(row=>['At risk','Silent','Dropped off'].includes(row.status)).length;
    const mid=Math.floor(rates.length/2), median=rates.length?(rates.length%2?rates[mid]:(rates[mid-1]+rates[mid])/2):null;
    return {count:n,activeShare:n?active/n:null,priorityShare:n?flagged/n:null,coverage:n?rates.length/n:null,median};
  }
  function makeGroup(name, list, region='') {
    const summary=summarize(list);
    return {name,region:region||list[0]?.region||'',district:'',count:summary.count,activeShare:summary.activeShare,priorityShare:summary.priorityShare,coverage:summary.coverage,median:summary.median,rows:list,status:'',rate:null};
  }
  function valueOf(item, metric) {
    if (metric==='active_share') return item.activeShare;
    if (metric==='priority_share') return item.priorityShare;
    if (metric==='coverage') return item.coverage;
    if (metric==='median_rate') return item.median;
    if (metric==='facility_count') return item.count;
    if (metric==='rate') return item.rate;
    if (metric==='days_since_last') return item.days_since_last;
    if (metric==='clients') return item.clients;
    if (metric==='rate_change') return item.rate_change;
    if (metric==='urgency') return ({'Dropped off':3,'Silent':2,'At risk':1,'Active':0}[item.status] ?? null);
    return null;
  }
  function buildRanking() {
    const scope=$('#rankScope').value, region=$('#rankRegion').value, district=$('#rankDistrict').value;
    let entities=[];
    if(scope==='national'){
      const groups=new Map();rows.forEach(row=>{const key=row.region||'Unknown';if(!groups.has(key))groups.set(key,[]);groups.get(key).push(row)});
      entities=[...groups].map(([name,list])=>makeGroup(name,list));
    }else if(scope==='region'){
      if(!region)return {entities:[],message:'Choose a region to rank its districts.'};
      const groups=new Map();rows.filter(row=>row.region===region).forEach(row=>{const key=row.district||'Unknown';if(!groups.has(key))groups.set(key,[]);groups.get(key).push(row)});
      entities=[...groups].map(([name,list])=>makeGroup(name,list,region));
    }else if(scope==='district'){
      if(!region||!district)return {entities:[],message:'Choose a region and district to rank facilities.'};
      entities=rows.filter(row=>row.region===region&&row.district===district);
    }else{
      entities=rows.filter(row=>(!region||row.region===region)&&(!district||row.district===district));
    }
    const metric=$('#rankMetric').value, order=$('#rankOrder').value, candidateCount=entities.length;
    entities=entities.map(item=>({...item,value:valueOf(item,metric)})).filter(item=>item.value!=null&&Number.isFinite(Number(item.value)));
    entities.sort((a,b)=>{const difference=order==='low'?Number(a.value)-Number(b.value):Number(b.value)-Number(a.value);return difference||String(a.name||a.facility).localeCompare(String(b.name||b.facility))});
    return {entities,candidateCount,message:entities.length?'':`No facilities have values for ${labels.get(metric)||'this measure'} in the selected area.`};
  }
  function displayValue(item, metric) {
    if(['active_share','priority_share','coverage','median_rate','rate'].includes(metric))return pct(item.value);
    if(metric==='rate_change')return `${Number(item.value)>0?'+':''}${Number(item.value).toFixed(1)} pp`;
    if(metric==='days_since_last')return `${fmt(item.value)} days`;
    if(metric==='clients')return fmt(item.value);
    if(metric==='urgency')return item.status||'No status';
    return fmt(item.value);
  }
  function denominator(item, metric) {
    if(['active_share','priority_share','coverage','median_rate'].includes(metric)){
      if(metric==='median_rate')return `${fmt(item.rows.filter(row=>row.rate!=null).length)} of ${fmt(item.count)} facilities with a rate`;
      if(metric==='active_share')return `${fmt(item.rows.filter(row=>row.status==='Active').length)} of ${fmt(item.count)} facilities`;
      if(metric==='priority_share')return `${fmt(item.rows.filter(row=>['At risk','Silent','Dropped off'].includes(row.status)).length)} of ${fmt(item.count)} facilities`;
      return `${fmt(item.rows.filter(row=>row.rate!=null).length)} of ${fmt(item.count)} facilities`;
    }
    if(metric==='facility_count')return 'Facilities in this group';
    return `${item.district||'Facility'} | ${item.status||'Status unavailable'}`;
  }
  function tone(item, metric) {
    const v=Number(item.value);
    if(metric==='urgency')return v>=2?'red':v===1?'amber':'green';
    if(metric==='priority_share')return v>.35?'red':v>.2?'amber':'green';
    if(metric==='days_since_last')return v>30?'red':v>7?'amber':'green';
    if(metric==='rate_change')return v>0?'green':v<0?'red':'blue';
    if(['median_rate','rate'].includes(metric))return v>=target?'green':v>=target*.75?'amber':'red';
    if(['active_share','coverage'].includes(metric))return 'blue';
    return 'blue';
  }
  function barWidth(item, metric, maxMagnitude) {
    const value=Number(item.value);
    if(['active_share','priority_share','coverage','median_rate','rate'].includes(metric))return Math.max(2,Math.min(100,value*100));
    if(metric==='urgency')return Math.max(2,value/3*100);
    if(metric==='rate_change')return maxMagnitude?Math.max(2,Math.abs(value)/maxMagnitude*100):2;
    return maxMagnitude?Math.max(2,Math.min(100,Math.max(0,value)/maxMagnitude*100)):2;
  }
  function renderKpis(entries, metric, candidateCount) {
    const metricValues=entries.map(item=>Number(item.value)).sort((a,b)=>a-b), mid=Math.floor(metricValues.length/2);
    const median=metricValues.length?(metricValues.length%2?metricValues[mid]:(metricValues[mid-1]+metricValues[mid])/2):null;
    const top=entries[0], missing=Math.max(0,candidateCount-entries.length);
    const text=value=>{if(value==null)return 'N/A';if(['active_share','priority_share','coverage','median_rate','rate'].includes(metric))return pct(value);if(metric==='urgency')return ['On track','At risk','Silent','Dropped off'][Math.round(value)]||'N/A';if(metric==='rate_change')return `${Number(value)>0?'+':''}${Number(value).toFixed(1)} pp`;if(metric==='days_since_last')return `${fmt(value)} days`;return fmt(value)};
    const cards=[['Entities ranked',fmt(entries.length),`${scopes[$('#rankScope').value]} in this report`],[$('#rankOrder').value==='high'?'Highest-ranked':'Lowest-ranked',top?.name||top?.facility||'N/A',top?displayValue(top,metric):'No ranked result'],['Median value',text(median),labels.get(metric)||'Selected measure'],['No value available',fmt(Math.max(0,missing)),'Excluded from this ranking']];
    $('#rankMetrics').innerHTML=cards.map(([label,value,note])=>`<article class="card metric rank-kpi"><span>${esc(label)}</span><strong title="${esc(value)}">${esc(value)}</strong><small>${esc(note)}</small></article>`).join('');
  }
  function renderChart(entries, metric, message) {
    const svg=$('#rankingChart'),scope=$('#rankScope').value;
    if(!entries.length){svg.setAttribute('viewBox','0 0 960 160');svg.innerHTML=`<rect width="960" height="160" fill="#fff"/><text x="28" y="52" fill="#526574" font-size="15">${esc(message||'No ranking data available.')}</text>`;return}
    const shown=entries.slice(0,scope==='facility'?100:15),maxMagnitude=Math.max(0,...shown.map(item=>Math.abs(Number(item.value))));
    if(scope==='region'){
      const columns=3,tileW=300,tileH=82,gapX=16,gapY=12,rowsNeeded=Math.ceil(shown.length/columns),height=28+rowsNeeded*(tileH+gapY);svg.setAttribute('viewBox',`0 0 960 ${height}`);svg.setAttribute('height',height);
      const tiles=shown.map((item,index)=>{const x=20+(index%columns)*(tileW+gapX),y=18+Math.floor(index/columns)*(tileH+gapY),color=({green:'#2e7d32',amber:'#d59618',red:'#c00000',blue:'#276696'})[tone(item,metric)],width=barWidth(item,metric,maxMagnitude);return `<g><rect x="${x}" y="${y}" width="${tileW}" height="${tileH}" rx="4" fill="#fff" stroke="#dce3e8"/><rect x="${x}" y="${y}" width="4" height="${tileH}" fill="${color}"/><circle cx="${x+22}" cy="${y+22}" r="10" fill="#eaf3f8"/><text x="${x+22}" y="${y+26}" text-anchor="middle" fill="#276696" font-size="10" font-weight="700">${index+1}</text><text x="${x+42}" y="${y+24}" fill="#263746" font-size="12" font-weight="700">${esc((item.name||'Unknown').slice(0,28))}</text><text x="${x+16}" y="${y+47}" fill="#71808c" font-size="9">${esc(denominator(item,metric).slice(0,40))}</text><rect x="${x+16}" y="${y+58}" width="${tileW-32}" height="7" rx="2" fill="#eef2f4"/><rect x="${x+16}" y="${y+58}" width="${(tileW-32)*width/100}" height="7" rx="2" fill="${color}"/><text x="${x+tileW-14}" y="${y+24}" text-anchor="end" fill="#1e3a5f" font-size="12" font-weight="700">${esc(displayValue(item,metric))}</text></g>`}).join('');svg.innerHTML=`<rect width="960" height="${height}" fill="#fff"/>${tiles}`;return;
    }
    if(scope==='facility'){
      const values=entries.map(item=>Number(item.value)),min=Math.min(...values),max=Math.max(...values),bins=8,counts=Array(bins).fill(0),range=max-min;
      values.forEach(value=>{const index=range===0?0:Math.min(bins-1,Math.floor((value-min)/range*bins));counts[index]++});
      const maxCount=Math.max(...counts,1),height=310,base=230,barW=68,gap=38,left=70;
      const bars=counts.map((count,index)=>{const x=left+index*(barW+gap),h=count/maxCount*150,from=min+range*index/bins,to=min+range*(index+1)/bins,label=metric==='rate'||metric==='clients'?`${from.toFixed(metric==='clients'?0:2)}-${to.toFixed(metric==='clients'?0:2)}`:`${from.toFixed(0)}-${to.toFixed(0)}`;return `<rect x="${x}" y="${base-h}" width="${barW}" height="${h}" rx="2" fill="#276696"/><text x="${x+barW/2}" y="${base-h-7}" text-anchor="middle" fill="#1e3a5f" font-size="11" font-weight="700">${count}</text><text x="${x+barW/2}" y="${base+18}" text-anchor="middle" fill="#526574" font-size="9">${esc(label)}</text>`}).join('');svg.setAttribute('viewBox',`0 0 960 ${height}`);svg.setAttribute('height',height);svg.innerHTML=`<rect width="960" height="${height}" fill="#fff"/><line x1="48" x2="920" y1="${base}" y2="${base}" stroke="#cbd5db"/><text x="24" y="28" fill="#263746" font-size="12" font-weight="700">Facility distribution for ${esc(labels.get(metric))} (${entries.length} ranked)</text>${bars}<text x="480" y="290" text-anchor="middle" fill="#71808c" font-size="10">Value intervals; use the ranked table below to find individual facilities.</text>`;return;
    }
    const height=Math.max(140,42*shown.length+36),isLollipop=scope==='district',barX=isLollipop?395:395,barW=isLollipop?390:390;
    svg.setAttribute('viewBox',`0 0 960 ${height}`);svg.setAttribute('height',height);
    const marks=shown.map((item,index)=>{const y=25+index*42,name=item.name||item.facility||'Unknown',sub=denominator(item,metric),width=barWidth(item,metric,maxMagnitude),color=({green:'#2e7d32',amber:'#d59618',red:'#c00000',blue:'#276696'})[tone(item,metric)],bar=isLollipop?`<line x1="${barX}" x2="${barX+barW*width/100}" y1="${y+10}" y2="${y+10}" stroke="${color}" stroke-width="3"/><circle cx="${barX+barW*width/100}" cy="${y+10}" r="6" fill="#fff" stroke="${color}" stroke-width="3"/>`:`<rect x="${barX}" y="${y+2}" width="${barW}" height="15" rx="2" fill="#eef2f4"/><rect x="${barX}" y="${y+2}" width="${barW*width/100}" height="15" rx="2" fill="${color}"/>`;
      return `<g><circle cx="20" cy="${y+11}" r="10" fill="#eaf3f8"/><text x="20" y="${y+15}" text-anchor="middle" fill="#276696" font-size="10" font-weight="700">${index+1}</text><text x="40" y="${y+9}" fill="#263746" font-size="12" font-weight="700">${esc(name.slice(0,36))}</text><text x="40" y="${y+23}" fill="#71808c" font-size="9">${esc(sub.slice(0,48))}</text>${bar}<text x="800" y="${y+14}" fill="#1e3a5f" font-size="12" font-weight="700">${esc(displayValue(item,metric))}</text></g>`}).join('');
    svg.innerHTML=`<rect x="0" y="0" width="960" height="${height}" fill="#fff"/>${marks}${entries.length>shown.length?`<text x="40" y="${height-6}" fill="#71808c" font-size="10">Showing 15 of ${entries.length}. Export CSV for the complete ranking.</text>`:''}`;
  }
  function renderTable(entries, metric) {
    const scope=$('#rankScope').value, head=$('#rankTableHead'), body=$('#rankTableRows');
    head.innerHTML=`<tr><th>Rank</th><th>${scope==='national'?'Region':scope==='region'?'District':'Facility'}</th><th>Region</th><th>District</th><th>${esc(labels.get(metric))}</th><th>Facilities / denominator</th><th>Status</th><th>Action</th></tr>`;
    $('#rankTableCaption').textContent=`${fmt(entries.length)} ranked results. Ordered ${$('#rankOrder').value==='high'?'highest':'lowest'} first.`;
    if(!entries.length){body.innerHTML=`<tr><td colspan="8" class="empty">${esc(buildRanking().message||'No results match this selection.')}</td></tr>`;return}
    body.innerHTML=entries.slice(0,100).map((item,index)=>{const facility=!!item.facility, name=item.name||item.facility||'Unknown', action=scope==='national'?`<button type="button" class="rank-drill" data-region="${esc(item.region||item.name)}">View districts</button>`:scope==='region'?`<button type="button" class="rank-drill" data-region="${esc(item.region||'')}" data-district="${esc(item.name)}">View facilities</button>`:facility?`<button type="button" class="rank-drill" data-facility="${esc(item.facility)}">Open explorer</button>`:'';const stat=facility?`<span class="rank-order-badge ${tone(item,metric)}">${esc(item.status||'Unknown')}</span>`:'';return `<tr><td>${index+1}</td><td><strong>${esc(name)}</strong></td><td>${esc(item.region||'')}</td><td>${esc(item.district||'')}</td><td class="rank-value">${esc(displayValue(item,metric))}</td><td>${esc(denominator(item,metric))}</td><td>${stat}</td><td>${action}</td></tr>`}).join('');
  }
  function renderDrillButtons() {
    const scope=$('#rankScope').value;
    const box=$('#rankDrillList');
    if(scope==='national')box.innerHTML='<span class="panel-sub">Select a region row to continue to its district ranking.</span>';
    else if(scope==='region')box.innerHTML='<span class="panel-sub">Select a district row to continue to its facility ranking.</span>';
    else box.innerHTML='<span class="panel-sub">Facility selections open in Facility explorer.</span>';
  }
  function render() {
    const scope=$('#rankScope').value, metric=$('#rankMetric').value, result=buildRanking(), entries=result.entities;
    selectedScope=scope;currentMetric=metric;rankedRows=entries;
    const titles={national:'National ranking by region',region:`District ranking${$('#rankRegion').value?` | ${$('#rankRegion').value}`:''}`,district:`Facility ranking${$('#rankDistrict').value?` | ${$('#rankDistrict').value}`:''}`,facility:'Facility ranking across selected area'};
    $('#rankVisualTitle').textContent=titles[scope];
    $('#rankVisualSubtitle').textContent=`${labels.get(metric)} | Reporting window: ${$('#period')?.textContent?.replace('Reporting window | ','')||'current window'} | ${$('#rankOrder').value==='high'?'Highest':'Lowest'} values first.`;
    $('#rankMetricHelp').textContent=[...groupMetrics,...facilityMetrics].find(item=>item[0]===metric)?.[2]||'';
    renderKpis(entries,metric,result.candidateCount);renderChart(entries,metric,result.message);renderTable(entries,metric);renderDrillButtons();
  }
  function loadData() {
    if(loaded){syncSelectors();render();return Promise.resolve()}
    $('#rankVisualTitle').textContent='Loading current report rankings';
    return Promise.all([fetch('/api/data'),fetch('/api/targets')]).then(async([reportResponse,targetResponse])=>{
      if(!reportResponse.ok)throw new Error('Could not load the latest report for rankings.');
      const data=await reportResponse.json();sharedRows=sharedRows||data.latest?.rows||[];sharedWindowEnd=sharedWindowEnd||data.latest?.window_end||'';rows=sharedRows.map(row=>({...row,rate:row.rate==null?null:Number(row.rate)}));
      if(targetResponse.ok){const settings=await targetResponse.json();target=Number(settings.daily_recording_rate_target)||.8}
      loaded=true;syncSelectors();syncMetrics(true);render();
    }).catch(error=>{$('#rankTableRows').innerHTML=`<tr><td colspan="8" class="empty">${esc(error.message)}</td></tr>`;$('#rankVisualTitle').textContent='Ranking data unavailable';});
  }
  function downloadCsv() {
    const metric=$('#rankMetric').value,scope=$('#rankScope').value,head=['Rank','Level','Name','Region','District','Measure','Value','Facilities','Status'];
    const data=[head,...rankedRows.map((item,index)=>[index+1,scope,item.name||item.facility,item.region,item.district,labels.get(metric),displayValue(item,metric),item.count??1,item.status||''])];
    const csv=data.map(row=>row.map(value=>'"'+String(value??'').replaceAll('"','""')+'"').join(',')).join('\r\n');
    const link=document.createElement('a');link.href=URL.createObjectURL(new Blob([csv],{type:'text/csv'}));link.download=`statgate-${scope}-ranking.csv`;link.click();setTimeout(()=>URL.revokeObjectURL(link.href),1000);
  }
  function downloadSvg() {
    const source=$('#rankingChart'),clone=source.cloneNode(true),box=source.viewBox.baseVal;
    clone.setAttribute('xmlns','http://www.w3.org/2000/svg');clone.setAttribute('width',String(box.width*1.5));clone.setAttribute('height',String(box.height*1.5));
    const bg=document.createElementNS('http://www.w3.org/2000/svg','rect');bg.setAttribute('width','100%');bg.setAttribute('height','100%');bg.setAttribute('fill','#fff');clone.insertBefore(bg,clone.firstChild);
    const file=new Blob([new XMLSerializer().serializeToString(clone)],{type:'image/svg+xml;charset=utf-8'}),url=URL.createObjectURL(file),link=document.createElement('a');link.href=url;link.download='statgate-performance-ranking.svg';link.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
  }
  function downloadPng() {
    const source=$('#rankingChart'),clone=source.cloneNode(true),box=source.viewBox.baseVal;clone.setAttribute('xmlns','http://www.w3.org/2000/svg');clone.setAttribute('width',String(box.width*2));clone.setAttribute('height',String(box.height*2));
    const url=URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(clone)],{type:'image/svg+xml'})),image=new Image();image.onload=()=>{const canvas=document.createElement('canvas');canvas.width=box.width*2;canvas.height=box.height*2;const ctx=canvas.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.drawImage(image,0,0,canvas.width,canvas.height);canvas.toBlob(file=>{if(file){const link=document.createElement('a');link.href=URL.createObjectURL(file);link.download='statgate-performance-ranking.png';link.click();setTimeout(()=>URL.revokeObjectURL(link.href),1000)}URL.revokeObjectURL(url)},'image/png')};image.src=url;
  }
  function drill(event) {
    const button=event.target.closest('[data-region],[data-district],[data-facility]');if(!button)return;
    if(button.dataset.facility){document.querySelector('.nav[data-view="facilities"]')?.click();setTimeout(()=>{const search=document.querySelector('.search2');if(search){search.value=button.dataset.facility;search.dispatchEvent(new Event('input',{bubbles:true}))}},50);return}
    if(button.dataset.district){$('#rankScope').value='district';syncSelectors();$('#rankRegion').value=button.dataset.region;syncSelectors();$('#rankDistrict').value=button.dataset.district;syncMetrics(true);$('#rankOrder').value='low';shareRankArea();render();return}
    $('#rankScope').value='region';syncSelectors();$('#rankRegion').value=button.dataset.region;syncSelectors();syncMetrics(true);$('#rankOrder').value='high';shareRankArea();render();
  }
  function shareRankArea(){document.dispatchEvent(new CustomEvent('statgate:rank-area-change',{detail:{region:$('#rankRegion').value,district:$('#rankDistrict').value}}))}
  $('#rankScope').addEventListener('change',()=>{syncSelectors();syncMetrics(true);$('#rankOrder').value=['district','facility'].includes($('#rankScope').value)?'low':'high';render()});
  $('#rankRegion').addEventListener('change',()=>{syncSelectors();shareRankArea();render()});
  $('#rankDistrict').addEventListener('change',()=>{shareRankArea();render()});
  $('#rankMetric').addEventListener('change',render);
  $('#rankOrder').addEventListener('change',render);
  $('#rankDownloadCsv').addEventListener('click',downloadCsv);$('#rankDownloadSvg').addEventListener('click',downloadSvg);$('#rankDownloadPng').addEventListener('click',downloadPng);$('#rankTableRows').addEventListener('click',drill);
  document.addEventListener('statgate:view-changed',event=>{if(event.detail==='rankings')loadData()});
  document.addEventListener('statgate:report-window-changed',event=>{
    sharedWindowEnd=event.detail.window_end||'';
    sharedRows=event.detail.all_rows||event.detail.rows||[];
    rows=(event.detail.rows||sharedRows).map(row=>({...row,rate:row.rate==null?null:Number(row.rate)}));
    if(loaded){syncSelectors();render()}
  });
  document.addEventListener('statgate:shared-area-changed',event=>{
    sharedRows=event.detail.rows||sharedRows||[];
    const region=event.detail.region||'',district=event.detail.district||'';
    rows=sharedRows.filter(row=>(!region||row.region===region)&&(!district||row.district===district)).map(row=>({...row,rate:row.rate==null?null:Number(row.rate)}));
    const regionSelect=$('#rankRegion'),districtSelect=$('#rankDistrict');
    if(regionSelect)regionSelect.value=region;
    syncSelectors();
    if(districtSelect)districtSelect.value=district;
    if(loaded)render();
  });
  document.addEventListener('statgate:targets-updated',()=>{loaded=false;loadData()});
  window.addEventListener('statgate:data-updated',()=>{loaded=false;if($('#view-rankings')?.classList.contains('active'))loadData()});
})();
