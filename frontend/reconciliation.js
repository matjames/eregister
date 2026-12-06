(()=>{
  'use strict';
  const $=selector=>document.querySelector(selector);
  const escape=value=>String(value??'').replace(/[&<>"']/g,char=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));
  const number=value=>value==null?'No data':Number(value).toLocaleString();
  const percent=value=>value==null?'No data':`${(value*100).toFixed(1)}%`;
  const numberOrText=value=>typeof value==='number'?number(value):escape(value??'No data');
  const nav=document.querySelector('[data-view="debriefs"]');
  if(!nav)return;
  const entry=nav.cloneNode(true);
  entry.dataset.view='reconciliation';
  entry.querySelector('span').textContent='Data reconciliation';
  nav.insertAdjacentElement('afterend',entry);
  const view=document.createElement('section');
  view.className='view';
  view.id='view-reconciliation';
  view.innerHTML='<div class="title-row"><div><h1 id="reconciliationTitle">Data reconciliation</h1><p id="reconciliationWindow">Operational audit from the latest eRegister reporting window.</p></div><button id="reconciliationCsv" class="preview-btn" type="button">Download district CSV</button></div><div class="cards" id="reconciliationKpis"></div><div class="panel"><div class="panel-head"><div><div class="panel-title" id="districtTitle">District utilization summary</div><div class="panel-sub" id="districtNote"></div></div></div><div class="table-wrap"><table><thead><tr><th>District</th><th>Facilities</th><th>Active</th><th>Active share</th><th>Priority</th><th>Median daily rate</th><th>Clients</th></tr></thead><tbody id="reconciliationRows"></tbody></table></div></div><div class="panel"><div class="panel-head"><div><div class="panel-title" id="effortTitle">Facility recording effort</div><div class="panel-sub" id="effortNote"></div></div><button id="facilityEffortCsv" class="preview-btn" type="button">Download facility CSV</button></div><div class="table-wrap"><table><thead><tr><th>Facility</th><th>District</th><th>Active days</th><th>Total clients</th><th>Clients per recorded day</th><th>Peak day</th><th>Capture pattern</th></tr></thead><tbody id="facilityEffortRows"></tbody></table></div></div><div class="panel"><div class="panel-head"><div><div class="panel-title" id="dropoffTitle">Drop-off and non-reporting follow-up</div><div class="panel-sub" id="dropoffNote"></div></div><button id="dropoffCsv" class="preview-btn" type="button">Download follow-up CSV</button></div><div class="table-wrap"><table><thead><tr><th>Facility</th><th>District</th><th>Region</th><th>Status</th><th>Root cause</th></tr></thead><tbody id="dropoffRows"></tbody></table></div></div><div class="panel"><div class="panel-head"><div><div class="panel-title" id="sourceCompareTitle">eRegister vs. DHIS2 / weekly SMS</div><div class="panel-sub" id="sourceCompareNote"></div></div><button id="sourceCompareCsv" class="preview-btn" type="button">Download comparison CSV</button></div><div class="table-wrap"><table><thead><tr><th>District</th><th>Source</th><th>eRegister active days</th><th>eRegister clients</th><th>Aggregate reported clients</th><th>Variance</th><th>Sync lag status</th></tr></thead><tbody id="sourceCompareRows"></tbody></table></div></div><div class="panel"><div class="panel-head"><div><div class="panel-title" id="sourceTitle">Additional source availability</div><div class="panel-sub" id="sourceNote"></div></div><button id="sourceCsv" class="preview-btn" type="button">Download sources CSV</button></div><div class="table-wrap"><table><thead><tr><th>Source</th><th>Measure</th><th>Value</th><th>Status</th></tr></thead><tbody id="sourceRows"></tbody></table></div></div>';
  document.querySelector('main.main').append(view);
  const cards=$('#reconciliationKpis');
  const causePanel=document.createElement('div');
  causePanel.className='panel';
  causePanel.innerHTML='<div class="panel-head"><div><div class="panel-title">Drop-off causes by district</div><div class="panel-sub">Share of At risk, Silent, and Dropped off facilities by recorded root cause.</div></div></div><div id="dropoffCauseChart"></div>';
  $('#dropoffRows').closest('.panel').insertAdjacentElement('beforebegin',causePanel);
  const globalWindow=$('#globalReportingWindow');
  const globalRegion=$('#globalRegion');
  const globalDistrict=$('#globalDistrict');
  let currentWindowRows=[];
  let effortRows=[];
  let effortColumns=[];
  let effortSortKey='facility';
  let effortSortDescending=false;
  async function syncReportingWindows(){
    const response=await fetch('/api/choropleth/options');
    const data=await response.json();
    if(!response.ok)throw Error(data.error||'Could not load reporting windows.');
    const old=selectedWindowEnd?globalWindow.value:'';
    globalWindow.replaceChildren(...(data.windows||[]).map(item=>new Option(`${item.window||item.window_end} (${item.facilities.toLocaleString()} facilities)`,item.window_end)));
    const selected=(data.windows||[]).some(item=>item.window_end===old)?old:data.default_window_end;
    if(selected){globalWindow.value=selected;await window.statgateUseReportWindow(selected,globalRegion.value,globalDistrict.value)}
  }
  function updateAreaOptions(rows){
    const regions=[...new Set(rows.map(row=>row.region).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
    const previousRegion=globalRegion.value;
    globalRegion.replaceChildren(new Option('All regions',''),...regions.map(region=>new Option(region,region)));
    if(regions.includes(previousRegion))globalRegion.value=previousRegion;
    else{globalRegion.value='';globalDistrict.value=''}
    const districts=[...new Set(rows.filter(row=>!globalRegion.value||row.region===globalRegion.value).map(row=>row.district).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
    const previousDistrict=globalDistrict.value;
    globalDistrict.replaceChildren(new Option('All districts',''),...districts.map(district=>new Option(district,district)));
    if(districts.includes(previousDistrict))globalDistrict.value=previousDistrict;
    else globalDistrict.value='';
    globalDistrict.disabled=!globalRegion.value;
    return previousRegion!==globalRegion.value||previousDistrict!==globalDistrict.value;
  }
  const refreshDashboard=window.statgateRefresh;
  if(refreshDashboard)window.statgateRefresh=async()=>{await refreshDashboard();await syncReportingWindows()};
  globalWindow.addEventListener('change',()=>window.statgateUseReportWindow(globalWindow.value,globalRegion.value,globalDistrict.value).catch(error=>window.alert(error.message)));
  $('#choroplethWindow')?.addEventListener('change',event=>{
    const selected=event.target.value;
    if(selected&&selected!==globalWindow.value){
      globalWindow.value=selected;
      window.statgateUseReportWindow(selected,globalRegion.value,globalDistrict.value).catch(error=>window.alert(error.message));
    }
  });
  async function applySharedArea(){
    if(!globalWindow.value)return;
    await window.statgateUseReportWindow(globalWindow.value,globalRegion.value,globalDistrict.value);
    document.dispatchEvent(new CustomEvent('statgate:shared-area-changed',{detail:{region:globalRegion.value,district:globalDistrict.value,rows:currentWindowRows}}));
  }
  function shareAreaFromView(region,district=''){
    const sharedDistrict=region===globalRegion.value&&!district?globalDistrict.value:district||'';
    if(!globalWindow.value||region===globalRegion.value&&sharedDistrict===globalDistrict.value)return;
    globalRegion.value=region||'';
    globalDistrict.value=sharedDistrict;
    applySharedArea().catch(error=>window.alert(error.message));
  }
  globalRegion.addEventListener('change',()=>{globalDistrict.value='';applySharedArea().catch(error=>window.alert(error.message))});
  globalDistrict.addEventListener('change',()=>applySharedArea().catch(error=>window.alert(error.message)));
  $('#regionFilter')?.addEventListener('change',event=>shareAreaFromView(event.target.value,''));
  $('.regionFilter2')?.addEventListener('change',event=>shareAreaFromView(event.target.value,''));
  $('.districtFilter2')?.addEventListener('change',event=>shareAreaFromView($('.regionFilter2').value,event.target.value));
  $('#mapRegion')?.addEventListener('change',event=>shareAreaFromView(event.target.value,''));
  $('#mapDistrict')?.addEventListener('change',event=>shareAreaFromView($('#mapRegion').value,event.target.value));
  $('#trendRegion')?.addEventListener('change',event=>shareAreaFromView(event.target.value,''));
  $('#trendDistrict')?.addEventListener('change',event=>shareAreaFromView($('#trendRegion').value,event.target.value));
  $('#historyRegion')?.addEventListener('change',event=>shareAreaFromView(event.target.value,''));
  $('#historyDistrict')?.addEventListener('change',event=>shareAreaFromView($('#historyRegion').value,event.target.value));
  $('#debriefRegion')?.addEventListener('change',event=>shareAreaFromView(event.target.value,''));
  $('#debriefDistrict')?.addEventListener('change',event=>shareAreaFromView($('#debriefRegion').value,event.target.value));
  $('#choroplethRegion')?.addEventListener('change',event=>shareAreaFromView(event.target.value,''));
  $('#choroplethDistrict')?.addEventListener('change',event=>shareAreaFromView($('#choroplethRegion').value,event.target.value));
  document.addEventListener('statgate:rank-area-change',event=>shareAreaFromView(event.detail.region,event.detail.district));
  document.addEventListener('statgate:report-window-changed',event=>{
    currentWindowRows=event.detail.all_rows||event.detail.rows||[];
    const areaChanged=updateAreaOptions(event.detail.all_rows||event.detail.rows||[]);
    if(areaChanged){
      window.statgateUseReportWindow(event.detail.window_end,globalRegion.value,globalDistrict.value).catch(error=>window.alert(error.message));
      return;
    }
    document.dispatchEvent(new CustomEvent('statgate:shared-area-changed',{detail:{region:globalRegion.value,district:globalDistrict.value,rows:currentWindowRows}}));
    const mapWindow=$('#choroplethWindow');
    if(mapWindow&&mapWindow.value!==event.detail.window_end){mapWindow.value=event.detail.window_end;mapWindow.dispatchEvent(new Event('change'))}
    if(globalRegion.value){const mapRegion=$('#mapRegion');if(mapRegion){mapRegion.value=globalRegion.value;$('#mapDistrict')?.dispatchEvent(new Event('change'))}}
    if(!$('#facilityMapPanel')||!$('#facilityPointMapPanel')?.classList.contains('hidden'))$('#reloadFacilityMap')?.click();
    if($('#view-reconciliation').classList.contains('active'))load().catch(error=>$('#reconciliationWindow').textContent=error.message);
    if($('#view-debriefs').classList.contains('active'))document.querySelector('[data-view="debriefs"]')?.click();
  });
  document.addEventListener('statgate:shared-area-changed',event=>{
    const overviewRegion=$('#regionFilter');
    if(overviewRegion)overviewRegion.value=event.detail.region;
    const explorerRegion=$('.regionFilter2');
    if(explorerRegion){explorerRegion.value=event.detail.region;explorerRegion.dispatchEvent(new Event('change'))}
    const explorerDistrict=$('.districtFilter2');
    if(explorerDistrict){explorerDistrict.value=event.detail.district;explorerDistrict.dispatchEvent(new Event('change'))}
    const mapRegion=$('#mapRegion');
    if(mapRegion){mapRegion.value=event.detail.region;mapRegion.dispatchEvent(new Event('change'))}
    const mapDistrict=$('#mapDistrict');
    if(mapDistrict){mapDistrict.value=event.detail.district;mapDistrict.dispatchEvent(new Event('change'))}
    const debriefRegion=$('#debriefRegion');
    if(debriefRegion){debriefRegion.value=event.detail.region;debriefRegion.dispatchEvent(new Event('change'))}
    const trendRegion=$('#trendRegion');
    if(trendRegion){trendRegion.value=event.detail.region;trendRegion.dispatchEvent(new Event('change'))}
    const historyRegion=$('#historyRegion');
    if(historyRegion){historyRegion.value=event.detail.region;historyRegion.dispatchEvent(new Event('change'))}
    const historyDistrict=$('#historyDistrict');
    if(historyDistrict){historyDistrict.value=event.detail.district;historyDistrict.dispatchEvent(new Event('change'))}
    if($('#view-reconciliation').classList.contains('active'))load().catch(error=>$('#reconciliationWindow').textContent=error.message);
    if($('#view-debriefs').classList.contains('active'))document.querySelector('[data-view="debriefs"]')?.click();
  });
  function card(label,value,note,band=''){const color={red:'#c00000',amber:'#956300',green:'#286a31'}[band];return `<article class="metric card"${color?` style="border-top:3px solid ${color}"`:''}><div class="metric-top">${label}</div><div class="metric-value">${value}</div><div class="metric-foot">${note}</div></article>`}
  function downloadCsv(filename,columns,rows){const safe=value=>typeof value==='string'&&/^[\t\r\n ]*[=+\-@]/.test(value)?`'${value}`:value;const text=[columns,...rows.map(row=>columns.map(key=>safe(row[key]??'')))].map(row=>row.map(value=>JSON.stringify(value??'')).join(',')).join('\r\n');const link=document.createElement('a');link.href=URL.createObjectURL(new Blob([text],{type:'text/csv;charset=utf-8'}));link.download=filename;link.click();setTimeout(()=>URL.revokeObjectURL(link.href),1000)}
  function headerFor(key){return key.replaceAll('_',' ').replace(/\b\w/g,char=>char.toUpperCase())}
  function setHeaders(table,columns){table.querySelector('thead').innerHTML=`<tr>${columns.map(key=>`<th>${escape(headerFor(key))}</th>`).join('')}</tr>`}
  function renderEffortRows(){
    const sorted=[...effortRows].sort((a,b)=>{
      const av=a[effortSortKey],bv=b[effortSortKey];
      if(av==null)return bv==null?0:1;
      if(bv==null)return -1;
      const order=typeof av==='number'&&typeof bv==='number'?av-bv:String(av).localeCompare(String(bv),undefined,{numeric:true,sensitivity:'base'});
      return effortSortDescending?-order:order;
    });
    const body=$('#facilityEffortRows');
    body.innerHTML=sorted.map(row=>`<tr>${effortColumns.map(key=>`<td>${numberOrText(row[key])}</td>`).join('')}</tr>`).join('')||`<tr><td colspan="${effortColumns.length}" class="empty">No report rows available.</td></tr>`;
  }
  $('#facilityEffortRows').closest('table').querySelector('thead').addEventListener('click',event=>{
    const cell=event.target.closest('th[data-sort-key]');
    if(!cell)return;
    if(effortSortKey===cell.dataset.sortKey)effortSortDescending=!effortSortDescending;
    else{effortSortKey=cell.dataset.sortKey;effortSortDescending=false}
    renderEffortRows();
  });
  async function load(){
    const params=new URLSearchParams({window_end:globalWindow.value||''});
    if(globalRegion.value)params.set('region',globalRegion.value);
    if(globalDistrict.value)params.set('district',globalDistrict.value);
    const response=await fetch('/api/reconciliation?'+params);
    const data=await response.json();
    if(!response.ok)throw Error(data.error||'Could not load reconciliation report.');
    const spec=data.spec;
    $('#reconciliationTitle').textContent=spec.title;
    $('#districtTitle').textContent=spec.tables.find(table=>table.id==='district_summary').title;
    $('#districtNote').textContent=spec.tables.find(table=>table.id==='district_summary').subtitle_note;
    $('#dropoffTitle').textContent=spec.tables.find(table=>table.id==='dropoff_followup').title;
    $('#dropoffNote').textContent=spec.tables.find(table=>table.id==='dropoff_followup').subtitle_note;
    const effortSpec=spec.tables.find(table=>table.id==='facility_effort');
    $('#effortTitle').textContent=effortSpec.title;
    $('#effortNote').textContent=effortSpec.subtitle_note;
    const sourceSpec=spec.tables.find(table=>table.id==='source_reconciliation');
    $('#sourceTitle').textContent=sourceSpec.title;
    $('#sourceNote').textContent=sourceSpec.subtitle_note;
    const compareSpec=spec.tables.find(table=>table.id==='source_comparison');
    $('#sourceCompareTitle').textContent=compareSpec.title;
    $('#sourceCompareNote').textContent=compareSpec.subtitle_note;
    setHeaders($('#reconciliationRows').closest('table'),spec.tables.find(table=>table.id==='district_summary').columns);
    setHeaders($('#dropoffRows').closest('table'),spec.tables.find(table=>table.id==='dropoff_followup').columns);
    setHeaders($('#sourceRows').closest('table'),sourceSpec.columns);
    setHeaders($('#sourceCompareRows').closest('table'),compareSpec.columns);
    $('#reconciliationWindow').textContent=`Reporting window: ${data.window||'No report available'}${data.window_end?` | ended ${data.window_end}`:''}`;
    cards.innerHTML=spec.kpis.map(item=>{
      const value=item.numerator?data.total_facilities?data[item.numerator]/data[item.denominator]:null:data[item.value];
      const formatted=item.numerator||item.format==='percent'?percent(value):item.format==='points'?value==null?'No data':`${value>0?'+':''}${(value*100).toFixed(1)} pp`:number(value);
      const note=item.target?`Target ${percent(data.target??item.target)} |  ${spec.methodology.active_share}`:item.id==='active_rate_variance'?`Difference from ${percent(data.target)} target`:item.id==='mapped_facilities'?spec.methodology.facility_match:item.id==='missing_coordinates'?'Master facility records':item.id==='capture_variance'||item.id==='tablet_accountability'?spec.methodology.external_sources:'Latest eRegister reporting window';
      const band=Array.isArray(item.bands)&&value!=null?item.bands.find(rule=>(rule.gte==null||value>=rule.gte)&&(rule.lt==null||value<rule.lt))?.id:'';
      return card(item.label,formatted,escape(note),band);
    }).join('');
    const districtColumns=spec.tables.find(table=>table.id==='district_summary').columns;
    $('#reconciliationRows').innerHTML=data.districts.map(row=>`<tr>${districtColumns.map(key=>{const value=key==='district'?`<button type="button" class="text-button" data-area-drill data-region="${escape(row.region)}" data-district="${escape(row.district)}" title="Filter all views to this district" style="border:0;background:none;padding:0;color:#276696;text-decoration:underline;cursor:pointer;font:inherit">${escape(row.district)}</button>`:key==='active_share'||key==='median_rate'?percent(row[key]):numberOrText(row[key]);const color=key==='asset_variance'&&row[key]!=null&&row[key]!==0?'#c00000':key==='asset_status'&&row[key]==='Balanced'?'#286a31':'';return `<td${color?` style="color:${color};font-weight:700"`:''}>${value}</td>`}).join('')}</tr>`).join('')||`<tr><td colspan="${districtColumns.length}" class="empty">No report rows available.</td></tr>`;
    $('#reconciliationRows').querySelectorAll('[data-area-drill]').forEach(button=>button.addEventListener('click',()=>{
      globalRegion.value=button.dataset.region;
      globalDistrict.value=button.dataset.district;
      applySharedArea().catch(error=>window.alert(error.message));
    }));
    effortColumns=effortSpec.columns;
    effortRows=data.facility_effort||[];
    const effortTable=$('#facilityEffortRows').closest('table');
    effortTable.querySelector('thead').innerHTML=`<tr>${effortColumns.map(key=>`<th data-sort-key="${escape(key)}" title="Click to sort" style="cursor:pointer">${escape(headerFor(key))}${effortSortKey===key?(effortSortDescending?' ▼':' ▲'):''}</th>`).join('')}</tr>`;
    renderEffortRows();
    const sourceColumns=sourceSpec.columns;
    $('#sourceRows').innerHTML=(data.source_reconciliation||[]).map(row=>`<tr>${sourceColumns.map(key=>`<td>${key==='value'&&row.metric==='Accountability rate'?percent(row[key]):numberOrText(row[key])}</td>`).join('')}</tr>`).join('')||`<tr><td colspan="${sourceColumns.length}" class="empty">No additional-source data is available.</td></tr>`;
    const compareColumns=compareSpec.columns;
    $('#sourceCompareRows').innerHTML=(data.source_comparison||[]).map(row=>`<tr>${compareColumns.map(key=>`<td>${numberOrText(row[key])}</td>`).join('')}</tr>`).join('')||`<tr><td colspan="${compareColumns.length}" class="empty">No district report rows are available.</td></tr>`;
    const causes=spec.tables.find(table=>table.id==='dropoff_followup').root_cause_values;
    const causeColors=['#276696','#d59618','#6a8f3a','#8b6ca8','#c05c56','#aeb9c4'];
    const districtCauses=new Map();
    for(const facility of data.dropoff_facilities||[]){
      const districtLabel=[facility.region,facility.district].filter(Boolean).join(' / ');
      const group=districtCauses.get(districtLabel)||new Map();
      group.set(facility.cause,(group.get(facility.cause)||0)+1);
      districtCauses.set(districtLabel,group);
    }
    const rankedDistricts=[...districtCauses].map(([district,counts])=>({district,counts,total:[...counts.values()].reduce((sum,count)=>sum+count,0)})).sort((a,b)=>b.total-a.total).slice(0,12);
    const causeLegend=`<div style="display:flex;flex-wrap:wrap;gap:8px 14px;margin-bottom:14px">${causes.map((cause,index)=>`<span style="font-size:11px"><i style="display:inline-block;width:9px;height:9px;border-radius:50%;background:${causeColors[index]};margin-right:5px"></i>${escape(cause)}</span>`).join('')}</div>`;
    const causeBars=rankedDistricts.map(item=>`<div style="display:grid;grid-template-columns:minmax(100px,170px) 1fr 34px;align-items:center;gap:10px;margin:8px 0"><strong style="font-size:11px;overflow:hidden;text-overflow:ellipsis">${escape(item.district)}</strong><div style="display:flex;height:16px;border-radius:3px;overflow:hidden;background:#eef1f4">${causes.map((cause,index)=>{const count=item.counts.get(cause)||0;return count?`<span title="${escape(cause)}: ${count} (${(count/item.total*100).toFixed(1)}%)" style="width:${count/item.total*100}%;background:${causeColors[index]}"></span>`:''}).join('')}</div><span style="font-size:11px;text-align:right">${number(item.total)}</span></div>`).join('');
    $('#dropoffCauseChart').innerHTML=rankedDistricts.length?causeLegend+causeBars:'<p class="panel-sub">No follow-up facilities are available in this window.</p>';
    const followupColumns=spec.tables.find(table=>table.id==='dropoff_followup').columns;
    $('#dropoffRows').innerHTML=(data.dropoff_facilities||[]).map((row,index)=>`<tr>${followupColumns.map(key=>key==='root_cause'?`<td><select data-cause-index="${index}" aria-label="Root cause for ${escape(row.facility)}">${causes.map(cause=>`<option ${row.cause===cause?'selected':''}>${escape(cause)}</option>`).join('')}</select></td>`:`<td>${escape(row[key==='root_cause'?'cause':key])}</td>`).join('')}</tr>`).join('')||`<tr><td colspan="${followupColumns.length}" class="empty">No follow-up facilities in this reporting window.</td></tr>`;
    document.querySelectorAll('[data-cause-index]').forEach(select=>select.addEventListener('change',async()=>{const row=data.dropoff_facilities[Number(select.dataset.causeIndex)];select.disabled=true;try{const result=await fetch('/api/reconciliation/dropoff-cause',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({...row,cause:select.value})});const saved=await result.json();if(!result.ok)throw Error(saved.error||'Could not save root cause');row.cause=saved.cause;await load()}catch(error){select.value=row.cause;window.alert(error.message)}finally{select.disabled=false}}));
    $('#reconciliationCsv').onclick=()=>downloadCsv(`statgate-district-reconciliation-${data.window_end||'latest'}.csv`,districtColumns,data.districts);
    $('#facilityEffortCsv').onclick=()=>downloadCsv(`statgate-facility-effort-${data.window_end||'latest'}.csv`,effortColumns,data.facility_effort||[]);
    $('#dropoffCsv').onclick=()=>downloadCsv(`statgate-dropoff-follow-up-${data.window_end||'latest'}.csv`,followupColumns,(data.dropoff_facilities||[]).map(row=>({...row,root_cause:row.cause})));
    $('#sourceCsv').onclick=()=>downloadCsv(`statgate-source-availability-${data.window_end||'latest'}.csv`,sourceColumns,data.source_reconciliation||[]);
    $('#sourceCompareCsv').onclick=()=>downloadCsv(`statgate-source-comparison-${data.window_end||'latest'}.csv`,compareColumns,data.source_comparison||[]);
  }
  entry.onclick=()=>{document.querySelectorAll('.nav').forEach(item=>item.classList.toggle('active',item===entry));document.querySelectorAll('.view').forEach(item=>item.classList.toggle('active',item===view));$('#crumb').textContent='Data reconciliation';load().catch(error=>$('#reconciliationWindow').textContent=error.message)};
  syncReportingWindows().catch(()=>{});
})();
