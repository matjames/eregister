(()=>{
'use strict';
const $=selector=>document.querySelector(selector);
const windowSelect=$('#choroplethWindow');
const regionSelect=$('#choroplethRegion');
const districtSelect=document.createElement('select');
const levelSelect=$('#choroplethLevel');
const metricSelect=$('#choroplethMetric');
const frame=$('#choroplethFrame');
const facilityFrame=$('#facilityMapFrame');
const status=$('#choroplethStatus');
const panel=$('#choroplethDrilldown');
const choroplethPanel=frame.closest('.panel');
const facilityMapPanel=facilityFrame.closest('.panel');
const flaggedStatuses=new Set(['Dropped off','Silent','At risk']);
const facilitiesCsvLink=document.createElement('a');
facilitiesCsvLink.id='downloadChoroplethFacilitiesCsv';
facilitiesCsvLink.className='preview-btn';
facilitiesCsvLink.textContent='Download facilities CSV';
facilitiesCsvLink.href='/api/choropleth/facilities.csv';
$('#downloadChoroplethCsv').insertAdjacentElement('afterend',facilitiesCsvLink);
districtSelect.id='choroplethDistrict';
districtSelect.setAttribute('aria-label','District');
districtSelect.append(new Option('All districts',''));
const districtLabel=document.createElement('label');
districtLabel.htmlFor=districtSelect.id;
districtLabel.textContent='District';
regionSelect.insertAdjacentElement('afterend',districtLabel);
districtLabel.insertAdjacentElement('afterend',districtSelect);

function setupMapModes(){
  const titleRow=$('#view-map .title-row');
  choroplethPanel.id='submissionMapPanel';
  facilityMapPanel.id='facilityPointMapPanel';
  choroplethPanel.setAttribute('role','tabpanel');
  facilityMapPanel.setAttribute('role','tabpanel');
  const tabs=document.createElement('div');
  tabs.className='filterbar';
  tabs.setAttribute('role','tablist');
  tabs.setAttribute('aria-label','Map type');
  tabs.style.marginTop='12px';
  const modes=[
    {id:'choropleth',label:'Submission choropleth'},
    {id:'facilities',label:'Facility locations'},
  ];
  const buttons=new Map();
  for(const mode of modes){
    const button=document.createElement('button');
    button.type='button';
    button.className=mode.id==='choropleth'?'upload':'preview-btn';
    button.setAttribute('role','tab');
    button.setAttribute('aria-selected',String(mode.id==='choropleth'));
    button.setAttribute(
      'aria-controls',
      mode.id==='choropleth'?'submissionMapPanel':'facilityPointMapPanel'
    );
    button.textContent=mode.label;
    button.addEventListener('click',()=>selectMapMode(mode.id));
    buttons.set(mode.id,button);
    tabs.appendChild(button);
  }
  titleRow.appendChild(tabs);
  facilityMapPanel.classList.add('hidden');

  function selectMapMode(mode){
    const showChoropleth=mode==='choropleth';
    choroplethPanel.classList.toggle('hidden',!showChoropleth);
    facilityMapPanel.classList.toggle('hidden',showChoropleth);
    for(const [id,button] of buttons){
      button.setAttribute('aria-selected',String(id===mode));
      button.classList.toggle('upload',id===mode);
      button.classList.toggle('preview-btn',id!==mode);
    }
    if(showChoropleth){
      if(windowSelect.options.length)loadMap();
      else loadOptions();
    }else{
      document.dispatchEvent(new Event('statgate:facility-map-requested'));
    }
  }
}

function queryParams(){
  const params=new URLSearchParams();
  if(windowSelect.value)params.set('window_end',windowSelect.value);
  if(levelSelect.value)params.set('level',levelSelect.value);
  if(metricSelect.value)params.set('metric',metricSelect.value);
  if(regionSelect.value)params.set('region',regionSelect.value);
  if(districtSelect.value)params.set('district',districtSelect.value);
  return params;
}

function updateDownloads(params){
  const query=params.toString();
  const suffix=query?'?'+query:'';
  $('#downloadChoroplethPng').href='/api/choropleth.png'+suffix;
  $('#downloadChoroplethCsv').href='/api/choropleth.csv'+suffix;
  facilitiesCsvLink.href='/api/choropleth/facilities.csv'+suffix;
  const htmlParams=new URLSearchParams(params);
  htmlParams.set('download','1');
  $('#downloadChoroplethHtml').href='/api/choropleth?'+htmlParams.toString();
}

function loadMap(){
  if(!windowSelect.value)return;
  const params=queryParams();
  updateDownloads(params);
  status.textContent='Building map from the selected reporting window and current region and district filters.';
  frame.src='/api/choropleth?'+params.toString();
  panel.classList.add('hidden');
}

frame.addEventListener('load',()=>{
  try{
    const doc=frame.contentDocument;
    if(doc&&doc.title)status.textContent=doc.title;
    else if(doc&&doc.body){
      try{
        const response=JSON.parse(doc.body.textContent||'{}');
        status.textContent=response.error||'Map loaded.';
      }catch(error){
        status.textContent=`Map response could not be parsed: ${error.message}`;
      }
    }
  }catch(error){
    status.textContent=`Map response could not be read: ${error.message}`;
  }
});

async function loadOptions(){
  status.textContent='Loading reporting windows and regions.';
  try{
    const response=await fetch('/api/choropleth/options');
    const data=await response.json();
    if(!response.ok)throw new Error(data.error||'Could not load map options.');
    const windows=data.windows||[];
    windowSelect.replaceChildren(...windows.map(item=>{
      const option=document.createElement('option');
      option.value=item.window_end;
      option.textContent=`${item.window||item.window_end} (${item.facilities.toLocaleString()} facilities)`;
      return option;
    }));
    regionSelect.replaceChildren(new Option('All regions',''));
    for(const region of data.regions||[])regionSelect.add(new Option(region,region));
    if(data.default_window_end)windowSelect.value=window.statgateGlobalWindowEnd||data.default_window_end;
    if(!windows.length){
      status.textContent='No reporting windows are available yet.';
      return;
    }
    loadMap();
  }catch(error){
    status.textContent=error.message;
  }
}

function addCell(row,value){
  const cell=document.createElement('td');
  cell.textContent=value==null?'—':String(value);
  row.appendChild(cell);
}

function showDrilldown(data){
  const area=data.district?`${data.district}, ${data.region}`:data.region;
  $('#choroplethDrilldownTitle').textContent=`Facility breakdown: ${area}`;
  const shown=data.facilities||[];
  $('#choroplethDrilldownSummary').textContent=
    `${data.window} · ${data.facility_count.toLocaleString()} facilities · `+
    `${data.flagged_count.toLocaleString()} flagged for follow-up`+
    (data.facilities_truncated?` · showing ${shown.length.toLocaleString()} facilities`:'');
  const tbody=$('#choroplethDrilldownRows');
  tbody.replaceChildren();
  for(const facility of shown){
    const row=document.createElement('tr');
    addCell(row,facility.facility);
    addCell(row,facility.district);
    addCell(row,facility.status);
    addCell(row,facility.rate==null?'No data':`${(facility.rate*100).toFixed(1)}%`);
    addCell(row,facility.days_since_last);
    const action=flaggedStatuses.has(facility.status)
      ?facility.risk_reason||`Follow up: ${facility.status}`
      :'No priority status';
    addCell(row,action);
    tbody.appendChild(row);
  }
  if(!shown.length){
    const row=document.createElement('tr');
    const cell=document.createElement('td');
    cell.colSpan=6;
    cell.textContent='No facility records are available for this area and reporting window.';
    row.appendChild(cell);
    tbody.appendChild(row);
  }
  panel.classList.remove('hidden');
}

async function openDrilldown(area){
  if(typeof area.region!=='string'||!area.region.trim())return;
  const params=queryParams();
  params.set('region',area.region);
  if(area.level==='district'&&typeof area.district==='string'&&area.district.trim()){
    params.set('district',area.district);
  }
  status.textContent='Loading the selected area breakdown and priority follow-up list.';
  try{
    const response=await fetch('/api/choropleth/drilldown?'+params.toString());
    const data=await response.json();
    if(!response.ok)throw new Error(data.error||'Could not load the selected area breakdown.');
    showDrilldown(data);
    status.textContent='Area breakdown uses the same reporting window and selected region or district as the map.';
    panel.scrollIntoView({behavior:'smooth',block:'start'});
  }catch(error){
    status.textContent=error.message;
    panel.classList.add('hidden');
  }
}

window.addEventListener('message',event=>{
  if(event.origin!==location.origin||event.source!==frame.contentWindow)return;
  const data=event.data;
  if(!data||data.type!=='statgate-choropleth-scope'||!['district','region'].includes(data.level))return;
  openDrilldown(data);
});

function applySharedArea(region,district,rows){
  const districts=[...new Set((rows||[]).filter(row=>!region||row.region===region).map(row=>row.district).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
  districtSelect.replaceChildren(new Option('All districts',''),...districts.map(value=>new Option(value,value)));
  districtSelect.disabled=!region;
  regionSelect.value=region||'';
  districtSelect.value=districts.includes(district)?district:'';
  loadMap();
}
document.addEventListener('statgate:report-window-changed',event=>{
  applySharedArea(regionSelect.value,districtSelect.value,event.detail.all_rows||[]);
});
document.addEventListener('statgate:shared-area-changed',event=>{
  applySharedArea(event.detail.region,event.detail.district,event.detail.rows||[]);
});

$('#reloadChoropleth').addEventListener('click',loadMap);
districtSelect.addEventListener('change',loadMap);
for(const select of [windowSelect,regionSelect,levelSelect,metricSelect]){
  select.addEventListener('change',loadMap);
}
$('#closeChoroplethDrilldown').addEventListener('click',()=>panel.classList.add('hidden'));
document.addEventListener('statgate:view-changed',event=>{
  if(event.detail==='map'){
    if(!choroplethPanel.classList.contains('hidden')){
      if(windowSelect.options.length)loadMap();
      else loadOptions();
    }
  }
});
document.addEventListener('statgate:facility-map-requested',()=>{
  if(!facilityMapPanel.classList.contains('hidden')){
    $('#reloadFacilityMap').click();
  }
});
setupMapModes();
loadOptions();
})();
