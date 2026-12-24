"use strict";
const $ = (id) => document.getElementById(id);
const OFFICIAL_RPAS = ["1","2","3","4","5","6"];
const state = {peso:[],revisao:[],filtered:[],charts:{},exports:{},map:null,mapLayer:null,mapData:[]};
const MAP_CACHE_KEY="central_demo_geocode_v1";
let selectedPeriods = new Set();
let dataLoading = false;
const loadingDelay = (ms = 70) => new Promise(resolve => setTimeout(resolve, ms));

const text = (v)=>String(v??"").trim();
const norm = (v)=>text(v).normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/\s+/g," ").trim().toUpperCase();
const osKey=(v)=>norm(v).replace(/\.0$/,"");
const osParts=(v)=>text(v).split("/").map(osKey).filter(Boolean);
const fmtInt=(n)=>new Intl.NumberFormat("pt-BR",{maximumFractionDigits:0}).format(n||0);
const fmtPct=(n)=>(Number.isFinite(n)?n:0).toLocaleString("pt-BR",{minimumFractionDigits:1,maximumFractionDigits:1})+"%";
const escapeHtml=(s)=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#039;"}[c]));

function isoDate(d){if(!d||isNaN(d))return"";return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;}
function displayDate(d){return d&&!isNaN(d)?d.toLocaleDateString("pt-BR"):"-";}

function readDataset(buffer){
  return window.CMDataEngine.readWorkbookDataset(buffer, XLSX);
}
function mergeDatasets(datasets){
  return window.CMDataEngine.mergeWorkbookDatasets(datasets).dataset;
}

function buildPesoByOs(){
  const map=new Map();
  state.peso.forEach(p=>osParts(p.os).forEach(k=>{if(k&&!map.has(k))map.set(k,p);}));
  return map;
}
function streetKey(v){return norm(v);}
function isCollected(r){return norm(r.status)==="COLETADO";}
function isNotDone(r){return norm(r.status)==="NAO COLETADO SEM JUSTIFICATIVA";}
function isDeviation(r){return norm(r.status)==="DESVIO";}
function isPfr(r){return norm(r.status)==="PARADA FORA DE ROTA";}

function setupFilters(){
  const dates=state.revisao.map(r=>r.date).filter(Boolean).sort((a,b)=>a-b);
  if(dates.length){$("filterStart").value=isoDate(dates[0]);$("filterEnd").value=isoDate(dates.at(-1));$("periodBadge").textContent=`${displayDate(dates[0])} a ${displayDate(dates.at(-1))}`;}
  fillSelect("filterRpa",OFFICIAL_RPAS);
  const pesoByOs=buildPesoByOs();
  fillSelect("filterDriver",[...new Set(state.revisao.map(r=>pesoByOs.get(osKey(r.os))?.driver).filter(Boolean))].sort((a,b)=>a.localeCompare(b,"pt-BR")));
  fillSelect("filterStatus",[...new Set(state.revisao.map(r=>text(r.status)).filter(Boolean))].sort((a,b)=>a.localeCompare(b,"pt-BR")));
}
function fillSelect(id,values){const el=$(id),cur=el.value;el.innerHTML='<option value="">Todos</option>'+values.map(v=>`<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join("");if(values.includes(cur))el.value=cur;}
function applyFilters(){
  const start=$("filterStart").value,end=$("filterEnd").value,rpa=norm($("filterRpa").value),driver=norm($("filterDriver").value),status=norm($("filterStatus").value),street=norm($("filterStreet").value),os=norm($("filterOs").value);
  const pesoByOs=buildPesoByOs();
  state.filtered=state.revisao.map(r=>({...r,driver:pesoByOs.get(osKey(r.os))?.driver||"Não localizado",route:pesoByOs.get(osKey(r.os))?.route||""}))
    .filter(r=>{const d=isoDate(r.date);return(!start||d>=start)&&(!end||d<=end)&&(!rpa||norm(r.rpa)===rpa)&&(!driver||norm(r.driver)===driver)&&(!status||norm(r.status)===status)&&(!street||norm(r.address).includes(street))&&(!os||norm(r.os).includes(os));});
  render();
}

function aggregateStreets(){
  const m=new Map();
  state.filtered.forEach(r=>{
    if(!text(r.address))return;
    const k=streetKey(r.address);
    if(!m.has(k))m.set(k,{street:text(r.address),rpas:new Set(),os:new Set(),rows:0,collected:0,notDone:0,deviations:0,pfr:0,drivers:new Set()});
    const g=m.get(k);g.rows++;if(r.rpa)g.rpas.add(r.rpa);if(r.os)g.os.add(osKey(r.os));if(r.driver&&r.driver!=="Não localizado")g.drivers.add(r.driver);
    if(isCollected(r))g.collected++;if(isNotDone(r))g.notDone++;if(isDeviation(r))g.deviations++;if(isPfr(r))g.pfr++;
  });
  return [...m.values()].map(g=>({...g,osCount:g.os.size,rpaLabel:[...g.rpas].sort().join(", ")||"-",driverCount:g.drivers.size,problems:g.notDone+g.deviations+g.pfr,execution:(g.collected+g.notDone)?g.collected/(g.collected+g.notDone)*100:0}));
}
function aggregateDriverStreet(){
  const m=new Map();
  state.filtered.filter(isCollected).forEach(r=>{if(!r.address||!r.driver||r.driver==="Não localizado")return;const k=`${norm(r.driver)}|${streetKey(r.address)}|${norm(r.rpa)}`;if(!m.has(k))m.set(k,{driver:r.driver,street:r.address,rpa:r.rpa||"-",os:new Set(),collected:0});const g=m.get(k);g.collected++;if(r.os)g.os.add(osKey(r.os));});
  return [...m.values()].map(g=>({...g,osCount:g.os.size})).sort((a,b)=>b.collected-a.collected);
}
function aggregateRpaStreet(){
  const m=new Map();
  state.filtered.forEach(r=>{if(!r.address||!OFFICIAL_RPAS.includes(norm(r.rpa)))return;const k=`${norm(r.rpa)}|${streetKey(r.address)}`;if(!m.has(k))m.set(k,{rpa:r.rpa,street:r.address,os:new Set(),collected:0,problems:0});const g=m.get(k);if(r.os)g.os.add(osKey(r.os));if(isCollected(r))g.collected++;if(isNotDone(r)||isDeviation(r)||isPfr(r))g.problems++;});
  return [...m.values()].map(g=>({...g,osCount:g.os.size})).sort((a,b)=>Number(a.rpa)-Number(b.rpa)||b.osCount-a.osCount);
}
// As vias da amostra têm pontos ilustrativos. Não consultar o geocodificador para estes nomes.
function loadMapCache() {
  let cache = {};
  try { cache = JSON.parse(localStorage.getItem(MAP_CACHE_KEY) || "{}") || {}; } catch {}
  const points = [
    [-8.056,-34.881], [-8.028,-34.884], [-8.025,-34.925], [-8.048,-34.943],
    [-8.082,-34.929], [-8.113,-34.907], [-8.062,-34.89], [-8.019,-34.896],
    [-8.037,-34.918], [-8.058,-34.937], [-8.09,-34.944], [-8.119,-34.896],
    [-8.05,-34.895], [-8.048,-34.953],
  ];
  points.forEach(([lat, lon], i) => {
    cache["VIA DEMO " + String(i + 1).padStart(2, "0")] = { lat, lon };
  });
  return cache;
}
function saveMapCache(c){try{localStorage.setItem(MAP_CACHE_KEY,JSON.stringify(c));}catch(e){console.warn(e);}}
function initTerritorialMap(){if(state.map||typeof L==="undefined")return;const c=window.TERRITORIAL_MAP_CONFIG||{};state.map=L.map("territorialMap").setView(c.center||[-8.0476,-34.8770],c.zoom||12);L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png",{maxZoom:19,attribution:"&copy; OpenStreetMap contributors"}).addTo(state.map);state.mapLayer=L.layerGroup().addTo(state.map);}
function mapVisible(r){return(r.collected&&$("mapShowCollected").checked)||(r.notDone&&$("mapShowNotDone").checked)||(r.deviations&&$("mapShowDeviation").checked)||(r.pfr&&$("mapShowPfr").checked);}
function mapColor(r){if(r.pfr&&$("mapShowPfr").checked)return"#c2413a";if(r.deviations&&$("mapShowDeviation").checked)return"#b7791f";if(r.notDone&&$("mapShowNotDone").checked)return"#7c3aed";return"#15803d";}
function renderTerritorialMap(streets){initTerritorialMap();if(!state.map)return;state.mapData=streets;state.mapLayer.clearLayers();const cache=loadMapCache(),bounds=[];let visible=0,located=0;streets.forEach(r=>{if(!mapVisible(r))return;visible++;const g=cache[norm(r.street)];if(!g||!Number.isFinite(g.lat)||!Number.isFinite(g.lon))return;located++;const color=mapColor(r);L.circleMarker([g.lat,g.lon],{radius:Math.max(7,Math.min(18,7+Math.sqrt(r.rows))),color,fillColor:color,fillOpacity:.68,weight:2}).bindPopup(`<strong>${escapeHtml(r.street)}</strong><br>RPA: ${escapeHtml(r.rpaLabel)}<br>O.S.: <b>${fmtInt(r.osCount)}</b> · Registros: <b>${fmtInt(r.rows)}</b><br>Coletados: <b>${fmtInt(r.collected)}</b> · Não realizados: <b>${fmtInt(r.notDone)}</b><br>Desvios: <b>${fmtInt(r.deviations)}</b> · PFR: <b>${fmtInt(r.pfr)}</b><br>Motoristas: <b>${fmtInt(r.driverCount)}</b> · Execução: <b>${fmtPct(r.execution)}</b>`).addTo(state.mapLayer);bounds.push([g.lat,g.lon]);});$("mapStatus").textContent=`${fmtInt(located)} de ${fmtInt(visible)} ruas visíveis localizadas.`;
  const geoBtn=$("geocodeVisibleBtn");
  if(geoBtn){
    const pending=streets.filter(r=>mapVisible(r)&&!cache[norm(r.street)]).length;
    const batch=Math.min(pending,(window.TERRITORIAL_MAP_CONFIG?.maxGeocodesPerRun||160));
    geoBtn.textContent=pending?`Localizar próximas ${batch} ruas`:"Ruas processadas";
    geoBtn.disabled=pending===0;
  }$("mapCacheStatus").textContent=`Cache: ${fmtInt(Object.keys(cache).length)} endereços.`;if(bounds.length&&located<=80)state.map.fitBounds(bounds,{padding:[25,25],maxZoom:15});setTimeout(()=>state.map.invalidateSize(),50);}
async function geocodeStreet(street){const c=window.TERRITORIAL_MAP_CONFIG||{},q=`${street}, ${c.cityQuery||"Recife, Pernambuco, Brasil"}`,u=`https://nominatim.openstreetmap.org/search?format=jsonv2&limit=1&countrycodes=br&q=${encodeURIComponent(q)}`,r=await fetch(u,{headers:{Accept:"application/json"}});if(!r.ok)throw new Error(`HTTP ${r.status}`);const d=await r.json();if(!d.length)return null;return{lat:Number(d[0].lat),lon:Number(d[0].lon),displayName:d[0].display_name||q};}
const wait=ms=>new Promise(r=>setTimeout(r,ms));
function showMapLoading(total){
  $("dataLoadingSteps")?.classList.add("hidden");
  $("mapLoadingDetail")?.classList.remove("hidden");
  $("loadingEyebrow").textContent="MAPA TERRITORIAL";
  $("loadingTitle").textContent="Localizando ruas no mapa...";
  $("loadingMessage").textContent="As ruas são localizadas uma a uma e salvas em cache para não repetir o processo.";
  $("loadingProgressBar").style.width="0%";
  $("mapLoadingCounter").textContent=`0 / ${total} ruas`;
  $("mapLoadingCurrent").textContent="Preparando localização...";
  $("mapLoadingFound").textContent="0 localizadas até agora";
  $("loadingFooter").textContent="O mapa será atualizado durante o processo. Pode deixar a Central trabalhar.";
  window.CMLoadingExperience?.start();
  $("loadingOverlay").classList.remove("hidden");
  document.body.classList.add("is-loading");
}
function updateMapLoading(done,total,current,found){
  const pct=total?Math.min(100,(done/total)*100):0;
  $("loadingProgressBar").style.width=`${pct}%`;
  $("mapLoadingCounter").textContent=`${done} / ${total} ruas`;
  $("mapLoadingCurrent").textContent=current?`Agora: ${current}`:"Finalizando...";
  $("mapLoadingFound").textContent=`${found} localizadas até agora`;
}
function hideMapLoading(){
  window.CMLoadingExperience?.stop();
  $("loadingOverlay").classList.add("hidden");
  document.body.classList.remove("is-loading");
}
async function geocodeVisibleStreets(){
  if (!confirm("A localização envia os nomes das ruas visíveis ao Nominatim, do OpenStreetMap. Use somente endereços públicos. Continuar?")) return;
  const streets=state.mapData.filter(mapVisible);
  if(!streets.length)return toast("Não há ruas no recorte atual.");
  const cache=loadMapCache();
  // Endereços marcados notFound também ficam em cache; não são repetidos em toda rodada.
  const missing=streets.filter(r=>!cache[norm(r.street)]);
  const c=window.TERRITORIAL_MAP_CONFIG||{};
  const limit=Math.min(missing.length,c.maxGeocodesPerRun||160);
  if(!limit)return toast("Todas as ruas visíveis já foram processadas.");
  const batch=missing.slice(0,limit);
  showMapLoading(limit);
  let found=0;
  try{
    for(let i=0;i<batch.length;i++){
      const x=batch[i];
      updateMapLoading(i,limit,x.street,found);
      try{
        const g=await geocodeStreet(x.street);
        cache[norm(x.street)]=g?{...g,street:x.street,updatedAt:new Date().toISOString()}:{notFound:true,street:x.street,updatedAt:new Date().toISOString()};
        if(g)found++;
        saveMapCache(cache);
      }catch(e){
        console.warn("Falha ao localizar",x.street,e);
      }
      // Atualiza o mapa progressivamente, sem esperar o lote inteiro.
      if((i+1)%8===0||i===batch.length-1)renderTerritorialMap(state.mapData);
      updateMapLoading(i+1,limit,x.street,found);
      if(i<batch.length-1)await wait(c.geocodeDelayMs||1050);
    }
  }finally{
    renderTerritorialMap(state.mapData);
    hideMapLoading();
  }
  const remaining=Math.max(0,missing.length-limit);
  toast(`${found} ruas localizadas nesta rodada${remaining?` · ${remaining} aguardando próxima rodada`:""}.`);
}function render(){
  const rows=state.filtered,streets=aggregateStreets();
  renderTerritorialMap(streets);
  const osCount=new Set(rows.map(r=>osKey(r.os)).filter(Boolean)).size;
  const collected=rows.filter(isCollected).length,notDone=rows.filter(isNotDone).length,dev=rows.filter(isDeviation).length,pfr=rows.filter(isPfr).length;
  const drivers=new Set(rows.map(r=>r.driver).filter(v=>v&&v!=="Não localizado")).size;
  const execution=(collected+notDone)?collected/(collected+notDone)*100:0;
  $("kpis").innerHTML=[
    kpi("Ruas",streets.length,"endereços distintos"),
    kpi("O.S.",osCount,"O.S. distintas"),
    kpi("Coletados",collected,"registros COLETADO"),
    kpi("Não realizados",notDone,"sem justificativa"),
    kpi("Desvios",dev,"STATUS = DESVIO"),
    kpi("PFR",pfr,"paradas fora de rota"),
    kpi("Motoristas",drivers,"identificados via O.S."),
    kpi("Execução",fmtPct(execution),"coletados / (coletados + não realizados)")
  ].join("");

  const topExec=[...streets].sort((a,b)=>b.collected-a.collected).slice(0,15);
  const topOs=[...streets].sort((a,b)=>b.osCount-a.osCount).slice(0,15);
  const topProblems=[...streets].sort((a,b)=>b.problems-a.problems).slice(0,15);
  const topDev=[...streets].sort((a,b)=>b.deviations-a.deviations).slice(0,15);
  barChart("streetExecutionChart",topExec.map(x=>x.street),topExec.map(x=>x.collected),"Coletados");
  barChart("streetOsChart",topOs.map(x=>x.street),topOs.map(x=>x.osCount),"O.S. distintas");
  barChart("streetProblemsChart",topProblems.map(x=>x.street),topProblems.map(x=>x.problems),"Problemas");
  barChart("streetDeviationChart",topDev.map(x=>x.street),topDev.map(x=>x.deviations),"Desvios");

  const ordered=[...streets].sort((a,b)=>b.osCount-a.osCount||b.collected-a.collected);
  $("streetTable").innerHTML=ordered.length?ordered.map(r=>`<tr><td>${escapeHtml(r.street)}</td><td>${escapeHtml(r.rpaLabel)}</td><td>${fmtInt(r.osCount)}</td><td>${fmtInt(r.rows)}</td><td>${fmtInt(r.collected)}</td><td>${fmtInt(r.notDone)}</td><td>${fmtInt(r.deviations)}</td><td>${fmtInt(r.pfr)}</td><td>${fmtInt(r.driverCount)}</td><td>${fmtPct(r.execution)}</td></tr>`).join(""):empty(10);
  state.exports.streets=ordered.map(r=>({Rua:r.street,RPA:r.rpaLabel,OS:r.osCount,Registros:r.rows,Coletados:r.collected,Nao_realizados:r.notDone,Desvios:r.deviations,PFR:r.pfr,Motoristas:r.driverCount,Execucao_pct:r.execution.toFixed(2)}));

  const ds=aggregateDriverStreet().slice(0,250);
  $("driverStreetTable").innerHTML=ds.length?ds.map(r=>`<tr><td>${escapeHtml(r.driver)}</td><td>${escapeHtml(r.street)}</td><td>${escapeHtml(r.rpa)}</td><td>${r.osCount}</td><td>${r.collected}</td></tr>`).join(""):empty(5);
  state.exports.drivers=ds.map(r=>({Motorista:r.driver,Rua:r.street,RPA:r.rpa,OS:r.osCount,Coletados:r.collected}));

  const rs=aggregateRpaStreet();
  $("rpaStreetTable").innerHTML=rs.length?rs.map(r=>`<tr><td>${escapeHtml(r.rpa)}</td><td>${escapeHtml(r.street)}</td><td>${r.osCount}</td><td>${r.collected}</td><td>${r.problems}</td></tr>`).join(""):empty(5);
  state.exports.rpaStreets=rs.map(r=>({RPA:r.rpa,Rua:r.street,OS:r.osCount,Coletados:r.collected,Problemas:r.problems}));

  const deviations=rows.filter(r=>isDeviation(r)||isPfr(r)).sort((a,b)=>(b.date?.getTime?.()||0)-(a.date?.getTime?.()||0));
  $("deviationTable").innerHTML=deviations.length?deviations.map(r=>`<tr><td>${displayDate(r.date)}</td><td>${escapeHtml(r.rpa||"-")}</td><td>${escapeHtml(r.address||"-")}</td><td>${escapeHtml(r.os||"-")}</td><td>${escapeHtml(r.driver||"-")}</td><td>${tag(r.status)}</td><td>${escapeHtml([r.justification,r.occurrence,r.fiscalResponse].filter(Boolean).join(" | ")||"-")}</td></tr>`).join(""):empty(7);
  state.exports.deviations=deviations.map(r=>({Data:isoDate(r.date),RPA:r.rpa,Rua:r.address,OS:r.os,Motorista:r.driver,Status:r.status,Contexto:[r.justification,r.occurrence,r.fiscalResponse].filter(Boolean).join(" | ")}));
}
function kpi(label,value,detail){return`<div class="kpi"><div class="label">${escapeHtml(label)}</div><div class="value">${escapeHtml(value)}</div><div class="detail">${escapeHtml(detail)}</div></div>`;}
function empty(cols){return`<tr><td class="empty" colspan="${cols}">Sem dados para o recorte selecionado.</td></tr>`;}
function tag(v){const n=norm(v);const c=n==="PARADA FORA DE ROTA"?"bad":n==="DESVIO"?"warn":n==="COLETADO"?"ok":"";return`<span class="tag ${c}">${escapeHtml(v||"-")}</span>`;}
function barChart(id,labels,data,label){if(state.charts[id])state.charts[id].destroy();const el=$(id);if(!el)return;state.charts[id]=new Chart(el,{type:"bar",data:{labels,datasets:[{label,data}]},options:{indexAxis:"y",responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false}},scales:{x:{beginAtZero:true}}}});}

function applyDataset(dataset,name){
  state.peso=dataset.peso;state.revisao=dataset.revisao;setupFilters();applyFilters();
  $("fileName").textContent=name;$("loadSummary").textContent=`${fmtInt(state.peso.length)} viagens e ${fmtInt(state.revisao.length)} registros territoriais processados.`;
  $("statusCard").classList.remove("hidden");$("dashboard").classList.remove("hidden");
}
function resetLoadingSteps(){
  ["loadingStepFile","loadingStepPeso","loadingStepRevisao","loadingStepIndicators"].forEach((id,index)=>{
    const el=$(id); if(!el)return;
    el.classList.toggle("active",index===0);
    el.classList.remove("done");
  });
}
function setLoadingStep(stepId,progress,message){
  const ids=["loadingStepFile","loadingStepPeso","loadingStepRevisao","loadingStepIndicators"];
  const current=ids.indexOf(stepId);
  ids.forEach((id,index)=>{
    const el=$(id);if(!el)return;
    el.classList.toggle("active",index===current);
    el.classList.toggle("done",index<current);
  });
  if($("loadingProgressBar"))$("loadingProgressBar").style.width=`${progress}%`;
  if(message&&$("loadingMessage"))$("loadingMessage").textContent=message;
}
function setDataLoading(value){
  dataLoading=value;
  $("periodSourceCard")?.classList.toggle("is-loading",value);
  $("fileInput").disabled=value;
  syncPeriods();
}
function showDataLoading(sourceName){
  setDataLoading(true);
  resetLoadingSteps();
  $("dataLoadingSteps")?.classList.remove("hidden");
  $("mapLoadingDetail")?.classList.add("hidden");
  $("loadingEyebrow").textContent="PROCESSANDO DADOS";
  $("loadingTitle").textContent="Carregando sua planilha...";
  $("loadingMessage").textContent=`Lendo ${sourceName}. Esse processo pode demorar um pouco.`;
  $("loadingProgressBar").style.width="12%";
  $("loadingFooter").textContent="Pode deixar aberto. A Central termina o trabalho por aqui.";
  window.CMLoadingExperience?.start();
  $("loadingOverlay").classList.remove("hidden");
  document.body.classList.add("is-loading");
}
function hideDataLoading(success=false){
  if(success){
    $("loadingTitle").textContent="Planilha carregada com sucesso!";
    $("loadingMessage").textContent="Os indicadores, tabelas, gráficos e o mapa já estão prontos para análise.";
    window.CMLoadingExperience?.success("Pronto. Pode julgar os números agora.");
    $("loadingProgressBar").style.width="100%";
    document.querySelectorAll(".loading-step").forEach(el=>{el.classList.remove("active");el.classList.add("done");});
  }else{
    window.CMLoadingExperience?.stop();
  }
  setTimeout(()=>{
    $("loadingOverlay").classList.add("hidden");
    document.body.classList.remove("is-loading");
    setDataLoading(false);
  },success?850:0);
}
async function processDatasetBuffer(buffer,sourceName){
  setLoadingStep("loadingStepFile",24,"Arquivo recebido. Identificando as abas da planilha...");
  await loadingDelay();
  setLoadingStep("loadingStepPeso",42,"Processando viagens, motoristas, rotas e dados do PESO_DIARIO...");
  await loadingDelay();
  const dataset=readDataset(buffer);
  setLoadingStep("loadingStepRevisao",65,"Processando itens, ruas, O.S., desvios e ocorrências...");
  await loadingDelay();
  setLoadingStep("loadingStepIndicators",84,"Calculando indicadores, rankings, gráficos e análise territorial...");
  await loadingDelay();
  applyDataset(dataset,sourceName);
  return dataset;
}
function toast(msg){const e=$("toast");e.textContent=msg;e.classList.add("show");setTimeout(()=>e.classList.remove("show"),2600);}
async function loadLocal(file){
  if(typeof XLSX==="undefined")return toast("Biblioteca XLSX indisponível.");
  showDataLoading(file.name);
  try{
    const b=await file.arrayBuffer();
    await processDatasetBuffer(b,file.name);
    selectedPeriods.clear();
    syncPeriods();
    $("sourceStatus").textContent=`Arquivo local: ${file.name}`;
    toast("Planilha analisada.");
    hideDataLoading(true);
  }catch(e){
    console.error(e);
    toast(e.message||"Falha ao analisar o arquivo.");
    hideDataLoading(false);
  }finally{
    $("fileInput").value="";
  }
}
function periodCfg(k){return window.DATA_SOURCE?.periods?.[k];}
function resolvePeriodDownloadUrl(cfg){return window.CMDriveLoader.resolveDownloadUrl(cfg);}
function syncPeriods(){document.querySelectorAll("[data-period]").forEach(b=>{const k=b.dataset.period,ok=Boolean(resolvePeriodDownloadUrl(periodCfg(k)));b.disabled=dataLoading||!ok;b.classList.toggle("active",selectedPeriods.has(k));b.setAttribute("aria-pressed",selectedPeriods.has(k)?"true":"false");});const a=[...selectedPeriods].sort();$("periodSelectionStatus").textContent=a.length?`Selecionados: ${a.map(k=>periodCfg(k).label).join(" + ")}`:"Nenhum mês selecionado.";$("loadSelectedPeriodsBtn").disabled=dataLoading||!a.length;$("loadSelectedPeriodsBtn").textContent=a.length>1?`Concatenar ${a.length} meses`:"Carregar seleção";}
async function fetchPeriod(k){
  return window.CMDriveLoader.fetchPeriodBuffer(k);
}
async function loadPeriods(){
  const keys=[...selectedPeriods].sort();
  if(!keys.length||dataLoading)return;
  const labels=keys.map(k=>periodCfg(k).label).join(" + ");
  showDataLoading(labels);
  try{
    const datasets=[];
    for(let i=0;i<keys.length;i++){
      const k=keys[i],cfg=periodCfg(k);
      const base=12+(i/Math.max(1,keys.length))*18;
      setLoadingStep("loadingStepFile",Math.round(base),`Baixando ${cfg.label} do servidor de exemplo (${i+1}/${keys.length})...`);
      const buffer=await fetchPeriod(k);
      await loadingDelay();
      datasets.push(readDataset(buffer));
    }
    setLoadingStep("loadingStepPeso",44,"Consolidando viagens, motoristas, rotas e dados do PESO_DIARIO...");
    await loadingDelay();
    setLoadingStep("loadingStepRevisao",66,"Consolidando ruas, O.S., itens, desvios e ocorrências...");
    await loadingDelay();
    const merged=mergeDatasets(datasets);
    setLoadingStep("loadingStepIndicators",86,"Calculando indicadores, rankings, gráficos e análise territorial...");
    await loadingDelay();
    const name=keys.length===1?periodCfg(keys[0]).sourceName:`Planilha Geral - ${labels} / 2026`;
    applyDataset(merged,name);
    $("sourceStatus").textContent=`${name} carregado pela demonstração.`;
    toast("Período carregado.");
    hideDataLoading(true);
  }catch(e){
    console.error(`Falha ao carregar os períodos ${labels} pela demonstração:`, e);
    const message = e instanceof TypeError
      ? "O navegador não conseguiu acessar um dos downloads do servidor de exemplo. Isso pode ser bloqueio de CORS ou rede. Os dados já exibidos foram preservados; use o Excel local como contingência."
      : `${e.message || "Falha ao carregar pela demonstração."} Os dados já exibidos foram preservados; use o Excel local como contingência.`;
    toast("Falha no servidor de exemplo. Os dados anteriores foram preservados.");
    $("sourceStatus").textContent=message;
    hideDataLoading(false);
  }
}

function exportCsv(type){const rows=state.exports[type]||[];if(!rows.length)return toast("Sem dados para exportar.");const headers=Object.keys(rows[0]);const esc=v=>`"${String(v??"").replace(/"/g,'""')}"`;const csv="\ufeff"+[headers.map(esc).join(";"),...rows.map(r=>headers.map(h=>esc(r[h])).join(";"))].join("\n");const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([csv],{type:"text/csv;charset=utf-8"}));a.download=`analise_territorial_${type}_${new Date().toISOString().slice(0,10)}.csv`;a.click();URL.revokeObjectURL(a.href);}

document.querySelectorAll("[data-period]").forEach(b=>b.addEventListener("click",()=>{const k=b.dataset.period;if(selectedPeriods.has(k))selectedPeriods.delete(k);else selectedPeriods.add(k);syncPeriods();}));
$("loadSelectedPeriodsBtn").addEventListener("click",loadPeriods);
$("fileInput").addEventListener("change",e=>e.target.files?.[0]&&loadLocal(e.target.files[0]));
["filterStart","filterEnd","filterRpa","filterDriver","filterStatus","filterStreet","filterOs"].forEach(id=>$(id).addEventListener(id.startsWith("filterS")||id==="filterOs"?"input":"change",applyFilters));
$("clearFiltersBtn").addEventListener("click",()=>{["filterRpa","filterDriver","filterStatus","filterStreet","filterOs"].forEach(id=>$(id).value="");setupFilters();applyFilters();});
document.querySelectorAll("[data-export]").forEach(b=>b.addEventListener("click",()=>exportCsv(b.dataset.export)));
$("geocodeVisibleBtn").addEventListener("click",geocodeVisibleStreets);
["mapShowCollected","mapShowNotDone","mapShowDeviation","mapShowPfr"].forEach(id=>$(id).addEventListener("change",()=>renderTerritorialMap(state.mapData)));
initTerritorialMap();
syncPeriods();