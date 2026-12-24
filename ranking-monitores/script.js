let workbookData = null;
let monthDatasets = [];
let currentMonthKey = null;
let currentMonitor = null;
let currentYear = null;
let profileMonitor = null;
let profileYear = null;
const charts = {};

const $ = (id) => document.getElementById(id);
const fmt = (v, d=2) => Number.isFinite(v) ? v.toLocaleString("pt-BR",{minimumFractionDigits:d,maximumFractionDigits:d}) : "—";
const norm = (v) => String(v ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g,"").trim().toUpperCase().replace(/\s+/g," ");
const isNum = (v) => typeof v === "number" && Number.isFinite(v);

function excelDate(value){
  if (value instanceof Date) return value;
  if (isNum(value)) {
    const p = XLSX.SSF.parse_date_code(value);
    if (p) return new Date(p.y, p.m-1, p.d);
  }
  if (typeof value === "string") {
    const m = value.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
    if (m) return new Date(Number(m[3].length===2?"20"+m[3]:m[3]), Number(m[2])-1, Number(m[1]));
  }
  return null;
}
function monthKeyFromDate(d){return d ? `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}` : null;}
function monthLabelFromKey(key){
  if(!key)return "—"; const [y,m]=key.split("-").map(Number);
  return new Intl.DateTimeFormat("pt-BR",{month:"long",year:"numeric"}).format(new Date(y,m-1,1)).replace(/^./,c=>c.toUpperCase());
}
function destroyChart(name){ if(charts[name]){ charts[name].destroy(); delete charts[name]; } }
function newChart(name, config){ destroyChart(name); charts[name]=new Chart($(name), config); }

const rankingLoadingStepIds = [
  "loadingStepFile",
  "loadingStepMonths",
  "loadingStepRanking",
  "loadingStepIndicators",
];
let rankingSourceLoading = false;

function setLoadingStage(stageIndex){
  rankingLoadingStepIds.forEach((id,index)=>{
    const el=$(id);
    if(!el)return;
    el.classList.toggle("done",index<stageIndex);
    el.classList.toggle("active",index===stageIndex);
  });
}

function showLoading(step="Lendo arquivo...",pct=12){
  $("loadingOverlay")?.classList.remove("hidden");
  if($("loadingProgressBar")) $("loadingProgressBar").style.width=pct+"%";
  if($("loadingMessage")) $("loadingMessage").textContent=step;
  const fileStepLabel=$("loadingStepFile")?.querySelector(".loading-step-label");
  if(fileStepLabel)fileStepLabel.textContent="Lendo arquivo";
  setLoadingStage(0);
  window.CMLoadingExperience?.start();
}

function updateLoading(step,pct,stageIndex){
  if($("loadingMessage")) $("loadingMessage").textContent=step;
  if($("loadingProgressBar")) $("loadingProgressBar").style.width=pct+"%";
  if(Number.isInteger(stageIndex)) setLoadingStage(stageIndex);
}

function hideLoading(successMessage="Ranking processado com sucesso."){
  window.CMLoadingExperience?.success(successMessage);
  setTimeout(()=>$("loadingOverlay")?.classList.add("hidden"),350);
}

async function processRankingBuffer(data,sourceLabel){
  updateLoading("Lendo a estrutura da planilha...",28,0);
  workbookData=XLSX.read(data,{type:"array",cellDates:false});
  await new Promise(r=>setTimeout(r,30));

  updateLoading("Identificando meses e critérios da avaliação...",45,1);
  buildMonthDatasets();
  if(!monthDatasets.length){
    throw new Error("Nenhum mês válido foi identificado na planilha de ranking.");
  }

  updateLoading("Calculando rankings e evolução...",68,2);
  populateFilters();
  populateExtendedFilters();

  updateLoading("Gerando gráficos e indicadores...",88,3);
  currentMonthKey=monthDatasets.at(-1)?.key || null;
  currentYear=currentMonthKey?.slice(0,4) || null;
  profileYear=currentYear;
  $("monthFilter").value=currentMonthKey || "";
  if($("yearFilter")) $("yearFilter").value=currentYear || "";
  if($("profileYearFilter")) $("profileYearFilter").value=profileYear || "";
  renderAll();

  const periodCount = monthDatasets.length === 1
    ? "1 mês válido identificado"
    : `${monthDatasets.length} meses válidos identificados`;
  $("fileInfo").textContent = `${sourceLabel} • ${periodCount}`;
  $("dashboardContent").classList.remove("hidden");
  updateLoading("Finalizando dashboard...",100,3);
  rankingLoadingStepIds.forEach(id=>{
    const el=$(id);
    if(el){el.classList.remove("active");el.classList.add("done");}
  });
  hideLoading("Pronto. O ranking já pode ser analisado.");
}

async function loadRankingFromDrive(){
  if(rankingSourceLoading)return;
  rankingSourceLoading=true;
  const btn=$("loadDriveBtn");
  if(btn)btn.disabled=true;
  try{
    showLoading("Baixando a planilha de demonstração...",10);
    if($("loadingStepFile")?.querySelector(".loading-step-label")){
      $("loadingStepFile").querySelector(".loading-step-label").textContent="Baixando arquivo";
    }
    const source=window.RANKING_DATA_SOURCE;
    if(!source)throw new Error("Configuração da planilha de ranking não encontrada.");
    if(!window.CMDriveLoader?.fetchDriveBuffer)throw new Error("Carregador compartilhado do servidor de exemplo não disponível.");
    const data=await window.CMDriveLoader.fetchDriveBuffer(source,"Ranking dos Monitores");
    if($("loadingStepFile")?.querySelector(".loading-step-label")){
      $("loadingStepFile").querySelector(".loading-step-label").textContent="Lendo arquivo";
    }
    await processRankingBuffer(data,`${source.sourceName||source.label||"Ranking dos Monitores"} • dezembro de 2026`);
  }catch(err){
    console.error(err);
    window.CMLoadingExperience?.stop();
    $("loadingOverlay")?.classList.add("hidden");
    alert(`Não foi possível carregar o Ranking dos Monitores pela demonstração.\n\n${err.message||err}\n\nVocê ainda pode usar o arquivo local como contingência.`);
  }finally{
    rankingSourceLoading=false;
    if(btn)btn.disabled=false;
  }
}

$("loadDriveBtn")?.addEventListener("click",loadRankingFromDrive);

$("fileInput").addEventListener("change", async (e)=>{
  const file=e.target.files?.[0]; if(!file||rankingSourceLoading)return;
  rankingSourceLoading=true;
  try{
    showLoading("Lendo arquivo local...",10);
    await new Promise(r=>setTimeout(r,50));
    const data=await file.arrayBuffer();
    await processRankingBuffer(data,`${file.name} • Arquivo local`);
  }catch(err){
    console.error(err);
    window.CMLoadingExperience?.stop();
    $("loadingOverlay")?.classList.add("hidden");
    alert(`Não foi possível processar a planilha.\n\n${err.message||err}`);
  }finally{
    rankingSourceLoading=false;
    e.target.value="";
  }
});

function buildMonthDatasets(){
  monthDatasets=[];
  for(const sheetName of workbookData.SheetNames){
    if(["MODELO","PLANILHA1"].includes(norm(sheetName))) continue;
    const ws=workbookData.Sheets[sheetName];
    const rows=XLSX.utils.sheet_to_json(ws,{header:1,defval:null,raw:true,blankrows:false});
    if(rows.length<3) continue;
    const headers=(rows[0]||[]).map(v=>norm(v));
    const monitorIdx=headers.findIndex(h=>h==="MONITOR");
    const dateIdx=headers.findIndex(h=>h==="DATA");
    const scoreIdx=headers.findIndex(h=>h.includes("PONTUACAO"));
    if(monitorIdx<0||dateIdx<0||scoreIdx<0) continue;

    const criteria=[];
    for(let i=monitorIdx+1;i<scoreIdx;i++){
      const raw=(rows[0]||[])[i];
      if(raw!==null && String(raw).trim()){
        criteria.push({idx:i,label:String(raw).trim()});
      }
    }

    const records=[];
    for(let r=2;r<rows.length;r++){
      const row=rows[r]; const monitor=String(row[monitorIdx]??"").trim(); const d=excelDate(row[dateIdx]); const score=Number(row[scoreIdx]);
      if(!monitor||!d||!Number.isFinite(score)) continue;
      const penalties={}; let penaltyCount=0, penaltyPoints=0;
      for(const c of criteria){
        const val=Number(row[c.idx]);
        if(Number.isFinite(val) && val>0){
          penalties[c.label]=val; penaltyCount++; penaltyPoints+=val;
        }
      }
      records.push({date:d,monitor,score,penalties,penaltyCount,penaltyPoints});
    }
    if(!records.length) continue;
    const key=monthKeyFromDate(records[0].date);
    monthDatasets.push({key,label:monthLabelFromKey(key),sheetName,criteria,records});
  }
  const seen=new Map();
  for(const ds of monthDatasets){ seen.set(ds.key,ds); } // se houver duplicata, mantém a última aba
  monthDatasets=[...seen.values()].sort((a,b)=>a.key.localeCompare(b.key));
}

function aggregateByMonitor(ds){
  const map=new Map();
  for(const r of ds.records){
    if(!map.has(r.monitor)) map.set(r.monitor,{monitor:r.monitor,scores:[],penaltyCount:0,penaltyPoints:0,perfect:0,byDate:new Map(),penalties:{}});
    const x=map.get(r.monitor); x.scores.push(r.score); x.penaltyCount+=r.penaltyCount; x.penaltyPoints+=r.penaltyPoints; if(r.score>=9.999)x.perfect++;
    const dk=r.date.toISOString().slice(0,10); if(!x.byDate.has(dk))x.byDate.set(dk,[]); x.byDate.get(dk).push(r.score);
    for(const [k,v] of Object.entries(r.penalties)){x.penalties[k]=(x.penalties[k]||0)+1;}
  }
  return [...map.values()].map(x=>{
    const avg=x.scores.reduce((a,b)=>a+b,0)/x.scores.length;
    return {...x,avg,best:Math.max(...x.scores),worst:Math.min(...x.scores),evaluations:x.scores.length};
  }).sort((a,b)=>b.avg-a.avg||b.evaluations-a.evaluations||a.monitor.localeCompare(b.monitor));
}
function getDataset(key){return monthDatasets.find(m=>m.key===key)}
function getPreviousDataset(key){const i=monthDatasets.findIndex(m=>m.key===key);return i>0?monthDatasets[i-1]:null}
function getMonitorAgg(ds,monitor){return aggregateByMonitor(ds).find(x=>norm(x.monitor)===norm(monitor))||null}

function populateFilters(){
  $("monthFilter").innerHTML=monthDatasets.map(m=>`<option value="${m.key}">${m.label}</option>`).join("");
  const names=[...new Set(monthDatasets.flatMap(m=>m.records.map(r=>r.monitor)))].sort((a,b)=>a.localeCompare(b,"pt-BR"));
  $("monitorFilter").innerHTML=`<option value="">Líder do mês</option>`+names.map(n=>`<option>${n}</option>`).join("");
}
$("monthFilter").addEventListener("change",e=>{currentMonthKey=e.target.value;renderAll()});
$("monitorFilter").addEventListener("change",e=>{
  currentMonitor=e.target.value||null;
  if(currentMonitor){
    profileMonitor=currentMonitor;
    if($("profileMonitorFilter")) $("profileMonitorFilter").value=profileMonitor;
    renderProfileHub();
  }
  renderMonitorDetail();
});
$("clearMonitorBtn").addEventListener("click",()=>{
  $("monitorFilter").value="";
  currentMonitor=null;
  renderMonitorDetail();
});

function renderAll(){
  const ds=getDataset(currentMonthKey); if(!ds)return;
  const ranking=aggregateByMonitor(ds);
  if(!currentMonitor || !getMonitorAgg(ds,currentMonitor)) currentMonitor=ranking[0]?.monitor||null;
  $("monitorFilter").value=currentMonitor||"";
  if(!profileMonitor) profileMonitor=currentMonitor||ranking[0]?.monitor||null;
  if($("profileMonitorFilter") && profileMonitor) $("profileMonitorFilter").value=profileMonitor;
  renderKPIs(ds,ranking);
  renderRanking(ds,ranking);
  renderEvolution(ds,ranking);
  renderTeamTrend();
  renderTeamPenalties(ds);
  renderAnnualOverview();
  renderProfileHub();
  renderMonitorDetail();
}
function previousAverage(monitor){
  const prev=getPreviousDataset(currentMonthKey); const a=prev?getMonitorAgg(prev,monitor):null; return a?.avg ?? null;
}
function renderKPIs(ds,ranking){
  const allScores=ds.records.map(r=>r.score); const teamAvg=allScores.reduce((a,b)=>a+b,0)/allScores.length;
  const leader=ranking[0]; const perfect=ds.records.filter(r=>r.score>=9.999).length;
  const evo=ranking.map(r=>{const p=previousAverage(r.monitor);return {monitor:r.monitor,delta:p===null?null:r.avg-p}}).filter(x=>x.delta!==null).sort((a,b)=>b.delta-a.delta)[0];
  $("kpiLeader").textContent=leader?.monitor||"—"; $("kpiLeaderScore").textContent=leader?`Média ${fmt(leader.avg)}`:"—";
  $("kpiTeamAvg").textContent=fmt(teamAvg); $("kpiEvaluations").textContent=ds.records.length.toLocaleString("pt-BR");
  $("kpiPenalties").textContent=ds.records.reduce((s,r)=>s+r.penaltyCount,0).toLocaleString("pt-BR");
  $("kpiPerfect").textContent=perfect.toLocaleString("pt-BR");
  $("kpiImprovement").textContent=evo?.monitor||"—"; $("kpiImprovementDelta").textContent=evo?`${evo.delta>=0?"+":""}${fmt(evo.delta)} ponto(s)`:"Sem mês anterior comparável";
}
function renderRanking(ds,ranking){
  $("rankingMonthBadge").textContent=ds.label;
  $("rankingBody").innerHTML=ranking.map((r,i)=>{
    const p=previousAverage(r.monitor),delta=p===null?null:r.avg-p;
    const dc=delta===null?"delta-flat":delta>0.001?"delta-up":delta<-0.001?"delta-down":"delta-flat";
    const dt=delta===null?"—":`${delta>0?"+":""}${fmt(delta)}`;
    return `<tr data-monitor="${escapeHtml(r.monitor)}"><td class="pos top${i+1}">${i+1<=3?["🥇","🥈","🥉"][i]:i+1}</td><td><strong>${escapeHtml(r.monitor)}</strong></td><td class="score">${fmt(r.avg)}</td><td>${r.evaluations}</td><td>${r.perfect}</td><td>${r.penaltyCount}</td><td>${fmt(r.best)}</td><td>${fmt(r.worst)}</td><td class="${dc}">${dt}</td></tr>`;
  }).join("");
  $("rankingBody").querySelectorAll("tr").forEach(tr=>tr.addEventListener("click",()=>{
    currentMonitor=tr.dataset.monitor;
    profileMonitor=currentMonitor;
    $("monitorFilter").value=currentMonitor;
    if($("profileMonitorFilter")) $("profileMonitorFilter").value=profileMonitor;
    renderProfileHub();
    renderMonitorDetail();
    document.querySelector("#monthlyDetail")?.scrollIntoView({behavior:"smooth",block:"start"});
  }));
}
function renderEvolution(ds,ranking){
  const prev=getPreviousDataset(ds.key); let rows=[];
  if(prev){
    rows=ranking.map(r=>{const p=getMonitorAgg(prev,r.monitor);return p?{monitor:r.monitor,prev:p.avg,current:r.avg,delta:r.avg-p.avg}:null}).filter(Boolean).sort((a,b)=>b.delta-a.delta);
  }
  $("evolutionBody").innerHTML=rows.slice(0,10).map((x,i)=>`<tr><td>${i+1}</td><td><strong>${escapeHtml(x.monitor)}</strong></td><td>${fmt(x.prev)}</td><td>${fmt(x.current)}</td><td class="${x.delta>0?"delta-up":x.delta<0?"delta-down":"delta-flat"}">${x.delta>0?"+":""}${fmt(x.delta)}</td></tr>`).join("")||`<tr><td colspan="5">Sem mês anterior comparável.</td></tr>`;
  newChart("evolutionRankingChart",{type:"bar",data:{labels:rows.slice(0,8).map(x=>x.monitor),datasets:[{label:"Variação da média",data:rows.slice(0,8).map(x=>Number(x.delta.toFixed(2))),backgroundColor:rows.slice(0,8).map(x=>x.delta>=0?"rgba(19,138,91,.72)":"rgba(197,67,67,.72)"),borderRadius:7}]},options:chartBase({indexAxis:"y",plugins:{legend:{display:false}}})});
}
function renderTeamTrend(){
  const points=monthDatasets.map(ds=>{const s=ds.records.map(r=>r.score);return {label:ds.label,avg:s.reduce((a,b)=>a+b,0)/s.length}});
  newChart("teamTrendChart",{type:"line",data:{labels:points.map(x=>x.label),datasets:[{label:"Média da equipe",data:points.map(x=>Number(x.avg.toFixed(2))),tension:.28,fill:true,backgroundColor:"rgba(36,89,146,.10)",borderColor:"#245992",pointRadius:3}]},options:chartBase({scales:{y:{min:0,max:10,title:{display:true,text:"Pontuação"}},x:{ticks:{maxRotation:45,minRotation:25}}}})});
}
function teamPenaltyCounts(ds){
  const map={}; for(const r of ds.records)for(const k of Object.keys(r.penalties))map[k]=(map[k]||0)+1;
  return Object.entries(map).map(([label,count])=>({label,count})).sort((a,b)=>b.count-a.count);
}
function renderTeamPenalties(ds){
  const data=teamPenaltyCounts(ds).slice(0,10);
  newChart("teamPenaltyChart",{type:"bar",data:{labels:data.map(x=>shortLabel(x.label)),datasets:[{label:"Registros",data:data.map(x=>x.count),backgroundColor:"rgba(197,67,67,.72)",borderRadius:7}]},options:chartBase({indexAxis:"y",plugins:{legend:{display:false}}})});
}
function renderMonitorDetail(){
  const ds=getDataset(currentMonthKey); if(!ds||!currentMonitor)return;
  const a=getMonitorAgg(ds,currentMonitor); if(!a)return;
  $("detailMonitorName").textContent=a.monitor; $("detailSubtitle").textContent=`Desempenho em ${ds.label}.`;
  $("detailAvg").textContent=fmt(a.avg); $("detailBest").textContent=fmt(a.best); $("detailWorst").textContent=fmt(a.worst); $("detailPerfect").textContent=a.perfect; $("detailPenalties").textContent=a.penaltyCount; $("detailDays").textContent=a.byDate.size;
  const p=previousAverage(a.monitor),delta=p===null?null:a.avg-p;
  const badge=$("detailTrendBadge"); badge.textContent=delta===null?"Sem comparação":delta>0.001?`↗ +${fmt(delta)} vs. mês anterior`:delta<-0.001?`↘ ${fmt(delta)} vs. mês anterior`:"→ Estável";
  badge.style.color=delta===null?"#6c7b90":delta>0?"#138a5b":delta<0?"#c54343":"#6c7b90";

  const daily=[...a.byDate.entries()].sort((x,y)=>x[0].localeCompare(y[0])).map(([d,s])=>({d,avg:s.reduce((x,y)=>x+y,0)/s.length}));
  newChart("monitorDailyChart",{type:"line",data:{labels:daily.map(x=>new Date(x.d+"T00:00:00").toLocaleDateString("pt-BR",{day:"2-digit",month:"2-digit"})),datasets:[{label:"Pontuação",data:daily.map(x=>Number(x.avg.toFixed(2))),borderColor:"#245992",backgroundColor:"rgba(36,89,146,.08)",fill:true,tension:.22,pointRadius:4}]},options:chartBase({scales:{y:{min:0,max:10}}})});

  const history=monthDatasets.map(m=>{const x=getMonitorAgg(m,a.monitor);return x?{label:m.label,avg:x.avg}:null}).filter(Boolean);
  newChart("monitorHistoryChart",{type:"line",data:{labels:history.map(x=>x.label),datasets:[{label:"Média mensal",data:history.map(x=>Number(x.avg.toFixed(2))),borderColor:"#138a5b",backgroundColor:"rgba(19,138,91,.08)",fill:true,tension:.25,pointRadius:4}]},options:chartBase({scales:{y:{min:0,max:10}}})});

  const pen=Object.entries(a.penalties).map(([label,count])=>({label,count})).sort((x,y)=>y.count-x.count);
  newChart("monitorPenaltyChart",{type:"bar",data:{labels:pen.slice(0,10).map(x=>shortLabel(x.label)),datasets:[{label:"Ocorrências",data:pen.slice(0,10).map(x=>x.count),backgroundColor:"rgba(215,131,34,.75)",borderRadius:7}]},options:chartBase({indexAxis:"y",plugins:{legend:{display:false}}})});
  $("penaltyCards").innerHTML=pen.length?pen.map(x=>`<div class="penalty-item"><strong>${escapeHtml(x.label)}</strong><span>${x.count}</span></div>`).join(""):`<div class="penalty-item"><strong>Sem penalizações no período</strong><span>0</span></div>`;
  renderDailyHistory(ds,a.monitor);
}

/* =========================================================
   VISÃO ANUAL + CENTRAL DO MONITOR
   ========================================================= */

function availableYears(){
  return [...new Set(monthDatasets.map(m=>m.key.slice(0,4)))].sort();
}

function datasetsForYear(year){
  return monthDatasets.filter(m=>m.key.startsWith(`${year}-`));
}

function monthShortLabel(key){
  if(!key) return "—";
  const [y,m]=key.split("-").map(Number);
  return new Intl.DateTimeFormat("pt-BR",{month:"short"}).format(new Date(y,m-1,1)).replace(".","").replace(/^./,c=>c.toUpperCase());
}

function aggregateRecordsByMonitor(records){
  const map=new Map();
  for(const r of records){
    const key=norm(r.monitor);
    if(!map.has(key)) map.set(key,{
      monitor:r.monitor,scores:[],penaltyCount:0,penaltyPoints:0,perfect:0,penalties:{}
    });
    const x=map.get(key);
    x.scores.push(r.score);
    x.penaltyCount+=r.penaltyCount;
    x.penaltyPoints+=r.penaltyPoints;
    if(r.score>=9.999) x.perfect++;
    for(const k of Object.keys(r.penalties)) x.penalties[k]=(x.penalties[k]||0)+1;
  }
  return [...map.values()].map(x=>({
    ...x,
    avg:x.scores.reduce((a,b)=>a+b,0)/x.scores.length,
    best:Math.max(...x.scores),
    worst:Math.min(...x.scores),
    evaluations:x.scores.length
  })).sort((a,b)=>b.avg-a.avg||b.evaluations-a.evaluations||a.monitor.localeCompare(b.monitor,"pt-BR"));
}

function monitorMonthHistory(monitor,year=null){
  return monthDatasets
    .filter(ds=>!year || ds.key.startsWith(`${year}-`))
    .map(ds=>{
      const a=getMonitorAgg(ds,monitor);
      return a?{key:ds.key,label:ds.label,...a}:null;
    })
    .filter(Boolean)
    .sort((a,b)=>a.key.localeCompare(b.key));
}

function monitorYearSummary(monitor,year){
  const months=monitorMonthHistory(monitor,year);
  if(!months.length) return null;
  const records=datasetsForYear(year).flatMap(ds=>ds.records.filter(r=>norm(r.monitor)===norm(monitor)));
  const scores=records.map(r=>r.score);
  const penalties={};
  let penaltyCount=0,perfect=0;
  for(const r of records){
    penaltyCount+=r.penaltyCount;
    if(r.score>=9.999) perfect++;
    for(const k of Object.keys(r.penalties)) penalties[k]=(penalties[k]||0)+1;
  }
  const bestMonth=[...months].sort((a,b)=>b.avg-a.avg)[0];
  const worstMonth=[...months].sort((a,b)=>a.avg-b.avg)[0];
  const first=months[0],last=months.at(-1);
  return {
    monitor,
    months,
    records,
    avg:scores.reduce((a,b)=>a+b,0)/scores.length,
    evaluations:scores.length,
    perfect,
    penaltyCount,
    penalties,
    best:Math.max(...scores),
    worst:Math.min(...scores),
    bestMonth,
    worstMonth,
    delta:months.length>1?last.avg-first.avg:null
  };
}

function populateExtendedFilters(){
  const years=availableYears();
  const yearOptions=years.map(y=>`<option value="${y}">${y}</option>`).join("");
  if($("yearFilter")) $("yearFilter").innerHTML=yearOptions;
  if($("profileYearFilter")) $("profileYearFilter").innerHTML=yearOptions;

  const names=[...new Map(
    monthDatasets.flatMap(m=>m.records).map(r=>[norm(r.monitor),r.monitor])
  ).values()].sort((a,b)=>a.localeCompare(b,"pt-BR"));
  if($("profileMonitorFilter")){
    $("profileMonitorFilter").innerHTML=names.map(n=>`<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join("");
  }

  currentYear=years.at(-1)||null;
  profileYear=currentYear;
}

$("yearFilter")?.addEventListener("change",e=>{
  currentYear=e.target.value;
  renderAnnualOverview();
});

$("profileYearFilter")?.addEventListener("change",e=>{
  profileYear=e.target.value;
  renderProfileHub();
});

$("profileMonitorFilter")?.addEventListener("change",e=>{
  profileMonitor=e.target.value||null;
  renderProfileHub();

  const ds=getDataset(currentMonthKey);
  if(ds && profileMonitor && getMonitorAgg(ds,profileMonitor)){
    currentMonitor=profileMonitor;
    $("monitorFilter").value=currentMonitor;
    renderMonitorDetail();
  }
});

document.querySelectorAll(".analysis-nav-btn").forEach(btn=>{
  btn.addEventListener("click",()=>{
    document.querySelectorAll(".analysis-nav-btn").forEach(b=>b.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById(btn.dataset.target)?.scrollIntoView({behavior:"smooth",block:"start"});
  });
});

function annualRankingForYear(year){
  const datasets=datasetsForYear(year);
  const records=datasets.flatMap(ds=>ds.records);
  const base=aggregateRecordsByMonitor(records);
  return base.map(a=>{
    const history=monitorMonthHistory(a.monitor,year);
    const bestMonth=[...history].sort((x,y)=>y.avg-x.avg)[0]||null;
    const first=history[0]||null;
    const last=history.at(-1)||null;
    return {
      ...a,
      months:history.length,
      history,
      bestMonth,
      delta:first&&last&&history.length>1?last.avg-first.avg:null
    };
  });
}

function renderAnnualOverview(){
  if(!monthDatasets.length || !$("annualRankingBody")) return;
  const years=availableYears();
  if(!currentYear || !years.includes(currentYear)) currentYear=years.at(-1);
  if($("yearFilter")) $("yearFilter").value=currentYear||"";

  const datasets=datasetsForYear(currentYear);
  const records=datasets.flatMap(ds=>ds.records);
  const ranking=annualRankingForYear(currentYear);

  $("annualYearBadge").textContent=currentYear||"—";
  if(!records.length){
    $("annualRankingBody").innerHTML=`<tr class="no-data-row"><td colspan="9">Sem dados para o ano selecionado.</td></tr>`;
    return;
  }

  const avg=records.reduce((s,r)=>s+r.score,0)/records.length;
  const leader=ranking[0];
  const improvements=ranking.filter(r=>r.delta!==null).sort((a,b)=>b.delta-a.delta);
  const improvement=improvements[0];

  $("annualLeader").textContent=leader?.monitor||"—";
  $("annualLeaderScore").textContent=leader?`Média ${fmt(leader.avg)}`:"—";
  $("annualTeamAvg").textContent=fmt(avg);
  $("annualEvaluations").textContent=records.length.toLocaleString("pt-BR");
  $("annualPerfect").textContent=records.filter(r=>r.score>=9.999).length.toLocaleString("pt-BR");
  $("annualPenalties").textContent=records.reduce((s,r)=>s+r.penaltyCount,0).toLocaleString("pt-BR");
  $("annualImprovement").textContent=improvement?.monitor||"—";
  $("annualImprovementDelta").textContent=improvement?`${improvement.delta>=0?"+":""}${fmt(improvement.delta)} ponto(s)`:"Sem comparação suficiente";

  $("annualRankingBody").innerHTML=ranking.map((r,i)=>{
    const deltaClass=r.delta===null?"delta-flat":r.delta>0.001?"delta-up":r.delta<-0.001?"delta-down":"delta-flat";
    const deltaText=r.delta===null?"—":`${r.delta>0?"+":""}${fmt(r.delta)}`;
    const bestText=r.bestMonth?`${monthShortLabel(r.bestMonth.key)} • ${fmt(r.bestMonth.avg)}`:"—";
    return `<tr data-annual-monitor="${escapeHtml(r.monitor)}">
      <td class="pos top${i+1}">${i<3?["🥇","🥈","🥉"][i]:i+1}</td>
      <td><strong>${escapeHtml(r.monitor)}</strong></td>
      <td class="score">${fmt(r.avg)}</td>
      <td>${r.months}</td>
      <td>${r.evaluations}</td>
      <td>${r.perfect}</td>
      <td>${r.penaltyCount}</td>
      <td>${bestText}</td>
      <td class="${deltaClass}">${deltaText}</td>
    </tr>`;
  }).join("");

  $("annualRankingBody").querySelectorAll("tr[data-annual-monitor]").forEach(tr=>{
    tr.addEventListener("click",()=>{
      profileMonitor=tr.dataset.annualMonitor;
      profileYear=currentYear;
      $("profileMonitorFilter").value=profileMonitor;
      $("profileYearFilter").value=profileYear;
      renderProfileHub();
      document.getElementById("monitorHub")?.scrollIntoView({behavior:"smooth",block:"start"});
    });
  });

  const monthlyPoints=datasets.map(ds=>{
    const scores=ds.records.map(r=>r.score);
    return {key:ds.key,label:monthShortLabel(ds.key),avg:scores.reduce((a,b)=>a+b,0)/scores.length};
  });
  newChart("annualTeamTrendChart",{
    type:"line",
    data:{
      labels:monthlyPoints.map(x=>x.label),
      datasets:[{
        label:"Média da equipe",
        data:monthlyPoints.map(x=>Number(x.avg.toFixed(2))),
        tension:.28,fill:true,
        backgroundColor:"rgba(36,89,146,.10)",
        borderColor:"#245992",
        pointRadius:4
      }]
    },
    options:chartBase({scales:{y:{min:0,max:10,title:{display:true,text:"Pontuação"}}}})
  });

  const improvementData=improvements.slice(0,10);
  newChart("annualImprovementChart",{
    type:"bar",
    data:{
      labels:improvementData.map(x=>x.monitor),
      datasets:[{
        label:"Variação",
        data:improvementData.map(x=>Number(x.delta.toFixed(2))),
        backgroundColor:improvementData.map(x=>x.delta>=0?"rgba(19,138,91,.72)":"rgba(197,67,67,.72)"),
        borderRadius:7
      }]
    },
    options:chartBase({indexAxis:"y",plugins:{legend:{display:false}}})
  });

  const penalties={};
  for(const r of records) for(const k of Object.keys(r.penalties)) penalties[k]=(penalties[k]||0)+1;
  const penaltyData=Object.entries(penalties).map(([label,count])=>({label,count})).sort((a,b)=>b.count-a.count).slice(0,10);
  newChart("annualPenaltyChart",{
    type:"bar",
    data:{
      labels:penaltyData.map(x=>shortLabel(x.label)),
      datasets:[{label:"Ocorrências",data:penaltyData.map(x=>x.count),backgroundColor:"rgba(197,67,67,.72)",borderRadius:7}]
    },
    options:chartBase({indexAxis:"y",plugins:{legend:{display:false}}})
  });
}

function renderProfileHub(){
  if(!monthDatasets.length || !$("profileMonitorName")) return;
  const years=availableYears();
  if(!profileYear || !years.includes(profileYear)) profileYear=years.at(-1);
  if(!profileMonitor){
    const latest=getDataset(currentMonthKey);
    profileMonitor=latest?aggregateByMonitor(latest)[0]?.monitor:null;
  }

  if($("profileYearFilter")) $("profileYearFilter").value=profileYear||"";
  if($("profileMonitorFilter") && profileMonitor) $("profileMonitorFilter").value=profileMonitor;

  const summary=profileMonitor?monitorYearSummary(profileMonitor,profileYear):null;
  $("profileMonitorName").textContent=profileMonitor||"—";
  $("profileMonitorPeriod").textContent=summary
    ?`${summary.months.length} mês(es) com avaliações em ${profileYear}. Clique em um mês para abrir o detalhe diário.`
    :"Sem registros para este monitor no ano selecionado.";

  if(!summary){
    $("profileStatusBadge").textContent="Sem dados no ano";
    $("profileYearAvg").textContent="—";
    $("profileBestMonth").textContent="—";
    $("profileBestMonthScore").textContent="—";
    $("profileWorstMonth").textContent="—";
    $("profileWorstMonthScore").textContent="—";
    $("profileYearEvaluations").textContent="—";
    $("profileYearPerfect").textContent="—";
    $("profileYearPenalties").textContent="—";
    $("profileMonthCards").innerHTML=`<div class="profile-empty">Sem avaliações para ${escapeHtml(profileMonitor||"este monitor")} em ${profileYear}.</div>`;
    $("profileMonthlyBody").innerHTML=`<tr class="no-data-row"><td colspan="9">Sem dados no período.</td></tr>`;
    destroyChart("profileYearTrendChart");
    destroyChart("profileYearPenaltyChart");
    return;
  }

  const trend=summary.delta;
  $("profileStatusBadge").textContent=trend===null?"Histórico disponível":trend>0.001?`↗ Evolução +${fmt(trend)}`:trend<-0.001?`↘ Variação ${fmt(trend)}`:"→ Estável";
  $("profileStatusBadge").style.background=trend===null?"#eef3f8":trend>=0?"#e8f6ef":"#fcecec";
  $("profileStatusBadge").style.color=trend===null?"#6c7b90":trend>=0?"#138a5b":"#c54343";

  $("profileYearAvg").textContent=fmt(summary.avg);
  $("profileBestMonth").textContent=monthShortLabel(summary.bestMonth.key);
  $("profileBestMonthScore").textContent=`Média ${fmt(summary.bestMonth.avg)}`;
  $("profileWorstMonth").textContent=monthShortLabel(summary.worstMonth.key);
  $("profileWorstMonthScore").textContent=`Média ${fmt(summary.worstMonth.avg)}`;
  $("profileYearEvaluations").textContent=summary.evaluations.toLocaleString("pt-BR");
  $("profileYearPerfect").textContent=summary.perfect.toLocaleString("pt-BR");
  $("profileYearPenalties").textContent=summary.penaltyCount.toLocaleString("pt-BR");

  newChart("profileYearTrendChart",{
    type:"line",
    data:{
      labels:summary.months.map(m=>monthShortLabel(m.key)),
      datasets:[{
        label:"Média mensal",
        data:summary.months.map(m=>Number(m.avg.toFixed(2))),
        borderColor:"#138a5b",
        backgroundColor:"rgba(19,138,91,.08)",
        fill:true,tension:.25,pointRadius:5
      }]
    },
    options:chartBase({scales:{y:{min:0,max:10}}})
  });

  const pen=Object.entries(summary.penalties).map(([label,count])=>({label,count})).sort((a,b)=>b.count-a.count).slice(0,10);
  newChart("profileYearPenaltyChart",{
    type:"bar",
    data:{
      labels:pen.map(x=>shortLabel(x.label)),
      datasets:[{label:"Ocorrências",data:pen.map(x=>x.count),backgroundColor:"rgba(215,131,34,.75)",borderRadius:7}]
    },
    options:chartBase({indexAxis:"y",plugins:{legend:{display:false}}})
  });

  $("profileMonthCards").innerHTML=summary.months.map((m,i)=>{
    const prev=i>0?summary.months[i-1]:null;
    const delta=prev?m.avg-prev.avg:null;
    const dc=delta===null?"delta-flat":delta>0.001?"delta-up":delta<-0.001?"delta-down":"delta-flat";
    const dt=delta===null?"":`${delta>0?"+":""}${fmt(delta,1)}`;
    return `<button type="button" class="month-card ${m.key===currentMonthKey?"active":""}" data-profile-month="${m.key}">
      <span class="month-card-name">${monthShortLabel(m.key)}</span>
      <strong class="month-card-score">${fmt(m.avg)}</strong>
      ${delta!==null?`<span class="month-card-delta ${dc}">${dt}</span>`:""}
      <span class="month-card-meta"><span>${m.evaluations} avaliações</span><span>${m.penaltyCount} penal.</span></span>
    </button>`;
  }).join("");

  $("profileMonthlyBody").innerHTML=summary.months.map((m,i)=>{
    const prev=i>0?summary.months[i-1]:null;
    const delta=prev?m.avg-prev.avg:null;
    const dc=delta===null?"delta-flat":delta>0.001?"delta-up":delta<-0.001?"delta-down":"delta-flat";
    const dt=delta===null?"—":`${delta>0?"+":""}${fmt(delta)}`;
    return `<tr data-profile-month-row="${m.key}">
      <td><strong>${monthLabelFromKey(m.key)}</strong></td>
      <td class="score">${fmt(m.avg)}</td>
      <td>${m.evaluations}</td>
      <td>${m.perfect}</td>
      <td>${m.penaltyCount}</td>
      <td>${fmt(m.best)}</td>
      <td>${fmt(m.worst)}</td>
      <td class="${dc}">${dt}</td>
      <td><button type="button" class="open-month-btn" data-open-month="${m.key}">Ver dias →</button></td>
    </tr>`;
  }).join("");

  document.querySelectorAll("[data-profile-month],[data-open-month]").forEach(el=>{
    el.addEventListener("click",()=>openProfileMonth(el.dataset.profileMonth||el.dataset.openMonth));
  });
}

function openProfileMonth(key){
  const ds=getDataset(key);
  if(!ds || !profileMonitor) return;
  currentMonthKey=key;
  currentMonitor=profileMonitor;
  $("monthFilter").value=key;
  $("monitorFilter").value=currentMonitor;
  renderKPIs(ds,aggregateByMonitor(ds));
  renderRanking(ds,aggregateByMonitor(ds));
  renderEvolution(ds,aggregateByMonitor(ds));
  renderTeamPenalties(ds);

  if(getMonitorAgg(ds,currentMonitor)){
    renderMonitorDetail();
  }else{
    $("detailMonitorName").textContent=currentMonitor;
    $("detailSubtitle").textContent=`Sem avaliação em ${ds.label}.`;
    $("dailyHistoryBody").innerHTML=`<tr class="no-data-row"><td colspan="5">Sem registros deste monitor no mês.</td></tr>`;
    $("dailyHistoryCount").textContent="0 registros";
  }
  renderProfileHub();
  document.getElementById("monthlyDetail")?.scrollIntoView({behavior:"smooth",block:"start"});
}

function renderDailyHistory(ds,monitor){
  if(!$("dailyHistoryBody")) return;
  const records=ds.records
    .filter(r=>norm(r.monitor)===norm(monitor))
    .sort((a,b)=>a.date-b.date);

  $("dailyHistoryCount").textContent=`${records.length} registro${records.length===1?"":"s"}`;

  if(!records.length){
    $("dailyHistoryBody").innerHTML=`<tr class="no-data-row"><td colspan="5">Sem registros no mês.</td></tr>`;
    return;
  }

  $("dailyHistoryBody").innerHTML=records.map(r=>{
    const occurrences=Object.keys(r.penalties);
    return `<tr>
      <td><strong>${r.date.toLocaleDateString("pt-BR")}</strong></td>
      <td><span class="daily-score">${fmt(r.score)}</span></td>
      <td>${r.penaltyCount}</td>
      <td>${fmt(r.penaltyPoints)}</td>
      <td class="daily-occurrences">${occurrences.length?occurrences.map(escapeHtml).join(" • "):'<span class="delta-up">Sem penalizações</span>'}</td>
    </tr>`;
  }).join("");
}


function chartBase(extra={}){
  const base={responsive:true,maintainAspectRatio:false,animation:{duration:500},plugins:{legend:{position:"bottom"},tooltip:{mode:"index",intersect:false}},scales:{x:{grid:{display:false}},y:{beginAtZero:true,grid:{color:"rgba(30,60,90,.08)"}}}};
  return deepMerge(base,extra);
}
function deepMerge(a,b){const out={...a};for(const k in b){if(b[k]&&typeof b[k]==="object"&&!Array.isArray(b[k]))out[k]=deepMerge(a[k]||{},b[k]);else out[k]=b[k];}return out}
function shortLabel(s){const x=String(s).replace(/\s+/g," ").trim();return x.length>28?x.slice(0,27)+"…":x}
function escapeHtml(s){return String(s).replace(/[&<>"']/g,m=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#039;"}[m]))}
