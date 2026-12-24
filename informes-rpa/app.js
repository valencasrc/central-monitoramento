"use strict";

(() => {
  const $ = id=>document.getElementById(id);
  const E=window.InformesEngine, Excel=window.InformeExcel, Drive=window.CMDriveLoader;
  const {norm}=window.CMDataEngine;
  const fields=["rpa","shift","plate","os","fiscal","items","occurrence","exec","obs"];
  const input=name=>$("editForm").elements.namedItem(name);
  const days=new Map();
  const state={file:null,date:"",tab:"all",month:"",busy:false,editing:null,copyOf:null,dirty:new Set()};
  const allRows=()=>days.get(state.date)||[];
  const labelDate=date=>date.split("-").reverse().join("/");
  const format=n=>n.toLocaleString("pt-BR");
  const countText=(n,word)=>format(n)+" "+word+(n===1?"":"s");
  const escape=value=>String(value??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const icon=id=>'<svg aria-hidden="true"><use href="#'+id+'"/></svg>';
  const issues=r=>E.problems(r).length>0;
  const hints=r=>!r.changed && r.warnings.length>0;
  const rowKey=r=>allRows().indexOf(r);
  const sleep=ms=>new Promise(resolve=>setTimeout(resolve,ms));
  let toastTimer;

  function toast(message) {
    clearTimeout(toastTimer);
    $("toast").textContent=message;
    toastTimer=setTimeout(()=>{$("toast").textContent="";},4500);
  }
  function error(message="") {
    $("error").hidden=!message;
    $("error").textContent=message;
    if(message) $("error").focus();
  }
  function progress(n,message) {
    $("bar").style.width=n+"%";
    $("loadingMessage").textContent=message;
  }
  async function run(title,fn) {
    if(state.busy)return;
    state.busy=true;
    error();
    $("loadingTitle").textContent=title;
    progress(5,"Preparando os dados");
    $("loading").showModal();
    window.CMLoadingExperience.start();
    let failure;
    try {await sleep(40);await fn();progress(100,"Concluído");await sleep(140);}
    catch(e){console.error(e);failure=e.message||"O processamento foi interrompido. Tente novamente.";}
    finally{
      window.CMLoadingExperience.stop();
      $("loading").close();state.busy=false;
    }
    if(failure) error(failure);
  }
  $("loading").addEventListener("cancel",event=>event.preventDefault());

  function setupMonths() {
    const configs=Drive.periods();
    $("year").textContent=window.DATA_SOURCE?.year||"";
    const available=Object.keys(configs).filter(k=>window.DATA_SOURCE?.enabled!==false && Drive.hasPeriodUrl(configs[k]));
    for(const k of Object.keys(configs).sort((a,b)=>a.localeCompare(b,"pt-BR",{numeric:true}))){
      const button=document.createElement("button");
      button.textContent=configs[k].label||k;
      button.disabled=!available.includes(k);
      button.setAttribute("aria-pressed","false");
      button.addEventListener("click",()=>{
        for(const b of $("months").children)b.setAttribute("aria-pressed",String(b===button));
        state.month=k;
        $("getDrive").disabled=false;
        $("monthNote").textContent=configs[k].sourceName||button.textContent;
      });
      $("months").append(button);
    }
    if(!available.length)$("monthNote").textContent="Sem meses configurados. Escolha um Excel local.";
  }

  function showSource(show) {
    $("sourcePanel").hidden=!show;
    $("steps").hidden=!show||!!state.file;
    $("workspace").hidden=show;
    $("cancelChange").hidden=!state.file;
    error();
  }
  function loadSource(name,obtain) {
    if(state.dirty.size && !confirm("Trocar a planilha vai descartar as edições de todos os dias. Continuar?"))return;
    return run("Carregando a Planilha Geral", async()=>{
      progress(9,"Abrindo "+name);
      const data=await window.InformeReader.read(await obtain(),progress);
      days.clear();
      state.dirty.clear();
      state.file=data; state.date=""; state.tab="all";
      $("fileLabel").textContent=name;
      const dates=Array.from(data.byDay.keys()).sort();
      $("summary").textContent=countText(data.rowCount,"registro")+" · "+countText(dates.length,"dia")+" com dados";
      $("date").replaceChildren(new Option("Selecione a data",""));
      for(const date of dates) {
        const n=data.byDay.get(date).filter(E.hasOccurrence).length;
        $("date").add(new Option(labelDate(date)+"  ·  "+n+" registro"+(n===1?"":"s"),date));
      }
      $("date").value="";
      $("importWarning").hidden=!data.ignored;
      $("importWarning").textContent=data.ignored+" ocorrências sem data válida ficaram fora da seleção. Confira a planilha.";
      showSource(false);
      chooseDay();
      window.scrollTo(0,0);
    });
  }
  function receive(file) {
    if(!file || state.busy) return;
    if(!/\.(xlsx|xlsm)$/i.test(file.name)){
      error("Escolha a Planilha Geral em formato .xlsx ou .xlsm.");return;
    }
    loadSource(file.name,()=>file.arrayBuffer());
  }
  $("pick").onclick=()=>$("fileInput").click();
  $("fileInput").onchange=e=>{const file=e.target.files[0];e.target.value="";receive(file);};
  $("getDrive").onclick=()=>{
    const cfg=Drive.periodConfig(state.month);
    if(cfg)loadSource(cfg.sourceName||cfg.label,()=>Drive.fetchPeriodBuffer(state.month));
  };
  for(const type of ["dragenter","dragover","dragleave","drop"]) {
    $("drop").addEventListener(type,e=>{
      e.preventDefault();
      $("drop").classList.toggle("over",type==="dragenter"||type==="dragover");
      if(type==="drop")receive(e.dataTransfer.files[0]);
    });
  }
  $("change").onclick=()=>showSource(true);
  $("cancelChange").onclick=()=>showSource(false);
  function clearFilters() {$("filter").value="";$("situation").value="all";}
  function chooseDay() {
    const date=$("date").value;
    state.date=date;state.tab="all";
    clearFilters();error();
    $("review").hidden=!date;
    $("zip").disabled=!date;
    $("catalog").textContent="Selecione um dia para gerar os informes.";
    if(!date)return;
    if(!days.has(date))days.set(date,E.build(state.file.byDay.get(date),date));
    draw();
  }
  $("date").onchange=chooseDay;
  $("filter").oninput=drawTables;
  $("situation").onchange=drawTables;
  $("tabs").onclick=e=>{
    const btn=e.target.closest("[data-tab]");
    if(!btn)return;
    state.tab=btn.dataset.tab;
    clearFilters();
    draw();
    $("tabs").querySelector('[aria-pressed="true"]').scrollIntoView({block:"nearest",inline:"nearest"});
  };
  function pendingView() {
    state.tab="all";clearFilters();$("situation").value="pending";draw();
    $("review").scrollIntoView({block:"start"});
  }
  function draw() {
    const all=allRows(),pending=all.filter(issues).length;
    const notices=all.filter(hints).length;
    const raw=state.file.byDay.get(state.date).filter(E.hasOccurrence).length;
    $("catalog").textContent=countText(raw,"registro")+" de origem · "+countText(all.length,"linha")+" no dia";
    $("tabs").innerHTML=["all",...E.regions].map(region=>{
      const subset=region==="all"?all:all.filter(r=>r.rpa===region);
      return '<button data-tab="'+region+'" aria-pressed="'+(state.tab===region)+'">'+
        (region==="all"?"Todas":"RPA "+region)+' <span>'+subset.length+'</span>'+
        (subset.some(issues)?'<b aria-label="Com pendências">●</b>':"")+'</button>';
    }).join("");
    $("reset").disabled=!state.dirty.has(state.date);
    $("advisory").hidden=!(pending||notices);
    if(pending) $("advisory").innerHTML="<span><b>"+countText(pending,"linha")+" pendente"+(pending===1?"":"s")+".</b> Confira os campos indicados antes de baixar o lote.</span><button>Ver pendências</button>";
    else if(notices)$("advisory").innerHTML="<span><b>"+countText(notices,"linha")+" para conferir.</b> Abra a edição para comparar o resumo com a revisão original. Você já pode baixar os arquivos.</span><button>Conferir linhas</button>";
    $("advisory").onclick=e=>{
      if(!e.target.closest("button")) return;
      if(pending) return pendingView();
      state.tab="all";clearFilters();$("situation").value="hint";draw();
    };
    drawTables();
  }

  function rowMarkup(row) {
    const pending=issues(row);
    const badge=pending?'<small class="flag">Pendente</small>':hints(row)?'<small class="flag">Conferir</small>':row.changed?'<small class="changed">Editada</small>':"";
    const detail=row.composite && row.composite!==row.os ? '<small>'+escape(row.composite)+'</small>':"";
    const fields=[
      ["O.S. / turno","<strong>"+escape(row.os||"Sem O.S.")+"</strong>"+detail+"<small>"+escape(row.shift)+"</small>"+badge],
      ["Placa / fiscal","<b>"+escape(row.plate)+"</b><small>"+escape(row.fiscal)+"</small>"],
      ["Itens",escape(row.items||"—")],
      ["Execução",'<span class="label '+(!row.exec?"pending":row.exec==="NÃO"?"no":"")+'">'+escape(row.exec||"Definir")+"</span>"],
      ["Ocorrência",escape(row.occurrence)],["Observações",escape(row.obs||"—")],
      ["",'<button class="icon" data-edit="'+rowKey(row)+'" title="Editar e ver origem" aria-label="Editar O.S. '+escape(row.os)+'">'+icon("edit")+'</button>']
    ];
    return "<tr>"+fields.map(([label,html])=>'<td data-label="'+label+'">'+html+"</td>").join("")+"</tr>";
  }
  function drawTables() {
    if(!state.date)return;
    const q=norm($("filter").value);
    const status=$("situation").value;
    const selected=allRows().filter(r=>state.tab==="all"||state.tab===r.rpa);
    const visible=selected.filter(r=>
      (!q || norm(fields.map(f=>r[f]).join(" ")+" "+r.composite).includes(q)) &&
      (status==="all" || (status==="pending" && issues(r)) || (status==="hint" && hints(r)) || (status==="changed" && r.changed)));
    $("reviewTitle").textContent=state.tab==="all"?"Conferência do dia":"Conferência da RPA "+state.tab;
    $("totals").textContent=visible.length+" de "+selected.length+" linhas · "+new Set(selected.map(r=>r.os)).size+" O.S. · "+labelDate(state.date);
    const regionList=state.tab==="all"?["",...E.regions]:[state.tab];
    const html=regionList.map(region=>{
      const records=visible.filter(r=>r.rpa===region);
      const n=selected.filter(r=>r.rpa===region).length;
      if(!records.length && (!region || (n && state.tab==="all") || (!n && (q || status!=="all"))))return "";
      const section='<div class="sectionTop"><h3>'+(region?"RPA "+region:"Definir RPA")+
        ' <small>'+countText(n,"linha")+'</small></h3>'+(region?'<button class="secondary" data-export="'+region+'">'+icon("download")+"Excel da RPA "+region+"</button>":"")+'</div>';
      if(!records.length)return section+'<div class="empty">'+(n?"Nenhuma linha corresponde ao filtro.":"Sem ocorrências. O Excel desta RPA terá apenas o cabeçalho.")+'</div>';
      return section+'<div class="gridScroll"><table aria-label="'+(region?"RPA "+region:"Sem RPA")+'"><thead><tr>'+
        ["O.S. / Turno","Placa / Fiscal","Itens","Execução","Ocorrência","Observações","Editar"].map(t=>"<th>"+t+"</th>").join("")+
        '</tr></thead><tbody>'+records.map(rowMarkup).join("")+'</tbody></table></div>';
    }).join("");
    $("tables").innerHTML=html||'<div class="empty">Nenhuma linha corresponde ao filtro.</div>';
  }
  $("tables").onclick=e=>{
    const btn=e.target.closest("button");
    if(!btn)return;
    if(btn.dataset.export)exportRegions([btn.dataset.export]);
    if(btn.hasAttribute("data-edit"))edit(allRows()[+btn.dataset.edit]);
  };
  $("zip").onclick=()=>exportRegions(E.regions);
  function download(name,bytes,type) {
    const url=URL.createObjectURL(new Blob([bytes],{type}));
    const a=document.createElement("a");
    a.href=url;a.download=name;
    $("loading").appendChild(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),60000);
  }
  async function exportRegions(regions) {
    const rows=allRows(),date=state.date;
    if(!date || state.busy)return;
    if(rows.some(r=>(!r.rpa || regions.includes(r.rpa)) && issues(r))){
      pendingView();toast("Resolva as pendências da seleção antes de baixar.");return;
    }
    const many=regions.length>1;
    const empty=regions.filter(n=>!rows.some(r=>r.rpa===n));
    if(empty.length && !confirm("RPA "+empty.join(", ")+" sem ocorrências. Gerar o arquivo com o cabeçalho mesmo assim?"))return;
    await run(many?"Gerando o lote de informes":"Gerando o informe",async()=>{
      const files={};
      for(const n of regions) {
        progress(10+80*regions.indexOf(n)/regions.length,"Preparando o Excel da RPA "+n);
        files[Excel.filename(date,n)]=await Excel.workbook(date,n,rows.filter(r=>r.rpa===n));
      }
      progress(94,"Preparando o download");
      if(many)download(Excel.zipname(date),await window.InformeZip.pack(files,false),"application/zip");
      else download(Object.keys(files)[0],Object.values(files)[0],"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      toast(many?"ZIP gerado com os seis informes.":"Excel da RPA "+regions[0]+" gerado.");
    });
  }

  function markChanged() {
    state.dirty.add(state.date);
    $("editor").close();
    clearFilters();draw();
  }
  function edit(row=null,copy=false) {
    const record=row||{rpa:state.tab==="all"?"":state.tab,source:[],warnings:[]};
    state.editing=copy?null:row;
    state.copyOf=copy?row:null;
    $("editTitle").textContent=copy?"Duplicar linha":row?"Editar linha":"Nova linha";
    $("editDate").textContent="INFORME DE "+labelDate(state.date);
    for(const f of fields) {
      const el=input(f),v=record[f]||"";
      if(f==="shift" && v && !Array.from(el.options).some(o=>o.value===v))el.add(new Option(v,v));
      el.value=v;
    }
    $("osChoices").replaceChildren(...(record.composite||"").split("/").filter(Boolean).map(code=>new Option(code,code)));
    const choices=$("orderButtons");
    choices.replaceChildren();
    choices.hidden=!record.pendingOS;
    if(record.pendingOS) {
      for(const code of new Set(record.composite.split("/").map(s=>s.trim()).filter(Boolean))) {
        const btn=document.createElement("button");
        btn.type="button";btn.className="secondary";btn.textContent="Usar O.S. "+code;
        btn.onclick=()=>{input("os").value=code;input("os").focus();};
        choices.append(btn);
      }
    }
    $("remove").hidden=$("duplicate").hidden=!state.editing;
    $("formError").hidden=true;
    const messages=row?[...E.problems(row),...row.warnings]:[];
    $("hints").textContent=messages.join(" ");
    $("hints").hidden=!messages.length;
    $("origin").hidden=!record.source.length;
    $("origin").open=!!messages.length;
    $("originLabel").textContent="Ver na REVISÃO_VIAGENS · "+countText(record.source.length,"registro");
    $("sourceRows").innerHTML=record.source.map(s=>"<p><b>Linha "+s.sourceRow+" · O.S. "+escape(s.os)+" · RPA "+escape(s.rpa)+" · Item "+escape(s.item||"—")+
      "</b><br>"+escape([s.status,s.occurrence,s.address,s.justification].filter(Boolean).join(" · "))+"</p>").join("");
    $("alternate").hidden=true;
    $("alternate").replaceChildren();
    if(record.exact && record.exact!==record.items){
      for(const [label,value] of [["Usar itens de origem",record.exact],["Usar resumo",record.items]]) {
        const button=document.createElement("button");
        button.type="button";button.className="secondary";
        button.textContent=label+" · "+value;
        button.onclick=()=>{input("items").value=value;};
        $("alternate").append(button);
      }
      $("alternate").hidden=false;
    }
    if(!$("editor").open)$("editor").showModal();
    $("editor").querySelector(".body").scrollTop=0;
  }
  input("occurrence").oninput=()=>{
    input("exec").value=E.classify(input("occurrence").value).exec;
  };
  $("editForm").onsubmit=e=>{
    e.preventDefault();
    const existing=state.editing;
    const row={source:[],warnings:[],composite:"",...(existing||state.copyOf),changed:true};
    for (const f of fields)row[f]=input(f).value.trim();
    row.kind=E.classify(row.occurrence).kind;
    const missing=E.problems(row);
    if(missing.length) {
      $("formError").textContent=missing.join(" ");
      $("formError").hidden=false;
      $("formError").scrollIntoView({block:"nearest"});
      return;
    }
    if(existing)allRows()[rowKey(existing)]=row;
    else if(state.copyOf)allRows().splice(rowKey(state.copyOf)+1,0,row);
    else allRows().push(row);
    if(state.tab!=="all")state.tab=row.rpa;
    markChanged();toast("Linha salva na RPA "+row.rpa+".");
  };
  $("remove").onclick=()=>{
    if(state.editing && confirm("Excluir a linha da O.S. "+state.editing.os+" deste informe?")){
      allRows().splice(rowKey(state.editing),1);
      markChanged();toast("Linha removida do informe.");
    }
  };
  $("duplicate").onclick=()=>edit(state.editing,true);
  $("cancel").onclick=$("closeEdit").onclick=()=>$("editor").close();
  $("add").onclick=()=>edit();
  $("reset").onclick=()=>{
    if(confirm("Descartar as edições de "+labelDate(state.date)+" em todas as RPAs e recuperar os dados da planilha?")) {
      days.delete(state.date);state.dirty.delete(state.date);
      chooseDay();toast("Informe original restaurado.");
    }
  };
  window.addEventListener("beforeunload",e=>{
    if(state.dirty.size){e.preventDefault();e.returnValue="";}
  });
  for(const n of E.regions)input("rpa").add(new Option("RPA "+n,n));
  for(const name of E.standard)$("choices").append(new Option(name,name));
  setupMonths();
  // A demonstração só é carregada pelo link explícito do portal.
  if (new URLSearchParams(location.search).get("exemplo") === "1") {
    const cfg = Drive.periodConfig("12");
    loadSource(cfg.sourceName, () => Drive.fetchPeriodBuffer("12")).then(() => {
      if (!state.file?.byDay.has("2026-12-04")) return;
      $("date").value = "2026-12-04";
      chooseDay();
    });
  }
})();
