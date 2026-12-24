"use strict";

// A revisão completa do dia, inclusive itens NORMAL, determina os limites das O.S.
(function (root) {
  const core = typeof module !== "undefined" && module.exports
    ? require("../shared/data-engine.js") : root.CMDataEngine;
  const { norm, text, isoDate, isOSItem } = core;
  const regions = ["1", "2", "3", "4", "5", "6"];
  const standard = [
    "Acima do Informado", "Coleta Realizada", "Sem Material no local",
    "Roteiro desviado pela fiscalização (informar solicitante e destino)",
    "Apoio a item de outra caçamba", "Material de uso do proprietário",
    "Material diferente da OS (informar qual tipo de material)",
    "Veículo estacionado, material acima de 1 m³ (informar placa)",
    "Rua não localizada", "Número não localizado", "Rua interditada (acima de 1m³ e distância maior que 100m)",
    "Grande fluxo de veículo no local", "Área de risco", "Material em combustão", "Material Removido realimentado",
  ];
  const int = v => /^\d+$/.test(text(v)) && Number.isSafeInteger(+v) && +v > 0 ? +v : 0;
  const signature = (...values) => JSON.stringify(values.map(norm));
  const key = s => norm(s).replace(/\s+/g, "").replace(/[-.]/g, "");
  const cleanOccurrence = value => text(value).replace(/^\d{1,3}\s*[-.°º):]?\s+(?=[a-zá-ú])/i, "");
  const hasOccurrence = r => !!text(r.occurrence) && text(r.occurrence) !== "0";
  const dayId = date => typeof date === "string" ? date.slice(0,10) : isoDate(date);

  // Só os tipos observados têm padrão de execução. Os demais vão para a revisão.
  function classify(value) {
    const s = norm(cleanOccurrence(value)).replace(/O\.\s*S\.?/g,"OS");
    const rules = [
      [/^COLETA REALIZADA\b/, "coleta", "SIM"],
      [/^ROTEIRO DESVIADO PELA FISCALIZACAO\b/, "desvio", "SIM"],
      [/^APOIO A (?:ITEM|ITENS) DE OUTRA CACAMBA\b/, "apoio", "SIM"],
      [/^ACIMA DO INFORMADO\b/, "acima", "NÃO"],
      [/^SEM MATERIAL NO LOCAL\b/, "sem", "NÃO"],
      [/^MATERIAL DIFERENTE DA OS\b/, "diferente", "NÃO"],
      [/^MATERIAL DE USO DO PROPRIETARIO\b/, "proprietario", "NÃO"],
      [/^VEICULO ESTACIONADO\b/, "veiculo", "NÃO"],
    ];
    const match = rules.find(([pattern]) => pattern.test(s));
    return match ? {kind:match[1], exec:match[2]} : {kind:"outra", exec:""};
  }

  function joinList(values) {
    return values.length < 2 ? values.join("") : values.slice(0,-1).join(", ") + " e " + values.at(-1);
  }

  function runs(numbers) {
    const parts = [];
    for (const n of [...new Set(numbers)].sort((a,b) => a-b)) {
      const prev = parts.at(-1);
      if (prev && n === prev[1]+1) prev[1] = n;
      else parts.push([n,n]);
    }
    return parts;
  }

  function formatRuns(parts) {
    const words = parts.flatMap(([a,b]) => b-a >= 2 ? [a+" ao "+b] : a===b ? [String(a)] : [String(a),String(b)]);
    return words.at(-1)?.includes(" ao ") ? words.join(", ") : joinList(words);
  }
  const formatItems = numbers => formatRuns(runs(numbers));
  const length = r => r[1]-r[0]+1;

  // Convenção de apresentação do supervisor. Os itens de origem nunca são alterados.
  // Compactar somente lacunas curtas de coletados normais, preservando outra ocorrência.
  function itemLabels(numbers, kind, block, observation) {
    const parts = runs(numbers);
    const exact = formatRuns(parts);
    if (kind === "sem" && parts.length>1)
      return {items:joinList([...new Set(numbers)].sort((a,b)=>a-b)), exact};
    if (kind !== "acima" || numbers.length<5 || parts.length<2) return {items:exact,exact};
    const grouped = [];
    const fullAt = Number(/item anterior\s*\(\s*(\d+)/i.exec(observation)?.[1]);
    for (const part of parts) {
      const prev = grouped.at(-1);
      const gap = prev ? part[0]-prev[1]-1 : Infinity;
      const canJoin = gap>0 && gap<=2 && Array.from({length:gap},(_,i)=>prev[1]+1+i)
        .every(n => block.normal.has(n) && !block.occupied.has(n));
      // Nunca esconder duas coletas se uma delas é a referência explícita da lotação.
      const keepGap = prev && gap>1 && prev[1]<fullAt && fullAt<part[0];
      const longRun = prev && (length(prev)>=5 || (length(prev)>=4 && length(part)>=2));
      const afterOccurrence = prev && block.occupied.has(prev[0]-1);
      const isolated = prev && ((length(prev)===1 && length(part)>=3) ||
        (length(part)===1 && afterOccurrence && length(prev)>=2));
      if (canJoin && !keepGap && !prev.joined && (longRun || (gap===1 && isolated))) {
        prev[1]=part[1];
        prev.joined=true;
      }
      else grouped.push(part.slice());
    }
    return {items:formatRuns(grouped),exact};
  }

  function regionCodes(raw) {
    const s = norm(raw).replace(/(?:RPA|GOFI|STFI|DVFI)\s*[-:]?\s*/g,"").trim();
    const codes = s.split(/\s*[/,;+&-]\s*/).map(x=>String(Number(x)));
    return codes.every(x=>regions.includes(x)) ? codes : [];
  }
  function resolveRegion(value, index, count) {
    const list = regionCodes(value);
    if (list.length===1) return list[0];
    return count>1 && list.length===count && index>=0 ? list[index] : "";
  }

  // Mantém a ordem original das linhas. O primeiro item de uma ordem pode não entrar no informe.
  function splitTrip(all) {
    const codes = text(all[0].os).split(/\s*\/\s*/);
    const paired = codes.length>1;
    const blocks = [];
    const free = [];
    let prev = 0;
    if (paired) {
      for (const r of all) {
        const n = int(r.item);
        if (!isOSItem(r) || !n) { free.push(r); continue; }
        if (n===1 || !blocks.length) blocks.push([]);
        if (n<=prev && n!==1) blocks.at(-1).unordered=true;
        blocks.at(-1).push(r);
        prev=n;
      }
    } else blocks.push(all);
    const certain = !paired || (codes.every(x=>/^\d+$/.test(x)) &&
      new Set(codes).size===codes.length && blocks.length===codes.length &&
      blocks.every(b=>!b.unordered && int(b[0].item)===1));
    function build(rows, index, pending=false) {
      const normal = new Set(), occupied = new Set(), unattended = new Set();
      for (const r of rows) {
        const n = int(r.item);
        if (!isOSItem(r) || !n) continue;
        if (hasOccurrence(r)) occupied.add(n);
        else if (norm(r.status)==="COLETADO") normal.add(n);
        if (norm(r.status)==="NAO COLETADO SEM JUSTIFICATIVA") unattended.add(n);
      }
      return {rows, normal, occupied, unattended, index, count:codes.length, pending,
        os:pending ? text(all[0].os) : codes[index], rawOs:text(all[0].os)};
    }
    const resolved = blocks.map((b,i)=>build(b,i,!certain));
    // Um desvio solto de uma O.S. composta só pode ser resolvido com fiscal exclusivo.
    for (const r of free) {
      if (!hasOccurrence(r)) continue;
      const matches = certain && text(r.emlurbFiscal) ? resolved.filter(b=>b.rows.some(o=>norm(o.emlurbFiscal)===norm(r.emlurbFiscal))) : [];
      if (matches.length===1) matches[0].rows.push(r);
      else resolved.push(build([r],-1,true));
    }
    return resolved;
  }

  function observationParts(r, kind) {
    const note = text(r.justification);
    if (kind==="desvio") {
      const m = note.match(/^\s*solicitante\s*:\s*(.+?)\s*[-–—]\s*destino\s*:\s*:?\s*(.+?)\s*$/is);
      if (m) return {key:"desvio "+m[1], requester:m[1], destination:m[2]};
    }
    if (kind==="apoio") {
      const m=note.match(/^apoio\s+(?:ao|aos)\s+ite(?:m|ns)\s*\(?\s*(\d+)\s*\)?\s+da\s+o\.?\s*s\.?\s*\(?\s*([\d/]+)\s*\)?\.?\s*$/i);
      if (m) return {key:"apoio "+m[2], target:m[2], item:+m[1]};
    }
    return {key:"nota "+note};
  }

  function makeNote(group, blocks, warnings) {
    const {parts,rows,kind,block} = group;
    const note=text(rows[0].justification);
    if (parts[0].requester) {
      if (parts.length===1) return note;
      if (parts.length>2) warnings.push("Confira os destinos agrupados com o solicitante e as linhas de origem.");
      const destinations = new Map();
      for (const p of parts) {
        const id=norm(p.destination);
        if (!destinations.has(id)) destinations.set(id,{label:p.destination,n:0});
        destinations.get(id).n++;
      }
      const dest = [...destinations.values()].map(d=>d.label+(d.n>1?" ("+d.n+" vezes)":""));
      return "Solicitante: "+parts[0].requester+" - Destino: "+joinList(dest);
    }
    if (parts[0].target) {
      return "Apoio ao item ("+formatItems(parts.map(p=>p.item))+") da O.S ("+parts[0].target+").";
    }
    if (kind==="desvio" || kind==="apoio") warnings.push("Confira a observação desta ocorrência.");
    if (kind==="acima" && block.count>1 && !block.pending) {
      const m=note.match(/item anterior\s*\(\s*(\d+)\s*\)/i);
      if (m) {
        const n=+m[1], collected=b=>b.rows.some(r=>isOSItem(r) && int(r.item)===n && norm(r.status)==="COLETADO");
        const siblings=blocks.filter(b=>b!==block && !b.pending && collected(b));
        if (!collected(block) && siblings.length===1)
          return note.replace(m[0],"item anterior ("+m[1]+" O.S "+siblings[0].os+")");
        if (!collected(block) || siblings.length) warnings.push("Confira em qual O.S. a caçamba encheu.");
      }
    }
    return note;
  }

  function renderGroup(group, blocks) {
    const {rows, block, kind, region, exec} = group, first=rows[0];
    const warnings = [];
    const obs = makeNote(group,blocks,warnings);
    const numbers = rows.map(r=>int(r.item)).filter(Boolean);
    const labels = itemLabels(numbers,kind,block,obs);
    const others = [...new Set(rows.map(r=>text(r.item)).filter(s=>s && !int(s) && !/^[-–—]$/.test(s)))];
    if (others.length) {
      labels.items=[labels.items,...others].filter(Boolean).join(", ");
      labels.exact=[labels.exact,...others].filter(Boolean).join(", ");
    }
    if (kind==="apoio" || kind==="desvio") labels.items=labels.exact="";
    if (labels.items !== labels.exact && kind==="acima") warnings.push("O intervalo resumido inclui item coletado. Confira os itens de origem.");
    if (kind==="veiculo" && norm(first.occurrence).includes("INFORMAR PLACA") && !obs)
      warnings.push("Confira a placa do veículo que impediu a coleta.");
    if (block.pending) warnings.push("A sequência de itens não identifica uma única O.S. Confira a divisão.");
    if (numbers.length!==new Set(numbers).size && kind!=="apoio" && kind!=="desvio")
      warnings.push("Há itens com numeração repetida na origem.");
    if (kind!=="apoio" && kind!=="desvio" && !labels.items) warnings.push("Confira o número dos itens.");
    return {
      rpa:region, plate:text(first.plate), shift:text(first.shift), os:block.os,
      fiscal:text(first.emlurbFiscal), ...labels, exec, occurrence:cleanOccurrence(first.occurrence),
      obs, kind, warnings, source:rows, composite:block.rawOs, pendingOS:block.pending,
      order:first.sourceRow, changed:false,
    };
  }

  function build(rows, date) {
    const selected = rows.filter(r=>dayId(r.date)===date);
    const trips = new Map(), result=[];
    selected.forEach((r,i)=>{
      const id=signature(r.os, key(r.plate), r.shift, text(r.os) ? "" : i);
      if (!trips.has(id)) trips.set(id,[]);
      trips.get(id).push(r);
    });
    for (const all of trips.values()) {
      const blocks=splitTrip(all);
      for (const block of blocks) {
        const groups=new Map();
        for (const r of block.rows) {
          if (!hasOccurrence(r)) continue;
          const region=resolveRegion(r.rpa,block.pending?-1:block.index,block.count);
          const {kind,exec}=classify(r.occurrence);
          const part=observationParts(r,kind);
          // Não juntar "sem material" através de registros sem justificativa.
          const segment=kind==="sem" ? [...block.unattended].filter(n=>n<int(r.item)).length : 0;
          const id=signature(region || r.rpa,r.emlurbFiscal,cleanOccurrence(r.occurrence),part.key,segment);
          if (!groups.has(id)) groups.set(id,{rows:[],parts:[],kind,exec,region,block});
          const g=groups.get(id);
          g.rows.push(r);
          g.parts.push(part);
        }
        for (const g of groups.values()) result.push(renderGroup(g,blocks));
      }
    }
    return result.sort((a,b)=>a.order-b.order);
  }

  function problems(row) {
    const pending=[];
    if (!regions.includes(row.rpa)) pending.push("Selecione a RPA.");
    if (!text(row.os) || (row.pendingOS && text(row.os)===row.composite))
      pending.push("Identifique a O.S. desta linha.");
    if (!["SIM","NÃO"].includes(row.exec)) pending.push("Defina a execução.");
    if (!text(row.occurrence)) pending.push("Informe a ocorrência.");
    if (!text(row.plate) || !text(row.shift) || !text(row.fiscal))
      pending.push("Complete placa, turno e fiscal do contratante.");
    return pending;
  }
  const api={build, classify, regions, standard, problems, formatItems, hasOccurrence, resolveRegion};
  root.InformesEngine=api;
  if (typeof module!=="undefined" && module.exports) module.exports=api;
})(typeof window!=="undefined" ? window : globalThis);
