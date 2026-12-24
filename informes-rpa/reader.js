"use strict";

(function(root) {
  const {norm,text,isoDate,findSheet}=root.CMDataEngine;
  const aliases={
    plate:["PLACA","PLACA DO VEÍCULO","PLACA VEÍCULO"], shift:["TURNO","TURNO DIA NOITE"],
    date:["DATA","DATA DA COLETA"], os:["Nº O.S.","Nº DA O.S.","NÚM.O.S.","OS","ORDEM DE SERVIÇO"],
    rpa:["RPA","GOFI"],item:["ITEM","Nº DOS ITENS"],address:["ENDEREÇO"],
    emlurbFiscal:["FISCAL DO CONTRATANTE","FISCAL DA EMLURB","FISCAL EMLURB"],status:["STATUS"],
    justification:["JUSTIFICATIVA / OBS.","JUSTIFICATIVA","OBSERVAÇÕES","OBSERVAÇÃO"],
    occurrence:["OCORRÊNCIA","OCORRÊNCIAS"]
  };
  const headerKey=s=>norm(s).replace(/N[º°]/g,"N").replace(/[^A-Z0-9]/g,"");
  const list=(node,name)=>node.getElementsByTagNameNS("*",name);
  const first=(node,name)=>list(node,name)[0];
  function xml(raw) {
    const doc=new DOMParser().parseFromString(raw,"application/xml");
    if(first(doc,"parsererror")) throw new Error("Não foi possível interpretar o XML do Excel. Salve uma cópia em .xlsx.");
    return doc;
  }
  function readRich(node) {
    return Array.from(list(node,"t"),t=>t.textContent).join("").replace(/_x([0-9a-f]{4})_/gi,(_,code)=>String.fromCharCode(parseInt(code,16)));
  }
  function value(c,strings) {
    const t=c.getAttribute("t");
    if(t==="inlineStr") return readRich(c);
    if(t==="e") return "";
    const v=first(c,"v")?.textContent ?? "";
    return t==="s" ? (strings[+v]??"") : v;
  }

  function asDate(v,date1904) {
    const raw=text(v);
    if(/^\d{4,5}(?:\.\d+)?$/.test(raw)) {
      const n=Math.floor(+raw)+(date1904?1462:0);
      if(n>=20000 && n<100000) return new Date((n-25569)*86400000).toISOString().slice(0,10);
      return "";
    }
    let d,m,y;
    const br=raw.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:\s.*)?$/);
    const iso=raw.match(/^(\d{4})-(\d\d)-(\d\d)(?:[T ].*)?$/);
    if(br) [,d,m,y]=br;
    else if(iso) [,y,m,d]=iso;
    else return "";
    const date=new Date(+y,+m-1,+d);
    return date.getFullYear()===+y && date.getMonth()===+m-1 && date.getDate()===+d ? isoDate(date) : "";
  }
  function matchCols(cells,strings) {
    const mapping=new Map();
    for(const c of cells) {
      const col=c.getAttribute("r")?.replace(/\d+$/,"");
      if(!col) continue;
      const name=headerKey(value(c,strings));
      for(const [field,options] of Object.entries(aliases)){
        if(!mapping.has(field) && options.some(o=>headerKey(o)===name)) mapping.set(field,col);
      }
    }
    if(!mapping.has("date") || !mapping.has("os") || !mapping.has("rpa")) return null;
    const missing=Object.keys(aliases).filter(f=>f!=="address" && !mapping.has(f));
    if(missing.length) throw new Error("Confira o cabeçalho da aba REVISÃO_VIAGENS. Faltam "+missing.map(f=>aliases[f][0]).join(", ")+".");
    return new Map(Array.from(mapping,([k,v])=>[v,k]));
  }
  const pause=()=>new Promise(resolve=>setTimeout(resolve,0));
  async function read(buffer,progress=()=>{}) {
    const zip=root.InformeZip.open(buffer);
    const doc=xml(await zip.text("xl/workbook.xml"));
    const date1904=/^(1|true)$/.test(first(doc,"workbookPr")?.getAttribute("date1904"));
    const sheets=Array.from(list(doc,"sheet"));
    const names=sheets.map(n=>n.getAttribute("name"));
    const name=findSheet({SheetNames:names},"REVISÃO_VIAGENS");
    if(!name) throw new Error("Selecione a Planilha Geral. Este arquivo não contém a aba REVISÃO_VIAGENS.");
    const targetSheet=sheets[names.indexOf(name)];
    const id=targetSheet.getAttribute("r:id") || targetSheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships","id");
    const rels=xml(await zip.text("xl/_rels/workbook.xml.rels"));
    const rel=Array.from(list(rels,"Relationship")).find(n=>n.getAttribute("Id")===id);
    if(!id || !rel) throw new Error("Não foi possível localizar a aba de revisão.");
    const path=new URL(rel.getAttribute("Target"),"https://local.invalid/xl/").pathname.slice(1);
    progress(18,"Lendo a aba REVISÃO_VIAGENS");
    const strings=zip.has("xl/sharedStrings.xml") ? Array.from(list(xml(await zip.text("xl/sharedStrings.xml")),"si"), readRich) : [];
    const raw=await zip.text(path);
    // Processa o XML em blocos. Não cria um DOM para as centenas de milhares de células auxiliares.
    const namespaces=raw.match(/<(?:\w+:)?worksheet\b([^>]*)>/)?.[1].match(/xmlns(?::[\w.-]+)?="[^"]*"/g)?.join(" ")||"";
    const rows=/<((?:\w+:)?row)\b[^>]*?(?:\/>|>[\s\S]*?<\/\1\s*>)/g;
    const byDay=new Map();
    let map=null, batch=[], rowCount=0, ignored=0, last=0, scanned=0, bound=null;
    function parseBatch() {
      const batchDoc=xml("<rows "+namespaces+">"+batch.join("")+"</rows>");
      for (const row of list(batchDoc,"row")) {
        const sourceRow=+row.getAttribute("r")||scanned+1;
        scanned++;
        if(!map) {
          map=matchCols(list(row,"c"),strings);
          if(!map && scanned>=40) throw new Error("Cabeçalho da revisão não encontrado nas primeiras 40 linhas.");
          if(map && [...map.keys()].every(col=>col.length===1 && col<="P")) {
            bound=/<(?:\w+:)?c\b[^>]*\br="(?:[Q-Z]|[A-Z]{2,})\d+"/;
          }
          continue;
        }
        const obj={sourceRow};
        for (const c of list(row,"c")) {
          const col=c.getAttribute("r")?.replace(/\d+$/,"");
          const field=map.get(col);
          if(field) obj[field]=text(value(c,strings));
        }
        if(!obj.os && !obj.status && !obj.occurrence && !obj.item)continue;
        obj.date=asDate(obj.date,date1904);
        if(!obj.date) {
          if(root.InformesEngine.hasOccurrence(obj)) ignored++;
          continue;
        }
        if(!byDay.has(obj.date)) byDay.set(obj.date,[]);
        byDay.get(obj.date).push(obj);
        rowCount++;
      }
      batch=[];
    }
    let match;
    while((match=rows.exec(raw))){
      const row=match[0], i=bound?row.search(bound):-1;
      batch.push(i<0?row:row.slice(0,i)+"</"+match[1]+">");
      if(batch.length>=180) {
        parseBatch();
        if(performance.now()-last>65) {
          progress(35+Math.round(60*rows.lastIndex/raw.length),"Organizando as viagens por data");
          await pause();last=performance.now();
        }
      }
    }
    if(batch.length) parseBatch();
    if(!map || !rowCount) throw new Error("A aba REVISÃO_VIAGENS não tem registros com data válida.");
    return {byDay,rowCount,ignored};
  }
  root.InformeReader={read,asDate};
})(window);
