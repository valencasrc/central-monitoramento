"use strict";

// Mantém o modelo no pacote para que a geração local também funcione sem internet.
(function(root) {
  const prefix='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const main="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rels="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const spreadsheet="application/vnd.openxmlformats-officedocument.spreadsheetml.";
  const keys=["plate","shift","os","fiscal","items","exec","occurrence","obs"];
  const headings=["PLACA VEÍCULO","TURNO","Nº DA O.S.","FISCAL EXTERNO","Nº DOS ITENS","EXECUÇÃO","OCORRÊNCIA","OBSERVAÇÕES"];
  const widths=[22,13,15,18,16,14,43,47];
  // Altura fixa em pontos para os registros e para novas linhas no Excel.
  const dataRowHeight=32.25;
  const letters="ABCDEFGH";
  const xml=v=>String(v??"").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g,"")
    .replace(/_x([0-9a-f]{4})_/gi,"_x005F_x$1_")
    .replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
  const dateBR=date=>date.split("-").reverse().join(".");
  const filename=(date,region)=>"INFORME DE VOLUMOSOS MANUAL NÃO EXECUTADO - "+dateBR(date)+" - RPA "+region+".xlsx";
  const zipname=date=>"INFORMES DE VOLUMOSOS - "+dateBR(date)+".zip";

  function cell(ref,value,style=0,numeric=false) {
    if(numeric) return '<c r="'+ref+'" s="'+style+'"><v>'+value+'</v></c>';
    if(!value) return '<c r="'+ref+'" s="'+style+'"/>';
    if(String(value).length>32767) throw new Error("O conteúdo de "+ref+" ultrapassa o limite de texto do Excel.");
    // Texto da revisão é sempre texto literal, inclusive quando começa por "=".
    return '<c r="'+ref+'" s="'+style+'" t="inlineStr"><is><t xml:space="preserve">'+xml(value)+'</t></is></c>';
  }
  function sheet(date,n,records) {
    const serial=Date.parse(date+"T00:00:00Z")/86400000+25569;
    const choices=root.InformesEngine.standard, last=Math.max(5,records.length+4);
    const height=Math.max(last,choices.length);
    const rows=[];
    for(let i=1;i<=height;i++) {
      let ht=dataRowHeight,body="";
      if(i===1) {ht=21;body=cell("B1","COLETA MANUAL DE RESÍDUOS VOLUMOSOS - RPA "+n,5);}
      else if(i===2) {ht=18.75;body=cell("B2","INFORME DE SERVIÇO NÃO EXECUTADO",3);}
      else if(i===3) {ht=20;body=cell("B3","DATA: ",6)+cell("C3",serial,7,true);}
      else if(i===4) {
        ht=30;
        body=headings.map((v,j)=>cell(letters[j]+i,v,[8,9,9,10,9,11,9,8][j])).join("");
      } else if(i<=last) {
        const row=records[i-5]||{};
        const values=keys.map(k=>row[k]||"");
        body=values.map((v,j)=>cell(letters[j]+i,v,14,j===2 && /^[1-9]\d{0,14}$/.test(v))).join("");
      }
      if(i<=choices.length) body+=cell("J"+i,choices[i-1]);
      rows.push('<row r="'+i+'" ht="'+ht+'" customHeight="1">'+body+'</row>');
    }
    const cols=widths.map((w,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>').join("");
    const validation=(c,formula,allowOther=false)=>'<dataValidation type="list" allowBlank="1" showErrorMessage="'+(allowOther?0:1)+'" sqref="'+c+'5:'+c+last+'"><formula1>'+formula+'</formula1></dataValidation>';
    return prefix+'<worksheet xmlns="'+main+'" xmlns:r="'+rels+'">'+
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:J'+height+'"/>'+
      '<sheetViews><sheetView workbookViewId="0" showGridLines="0" zoomScale="85"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/></sheetView></sheetViews>'+
      '<sheetFormatPr defaultRowHeight="'+dataRowHeight+'" customHeight="1"/><cols>'+cols+'<col min="9" max="10" hidden="1" width="12" customWidth="1"/></cols>'+
      '<sheetData>'+rows.join("")+'</sheetData>'+
      '<mergeCells count="2"><mergeCell ref="B1:H1"/><mergeCell ref="B2:H2"/></mergeCells>'+
      '<dataValidations count="3">'+validation("B",'"DIURNO,NOTURNO"')+validation("F",'"SIM,NÃO"')+validation("G","$J$1:$J$"+choices.length,true)+'</dataValidations>'+
      '<printOptions horizontalCentered="1"/><pageMargins left="0.32" right="0.32" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>'+
      '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="'+(records.length<=22?1:0)+'"/><drawing r:id="rId1"/></worksheet>';
  }
  function relationship(entries) {
    return prefix+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      entries.map(([type,path],i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+rels+'/'+type+'" Target="'+path+'"/>').join("")+'</Relationships>';
  }
  async function workbook(date,region,records) {
    if(!root.InformesEngine.regions.includes(region) || !/^\d{4}-\d\d-\d\d$/.test(date) ||
       !Number.isFinite(Date.parse(date)) || new Date(date).toISOString().slice(0,10)!==date) throw new Error("Confira a data e a RPA.");
    if(records.some(r=>r.rpa!==region || root.InformesEngine.problems(r).length))
      throw new Error("Revise as pendências da RPA "+region+" antes de exportar.");
    const {logo,...staticParts}=root.InformeModelo;
    const name="RPA "+region, last=Math.max(5,records.length+4);
    const types={
      "xl/workbook.xml":spreadsheet+"sheet.main+xml",
      "xl/worksheets/sheet1.xml":spreadsheet+"worksheet+xml",
      "xl/styles.xml":spreadsheet+"styles+xml",
      "xl/drawings/drawing1.xml":"application/vnd.openxmlformats-officedocument.drawing+xml",
      "xl/theme/theme1.xml":"application/vnd.openxmlformats-officedocument.theme+xml"
    };
    const parts={...staticParts,
      "[Content_Types].xml":prefix+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
        '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'+
        Object.entries(types).map(([part,type])=>'<Override PartName="/'+part+'" ContentType="'+type+'"/>').join("")+'</Types>',
      "_rels/.rels":relationship([["officeDocument","xl/workbook.xml"]]),
      "xl/_rels/workbook.xml.rels":relationship([["worksheet","worksheets/sheet1.xml"],["theme","theme/theme1.xml"],["styles","styles.xml"]]),
      "xl/workbook.xml":prefix+'<workbook xmlns="'+main+'" xmlns:r="'+rels+'"><bookViews><workbookView/></bookViews><sheets>'+
        '<sheet name="'+name+'" sheetId="1" r:id="rId1"/></sheets><definedNames>'+
        '<definedName name="_xlnm.Print_Area" localSheetId="0">\''+name+'\'!$A$1:$H$'+last+'</definedName>'+
        '<definedName name="_xlnm.Print_Titles" localSheetId="0">\''+name+'\'!$1:$4</definedName></definedNames></workbook>',
      "xl/worksheets/sheet1.xml":sheet(date,region,records),
      "xl/media/image1.png":Uint8Array.from(atob(logo),c=>c.charCodeAt(0))
    };
    return root.InformeZip.pack(parts);
  }
  root.InformeExcel={workbook,filename,zipname};
  if(typeof module!=="undefined" && module.exports) module.exports=root.InformeExcel;
})(typeof window!=="undefined"?window:globalThis);
