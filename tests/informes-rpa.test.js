"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const engine = require("../informes-rpa/engine.js");
const zip = require("../informes-rpa/zip.js");
require("../informes-rpa/modelo.js");
const excel = require("../informes-rpa/excel.js");
const day = "2026-12-04";
const r = (item, more={}) => ({
  sourceRow:Number(item)+1,date:day,rpa:"4",plate:"AAA 0A00",shift:"DIURNO",
  os:"123",item:String(item),status:"NÃO COLETADO JUSTIFICADO",emlurbFiscal:"FISCAL",
  occurrence:"Acima do Informado",justification:"Como a caçamba encheu no item anterior (2), não foi possível a coleta destes itens.",
  ...more
});
const ok=(n,more)=>r(n,{occurrence:"",status:"COLETADO",justification:"",...more});
const build=rows=>engine.build(rows,day);

test("O filtro depende de OCORRÊNCIA e data, inclusive para COLETADO",()=>{
  const result=build([r(1,{date:"2026-12-01"}),ok(2),ok(3,{status:"NÃO COLETADO SEM JUSTIFICATIVA"}),
    ok(4,{occurrence:"Coleta Realizada"}), ok(5,{occurrence:"Sem Material no local"})]);
  assert.deepEqual(result.map(x=>[x.items,x.exec]),[["4","SIM"],["5","NÃO"]]);
});
test("Padrões conhecidos, acentos, códigos e casos sem padrão",()=>{
  for(const x of ["06 Coleta Realizada","13 Roteiro desviado pela fiscalização","Apoio a item de outra cacamba"])
    assert.equal(engine.classify(x).exec,"SIM");
  for(const x of ["07 Acima do informado","Sem material no local","Material diferente da O.S.","Material de uso do proprietário","Veículo estacionado, material acima de 1 m³ (AAA-0000)"])
    assert.equal(engine.classify(x).exec,"NÃO");
  assert.equal(engine.classify("Rua não localizada").exec,"");
  assert.ok(engine.problems(build([r(1,{occurrence:"Área de risco"})])[0]).length);
});
test("Ordens em uma viagem são separadas antes de filtrar e a referência pode vir de qualquer lado",()=>{
  const rows=[r(1),ok(2),r(3),r(1),r(2),r(3)].map(x=>({...x,os:"123 / 456"}));
  const [a,b]=build(rows);
  assert.deepEqual([a.os,a.items,b.os,b.items],["123","1 e 3","456","1 ao 3"]);
  assert.match(b.obs,/\(2 O.S 123\)/);
  assert.doesNotMatch(a.obs,/O\.S/);
  const [c,d]=build([...rows.slice(3),...rows.slice(0,3)]);
  assert.match(c.obs,/\(2 O.S 456\)/);
  assert.equal(d.os,"456");
  const hiddenFirst=[ok(1),r(2),ok(1),r(2)].map(x=>({...x,os:"123/456",rpa:"3/4"}));
  assert.deepEqual(build(hiddenFirst).map(x=>[x.os,x.rpa]),[["123","3"],["456","4"]]);
});
test("O.S. e RPA ambíguas devem aparecer para conferência",()=>{
  const [x]=build([r(1,{os:"12/34",rpa:"1/2"})]);
  assert.ok(x.pendingOS);assert.equal(x.rpa,"");
  assert.ok(engine.problems(x).length>=2);
  assert.equal(engine.resolveRegion("RPA 06",0,1),"6");
  assert.equal(engine.resolveRegion("2/3",0,1),"");
});
test("Números, intervalos, resumo operacional e lacunas de outra ocorrência",()=>{
  assert.equal(engine.formatItems([3,2,6]),"2, 3 e 6");
  assert.equal(engine.formatItems([1,2,3,5,6,7,10]),"1 ao 3, 5 ao 7 e 10");
  const data=[r(1),ok(2),r(3),r(4),r(5),r(6)];
  const [a]=build(data);
  assert.equal(a.items,"1 ao 6");assert.equal(a.exact,"1, 3 ao 6");
  assert.equal(a.source.length,5);
  data[1].occurrence="Coleta Realizada";
  assert.equal(build(data)[0].items,"1, 3 ao 6");
});
test("Mesmo veículo, fiscal ou região não devem misturar ordens e turnos",()=>{
  const data=[r(1),r(2,{shift:"NOTURNO"}),r(3,{rpa:"2"}),r(4,{plate:"OUTRA"}),r(5,{emlurbFiscal:"OUTRO"}),r(6,{justification:"Outro motivo"})];
  assert.equal(build(data).length,6);
});
test("Apoio por ordem de destino e itens fora de ordem",()=>{
  const result=build([3,2,1,4,5,7].map(n=>r("-",{status:"APOIO",occurrence:"Apoio a item de outra caçamba",
    justification:"Apoio ao item ("+n+") da O.S ("+(n===7?222:111)+")."})));
  assert.equal(result.length,2);
  assert.equal(result[0].obs,"Apoio ao item (1 ao 5) da O.S (111).");
  assert.equal(result[0].exec,"SIM");
  assert.equal(result[0].items,"");
});
test("Desvios não misturam solicitantes e mantêm destinos repetidos",()=>{
  const desvio=(s,d)=>r("-",{status:"DESVIO",occurrence:"Roteiro desviado pela fiscalização",justification:"Solicitante: "+s+" - Destino: "+d});
  const result=build([desvio("A","Rua 1"),desvio("B","Rua 2"),desvio("A","Rua 1"),desvio("A","Rua 3")]);
  assert.equal(result.length,2);
  assert.equal(result[0].obs,"Solicitante: A - Destino: Rua 1 (2 vezes) e Rua 3");
});
test("XLSX mantém logo, data, texto literal, caracteres acentuados e linhas editadas",async()=>{
  const [x]=build([r(1)]);
  x.obs='=1+1 & <item>';x.os="00100";
  const file=await excel.workbook(day,"4",[x]);
  const book=zip.open(file.buffer);
  assert.ok(book.has("xl/media/image1.png"));
  const sheet=await book.text("xl/worksheets/sheet1.xml");
  assert.match(sheet,/r="C3" s="7"><v>46360<\/v>/);
  assert.match(sheet,/=1\+1 &amp; &lt;item&gt;/);
  assert.match(sheet,/>00100</);
  assert.doesNotMatch(sheet,/<f[ >]/);
  assert.match(await book.text("xl/workbook.xml"),/name="RPA 4"/);
  await assert.rejects(excel.workbook(day,"4",[{...x,exec:""}]));
  await assert.rejects(excel.workbook(day,"1",[x]));
});
async function checkRowHeights(bytes) {
  const sheet=await zip.open(bytes.slice().buffer).text("xl/worksheets/sheet1.xml");
  assert.match(sheet,/<sheetFormatPr defaultRowHeight="32\.25" customHeight="1"/);
  const rows=[...sheet.matchAll(/<row r="(\d+)"([^>]*)>/g)];
  assert.ok(rows.length>=5);
  for (const [,index,attrs] of rows) {
    const expected=[21,18.75,20,30][Number(index)-1]??32.25;
    assert.equal(Number(attrs.match(/ ht="([\d.]+)"/)?.[1]),expected,"linha "+index);
    assert.match(attrs,/ customHeight="1"/);
  }
  return sheet;
}
test("O informe mantém 32,25 pontos mesmo com observações extensas ou com quebras de linha",async()=>{
  const [row]=build([r(1)]);
  const longText="Texto para conferência. ".repeat(12)+"\nSegunda linha\nTerceira linha";
  const items=Array.from({length:35},(_,i)=>({...row,obs:i%2?"Curta":longText}));
  const sheet=await checkRowHeights(await excel.workbook(day,"4",items));
  assert.ok(sheet.includes(longText));
  assert.match(sheet,/<row r="39" ht="32\.25" customHeight="1">/);
});
test("O lote contém um arquivo íntegro por RPA, inclusive sem ocorrência",async()=>{
  const files={};
  for(const n of engine.regions)files[excel.filename(day,n)]=await excel.workbook(day,n,[]);
  const lot=zip.open((await zip.pack(files,false)).buffer);
  for(const [name,b] of Object.entries(files)){
    assert.match(name,/NÃO EXECUTADO - 04\.12\.2026 - RPA [1-6]\.xlsx$/);
    const bytes=await lot.read(name);
    assert.deepEqual(bytes,b);
    await checkRowHeights(bytes);
  }
  assert.throws(()=>zip.open(new ArrayBuffer(8)));
});
