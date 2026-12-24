"use strict";

// A amostra é montada em memória. Não há cadastro de pessoas no site.
function criarModeloPremiacao() {
  const wb = new ExcelJS.Workbook();
  function folha(title, widths, titles) {
    const sheet = wb.addWorksheet(title, { views: [{ state: "frozen", ySplit: 1 }] });
    sheet.columns = widths.map(width => ({ width }));
    const header = sheet.addRow(titles);
    header.height = 38;
    header.eachCell(cell => {
      cell.font = { name: "Calibri", bold: true, color: { argb: "FFFFFFFF" } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF123A58" } };
      cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
    });
    return sheet;
  }
  const base = folha("Apuracao",
    [14,26,22,12,15,14,16,12,16,14,12,16,18,17,15,18,18,18,20,31,64,26],
    ["Matrícula","Equipe","Função","Viagens","Até a meta","Excedente","Fidelizadas",
     "PLUG sim","Justificadas","Adesão","Faltas","Checklist","Situação","Execução (R$)",
     "PLUG (R$)","Assiduidade (R$)","Checklist (R$)","Calculado (R$)","A receber (R$)",
     "Status","Memória de cálculo","Fonte"]);
  for (const [i, color] of ["Azul", "Verde", "Rubi"].entries()) {
    for (const [j, role] of ["Motorista", "Coletor"].entries()) {
      const row = base.addRow([100 + i + j * 100, role + " " + color, role.toUpperCase()]);
      row.getCell(11).value = 0;
      row.height = 30;
      row.getCell(21).alignment = { wrapText: true };
    }
  }
  base.addRow([900, "Supervisão Demo", "SUPERVISOR"]).getCell(19).value = 400;

  const summary = folha("Resumo_Diretoria", [37,21,21,26,20], ["Premiação"]);
  summary.mergeCells("A1:E1");
  ["Pessoas na operação", "Teto individual (R$)", "Teto da operação (R$)",
   "Valor calculado (R$)", "A receber (R$)", "Checklist", "Zerados por falta", "Ajustes"]
    .forEach((value, i) => { summary.getCell(i + 4, 1).value = value; });
  for (const number of [16, 18]) summary.mergeCells("A" + number + ":E" + number);
  const row = summary.getRow(22);
  row.values = ["Equipe", "Pessoas", "Calculado (R$)", "A receber (R$)"];
  row.font = { bold: true };
  ["Motoristas", "Coletores", "Supervisão", "Total"].forEach((label, i) => {
    summary.getCell(i + 23, 1).value = label;
    for (const col of [3,4]) summary.getCell(i + 23, col).numFmt = '"R$" #,##0.00';
  });
  for (const i of [5,6,7,8]) summary.getCell(i,2).numFmt = '"R$" #,##0.00';

  const criteria = folha("Criterios", [28,16,48,84], ["Parâmetros"]);
  criteria.mergeCells("A1:D1");
  [["Teto (R$)",200], ["Viagens mínimas",40], ["Valor por viagem (R$)",1.73],
   ["Peso do PLUG",0.30], ["Peso da assiduidade",0.05], ["Checklist",0]].forEach((values,i) => {
    criteria.getRow(i + 4).values = values;
  });
  for (const key of ["B7", "B8", "B9"]) criteria.getCell(key).numFmt = "0%";
  folha("Fontes", [49,80,31,64], ["Origem", "Descrição", "Referência", "Detalhe"]);
  return wb;
}
