"use strict";

// O modelo usa apenas rótulos fixos. A função setCellText insere os valores
// importados em nós de texto após abrir o XML com DOMParser.
function criarModeloWord() {
  const zip = new JSZip();
  const prefix = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const ns = "http://schemas.openxmlformats.org";
  const media = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
  zip.file("[Content_Types].xml", prefix +
    '<Types xmlns="' + ns + '/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="' + media + '"/></Types>');
  zip.file("_rels/.rels", prefix +
    '<Relationships xmlns="' + ns + '/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + ns + '/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');

  const width = 10000;
  function text(label, heading = false, size = 20) {
    return '<w:p><w:pPr><w:spacing w:before="42" w:after="42"/><w:jc w:val="center"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>' +
      (heading ? '<w:b/><w:color w:val="FFFFFF"/>' : '<w:color w:val="122D44"/>') +
      '<w:sz w:val="' + size + '"/></w:rPr><w:t>' + label + '</w:t></w:r></w:p>';
  }
  function table(widths, rows, headingRows = 1, minHeight = 320) {
    const borders = ['top', 'bottom', 'left', 'right', 'insideH', 'insideV']
      .map(edge => '<w:' + edge + ' w:val="single" w:sz="4" w:color="BBCFD9"/>').join('');
    const grid = widths.map(w => '<w:gridCol w:w="' + w + '"/>').join('');
    const body = rows.map((row, i) => {
      const heading = i < headingRows;
      const cells = row.map((label, j) => {
        const full = row.length === 1 && widths.length > 1;
        const fill = heading ? (i === 0 ? "103853" : "146A76") : (j === 0 ? "EDF4F7" : "FFFFFF");
        return '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="' + (full ? width : widths[j]) + '"/>' +
          (full ? '<w:gridSpan w:val="' + widths.length + '"/>' : '') +
          '<w:shd w:val="clear" w:fill="' + fill + '"/><w:vAlign w:val="center"/></w:tcPr>' +
          text(label, heading) + '</w:tc>';
      }).join('');
      return '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="' + (heading ? 365 : minHeight) + '"/>' +
        (heading ? '<w:tblHeader/>' : '') + '</w:trPr>' + cells + '</w:tr>';
    }).join('');
    return '<w:tbl><w:tblPr><w:tblW w:w="10000" w:type="dxa"/><w:jc w:val="center"/>' +
      '<w:tblBorders>' + borders + '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid>' + grid + '</w:tblGrid>' + body + '</w:tbl><w:p><w:pPr><w:spacing w:line="90" w:lineRule="exact"/></w:pPr></w:p>';
  }

  const summary = ["Veículos monitorados", "O.S. distribuídas", "O.S. não distribuídas",
    "Paradas fora de rota", "O.S. sem foto", "Itens previstos", "Não coletados sem justificativa",
    "O.S. sem uso do PLUG", "Observações"];
  const body = [
    text("RELATÓRIO DIÁRIO DE MONITORAMENTO", false, 30),
    table([2000, 3700, 1650, 2650], [
      ["Contrato", "", "Data", ""], ["Gerente", "", "Relatório nº", ""],
      ["Fiscal", "", "", ""], ["Monitor", "", "", ""],
    ], 0),
    table([6900, 3100], [["Indicador", "Total"], ...summary.map(s => [s, ""])]),
    table([800, 4200, 800, 4200], [["Nº", "O.S. distribuídas", "Nº", "O.S. não distribuídas"], ["", "", "", ""]]),
    ...["Sem uso do PLUG", "Uso parcial do PLUG", "Sem foto da caçamba"].map(title =>
      table([850, 2400, 6750], [[title], ["Nº", "O.S.", "Motorista"], ["", "", ""]], 2)),
    table([850, 2400, 2850, 3900], [["Atendimento por ordem de serviço"],
      ["Nº", "O.S.", "Previstos", "Não realizados"], ["", "", "", ""]], 2),
    ...["Outras ocorrências", "Paradas fora de rota", "Fotos irregulares"].map(title =>
      table([width], [[title], [""]], 1, 1400)),
  ].join("");
  const page = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="800" w:right="920" w:bottom="800" w:left="920" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>';
  zip.file("word/document.xml", prefix + '<w:document xmlns:w="' + ns +
    '/wordprocessingml/2006/main"><w:body>' + body + page + '</w:body></w:document>');
  return zip;
}
