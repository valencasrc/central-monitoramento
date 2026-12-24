"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { test } = require("node:test");
const engine = require("../shared/data-engine.js");

function load(module) {
  const elements = new Map();
  const element = (id) => {
    if (!elements.has(id)) elements.set(id, {
      value: "", innerHTML: "", textContent: "", style: {}, dataset: {},
      classList: { add() {}, remove() {}, toggle() {} },
      addEventListener() {}, appendChild() {}, querySelectorAll() { return []; },
    });
    return elements.get(id);
  };
  const ctx = vm.createContext({ console, Date, Intl, setTimeout, clearTimeout,
    window: { CMDataEngine: engine, addEventListener() {} },
    document: { getElementById: element, querySelector: element,
      querySelectorAll: () => [], addEventListener() {}, createElement: element },
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, "..", module, "script.js"), "utf8"), ctx);
  return { ctx, element, run: (code) => vm.runInContext(code, ctx) };
}

test("Ocorrências não são itens mesmo com ITEM preenchido; demais status preservados", () => {
  for (const status of ["DESVIO", " apoio ", "PARADA FORA DE ROTA"]) {
    assert.equal(engine.isOSItem({ status, item: "6" }), false);
    assert.equal(engine.isOSItem({ STATUS: status, ITEM: "6" }), false);
  }
  for (const status of ["COLETADO", "NÃO COLETADO JUSTIFICADO", "NÃO COLETADO SEM JUSTIFICATIVA", ""]) {
    assert.equal(engine.isOSItem({ status }), true);
  }
});

for (const module of ["dashboard", "operacao"]) {
  test(`${module}: cinco coletados + desvio + apoio = cinco itens, 100%, completa`, () => {
    const h = load(module);
    h.run(`
      const date = new Date(2026, 7, 1);
      const base = { date, os: '202020', rpa: '2/3', plate: 'AAA', monitor: 'M', fiscal: 'F', justification: '', occurrence: '', fiscalResponse: '' };
      state.filteredPeso = [{ ...base, driver: 'Motorista', weight: 100, plug: 'SIM', route: 'R1' }];
      state.filteredRevisao = [
        ...Array.from({length: 5}, (_, i) => ({ ...base, item: String(i + 1), status: 'COLETADO' })),
        { ...base, item: '6', status: 'DESVIO' },
        { ...base, item: '7', status: 'APOIO' },
        { ...base, status: 'PARADA FORA DE ROTA' },
        { ...base, os: 'SO-APOIO', status: 'APOIO' },
      ];
      state.osMap = buildOSMap(state.filteredPeso, state.filteredRevisao);
      renderOverview(); renderItems(); renderRpa(); renderOccurrences();
    `);
    assert.equal(h.run("state.osMap.length"), 1);
    assert.equal(h.run("state.osMap[0].items"), 5);
    assert.equal(h.run("state.osMap[0].execution"), 100);
    assert.equal(h.run("rpaOsSituation(state.osMap[0])"), "COMPLETA");
    assert.equal(h.run("buildRpaSummary()[0].items"), 5);
    assert.equal(h.run("buildRpaSummary()[0].rpa"), "2/3");
    assert.equal(h.run("buildRpaRouteSummary()[0].execution"), 100);
    assert.equal(h.run("buildEntityRanking('driver')[0].rate"), 100);
    assert.equal(h.run("state.filteredRevisao.length"), 9);
    assert.equal(h.run("state.filteredRevisao.filter(isRouteStop).length"), 1);
    assert.match(h.element("occurrencesTable").innerHTML, /APOIO/);
    assert.match(h.element("occurrencesTable").innerHTML, /DESVIO/);
    assert.equal(h.element("executionRate").textContent, "100,0%");
    // Justificado continua como item próprio não coletado. Não creditamos o apoio à origem.
    h.run(`state.filteredRevisao.push({ ...base, os: 'ORIGEM', item: '1', status: 'NÃO COLETADO JUSTIFICADO' });
      state.osMap = buildOSMap(state.filteredPeso, state.filteredRevisao);`);
    assert.equal(h.run("state.osMap.find(r => r.os === 'ORIGEM').execution"), 0);
    // Filtros continuam operando sobre todos os registros; ocorrências não são apagadas.
    h.element("filterRpa").value = "6";
    h.run("state.peso = state.filteredPeso; state.revisao = state.filteredRevisao; applyFilters();");
    assert.equal(h.run("state.osMap.length"), 0);
    h.element("filterRpa").value = "2/3";
    h.run("applyFilters();");
    assert.equal(h.run("state.filteredRevisao.filter(r => !isOSItem(r)).length"), 4);
  });
}

test("Relatório Diário: previstos corrigidos, desvios/paradas preservados", () => {
  const h = load("relatorio");
  h.run(`
    const rows = [...Array.from({length: 5}, (_, i) => ({ DATA: '01/08/2026', 'Nº O.S.': '202020', ITEM: i+1, STATUS: 'COLETADO' })),
      { DATA: '01/08/2026', 'Nº O.S.': '202020', ITEM: 6, STATUS: 'DESVIO' },
      { DATA: '01/08/2026', 'Nº O.S.': '202020', ITEM: 7, STATUS: 'APOIO' },
      { DATA: '01/08/2026', 'Nº O.S.': '202020', STATUS: 'PARADA FORA DE ROTA' }];
    // Substitui somente a leitura do XLSX: execução real do processamento e dos totais.
    lerAbaInteligente = (_, name) => name === 'REVISÃO_VIAGENS' ? rows : [];
    globalThis.result = processarWorkbook({}, '01/08/2026');
  `);
  assert.equal(h.run("result.itensPrevistos"), 5);
  assert.equal(h.run("result.osStats[0].previstos"), 5);
  assert.equal(h.run("result.desvios.length"), 1);
  assert.equal(h.run("result.paradasForaRota.length"), 1);
  assert.equal(h.run("result.debug.revisaoDia"), 8);
  assert.match(h.run("montarRelatorioTexto(result, '01/08/2026')"), /ITENS PREVISTOS PARA ATENDIMENTO: 5/);
});
