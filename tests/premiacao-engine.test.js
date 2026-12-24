"use strict";

const assert = require("assert");
const engine = require("../premiacao-residuos/premiacao-engine.js");

function near(actual, expected, eps = 1e-9) {
  assert.ok(Math.abs(actual - expected) <= eps, `${actual} != ${expected}`);
}

// Cálculo de execução e registros de uso justificado.
{
  const r = engine.calculateAward({ total: 50, plugYes: 26, justifiedNo: 2, faults: 0 });
  assert.strictEqual(r.considered, 40);
  assert.strictEqual(r.excess, 10);
  assert.strictEqual(r.fidelized, 28);
  near(r.plugRate, 0.56);
  near(r.executionValue, 86.5);
  near(r.plugValue, 33.6);
  near(r.attendanceValue, 10);
  near(r.amountToReceive, 130.1);
}

// Teto de execução e fórmula do PLUG.
{
  const r = engine.calculateAward({ total: 55, plugYes: 49, justifiedNo: 5, faults: 0 });
  assert.strictEqual(r.considered, 40);
  assert.strictEqual(r.fidelized, 54);
  near(r.plugRate, 54 / 55);
  near(r.executionValue, 90);
  near(r.plugValue, 200 * 0.30 * (54 / 55));
  near(r.amountToReceive, 158.9090909090909);
}

// Menos de 40 O.S. não recebe os pilares operacionais.
{
  const r = engine.calculateAward({ total: 39, plugYes: 39, justifiedNo: 0, faults: 0 });
  assert.strictEqual(r.executionValue, 0);
  assert.strictEqual(r.plugValue, 0);
  assert.strictEqual(r.attendanceValue, 0);
  assert.strictEqual(r.amountToReceive, 0);
}

// Qualquer falta zera o valor final.
{
  const r = engine.calculateAward({ total: 50, plugYes: 50, justifiedNo: 0, faults: 1 });
  assert.strictEqual(r.amountToReceive, 0);
  assert.strictEqual(r.status, "ZERADO - FALTA");
}

// Coletores múltiplos em uma célula devem ser reconhecidos.
{
  const known = [{ name: "COLETOR AZUL" }, { name: "COLETOR VERDE" }];
  assert.deepStrictEqual(engine.extractCollectorNames("Coletor Azul / Coletor Verde", known), ["COLETOR AZUL", "COLETOR VERDE"]);
}

// Fórmulas do ExcelJS devem ser gravadas SEM '=' inicial para não virar '=='.
{
  assert.strictEqual(engine.excelFormula("=SUM(A1:A2)"), "SUM(A1:A2)");
  assert.strictEqual(engine.excelFormula("==MIN(D2,40)"), "MIN(D2,40)");
}

// Reconciliação de abreviações, grafia, acentos e partículas.
{
  const roster = [
    { name: "PILOTO SAFIRA NORTE" }, { name: "COLETOR ACAI DO OESTE" },
    { name: "AUXILIAR TURQUESA" }, { name: "LIDER PILOTO SAFIRA" },
  ];
  for (const [raw, idx] of [
    ["Piloto Safira", 0], ["Coletor Açaí Oeste", 1], ["Auxiliar Turquesa", 2],
    ["Piloto Safira Nore", 0], ["Lider piloto safira", 3],
  ]) {
    assert.strictEqual(engine.resolveRosterEntry(raw, roster)?.entry, roster[idx], raw);
  }
  const ambiguous = [{ name: "GRUPO AZUL NORTE" }, { name: "GRUPO AZUL SUL" }];
  assert.strictEqual(engine.resolveRosterEntry("GRUPO AZUL", ambiguous), null);
  assert.strictEqual(engine.resolveRosterEntry("RUBI OESTE ACAI", roster), null);
}

// Um nome abreviado deve acumular as duas viagens sem criar pessoa duplicada.
{
  const roster = [
    { matricula: 101, name: "PILOTO SAFIRA NORTE", function: "MOTORISTA", faults: 0 },
    { matricula: 201, name: "COLETOR ACAI DO OESTE", function: "COLETOR NOITE", faults: 0 },
  ];
  const rows = [1, 2].map(n => ({
    sourceRow: n + 1, os: String(n), driver: "PILOTO SAFIRA", collector: "COLETOR AÇAÍ OESTE",
    plug: "SIM", error: "", shift: "NOITE",
  }));
  const dataEngine = { pesoTripKey: row => "TRIP|" + row.os };
  const people = engine.buildEmployees(rows, roster, dataEngine, { useTemplateFaults: false });
  assert.strictEqual(people.length, 2);
  for (const person of people) {
    assert.strictEqual(person.total, 2);
    assert.strictEqual(person.faults, 0);
    assert.ok(person.aliasMatches.size);
  }
}
