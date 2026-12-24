"use strict";

const assert = require("assert");
const engine = require("../shared/data-engine.js");

const d = (day) => new Date(2026, 7, day);

function run() {
  // 1) Um único XLSX deve ser preservado exatamente, sem deduplicação interna.
  const single = {
    peso: [
      { date: d(1), ticket: "100", os: "1", plate: "AAA", unloadTime: "10:00" },
      { date: d(1), ticket: "100", os: "1", plate: "AAA", unloadTime: "10:00" },
    ],
    revisao: [
      { date: d(1), os: "1", plate: "AAA", item: "A" },
      { date: d(1), os: "1", plate: "AAA", item: "A" },
    ],
  };
  const singleMerged = engine.mergeWorkbookDatasets([single]);
  assert.strictEqual(singleMerged.dataset.peso.length, 2);
  assert.strictEqual(singleMerged.dataset.revisao.length, 2);
  assert.strictEqual(singleMerged.pesoRemoved, 0);
  assert.strictEqual(singleMerged.revisaoRemoved, 0);

  // 2) PESO_DIARIO: DATA + TICKET; arquivo mais recente prevalece.
  const pesoOlder = {
    peso: [{ date: d(2), ticket: "200", os: "10", plate: "AAA", unloadTime: "11:00", driver: "ANTIGO" }],
    revisao: [],
  };
  const pesoNewer = {
    peso: [{ date: d(2), ticket: "200", os: "10", plate: "AAA", unloadTime: "11:00", driver: "NOVO" }],
    revisao: [],
  };
  const pesoMerged = engine.mergeWorkbookDatasets([pesoOlder, pesoNewer]);
  assert.strictEqual(pesoMerged.dataset.peso.length, 1);
  assert.strictEqual(pesoMerged.dataset.peso[0].driver, "NOVO");
  assert.strictEqual(pesoMerged.pesoRemoved, 1);

  // 3) PESO_DIARIO fallback: DATA + O.S. + PLACA + HORÁRIO.
  const fallbackOlder = {
    peso: [{ date: d(3), ticket: "-", os: "20", plate: "BBB", unloadTime: "12:30", driver: "ANTIGO" }],
    revisao: [],
  };
  const fallbackNewer = {
    peso: [{ date: d(3), ticket: "", os: "20", plate: "BBB", unloadTime: "12:30", driver: "NOVO" }],
    revisao: [],
  };
  const fallbackMerged = engine.mergeWorkbookDatasets([fallbackOlder, fallbackNewer]);
  assert.strictEqual(fallbackMerged.dataset.peso.length, 1);
  assert.strictEqual(fallbackMerged.dataset.peso[0].driver, "NOVO");

  // 4) REVISÃO_VIAGENS: grupo DATA + O.S. + PLACA inteiro vem do arquivo mais recente.
  const revOlder = {
    peso: [],
    revisao: [
      { date: d(4), os: "30", plate: "CCC", item: "A", address: "RUA A" },
      { date: d(4), os: "30", plate: "CCC", item: "B", address: "RUA B" },
    ],
  };
  const revNewer = {
    peso: [],
    revisao: [
      { date: d(4), os: "30", plate: "CCC", item: "A", address: "RUA A NOVA" },
      { date: d(4), os: "30", plate: "CCC", item: "B", address: "RUA B NOVA" },
      { date: d(4), os: "30", plate: "CCC", item: "C", address: "RUA C" },
    ],
  };
  const revMerged = engine.mergeWorkbookDatasets([revOlder, revNewer]);
  assert.strictEqual(revMerged.dataset.revisao.length, 3);
  assert.deepStrictEqual(revMerged.dataset.revisao.map((r) => r.item), ["A", "B", "C"]);
  assert.strictEqual(revMerged.revisaoRemoved, 2);

  // 5) Mesma DATA + O.S., mas PLACAS diferentes, são viagens distintas.
  const plateGroups = engine.mergeWorkbookDatasets([
    { peso: [], revisao: [{ date: d(5), os: "40", plate: "DDD", item: "A" }] },
    { peso: [], revisao: [{ date: d(5), os: "40", plate: "EEE", item: "B" }] },
  ]);
  assert.strictEqual(plateGroups.dataset.revisao.length, 2);

  // 6) Sem placa, fallback exato substitui apenas a linha realmente igual.
  const noPlateOlder = {
    peso: [],
    revisao: [
      { date: d(6), os: "50", plate: "", item: "A", address: "RUA A", status: "COLETADO" },
      { date: d(6), os: "50", plate: "", item: "B", address: "RUA B", status: "COLETADO" },
    ],
  };
  const noPlateNewer = {
    peso: [],
    revisao: [
      { date: d(6), os: "50", plate: "", item: "A", address: "RUA A", status: "COLETADO" },
    ],
  };
  const noPlateMerged = engine.mergeWorkbookDatasets([noPlateOlder, noPlateNewer]);
  assert.strictEqual(noPlateMerged.dataset.revisao.length, 2);
  assert.deepStrictEqual(noPlateMerged.dataset.revisao.map((r) => r.item), ["B", "A"]);
  assert.strictEqual(noPlateMerged.revisaoRemoved, 1);

  console.log("OK - testes do motor compartilhado passaram.");
}

run();
