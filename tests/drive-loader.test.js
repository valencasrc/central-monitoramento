"use strict";

const assert = require("assert");

global.DATA_SOURCE = {
  periods: {
    "08": {
      label: "Agosto",
      shareUrl: "https://docs.google.com/spreadsheets/d/TESTE123/edit?usp=sharing",
      driveUrl: "",
    },
  },
};

const loader = require("../shared/drive-loader.js");

async function run() {
  assert.strictEqual(
    loader.resolveDownloadUrl(global.DATA_SOURCE.periods["08"]),
    "https://docs.google.com/spreadsheets/d/TESTE123/export?format=xlsx",
  );

  let captured = null;
  global.fetch = async (url, options) => {
    captured = { url, options };
    return {
      ok: true,
      status: 200,
      headers: { get: () => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
      arrayBuffer: async () => Uint8Array.from([0x50, 0x4b, 0x03, 0x04]).buffer,
    };
  };

  const data = await loader.fetchPeriodBuffer("08");
  assert.strictEqual(data.byteLength, 4);
  assert.ok(captured.url.includes("export?format=xlsx"));
  assert.ok(captured.url.includes("_cb="));
  assert.deepStrictEqual(captured.options, {
    method: "GET",
    mode: "cors",
    cache: "no-store",
    credentials: "omit",
  });


  captured = null;
  const genericData = await loader.fetchDriveBuffer({
    label: "Ranking dos Monitores",
    shareUrl: "https://docs.google.com/spreadsheets/d/RANKING123/edit?usp=sharing",
  });
  assert.strictEqual(genericData.byteLength, 4);
  assert.ok(captured.url.includes("/RANKING123/export?format=xlsx"));

  global.fetch = async () => ({
    ok: true,
    status: 200,
    headers: { get: () => "text/html" },
    arrayBuffer: async () => Uint8Array.from([0x3c, 0x68, 0x74, 0x6d]).buffer,
  });

  await assert.rejects(
    () => loader.fetchPeriodBuffer("08"),
    /página HTML em vez do arquivo XLSX/,
  );

  console.log("OK - testes do carregador compartilhado passaram.");
}

run().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
