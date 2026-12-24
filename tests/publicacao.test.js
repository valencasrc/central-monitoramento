"use strict";
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { open } = require("../informes-rpa/zip.js");
const base = "https://valencasrc.github.io/central-monitoramento/";
const root = path.resolve(__dirname, "..");
const read = file => fs.readFileSync(path.join(root, file), "utf8");
const modules = ["operacao", "dashboard", "mapa-operacional", "relatorio",
  "informes-rpa", "premiacao-residuos", "ranking-monitores"];

test("Todos os módulos e recursos locais respeitam o subdiretório do GitHub Pages", () => {
  const home = read("index.html");
  for (const name of modules) assert.ok(home.includes('href="' + name + '/index.html"'), name);
  for (const page of ["index.html", ...modules.map(name => name + "/index.html")]) {
    const html = read(page);
    assert.doesNotMatch(html, /<input[^>]*type="password"/i);
    for (const [, link] of html.matchAll(/(?:href|src)="([^"]+)"/g)) {
      const url = new URL(link, base + page);
      if (url.origin !== new URL(base).origin) continue;
      assert.ok(url.href.startsWith(base), link);
      const local = url.pathname.slice(new URL(base).pathname.length);
      assert.ok(fs.statSync(path.join(root, local, local.endsWith("/") ? "index.html" : "")).isFile(), local);
    }
  }
});

test("Fontes da demonstração apontam para a mesma planilha do site", () => {
  for (const config of ["shared/drive-config.js", "ranking-monitores/config.js"]) {
    const window = {};
    vm.runInNewContext(read(config), { URL, document: { baseURI: base + "operacao/" }, window });
    const sources = window.DATA_SOURCE ? Object.values(window.DATA_SOURCE.periods) : [window.RANKING_DATA_SOURCE];
    assert.ok(sources.length);
    for (const source of sources) {
      assert.equal(source.driveUrl, base + "exemplos/planilha-geral.xlsx");
      assert.ok(!source.shareUrl);
    }
  }
});

test("Amostra sintética íntegra com as quatro abas e o volume anunciado", async () => {
  const data = fs.readFileSync(path.join(root, "exemplos", "planilha-geral.xlsx"));
  const archive = open(data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength));
  const workbook = await archive.text("xl/workbook.xml");
  for (const name of ["PESO_DIARIO", "REVISÃO_VIAGENS", "PARA_DESVIO", "Dezembro"]) {
    assert.ok(workbook.includes('name="' + name + '"'), name);
  }
  const expected = [126 + 1, 546 + 1, 42 + 1, 63 + 2];
  for (const [i, rows] of expected.entries()) {
    const xml = await archive.text("xl/worksheets/sheet" + (i + 1) + ".xml");
    assert.equal([...xml.matchAll(/<(?:\w+:)?row\b/g)].length, rows);
  }
});
