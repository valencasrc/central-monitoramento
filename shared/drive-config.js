"use strict";

// A demonstração usa apenas a amostra do próprio site. O mês é escolhido na tela.
window.DATA_SOURCE = Object.freeze({
  enabled: true,
  year: 2026,
  periods: Object.freeze({
    "12": Object.freeze({
      label: "Dezembro",
      sourceName: "Dezembro • dados fictícios",
      driveUrl: new URL("../exemplos/planilha-geral.xlsx", document.baseURI).href,
    }),
  }),
});
