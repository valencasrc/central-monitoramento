"use strict";

// Configuração específica do Mapa Operacional.
// As fontes do servidor de exemplo ficam centralizadas em ../shared/drive-config.js.
window.TERRITORIAL_MAP_CONFIG = Object.freeze({
  center: Object.freeze([-8.0476, -34.8770]),
  zoom: 12,
  cityQuery: "Recife, Pernambuco, Brasil",
  geocodeDelayMs: 1050,
  maxGeocodesPerRun: 160,
});
