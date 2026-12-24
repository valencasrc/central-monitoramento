"use strict";

(function (root) {
  function periods() {
    return root.DATA_SOURCE?.periods || {};
  }

  function periodConfig(periodKey) {
    return periods()[periodKey] || null;
  }

  function resolveDownloadUrl(config) {
    if (config?.driveUrl) return config.driveUrl;
    const shareUrl = config?.shareUrl || "";
    const match = shareUrl.match(/\/spreadsheets\/d\/([^/]+)/i);
    return match
      ? `https://docs.google.com/spreadsheets/d/${match[1]}/export?format=xlsx`
      : "";
  }

  function hasPeriodUrl(config) {
    return Boolean(resolveDownloadUrl(config));
  }

  function sortPeriodKeys(keys) {
    const order = Object.keys(periods());
    return [...new Set(keys)].sort((a, b) => {
      const ia = order.indexOf(a);
      const ib = order.indexOf(b);
      if (ia === -1 && ib === -1) return a.localeCompare(b);
      if (ia === -1) return 1;
      if (ib === -1) return -1;
      return ia - ib;
    });
  }

  async function fetchConfiguredBuffer(config, label) {
    const driveUrl = resolveDownloadUrl(config);
    const url = new URL(driveUrl);
    url.searchParams.set("_cb", Date.now().toString());
    const response = await fetch(url.toString(), {
      method: "GET",
      mode: "cors",
      cache: "no-store",
      credentials: "omit",
    });

    if (!response.ok) {
      throw new Error(
        `${label}: Google Drive respondeu HTTP ${response.status}.`,
      );
    }

    const contentType = (response.headers.get("content-type") || "").toLowerCase();
    const data = await response.arrayBuffer();
    if (!data.byteLength) {
      throw new Error(`${label}: o Google Drive respondeu sem conteúdo.`);
    }

    const firstBytes = new Uint8Array(data, 0, Math.min(data.byteLength, 8));
    const looksLikeHtml =
      contentType.includes("text/html") || firstBytes[0] === 0x3c;
    if (looksLikeHtml) {
      throw new Error(
        `${label}: o Google Drive devolveu uma página HTML em vez do arquivo XLSX.`,
      );
    }

    return data;
  }

  async function fetchDriveBuffer(config, fallbackLabel = "Arquivo") {
    const driveUrl = resolveDownloadUrl(config);
    const label = config?.label || fallbackLabel;
    if (!config || !driveUrl) {
      throw new Error(`${label}: link do Google Drive não configurado.`);
    }
    return fetchConfiguredBuffer(config, label);
  }

  async function fetchPeriodBuffer(periodKey) {
    const config = periodConfig(periodKey);
    const driveUrl = resolveDownloadUrl(config);
    if (!config || !driveUrl) {
      throw new Error(
        `${config?.label || `O mês ${periodKey}`} ainda não possui link do Google Drive configurado.`,
      );
    }
    return fetchConfiguredBuffer(config, config.label || periodKey);
  }

  const api = Object.freeze({
    periods,
    periodConfig,
    resolveDownloadUrl,
    hasPeriodUrl,
    sortPeriodKeys,
    fetchDriveBuffer,
    fetchPeriodBuffer,
  });

  root.CMDriveLoader = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
