"use strict";

const state = {
  fileName: "",
  peso: [],
  revisao: [],
  filteredPeso: [],
  filteredRevisao: [],
  osMap: new Map(),
  exports: {},
  charts: {},
  activeEntityRanking: "driver",
};
let selectedDrivePeriodKeys = new Set();
let lastRequestedDrivePeriodKeys = [];
let loadedDrivePeriodKeys = [];
let drivePeriodLoading = false;

const $ = (id) => document.getElementById(id);
const norm = (value) =>
  String(value ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();
const text = (value) => String(value ?? "").trim();
const osKey = (value) => norm(value).replace(/\.0$/, "");
const fmtInt = (n) =>
  new Intl.NumberFormat("pt-BR", { maximumFractionDigits: 0 }).format(n || 0);
const fmtKg = (n) =>
  new Intl.NumberFormat("pt-BR", { maximumFractionDigits: 0 }).format(n || 0) +
  " kg";
const fmtPct = (n) =>
  (Number.isFinite(n) ? n : 0).toLocaleString("pt-BR", {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  }) + "%";
const escapeHtml = (s) =>
  String(s ?? "").replace(
    /[&<>"']/g,
    (c) =>
      ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#039;",
      })[c],
  );

function isoDate(d) {
  return d && !isNaN(d)
    ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`
    : "";
}
function displayDate(d) {
  return d && !isNaN(d) ? d.toLocaleDateString("pt-BR") : "-";
}
function displayTime(value) {
  if (typeof value === "number" && value >= 0 && value < 1) {
    const mins = Math.round(value * 1440);
    return `${String(Math.floor(mins / 60) % 24).padStart(2, "0")}:${String(mins % 60).padStart(2, "0")}`;
  }
  return text(value) || "-";
}
function classifyPlugError(value) {
  const n = norm(value);
  const app = n.includes("APLICATIVO") || /(^|\W)APP($|\W)/.test(n);
  const user = n.includes("USUARIO");
  if (app && user) return "APLICATIVO + USUÁRIO";
  if (app) return "ERRO DE APLICATIVO";
  if (user) return "ERRO DE USUÁRIO";
  return n ? "OUTRO / NÃO CLASSIFICADO" : "MOTIVO NÃO INFORMADO";
}
function isDeclaredPlugYes(value) {
  return norm(value) === "SIM";
}
function isDeclaredPlugNo(value) {
  const n = norm(value);
  return n === "NAO" || n.startsWith("NAO/");
}
function isOSItem(r) {
  return window.CMDataEngine.isOSItem(r);
}
function isNotDone(r) {
  return norm(r.status) === "NAO COLETADO SEM JUSTIFICATIVA";
}
function isCollected(r) {
  return norm(r.status) === "COLETADO";
}
function isCollectedWithJustification(r) {
  return isCollected(r) && Boolean(text(r.justification));
}
function hasLostData(r) {
  const n = norm(`${r.justification} ${r.occurrence} ${r.fiscalResponse}`);
  return (
    isCollected(r) &&
    ((n.includes("DADOS PERDIDOS") && n.includes("SINCRON")) ||
      n.includes("PERDIDOS APOS SINCRONIZACAO"))
  );
}
function isNormalCollected(r) {
  return isCollected(r) && !hasLostData(r);
}
function classifyPlug(group) {
  const normal = group.filter(isNormalCollected).length,
    lost = group.filter(hasLostData).length,
    notDone = group.filter(isNotDone).length;
  if (lost > 0 && notDone > 0 && normal === 0) return "NÃO USARAM PLUG";
  if (lost > 0 && notDone > 0 && normal > 0) return "PARCIALMENTE NO PLUG";
  if (lost > 0) return "DADOS PERDIDOS / SINCRONIZAÇÃO";
  if (notDone > 0) return "O.S. SEM FOTO DE CAÇAMBA CHEIA";
  if (normal > 0) return "EXECUÇÃO NORMAL";
  return "SEM CLASSIFICAÇÃO";
}
function buildOSMap(peso, revisao) {
  const map = new Map();
  revisao.forEach((r) => {
    // Desvios, apoios e paradas continuam na revisão como ocorrências,
    // mas não entram nos itens nem na execução da O.S.
    if (!isOSItem(r)) return;
    const key = osKey(r.os);
    if (!key) return;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(r);
  });
  const pesoMap = new Map();
  peso.forEach((r) => {
    const key = osKey(r.os);
    if (key && !pesoMap.has(key)) pesoMap.set(key, r);
  });
  return [...map.entries()].map(([key, group]) => {
    const p = pesoMap.get(key) || {};
    const normal = group.filter(isNormalCollected).length,
      lost = group.filter(hasLostData).length,
      notDone = group.filter(isNotDone).length,
      collected = group.filter(isCollected).length;
    return {
      key,
      os: group[0].os || p.os,
      date: group[0].date || p.date,
      monitor: group[0].monitor,
      fiscal: group[0].fiscal || p.fiscal,
      emlurbFiscal: group[0].emlurbFiscal,
      driver: p.driver || "Não localizado",
      plate: group[0].plate || p.plate,
      shift: group[0].shift || p.shift,
      rpa: group[0].rpa || p.rpa,
      route: p.route || "",
      declaredPlug: p.plug || "Não informado",
      items: group.length,
      collected,
      normal,
      lost,
      notDone,
      execution: group.length ? (collected / group.length) * 100 : 0,
      classification: classifyPlug(group),
    };
  });
}
function unique(values) {
  return [...new Set(values.map(text).filter(Boolean))].sort((a, b) =>
    a.localeCompare(b, "pt-BR"),
  );
}
function fillSelect(id, values) {
  const el = $(id),
    current = el.value;
  el.innerHTML =
    '<option value="">Todos</option>' +
    values.map((v) => `<option>${escapeHtml(v)}</option>`).join("");
  el.value = values.includes(current) ? current : "";
}
function setupFilters() {
  const dates = [...state.peso, ...state.revisao]
    .map((r) => r.date)
    .filter(Boolean)
    .sort((a, b) => a - b);
  if (dates.length) {
    $("filterStart").value = isoDate(dates[0]);
    $("filterEnd").value = isoDate(dates.at(-1));
    $("periodBadge").textContent =
      `${displayDate(dates[0])} a ${displayDate(dates.at(-1))}`;
  }
  fillSelect(
    "filterShift",
    unique([
      ...state.peso.map((r) => r.shift),
      ...state.revisao.map((r) => r.shift),
    ]),
  );
  fillSelect("filterDriver", unique(state.peso.map((r) => r.driver)));
  fillSelect(
    "filterFiscal",
    unique([
      ...state.peso.map((r) => r.fiscal),
      ...state.revisao.map((r) => r.fiscal),
    ]),
  );
  fillSelect("filterMonitor", unique(state.revisao.map((r) => r.monitor)));
  fillSelect(
    "filterPlate",
    unique([
      ...state.peso.map((r) => r.plate),
      ...state.revisao.map((r) => r.plate),
    ]),
  );
  fillSelect("filterPlug", unique(state.peso.map((r) => r.plug)));
  fillSelect(
    "filterRpa",
    unique([
      ...state.peso.map((r) => r.rpa),
      ...state.revisao.map((r) => r.rpa),
    ]),
  );
}
function matchesCommon(r) {
  const start = $("filterStart").value,
    end = $("filterEnd").value,
    shift = norm($("filterShift").value),
    fiscal = norm($("filterFiscal").value),
    plate = norm($("filterPlate").value),
    rpa = norm($("filterRpa").value),
    route = norm($("filterRoute").value),
    os = norm($("filterOS").value),
    d = isoDate(r.date);
  return (
    (!start || d >= start) &&
    (!end || d <= end) &&
    (!shift || norm(r.shift) === shift) &&
    (!fiscal || norm(r.fiscal) === fiscal) &&
    (!plate || norm(r.plate) === plate) &&
    (!rpa || norm(r.rpa) === rpa) &&
    (!route || norm(r.route).includes(route)) &&
    (!os || norm(r.os).includes(os))
  );
}
function applyFilters() {
  const driver = norm($("filterDriver").value),
    monitor = norm($("filterMonitor").value),
    plug = norm($("filterPlug").value);
  state.filteredPeso = state.peso.filter(
    (r) =>
      matchesCommon(r) &&
      (!driver || norm(r.driver) === driver) &&
      (!plug || norm(r.plug) === plug),
  );
  const allowedOS =
    driver || plug
      ? new Set(state.filteredPeso.map((r) => osKey(r.os)).filter(Boolean))
      : null;
  state.filteredRevisao = state.revisao.filter(
    (r) =>
      matchesCommon(r) &&
      (!monitor || norm(r.monitor) === monitor) &&
      (!allowedOS || allowedOS.has(osKey(r.os))),
  );
  state.osMap = buildOSMap(state.filteredPeso, state.filteredRevisao);
  renderAll();
}
function kpi(label, value, detail = "", tone = "") {
  return `<div class="kpi ${tone}"><div class="label">${escapeHtml(label)}</div><div class="value">${escapeHtml(value)}</div><div class="detail">${escapeHtml(detail)}</div></div>`;
}
function emptyRow(
  cols,
  msg = "Nenhum registro encontrado para os filtros selecionados.",
) {
  return `<tr><td colspan="${cols}" class="empty">${msg}</td></tr>`;
}
function tag(value) {
  const n = norm(value);
  let c = "info";
  if (n.includes("NORMAL") || n === "SIM" || n === "RESPONDIDA") c = "ok";
  else if (
    n.includes("NAO RESPONDIDA") ||
    n.includes("NAO USARAM") ||
    n.includes("SEM FOTO")
  )
    c = "bad";
  else if (n.includes("PARCIAL") || n.includes("PERDIDOS") || n === "NAO")
    c = "warn";
  return `<span class="tag ${c}">${escapeHtml(value || "-")}</span>`;
}
function renderBars(id, data, maxItems = 10) {
  const sorted = [...data].sort((a, b) => b[1] - a[1]).slice(0, maxItems),
    max = sorted[0]?.[1] || 1;
  $(id).innerHTML = sorted.length
    ? sorted
        .map(
          ([label, val]) =>
            `<div class="bar-row"><div class="bar-label" title="${escapeHtml(label)}">${escapeHtml(label)}</div><div class="bar-track"><div class="bar-fill" style="width:${Math.max(2, (val / max) * 100)}%"></div></div><div class="bar-value">${fmtInt(val)}</div></div>`,
        )
        .join("")
    : '<div class="empty">Sem dados neste recorte.</div>';
}
function countBy(items, getter) {
  const m = new Map();
  items.forEach((x) => {
    const k = text(getter(x)) || "Não informado";
    m.set(k, (m.get(k) || 0) + 1);
  });
  return [...m.entries()];
}
function renderAll() {
  renderOverview();
  renderDriverRanking();
  renderEntityRanking();
  renderAutomaticAlerts();
  renderRpa();
  renderCharts();
  renderPlug();
  renderTrips();
  renderItems();
  renderOccurrences();
  renderMissingPlug();
  renderRouteStops();
}
function renderOverview() {
  const trips = state.filteredPeso,
    items = state.filteredRevisao.filter(isOSItem),
    os = state.osMap,
    totalWeight = trips.reduce((s, r) => s + r.weight, 0),
    collected = items.filter(isCollected).length,
    collectedWithJustification = items.filter(isCollectedWithJustification).length,
    collectedWithoutJustification = Math.max(0, collected - collectedWithJustification),
    notDone = items.filter(isNotDone).length,
    plugYes = trips.filter((r) => norm(r.plug) === "SIM").length;
  $("overviewKpis").innerHTML = [
    kpi("Viagens", fmtInt(trips.length), "registros em PESO_DIARIO"),
    kpi(
      "O.S. analisadas",
      fmtInt(os.length),
      "com itens na REVISÃO_VIAGENS",
      "cyan",
    ),
    kpi("Itens previstos", fmtInt(items.length), "1 linha = 1 item"),
    kpi(
      "Itens coletados",
      fmtInt(collected),
      fmtPct(items.length ? (collected / items.length) * 100 : 0),
      "green",
    ),
    kpi(
      "Não realizados",
      fmtInt(notDone),
      "status exato sem justificativa",
      "red",
    ),
    kpi("Peso líquido", fmtKg(totalWeight), "somatório do período", "amber"),
  ].join("");
  const rate = items.length ? (collected / items.length) * 100 : 0;
  $("executionRate").textContent = fmtPct(rate);
  const normalCollectedRate = items.length ? (collectedWithoutJustification / items.length) * 100 : 0;
  const justifiedCollectedRate = items.length ? (collectedWithJustification / items.length) * 100 : 0;
  const collectedEnd = normalCollectedRate;
  const justifiedEnd = normalCollectedRate + justifiedCollectedRate;
  $("executionDonut").style.background =
    `conic-gradient(var(--green) 0 ${collectedEnd}%, var(--cyan) ${collectedEnd}% ${justifiedEnd}%, var(--red) ${justifiedEnd}% 100%)`;
  $("executionLegend").innerHTML =
    `<div class="legend-item"><span class="legend-dot" style="background:var(--green)"></span>Coletados: <strong>${fmtInt(collectedWithoutJustification)}</strong></div>` +
    `<div class="legend-item"><span class="legend-dot" style="background:var(--cyan)"></span>Coletados com justificativa: <strong>${fmtInt(collectedWithJustification)}</strong></div>` +
    `<div class="legend-item"><span class="legend-dot" style="background:var(--red)"></span>Demais status: <strong>${fmtInt(items.length - collected)}</strong></div>`;
  renderBars(
    "plugBars",
    countBy(os, (r) => r.classification),
    8,
  );
  const days = new Map();
  trips.forEach((r) => {
    const k = isoDate(r.date);
    if (!days.has(k))
      days.set(k, {
        date: r.date,
        trips: 0,
        os: new Set(),
        items: 0,
        collected: 0,
        notDone: 0,
        weight: 0,
        plugYes: 0,
      });
    const d = days.get(k);
    d.trips++;
    d.os.add(osKey(r.os));
    d.weight += r.weight;
    if (norm(r.plug) === "SIM") d.plugYes++;
  });
  items.forEach((r) => {
    const k = isoDate(r.date);
    if (!days.has(k))
      days.set(k, {
        date: r.date,
        trips: 0,
        os: new Set(),
        items: 0,
        collected: 0,
        notDone: 0,
        weight: 0,
        plugYes: 0,
      });
    const d = days.get(k);
    d.items++;
    d.os.add(osKey(r.os));
    if (isCollected(r)) d.collected++;
    if (isNotDone(r)) d.notDone++;
  });
  const rows = [...days.values()].sort((a, b) => a.date - b.date);
  $("dailyTable").innerHTML = rows.length
    ? rows
        .map(
          (d) =>
            `<tr><td>${displayDate(d.date)}</td><td>${fmtInt(d.trips)}</td><td>${fmtInt([...d.os].filter(Boolean).length)}</td><td>${fmtInt(d.items)}</td><td>${fmtInt(d.collected)}</td><td>${fmtInt(d.notDone)}</td><td>${fmtKg(d.weight)}</td><td>${fmtPct(d.trips ? (d.plugYes / d.trips) * 100 : 0)}</td></tr>`,
        )
        .join("")
    : emptyRow(8);
}
function buildDriverRanking() {
  const drivers = new Map();
  state.filteredPeso.forEach((r) => {
    const key = norm(r.driver) || "NAO INFORMADO";
    if (!drivers.has(key))
      drivers.set(key, {
        driver: text(r.driver) || "Não informado",
        trips: 0,
        yes: 0,
        no: 0,
        notInformed: 0,
        app: 0,
        user: 0,
        mixed: 0,
        other: 0,
        unknown: 0,
      });
    const item = drivers.get(key);
    item.trips++;
    if (isDeclaredPlugYes(r.plug)) {
      item.yes++;
      return;
    }
    if (isDeclaredPlugNo(r.plug)) {
      item.no++;
      const type = classifyPlugError(r.error);
      if (type === "ERRO DE APLICATIVO") item.app++;
      else if (type === "ERRO DE USUÁRIO") item.user++;
      else if (type === "APLICATIVO + USUÁRIO") item.mixed++;
      else if (type === "MOTIVO NÃO INFORMADO") item.unknown++;
      else item.other++;
      return;
    }
    item.notInformed++;
  });
  return [...drivers.values()]
    .map((r) => ({
      ...r,
      rate: r.yes + r.no ? (r.yes / (r.yes + r.no)) * 100 : 0,
      declared: r.yes + r.no,
    }))
    .sort(
      (a, b) =>
        b.rate - a.rate ||
        b.yes - a.yes ||
        a.no - b.no ||
        a.driver.localeCompare(b.driver, "pt-BR"),
    );
}
function renderDriverRanking() {
  const ranking = buildDriverRanking();
  const noUse = ranking.reduce((s, r) => s + r.no, 0),
    notInformed = ranking.reduce((s, r) => s + r.notInformed, 0),
    app = ranking.reduce((s, r) => s + r.app, 0),
    user = ranking.reduce((s, r) => s + r.user, 0),
    mixed = ranking.reduce((s, r) => s + r.mixed, 0),
    unknown = ranking.reduce((s, r) => s + r.unknown + r.other, 0);
  $("driverRankingSummary").innerHTML = [
    `<div class="mini-stat"><span>Não uso do PLUG por O.S</span><strong>${fmtInt(noUse)}</strong></div>`,
    `<div class="mini-stat unknown"><span>Uso não informado</span><strong>${fmtInt(notInformed)}</strong></div>`,
    `<div class="mini-stat app"><span>Erro de aplicativo</span><strong>${fmtInt(app)}</strong></div>`,
    `<div class="mini-stat user"><span>Erro de usuário</span><strong>${fmtInt(user)}</strong></div>`,
    `<div class="mini-stat mixed"><span>App + usuário</span><strong>${fmtInt(mixed)}</strong></div>`,
    `<div class="mini-stat unknown"><span>Não classificado</span><strong>${fmtInt(unknown)}</strong></div>`,
  ].join("");
  $("driverRankingTable").innerHTML = ranking.length
    ? ranking
        .map(
          (r, index) =>
            `<tr><td><span class="rank-badge ${index < 3 ? `top-${index + 1}` : ""}">${index + 1}º</span></td><td class="driver-name">${escapeHtml(r.driver)}</td><td>${fmtInt(r.trips)}</td><td>${fmtInt(r.yes)}</td><td>${fmtInt(r.no)}</td><td>${fmtInt(r.notInformed)}</td><td><div class="rate-cell"><strong>${fmtPct(r.rate)}</strong><div class="rate-track"><div class="rate-fill" style="width:${Math.max(0, Math.min(100, r.rate))}%"></div></div></div></td><td>${fmtInt(r.app)}</td><td>${fmtInt(r.user)}</td><td>${fmtInt(r.mixed)}</td><td>${fmtInt(r.unknown + r.other)}</td></tr>`,
        )
        .join("")
    : emptyRow(11);
  state.exports.driverRanking = ranking.map((r, index) => ({
    Posicao: index + 1,
    Motorista: r.driver,
    Viagens: r.trips,
    Usou_PLUG: r.yes,
    Nao_usou_PLUG: r.no,
    Nao_informado: r.notInformed,
    Taxa_de_uso_percentual: r.rate.toFixed(2),
    Erro_de_aplicativo: r.app,
    Erro_de_usuario: r.user,
    Aplicativo_e_usuario: r.mixed,
    Motivo_nao_informado: r.unknown,
    Outro_nao_classificado: r.other,
  }));
}
function renderPlug() {
  const os = state.osMap,
    notUsed = os.filter((r) => r.classification === "NÃO USARAM PLUG").length,
    partial = os.filter(
      (r) => r.classification === "PARCIALMENTE NO PLUG",
    ).length,
    lost = os.filter((r) => r.lost > 0).length,
    declaredYes = state.filteredPeso.filter(
      (r) => norm(r.plug) === "SIM",
    ).length;
  const declaredNo = state.filteredPeso.filter((r) =>
      isDeclaredPlugNo(r.plug),
    ).length,
    notInformed = state.filteredPeso.filter(
      (r) => !isDeclaredPlugYes(r.plug) && !isDeclaredPlugNo(r.plug),
    ).length;
  $("plugKpis").innerHTML = [
    kpi(
      "Uso declarado SIM",
      fmtInt(declaredYes),
      fmtPct(
        state.filteredPeso.length
          ? (declaredYes / state.filteredPeso.length) * 100
          : 0,
      ),
      "green",
    ),
    kpi("Uso declarado NÃO", fmtInt(declaredNo), "PESO_DIARIO", "red"),
    kpi("Não informado", fmtInt(notInformed), "sem SIM ou NÃO", "amber"),
    kpi("Não usaram PLUG", fmtInt(notUsed), "regra calculada", "red"),
    kpi("Parcialmente no PLUG", fmtInt(partial), "regra calculada", "amber"),
    kpi("O.S. auditadas", fmtInt(os.length), "cruzamento por O.S.", "cyan"),
  ].join("");
  $("plugTable").innerHTML = os.length
    ? os
        .sort(
          (a, b) => a.date - b.date || String(a.os).localeCompare(String(b.os)),
        )
        .map(
          (r) =>
            `<tr><td>${escapeHtml(r.os)}</td><td>${displayDate(r.date)}</td><td>${escapeHtml(r.driver)}</td><td>${escapeHtml(r.plate || "-")}</td><td>${tag(r.declaredPlug)}</td><td>${tag(r.classification)}</td><td>${fmtInt(r.items)}</td><td>${fmtInt(r.normal)}</td><td>${fmtInt(r.lost)}</td><td>${fmtInt(r.notDone)}</td></tr>`,
        )
        .join("")
    : emptyRow(10);
  state.exports.plug = os.map((r) => ({
    OS: r.os,
    Data: displayDate(r.date),
    Motorista: r.driver,
    Placa: r.plate,
    Uso_declarado: r.declaredPlug,
    Classificacao: r.classification,
    Itens: r.items,
    Coletados_normais: r.normal,
    Dados_perdidos: r.lost,
    Nao_realizados: r.notDone,
  }));
}
function renderTrips() {
  const rows = state.filteredPeso,
    totalWeight = rows.reduce((s, r) => s + r.weight, 0),
    drivers = new Set(rows.map((r) => norm(r.driver)).filter(Boolean)),
    plates = new Set(rows.map((r) => norm(r.plate)).filter(Boolean)),
    avg = rows.length ? totalWeight / rows.length : 0,
    withError = rows.filter((r) => r.error || r.systemOccurrence).length;
  $("tripKpis").innerHTML = [
    kpi("Viagens", fmtInt(rows.length), "registros filtrados"),
    kpi("Peso total", fmtKg(totalWeight), "PESO_DIARIO", "green"),
    kpi("Peso médio", fmtKg(avg), "por viagem", "cyan"),
    kpi("Motoristas", fmtInt(drivers.size), "distintos"),
    kpi("Placas", fmtInt(plates.size), "distintas"),
    kpi(
      "Com erro/ocorrência",
      fmtInt(withError),
      "registros sinalizados",
      "red",
    ),
  ].join("");
  $("tripsTable").innerHTML = rows.length
    ? rows
        .slice()
        .sort((a, b) => a.date - b.date)
        .map(
          (r) =>
            `<tr><td>${displayDate(r.date)}</td><td>${escapeHtml(r.os || "-")}</td><td>${escapeHtml(r.driver || "-")}</td><td>${escapeHtml(r.collector || "-")}</td><td>${escapeHtml(r.plate || "-")}</td><td>${escapeHtml(r.shift || "-")}</td><td>${escapeHtml(r.route || "-")}</td><td>${escapeHtml(r.rpa || "-")}</td><td>${tag(r.plug || "Não informado")}</td><td>${escapeHtml(r.error || "-")}</td><td>${displayTime(r.unloadTime)}</td><td>${escapeHtml(r.unloadPlace || "-")}</td><td>${escapeHtml(r.ticket || "-")}</td><td>${fmtKg(r.weight)}</td><td>${escapeHtml(r.systemOccurrence || "-")}</td></tr>`,
        )
        .join("")
    : emptyRow(15);
  state.exports.trips = rows.map((r) => ({
    Data: displayDate(r.date),
    OS: r.os,
    Motorista: r.driver,
    Coletor: r.collector,
    Placa: r.plate,
    Turno: r.shift,
    Rota: r.route,
    RPA: r.rpa,
    Uso_PLUG: r.plug,
    Erro: r.error,
    Horario_descarga: displayTime(r.unloadTime),
    Local_descarga: r.unloadPlace,
    Ticket: r.ticket,
    Peso_liquido: r.weight,
    Ocorrencia_sistema: r.systemOccurrence,
  }));
}
function renderItems() {
  const os = state.osMap,
    items = state.filteredRevisao.filter(isOSItem),
    collected = items.filter(isCollected).length,
    notDone = items.filter(isNotDone).length,
    justified = items.filter(
      (r) => norm(r.status) === "NAO COLETADO JUSTIFICADO",
    ).length,
    rate = items.length ? (collected / items.length) * 100 : 0;
  $("itemKpis").innerHTML = [
    kpi("Itens previstos", fmtInt(items.length), "total de linhas"),
    kpi("Coletados", fmtInt(collected), fmtPct(rate), "green"),
    kpi("Não realizados", fmtInt(notDone), "sem justificativa", "red"),
    kpi(
      "Não coletados justificados",
      fmtInt(justified),
      "status separado",
      "amber",
    ),
    kpi("O.S. com itens", fmtInt(os.length), "agrupadas"),
    kpi("Execução geral", fmtPct(rate), "itens coletados / previstos", "cyan"),
  ].join("");
  $("itemsTable").innerHTML = os.length
    ? os
        .slice()
        .sort((a, b) => a.date - b.date)
        .map(
          (r) =>
            `<tr><td>${escapeHtml(r.os)}</td><td>${displayDate(r.date)}</td><td>${escapeHtml(r.monitor || "-")}</td><td>${escapeHtml(r.fiscal || "-")}</td><td>${escapeHtml(r.emlurbFiscal || "-")}</td><td>${escapeHtml(r.plate || "-")}</td><td>${escapeHtml(r.shift || "-")}</td><td>${escapeHtml(r.rpa || "-")}</td><td>${fmtInt(r.items)}</td><td>${fmtInt(r.collected)}</td><td>${fmtInt(r.notDone)}</td><td>${fmtPct(r.execution)}</td></tr>`,
        )
        .join("")
    : emptyRow(12);
  state.exports.items = os.map((r) => ({
    OS: r.os,
    Data: displayDate(r.date),
    Monitor: r.monitor,
    Fiscal_operacao: r.fiscal,
    Fiscal_contratante: r.emlurbFiscal,
    Placa: r.plate,
    Turno: r.shift,
    RPA: r.rpa,
    Itens_previstos: r.items,
    Coletados: r.collected,
    Nao_realizados: r.notDone,
    Execucao_percentual: r.execution.toFixed(2),
  }));
}
function renderOccurrences() {
  const pesoOcc = state.filteredPeso
    .filter((r) => r.error || r.systemOccurrence)
    .map((r) => ({
      origin: "PESO_DIARIO",
      date: r.date,
      os: r.os,
      responsible: r.driver,
      plate: r.plate,
      status: r.plug,
      occurrence: r.systemOccurrence,
      observation: r.error,
    }));
  const revOcc = state.filteredRevisao
    .filter(
      (r) =>
        r.occurrence || r.justification || r.fiscalResponse || isNotDone(r) || !isOSItem(r),
    )
    .map((r) => ({
      origin: "REVISÃO_VIAGENS",
      date: r.date,
      os: r.os,
      responsible: r.monitor || r.fiscal,
      plate: r.plate,
      status: r.status,
      occurrence: r.occurrence,
      observation: [r.justification, r.fiscalResponse]
        .filter(Boolean)
        .join(" | "),
    }));
  const all = [...pesoOcc, ...revOcc];
  $("occurrenceKpis").innerHTML = [
    kpi("Registros sinalizados", fmtInt(all.length), "nas duas abas", "red"),
    kpi(
      "Ocorrências de sistema",
      fmtInt(state.filteredPeso.filter((r) => r.systemOccurrence).length),
      "PESO_DIARIO",
      "amber",
    ),
    kpi(
      "Erros do PLUG",
      fmtInt(state.filteredPeso.filter((r) => r.error).length),
      "campo ERRO",
      "amber",
    ),
    kpi(
      "Registros com ocorrência",
      fmtInt(state.filteredRevisao.filter((r) => r.occurrence).length),
      "REVISÃO_VIAGENS",
    ),
    kpi(
      "Com justificativa/obs.",
      fmtInt(state.filteredRevisao.filter((r) => r.justification).length),
      "registros detalhados",
      "cyan",
    ),
    kpi(
      "Respostas do fiscal",
      fmtInt(state.filteredRevisao.filter((r) => r.fiscalResponse).length),
      "preenchidas",
      "green",
    ),
  ].join("");
  renderBars(
    "occurrenceBars",
    countBy(
      state.filteredRevisao.filter((r) => r.occurrence),
      (r) => r.occurrence,
    ),
    10,
  );
  renderBars(
    "errorBars",
    countBy(
      state.filteredPeso.filter((r) => r.error),
      (r) => r.error,
    ),
    10,
  );
  $("occurrencesTable").innerHTML = all.length
    ? all
        .slice()
        .sort((a, b) => a.date - b.date)
        .map(
          (r) =>
            `<tr><td>${escapeHtml(r.origin)}</td><td>${displayDate(r.date)}</td><td>${escapeHtml(r.os || "-")}</td><td>${escapeHtml(r.responsible || "-")}</td><td>${escapeHtml(r.plate || "-")}</td><td>${tag(r.status || "-")}</td><td>${escapeHtml(r.occurrence || "-")}</td><td title="${escapeHtml(r.observation || "")}">${escapeHtml(r.observation || "-")}</td></tr>`,
        )
        .join("")
    : emptyRow(8);
  state.exports.occurrences = all.map((r) => ({
    Origem: r.origin,
    Data: displayDate(r.date),
    OS: r.os,
    Responsavel: r.responsible,
    Placa: r.plate,
    Status: r.status,
    Ocorrencia: r.occurrence,
    Justificativa_observacao: r.observation,
  }));
}

function plugStatus(value) {
  if (isDeclaredPlugYes(value)) return "SIM";
  if (isDeclaredPlugNo(value)) return "NÃO";
  return "NÃO INFORMADO";
}
function revisionDriverMap() {
  const map = new Map();
  state.filteredPeso.forEach((r) => {
    const key = osKey(r.os);
    if (key && !map.has(key) && text(r.driver)) map.set(key, text(r.driver));
  });
  return map;
}
function driverForOS(os, map = revisionDriverMap()) {
  return map.get(osKey(os)) || "Não localizado";
}
function buildEntityRanking(field) {
  const groups = new Map(),
    driverMap = field === "driver" ? revisionDriverMap() : null;
  state.filteredRevisao.filter(isOSItem).forEach((r) => {
    const raw =
        field === "driver"
          ? driverForOS(r.os, driverMap)
          : text(r[field]) || "Não informado",
      key = norm(raw) || "NAO INFORMADO";
    if (!groups.has(key))
      groups.set(key, {
        name: raw,
        items: 0,
        collected: 0,
        notDone: 0,
        other: 0,
      });
    const g = groups.get(key);
    g.items++;
    if (isCollected(r)) g.collected++;
    else if (isNotDone(r)) g.notDone++;
    else g.other++;
  });
  return [...groups.values()]
    .map((g) => ({ ...g, rate: g.items ? (g.collected / g.items) * 100 : 0 }))
    .sort(
      (a, b) =>
        b.rate - a.rate ||
        b.items - a.items ||
        a.notDone - b.notDone ||
        a.name.localeCompare(b.name, "pt-BR"),
    );
}
function renderEntityRanking() {
  const config = {
    driver: { field: "driver", label: "Motorista" },
    fiscal: { field: "fiscal", label: "Fiscal da operação" },
  }[state.activeEntityRanking] || { field: "driver", label: "Motorista" };
  const rows = buildEntityRanking(config.field);
  $("entityRankingLabel").textContent = config.label;
  $("entityRankingTable").innerHTML = rows.length
    ? rows
        .map(
          (r, i) =>
            `<tr><td><span class="rank-badge ${i < 3 ? `top-${i + 1}` : ""}">${i + 1}º</span></td><td class="driver-name">${escapeHtml(r.name)}</td><td>${fmtInt(r.items)}</td><td>${fmtInt(r.collected)}</td><td>${fmtInt(r.notDone)}</td><td>${fmtInt(r.other)}</td><td><div class="rate-cell"><strong>${fmtPct(r.rate)}</strong><div class="rate-track"><div class="rate-fill" style="width:${Math.min(100, r.rate)}%"></div></div></div></td></tr>`,
        )
        .join("")
    : emptyRow(7);
  const exportKey = state.activeEntityRanking === "driver"
    ? "operationalDriverRanking"
    : `${state.activeEntityRanking}Ranking`;
  state.exports[exportKey] = rows.map((r, i) => ({
    Posicao: i + 1,
    [config.label]: r.name,
    Itens_previstos: r.items,
    Coletados: r.collected,
    Nao_realizados: r.notDone,
    Outros_status: r.other,
    Taxa_execucao_percentual: r.rate.toFixed(2),
  }));
}
function renderAutomaticAlerts() {
  const plugDrivers = buildDriverRanking(),
    operationalDrivers = buildEntityRanking("driver"),
    fiscals = buildEntityRanking("fiscal");
  const missing = state.filteredPeso.filter(
    (r) => plugStatus(r.plug) === "NÃO INFORMADO",
  ).length;
  const declaredNo = state.filteredPeso.filter((r) =>
    isDeclaredPlugNo(r.plug),
  ).length;
  const worstPlugDriver = plugDrivers
    .filter((r) => r.no > 0)
    .sort((a, b) => b.no - a.no || a.rate - b.rate)[0];
  const worstOperationalDriver = operationalDrivers
    .filter((r) => r.notDone > 0 && norm(r.name) !== "NAO LOCALIZADO")
    .sort((a, b) => b.notDone - a.notDone)[0];
  const worstFiscal = fiscals
    .filter((r) => r.notDone > 0)
    .sort((a, b) => b.notDone - a.notDone)[0];
  const stops = state.filteredRevisao.filter(isRouteStop),
    unansweredStops = stops.filter((r) => !text(r.fiscalResponse)).length;
  const alerts = [];
  if (worstPlugDriver)
    alerts.push({
      tone: "danger",
      title: "Maior não uso do PLUG por O.S",
      value: worstPlugDriver.driver,
      detail: `${fmtInt(worstPlugDriver.no)} registros com NÃO`,
    });
  if (worstOperationalDriver)
    alerts.push({
      tone: "warning",
      title: "Motorista com mais não realizados",
      value: worstOperationalDriver.name,
      detail: `${fmtInt(worstOperationalDriver.notDone)} itens`,
    });
  if (worstFiscal)
    alerts.push({
      tone: "warning",
      title: "Fiscal com mais não realizados",
      value: worstFiscal.name,
      detail: `${fmtInt(worstFiscal.notDone)} itens`,
    });
  alerts.push({
    tone: unansweredStops ? "danger" : "success",
    title: "Paradas fora de rota sem resposta",
    value: fmtInt(unansweredStops),
    detail: unansweredStops
      ? "aguardando resposta do fiscal"
      : "todas respondidas",
  });
  alerts.push({
    tone: missing ? "danger" : "success",
    title: "Uso do PLUG não informado",
    value: fmtInt(missing),
    detail: missing
      ? "registros precisam de conferência"
      : "nenhum registro pendente",
  });
  alerts.push({
    tone: declaredNo ? "warning" : "success",
    title: "Não uso declarado",
    value: fmtInt(declaredNo),
    detail: "registros no período",
  });
  $("automaticAlerts").innerHTML = alerts
    .map(
      (a) =>
        `<article class="alert-card ${a.tone}"><span>${escapeHtml(a.title)}</span><strong>${escapeHtml(a.value)}</strong><small>${escapeHtml(a.detail)}</small></article>`,
    )
    .join("");
}
function rpaOsSituation(os) {
  if (!os || !os.items) return "SEM ITENS";
  if (os.collected === os.items) return "COMPLETA";
  if (os.collected > 0) return "PARCIAL";
  return "SEM EXECUÇÃO";
}
function buildRpaSummary() {
  const groups = new Map();
  const ensure = (value) => {
    const label = text(value) || "Não informado";
    const key = norm(label) || "NAO INFORMADO";
    if (!groups.has(key)) groups.set(key, {
      rpa: label, osAudited: 0, osExecuted: 0, osComplete: 0, osPartial: 0, osNoExecution: 0,
      trips: 0, items: 0, collected: 0, notDone: 0, weight: 0, plugYes: 0, plugNo: 0, routeStops: 0
    });
    return groups.get(key);
  };
  state.filteredPeso.forEach((r) => {
    const g = ensure(r.rpa);
    g.trips++;
    g.weight += r.weight || 0;
    if (isDeclaredPlugYes(r.plug)) g.plugYes++;
    else if (isDeclaredPlugNo(r.plug)) g.plugNo++;
  });
  state.osMap.forEach((r) => {
    const g = ensure(r.rpa);
    g.osAudited++;
    if (r.collected > 0) g.osExecuted++;
    const situation = rpaOsSituation(r);
    if (situation === "COMPLETA") g.osComplete++;
    else if (situation === "PARCIAL") g.osPartial++;
    else if (situation === "SEM EXECUÇÃO") g.osNoExecution++;
    g.items += r.items;
    g.collected += r.collected;
    g.notDone += r.notDone;
  });
  state.filteredRevisao.filter(isRouteStop).forEach((r) => ensure(r.rpa).routeStops++);
  return [...groups.values()].map((g) => ({
    ...g,
    execution: g.items ? (g.collected / g.items) * 100 : 0,
    avgWeight: g.trips ? g.weight / g.trips : 0,
    plugRate: g.plugYes + g.plugNo ? (g.plugYes / (g.plugYes + g.plugNo)) * 100 : 0,
  })).sort((a, b) => a.rpa.localeCompare(b.rpa, "pt-BR", { numeric: true }));
}
function buildRpaDailyExecution() {
  const groups = new Map();
  state.osMap.forEach((os) => {
    if (!os.date || os.collected <= 0) return;
    const key = isoDate(os.date);
    if (!key) return;
    groups.set(key, (groups.get(key) || 0) + 1);
  });
  return [...groups.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([date, executed]) => ({ date, executed }));
}
function buildRpaRouteSummary() {
  const groups = new Map();
  const keyOf = (rpa, route) => `${norm(rpa) || "NAO INFORMADO"}||${norm(route) || "NAO INFORMADO"}`;
  const ensure = (rpa, route) => {
    const key = keyOf(rpa, route);
    if (!groups.has(key)) groups.set(key, {
      rpa: text(rpa) || "Não informado", route: text(route) || "Não informado", os: 0,
      complete: 0, partial: 0, noExecution: 0, items: 0, collected: 0, trips: 0, weight: 0, routeStops: 0
    });
    return groups.get(key);
  };
  state.osMap.forEach((os) => {
    const g = ensure(os.rpa, os.route);
    g.os++;
    const situation = rpaOsSituation(os);
    if (situation === "COMPLETA") g.complete++;
    else if (situation === "PARCIAL") g.partial++;
    else if (situation === "SEM EXECUÇÃO") g.noExecution++;
    g.items += os.items;
    g.collected += os.collected;
  });
  state.filteredPeso.forEach((p) => {
    const g = ensure(p.rpa, p.route);
    g.trips++;
    g.weight += p.weight || 0;
  });
  const pesoByOs = new Map();
  state.filteredPeso.forEach((p) => {
    const key = osKey(p.os);
    if (key && !pesoByOs.has(key)) pesoByOs.set(key, p);
  });
  state.filteredRevisao.filter(isRouteStop).forEach((stop) => {
    const p = pesoByOs.get(osKey(stop.os)) || {};
    ensure(stop.rpa || p.rpa, p.route).routeStops++;
  });
  return [...groups.values()].map((g) => ({ ...g, execution: g.items ? (g.collected / g.items) * 100 : 0 }))
    .sort((a, b) => a.rpa.localeCompare(b.rpa, "pt-BR", { numeric: true }) || a.route.localeCompare(b.route, "pt-BR", { numeric: true }));
}
function renderRpa() {
  const rows = buildRpaSummary();
  const totalOsAudited = rows.reduce((s, r) => s + r.osAudited, 0);
  const totalOsExecuted = rows.reduce((s, r) => s + r.osExecuted, 0);
  const totalComplete = rows.reduce((s, r) => s + r.osComplete, 0);
  const totalPartial = rows.reduce((s, r) => s + r.osPartial, 0);
  const totalNoExecution = rows.reduce((s, r) => s + r.osNoExecution, 0);
  const totalItems = rows.reduce((s, r) => s + r.items, 0);
  const totalCollected = rows.reduce((s, r) => s + r.collected, 0);
  const totalWeight = rows.reduce((s, r) => s + r.weight, 0);
  const totalTrips = rows.reduce((s, r) => s + r.trips, 0);
  const totalStops = rows.reduce((s, r) => s + r.routeStops, 0);
  const totalYes = rows.reduce((s, r) => s + r.plugYes, 0);
  const totalNo = rows.reduce((s, r) => s + r.plugNo, 0);
  const execution = totalItems ? (totalCollected / totalItems) * 100 : 0;
  const plugRate = totalYes + totalNo ? (totalYes / (totalYes + totalNo)) * 100 : 0;
  $("rpaKpis").innerHTML = [
    kpi("RPAs no recorte", fmtInt(rows.length), "com dados no período", "cyan"),
    kpi("O.S. auditadas", fmtInt(totalOsAudited), "O.S. distintas com itens"),
    kpi("O.S. com execução", fmtInt(totalOsExecuted), "pelo menos 1 item coletado", "green"),
    kpi("O.S. completas", fmtInt(totalComplete), "100% dos itens coletados", "green"),
    kpi("O.S. parciais", fmtInt(totalPartial), "execução entre 1% e 99%", "amber"),
    kpi("O.S. sem execução", fmtInt(totalNoExecution), "nenhum item coletado", totalNoExecution ? "red" : "green"),
    kpi("Execução geral", fmtPct(execution), `${fmtInt(totalCollected)} de ${fmtInt(totalItems)} itens`, "green"),
    kpi("Peso total", fmtKg(totalWeight), `${fmtInt(totalTrips)} viagens`, "cyan"),
    kpi("Uso do PLUG", fmtPct(plugRate), "SIM / (SIM + NÃO)", "amber"),
    kpi("Paradas fora de rota", fmtInt(totalStops), "ocorrências separadas dos itens", totalStops ? "red" : "green"),
  ].join("");

  $("rpaTable").innerHTML = rows.length ? rows.map((r) => `<tr><td>${escapeHtml(r.rpa)}</td><td>${fmtInt(r.osAudited)}</td><td>${fmtInt(r.osExecuted)}</td><td>${fmtInt(r.osComplete)}</td><td>${fmtInt(r.osPartial)}</td><td>${fmtInt(r.osNoExecution)}</td><td>${fmtInt(r.trips)}</td><td>${fmtInt(r.items)}</td><td>${fmtInt(r.collected)}</td><td>${fmtInt(r.notDone)}</td><td>${fmtPct(r.execution)}</td><td>${fmtKg(r.weight)}</td><td>${fmtKg(r.avgWeight)}</td><td>${fmtPct(r.plugRate)}</td><td>${fmtInt(r.routeStops)}</td></tr>`).join("") : emptyRow(15);
  state.exports.rpa = rows.map((r) => ({
    RPA: r.rpa, OS_auditadas: r.osAudited, OS_com_execucao: r.osExecuted, OS_completas: r.osComplete,
    OS_parciais: r.osPartial, OS_sem_execucao: r.osNoExecution, Viagens: r.trips, Itens_previstos: r.items,
    Coletados: r.collected, Nao_realizados: r.notDone, Execucao_percentual: r.execution.toFixed(2),
    Peso_liquido_kg: r.weight, Peso_medio_viagem_kg: r.avgWeight.toFixed(2), Uso_PLUG_percentual: r.plugRate.toFixed(2),
    Paradas_fora_de_rota: r.routeStops
  }));

  makeChart("rpaOsChart", { type: "bar", data: { labels: rows.map((r) => r.rpa), datasets: [{ label: "O.S. com execução", data: rows.map((r) => r.osExecuted), backgroundColor: "#1f6feb" }] }, options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true } } } });
  makeChart("rpaExecutionChart", { type: "bar", data: { labels: rows.map((r) => r.rpa), datasets: [{ label: "Execução (%)", data: rows.map((r) => r.execution), backgroundColor: "#15803d" }] }, options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true, max: 100, ticks: { callback: (v) => v + "%" } } } } });
  makeChart("rpaStatusChart", { type: "bar", data: { labels: rows.map((r) => r.rpa), datasets: [
    { label: "Completas", data: rows.map((r) => r.osComplete), backgroundColor: "#15803d" },
    { label: "Parciais", data: rows.map((r) => r.osPartial), backgroundColor: "#d97706" },
    { label: "Sem execução", data: rows.map((r) => r.osNoExecution), backgroundColor: "#dc2626" }
  ] }, options: { responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true }, y: { stacked: true, beginAtZero: true } } } });

  const daily = buildRpaDailyExecution();
  makeChart("rpaDailyChart", { type: "line", data: { labels: daily.map((r) => displayDate(new Date(`${r.date}T12:00:00`))), datasets: [{ label: "O.S. com execução", data: daily.map((r) => r.executed), tension: .25, fill: false }] }, options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true } } } });

  const routes = buildRpaRouteSummary();
  $("rpaRouteTable").innerHTML = routes.length ? routes.map((r) => `<tr><td>${escapeHtml(r.rpa)}</td><td>${escapeHtml(r.route)}</td><td>${fmtInt(r.os)}</td><td>${fmtInt(r.complete)}</td><td>${fmtInt(r.partial)}</td><td>${fmtInt(r.noExecution)}</td><td>${fmtInt(r.items)}</td><td>${fmtInt(r.collected)}</td><td>${fmtPct(r.execution)}</td><td>${fmtInt(r.trips)}</td><td>${fmtKg(r.weight)}</td><td>${fmtInt(r.routeStops)}</td></tr>`).join("") : emptyRow(12);
  state.exports.rpaRoutes = routes.map((r) => ({ RPA: r.rpa, Rota: r.route, OS: r.os, OS_completas: r.complete, OS_parciais: r.partial, OS_sem_execucao: r.noExecution, Itens: r.items, Coletados: r.collected, Execucao_percentual: r.execution.toFixed(2), Viagens: r.trips, Peso_liquido_kg: r.weight, Paradas_fora_de_rota: r.routeStops }));

  const audit = [...state.osMap].sort((a, b) => (a.date?.getTime?.() || 0) - (b.date?.getTime?.() || 0) || String(a.os).localeCompare(String(b.os), "pt-BR", { numeric: true }));
  $("rpaAuditTable").innerHTML = audit.length ? audit.map((r) => `<tr><td>${displayDate(r.date)}</td><td>${escapeHtml(r.rpa || "-")}</td><td>${escapeHtml(r.os || "-")}</td><td>${escapeHtml(r.route || "-")}</td><td>${escapeHtml(r.driver || "-")}</td><td>${escapeHtml(r.plate || "-")}</td><td>${fmtInt(r.items)}</td><td>${fmtInt(r.collected)}</td><td>${fmtInt(r.notDone)}</td><td>${fmtPct(r.execution)}</td><td>${tag(rpaOsSituation(r))}</td></tr>`).join("") : emptyRow(11);
  state.exports.rpaAudit = audit.map((r) => ({ Data: isoDate(r.date), RPA: r.rpa || "", OS: r.os || "", Rota: r.route || "", Motorista: r.driver || "", Placa: r.plate || "", Itens: r.items, Coletados: r.collected, Nao_realizados: r.notDone, Execucao_percentual: r.execution.toFixed(2), Situacao: rpaOsSituation(r) }));
}

function destroyChart(id) {
  if (state.charts[id]) {
    state.charts[id].destroy();
    delete state.charts[id];
  }
}
function makeChart(id, config) {
  const el = $(id);
  if (!el || typeof Chart === "undefined") return;
  destroyChart(id);
  state.charts[id] = new Chart(el, config);
}
function dailySeries() {
  const days = new Map(),
    ensure = (date) => {
      const k = isoDate(date);
      if (!k) return null;
      if (!days.has(k))
        days.set(k, {
          date,
          yes: 0,
          no: 0,
          missing: 0,
          collected: 0,
          notDone: 0,
        });
      return days.get(k);
    };
  state.filteredPeso.forEach((r) => {
    const d = ensure(r.date);
    if (!d) return;
    const st = plugStatus(r.plug);
    if (st === "SIM") d.yes++;
    else if (st === "NÃO") d.no++;
    else d.missing++;
  });
  state.filteredRevisao.forEach((r) => {
    const d = ensure(r.date);
    if (!d) return;
    if (isCollected(r)) d.collected++;
    if (isNotDone(r)) d.notDone++;
  });
  return [...days.values()].sort((a, b) => a.date - b.date);
}
function renderCharts() {
  if (typeof Chart === "undefined") return;
  Chart.defaults.font.family = "Arial, Helvetica, sans-serif";
  Chart.defaults.color = "#496177";
  const days = dailySeries(),
    labels = days.map((d) =>
      d.date.toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit" }),
    );
  makeChart("plugTrendChart", {
    type: "line",
    data: {
      labels,
      datasets: [
        {
          label: "SIM (%)",
          data: days.map((d) => {
            const t = d.yes + d.no + d.missing;
            return t ? (d.yes / t) * 100 : 0;
          }),
          borderColor: "#15803d",
          backgroundColor: "#15803d",
          tension: 0.25,
        },
        {
          label: "NÃO (%)",
          data: days.map((d) => {
            const t = d.yes + d.no + d.missing;
            return t ? (d.no / t) * 100 : 0;
          }),
          borderColor: "#c2413a",
          backgroundColor: "#c2413a",
          tension: 0.25,
        },
        {
          label: "Não informado (%)",
          data: days.map((d) => {
            const t = d.yes + d.no + d.missing;
            return t ? (d.missing / t) * 100 : 0;
          }),
          borderColor: "#b7791f",
          backgroundColor: "#b7791f",
          tension: 0.25,
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: "index", intersect: false },
      scales: {
        y: { beginAtZero: true, max: 100, ticks: { callback: (v) => v + "%" } },
      },
    },
  });
  makeChart("executionTrendChart", {
    type: "line",
    data: {
      labels,
      datasets: [
        {
          label: "Coletados",
          data: days.map((d) => d.collected),
          borderColor: "#15803d",
          backgroundColor: "#15803d",
          tension: 0.25,
        },
        {
          label: "Não realizados",
          data: days.map((d) => d.notDone),
          borderColor: "#c2413a",
          backgroundColor: "#c2413a",
          tension: 0.25,
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: "index", intersect: false },
      scales: { y: { beginAtZero: true } },
    },
  });
  const drows = buildDriverRanking()
    .filter((r) => r.no > 0)
    .sort((a, b) => b.no - a.no)
    .slice(0, 10)
    .reverse();
  makeChart("driverNoUseChart", {
    type: "bar",
    data: {
      labels: drows.map((r) => r.driver),
      datasets: [
        {
          label: "Não usou PLUG",
          data: drows.map((r) => r.no),
          backgroundColor: "#c2413a",
        },
      ],
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: { x: { beginAtZero: true } },
    },
  });
  makeChart("driverNoUseCauseChart", {
    type: "bar",
    data: {
      labels: drows.map((r) => r.driver),
      datasets: [
        {
          label: "Erro de aplicativo",
          data: drows.map((r) => r.app),
          backgroundColor: "#3aa6db",
        },
        {
          label: "Erro de usuário",
          data: drows.map((r) => r.user),
          backgroundColor: "#c2413a",
        },
        {
          label: "App + usuário",
          data: drows.map((r) => r.mixed),
          backgroundColor: "#b7791f",
        },
        {
          label: "Não classificado",
          data: drows.map((r) => r.unknown + r.other),
          backgroundColor: "#8593a5",
        },
      ],
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: "index", intersect: false },
      plugins: {
        legend: { position: "bottom" },
        tooltip: {
          callbacks: {
            footer: (items) => {
              const index = items?.[0]?.dataIndex;
              return Number.isInteger(index)
                ? `Total sem uso do PLUG: ${fmtInt(drows[index].no)}`
                : "";
            },
          },
        },
      },
      scales: {
        x: { beginAtZero: true, stacked: true },
        y: { stacked: true },
      },
    },
  });
  const mrows = buildEntityRanking("driver")
    .filter((r) => r.notDone > 0 && norm(r.name) !== "NAO LOCALIZADO")
    .sort((a, b) => b.notDone - a.notDone)
    .slice(0, 10)
    .reverse();
  makeChart("driverNotDoneChart", {
    type: "bar",
    data: {
      labels: mrows.map((r) => r.name),
      datasets: [
        {
          label: "Não realizados",
          data: mrows.map((r) => r.notDone),
          backgroundColor: "#b7791f",
        },
      ],
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: { x: { beginAtZero: true } },
    },
  });
}
function renderMissingPlug() {
  const rows = state.filteredPeso.filter(
      (r) => plugStatus(r.plug) === "NÃO INFORMADO",
    ),
    drivers = new Set(rows.map((r) => norm(r.driver)).filter(Boolean)),
    plates = new Set(rows.map((r) => norm(r.plate)).filter(Boolean)),
    withError = rows.filter((r) => r.error).length;
  $("missingPlugKpis").innerHTML = [
    kpi("Não informados", fmtInt(rows.length), "sem SIM ou NÃO", "red"),
    kpi(
      "Percentual",
      fmtPct(
        state.filteredPeso.length
          ? (rows.length / state.filteredPeso.length) * 100
          : 0,
      ),
      "sobre as viagens",
      "amber",
    ),
    kpi("Motoristas", fmtInt(drivers.size), "com pendência"),
    kpi("Placas", fmtInt(plates.size), "com pendência"),
    kpi("Com motivo preenchido", fmtInt(withError), "campo erro/falha", "cyan"),
    kpi(
      "Sem motivo",
      fmtInt(rows.length - withError),
      "precisam de conferência",
      "red",
    ),
  ].join("");
  $("missingPlugTable").innerHTML = rows.length
    ? rows
        .slice()
        .sort((a, b) => a.date - b.date)
        .map(
          (r) =>
            `<tr><td>${displayDate(r.date)}</td><td>${escapeHtml(r.os || "-")}</td><td>${escapeHtml(r.driver || "-")}</td><td>${escapeHtml(r.plate || "-")}</td><td>${escapeHtml(r.shift || "-")}</td><td>${escapeHtml(r.route || "-")}</td><td>${tag(r.plug || "Vazio")}</td><td>${escapeHtml(r.error || "-")}</td><td>${fmtKg(r.weight)}</td></tr>`,
        )
        .join("")
    : emptyRow(9);
  state.exports.missingPlug = rows.map((r) => ({
    Data: displayDate(r.date),
    OS: r.os,
    Motorista: r.driver,
    Placa: r.plate,
    Turno: r.shift,
    Rota: r.route,
    Valor_encontrado: r.plug || "VAZIO",
    Erro_motivo: r.error,
    Peso_liquido: r.weight,
  }));
}

function buildRouteStopFiscalRanking(rows) {
  const groups = new Map();
  rows.forEach((r) => {
    const name = text(r.fiscal) || "Não informado",
      key = norm(name) || "NAO INFORMADO";
    if (!groups.has(key))
      groups.set(key, {
        name, total: 0, withJustification: 0, withOccurrence: 0,
        answered: 0, pending: 0, rate: 0
      });
    const g = groups.get(key);
    g.total++;
    if (text(r.justification)) g.withJustification++;
    if (text(r.occurrence)) g.withOccurrence++;
    if (text(r.fiscalResponse)) g.answered++;
    else g.pending++;
  });
  return [...groups.values()].map((g) => ({
    ...g,
    rate: g.total ? (g.answered / g.total) * 100 : 0,
  }));
}
function renderRouteStopRankingTable(id, rows, mode) {
  const sorted = rows
    .slice()
    .sort((a, b) => {
      if (mode === "answered")
        return b.answered - a.answered || b.rate - a.rate || b.total - a.total || a.name.localeCompare(b.name, "pt-BR");
      if (mode === "pending")
        return b.pending - a.pending || a.rate - b.rate || b.total - a.total || a.name.localeCompare(b.name, "pt-BR");
      return b.total - a.total || b.pending - a.pending || a.name.localeCompare(b.name, "pt-BR");
    })
    .slice(0, 10);
  $(id).innerHTML = sorted.length
    ? sorted.map((r, i) => {
        const values = mode === "answered"
          ? [r.answered, r.withJustification, r.withOccurrence, r.total, r.pending]
          : mode === "pending"
            ? [r.pending, r.withJustification, r.withOccurrence, r.total, r.answered]
            : [r.total, r.withJustification, r.withOccurrence, r.answered, r.pending];
        return `<tr><td><span class="rank-badge ${i < 3 ? `top-${i + 1}` : ""}">${i + 1}º</span></td>` +
          `<td class="driver-name">${escapeHtml(r.name)}</td>` +
          values.map((v, index) => `<td>${index === 0 ? `<strong>${fmtInt(v)}</strong>` : fmtInt(v)}</td>`).join("") +
          `<td><div class="rate-cell"><strong>${fmtPct(r.rate)}</strong><div class="rate-track"><div class="rate-fill" style="width:${Math.min(100, r.rate)}%"></div></div></div></td></tr>`;
      }).join("")
    : emptyRow(8);
}

function groupFiscalTexts(records, field, limit = 7) {
  const groups = new Map();
  records.forEach((record) => {
    const raw = text(record[field]);
    if (!raw) return;
    const key = norm(raw);
    if (!groups.has(key)) groups.set(key, { label: raw, count: 0 });
    groups.get(key).count++;
  });
  const sorted = [...groups.values()].sort((a, b) => b.count - a.count || a.label.localeCompare(b.label, "pt-BR"));
  if (sorted.length <= limit) return sorted;
  const visible = sorted.slice(0, limit - 1);
  visible.push({ label: "Outras respostas", count: sorted.slice(limit - 1).reduce((sum, item) => sum + item.count, 0) });
  return visible;
}

function renderFiscalTextBars(items, emptyLabel) {
  if (!items.length) return `<div class="analytic-empty">${escapeHtml(emptyLabel)}</div>`;
  const max = Math.max(...items.map((item) => item.count), 1);
  return `<div class="fiscal-mini-bars">${items.map((item) => `
    <div class="fiscal-mini-row" title="${escapeHtml(item.label)}">
      <div class="fiscal-mini-label">${escapeHtml(item.label)}</div>
      <div class="fiscal-mini-track"><div class="fiscal-mini-fill" style="width:${(item.count / max) * 100}%"></div></div>
      <strong>${fmtInt(item.count)}</strong>
    </div>`).join("")}</div>`;
}

function fiscalRecordsFor(rows, fiscalName) {
  return rows.filter((r) => norm(r.fiscal) === norm(fiscalName));
}

function renderFiscalComparison(fiscalRanking) {
  const selectA = $("routeStopCompareA"), selectB = $("routeStopCompareB"), container = $("routeStopFiscalComparison");
  if (!selectA || !selectB || !container) return;
  const sorted = fiscalRanking.slice().sort((a, b) => b.total - a.total || a.name.localeCompare(b.name, "pt-BR"));
  const options = sorted.map((f) => `<option value="${escapeHtml(f.name)}">${escapeHtml(f.name)}</option>`).join("");
  const previousA = selectA.value, previousB = selectB.value;
  selectA.innerHTML = options;
  selectB.innerHTML = options;
  selectA.value = sorted.some((f) => f.name === previousA) ? previousA : (sorted[0]?.name || "");
  selectB.value = sorted.some((f) => f.name === previousB) ? previousB : (sorted[1]?.name || sorted[0]?.name || "");

  const draw = () => {
    const a = sorted.find((f) => f.name === selectA.value), b = sorted.find((f) => f.name === selectB.value);
    if (!a || !b || a.name === b.name) {
      container.innerHTML = '<div class="analytic-empty">Selecione dois fiscais diferentes para comparar.</div>';
      return;
    }
    const metric = (label, key, format = fmtInt) => `<div class="comparison-metric"><span>${label}</span><strong>${format(a[key])}</strong><i></i><strong>${format(b[key])}</strong></div>`;
    container.innerHTML = `
      <div class="comparison-title"><span>${escapeHtml(a.name)}</span><b>COMPARATIVO</b><span>${escapeHtml(b.name)}</span></div>
      ${metric("Paradas", "total")}
      ${metric("Respostas", "answered")}
      ${metric("Pendentes", "pending")}
      ${metric("Justificativas", "withJustification")}
      ${metric("Ocorrências", "withOccurrence")}
      ${metric("Taxa de resposta", "rate", fmtPct)}`;
  };
  selectA.onchange = draw;
  selectB.onchange = draw;
  draw();
}

function renderFiscalResponseSearch(rows) {
  const input = $("routeStopResponseSearch"), summary = $("routeStopSearchSummary");
  if (!input || !summary) return;
  const draw = () => {
    const query = norm(input.value);
    if (!query) {
      summary.classList.add("hidden");
      summary.innerHTML = "";
      return;
    }
    const matches = new Map();
    rows.forEach((r) => {
      const response = text(r.fiscalResponse);
      if (!response || !norm(response).includes(query)) return;
      const fiscal = text(r.fiscal) || "Não informado";
      const key = norm(fiscal);
      if (!matches.has(key)) matches.set(key, { fiscal, count: 0, examples: [] });
      const item = matches.get(key);
      item.count++;
      if (item.examples.length < 3 && !item.examples.some((example) => norm(example) === norm(response))) item.examples.push(response);
    });
    const ranked = [...matches.values()].sort((a, b) => b.count - a.count || a.fiscal.localeCompare(b.fiscal, "pt-BR"));
    summary.classList.remove("hidden");
    summary.innerHTML = ranked.length ? `
      <div class="search-summary-heading"><strong>Resultados para “${escapeHtml(input.value)}”</strong><span>${fmtInt(ranked.reduce((sum, item) => sum + item.count, 0))} respostas encontradas</span></div>
      <div class="search-fiscal-grid">${ranked.map((item, index) => `
        <article><span>${index + 1}º</span><strong>${escapeHtml(item.fiscal)}</strong><b>${fmtInt(item.count)}</b><small>${escapeHtml(item.examples.join(" • "))}</small></article>`).join("")}</div>`
      : '<div class="analytic-empty">Nenhuma resposta encontrada com esse termo.</div>';
  };
  input.oninput = draw;
  draw();
}

function renderRouteStopResponseDetails(rows, fiscalRanking) {
  const container = $("routeStopResponseRanking");
  if (!container) return;
  const sorted = fiscalRanking
    .slice()
    .sort((a, b) =>
      b.answered - a.answered ||
      b.withOccurrence - a.withOccurrence ||
      b.withJustification - a.withJustification ||
      b.total - a.total ||
      a.name.localeCompare(b.name, "pt-BR")
    );

  container.innerHTML = sorted.length
    ? sorted.map((fiscal, index) => {
        const allRecords = fiscalRecordsFor(rows, fiscal.name);
        const answeredRecords = allRecords.filter((r) => text(r.fiscalResponse));
        const responseGroups = groupFiscalTexts(answeredRecords, "fiscalResponse", 7);
        const justificationGroups = groupFiscalTexts(allRecords, "justification", 7);
        const occurrenceGroups = groupFiscalTexts(allRecords, "occurrence", 7);
        const recentResponses = answeredRecords
          .slice()
          .sort((a, b) => b.date - a.date || String(b.os).localeCompare(String(a.os)))
          .slice(0, 10);
        const fullRecords = allRecords
          .filter((r) => text(r.justification) || text(r.occurrence) || text(r.fiscalResponse))
          .sort((a, b) => b.date - a.date || String(b.os).localeCompare(String(a.os)));
        const topResponse = responseGroups[0];
        const topJustification = justificationGroups[0];
        const topOccurrence = occurrenceGroups[0];
        const pendingRate = fiscal.total ? (fiscal.pending / fiscal.total) * 100 : 0;
        const answeredPct = Math.min(100, Math.max(0, fiscal.rate));
        const recentHtml = recentResponses.length
          ? `<div class="recent-response-list">${recentResponses.map((r) => `<div><time>${displayDate(r.date)}</time><p>${escapeHtml(r.fiscalResponse)}</p></div>`).join("")}</div>`
          : '<div class="analytic-empty">Nenhuma resposta preenchida.</div>';
        const historyRows = fullRecords.length
          ? fullRecords.map((r) => `<tr><td>${displayDate(r.date)}</td><td>${escapeHtml(r.os || "-")}</td><td class="response-text">${escapeHtml(r.justification || "-")}</td><td class="response-text">${escapeHtml(r.occurrence || "-")}</td><td class="response-text">${escapeHtml(r.fiscalResponse || "-")}</td><td>${tag(r.responseStatus)}</td></tr>`).join("")
          : emptyRow(6);
        return `
          <details class="response-ranking-item" ${index === 0 ? "open" : ""}>
            <summary>
              <span class="rank-badge ${index < 3 ? `top-${index + 1}` : ""}">${index + 1}º</span>
              <strong>${escapeHtml(fiscal.name)}</strong>
              <span><b>${fmtInt(fiscal.total)}</b> paradas</span>
              <span><b>${fmtInt(fiscal.withJustification)}</b> justificativas</span>
              <span><b>${fmtInt(fiscal.withOccurrence)}</b> ocorrências</span>
              <span><b>${fmtInt(fiscal.answered)}</b> respostas</span>
              <span><b>${fmtInt(fiscal.pending)}</b> pendentes</span>
              <span class="response-rate">${fmtPct(fiscal.rate)}</span>
            </summary>
            <div class="fiscal-analytic-panel">
              <div class="fiscal-analytic-overview">
                <div class="fiscal-donut" style="background:conic-gradient(var(--green) 0 ${answeredPct}%, #e8edf2 ${answeredPct}% 100%)"><div><strong>${fmtPct(fiscal.rate)}</strong><span>respondidas</span></div></div>
                <div class="fiscal-insight-grid">
                  <article><span>Resposta mais usada</span><strong>${escapeHtml(topResponse?.label || "Sem respostas")}</strong><small>${topResponse ? `${fmtInt(topResponse.count)} registros` : ""}</small></article>
                  <article><span>Justificativa mais usada</span><strong>${escapeHtml(topJustification?.label || "Sem justificativas")}</strong><small>${topJustification ? `${fmtInt(topJustification.count)} registros` : ""}</small></article>
                  <article><span>Ocorrência mais frequente</span><strong>${escapeHtml(topOccurrence?.label || "Sem ocorrências")}</strong><small>${topOccurrence ? `${fmtInt(topOccurrence.count)} registros` : ""}</small></article>
                  <article class="danger"><span>Percentual pendente</span><strong>${fmtPct(pendingRate)}</strong><small>${fmtInt(fiscal.pending)} paradas</small></article>
                </div>
              </div>
              <div class="fiscal-analytic-grid">
                <article class="analytic-subcard"><h4>Respostas mais utilizadas</h4>${renderFiscalTextBars(responseGroups, "Nenhuma resposta preenchida.")}</article>
                <article class="analytic-subcard"><h4>Justificativas mais utilizadas</h4>${renderFiscalTextBars(justificationGroups, "Nenhuma justificativa preenchida.")}</article>
                <article class="analytic-subcard"><h4>Ocorrências mais registradas</h4>${renderFiscalTextBars(occurrenceGroups, "Nenhuma ocorrência preenchida.")}</article>
                <article class="analytic-subcard"><h4>Últimas respostas</h4>${recentHtml}</article>
              </div>
              <div class="history-toggle-row"><button type="button" class="secondary-btn fiscal-history-toggle">Ver histórico completo</button><span>${fmtInt(fullRecords.length)} registros disponíveis para auditoria</span></div>
              <div class="table-wrap response-detail-table fiscal-full-history hidden">
                <table><thead><tr><th>Data</th><th>O.S.</th><th>Justificativa</th><th>Ocorrência</th><th>Resposta do fiscal</th><th>Situação</th></tr></thead><tbody>${historyRows}</tbody></table>
              </div>
            </div>
          </details>`;
      }).join("")
    : '<div class="empty-response-ranking">Nenhum fiscal encontrado no período.</div>';

  container.querySelectorAll(".fiscal-history-toggle").forEach((button) => {
    button.onclick = () => {
      const history = button.closest(".fiscal-analytic-panel")?.querySelector(".fiscal-full-history");
      if (!history) return;
      const opening = history.classList.contains("hidden");
      history.classList.toggle("hidden");
      button.textContent = opening ? "Ocultar histórico completo" : "Ver histórico completo";
    };
  });
  renderFiscalComparison(sorted);
  renderFiscalResponseSearch(rows);
}

function isRouteStop(r) {
  return norm(r.status) === "PARADA FORA DE ROTA";
}
function routeStopStatus(r) {
  if (text(r.fiscalResponse)) return "RESPONDIDA";
  if (text(r.justification) || text(r.occurrence)) return "COM OCORRÊNCIA";
  return "PENDENTE";
}
function buildRouteStopDriverRanking(rows) {
  const drivers = new Map();
  let missing = 0;
  rows.forEach((row) => {
    const key = norm(row.driver);
    if (!key || key === "NAO LOCALIZADO") { missing++; return; }
    if (!drivers.has(key)) drivers.set(key, { driver: text(row.driver), total: 0, answered: 0 });
    const entry = drivers.get(key);
    entry.total++;
    if (row.responseStatus === "RESPONDIDA") entry.answered++;
  });
  return { missing, drivers: [...drivers.values()].sort((a, b) =>
    b.total - a.total || a.driver.localeCompare(b.driver, "pt-BR")) };
}
function renderRouteStopDriverRanking(rows) {
  const ranking = buildRouteStopDriverRanking(rows);
  $("routeStopDriverMissing").textContent = ranking.missing
    ? `${fmtInt(ranking.missing)} parada(s) sem motorista localizado, fora do ranking.` : "";
  $("routeStopDriverRanking").innerHTML = ranking.drivers.length
    ? ranking.drivers.map((r, i, all) => {
      const position = all.findIndex((item) => item.total === r.total) + 1;
      return `<tr><td>${position}º</td><td>${escapeHtml(r.driver)}</td><td>${fmtInt(r.total)}</td><td>${fmtInt(r.answered)}</td><td>${fmtInt(r.total - r.answered)}</td></tr>`;
    }).join("")
    : '<tr><td colspan="5">Nenhuma parada com motorista localizado neste recorte.</td></tr>';
}

function renderRouteStops() {
  const driverMap = revisionDriverMap();
  const rows = state.filteredRevisao
    .filter(isRouteStop)
    .map((r) => ({
      ...r,
      driver: driverForOS(r.os, driverMap),
      responseStatus: routeStopStatus(r),
    }));
  renderRouteStopDriverRanking(rows);
  const answered = rows.filter((r) => r.responseStatus === "RESPONDIDA").length,
    unanswered = rows.length - answered,
    withContext = rows.filter(
      (r) => text(r.justification) || text(r.occurrence),
    ).length,
    withoutContext = rows.length - withContext;
  const rate = rows.length ? (answered / rows.length) * 100 : 0;
  $("routeStopKpis").innerHTML = [
    kpi(
      "Paradas fora de rota",
      fmtInt(rows.length),
      "status exato na REVISÃO_VIAGENS",
      "amber",
    ),
    kpi("Respondidas", fmtInt(answered), fmtPct(rate), "green"),
    kpi(
      "Não respondidas",
      fmtInt(unanswered),
      "sem RESPOSTAS DO FISCAL",
      "red",
    ),
    kpi(
      "Com justificativa/ocorrência",
      fmtInt(withContext),
      "motivo registrado",
      "cyan",
    ),
    kpi(
      "Sem detalhamento",
      fmtInt(withoutContext),
      "sem justificativa ou ocorrência",
      "red",
    ),
    kpi(
      "Fiscais da operação",
      fmtInt(new Set(rows.map((r) => norm(r.fiscal)).filter(Boolean)).size),
      "distintos",
    ),
  ].join("");
  renderBars(
    "routeStopFiscalBars",
    countBy(rows, (r) => r.fiscal),
    10,
  );
  renderBars(
    "routeStopReasonBars",
    countBy(
      rows.filter((r) => r.justification || r.occurrence),
      (r) => r.justification || r.occurrence,
    ),
    10,
  );
  const fiscalRanking = buildRouteStopFiscalRanking(rows);
  const eligibleRates = fiscalRanking.filter((r) => r.total >= 5);
  const bestRate = (eligibleRates.length ? eligibleRates : fiscalRanking)
    .slice()
    .sort(
      (a, b) => b.rate - a.rate || b.answered - a.answered || b.total - a.total,
    )[0];
  const highestVolume = fiscalRanking
    .slice()
    .sort((a, b) => b.total - a.total || b.answered - a.answered)[0];
  const highestPending = fiscalRanking
    .slice()
    .sort((a, b) => b.pending - a.pending || a.rate - b.rate)[0];
  $("routeStopHighlights").innerHTML = [
    {
      tone: "success",
      label: "Melhor taxa de resposta",
      item: bestRate,
      value: bestRate
        ? `${bestRate.name} — ${fmtPct(bestRate.rate)}`
        : "Sem dados",
      detail: bestRate
        ? `${fmtInt(bestRate.answered)} de ${fmtInt(bestRate.total)} paradas respondidas`
        : "",
    },
    {
      tone: "info",
      label: "Maior volume de paradas",
      item: highestVolume,
      value: highestVolume ? highestVolume.name : "Sem dados",
      detail: highestVolume
        ? `${fmtInt(highestVolume.total)} paradas registradas`
        : "",
    },
    {
      tone: "danger",
      label: "Maior quantidade pendente",
      item: highestPending,
      value: highestPending ? highestPending.name : "Sem dados",
      detail: highestPending
        ? `${fmtInt(highestPending.pending)} paradas sem resposta`
        : "",
    },
  ]
    .map(
      (a) =>
        `<article class="alert-card ${a.tone}"><span>${a.label}</span><strong>${escapeHtml(a.value)}</strong><small>${escapeHtml(a.detail)}</small></article>`,
    )
    .join("");
  renderRouteStopRankingTable("routeStopMostTable", fiscalRanking, "total");
  renderRouteStopRankingTable(
    "routeStopAnsweredTable",
    fiscalRanking,
    "answered",
  );
  renderRouteStopRankingTable(
    "routeStopPendingTable",
    fiscalRanking,
    "pending",
  );
  renderRouteStopResponseDetails(rows, fiscalRanking);
  state.exports.routeStopFiscalRanking = fiscalRanking
    .slice()
    .sort((a, b) => b.total - a.total)
    .map((r, i) => ({
      Posicao: i + 1,
      Fiscal_operacao: r.name,
      Total_de_paradas: r.total,
      Com_justificativa: r.withJustification,
      Com_ocorrencia: r.withOccurrence,
      Respostas_do_fiscal: r.answered,
      Pendentes: r.pending,
      Taxa_de_resposta_percentual: r.rate.toFixed(2),
    }));
  $("routeStopTable").innerHTML = rows.length
    ? rows
        .slice()
        .sort((a, b) => a.date - b.date)
        .map(
          (r) =>
            `<tr><td>${displayDate(r.date)}</td><td>${escapeHtml(r.os || "-")}</td><td>${escapeHtml(r.driver || "-")}</td><td>${escapeHtml(r.plate || "-")}</td><td>${escapeHtml(r.shift || "-")}</td><td>${escapeHtml(r.fiscal || "-")}</td><td>${escapeHtml(r.emlurbFiscal || "-")}</td><td>${escapeHtml([r.address, r.addressNumber, r.reference].filter(Boolean).join(" - ") || "-")}</td><td>${escapeHtml(r.justification || "-")}</td><td>${escapeHtml(r.occurrence || "-")}</td><td>${escapeHtml(r.fiscalResponse || "-")}</td><td>${tag(r.responseStatus)}</td></tr>`,
        )
        .join("")
    : emptyRow(12);
  state.exports.routeStops = rows.map((r) => ({
    Data: displayDate(r.date),
    OS: r.os,
    Motorista: r.driver,
    Placa: r.plate,
    Turno: r.shift,
    Fiscal_operacao: r.fiscal,
    Fiscal_contratante: r.emlurbFiscal,
    Endereco: [r.address, r.addressNumber, r.reference]
      .filter(Boolean)
      .join(" - "),
    Justificativa: r.justification,
    Ocorrencia: r.occurrence,
    Resposta_do_fiscal: r.fiscalResponse,
    Situacao: r.responseStatus,
  }));
}

async function exportDriverRankingExcel() {
  const rows = buildDriverRanking().map((r, index) => ({
    Posicao: index + 1,
    Motorista: r.driver,
    Viagens: r.trips,
    Usou_PLUG: r.yes,
    Nao_usou_PLUG: r.no,
    Nao_informado: r.notInformed,
    Taxa_de_uso_percentual: r.rate,
    Erro_de_aplicativo: r.app,
    Erro_de_usuario: r.user,
    Aplicativo_e_usuario: r.mixed,
    Motivo_nao_informado: r.unknown,
    Outro_nao_classificado: r.other,
  }));
  if (!rows.length) return toast("Não há dados para exportar.");
  if (typeof ExcelJS === "undefined") return toast("Não foi possível carregar o gerador de Excel. Verifique sua internet.");

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Painel Mensal da Supervisão";
  workbook.created = new Date();
  const sheet = workbook.addWorksheet("Ranking do PLUG", {
    views: [{ state: "frozen", ySplit: 6 }],
    pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0 }
  });

  const headers = [
    "Posição", "Motorista", "Viagens", "Usou PLUG", "Não usou", "Não informado",
    "Taxa de uso", "Erro de aplicativo", "Erro de usuário", "App + usuário",
    "Motivo não informado", "Outro não classificado"
  ];
  const lastCol = headers.length;
  const lastLetter = sheet.getColumn(lastCol).letter;
  sheet.mergeCells(`A1:${lastLetter}1`);
  sheet.getCell("A1").value = "RANKING MENSAL DE USO DO PLUG POR MOTORISTA";
  sheet.getCell("A1").font = { bold: true, size: 18, color: { argb: "FFFFFFFF" } };
  sheet.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0B2A45" } };
  sheet.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };
  sheet.getRow(1).height = 34;

  sheet.mergeCells(`A2:${lastLetter}2`);
  sheet.getCell("A2").value = `Arquivo analisado: ${state.fileName || "Não informado"}`;
  sheet.getCell("A2").font = { italic: true, color: { argb: "FF486176" } };
  sheet.getCell("A2").alignment = { horizontal: "left" };

  const period = `${$("filterStart").value ? displayDate(new Date($("filterStart").value + "T00:00:00")) : "-"} a ${$("filterEnd").value ? displayDate(new Date($("filterEnd").value + "T00:00:00")) : "-"}`;
  sheet.mergeCells(`A3:F3`);
  sheet.getCell("A3").value = `Período: ${period}`;
  sheet.mergeCells(`G3:${lastLetter}3`);
  sheet.getCell("G3").value = `Gerado em: ${new Date().toLocaleString("pt-BR")}`;
  ["A3", "G3"].forEach(addr => {
    sheet.getCell(addr).font = { bold: true, color: { argb: "FF486176" } };
    sheet.getCell(addr).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF1F5F9" } };
  });

  const totals = rows.reduce((acc, r) => {
    acc.viagens += Number(r.Viagens || 0); acc.sim += Number(r.Usou_PLUG || 0);
    acc.nao += Number(r.Nao_usou_PLUG || 0); acc.vazio += Number(r.Nao_informado || 0); return acc;
  }, { viagens: 0, sim: 0, nao: 0, vazio: 0 });
  const summary = [
    ["Motoristas", rows.length], ["Viagens", totals.viagens], ["Uso SIM", totals.sim],
    ["Uso NÃO", totals.nao], ["Não informado", totals.vazio]
  ];
  summary.forEach((item, index) => {
    const col = 1 + index * 2;
    sheet.mergeCells(4, col, 4, col + 1);
    const cell = sheet.getCell(4, col);
    cell.value = `${item[0]}: ${item[1].toLocaleString("pt-BR")}`;
    cell.font = { bold: true, color: { argb: "FF0B2A45" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEAF2F8" } };
    cell.alignment = { horizontal: "center" };
    cell.border = { top:{style:"thin",color:{argb:"FFD6E1EA"}}, left:{style:"thin",color:{argb:"FFD6E1EA"}}, bottom:{style:"thin",color:{argb:"FFD6E1EA"}}, right:{style:"thin",color:{argb:"FFD6E1EA"}} };
  });

  const headerRow = sheet.getRow(6);
  headerRow.values = headers;
  headerRow.height = 30;
  headerRow.eachCell(cell => {
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
    cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    cell.border = { top:{style:"thin",color:{argb:"FFFFFFFF"}}, left:{style:"thin",color:{argb:"FFFFFFFF"}}, bottom:{style:"thin",color:{argb:"FFFFFFFF"}}, right:{style:"thin",color:{argb:"FFFFFFFF"}} };
  });

  rows.forEach((r, index) => {
    const row = sheet.addRow([
      r.Posicao, r.Motorista, r.Viagens, r.Usou_PLUG, r.Nao_usou_PLUG, r.Nao_informado,
      Number(r.Taxa_de_uso_percentual || 0) / 100, r.Erro_de_aplicativo, r.Erro_de_usuario,
      r.Aplicativo_e_usuario, r.Motivo_nao_informado, r.Outro_nao_classificado
    ]);
    row.height = 23;
    row.eachCell((cell, colNumber) => {
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: index % 2 ? "FFF7FAFC" : "FFFFFFFF" } };
      cell.border = { top:{style:"thin",color:{argb:"FFD9E2EC"}}, left:{style:"thin",color:{argb:"FFD9E2EC"}}, bottom:{style:"thin",color:{argb:"FFD9E2EC"}}, right:{style:"thin",color:{argb:"FFD9E2EC"}} };
      cell.alignment = { vertical: "middle", horizontal: colNumber === 2 ? "left" : "center" };
    });
    row.getCell(2).font = { bold: true, color: { argb: "FF0B2A45" } };
    row.getCell(7).numFmt = "0.0%";
    if (index < 3) {
      row.getCell(1).font = { bold: true, color: { argb: index === 0 ? "FF92400E" : "FF475569" } };
      row.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: index === 0 ? "FFFEF3C7" : index === 1 ? "FFE2E8F0" : "FFFFEDD5" } };
    }
    const rate = Number(r.Taxa_de_uso_percentual || 0);
    row.getCell(7).font = { bold: true, color: { argb: rate >= 90 ? "FF15803D" : rate >= 70 ? "FFB45309" : "FFC2413B" } };
  });

  sheet.autoFilter = { from: "A6", to: `${lastLetter}${6 + rows.length}` };
  [10, 34, 12, 13, 13, 15, 14, 19, 17, 16, 21, 22].forEach((width, i) => sheet.getColumn(i + 1).width = width);
  sheet.getColumn(2).alignment = { horizontal: "left" };
  sheet.getColumn(7).numFmt = "0.0%";

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `ranking_uso_plug_motoristas_${new Date().toISOString().slice(0, 10)}.xlsx`;
  a.click();
  URL.revokeObjectURL(a.href);
  toast("Excel do ranking gerado com sucesso.");
}

function csvEscape(v) {
  const s = String(v ?? "");
  return /[;"\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}
function exportCSV(type) {
  const rows = state.exports[type] || [];
  if (!rows.length) return toast("Não há dados para exportar.");
  const headers = Object.keys(rows[0]);
  const csv =
    "\uFEFF" +
    [
      headers.join(";"),
      ...rows.map((r) => headers.map((h) => csvEscape(r[h])).join(";")),
    ].join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" }),
    a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `painel_${type}_${new Date().toISOString().slice(0, 10)}.csv`;
  a.click();
  URL.revokeObjectURL(a.href);
}
function toast(msg) {
  const el = $("toast");
  el.textContent = msg;
  el.classList.add("show");
  setTimeout(() => el.classList.remove("show"), 2800);
}
const loadingDelay = (ms = 70) => new Promise((resolve) => setTimeout(resolve, ms));

function setLoadingStep(stepId, progress, message) {
  const stepIds = ["loadingStepFile", "loadingStepPeso", "loadingStepRevisao", "loadingStepIndicators"];
  const currentIndex = stepIds.indexOf(stepId);
  stepIds.forEach((id, index) => {
    const el = $(id);
    if (!el) return;
    el.classList.toggle("active", index === currentIndex);
    el.classList.toggle("done", index < currentIndex);
  });
  if ($("loadingProgressBar")) $("loadingProgressBar").style.width = `${progress}%`;
  if (message && $("loadingMessage")) $("loadingMessage").textContent = message;
}

function getDrivePeriods() {
  return window.DATA_SOURCE?.periods || {};
}

function getDrivePeriodConfig(periodKey) {
  return getDrivePeriods()[periodKey] || null;
}

function hasDrivePeriodUrl(periodConfig) {
  return window.CMDriveLoader.hasPeriodUrl(periodConfig);
}

function resolveDriveDownloadUrl(periodConfig) {
  return window.CMDriveLoader.resolveDownloadUrl(periodConfig);
}

function sortDrivePeriodKeys(keys) {
  const order = Object.keys(getDrivePeriods());
  return [...new Set(keys)].sort((a, b) => {
    const ia = order.indexOf(a), ib = order.indexOf(b);
    if (ia === -1 && ib === -1) return a.localeCompare(b);
    if (ia === -1) return 1;
    if (ib === -1) return -1;
    return ia - ib;
  });
}

function drivePeriodLabels(keys) {
  return sortDrivePeriodKeys(keys).map((key) => {
    const cfg = getDrivePeriodConfig(key);
    return cfg?.label || key;
  });
}

function syncDrivePeriodButtons() {
  const periods = getDrivePeriods();
  document.querySelectorAll("[data-drive-period]").forEach((btn) => {
    const key = btn.dataset.drivePeriod;
    const periodConfig = periods[key];
    const available = hasDrivePeriodUrl(periodConfig);
    const selected = available && selectedDrivePeriodKeys.has(key);
    btn.disabled = drivePeriodLoading || !available;
    btn.classList.toggle("active", selected);
    btn.setAttribute("aria-pressed", selected ? "true" : "false");
    btn.title = available
      ? `${selected ? "Remover" : "Selecionar"} ${periodConfig.sourceName || periodConfig.label || `período ${key}`}`
      : `${periodConfig?.label || `Mês ${key}`} ainda sem link do servidor de exemplo configurado`;
  });

  const selectedKeys = sortDrivePeriodKeys([...selectedDrivePeriodKeys]);
  const labels = drivePeriodLabels(selectedKeys);
  const selectionStatus = $("periodSelectionStatus");
  if (selectionStatus) {
    selectionStatus.textContent = labels.length
      ? `${labels.length === 1 ? "Selecionado" : "Selecionados"}: ${labels.join(" + ")}.`
      : "Nenhum mês selecionado.";
  }

  const loadBtn = $("loadSelectedPeriodsBtn");
  if (loadBtn) {
    loadBtn.disabled = drivePeriodLoading || selectedKeys.length === 0;
    loadBtn.textContent = selectedKeys.length > 1
      ? `Concatenar ${selectedKeys.length} meses`
      : "Carregar seleção";
  }
}

function setDrivePeriodLoading(isLoading) {
  drivePeriodLoading = isLoading;
  $("periodSourceCard")?.classList.toggle("is-loading", isLoading);
  syncDrivePeriodButtons();
}

function initializeDrivePeriods() {
  selectedDrivePeriodKeys = new Set();
  lastRequestedDrivePeriodKeys = [];
  loadedDrivePeriodKeys = [];
  syncDrivePeriodButtons();
}

function toggleDrivePeriodSelection(periodKey) {
  const periodConfig = getDrivePeriodConfig(periodKey);
  if (!periodConfig || !hasDrivePeriodUrl(periodConfig) || drivePeriodLoading) return;
  if (selectedDrivePeriodKeys.has(periodKey)) selectedDrivePeriodKeys.delete(periodKey);
  else selectedDrivePeriodKeys.add(periodKey);
  $("retryDriveBtn")?.classList.add("hidden");
  syncDrivePeriodButtons();
}

function showLoading(fileName) {
  const overlay = $("loadingOverlay");
  setDrivePeriodLoading(true);
  const input = $("fileInput");
  const button = $("chooseFileBtn");
  if ($("loadingTitle")) $("loadingTitle").textContent = "Carregando sua planilha...";
  if (input) input.disabled = true;
  if (button) {
    button.classList.add("disabled");
    button.textContent = "Processando...";
  }
  setLoadingStep("loadingStepFile", 12, `Lendo ${fileName}. Esse processo pode demorar um pouco.`);
  if ($("loadingFooter")) $("loadingFooter").textContent = "Pode deixar aberto. A Central termina o trabalho por aqui.";
  window.CMLoadingExperience?.start();
  overlay?.classList.remove("hidden");
  document.body.classList.add("is-loading");
}

function hideLoading(success = false) {
  const overlay = $("loadingOverlay");
  const input = $("fileInput");
  const button = $("chooseFileBtn");
  if (success) {
    if ($("loadingTitle")) $("loadingTitle").textContent = "Planilha carregada com sucesso!";
    if ($("loadingMessage")) $("loadingMessage").textContent = "Os indicadores e gráficos já estão prontos para análise.";
    window.CMLoadingExperience?.success("Pronto. Pode julgar os números agora.");
    if ($("loadingProgressBar")) $("loadingProgressBar").style.width = "100%";
    document.querySelectorAll(".loading-step").forEach((el) => {
      el.classList.remove("active");
      el.classList.add("done");
    });
  } else {
    window.CMLoadingExperience?.stop();
  }
  setTimeout(() => {
    overlay?.classList.add("hidden");
    document.body.classList.remove("is-loading");
    if (input) input.disabled = false;
    if (button) {
      button.classList.remove("disabled");
      button.textContent = "Escolher Excel";
    }
    setDrivePeriodLoading(false);
  }, success ? 850 : 0);
}

function readWorkbookDataset(data) {
  return window.CMDataEngine.readWorkbookDataset(data, XLSX);
}

function applyWorkbookDataset(dataset, sourceName, mergeInfo = null) {
  state.peso = dataset.peso;
  state.revisao = dataset.revisao;
  state.fileName = sourceName;
  setupFilters();
  applyFilters();

  $("fileName").textContent = sourceName;
  const extra = [];
  if (mergeInfo?.pesoRemoved) extra.push(`${fmtInt(mergeInfo.pesoRemoved)} viagens sobrepostas tratadas`);
  if (mergeInfo?.revisaoRemoved) extra.push(`${fmtInt(mergeInfo.revisaoRemoved)} itens sobrepostos substituídos`);
  $("loadSummary").textContent =
    `${fmtInt(state.peso.length)} viagens e ${fmtInt(state.revisao.filter(isOSItem).length)} itens identificados` +
    (extra.length ? ` · ${extra.join(" · ")}` : "");
  $("statusCard").classList.remove("hidden");
  $("dashboard").classList.remove("hidden");
  $("uploadCard").classList.add("hidden");
}

async function processWorkbookBuffer(data, sourceName) {
  setLoadingStep("loadingStepFile", 24, "Arquivo recebido. Identificando as abas da planilha...");
  await loadingDelay();
  setLoadingStep("loadingStepPeso", 42, "Processando viagens, motoristas, pesos e informações do PLUG...");
  await loadingDelay();
  const dataset = readWorkbookDataset(data);
  setLoadingStep("loadingStepRevisao", 65, "Processando itens das O.S., ocorrências e respostas dos fiscais...");
  await loadingDelay();
  setLoadingStep("loadingStepIndicators", 84, "Calculando rankings, indicadores e gráficos do período...");
  await loadingDelay();
  applyWorkbookDataset(dataset, sourceName);
  return dataset;
}

function mergeWorkbookDatasets(datasets) {
  return window.CMDataEngine.mergeWorkbookDatasets(datasets);
}

async function loadFile(file) {
  if (typeof XLSX === "undefined")
    return toast(
      "Não foi possível carregar a biblioteca de leitura do Excel. Verifique sua internet.",
    );

  selectedDrivePeriodKeys.clear();
  lastRequestedDrivePeriodKeys = [];
  loadedDrivePeriodKeys = [];
  syncDrivePeriodButtons();
  if ($("driveStatus")) {
    $("driveStatus").textContent = `Arquivo local selecionado: ${file.name}. Selecione um ou mais meses acima para voltar ao servidor de exemplo.`;
  }

  showLoading(file.name);
  await loadingDelay(90);

  try {
    const data = await file.arrayBuffer();
    await processWorkbookBuffer(data, file.name);
    hideLoading(true);
    toast("Planilha analisada com sucesso.");
  } catch (e) {
    console.error(e);
    hideLoading(false);
    toast(e.message || "Não foi possível analisar o arquivo.");
  } finally {
    $("fileInput").value = "";
  }
}

function setDriveFallback(message) {
  const status = $("driveStatus");
  const retry = $("retryDriveBtn");
  if (status) status.textContent = message;
  retry?.classList.remove("hidden");
  $("uploadCard")?.classList.remove("hidden");
}

async function fetchDriveBuffer(periodKey) {
  return window.CMDriveLoader.fetchPeriodBuffer(periodKey);
}

async function loadDriveWorkbooks(periodKeys) {
  const config = window.DATA_SOURCE;
  if (!config?.enabled) return;

  const keys = sortDrivePeriodKeys(periodKeys).filter((key) => hasDrivePeriodUrl(getDrivePeriodConfig(key)));
  if (!keys.length) return toast("Selecione pelo menos um mês para carregar.");
  if (typeof XLSX === "undefined") {
    setDriveFallback("A biblioteca XLSX não carregou. Use o Excel local como contingência.");
    return toast("Não foi possível carregar a biblioteca de leitura do Excel.");
  }

  lastRequestedDrivePeriodKeys = [...keys];
  const labels = drivePeriodLabels(keys);
  const sourceName = keys.length === 1
    ? (getDrivePeriodConfig(keys[0])?.sourceName || `Planilha Geral - ${labels[0]}`)
    : `Planilha Geral - ${labels.join(" + ")} / 2026`;

  if ($("driveStatus")) {
    $("driveStatus").textContent = keys.length === 1
      ? `Carregando ${labels[0]} pela demonstração...`
      : `Carregando e concatenando ${labels.join(" + ")} pela demonstração...`;
  }

  showLoading(sourceName);
  await loadingDelay(90);

  try {
    const datasets = [];
    for (let i = 0; i < keys.length; i++) {
      const label = labels[i];
      const progress = 16 + Math.round((i / keys.length) * 38);
      setLoadingStep("loadingStepFile", progress, `Baixando ${label} (${i + 1} de ${keys.length}) pela demonstração...`);
      const data = await fetchDriveBuffer(keys[i]);
      setLoadingStep("loadingStepPeso", Math.min(progress + 12, 62), `Processando ${label} (${i + 1} de ${keys.length})...`);
      await loadingDelay();
      const parsed = readWorkbookDataset(data);
      datasets.push({ periodKey: keys[i], ...parsed });
      await loadingDelay();
    }

    setLoadingStep("loadingStepRevisao", 72, keys.length > 1
      ? "Concatenando os períodos e tratando apenas sobreposições entre arquivos..."
      : "Finalizando o processamento da planilha...");
    await loadingDelay();
    const merged = mergeWorkbookDatasets(datasets);

    setLoadingStep("loadingStepIndicators", 86, "Calculando rankings, indicadores e gráficos do período selecionado...");
    await loadingDelay();
    applyWorkbookDataset(merged.dataset, sourceName, merged);
    loadedDrivePeriodKeys = [...keys];
    $("retryDriveBtn")?.classList.add("hidden");

    if ($("driveStatus")) {
      const overlapText = merged.pesoRemoved || merged.revisaoRemoved
        ? ` Foram tratadas ${fmtInt(merged.pesoRemoved)} viagens e ${fmtInt(merged.revisaoRemoved)} itens sobrepostos entre arquivos.`
        : "";
      $("driveStatus").textContent = keys.length === 1
        ? `${labels[0]} carregado. Você pode alterar a seleção acima a qualquer momento.${overlapText}`
        : `${labels.join(" + ")} concatenados com sucesso. Você pode alterar a seleção acima e carregar novamente.${overlapText}`;
    }

    hideLoading(true);
    toast(keys.length === 1
      ? `${labels[0]} carregado pela demonstração.`
      : `${labels.join(" + ")} concatenados com sucesso.`);
  } catch (e) {
    console.error(`Falha ao carregar os períodos ${labels.join(" + ")} pela demonstração:`, e);
    hideLoading(false);
    const corsHint = e instanceof TypeError
      ? "O navegador não conseguiu acessar um dos downloads do servidor de exemplo. Isso pode ser bloqueio de CORS ou rede. Os dados já exibidos foram preservados; use Tentar novamente ou o Excel local."
      : `${e.message || "Falha ao carregar pela demonstração."} Os dados já exibidos foram preservados; use Tentar novamente ou o Excel local.`;
    setDriveFallback(corsHint);
    toast(`Falha ao carregar ${labels.join(" + ")}. Os dados anteriores foram preservados.`);
  }
}

function loadSelectedDrivePeriods() {
  const keys = sortDrivePeriodKeys([...selectedDrivePeriodKeys]);
  if (!keys.length) return toast("Selecione pelo menos um mês.");
  loadDriveWorkbooks(keys);
}

document.querySelectorAll(".subtab").forEach((btn) =>
  btn.addEventListener("click", () => {
    document
      .querySelectorAll(".subtab")
      .forEach((b) => b.classList.remove("active"));
    btn.classList.add("active");
    state.activeEntityRanking = btn.dataset.ranking;
    renderEntityRanking();
  }),
);
$("fileInput").addEventListener("change", (e) => {
  const f = e.target.files[0];
  if (f) loadFile(f);
});
$("changeFileBtn").addEventListener("click", () => $("fileInput").click());
$("retryDriveBtn")?.addEventListener("click", () => {
  const keys = lastRequestedDrivePeriodKeys.length
    ? lastRequestedDrivePeriodKeys
    : sortDrivePeriodKeys([...selectedDrivePeriodKeys]);
  loadDriveWorkbooks(keys);
});
$("loadSelectedPeriodsBtn")?.addEventListener("click", loadSelectedDrivePeriods);
document.querySelectorAll("[data-drive-period]").forEach((btn) => {
  btn.addEventListener("click", () => {
    const periodKey = btn.dataset.drivePeriod;
    if (!periodKey || btn.disabled) return;
    toggleDrivePeriodSelection(periodKey);
  });
});
window.addEventListener("DOMContentLoaded", () => {
  initializeDrivePeriods();
});
document.querySelectorAll(".tab").forEach((btn) =>
  btn.addEventListener("click", () => {
    document
      .querySelectorAll(".tab")
      .forEach((b) => b.classList.remove("active"));
    document
      .querySelectorAll(".tab-panel")
      .forEach((p) => p.classList.remove("active"));
    btn.classList.add("active");
    $(btn.dataset.tab + "Panel").classList.add("active");
    if (btn.dataset.tab === "rpa") renderRpa();
  }),
);
[
  "filterStart",
  "filterEnd",
  "filterShift",
  "filterDriver",
  "filterFiscal",
  "filterMonitor",
  "filterPlate",
  "filterPlug",
  "filterRpa",
  "filterRoute",
  "filterOS",
].forEach((id) =>
  $(id).addEventListener(
    id.includes("Route") || id.includes("OS") ? "input" : "change",
    applyFilters,
  ),
);
$("clearFiltersBtn").addEventListener("click", () => {
  [
    "filterShift",
    "filterDriver",
    "filterFiscal",
    "filterMonitor",
    "filterPlate",
    "filterPlug",
    "filterRpa",
    "filterRoute",
    "filterOS",
  ].forEach((id) => ($(id).value = ""));
  const dates = [...state.peso, ...state.revisao]
    .map((r) => r.date)
    .filter(Boolean)
    .sort((a, b) => a - b);
  if (dates.length) {
    $("filterStart").value = isoDate(dates[0]);
    $("filterEnd").value = isoDate(dates.at(-1));
  }
  applyFilters();
});
$("exportDriverRankingExcel").addEventListener("click", exportDriverRankingExcel);
document
  .querySelectorAll("[data-export]")
  .forEach((b) =>
    b.addEventListener("click", () => exportCSV(b.dataset.export)),
  );


// Operação: acesso direto, sem autenticação. O botão Sair retorna à Central.
document.getElementById("dashboardLogout")?.addEventListener("click", () => {
  window.location.href = "../index.html";
});
