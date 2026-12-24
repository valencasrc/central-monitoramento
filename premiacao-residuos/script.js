"use strict";

const $ = (id) => document.getElementById(id);
const fmtInt = (value) => new Intl.NumberFormat("pt-BR", { maximumFractionDigits: 0 }).format(Number(value || 0));
const fmtPct = (value) => new Intl.NumberFormat("pt-BR", { style: "percent", minimumFractionDigits: 1, maximumFractionDigits: 1 }).format(Number(value || 0));
const fmtMoney = (value) => new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" }).format(Number(value || 0));
const escapeHtml = (value) => String(value ?? "").replace(/[&<>'"]/g, (c) => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", "'":"&#39;", '"':"&quot;" }[c]));
const loadingDelay = (ms = 80) => new Promise((resolve) => setTimeout(resolve, ms));

const state = {
  templateRoster: [],
  supervisor: { matricula: 900, name: "Supervisão Demo", function: "SUPERVISOR", value: 400 },
  employees: [],
  dataset: null,
  sourceName: "",
  sourcePeriodKey: "",
  selectedDrivePeriodKey: "",
  templateReady: false,
  templateDuplicateCount: 0,
};

function toast(message) {
  const el = $("toast");
  el.textContent = message;
  el.classList.add("show");
  setTimeout(() => el.classList.remove("show"), 3000);
}

function scalar(cell) {
  const value = cell?.value;
  if (value && typeof value === "object" && Object.prototype.hasOwnProperty.call(value, "result")) return value.result;
  return value ?? "";
}

function monthLabel(key) {
  const cfg = window.DATA_SOURCE?.periods?.[key];
  return cfg?.label || key;
}

function selectedCompetence() {
  // No módulo integrado, o drive-config compartilhado pode ter mais competências
  // do que o select oculto originalmente usado no protótipo. Prioriza o mês
  // realmente carregado/selecionado no Drive e mantém o select como fallback local.
  const key = state.sourcePeriodKey || state.selectedDrivePeriodKey || $("competenceMonth").value;
  return { key, label: monthLabel(key), year: window.DATA_SOURCE?.year || 2026 };
}

function isTemplateCompetence() {
  const c = selectedCompetence();
  return c.key === "12" && Number(c.year) === 2026;
}

async function loadTemplateRoster() {
  if (typeof ExcelJS === "undefined") throw new Error("ExcelJS não carregou. Verifique sua internet.");
  const wb = criarModeloPremiacao();
  const sheet = wb.getWorksheet("Apuracao");
  if (!sheet) throw new Error("O modelo de demonstração não possui a aba Apuracao.");

  const roster = [];
  let supervisor = null;
  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const name = String(scalar(row.getCell(2)) || "").trim();
    const fn = String(scalar(row.getCell(3)) || "").trim();
    if (!name || !fn) return;
    const entry = {
      matricula: scalar(row.getCell(1)) || "",
      name,
      function: fn,
      faults: Number(scalar(row.getCell(11)) || 0),
      templateRow: rowNumber,
    };
    if (PremiacaoEngine.norm(fn) === "SUPERVISOR") supervisor = { ...entry, value: Number(scalar(row.getCell(19)) || 400) };
    else roster.push(entry);
  });

  const unique = new Map();
  roster.forEach((r) => {
    const key = PremiacaoEngine.norm(r.name);
    if (!unique.has(key)) unique.set(key, r);
    else {
      const current = unique.get(key);
      if (!current.matricula && r.matricula) current.matricula = r.matricula;
      current.faults = Math.max(Number(current.faults || 0), Number(r.faults || 0));
    }
  });

  state.templateRoster = [...unique.values()];
  state.templateDuplicateCount = Math.max(0, roster.length - state.templateRoster.length);
  if (supervisor) state.supervisor = supervisor;
  state.templateReady = true;
}

function renderPeriodButtons() {
  const periods = window.DATA_SOURCE?.periods || {};
  const wrap = $("drivePeriods");
  wrap.innerHTML = Object.entries(periods).map(([key, cfg]) => {
    const available = window.CMDriveLoader.hasPeriodUrl(cfg);
    return `<button type="button" class="period-source-btn${state.selectedDrivePeriodKey === key ? " active" : ""}" data-period="${key}" ${available ? "" : "disabled"} title="${available ? `Selecionar ${escapeHtml(cfg.label)}` : `${escapeHtml(cfg.label)} sem link configurado`}">${escapeHtml(cfg.label)}</button>`;
  }).join("");

  wrap.querySelectorAll("[data-period]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const key = btn.dataset.period;
      state.selectedDrivePeriodKey = state.selectedDrivePeriodKey === key ? "" : key;
      if (state.selectedDrivePeriodKey) $("competenceMonth").value = state.selectedDrivePeriodKey;
      renderPeriodButtons();
      $("loadDriveBtn").disabled = !state.selectedDrivePeriodKey;
      if ($("periodSelectionStatus")) {
        $("periodSelectionStatus").textContent = state.selectedDrivePeriodKey
          ? `Selecionado: ${monthLabel(state.selectedDrivePeriodKey)}.`
          : "Nenhum mês selecionado.";
      }
    });
  });
}

function setLoadingStep(stepId, progress, message) {
  const ids = ["loadingStepFile", "loadingStepRoster", "loadingStepAward", "loadingStepResult"];
  const current = ids.indexOf(stepId);
  ids.forEach((id, index) => {
    const el = $(id);
    el.classList.toggle("active", index === current);
    el.classList.toggle("done", index < current);
  });
  $("loadingProgressBar").style.width = `${progress}%`;
  if (message) $("loadingMessage").textContent = message;
}

function showLoading(title = "Carregando dados...") {
  const overlay = $("loadingOverlay");
  $("loadingTitle").textContent = title;
  setLoadingStep("loadingStepFile", 12, "Lendo a Planilha Geral e preparando a apuração...");
  if ($("loadingFooter")) $("loadingFooter").textContent = "Pode deixar aberto. A Central termina o trabalho por aqui.";
  window.CMLoadingExperience?.start();
  overlay?.classList.remove("hidden");
  document.body.classList.add("is-loading");
}

function hideLoading(success = false) {
  const overlay = $("loadingOverlay");
  if (success) {
    $("loadingTitle").textContent = "Apuração concluída com sucesso!";
    $("loadingMessage").textContent = "Os valores e indicadores já estão prontos para conferência.";
    $("loadingProgressBar").style.width = "100%";
    document.querySelectorAll(".loading-step").forEach((el) => {
      el.classList.remove("active");
      el.classList.add("done");
    });
    window.CMLoadingExperience?.success("Premiação apurada. Agora é conferir antes de mandar pra diretoria.");
  } else {
    window.CMLoadingExperience?.stop();
  }
  setTimeout(() => {
    overlay?.classList.add("hidden");
    document.body.classList.remove("is-loading");
  }, success ? 850 : 0);
}

function recalcEmployee(employee) {
  employee.award = PremiacaoEngine.calculateAward({
    total: employee.total,
    plugYes: employee.plugYes,
    justifiedNo: employee.justifiedNo,
    faults: employee.faults,
  });
}

function applyDataset(dataset, sourceName, periodKey = "") {
  state.dataset = dataset;
  state.sourceName = sourceName;
  state.sourcePeriodKey = periodKey;
  state.employees = PremiacaoEngine.buildEmployees(
    dataset.peso,
    state.templateRoster,
    window.CMDataEngine,
    { useTemplateFaults: isTemplateCompetence() },
  );
  if ($("fileName")) $("fileName").textContent = sourceName;
  if ($("loadSummary")) $("loadSummary").textContent = `${fmtInt(dataset.peso?.length || 0)} registros de PESO_DIARIO processados`;
  $("statusCard")?.classList.remove("hidden");
  renderDashboard();
}

async function processBuffer(data, sourceName, periodKey = "") {
  if (typeof XLSX === "undefined") throw new Error("Biblioteca XLSX indisponível.");
  setLoadingStep("loadingStepFile", 28, "Planilha recebida. Identificando PESO_DIARIO e REVISÃO_VIAGENS...");
  await loadingDelay();
  const dataset = window.CMDataEngine.readWorkbookDataset(data, XLSX);
  setLoadingStep("loadingStepRoster", 50, "Cruzando motoristas e coletores com o modelo de demonstração...");
  await loadingDelay();
  setLoadingStep("loadingStepAward", 74, "Aplicando as fórmulas da premiação...");
  await loadingDelay();
  applyDataset(dataset, sourceName, periodKey);
  setLoadingStep("loadingStepResult", 92, "Fechando totais, status e memória da apuração...");
  await loadingDelay();
}

async function loadDrive() {
  const key = state.selectedDrivePeriodKey;
  if (!key) return toast("Selecione um mês disponível no Drive.");
  showLoading(`Carregando ${monthLabel(key)}...`);
  try {
    const buffer = await window.CMDriveLoader.fetchPeriodBuffer(key);
    const cfg = window.DATA_SOURCE.periods[key];
    await processBuffer(buffer, cfg.sourceName || `Planilha Geral - ${monthLabel(key)}`, key);
    hideLoading(true);
    toast("Premiação apurada com os dados do servidor de exemplo.");
  } catch (error) {
    console.error(error);
    hideLoading(false);
    toast(error.message || "Não foi possível carregar o servidor de exemplo.");
  }
}

async function loadLocal(file) {
  if (!file) return;
  showLoading("Processando XLSX local...");
  try {
    const buffer = await file.arrayBuffer();
    await processBuffer(buffer, file.name, "");
    hideLoading(true);
    toast("Arquivo local analisado com sucesso.");
  } catch (error) {
    console.error(error);
    hideLoading(false);
    toast(error.message || "Não foi possível analisar o arquivo.");
  } finally {
    $("fileInput").value = "";
  }
}

function summary() {
  const employees = state.employees;
  const eligible = employees.filter((e) => e.award.amountToReceive > 0).length;
  const faulted = employees.filter((e) => Number(e.faults) > 0).length;
  const total = employees.reduce((sum, e) => sum + e.award.amountToReceive, 0) + Number(state.supervisor.value || 0);
  const plugBase = employees.filter((e) => e.total > 0);
  const avgPlug = plugBase.length ? plugBase.reduce((sum, e) => sum + e.award.plugRate, 0) / plugBase.length : 0;
  const below40 = employees.filter((e) => e.total > 0 && e.total < 40).length;
  return { employees: employees.length, eligible, faulted, total, avgPlug, below40 };
}

function kpi(label, value, detail, tone = "") {
  return `<article class="kpi ${tone}"><div class="label">${escapeHtml(label)}</div><div class="value">${escapeHtml(value)}</div><div class="detail">${escapeHtml(detail || "")}</div></article>`;
}

function filteredEmployees() {
  const search = PremiacaoEngine.norm($("searchInput").value);
  const fn = $("functionFilter").value;
  const status = $("statusFilter").value;
  return state.employees.filter((e) => {
    const fnNorm = PremiacaoEngine.norm(e.function);
    const matchesSearch = !search || PremiacaoEngine.norm(`${e.name} ${e.matricula}`).includes(search);
    const matchesFunction = !fn || (fn === "COLETOR" ? fnNorm.startsWith("COLETOR") : fnNorm === fn);
    const matchesStatus = !status || PremiacaoEngine.norm(e.award.status).includes(PremiacaoEngine.norm(status));
    return matchesSearch && matchesFunction && matchesStatus;
  });
}

function statusClass(status) {
  const n = PremiacaoEngine.norm(status);
  if (n.includes("ZERADO")) return "bad";
  if (n.includes("APTO")) return "ok";
  return "warn";
}

function renderTable() {
  const rows = filteredEmployees();
  $("awardTable").innerHTML = rows.length ? rows.map((e) => {
    const a = e.award;
    return `<tr data-key="${escapeHtml(e.key)}">
      <td>${escapeHtml(e.matricula || "-")}</td>
      <td class="name">${escapeHtml(e.name)}</td>
      <td>${escapeHtml(e.function)}</td>
      <td>${fmtInt(e.total)}</td>
      <td>${fmtInt(a.considered)}</td>
      <td>${fmtInt(e.plugYes)}</td>
      <td>${fmtInt(e.justifiedNo)}</td>
      <td>${fmtInt(a.fidelized)}</td>
      <td>${fmtPct(a.plugRate)}</td>
      <td><input class="fault-input" type="number" min="0" step="1" value="${Number(e.faults || 0)}" data-fault-key="${escapeHtml(e.key)}" aria-label="Faltas de ${escapeHtml(e.name)}"></td>
      <td>${fmtMoney(a.executionValue)}</td>
      <td>${fmtMoney(a.plugValue)}</td>
      <td>${fmtMoney(a.attendanceValue)}</td>
      <td class="money">${fmtMoney(a.amountToReceive)}</td>
      <td><span class="status-pill ${statusClass(a.status)}">${escapeHtml(a.status)}</span></td>
    </tr>`;
  }).join("") : `<tr><td colspan="15">Nenhum colaborador encontrado com esses filtros.</td></tr>`;

  document.querySelectorAll("[data-fault-key]").forEach((input) => {
    input.addEventListener("change", () => {
      const employee = state.employees.find((item) => item.key === input.dataset.faultKey);
      if (!employee) return;
      employee.faults = Math.max(0, Number(input.value || 0));
      recalcEmployee(employee);
      renderDashboard(false);
    });
  });
}

function renderValidation() {
  const withNoTemplate = state.employees.filter((e) => !e.fromTemplate && e.total > 0);
  const zeroTrips = state.employees.filter((e) => e.fromTemplate && e.total === 0);
  const nonPlugNoReason = state.employees.reduce((sum, e) => sum + Number(e.plugNoUnjustified || 0), 0);
  const notInformed = state.employees.reduce((sum, e) => sum + Number(e.notInformed || 0), 0);
  const aliases = state.employees.flatMap((e) => [...(e.aliasMatches || [])].map((raw) => `${raw} → ${e.name}`));
  $("validationList").innerHTML = [
    ["Duplicidades do template consolidadas", `${state.templateDuplicateCount} linha(s) duplicada(s) por nome foram consolidadas para evitar pagamento em duplicidade.`],
    ["Variações de nome consolidadas", aliases.length ? `${aliases.length} ocorrência(s) reconciliada(s). Ex.: ${aliases.slice(0, 3).join(" | ")}` : "Nenhuma variação de nome precisou ser reconciliada."],
    ["Novos nomes fora do template", `${withNoTemplate.length} colaborador(es). Entram na apuração com matrícula em branco.`],
    ["Nomes do template sem execução", `${zeroTrips.length} colaborador(es). Nesta primeira versão, ausência total no período sugere 1 falta; o campo continua editável.`],
    ["Não PLUG sem justificativa", `${fmtInt(nonPlugNoReason)} ocorrência(s) não entram no PLUG fidelizado.`],
    ["PLUG não informado", `${fmtInt(notInformed)} ocorrência(s) ficam fora do PLUG fidelizado.`],
  ].map(([title, detail]) => `<div class="validation-item"><strong>${escapeHtml(title)}</strong><span>${escapeHtml(detail)}</span></div>`).join("");
}

function renderDashboard(updateTable = true) {
  const s = summary();
  $("kpiGrid").innerHTML = [
    kpi("Colaboradores", fmtInt(s.employees), "Motoristas e coletores", "cyan"),
    kpi("Com premiação", fmtInt(s.eligible), "Valor final acima de zero", "green"),
    kpi("Zerados por falta", fmtInt(s.faulted), "Qualquer falta zera o valor", s.faulted ? "red" : "green"),
    kpi("Abaixo de 40 O.S.", fmtInt(s.below40), "Sem premiação operacional", "amber"),
    kpi("Total previsto", fmtMoney(s.total), `Inclui supervisor: ${fmtMoney(state.supervisor.value || 0)}`, "green"),
  ].join("");
  if (updateTable) renderTable();
  else renderTable();
  renderValidation();
  $("dashboard").classList.remove("hidden");
  const c = selectedCompetence();
  $("periodBadge").textContent = `${c.label}/${c.year} · ${state.sourceName}`;
  $("sourceStatus").textContent = `${fmtInt(state.dataset?.peso?.length || 0)} registros de PESO_DIARIO processados · checklist ignorado · modelo de demonstração preservado para exportação.`;
}

function formulaCell(cell, formula, result) {
  cell.value = { formula: PremiacaoEngine.excelFormula(formula), result };
}

function styleStatusCell(cell, status) {
  const n = PremiacaoEngine.norm(status);
  if (n.includes("ZERADO")) {
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFDE2E1" } };
    cell.font = { ...(cell.font || {}), color: { argb: "FF9B1C1C" }, bold: true };
  } else if (n.includes("APTO")) {
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE3F6E8" } };
    cell.font = { ...(cell.font || {}), color: { argb: "FF176B35" }, bold: true };
  }
}

function writeEmployeeRow(sheet, rowIndex, employee) {
  const a = employee.award;
  const row = sheet.getRow(rowIndex);
  row.getCell(1).value = employee.matricula || null;
  row.getCell(2).value = employee.name;
  row.getCell(3).value = employee.function;
  row.getCell(4).value = a.total;
  formulaCell(row.getCell(5), `=MIN(D${rowIndex},Criterios!$B$5)`, a.considered);
  formulaCell(row.getCell(6), `=MAX(D${rowIndex}-E${rowIndex},0)`, a.excess);
  formulaCell(row.getCell(7), `=H${rowIndex}+I${rowIndex}`, a.fidelized);
  row.getCell(8).value = a.plugYes;
  row.getCell(9).value = a.justifiedNo;
  formulaCell(row.getCell(10), `=IF(D${rowIndex}>0,MIN(G${rowIndex},D${rowIndex})/D${rowIndex},0)`, a.plugRate);
  row.getCell(11).value = a.faults;
  row.getCell(12).value = 0;
  row.getCell(13).value = "IGNORADO";
  formulaCell(row.getCell(14), `=IF(D${rowIndex}<40,0,IF(D${rowIndex}*1.73>90,90,D${rowIndex}*1.73))`, a.executionValue);
  formulaCell(row.getCell(15), `=IF(D${rowIndex}<40,0,Criterios!$B$4*Criterios!$B$7*J${rowIndex})`, a.plugValue);
  formulaCell(row.getCell(16), `=IF(D${rowIndex}<40,0,IF(K${rowIndex}=0,Criterios!$B$4*Criterios!$B$8,0))`, a.attendanceValue);
  row.getCell(17).value = 0;
  formulaCell(row.getCell(18), `=SUM(N${rowIndex}:Q${rowIndex})`, a.calculatedValue);
  formulaCell(row.getCell(19), `=IF(OR(ISBLANK(K${rowIndex}),K${rowIndex}>0,D${rowIndex}=0),0,MIN(R${rowIndex},Criterios!$B$4))`, a.amountToReceive);
  row.getCell(20).value = a.status;
  row.getCell(21).value = `Execução: ${a.considered} O.S. consideradas | PLUG fidelizado: ${(a.plugRate * 100).toFixed(1).replace(".", ",")}% | Assiduidade: ${a.faults === 0 ? "5%" : "0%"} | Checklist: ignorado`;
  row.getCell(22).value = "Central de Monitoramento";
  row.getCell(10).numFmt = "0.0%";
  row.getCell(12).numFmt = "0.0%";
  [14,15,16,17,18,19].forEach((col) => row.getCell(col).numFmt = 'R$ #,##0.00');
  styleStatusCell(row.getCell(20), a.status);
}

async function generateOfficialExcel() {
  if (!state.dataset || !state.employees.length) return toast("Carregue a Planilha Geral antes de gerar o Excel.");
  if (typeof ExcelJS === "undefined") return toast("ExcelJS indisponível. Verifique sua internet.");
  showLoading("Gerando Excel...");
  try {
    setLoadingStep("loadingStepFile", 22, "Preparando o modelo de exemplo de Premiação de Resíduos...");
    const workbook = criarModeloPremiacao();
    workbook.creator = "Central de Monitoramento";
    workbook.modified = new Date();
    workbook.calcProperties.fullCalcOnLoad = true;
    workbook.calcProperties.forceFullCalc = true;
    workbook.calcProperties.calcMode = "auto";

    const apuracao = workbook.getWorksheet("Apuracao");
    const resumo = workbook.getWorksheet("Resumo_Diretoria");
    const criterios = workbook.getWorksheet("Criterios");
    const fontes = workbook.getWorksheet("Fontes");
    if (!apuracao || !resumo || !criterios || !fontes) throw new Error("O modelo de demonstração está incompleto.");

    // Mantém o modelo de demonstração, mas remove textos obsoletos do checklist da leitura operacional.
    apuracao.getCell("L1").value = "Checklist (ignorado)";
    apuracao.getCell("M1").value = "Status checklist";
    apuracao.getCell("Q1").value = "Valor checklist (ignorado) (R$)";
    apuracao.getCell("S1").value = "Valor a receber (R$)";

    setLoadingStep("loadingStepRoster", 44, "Preenchendo os colaboradores no mesmo modelo da planilha de exemplo...");
    await loadingDelay();

    const employees = [...state.employees].sort((a, b) => {
      const rank = (fn) => {
        const n = PremiacaoEngine.norm(fn);
        if (n === "MOTORISTA") return 0;
        if (n === "COLETOR NOITE") return 1;
        if (n === "COLETOR DIA") return 2;
        if (n.startsWith("COLETOR")) return 3;
        return 4;
      };
      return rank(a.function) - rank(b.function) || b.total - a.total || a.name.localeCompare(b.name, "pt-BR");
    });

    const baseEmployeeSlots = state.templateRoster.length;
    if (employees.length > baseEmployeeSlots) {
      const extra = employees.length - baseEmployeeSlots;
      const rows = Array.from({ length: extra }, () => []);
      apuracao.spliceRows(baseEmployeeSlots + 2, 0, ...rows);
      for (let i = 0; i < extra; i++) {
        const target = apuracao.getRow(baseEmployeeSlots + 2 + i);
        const source = apuracao.getRow(baseEmployeeSlots + 1);
        target.height = source.height;
        for (let col = 1; col <= 22; col++) {
          target.getCell(col).style = JSON.parse(JSON.stringify(source.getCell(col).style || {}));
        }
      }
    }

    const supervisorRow = 2 + Math.max(baseEmployeeSlots, employees.length);
    for (let rowIndex = 2; rowIndex < supervisorRow; rowIndex++) {
      for (let col = 1; col <= 22; col++) apuracao.getRow(rowIndex).getCell(col).value = null;
    }
    employees.forEach((employee, index) => writeEmployeeRow(apuracao, 2 + index, employee));

    const supRow = apuracao.getRow(supervisorRow);
    for (let col = 1; col <= 22; col++) supRow.getCell(col).value = null;
    supRow.getCell(1).value = state.supervisor.matricula || null;
    supRow.getCell(2).value = state.supervisor.name || "Supervisão Demo";
    supRow.getCell(3).value = "SUPERVISOR";
    supRow.getCell(18).value = Number(state.supervisor.value || 400);
    supRow.getCell(19).value = Number(state.supervisor.value || 400);
    supRow.getCell(18).numFmt = 'R$ #,##0.00';
    supRow.getCell(19).numFmt = 'R$ #,##0.00';
    supRow.getCell(20).value = "VALOR FIXO";
    supRow.getCell(21).value = "Premiação fixa do supervisor conforme modelo de demonstração.";
    supRow.getCell(22).value = "Modelo de demonstração";

    setLoadingStep("loadingStepAward", 68, "Atualizando resumo, critérios e fontes da competência...");
    await loadingDelay();
    const c = selectedCompetence();
    const monthUpper = c.label.toUpperCase();
    resumo.getCell("A1").value = `GRATIFICAÇÃO VOLUMOSOS – APURAÇÃO | ${monthUpper}/${c.year}`;
    criterios.getCell("A1").value = `CRITÉRIOS E PREMISSAS – GRATIFICAÇÃO VOLUMOSOS | ${monthUpper}/${c.year}`;
    criterios.getCell("D5").value = "A apuração exige ao menos 40 viagens no mês.";
    criterios.getCell("D6").value = "R$ 1,73 por viagem até o teto de R$ 90,00, após atingir o mínimo.";
    criterios.getCell("B9").value = 0;
    criterios.getCell("D9").value = "Checklist ignorado por decisão operacional nesta versão do módulo.";
    criterios.getCell("B14").value = "IGNORADO";
    criterios.getCell("C14").value = "Sem impacto no valor calculado nesta versão";
    criterios.getCell("D14").value = "Critério retirado da apuração do módulo de teste.";

    const calcTotal = employees.reduce((sum, e) => sum + e.award.calculatedValue, 0);
    const receiveTotal = employees.reduce((sum, e) => sum + e.award.amountToReceive, 0);
    const driverRows = employees.filter((e) => PremiacaoEngine.norm(e.function) === "MOTORISTA");
    const collectorRows = employees.filter((e) => PremiacaoEngine.norm(e.function).startsWith("COLETOR"));
    const driverCalc = driverRows.reduce((s,e)=>s+e.award.calculatedValue,0);
    const driverReceive = driverRows.reduce((s,e)=>s+e.award.amountToReceive,0);
    const collectorCalc = collectorRows.reduce((s,e)=>s+e.award.calculatedValue,0);
    const collectorReceive = collectorRows.reduce((s,e)=>s+e.award.amountToReceive,0);
    const faulted = employees.filter((e) => e.faults > 0).length;

    formulaCell(resumo.getCell("B4"), `=COUNTA(Apuracao!B2:B${1 + employees.length})`, employees.length);
    resumo.getCell("B5").value = 200;
    formulaCell(resumo.getCell("B6"), "=B4*B5", employees.length * 200);
    formulaCell(resumo.getCell("B7"), `=SUM(Apuracao!R2:R${1 + employees.length})`, calcTotal);
    formulaCell(resumo.getCell("B8"), `=SUM(Apuracao!S2:S${supervisorRow})`, receiveTotal + Number(state.supervisor.value || 400));
    resumo.getCell("A8").value = "Valor a receber (R$)";
    resumo.getCell("A9").value = "Checklist";
    resumo.getCell("B9").value = 0;
    formulaCell(resumo.getCell("B10"), `=COUNTIF(Apuracao!T2:T${1 + employees.length},"ZERADO - FALTA")`, faulted);
    resumo.getCell("B11").value = 0;
    resumo.getCell("E8").value = 0;
    resumo.getCell("D8").value = "Peso checklist";
    resumo.getCell("D9").value = "Checklist";
    resumo.getCell("E9").value = "IGNORADO";
    resumo.getCell("A16").value = "A execução exige 40 viagens e tem teto de R$ 90 por pessoa.";
    resumo.getCell("A18").value = "O checklist está ignorado nesta apuração e não interfere no valor a receber.";
    resumo.getCell("B23").value = driverRows.length;
    resumo.getCell("C23").value = driverCalc;
    resumo.getCell("D23").value = driverReceive;
    resumo.getCell("B24").value = collectorRows.length;
    resumo.getCell("C24").value = collectorCalc;
    resumo.getCell("D24").value = collectorReceive;
    resumo.getCell("B25").value = null;
    resumo.getCell("C25").value = Number(state.supervisor.value || 400);
    resumo.getCell("D25").value = Number(state.supervisor.value || 400);
    resumo.getCell("B26").value = employees.length;
    resumo.getCell("C26").value = calcTotal + Number(state.supervisor.value || 400);
    resumo.getCell("D26").value = receiveTotal + Number(state.supervisor.value || 400);

    fontes.getCell("A2").value = "Central de Monitoramento – Planilha Geral";
    fontes.getCell("B2").value = "OS/viagens e uso do PLUG de motoristas e coletores";
    fontes.getCell("C2").value = `${c.label}/${c.year}`;
    fontes.getCell("D2").value = state.sourceName;
    fontes.getCell("A3").value = "Central de Monitoramento – Assiduidade";
    fontes.getCell("B3").value = "Faltas sugeridas por presença nominal e ajustadas no módulo antes da exportação";
    fontes.getCell("C3").value = "Gatilho de zeragem";
    fontes.getCell("D3").value = "Qualquer valor de falta acima de zero zera a premiação";
    fontes.getCell("A4").value = "Modelo de demonstração de Premiação de Resíduos";
    fontes.getCell("B4").value = "Estrutura, fórmulas e apresentação do arquivo final";
    fontes.getCell("C4").value = "Equipe fictícia";
    fontes.getCell("D4").value = "Checklist ignorado nesta versão";

    setLoadingStep("loadingStepResult", 90, "Montando a planilha de apuração...");
    await loadingDelay();
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `Premiação Resíduos. ${c.label} ${c.year}.xlsx`;
    link.click();
    URL.revokeObjectURL(url);
    hideLoading(true);
    toast("Excel gerado com sucesso.");
  } catch (error) {
    console.error(error);
    hideLoading(false);
    toast(error.message || "Não foi possível gerar o Excel.");
  }
}

function bindEvents() {
  $("loadDriveBtn").addEventListener("click", loadDrive);
  $("fileInput").addEventListener("change", (event) => loadLocal(event.target.files?.[0]));
  ["searchInput", "functionFilter", "statusFilter"].forEach((id) => $(id).addEventListener(id === "searchInput" ? "input" : "change", renderTable));
  $("exportBtn").addEventListener("click", generateOfficialExcel);
}

async function init() {
  bindEvents();
  state.selectedDrivePeriodKey = "";
  renderPeriodButtons();
  $("loadDriveBtn").disabled = true;
  if ($("periodSelectionStatus")) $("periodSelectionStatus").textContent = "Nenhum mês selecionado.";
  try {
    await loadTemplateRoster();
    $("sourceStatus").textContent = `Modelo de demonstração carregado: ${fmtInt(state.templateRoster.length)} colaboradores únicos + supervisor · ${fmtInt(state.templateDuplicateCount)} duplicidade(s) consolidada(s).`;
  } catch (error) {
    console.error(error);
    $("sourceStatus").textContent = `${error.message} Abra o módulo pelo Live Server/HTTP.`;
    toast(error.message);
  }
}

init();
