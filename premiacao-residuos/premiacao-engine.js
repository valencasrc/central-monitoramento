"use strict";

(function (root) {
  const NAME_PARTICLES = new Set(["DE", "DA", "DO", "DAS", "DOS", "E"]);

  const norm = (value) => String(value ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\u00a0/g, " ")
    .replace(/[^A-Za-z0-9 ]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();

  const text = (value) => String(value ?? "").replace(/\u00a0/g, " ").trim();

  function significantNameTokens(value) {
    return norm(value).split(" ").filter((token) => token && !NAME_PARTICLES.has(token));
  }

  function tokenKey(value) {
    return norm(value).replace(/Z/g, "S").replace(/Y/g, "I");
  }

  function levenshtein(a, b) {
    const left = String(a || "");
    const right = String(b || "");
    if (left === right) return 0;
    if (!left.length) return right.length;
    if (!right.length) return left.length;
    const prev = Array.from({ length: right.length + 1 }, (_, i) => i);
    for (let i = 1; i <= left.length; i++) {
      const cur = [i];
      for (let j = 1; j <= right.length; j++) {
        const cost = left[i - 1] === right[j - 1] ? 0 : 1;
        cur[j] = Math.min(cur[j - 1] + 1, prev[j] + 1, prev[j - 1] + cost);
      }
      for (let j = 0; j < cur.length; j++) prev[j] = cur[j];
    }
    return prev[right.length];
  }

  function stringSimilarity(a, b) {
    const left = tokenKey(a);
    const right = tokenKey(b);
    const maxLen = Math.max(left.length, right.length);
    if (!maxLen) return 1;
    return 1 - (levenshtein(left, right) / maxLen);
  }

  function tokenSimilarity(a, b) {
    const left = tokenKey(a);
    const right = tokenKey(b);
    if (left === right) return 1;
    if (left.length >= 7 && left.endsWith("ES") && left.slice(0, -2) === right) return 0.92;
    if (right.length >= 7 && right.endsWith("ES") && right.slice(0, -2) === left) return 0.92;
    return stringSimilarity(left, right);
  }

  function isExactSubsequence(shortTokens, longTokens) {
    let cursor = 0;
    for (const token of longTokens) {
      if (tokenKey(token) === tokenKey(shortTokens[cursor])) cursor += 1;
      if (cursor >= shortTokens.length) return true;
    }
    return false;
  }

  function nameMatchScore(inputName, candidateName) {
    const inputNorm = norm(inputName);
    const candidateNorm = norm(candidateName);
    if (!inputNorm || !candidateNorm) return 0;
    if (inputNorm === candidateNorm) return 1;

    const inputTokens = significantNameTokens(inputName);
    const candidateTokens = significantNameTokens(candidateName);
    if (!inputTokens.length || !candidateTokens.length) return 0;

    const inputCanonical = inputTokens.map(tokenKey).join(" ");
    const candidateCanonical = candidateTokens.map(tokenKey).join(" ");
    if (inputCanonical === candidateCanonical) return 0.995;

    const shortTokens = inputTokens.length <= candidateTokens.length ? inputTokens : candidateTokens;
    const longTokens = inputTokens.length <= candidateTokens.length ? candidateTokens : inputTokens;
    if (shortTokens.length >= 2 && isExactSubsequence(shortTokens, longTokens)) {
      const ratio = shortTokens.length / longTokens.length;
      const sameFirstToken = tokenKey(shortTokens[0]) === tokenKey(longTokens[0]);
      // Nome abreviado começando pelo primeiro nome do cadastro é muito mais seguro
      // que um trecho encontrado no meio de outro nome.
      return Math.min(0.992, (sameFirstToken ? 0.97 : 0.92) + (0.02 * ratio));
    }

    const canonicalSimilarity = stringSimilarity(inputCanonical, candidateCanonical);
    if (canonicalSimilarity >= 0.93) return 0.95 + ((canonicalSimilarity - 0.93) * 0.5);

    // Casos com nome abreviado + pequeno erro de digitação, sempre exigindo pelo menos 2 tokens.
    if (shortTokens.length >= 2) {
      const similarities = [];
      let cursor = 0;
      for (const shortToken of shortTokens) {
        let bestScore = 0;
        let bestIndex = -1;
        for (let index = cursor; index < longTokens.length; index++) {
          const score = tokenSimilarity(shortToken, longTokens[index]);
          if (score > bestScore) {
            bestScore = score;
            bestIndex = index;
          }
        }
        if (bestIndex < 0 || bestScore < 0.75) return 0;
        cursor = bestIndex + 1;
        similarities.push(bestScore);
      }
      const average = similarities.reduce((sum, score) => sum + score, 0) / similarities.length;
      const exactish = similarities.filter((score) => score >= 0.99).length;
      const ratio = shortTokens.length / longTokens.length;
      const firstNameScore = tokenSimilarity(inputTokens[0], candidateTokens[0]);
      if (average >= 0.86 && firstNameScore >= 0.75 && (exactish >= 1 || shortTokens.length >= 3)) {
        return Math.min(0.94, 0.87 + (average * 0.05) + (ratio * 0.02));
      }
    }

    return 0;
  }

  function resolveRosterEntry(rawName, roster = []) {
    const rawNorm = norm(rawName);
    if (!rawNorm) return null;

    const scored = (roster || [])
      .map((entry) => ({ entry, score: nameMatchScore(rawName, entry?.name || entry) }))
      .filter((item) => item.score >= 0.90)
      .sort((a, b) => b.score - a.score);

    if (!scored.length) return null;
    if (scored.length > 1 && (scored[0].score - scored[1].score) < 0.035) return null;
    return { ...scored[0], rawName: text(rawName) };
  }

  function excelFormula(value) {
    return String(value ?? "").trim().replace(/^=+/, "");
  }

  function isPlugYes(value) {
    return norm(value) === "SIM";
  }

  function isPlugNo(value) {
    const n = norm(value);
    return n === "NAO" || n.startsWith("NAO/");
  }

  function isJustifiedNo(row) {
    return isPlugNo(row?.plug) && Boolean(text(row?.error));
  }

  function calculateAward({ total = 0, plugYes = 0, justifiedNo = 0, faults = 0 } = {}) {
    const d = Math.max(0, Number(total) || 0);
    const h = Math.max(0, Number(plugYes) || 0);
    const i = Math.max(0, Number(justifiedNo) || 0);
    const k = Math.max(0, Number(faults) || 0);
    const considered = Math.min(d, 40);
    const excess = Math.max(d - considered, 0);
    const fidelized = h + i;
    const plugRate = d > 0 ? Math.min(fidelized, d) / d : 0;

    // As fórmulas da exportação seguem estes mesmos critérios.
    const executionValue = d < 40 ? 0 : Math.min(d * 1.73, 90);
    const plugValue = d < 40 ? 0 : 200 * 0.30 * plugRate;
    const attendanceValue = d < 40 ? 0 : (k === 0 ? 200 * 0.05 : 0);
    const checklistValue = 0; // Checklist ignorado por decisão operacional neste módulo.
    const calculatedValue = executionValue + plugValue + attendanceValue + checklistValue;
    const amountToReceive = (k > 0 || d === 0) ? 0 : Math.min(calculatedValue, 200);

    let status = "APTO P/ APROVAÇÃO";
    if (k > 0) status = "ZERADO - FALTA";
    else if (d === 0) status = "SEM EXECUÇÃO";
    else if (d < 40) status = "SEM PREMIAÇÃO (< 40 O.S.)";

    return {
      total: d,
      considered,
      excess,
      fidelized,
      plugYes: h,
      justifiedNo: i,
      plugRate,
      faults: k,
      executionValue,
      plugValue,
      attendanceValue,
      checklistValue,
      calculatedValue,
      amountToReceive,
      status,
    };
  }

  function splitCollectorText(raw) {
    return text(raw)
      .split(/\s*(?:\n|\r|;|\||\/|\+|,)\s*/g)
      .map(text)
      .filter(Boolean);
  }

  function extractCollectorNames(raw, knownCollectors = []) {
    const rawText = text(raw);
    if (!rawText) return [];
    const knownMap = new Map(knownCollectors.map((item) => [norm(item.name || item), item.name || item]));
    const found = new Map();
    const parts = splitCollectorText(rawText);

    parts.forEach((part) => {
      const exact = knownMap.get(norm(part));
      if (exact) {
        found.set(norm(exact), exact);
        return;
      }
      const resolved = resolveRosterEntry(part, knownCollectors);
      if (resolved) found.set(norm(resolved.entry.name || resolved.entry), resolved.entry.name || resolved.entry);
    });

    const rawNorm = norm(rawText);
    [...knownMap.entries()]
      .sort((a, b) => b[0].length - a[0].length)
      .forEach(([nameNorm, name]) => {
        if (nameNorm && rawNorm.includes(nameNorm)) found.set(nameNorm, name);
      });

    if (!found.size) {
      parts.forEach((part) => found.set(norm(part), part));
    }
    return [...found.values()];
  }

  function employeeTripKey(row, dataEngine) {
    const key = dataEngine?.pesoTripKey?.(row);
    return key || `ROW|${row?.sourceRow || ""}|${norm(row?.os)}|${norm(row?.driver)}|${norm(row?.collector)}`;
  }

  function buildEmployees(pesoRows, templateRoster = [], dataEngine = null, options = {}) {
    const employees = new Map();
    const rosterDrivers = templateRoster.filter((r) => norm(r.function) === "MOTORISTA");
    const rosterCollectors = templateRoster.filter((r) => norm(r.function).startsWith("COLETOR"));
    const templateByName = new Map(templateRoster.map((r) => [norm(r.name), r]));

    function rosterForFunction(functionName) {
      const fn = norm(functionName);
      if (fn === "MOTORISTA") return rosterDrivers;
      if (fn.startsWith("COLETOR")) return rosterCollectors;
      return templateRoster;
    }

    function ensure(name, functionName, row = null) {
      const originalName = text(name);
      if (!originalName) return null;
      const resolved = resolveRosterEntry(originalName, rosterForFunction(functionName));
      const canonicalName = resolved?.entry?.name || originalName;
      const key = norm(canonicalName);
      if (!key) return null;
      if (!employees.has(key)) {
        const template = templateByName.get(key) || resolved?.entry || null;
        employees.set(key, {
          key,
          name: template?.name || canonicalName,
          matricula: template?.matricula ?? "",
          function: template?.function || functionName || "NÃO INFORMADO",
          templateFaults: Number(template?.faults || 0),
          fromTemplate: Boolean(template),
          seenKeys: new Set(),
          sourceNames: new Set(),
          aliasMatches: new Set(),
          total: 0,
          plugYes: 0,
          justifiedNo: 0,
          plugNoUnjustified: 0,
          notInformed: 0,
          shifts: new Set(),
        });
      }
      const employee = employees.get(key);
      if (row?.shift) employee.shifts.add(text(row.shift));
      if (originalName) employee.sourceNames.add(originalName);
      if (resolved && norm(originalName) !== norm(canonicalName)) employee.aliasMatches.add(originalName);
      return employee;
    }

    function addTrip(employee, row) {
      if (!employee) return;
      const tripKey = employeeTripKey(row, dataEngine);
      if (employee.seenKeys.has(tripKey)) return;
      employee.seenKeys.add(tripKey);
      employee.total += 1;
      if (isPlugYes(row.plug)) employee.plugYes += 1;
      else if (isJustifiedNo(row)) employee.justifiedNo += 1;
      else if (isPlugNo(row.plug)) employee.plugNoUnjustified += 1;
      else employee.notInformed += 1;
    }

    (pesoRows || []).forEach((row) => {
      const driver = ensure(row.driver, "MOTORISTA", row);
      addTrip(driver, row);

      const collectorNames = extractCollectorNames(row.collector, rosterCollectors);
      const rawCollectorParts = splitCollectorText(row.collector);
      collectorNames.forEach((collectorName) => {
        const shift = norm(row.shift);
        const inferredFunction = shift.includes("NOITE") ? "COLETOR NOITE" : shift.includes("DIA") ? "COLETOR DIA" : "COLETOR";
        const employee = ensure(collectorName, inferredFunction, row);
        // extractCollectorNames já pode devolver o nome canônico; preservamos aqui
        // a grafia original apenas para auditoria das reconciliações realizadas.
        rawCollectorParts.forEach((rawPart) => {
          const resolvedPart = resolveRosterEntry(rawPart, rosterCollectors);
          if (employee && resolvedPart && norm(resolvedPart.entry.name) === employee.key && norm(rawPart) !== employee.key) {
            employee.aliasMatches.add(rawPart);
            employee.sourceNames.add(rawPart);
          }
        });
        addTrip(employee, row);
      });
    });

    // Mantém no painel quem existe no template mesmo que não tenha aparecido na operação.
    templateRoster.forEach((r) => {
      if (norm(r.function) === "SUPERVISOR") return;
      ensure(r.name, r.function);
    });

    const useTemplateFaults = Boolean(options.useTemplateFaults);
    return [...employees.values()]
      .map((employee) => {
        const inferredFaults = useTemplateFaults
          ? employee.templateFaults
          : (employee.total === 0 && employee.fromTemplate ? 1 : 0);
        return {
          ...employee,
          faults: inferredFaults,
          award: calculateAward({
            total: employee.total,
            plugYes: employee.plugYes,
            justifiedNo: employee.justifiedNo,
            faults: inferredFaults,
          }),
        };
      })
      .sort((a, b) => {
        const fn = norm(a.function).localeCompare(norm(b.function), "pt-BR");
        return fn || b.total - a.total || a.name.localeCompare(b.name, "pt-BR");
      });
  }

  const api = Object.freeze({
    norm,
    text,
    significantNameTokens,
    nameMatchScore,
    resolveRosterEntry,
    excelFormula,
    isPlugYes,
    isPlugNo,
    isJustifiedNo,
    calculateAward,
    splitCollectorText,
    extractCollectorNames,
    buildEmployees,
  });

  root.PremiacaoEngine = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
