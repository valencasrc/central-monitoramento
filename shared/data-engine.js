"use strict";

(function (root) {
  const norm = (value) =>
    String(value ?? "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/\s+/g, " ")
      .trim()
      .toUpperCase();

  const text = (value) => String(value ?? "").trim();

  const number = (value) => {
    if (typeof value === "number") return value;
    const n = Number(
      String(value ?? "")
        .replace(/\./g, "")
        .replace(",", "."),
    );
    return Number.isFinite(n) ? n : 0;
  };

  const osKey = (value) => norm(value).replace(/\.0$/, "");

  function excelDate(value, XLSXRef) {
    if (value instanceof Date && !isNaN(value)) return value;
    if (typeof value === "number" && value > 20000) {
      const d = XLSXRef.SSF.parse_date_code(value);
      return d ? new Date(d.y, d.m - 1, d.d) : null;
    }
    const raw = text(value);
    if (!raw) return null;
    const br = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (br) return new Date(+br[3], +br[2] - 1, +br[1]);
    const iso = new Date(raw);
    return isNaN(iso) ? null : iso;
  }

  function isoDate(d) {
    return d && !isNaN(d)
      ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`
      : "";
  }

  function displayTime(value) {
    if (typeof value === "number" && value >= 0 && value < 1) {
      const mins = Math.round(value * 1440);
      return `${String(Math.floor(mins / 60) % 24).padStart(2, "0")}:${String(mins % 60).padStart(2, "0")}`;
    }
    return text(value) || "-";
  }

  function findSheet(wb, target) {
    const wanted = norm(target).replace(/[^A-Z0-9]/g, "");
    return wb.SheetNames.find(
      (name) => norm(name).replace(/[^A-Z0-9]/g, "") === wanted,
    );
  }

  function findValue(row, aliases) {
    const entries = Object.entries(row);
    for (const alias of aliases) {
      const wanted = norm(alias);
      const found = entries.find(([key]) => norm(key) === wanted);
      if (found) return found[1];
    }
    return "";
  }

  // Ocorrências realizadas durante a O.S. não são itens previstos dela.
  // Não depende da coluna ITEM: desvios e apoios podem ter esse campo preenchido.
  function isOSItem(row) {
    const status = norm(row.status ?? row.STATUS);
    return !["PARADA FORA DE ROTA", "DESVIO", "APOIO"].includes(status);
  }

  function parsePeso(rows, XLSXRef) {
    return rows
      .map((r, i) => ({
        sourceRow: i + 2,
        date: excelDate(findValue(r, ["DATA DESCARREGO"]), XLSXRef),
        fiscal: text(findValue(r, ["FISCAL DA OPERAÇÃO", "FISCAL LOQUIPE"])),
        shift: text(findValue(r, ["TURNO [DIA / NOITE]", "TURNO"])),
        driver: text(findValue(r, ["MOTORISTA"])),
        collector: text(findValue(r, ["COLETOR"])),
        plate: text(findValue(r, ["PLACA DO VEÍCULO", "PLACA"])),
        phone: text(findValue(r, ["TELEFONE"])),
        route: text(findValue(r, ["ROTA"])),
        os: text(
          findValue(r, ["NÚM.O.S.", "NÚM. O.S.", "Nº O.S.", "Nº DA O.S."]),
        ),
        rotAvu: text(findValue(r, ["ROT/ AVU", "ROT/AVU"])),
        rpa: text(findValue(r, ["RPA"])),
        plug: text(findValue(r, ["USO DO PLUG"])),
        error: text(findValue(r, ["ERRO", "FALHA"])),
        unloadTime: findValue(r, ["HORÁRIO DE DESCARGA"]),
        unloadPlace: text(findValue(r, ["LOCAL DE DESCARGA"])),
        ticket: text(findValue(r, ["NÚM. TIKET", "NÚM. TICKET"])),
        weight: number(findValue(r, ["PESO LÍQ", "PESO LIQ"])),
        systemOccurrence: text(
          findValue(r, [
            "OCORRÊNICICAS DOS SISTEMAS",
            "OCORRÊNCIAS DOS SISTEMAS",
          ]),
        ),
      }))
      .filter((r) => r.date || r.os || r.driver || r.plate);
  }

  function parseRevisao(rows, XLSXRef) {
    return rows
      .map((r, i) => ({
        sourceRow: i + 2,
        monitor: text(findValue(r, ["MONITOR"])),
        fiscal: text(findValue(r, ["FISCAL DA OPERAÇÃO", "FISCAL LOQUIPE"])),
        plate: text(findValue(r, ["PLACA"])),
        shift: text(findValue(r, ["TURNO"])),
        date: excelDate(findValue(r, ["DATA"]), XLSXRef),
        os: text(findValue(r, ["Nº O.S.", "Nº O.S"])),
        rpa: text(findValue(r, ["RPA"])),
        item: text(findValue(r, ["ITEM"])),
        address: text(findValue(r, ["ENDEREÇO"])),
        addressNumber: text(findValue(r, ["Nº"])),
        reference: text(findValue(r, ["REFERÊNCIA"])),
        emlurbFiscal: text(findValue(r, ["FISCAL DO CONTRATANTE", "FISCAL DA EMLURB"])),
        status: text(findValue(r, ["STATUS"])),
        justification: text(
          findValue(r, [
            "JUSTIFICATIVA / OBS.",
            "JUSTIFICATIVA",
            "OBSERVAÇÕES",
            "OBSERVACAO",
          ]),
        ),
        occurrence: text(findValue(r, ["OCORRÊNCIA"])),
        fiscalResponse: text(findValue(r, ["RESPOSTAS DO FISCAL"])),
      }))
      .filter((r) => r.date || r.os || r.item || r.status);
  }

  function readWorkbookDataset(data, XLSXRef) {
    if (!XLSXRef) throw new Error("Biblioteca XLSX indisponível.");
    const wb = XLSXRef.read(data, { type: "array", cellDates: false });
    const pesoSheet = findSheet(wb, "PESO_DIARIO");
    const revisaoSheet = findSheet(wb, "REVISÃO_VIAGENS");
    if (!pesoSheet || !revisaoSheet) {
      throw new Error(
        "A planilha precisa conter as abas PESO_DIARIO e REVISÃO_VIAGENS.",
      );
    }

    return {
      peso: parsePeso(
        XLSXRef.utils.sheet_to_json(wb.Sheets[pesoSheet], {
          defval: "",
          raw: true,
        }),
        XLSXRef,
      ),
      revisao: parseRevisao(
        XLSXRef.utils.sheet_to_json(wb.Sheets[revisaoSheet], {
          defval: "",
          raw: true,
        }),
        XLSXRef,
      ),
    };
  }

  function validTicketKey(value) {
    const n = norm(value);
    return n && !["-", "0", "N/A", "NA", "NAO INFORMADO"].includes(n)
      ? n
      : "";
  }

  function pesoTripKey(row) {
    const date = isoDate(row.date);
    const ticket = validTicketKey(row.ticket);
    if (date && ticket) return `T|${date}|${ticket}`;

    const os = osKey(row.os);
    const plate = norm(row.plate);
    const unloadTime = displayTime(row.unloadTime);
    if (date && os && plate && unloadTime && unloadTime !== "-") {
      return `V|${date}|${os}|${plate}|${unloadTime}`;
    }
    return "";
  }

  function revisaoTripKey(row) {
    const date = isoDate(row.date);
    const os = osKey(row.os);
    const plate = norm(row.plate);
    return date && os && plate ? `R|${date}|${os}|${plate}` : "";
  }

  function revisaoExactKey(row) {
    return [
      isoDate(row.date),
      osKey(row.os),
      norm(row.plate),
      norm(row.shift),
      norm(row.monitor),
      norm(row.fiscal),
      norm(row.rpa),
      norm(row.item),
      norm(row.address),
      norm(row.addressNumber),
      norm(row.reference),
      norm(row.emlurbFiscal),
      norm(row.status),
      norm(row.justification),
      norm(row.occurrence),
      norm(row.fiscalResponse),
    ].join("|");
  }

  function mergePesoDatasets(datasets) {
    const laterKeys = new Set();
    const keptBySource = new Array(datasets.length);
    let removed = 0;

    for (let i = datasets.length - 1; i >= 0; i--) {
      const currentKeys = new Set();
      keptBySource[i] = datasets[i].peso.filter((row) => {
        const key = pesoTripKey(row);
        if (key && laterKeys.has(key)) {
          removed++;
          return false;
        }
        if (key) currentKeys.add(key);
        return true;
      });
      currentKeys.forEach((key) => laterKeys.add(key));
    }

    return { rows: keptBySource.flat(), removed };
  }

  function mergeRevisaoDatasets(datasets) {
    const laterTripKeys = new Set();
    const laterExactKeys = new Set();
    const keptBySource = new Array(datasets.length);
    let removed = 0;

    for (let i = datasets.length - 1; i >= 0; i--) {
      const currentTripKeys = new Set();
      const currentExactKeys = new Set();
      keptBySource[i] = datasets[i].revisao.filter((row) => {
        const tripKey = revisaoTripKey(row);
        const exactKey = revisaoExactKey(row);
        const overlapsLater = tripKey
          ? laterTripKeys.has(tripKey)
          : Boolean(exactKey && laterExactKeys.has(exactKey));
        if (overlapsLater) {
          removed++;
          return false;
        }
        if (tripKey) currentTripKeys.add(tripKey);
        if (exactKey) currentExactKeys.add(exactKey);
        return true;
      });
      currentTripKeys.forEach((key) => laterTripKeys.add(key));
      currentExactKeys.forEach((key) => laterExactKeys.add(key));
    }

    return { rows: keptBySource.flat(), removed };
  }

  function mergeWorkbookDatasets(datasets) {
    if (datasets.length === 1) {
      return {
        dataset: {
          peso: datasets[0].peso,
          revisao: datasets[0].revisao,
        },
        pesoRemoved: 0,
        revisaoRemoved: 0,
      };
    }

    const peso = mergePesoDatasets(datasets);
    const revisao = mergeRevisaoDatasets(datasets);
    return {
      dataset: { peso: peso.rows, revisao: revisao.rows },
      pesoRemoved: peso.removed,
      revisaoRemoved: revisao.removed,
    };
  }

  const api = Object.freeze({
    norm,
    text,
    number,
    osKey,
    excelDate,
    isoDate,
    displayTime,
    findSheet,
    findValue,
    isOSItem,
    parsePeso,
    parseRevisao,
    readWorkbookDataset,
    validTicketKey,
    pesoTripKey,
    revisaoTripKey,
    revisaoExactKey,
    mergePesoDatasets,
    mergeRevisaoDatasets,
    mergeWorkbookDatasets,
  });

  root.CMDataEngine = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
